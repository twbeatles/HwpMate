"""HWPConverter — COM 연결·단일 파일 변환·소유 프로세스 종료."""

from __future__ import annotations

import base64
import os
import subprocess
import time
from collections.abc import Iterable
from contextlib import AbstractContextManager, nullcontext
from pathlib import Path
from tempfile import TemporaryDirectory
from typing import Any, cast

from ...constants import (
    COM_STAGING_PREFIX,
    DEFAULT_OPEN_ARGS,
    DOCUMENT_LOAD_DELAY,
    FORMAT_TYPES,
    HWP_MESSAGE_BOX_MODE,
    HWP_PROGIDS,
)
from ...logging_config import get_logger
from ...path_utils import com_path_candidates
from ..artifact_policy import (
    IMAGE_ARTIFACT_FORMATS,
    is_html_document,
    is_valid_hwp5_file,
    uses_auxiliary_artifacts,
    validate_document_signature,
)
from ..hwp_print_settings import (
    EXPORT_METHOD_SAVEAS_2,
    EXPORT_METHOD_SAVEAS_3,
    PDF_EXPORT_PRINT_TO_PDF_EX_FIRST,
    PDF_EXPORT_SAVEAS_FIRST,
    apply_default_print_settings,
    is_valid_pdf_file,
    normalize_pdf_export_mode,
    try_export_pdf_via_print_to_pdf_ex,
    uses_print_settings_control,
)
from ..hwp_security_module import (
    SECURITY_MODULE_ALIAS,
    ensure_hwp_security_module,
)
from .artifact_snapshot import (
    _changed_artifacts,
    _snapshot_artifacts,
    _snapshot_file,
    publish_auxiliary_output,
    remove_new_attempt_artifacts,
)
from .com_types import HwpAutomation, is_com_failure_result, pythoncom, require_pywin32
from .process_snapshot import (
    _snapshot_hwp_pids,
    get_snapshot_health,
    select_com_launched_pids,
)

logger = get_logger(__name__)

EXPORT_METHOD_SAVEAS_3_SAVESAMETIME = "saveas_3_savesametime"
EXPORT_METHOD_GET_TEXT_FILE_HWP = "get_text_file_hwp"

# 한컴 보안 모듈 RegisterModule 두 번째 인자 후보
# (ensure_hwp_security_module 이 등록하는 별칭을 최우선)
SECURITY_MODULE_ALIASES = (
    SECURITY_MODULE_ALIAS,
    "FilePathCheckerModule",
    "SecurityModule",
)

# Windows: 콘솔 창 없이 자식 프로세스 실행
_CREATE_NO_WINDOW = getattr(subprocess, "CREATE_NO_WINDOW", 0x08000000)

# 한글 프로세스가 죽거나 COM 연결이 끊겼을 때의 HRESULT (부호 있는 32비트)
COM_DISCONNECT_HRESULTS = frozenset(
    {
        -2147023174,  # 0x800706BA RPC_S_SERVER_UNAVAILABLE
        -2147023170,  # 0x800706BE RPC_S_CALL_FAILED
        -2147023169,  # 0x800706BF RPC_S_CALL_FAILED_DNE
        -2147417848,  # 0x80010108 RPC_E_DISCONNECTED
        -2147221251,  # 0x800401FD CO_E_OBJNOTCONNECTED
    }
)

# cleanup 의 Quit() 이후 이전 소유 프로세스가 스스로 끝나기를 기다리는 시간
CLEANUP_EXIT_WAIT_SECONDS = 3.0
CLEANUP_EXIT_POLL_SECONDS = 0.2


def _to_signed_hresult(value: object) -> int | None:
    if isinstance(value, bool) or not isinstance(value, int):
        return None
    value &= 0xFFFFFFFF
    return value - 0x100000000 if value & 0x80000000 else value


def is_com_disconnect_error(exc: BaseException) -> bool:
    """COM 서버(한글 프로세스)가 사라졌거나 연결이 끊긴 오류인지 판정."""
    candidates: list[object] = [getattr(exc, "hresult", None)]
    args = getattr(exc, "args", ())
    if args:
        candidates.append(args[0])
        # pywintypes.com_error: (hresult, text, excepinfo, argerror). excepinfo[5] 에 scode
        if len(args) >= 3 and isinstance(args[2], tuple) and len(args[2]) >= 6:
            candidates.append(args[2][5])
    for candidate in candidates:
        hresult = _to_signed_hresult(candidate)
        if hresult is not None and hresult in COM_DISCONNECT_HRESULTS:
            return True
    return False


class HWPConverter:
    """한글 변환 엔진 - 기존 로직 완전 유지."""

    def __init__(self) -> None:
        self.hwp: HwpAutomation | None = None
        self.progid_used: str | None = None
        self.is_initialized = False
        self.owned_pids: set[int] = set()
        self.security_module_registered: bool | None = None
        self.security_module_error: str | None = None
        self.process_tracking_warning: str | None = None
        self.snapshot_unreliable: bool = False
        self.last_created_files: list[Path] = []
        self.last_output_size: int | None = None
        self.last_output_mtime: float | None = None
        self.last_save_format: str | None = None
        self.last_export_method: str | None = None
        # PDF 내보내기 전략 (saveas_first | print_to_pdf_ex_first)
        self.pdf_export_mode: str = PDF_EXPORT_SAVEAS_FIRST
        self._overwrite_pdf_output = True
        self._overwrite_auxiliary_output = True
        self._overwrite_single_output = True
        # 「호환 문서(배치가 변경될 수 있습니다)」 확인 창 자동 계속 (소유 PID 한정)
        self.auto_continue_compat_dialogs: bool = True
        self.compat_dialog_responses: int = 0
        self.open_args = DEFAULT_OPEN_ARGS
        self.message_box_mode = HWP_MESSAGE_BOX_MODE
        self.try_savesametime = True
        # 마지막 변환 호출에서 COM 연결 끊김(한글 프로세스 종료 등)이 감지됐는지
        self.connection_lost: bool = False
        # True only when this instance successfully called CoInitialize itself.
        self._com_apartment_owned = False

    def initialize(self, *, manage_com_apartment: bool = True) -> bool:
        """COM 초기화 및 한글 객체 생성.

        manage_com_apartment=False 이면 호출 스레드가 이미 CoInitialize 한 경우
        (ConversionWorker 등) 중복 초기화/해제를 하지 않는다.
        """
        if self.is_initialized:
            return True

        pythoncom_module, win32_client_module = require_pywin32()
        self.connection_lost = False

        if manage_com_apartment:
            try:
                pythoncom_module.CoInitialize()
                self._com_apartment_owned = True
            except Exception as e:
                # 이미 동일 스레드에서 초기화된 경우 등은 무시하고 소유하지 않는다.
                self._com_apartment_owned = False
                logger.debug(f"CoInitialize 오류 (무시 가능): {e}")
        else:
            self._com_apartment_owned = False

        # DLL 설치 + HKCU\...\HwpAutomation\Modules 레지스트리 (RegisterModule 사전 조건)
        prep_ok, prep_msg, prep_alias = ensure_hwp_security_module()
        if prep_ok:
            logger.info(f"보안 모듈 사전 준비 완료: {prep_msg}")
        else:
            logger.warning(f"보안 모듈 사전 준비 실패: {prep_msg}")

        errors = []
        for progid in HWP_PROGIDS:
            before_pids = _snapshot_hwp_pids()
            try:
                self.hwp = cast(HwpAutomation, win32_client_module.Dispatch(progid))
                self.progid_used = progid
                hwp = self.hwp

                module_errors: list[str] = []
                self.security_module_registered = False
                self.security_module_error = None
                aliases: list[str] = []
                if prep_alias:
                    aliases.append(prep_alias)
                for name in SECURITY_MODULE_ALIASES:
                    if name not in aliases:
                        aliases.append(name)

                for alias in aliases:
                    try:
                        result = hwp.RegisterModule("FilePathCheckDLL", alias)
                        if result is False or result == 0:
                            module_errors.append(
                                f"{alias}: RegisterModule returned {result!r}"
                            )
                            continue
                        # 레지스트리+DLL 사전 준비가 된 경우에만 "완전 성공" (팝업 억제 기대)
                        if prep_ok:
                            self.security_module_registered = True
                            self.security_module_error = None
                            logger.info(
                                f"한글 보안 모듈 등록 성공: alias={alias}, result={result!r}"
                            )
                        else:
                            self.security_module_registered = False
                            self.security_module_error = (
                                f"RegisterModule({alias}) 호출됨(result={result!r})이나 "
                                f"레지스트리/DLL 미준비: {prep_msg}"
                            )
                            logger.warning(self.security_module_error)
                        break
                    except Exception as module_error:
                        module_errors.append(f"{alias}: {module_error}")

                if (
                    not self.security_module_registered
                    and self.security_module_error is None
                ):
                    self.security_module_error = f"prep={prep_msg}; " + (
                        "; ".join(module_errors) or "알 수 없는 오류"
                    )
                    logger.warning(
                        "한글 보안 모듈 등록 실패 (파일 접근 시 '모두 허용' 창이 뜰 수 있음): "
                        f"{self.security_module_error}"
                    )

                hwp.SetMessageBoxMode(self.message_box_mode)
                time.sleep(0.2)
                after_pids = _snapshot_hwp_pids()
                fail_count, fail_msg = get_snapshot_health()
                self.snapshot_unreliable = fail_count > 0 and not after_pids and not before_pids
                # 차집합만으로는 같은 시간 창에 사용자가 직접 연 한글도 섞일 수 있다.
                # COM(DcomLaunch)이 띄운 프로세스만 소유로 확정한다.
                self.owned_pids, foreign_pids = select_com_launched_pids(
                    after_pids - before_pids, allow_unknown=False
                )
                if foreign_pids:
                    logger.warning(
                        "변환 시작 중 새로 실행된 한글 중 앱이 띄우지 않은 프로세스는 "
                        f"추적에서 제외합니다: {sorted(foreign_pids)}"
                    )
                self.is_initialized = True
                logger.info(f"한글 연결 성공: {progid}")
                if self.snapshot_unreliable:
                    detail = f" ({fail_msg})" if fail_msg else ""
                    self.process_tracking_warning = (
                        "한글 프로세스 스냅샷(Toolhelp) 수집에 실패했습니다"
                        f"{detail}. 강제 종료와 창 전면화 범위가 제한될 수 있습니다."
                    )
                    logger.warning(self.process_tracking_warning)
                elif self.owned_pids:
                    self.process_tracking_warning = None
                    logger.info(
                        f"앱 소유 한글 프로세스 추적: {sorted(self.owned_pids)}"
                    )
                else:
                    self.process_tracking_warning = (
                        "새로 생성된 한글 프로세스를 추적하지 못했습니다. "
                        "강제 종료는 비활성화됩니다. 변환 전 다른 한글 창을 닫으면 추적이 안정됩니다."
                    )
                    logger.info(self.process_tracking_warning)
                # 메인 편집 창 숨김 + 보안/허용 팝업만 전면화 (실패해도 연결 유지)
                self._suppress_hwp_ui_flash()
                return True

            except Exception as e:
                errors.append(f"{progid}: {str(e)}")
                self.hwp = None
                self.progid_used = None
                # Dispatch 는 성공했지만 이후 호출이 실패하면(강제 종료 직후 재연결 등)
                # 새로 뜬 한글 프로세스가 고아로 남으므로 이번 시도에서 생긴 PID 만 정리한다.
                orphan_pids, _foreign = select_com_launched_pids(
                    _snapshot_hwp_pids() - before_pids, allow_unknown=False
                )
                if orphan_pids:
                    logger.warning(
                        f"한글 연결 실패로 생성된 프로세스 정리: {sorted(orphan_pids)}"
                    )
                    self._terminate_hwp_pids(orphan_pids)
                continue

        error_detail = "\n".join(errors)
        if self._com_apartment_owned and pythoncom is not None:
            try:
                pythoncom.CoUninitialize()
            except Exception:
                pass
            self._com_apartment_owned = False
        raise Exception(f"한글 COM 객체 생성 실패\n\n시도한 ProgID:\n{error_detail}")

    def _try_set_xhw_windows_visible(self, visible: bool) -> bool:
        """XHwpWindows.Item(i).Visible 로 메인 창 표시 여부 설정 (버전 미지원 시 False)."""
        hwp = self.hwp
        if hwp is None:
            return False
        try:
            xwindows = getattr(hwp, "XHwpWindows", None)
            if xwindows is None:
                return False
            count_raw = getattr(xwindows, "Count", None)
            try:
                count = int(count_raw) if count_raw is not None else 1
            except (TypeError, ValueError):
                count = 1
            if count < 1:
                count = 1
            any_ok = False
            for index in range(count):
                try:
                    window = xwindows.Item(index)
                    window.Visible = visible
                    any_ok = True
                except Exception:
                    if index == 0:
                        return False
                    break
            return any_ok
        except Exception as e:
            logger.debug(f"XHwpWindows.Visible={visible} 실패(무시): {e}")
            return False

    def _suppress_hwp_ui_flash(self) -> None:
        """메인 편집 창 숨김 + 보안 대화상자 전면화 (best-effort, 변환 실패로 전파하지 않음).

        HWND 조작은 소유 PID가 있을 때만 수행한다.
        owned_pids 가 비어 있을 때 None 을 넘기면 전역 HWP 조작이 되므로 금지한다.
        COM XHwpWindows.Visible 은 현재 Dispatch 세션에만 적용된다.
        """
        try:
            self._try_set_xhw_windows_visible(False)
        except Exception as e:
            logger.debug(f"COM Visible=False 실패(무시): {e}")
        if not self.owned_pids:
            return
        try:
            from ...windows_integration import suppress_hwp_ui_flash

            # 빈 set 이 아니라 확정된 소유 PID 집합만 전달 (None=전역 금지)
            hidden, raised = suppress_hwp_ui_flash(set(self.owned_pids))
            if hidden or raised:
                logger.debug(
                    f"한글 UI 억제: hidden={hidden}, security_raised={raised}, "
                    f"pids={sorted(self.owned_pids)}"
                )
        except Exception as e:
            logger.debug(f"한글 UI 억제 실패(무시): {e}")

    def set_pdf_overwrite(self, overwrite: bool) -> None:
        self._overwrite_pdf_output = overwrite

    def set_auxiliary_overwrite(self, overwrite: bool) -> None:
        self._overwrite_auxiliary_output = overwrite

    def set_single_overwrite(self, overwrite: bool) -> None:
        self._overwrite_single_output = overwrite

    def convert_file(
        self,
        input_path,
        output_path,
        format_type="PDF",
        *,
        cancel_check: Any = None,
    ) -> tuple[bool, str | None]:
        """단일 파일 변환.

        cancel_check: 호출 시 취소 여부(bool)를 반환하는 콜백(선택).
        PDF 전략은 self.pdf_export_mode (saveas_first | print_to_pdf_ex_first).
        Open/SaveAs 블로킹 동안 소유 한글 프로세스의 「호환 문서」 확인 창에 자동으로 「계속」한다.
        """
        responder = self._compat_dialog_responder()
        with responder:
            try:
                return self._convert_file_impl(
                    input_path,
                    output_path,
                    format_type,
                    cancel_check=cancel_check,
                )
            finally:
                count = int(getattr(responder, "response_count", 0) or 0)
                if count:
                    self.compat_dialog_responses += count

    def _compat_dialog_responder(self) -> AbstractContextManager[Any]:
        if not self.auto_continue_compat_dialogs or not self.owned_pids:
            # 소유 PID 미추적 시 다른 한글 세션 창을 건드리지 않는다.
            return nullcontext()
        try:
            from ...windows_integration import HwpDialogAutoResponder

            return HwpDialogAutoResponder(lambda: set(self.owned_pids))
        except Exception as e:
            logger.debug(f"확인 창 자동 응답기 생성 실패(무시): {e}")
            return nullcontext()

    def _convert_file_impl(
        self,
        input_path,
        output_path,
        format_type="PDF",
        *,
        cancel_check: Any = None,
    ) -> tuple[bool, str | None]:
        hwp = self.hwp
        if not self.is_initialized or hwp is None:
            return False, "한글 객체가 초기화되지 않았습니다"
        self.connection_lost = False
        document_close_attempted = False

        def _cancelled() -> bool:
            if cancel_check is None:
                return False
            try:
                return bool(cancel_check())
            except Exception:
                return False

        try:
            # 산출물 검증용 논리 경로 (확장 접두 없는 Path)
            output_file = Path(str(output_path))
            format_key = str(format_type).upper()
            has_auxiliary = uses_auxiliary_artifacts(format_key)
            is_hancom_document = format_key in {"HWP", "HWPX"}
            self.last_created_files = []
            self.last_output_size = None
            self.last_output_mtime = None
            self.last_save_format = None
            self.last_export_method = None
            if is_hancom_document and os.path.lexists(output_file):
                return False, f"출력 경로에 이미 파일이 있습니다: {output_file.name}"
            previous_pdf = _snapshot_file(output_file) if format_key == "PDF" else None
            if previous_pdf is not None and not self._overwrite_pdf_output:
                return False, f"출력 경로에 이미 파일이 있습니다: {output_file.name}"
            input_open_candidates = com_path_candidates(input_path)
            output_save_candidates = com_path_candidates(output_file)

            # 일부 환경에서 Open 직전 재등록이 파일 경로 승인 훅을 안정화함
            try:
                alias = SECURITY_MODULE_ALIAS
                hwp.RegisterModule("FilePathCheckDLL", alias)
            except Exception as re_reg_error:
                logger.debug(
                    f"Open 전 RegisterModule 재호출 실패(무시): {re_reg_error}"
                )

            if _cancelled():
                return False, "사용자 취소"

            open_result: object = False
            opened = False
            for input_str in input_open_candidates:
                if _cancelled():
                    return False, "사용자 취소"
                open_result = hwp.Open(input_str, "", self.open_args)
                if not is_com_failure_result(open_result):
                    opened = True
                    if input_str != input_open_candidates[0]:
                        logger.debug(f"Open 확장/대체 경로 성공: {input_str}")
                    break
                logger.debug(f"Open 실패 후보: {input_str!r} → {open_result!r}")
            if not opened:
                try:
                    hwp.Clear(option=1)
                except Exception:
                    pass
                return False, _open_failure_message(open_result)
            time.sleep(DOCUMENT_LOAD_DELAY)
            # Open 후 메인 창이 다시 뜰 수 있어 best-effort 재숨김
            self._suppress_hwp_ui_flash()

            if _cancelled():
                try:
                    hwp.Clear(option=1)
                except Exception:
                    pass
                return False, "사용자 취소"

            format_info = FORMAT_TYPES.get(format_key, FORMAT_TYPES["PDF"])
            save_format_candidates = format_info.save_format_candidates
            self.last_save_format = save_format_candidates[0]

            # PDF·이미지: 문서에 남은 모아찍기 등 인쇄설정을 1쪽씩으로 best-effort 리셋
            # (원본 디스크 파일은 저장하지 않음. 실패해도 변환은 계속)
            if uses_print_settings_control(format_key):
                try:
                    if apply_default_print_settings(hwp):
                        logger.debug(f"인쇄 설정 리셋 적용: format={format_key}")
                    else:
                        logger.debug(
                            f"인쇄 설정 리셋 미적용(무시): format={format_key}"
                        )
                except Exception as print_reset_error:
                    logger.debug(f"인쇄 설정 리셋 예외(무시): {print_reset_error}")

            save_error = None
            before_artifacts = _snapshot_artifacts(output_file, format_type)
            if format_key in IMAGE_ARTIFACT_FORMATS and before_artifacts and not self._overwrite_auxiliary_output:
                raise FileExistsError(f"출력 경로에 이미 이미지가 있습니다: {output_file.name}")

            def _cleanup_failed_artifacts() -> None:
                removed, cleanup_warnings = remove_new_attempt_artifacts(
                    before_artifacts, output_file, format_type
                )
                if removed:
                    logger.warning(
                        "실패한 변환 산출물 정리: %s",
                        ", ".join(str(path) for path in removed),
                    )
                for warning in cleanup_warnings:
                    logger.warning(warning)

            exported = False
            published: list[Path] | None = None
            staged_output: Path | None = None
            pdf_mode = normalize_pdf_export_mode(self.pdf_export_mode)

            def _try_print_to_pdf(paths: list[str]) -> bool:
                """PrintToPDFEx/RunToPDF (물리 Print Execute 없음)."""
                if _cancelled():
                    return False
                for output_str in paths:
                    if _cancelled():
                        return False
                    try:
                        ok, method = try_export_pdf_via_print_to_pdf_ex(
                            hwp,
                            output_str,
                            cancel_check=cancel_check,
                        )
                        if ok:
                            self.last_save_format = "PDF"
                            self.last_export_method = method
                            logger.debug(
                                f"PrintToPDF 경로 성공: method={method}, path={output_str}"
                            )
                            return True
                    except Exception as pdf_ex_error:
                        logger.debug(
                            f"PrintToPDF 경로 예외 ({output_str}): {pdf_ex_error}"
                        )
                return False

            def _try_saveas(
                paths: list[str] = output_save_candidates,
                *,
                isolated_root: Path | None = None,
                verify_output: Path | None = None,
            ) -> bool:
                nonlocal save_error, staged_output
                # savesametime 우회 검사는 SaveAs가 실제로 쓴 경로를 봐야 한다.
                # 단일 파일 스테이징 시에는 임시 파일을 검증한다.
                verify_target = verify_output if verify_output is not None else output_file
                errors: list[str] = []
                attempt_number = 0
                attempts: list[tuple[str, tuple[str, ...]]] = [
                    (EXPORT_METHOD_SAVEAS_2, ()),
                    (EXPORT_METHOD_SAVEAS_3, ("",)),
                ]
                if (
                    self.try_savesametime
                    and self.auto_continue_compat_dialogs
                    and format_key in {"DOCX", "RTF"}
                ):
                    attempts.insert(
                        0, (EXPORT_METHOD_SAVEAS_3_SAVESAMETIME, ("savesametime:true",))
                    )
                for format_name in save_format_candidates:
                    for path_index, output_str in enumerate(paths):
                        for method, options in attempts:
                            if _cancelled():
                                return False
                            attempt_output = None
                            if isolated_root is not None:
                                attempt_dir = isolated_root / str(attempt_number)
                                attempt_number += 1
                                attempt_dir.mkdir()
                                name = f"o.{format_key.lower()}" if is_hancom_document else output_file.name
                                attempt_output = attempt_dir / name
                                candidates = com_path_candidates(attempt_output)
                                if path_index >= len(candidates):
                                    continue
                                output_str = candidates[path_index]
                            bypass_compat = method == EXPORT_METHOD_SAVEAS_3_SAVESAMETIME
                            previous = _snapshot_file(verify_target) if bypass_compat else None
                            try:
                                save_result = hwp.SaveAs(output_str, format_name, *options)
                                if is_com_failure_result(save_result):
                                    raise RuntimeError(
                                        f"SaveAs returned failure: {save_result!r}"
                                    )
                                if is_hancom_document and attempt_output is not None:
                                    error = validate_document_signature(attempt_output, format_key)
                                    if error:
                                        if format_key == "HWP" and not attempt_output.exists() and any(
                                            path.suffix.lower() == ".hwpx"
                                            for path in attempt_output.parent.iterdir()
                                        ):
                                            error = f"HWP 대신 HWPX 파일이 생성되었습니다. {output_file.name}"
                                        raise ValueError(error)
                                if bypass_compat:
                                    after = _snapshot_file(verify_target)
                                    if after is None or after.size <= 0 or after == previous:
                                        raise RuntimeError("SaveAs returned without updating the output")
                            except Exception as exc:
                                if is_com_disconnect_error(exc):
                                    raise
                                detail = f"{format_name} {output_str} ({method}): {exc}"
                                errors.append(detail)
                                logger.debug(detail)
                                continue
                            self.last_save_format = format_name
                            self.last_export_method = method
                            staged_output = attempt_output
                            return True
                save_error = "; ".join(errors) if errors else "SaveAs 실패"
                if format_key == "HWP":
                    logger.warning(f"HWP SaveAs 실패, GetTextFile 폴백 대상: {save_error}")
                else:
                    logger.error(f"모든 SaveAs 방식 실패: {save_error}")
                return False

            def _recover_hwp(staged: Path) -> bool:
                nonlocal save_error
                try:
                    encoded = hwp.GetTextFile("HWP", "")
                    if not isinstance(encoded, str):
                        raise ValueError("한글이 Base64 문자열을 반환하지 않았습니다.")
                    normalized = "".join(encoded.split()).rstrip("\0")
                    staged.write_bytes(base64.b64decode(normalized, validate=True))
                    if not is_valid_hwp5_file(staged):
                        raise ValueError("HWP 5 구조 검사 실패")
                except Exception as exc:
                    if is_com_disconnect_error(exc):
                        raise
                    save_error = f"{save_error or 'SaveAs 실패'} / GetTextFile: {exc}"
                    return False
                self.last_save_format = "HWP"
                self.last_export_method = EXPORT_METHOD_GET_TEXT_FILE_HWP
                return True

            if format_key == "PDF":
                engines = [(_try_saveas, "save.pdf"), (_try_print_to_pdf, "print.pdf")]
                if pdf_mode == PDF_EXPORT_PRINT_TO_PDF_EX_FIRST:
                    engines.reverse()
                with TemporaryDirectory(
                    prefix=COM_STAGING_PREFIX, dir=output_file.parent, ignore_cleanup_errors=True
                ) as temp_dir:
                    for export, name in engines:
                        if _cancelled():
                            break
                        staged = Path(temp_dir) / name
                        if not export(com_path_candidates(staged)):
                            continue
                        staged_snapshot = _snapshot_file(staged)
                        if staged_snapshot is None:
                            continue
                        if staged_snapshot.size == 0:
                            save_error = f"출력 파일이 비어 있습니다: {output_file.name}"
                            continue
                        if not is_valid_pdf_file(staged):
                            save_error = f"유효한 PDF가 아닙니다 (매직/크기 검사 실패): {output_file.name}"
                            continue
                        if _cancelled():
                            break
                        if _snapshot_file(output_file) != previous_pdf:
                            raise FileExistsError(f"변환 중 출력 경로가 변경되었습니다. {output_file.name}")
                        if previous_pdf is not None:
                            staged.replace(output_file)
                        elif os.name == "nt":
                            staged.rename(output_file)
                        else:
                            os.link(staged, output_file)
                        exported = True
                        break
                    if not exported and save_error is None:
                        if previous_pdf is not None:
                            save_error = f"출력 파일이 갱신되지 않았습니다: {output_file.name}"
                        else:
                            save_error = f"유효한 PDF가 생성되지 않았습니다: {output_file.name}"
            elif is_hancom_document:
                with TemporaryDirectory(
                    prefix=COM_STAGING_PREFIX, dir=output_file.parent, ignore_cleanup_errors=True
                ) as temp_dir:
                    staging_root = Path(temp_dir)
                    try:
                        exported = _try_saveas(isolated_root=staging_root)
                        if not exported and format_key == "HWP" and not _cancelled():
                            staged_output = staging_root / ".get-text-file"
                            exported = _recover_hwp(staged_output)
                    finally:
                        # SaveAs로 열린 파일의 Windows 잠금을 해제한 뒤 이동·정리한다.
                        document_close_attempted = True
                        try:
                            hwp.Clear(option=1)
                        except Exception as exc:
                            logger.warning("임시 한글 문서 닫기 실패: %s", exc)
                    if exported and staged_output is not None and not _cancelled():
                        try:
                            if os.name == "nt":
                                staged_output.rename(output_file)
                            else:
                                os.link(staged_output, output_file)
                        except FileExistsError as exc:
                            raise FileExistsError(
                                f"변환 중 출력 경로에 파일이 생겼습니다: {output_file.name}"
                            ) from exc
                        published = [output_file]
                    exported = bool(published)
            elif has_auxiliary:
                with TemporaryDirectory(prefix=COM_STAGING_PREFIX, dir=output_file.parent, ignore_cleanup_errors=True) as temp_dir:
                    try:
                        exported = _try_saveas(isolated_root=Path(temp_dir))
                    except Exception as exc:
                        self.connection_lost = is_com_disconnect_error(exc)
                        raise
                    finally:
                        document_close_attempted = True
                        if not self.connection_lost:
                            try:
                                hwp.Clear(option=1)
                            except Exception as exc:
                                logger.warning("임시 문서 닫기 실패: %s", exc)
                    if exported and staged_output is not None and not _cancelled():
                        published = publish_auxiliary_output(
                            staged_output, output_file, format_key, before_artifacts,
                            overwrite=self._overwrite_auxiliary_output, canceled=_cancelled,
                        )
                    exported = bool(published)
            else:
                # E1: 단일 파일 형식(DOCX·RTF·ODT·TXT)도 최종 경로에 직접 쓰지 않고
                # 같은 볼륨의 임시 위치에 저장한 뒤 검증 후 한 번만 반영한다.
                previous_single = _snapshot_file(output_file)
                if previous_single is not None and not self._overwrite_single_output:
                    # Open 이후 분기라 문서가 열린 채 남지 않게 버리고 반환한다.
                    try:
                        hwp.Clear(option=1)
                    except Exception:
                        pass
                    return False, f"출력 경로에 이미 파일이 있습니다: {output_file.name}"
                with TemporaryDirectory(
                    prefix=COM_STAGING_PREFIX, dir=output_file.parent, ignore_cleanup_errors=True
                ) as temp_dir:
                    staged_single = Path(temp_dir) / f"staged{output_file.suffix}"
                    if _cancelled():
                        return False, "사용자 취소"
                    if not _try_saveas(
                        com_path_candidates(staged_single), verify_output=staged_single
                    ):
                        exported = False
                    else:
                        staged_snapshot = _snapshot_file(staged_single)
                        if staged_snapshot is None:
                            save_error = f"출력 파일이 생성되지 않았습니다: {output_file.name}"
                            exported = False
                        elif staged_snapshot.size == 0:
                            save_error = f"출력 파일이 비어 있습니다: {output_file.name}"
                            exported = False
                        elif _cancelled():
                            exported = False
                            save_error = "사용자 취소"
                        elif _snapshot_file(output_file) != previous_single:
                            raise FileExistsError(
                                f"변환 중 출력 경로에 파일이 생겼습니다: {output_file.name}"
                            )
                        else:
                            try:
                                if previous_single is not None:
                                    staged_single.replace(output_file)
                                elif os.name == "nt":
                                    staged_single.rename(output_file)
                                else:
                                    os.link(staged_single, output_file)
                            except FileExistsError as exc:
                                raise FileExistsError(
                                    f"변환 중 출력 경로에 파일이 생겼습니다: {output_file.name}"
                                ) from exc
                            published = [output_file]
                            exported = True

            if not exported:
                if not document_close_attempted:
                    try:
                        hwp.Clear(option=1)
                    except Exception:
                        pass
                if _cancelled():
                    return False, "사용자 취소"
                if format_key != "PDF" and not (is_hancom_document or has_auxiliary):
                    _cleanup_failed_artifacts()
                return False, save_error or "내보내기 실패"

            def _artifact_ok() -> tuple[bool, str | None, list[Path], Any]:
                after = _snapshot_artifacts(output_file, format_type) if published is None else {
                    path: snapshot for path in published if (snapshot := _snapshot_file(path)) is not None
                }
                primary = after.get(output_file)
                if not after:
                    return (
                        False,
                        f"출력 파일이 생성되지 않았습니다: {output_file.name}",
                        [],
                        None,
                    )
                if primary is not None and primary.size <= 0:
                    return (
                        False,
                        f"출력 파일이 비어 있습니다: {output_file.name}",
                        [],
                        None,
                    )
                changed = published if published is not None else _changed_artifacts(before_artifacts, after)
                if any(path not in after or after[path].size <= 0 for path in changed):
                    return False, f"출력 산출물을 확인할 수 없습니다: {output_file.name}", [], None
                if format_key == "HTML" and not any(
                    is_html_document(path, output_file) for path in changed
                ):
                    return False, f"HTML 본문이 생성되거나 갱신되지 않았습니다: {output_file.name}", [], None
                if not changed:
                    return (
                        False,
                        f"출력 파일이 새로 생성되거나 갱신되지 않았습니다: {output_file.name}",
                        [],
                        None,
                    )
                return True, None, changed, after

            ok, artifact_error, changed_files, after_artifacts = _artifact_ok()
            if not ok:
                if not document_close_attempted:
                    try:
                        hwp.Clear(option=1)
                    except Exception:
                        pass
                if _cancelled():
                    return False, "사용자 취소"
                if format_key != "PDF" and not (is_hancom_document or has_auxiliary):
                    _cleanup_failed_artifacts()
                return False, artifact_error

            assert after_artifacts is not None
            representative = (
                output_file if output_file in changed_files else changed_files[0]
            )
            if format_key == "HTML":
                representative = next(path for path in changed_files if is_html_document(path, output_file))
            representative_snapshot = after_artifacts[representative]
            self.last_created_files = changed_files
            self.last_output_size = representative_snapshot.size
            try:
                self.last_output_mtime = representative.stat().st_mtime
            except OSError:
                self.last_output_mtime = (
                    representative_snapshot.mtime_ns / 1_000_000_000
                )

            if not document_close_attempted:
                try:
                    hwp.Clear(option=1)
                except Exception as clear_error:
                    # 산출물 검증까지 끝났으므로 문서 닫기 실패로 성공을 뒤집지 않는다.
                    logger.warning(f"변환 성공 후 문서 닫기 실패(무시): {clear_error}")

            return True, None

        except Exception as e:
            if is_com_disconnect_error(e):
                self.connection_lost = True
                logger.error(f"한글 COM 연결이 끊겼습니다 ({input_path}): {e}")
            error_msg = _with_document_access_hint(str(e))
            logger.error(f"변환 실패 ({input_path}): {error_msg}")
            if not document_close_attempted and not self.connection_lost:
                try:
                    hwp.Clear(option=1)
                except Exception:
                    pass

            return False, error_msg

    def has_owned_processes(self) -> bool:
        return bool(self.owned_pids)

    def is_alive(self) -> bool:
        """한글 COM 연결이 아직 쓸 수 있는지 (실행기가 즉시 재연결 여부를 판단할 때 사용).

        - 초기화되지 않았거나 마지막 호출에서 연결 끊김 HRESULT 가 나왔으면 False
        - 추적 중인 소유 PID 가 모두 사라졌으면 False (스냅샷 실패 시에는 판단하지 않음)
        """
        if not self.is_initialized or self.hwp is None:
            return False
        if self.connection_lost:
            return False
        if self.owned_pids and not self.snapshot_unreliable:
            live = _snapshot_hwp_pids()
            fail_count, _ = get_snapshot_health()
            if fail_count == 0 and not (self.owned_pids & live):
                return False
        return True

    def kill_owned_processes(self) -> bool:
        """앱이 새로 띄운 한글 프로세스만 강제 종료."""
        if not self.owned_pids:
            logger.warning("추적된 한글 프로세스가 없어 강제 종료를 수행하지 않습니다.")
            return False

        killed_any, remaining = self._terminate_hwp_pids(self.owned_pids)
        self.owned_pids = remaining
        return killed_any

    def _terminate_hwp_pids(self, pids: Iterable[int]) -> tuple[bool, set[int]]:
        """지정 PID 중 현재도 한글 이미지명인 프로세스만 강제 종료. (종료 여부, 남은 PID)"""
        # PID 재사용 방지를 위해 종료 직전 한글 이미지명 프로세스인지 재확인한다.
        live_hwp_pids = _snapshot_hwp_pids()
        killed_any = False
        remaining: set[int] = set()
        for pid in sorted(set(pids)):
            if pid not in live_hwp_pids:
                logger.warning(
                    f"PID={pid} 가 현재 한글 관련 프로세스가 아니거나 이미 종료되어 강제 종료를 건너뜁니다."
                )
                continue
            try:
                result = subprocess.run(
                    ["taskkill", "/PID", str(pid), "/F"],
                    stdout=subprocess.DEVNULL,
                    stderr=subprocess.DEVNULL,
                    check=False,
                    creationflags=_CREATE_NO_WINDOW,
                )
                if result.returncode == 0:
                    killed_any = True
                    logger.warning(
                        f"앱 소유 한글 프로세스를 강제 종료했습니다: PID={pid}"
                    )
                else:
                    remaining.add(pid)
                    logger.debug(
                        f"PID 종료 실패 또는 이미 종료됨: PID={pid}, code={result.returncode}"
                    )
            except Exception as e:
                remaining.add(pid)
                logger.error(f"PID 강제 종료 실패: PID={pid}, 오류={e}")
        return killed_any, remaining

    def cleanup(self) -> None:
        """정리. Quit() 후에도 끝나지 않은 소유 한글 프로세스는 강제 종료한다."""
        hwp = self.hwp
        previous_pids = set(self.owned_pids)
        if hwp is not None and self.is_initialized:
            try:
                # 1=hwpDiscard. 2(변경 시 저장)/3(무조건 저장)은 한글 2022 실측에서
                # 열린 원본 문서를 디스크에 저장하므로 사용하지 않는다.
                hwp.Clear(1)
            except Exception:
                pass

            try:
                hwp.Quit()
            except Exception:
                pass

            self.hwp = None
            self.is_initialized = False
            self.owned_pids.clear()
            self.process_tracking_warning = None
            self._reap_previous_processes(previous_pids)

        if self._com_apartment_owned and pythoncom is not None:
            try:
                pythoncom.CoUninitialize()
            except Exception:
                pass
            self._com_apartment_owned = False


    def _reap_previous_processes(self, pids: set[int]) -> None:
        """Quit() 이후에도 남은 이전 소유 프로세스를 정리해 추적 밖 고아가 되지 않게 한다."""
        if not pids:
            return
        deadline = time.monotonic() + CLEANUP_EXIT_WAIT_SECONDS
        remaining = pids & _snapshot_hwp_pids()
        while remaining and time.monotonic() < deadline:
            time.sleep(CLEANUP_EXIT_POLL_SECONDS)
            remaining = pids & _snapshot_hwp_pids()
        if remaining:
            logger.warning(f"Quit 후에도 종료되지 않은 앱 소유 한글 프로세스 정리: {sorted(remaining)}")
            self._terminate_hwp_pids(remaining)


def _with_document_access_hint(message: str) -> str:
    """암호·보호·권한 관련 안내를 메시지에 best-effort 로 붙인다."""
    hint = "(암호·보호된 문서이거나 접근이 제한된 파일일 수 있습니다. 암호를 해제한 뒤 다시 시도하세요.)"
    if hint in message:
        return message
    lowered = message.lower()
    tokens_ko = ("암호", "비밀번호", "패스워드", "보호", "권한")
    tokens_en = (
        "password",
        "passwd",
        "encrypted",
        "protected",
        "access denied",
        "permission",
    )
    if any(t in message for t in tokens_ko) or any(t in lowered for t in tokens_en):
        return f"{message} {hint}"
    return message


def _open_failure_message(open_result: object) -> str:
    base = f"문서 열기 실패: HWP Open이 실패를 반환했습니다 ({open_result!r})"
    return _with_document_access_hint(
        f"{base} 암호가 걸린 문서이면 해제 후 다시 시도하세요."
    )
