"""Qt 비의존 작업 실행기 — GUI ConversionWorker 와 헤드리스 CLI 가 공유한다.

단일 작업: 백업 → 런타임 출력 경로 할당 → 출력 폴더 준비 → 입력 확인 → 변환(재시도) → 감사 필드.
"""

from __future__ import annotations

import time
from collections.abc import Callable
from dataclasses import dataclass
from pathlib import Path

from ...constants import MAX_RETRY_COUNT, RETRY_DELAY_SECONDS
from ...logging_config import get_logger
from ...models import ConversionTask, PlannedConversion
from ...services.artifact_policy import uses_auxiliary_artifacts
from ...services.hwp_print_settings import normalize_pdf_export_mode
from ...services.task_planner import TaskPlanner
from .backup import create_backup
from .protocol import ConverterEngine
from .summary import apply_converter_artifacts

logger = get_logger(__name__)

# 재순환 시 이전 한글 프로세스 종료 직후 Dispatch 가 실패할 수 있어 짧게 재시도한다.
RECYCLE_INITIALIZE_ATTEMPTS = 3
RECYCLE_INITIALIZE_DELAY_SECONDS = 1.5

StageCallback = Callable[[str], None]
StatusCallback = Callable[[str], None]
ReconnectCallback = Callable[[], None]


class EngineUnavailableError(RuntimeError):
    """한글 연결이 끊긴 뒤 재연결에도 실패해 남은 작업을 진행할 수 없음.

    현재 작업은 이미 실패로 표시되어 있고, warnings 에는 이 작업의 런타임 경고가 들어 있다.
    호출자는 fail_pending_tasks 로 나머지를 정리해야 한다.
    """

    def __init__(self, message: str, warnings: list[str]) -> None:
        super().__init__(message)
        self.warnings = warnings


@dataclass(frozen=True)
class TaskRunOptions:
    format_type: str
    overwrite: bool = False
    backup_enabled: bool = True
    backup_max_files_per_stem: int = 20
    retry_count: int = 1
    pdf_export_mode: str = "saveas_first"

    @classmethod
    def from_plan(cls, plan: PlannedConversion) -> TaskRunOptions:
        return cls(
            format_type=plan.format_type,
            overwrite=bool(plan.overwrite),
            backup_enabled=bool(plan.backup_enabled),
            backup_max_files_per_stem=int(
                getattr(plan, "backup_max_files_per_stem", 20) or 20
            ),
            retry_count=max(0, min(MAX_RETRY_COUNT, int(plan.retry_count))),
            pdf_export_mode=normalize_pdf_export_mode(
                getattr(plan, "pdf_export_mode", None)
            ),
        )


def _noop(_: str) -> None:
    return None


def _noop_reconnect() -> None:
    return None


def engine_connection_lost(converter: object) -> bool:
    """엔진이 is_alive() 를 제공하고 False 를 돌려주면 연결이 끊긴 것으로 본다."""
    probe = getattr(converter, "is_alive", None)
    if not callable(probe):
        return False
    try:
        return not bool(probe())
    except Exception as exc:
        logger.debug(f"엔진 상태 확인 실패(끊김으로 간주): {exc}")
        return True


def verify_claimed_artifacts(task: ConversionTask) -> str | None:
    """엔진이 보고한 산출물이 실제로 존재·비어 있지 않은지 확인한다.

    실제 HWPConverter 는 성공 시 항상 비어 있지 않은 산출물 목록을 보고하므로,
    보고된 파일이 없거나 비어 있으면 COM 성공 이후의 삭제·경쟁·중간 실패로 보고
    실패로 전환한다. 산출물을 보고하지 않는 엔진(구형 fake 포함)은 기존 신뢰를 유지한다.
    """
    claimed = [Path(path) for path in (task.created_files or [])]
    if not claimed:
        return None
    for path in claimed:
        try:
            if not path.is_file():
                return f"출력 산출물을 확인할 수 없습니다: {path.name}"
            if path.stat().st_size <= 0:
                return f"출력 산출물이 비어 있습니다: {path.name}"
        except OSError as exc:
            return f"출력 산출물을 확인할 수 없습니다: {path.name} ({exc})"
    return None


def execute_task(
    task: ConversionTask,
    converter: ConverterEngine,
    options: TaskRunOptions,
    *,
    planner: TaskPlanner,
    used_output_path_keys: set[str],
    cancel_check: Callable[[], bool],
    create_backup_fn: Callable[[Path], Path] | None = None,
    on_stage: StageCallback = _noop,
    on_status: StatusCallback = _noop,
    on_reconnected: ReconnectCallback = _noop_reconnect,
) -> list[str]:
    """작업 1건을 실행하고 task 상태를 갱신한다. 런타임 경고 목록을 반환.

    변환 실패 후 한글 연결이 끊긴 것으로 확인되면(프로세스 크래시 등) 작업당 한 번
    즉시 재연결하고 같은 파일을 다시 시도한다(재시도 횟수를 소모하지 않음).
    재연결에 실패하면 현재 작업을 실패로 표시하고 EngineUnavailableError 를 던진다.
    """
    runtime_warnings: list[str] = []
    backup = create_backup_fn or (
        lambda path: create_backup(path, max_files=options.backup_max_files_per_stem)
    )

    if options.backup_enabled:
        on_stage("백업 생성")
        try:
            task.backup_file = backup(task.input_file)
        except Exception as e:
            task.backup_error = str(e)
            message = f"백업 실패 (계속 진행): {task.input_file.name} ({e})"
            runtime_warnings.append(message)
            logger.warning(message)

    original_output = task.output_file
    on_stage("출력 경로 확인")
    if planner.allocate_output_path(
        task,
        used_path_keys=used_output_path_keys,
        overwrite=options.overwrite,
        format_type=options.format_type,
    ):
        warning = f"변환 직전 출력 충돌 감지로 경로 변경: {original_output} -> {task.output_file}"
        runtime_warnings.append(warning)
        logger.warning(warning)

    try:
        on_stage("출력 폴더 준비")
        task.output_file.parent.mkdir(parents=True, exist_ok=True)
    except Exception as e:
        task.status = "실패"
        task.error = f"폴더 생성 실패: {e}"
        return runtime_warnings

    if not task.input_file.exists():
        task.status = "실패"
        task.error = f"파일을 찾을 수 없음: {task.input_file.name}"
        logger.warning(f"파일 없음: {task.input_file}")
        return runtime_warnings

    task.status = "진행중"
    set_pdf_overwrite = getattr(converter, "set_pdf_overwrite", None)
    if options.format_type == "PDF" and callable(set_pdf_overwrite):
        set_pdf_overwrite(options.overwrite)
    set_auxiliary_overwrite = getattr(converter, "set_auxiliary_overwrite", None)
    if uses_auxiliary_artifacts(options.format_type) and callable(set_auxiliary_overwrite):
        set_auxiliary_overwrite(options.overwrite)
    set_single_overwrite = getattr(converter, "set_single_overwrite", None)
    if (
        options.format_type not in {"PDF", "HWP", "HWPX"}
        and not uses_auxiliary_artifacts(options.format_type)
        and callable(set_single_overwrite)
    ):
        set_single_overwrite(options.overwrite)
    success = False
    error: str | None = None
    reconnected = False
    attempt = 0
    while attempt <= options.retry_count:
        if cancel_check():
            break

        on_stage("COM 내보내기")
        success, error = converter.convert_file(
            task.input_file,
            task.output_file,
            options.format_type,
            cancel_check=cancel_check,
        )
        if success:
            apply_converter_artifacts(task, converter)
            break

        if not reconnected and not cancel_check() and engine_connection_lost(converter):
            reconnected = True
            on_stage("한글 재연결")
            on_status(f"한글 연결이 끊겨 다시 연결하는 중: {task.input_file.name}")
            logger.warning(f"한글 연결 끊김 감지, 재연결 시도: {task.input_file} ({error})")
            recycle_error = recycle_converter(converter, options)
            if recycle_error is not None:
                message = f"한글 연결이 끊긴 뒤 재연결에 실패했습니다: {recycle_error}"
                task.status = "실패"
                task.error = f"{error} ({message})" if error else message
                runtime_warnings.append(message)
                raise EngineUnavailableError(message, runtime_warnings)
            runtime_warnings.append(
                f"한글 연결이 끊겨 다시 연결했습니다: {task.input_file.name} (원래 오류: {error})"
            )
            on_reconnected()
            continue  # 같은 시도 번호로 다시 변환

        attempt += 1
        if attempt <= options.retry_count:
            on_stage("재시도 대기")
            task.retry_count += 1
            on_status(
                f"재시도 중: {task.input_file.name} ({task.retry_count}/{options.retry_count})"
            )
            time.sleep(RETRY_DELAY_SECONDS)

    if success:
        artifact_error = verify_claimed_artifacts(task)
        if artifact_error is not None:
            success = False
            error = artifact_error

    if success:
        task.status = "성공"
        task.error = None
    elif cancel_check():
        # 취소 요청 후 실패(또는 미완료)는 실패 대신 취소로 집계한다.
        detail = error.strip() if error else "사용자 취소"
        task.status = "취소됨"
        task.error = detail if detail == "사용자 취소" else f"사용자 취소 ({detail})"
    else:
        task.status = "실패"
        task.error = error
    return runtime_warnings


def recycle_converter(converter: ConverterEngine, options: TaskRunOptions) -> str | None:
    """한글 프로세스를 정리 후 재초기화한다. 실패 시 오류 메시지를 반환.

    컨버터가 COM apartment 를 직접 소유한 경우(CLI: initialize(manage_com_apartment=True))
    cleanup() 이 CoUninitialize 하므로 재초기화도 apartment 를 다시 열어야 한다.
    워커 스레드가 apartment 를 소유한 경우(GUI)는 그대로 둔다.
    """
    manage_com_apartment = bool(getattr(converter, "_com_apartment_owned", False))
    try:
        converter.cleanup()
    except Exception as e:
        logger.warning(f"재순환 정리 중 오류(계속): {e}")

    last_error: Exception | None = None
    for attempt in range(RECYCLE_INITIALIZE_ATTEMPTS):
        try:
            converter.initialize(manage_com_apartment=manage_com_apartment)
            if hasattr(converter, "pdf_export_mode"):
                converter.pdf_export_mode = options.pdf_export_mode
            return None
        except Exception as e:
            last_error = e
            logger.warning(
                f"한글 프로세스 재순환 초기화 실패 ({attempt + 1}/{RECYCLE_INITIALIZE_ATTEMPTS}): {e}"
            )
            if attempt + 1 < RECYCLE_INITIALIZE_ATTEMPTS:
                time.sleep(RECYCLE_INITIALIZE_DELAY_SECONDS)
    return str(last_error) if last_error is not None else "알 수 없는 오류"


def fail_pending_tasks(tasks: list[ConversionTask], message: str) -> int:
    """대기 중인 작업을 즉시 실패로 표시한다 (재순환 실패 등으로 더 진행할 수 없을 때)."""
    count = 0
    for task in tasks:
        if task.status == "대기":
            task.status = "실패"
            task.error = message
            count += 1
    return count


def compat_dialog_note(converter: object) -> str | None:
    count = int(getattr(converter, "compat_dialog_responses", 0) or 0)
    if count <= 0:
        return None
    return (
        f"한글 「호환 문서(배치가 변경될 수 있습니다)」 확인 창 {count}회에 자동으로 「계속」했습니다. "
        "DOCX/RTF 등 호환 형식은 원본과 배치가 다를 수 있으니 결과를 확인해 주세요."
    )
