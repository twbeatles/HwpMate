from __future__ import annotations

import datetime
from collections.abc import Iterable, Sequence
from pathlib import Path

from ..constants import COM_STAGING_PREFIX, FORMAT_TYPES, MAX_FILENAME_COUNTER, SUPPORTED_EXTENSIONS
from ..logging_config import get_logger
from ..models import ConversionTask, PlannedConversion
from ..path_utils import (
    canonicalize_path,
    check_write_permission,
    is_path_length_risky,
    iter_supported_files,
    summarize_scan_errors,
)
from .artifact_policy import (
    artifact_key,
    existing_artifact_conflicts,
    is_protected_source_path,
)

logger = get_logger(__name__)


class TaskPlanner:
    def preview_allowed_extensions(self, format_type: str) -> Iterable[str]:
        output_ext = FORMAT_TYPES[format_type]["ext"].lower()
        if output_ext in SUPPORTED_EXTENSIONS:
            return [ext for ext in SUPPORTED_EXTENSIONS if ext != output_ext]
        return SUPPORTED_EXTENSIONS

    def build_tasks(
        self,
        *,
        is_folder_mode: bool,
        format_type: str,
        folder_path: str,
        include_sub: bool,
        same_location: bool,
        output_path: str,
        overwrite: bool = False,
        file_paths: Sequence[str],
        backup_enabled: bool = True,
        retry_count: int = 1,
        backup_max_files_per_stem: int = 20,
        pdf_export_mode: str = "saveas_first",
        folder_file_paths: Sequence[str] | None = None,
        folder_scan_warning: str = "",
        auto_continue_compat_dialog: bool = True,
        allow_missing_output: bool = False,
    ) -> PlannedConversion:
        tasks: list[ConversionTask] = []
        skipped_tasks: list[ConversionTask] = []
        warnings: list[str] = []
        format_info = FORMAT_TYPES[format_type]
        output_ext = format_info["ext"]

        if is_folder_mode:
            collect_start_path = folder_path.strip()
            if not collect_start_path:
                raise ValueError("폴더를 선택하세요.")

            folder = Path(canonicalize_path(collect_start_path))
            if not folder.exists():
                raise ValueError("폴더가 존재하지 않습니다.")
            if not folder.is_dir():
                raise ValueError("폴더 경로가 올바르지 않습니다.")

            if folder_file_paths is not None:
                # 미리보기 스캔 캐시를 재사용해 UI 스레드 전체 재스캔을 피한다.
                input_files = [
                    Path(canonicalize_path(str(p)))
                    for p in folder_file_paths
                    if str(p).strip()
                ]
                logger.debug(f"폴더 작업 수집(캐시): {len(input_files)}개")
            else:
                scan_errors: list[OSError] = []
                allowed_exts: set[str] = set(SUPPORTED_EXTENSIONS)
                input_files = [
                    Path(canonicalize_path(str(p)))
                    for p in iter_supported_files(
                        folder,
                        include_sub=include_sub,
                        allowed_exts=allowed_exts,
                        on_error=scan_errors.append,
                    )
                ]
                logger.debug(f"폴더 작업 수집(재스캔): {len(input_files)}개")
                folder_scan_warning = summarize_scan_errors(scan_errors)

            if folder_scan_warning:
                warnings.append(folder_scan_warning)
            if not input_files:
                raise ValueError("\n".join(["변환할 파일이 없습니다.", *warnings]))

            input_files = sorted(input_files, key=lambda p: str(p).lower())

            for input_file in input_files:
                if input_file.suffix.lower() == output_ext.lower():
                    skipped_tasks.append(
                        ConversionTask(
                            input_file=input_file,
                            output_file=input_file,
                            status="건너뜀",
                            error=f"이미 {format_type} 형식입니다.",
                        )
                    )
                    continue

                if same_location:
                    output_file = input_file.parent / (input_file.stem + output_ext)
                else:
                    output_folder_text = output_path.strip()
                    if not output_folder_text:
                        raise ValueError("출력 폴더를 선택하세요.")
                    output_folder = Path(output_folder_text)
                    if not output_folder.exists():
                        if not allow_missing_output:
                            raise ValueError(
                                f"출력 폴더가 존재하지 않습니다: {output_folder}"
                            )
                        # ISSUE-002: 작업 루프 안이라 폴더당 1회만 경고한다.
                        missing_note = (
                            f"출력 폴더가 없습니다(실행 시 생성): {output_folder}"
                        )
                        if missing_note not in warnings:
                            warnings.append(missing_note)

                    try:
                        rel_path = input_file.relative_to(folder)
                        output_file = (
                            output_folder
                            / rel_path.parent
                            / (input_file.stem + output_ext)
                        )
                    except ValueError:
                        # 캐시 경로가 선택 폴더 트리 밖으로 해석되면 flat 저장 + 경고
                        output_file = output_folder / (input_file.stem + output_ext)
                        warnings.append(
                            f"폴더 밖 경로로 보여 출력 하위 구조를 유지하지 않습니다: {input_file.name}"
                        )

                tasks.append(
                    ConversionTask(input_file=input_file, output_file=output_file)
                )

            if skipped_tasks:
                warnings.append(
                    f"동일 형식 {len(skipped_tasks)}개는 자동으로 건너뜁니다."
                )
            self._append_output_warnings(tasks, warnings, same_location=same_location, format_type=format_type)

            return PlannedConversion(
                format_type=format_type,
                same_location=same_location,
                output_path=output_path.strip(),
                overwrite=overwrite,
                backup_enabled=backup_enabled,
                retry_count=retry_count,
                backup_max_files_per_stem=backup_max_files_per_stem,
                pdf_export_mode=pdf_export_mode,
                auto_continue_compat_dialog=auto_continue_compat_dialog,
                tasks=tasks,
                skipped_tasks=skipped_tasks,
                warnings=warnings,
            )

        if not file_paths:
            raise ValueError("파일을 추가하세요.")

        for file_path in file_paths:
            input_file = Path(file_path)
            if input_file.suffix.lower() == output_ext.lower():
                skipped_tasks.append(
                    ConversionTask(
                        input_file=input_file,
                        output_file=input_file,
                        status="건너뜀",
                        error=f"이미 {format_type} 형식입니다.",
                    )
                )
                continue

            if same_location:
                output_file = input_file.parent / (input_file.stem + output_ext)
            else:
                output_folder_text = output_path.strip()
                if not output_folder_text:
                    raise ValueError("출력 폴더를 선택하세요.")
                output_folder = Path(output_folder_text)
                if not output_folder.exists():
                    if not allow_missing_output:
                        raise ValueError(f"출력 폴더가 존재하지 않습니다: {output_folder}")
                    # ISSUE-002: 작업 루프 안이라 폴더당 1회만 경고한다.
                    missing_note = (
                        f"출력 폴더가 없습니다(실행 시 생성): {output_folder}"
                    )
                    if missing_note not in warnings:
                        warnings.append(missing_note)
                output_file = output_folder / (input_file.stem + output_ext)

            tasks.append(ConversionTask(input_file=input_file, output_file=output_file))

        if skipped_tasks:
            warnings.append(f"동일 형식 {len(skipped_tasks)}개는 자동으로 건너뜁니다.")
        self._append_output_warnings(tasks, warnings, same_location=same_location, format_type=format_type)

        return PlannedConversion(
            format_type=format_type,
            same_location=same_location,
            output_path=output_path.strip(),
            overwrite=overwrite,
            backup_enabled=backup_enabled,
            retry_count=retry_count,
            backup_max_files_per_stem=backup_max_files_per_stem,
            pdf_export_mode=pdf_export_mode,
            auto_continue_compat_dialog=auto_continue_compat_dialog,
            tasks=tasks,
            skipped_tasks=skipped_tasks,
            warnings=warnings,
        )

    def resolve_output_conflicts(
        self,
        tasks: list[ConversionTask],
        overwrite: bool,
        format_type: str | None = None,
    ) -> int:
        used_path_keys: set[str] = set()
        renamed_count = 0

        for task in tasks:
            if self.allocate_output_path(
                task,
                used_path_keys=used_path_keys,
                overwrite=overwrite,
                format_type=format_type,
            ):
                renamed_count += 1

        return renamed_count

    def allocate_output_path(
        self,
        task: ConversionTask,
        *,
        used_path_keys: set[str],
        overwrite: bool,
        format_type: str | None,
    ) -> bool:
        """Allocate a collision-free output path and return whether it changed."""
        original_path = task.output_file
        batch_duplicate = artifact_key(original_path) in used_path_keys
        existing_conflict = self._blocks_output_path(
            original_path, overwrite, format_type
        )
        if not (batch_duplicate or existing_conflict):
            used_path_keys.add(artifact_key(task.output_file))
            return False

        counter = 1
        stem = original_path.stem
        ext = original_path.suffix
        parent = original_path.parent
        while counter <= MAX_FILENAME_COUNTER:
            new_name = f"{stem} ({counter}){ext}"
            new_path = parent / new_name
            exists_conflict = self._blocks_output_path(new_path, overwrite, format_type)
            batch_conflict = artifact_key(new_path) in used_path_keys
            if not exists_conflict and not batch_conflict:
                task.output_file = new_path
                break
            counter += 1
        else:
            fallback_counter = 1
            while True:
                timestamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S_%f")
                suffix = "" if fallback_counter == 1 else f"_{fallback_counter}"
                new_name = f"{stem}_{timestamp}{suffix}{ext}"
                new_path = parent / new_name
                exists_conflict = self._blocks_output_path(
                    new_path, overwrite, format_type
                )
                batch_conflict = artifact_key(new_path) in used_path_keys
                if not exists_conflict and not batch_conflict:
                    task.output_file = new_path
                    logger.warning(f"파일명 카운터 초과, 타임스탬프 사용: {new_name}")
                    break
                fallback_counter += 1

        task.conflict_original_output_file = original_path
        used_path_keys.add(artifact_key(task.output_file))
        logger.info(f"출력 경로 조정: {original_path} -> {task.output_file}")
        return True

    def _blocks_output_path(
        self,
        output_file: Path,
        overwrite: bool,
        format_type: str | None,
    ) -> bool:
        # 원본 한글 문서(.hwp/.hwpx)는 덮어쓰기 설정과 무관하게 절대 출력 대상으로 쓰지 않는다.
        # (예: 덮어쓰기 + HWP 변환에서 a.hwpx -> a.hwp 가 건너뛴 원본 a.hwp 를 교체하는 문제)
        if self._is_existing_protected_source(output_file):
            return True
        return (not overwrite) and self._has_existing_output_conflict(
            output_file, format_type
        )

    @staticmethod
    def _is_existing_protected_source(output_file: Path) -> bool:
        if not is_protected_source_path(output_file):
            return False
        try:
            return output_file.exists()
        except OSError:
            return True

    def _has_existing_output_conflict(
        self, output_file: Path, format_type: str | None
    ) -> bool:
        if format_type is None:
            return output_file.exists()
        return bool(existing_artifact_conflicts(output_file, format_type))

    def _append_output_warnings(
        self,
        tasks: list[ConversionTask],
        warnings: list[str],
        *,
        same_location: bool,
        format_type: str,
    ) -> None:
        staging_relative = {
            "PDF": Path("print.pdf"),
            "HWP": Path(".get-text-file"),
            "HWPX": Path("0", "o.hwpx"),
        }.get(format_type)
        if staging_relative is None:
            # ISSUE-003: 단일 파일 형식도 같은 볼륨 임시 위치에 스테이징하므로
            # 길이 추정에 포함한다 (실제 임시 파일명: staged+확장자).
            spec = FORMAT_TYPES.get(format_type)
            single_ext = spec.ext if spec is not None else ""
            if single_ext:
                staging_relative = Path(f"staged{single_ext}")
        if staging_relative is not None:
            count = sum(
                is_path_length_risky(task.output_file.parent / (COM_STAGING_PREFIX + "00000000") / staging_relative)
                for task in tasks
            )
            if count:
                warnings.append(f"임시 출력 경로가 긴 작업 {count}개가 있습니다. 변환이 실패하면 더 짧은 출력 폴더를 선택하세요.")
        if not same_location:
            return

        unwritable_dirs: list[Path] = []
        seen: set[str] = set()
        for task in tasks:
            parent = task.output_file.parent
            key = str(parent).lower()
            if key in seen:
                continue
            seen.add(key)
            if not check_write_permission(parent):
                unwritable_dirs.append(parent)

        if unwritable_dirs:
            preview = ", ".join(str(path) for path in unwritable_dirs[:3])
            suffix = (
                "" if len(unwritable_dirs) <= 3 else f" 외 {len(unwritable_dirs) - 3}개"
            )
            warnings.append(
                f"같은 위치 저장 대상 중 쓰기 권한을 확인하지 못한 폴더가 있습니다: {preview}{suffix}"
            )


def count_protected_source_renames(tasks: Iterable[ConversionTask]) -> int:
    """원본 한글 문서 보호로 출력 이름이 바뀐 작업 수 (경고 문구용)."""
    count = 0
    for task in tasks:
        original = task.conflict_original_output_file
        if original is not None and is_protected_source_path(original):
            count += 1
    return count
