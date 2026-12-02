"""변환 산출물 파일 스냅샷·변경 감지."""

from __future__ import annotations

import filecmp
import json
import os
import stat
from collections.abc import Callable
from dataclasses import dataclass
from pathlib import Path
from struct import error as StructError
from tempfile import mkdtemp

import olefile

from ...logging_config import get_logger
from ..artifact_policy import (
    MAX_AUXILIARY_SCAN_FILES,
    is_artifact_candidate,
    is_html_document,
    is_valid_hwpx_file,
    iter_candidate_artifact_paths,
)

logger = get_logger(__name__)

OLE2_MAGIC = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
HWP3_MAGIC = b"HWP Document File"
ZIP_MAGIC = b"PK\x03\x04"


def is_valid_hwp5_file(path: Path) -> bool:
    """HWP 5 CFB의 루트 FileHeader와 읽을 수 있는 DocInfo를 검사한다."""
    try:
        if path.stat().st_size < 512:
            return False
        with olefile.OleFileIO(str(path), raise_defects=olefile.DEFECT_INCORRECT) as ole:
            with ole.openstream("FileHeader") as stream:
                header = stream.read(257)
            if len(header) != 256 or header[:32].rstrip(b"\0") != HWP3_MAGIC:
                return False
            if header[35] != 5:
                return False
            size = ole.get_size("DocInfo")
            if size <= 0:
                return False
            with ole.openstream("DocInfo") as stream:
                stream.seek(0, 2)
                return stream.tell() == size
    except (OSError, TypeError, ValueError, IndexError, OverflowError, RecursionError, StructError):
        return False


def validate_document_signature(path: Path, format_type: str) -> str | None:
    """HWP/HWPX 산출물이 실제 대상 포맷 시그니처와 일치하는지 검사한다.

    한컴 업데이트 등으로 .hwp 저장 시 실제 내용이 HWPX(ZIP)로 기록되는 회귀를
    조기에 감지하기 위한 검증이며, 통과 시 None, 불일치 시 오류 메시지를 반환한다.
    """
    fmt = format_type.upper()
    if fmt not in {"HWP", "HWPX"}:
        return None
    try:
        with path.open("rb") as handle:
            header = handle.read(32)
    except OSError as exc:
        return f"출력 파일 시그니처를 읽을 수 없습니다: {path.name} ({exc})"

    if fmt == "HWP":
        if header.startswith(ZIP_MAGIC):
            return (
                f"유효한 HWP 문서가 아닙니다 (실제 형식이 HWPX/ZIP으로 저장됨): {path.name}"
            )
        if not (header.startswith(OLE2_MAGIC) or header.startswith(HWP3_MAGIC)):
            return f"유효한 HWP 문서가 아닙니다 (매직 시그니처 검사 실패): {path.name}"
        if header.startswith(OLE2_MAGIC) and not is_valid_hwp5_file(path):
            return f"유효한 HWP 5 문서가 아닙니다 (OLE2/FileHeader/DocInfo 검사 실패): {path.name}"
        return None

    if header.startswith(OLE2_MAGIC):
        return (
            f"유효한 HWPX 문서가 아닙니다 (실제 형식이 HWP/OLE2로 저장됨): {path.name}"
        )
    if not header.startswith(ZIP_MAGIC):
        return f"유효한 HWPX 문서가 아닙니다 (매직 시그니처 검사 실패): {path.name}"
    if not is_valid_hwpx_file(path):
        return f"유효한 HWPX 문서가 아닙니다 (ZIP/문서 구조 검사 실패): {path.name}"
    return None


@dataclass(frozen=True)
class _FileSnapshot:
    size: int
    mtime_ns: int
    ctime_ns: int


def _snapshot_file(path: Path) -> _FileSnapshot | None:
    try:
        stat = path.stat()
        if not path.is_file():
            return None
        return _FileSnapshot(
            size=stat.st_size,
            mtime_ns=stat.st_mtime_ns,
            ctime_ns=stat.st_ctime_ns,
        )
    except OSError:
        return None


def _iter_candidate_artifact_files(output_file: Path, format_type: str) -> list[Path]:
    return iter_candidate_artifact_paths(output_file, format_type)


def _snapshot_artifacts(
    output_file: Path, format_type: str, *, nested_limit: int | None = MAX_AUXILIARY_SCAN_FILES
) -> dict[Path, _FileSnapshot]:
    snapshots: dict[Path, _FileSnapshot] = {}
    for path in iter_candidate_artifact_paths(output_file, format_type, nested_limit=nested_limit):
        snapshot = _snapshot_file(path)
        if snapshot is not None:
            snapshots[path] = snapshot
    return snapshots


def _changed_artifacts(
    before: dict[Path, _FileSnapshot],
    after: dict[Path, _FileSnapshot],
) -> list[Path]:
    changed: list[Path] = []
    for path, snapshot in after.items():
        if snapshot.size <= 0:
            continue
        if before.get(path) != snapshot:
            changed.append(path)
    return sorted(changed, key=lambda p: str(p).lower())


def publish_auxiliary_output(
    staged_output: Path,
    output_file: Path,
    format_type: str,
    before: dict[Path, _FileSnapshot],
    *,
    overwrite: bool,
    canceled: Callable[[], bool],
) -> list[Path]:
    staged = _snapshot_artifacts(staged_output, format_type, nested_limit=None)
    if format_type == "HTML" and not any(is_html_document(path, staged_output) for path in staged):
        raise ValueError(f"HTML 본문이 생성되거나 갱신되지 않았습니다: {output_file.name}")
    if not staged or any(snapshot.size <= 0 for snapshot in staged.values()):
        raise ValueError(f"유효한 산출물이 생성되지 않았습니다: {output_file.name}")

    previous = before
    reused: list[Path] = []
    sources = sorted(staged)
    if format_type == "HTML":
        previous = {}
        sources = []
        for source in sorted(staged):
            target = output_file.parent / source.relative_to(staged_output.parent)
            if target not in before:
                sources.append(source)
                continue
            shared = target.parent == output_file.parent and not is_artifact_candidate(
                target, output_file, format_type, for_conflict=True
            )
            if shared:
                if (
                    target.resolve() == target.absolute()
                    and _snapshot_file(target) == before[target]
                    and filecmp.cmp(source, target, shallow=False)
                ):
                    reused.append(target)
                    continue
                raise FileExistsError(f"HTML 공유 리소스가 기존 파일과 충돌합니다: {target.name}")
            if not overwrite:
                raise FileExistsError(f"HTML 출력 경로에 이미 파일이 있습니다: {target.name}")
            previous[target] = before[target]
            sources.append(source)
    elif _snapshot_artifacts(output_file, format_type) != before:
        raise FileExistsError(f"변환 중 이미지 출력 경로가 변경되었습니다: {output_file.name}")

    if canceled():
        return []
    published = publish_artifacts(
        staged_output.parent, output_file.parent, sources, previous, canceled=canceled
    )
    return published + reused


def publish_artifacts(
    staged_root: Path,
    output_root: Path,
    staged: list[Path],
    previous: dict[Path, _FileSnapshot],
    *,
    canceled: Callable[[], bool],
) -> list[Path]:
    """Publish validated files and restore displaced outputs on a failed move."""
    backup = Path(mkdtemp(prefix=".hwpmate-output-backup-", dir=output_root))
    recovery_map = backup / "restore.json"
    displaced: dict[Path, Path] = {}
    published: dict[Path, _FileSnapshot | None] = {}
    created_dirs: list[Path] = []
    try:
        targets = {source: output_root / source.relative_to(staged_root) for source in staged}
        for target in dict.fromkeys((*previous, *targets.values())):
            for candidate in (target, *target.parents):
                if candidate == output_root:
                    break
                try:
                    info = candidate.lstat()
                except FileNotFoundError:
                    continue
                attributes = getattr(info, "st_file_attributes", 0)
                if stat.S_ISLNK(info.st_mode) or attributes & stat.FILE_ATTRIBUTE_REPARSE_POINT:
                    raise OSError(f"출력의 연결 경로를 교체할 수 없습니다: {candidate}")
        backup_paths = {target: backup / str(index) for index, target in enumerate(previous)}
        if backup_paths:
            with recovery_map.open("w", encoding="utf-8") as stream:
                json.dump(
                    {saved.name: str(target.absolute()) for target, saved in backup_paths.items()},
                    stream,
                    ensure_ascii=False,
                )
                stream.flush()
                os.fsync(stream.fileno())
        for target, snapshot in previous.items():
            if canceled():
                raise InterruptedError("사용자 취소")
            if _snapshot_file(target) != snapshot:
                raise FileExistsError(f"변환 중 출력 경로가 변경되었습니다: {target}")
            saved = backup_paths[target]
            target.replace(saved)
            displaced[target] = saved

        for source, target in targets.items():
            if canceled():
                raise InterruptedError("사용자 취소")
            missing_dirs: list[Path] = []
            for parent in target.parents:
                if parent == output_root or parent.exists():
                    break
                missing_dirs.append(parent)
            for parent in reversed(missing_dirs):
                parent.mkdir()
                created_dirs.append(parent)
            if os.name == "nt":
                source.rename(target)
            else:
                os.link(source, target)
            published[target] = _snapshot_file(target)
    except (OSError, KeyboardInterrupt) as exc:
        recovery_errors: list[str] = []
        for target in reversed(published):
            try:
                if target.exists() and _snapshot_file(target) != published[target]:
                    raise FileExistsError(f"복구 중 출력이 변경되었습니다: {target}")
                target.unlink(missing_ok=True)
            except OSError as error:
                recovery_errors.append(str(error))
        for target, saved in reversed(displaced.items()):
            try:
                if os.name == "nt":
                    saved.rename(target)
                else:
                    os.link(saved, target)
                    saved.unlink()
            except OSError as error:
                recovery_errors.append(str(error))
        for directory in reversed(created_dirs):
            try:
                directory.rmdir()
            except OSError:
                pass
        if recovery_errors:
            raise OSError(
                f"출력 복구가 일부 실패했습니다. 백업 위치 {backup} ({' / '.join(recovery_errors)})"
            ) from exc
        try:
            recovery_map.unlink(missing_ok=True)
            backup.rmdir()
        except OSError as error:
            logger.warning("출력 복구 후 임시 폴더 정리 실패: %s", error)
        raise

    try:
        for saved in displaced.values():
            saved.unlink()
        recovery_map.unlink(missing_ok=True)
        backup.rmdir()
    except OSError as exc:
        logger.warning("변환 완료 후 이전 출력 임시 백업 정리 실패: %s", exc)
    return list(published)


def remove_new_attempt_artifacts(
    before: dict[Path, _FileSnapshot],
    output_file: Path,
    format_type: str,
) -> tuple[list[Path], list[str]]:
    """Best-effort removal of artifacts created by a failed export attempt.

    Paths present before the attempt are never removed, even if an export
    changed them. This keeps cleanup safe when a converter ignored the
    application's overwrite policy.
    """
    after = _snapshot_artifacts(output_file, format_type)
    removed: list[Path] = []
    warnings: list[str] = []
    for path in sorted(after, key=lambda item: str(item).lower(), reverse=True):
        if path in before:
            continue
        try:
            path.unlink()
            removed.append(path)
        except OSError as exc:
            warnings.append(f"실패 산출물 정리 실패: {path} ({exc})")

    candidates = _iter_candidate_artifact_files(output_file, format_type)
    for path in sorted(candidates, key=lambda item: len(item.parts), reverse=True):
        if not path.is_dir():
            continue
        try:
            path.rmdir()
        except OSError:
            continue
    return removed, warnings
