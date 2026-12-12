"""산출물 검증 (구현 설계서 Phase 3).

job 결과에 기록된 출력 파일의 존재·크기·확장자·매직 서명을 확인한다.
원본과의 시각 동일성은 보증하지 않으며, PDF 페이지 수 검사는 하지 않는다.
읽기 전용이다.
"""

from __future__ import annotations

from pathlib import Path

from ..constants import FORMAT_TYPES
from ..services.artifact_policy import has_complete_pdf_markers, validate_document_signature
from .config import McpConfig
from .errors import McpError
from .jobs import TERMINAL_STATES, JobManager
from .schemas import ok_envelope

_HTML_EXTENSIONS = {".html", ".htm"}


def _signature_ok(format_type: str, head: bytes, text_head: str) -> tuple[bool, str]:
    fmt = format_type.upper()
    if fmt in ("DOCX", "ODT"):
        return (head.startswith(b"PK\x03\x04"), "ZIP 컨테이너 서명 없음")
    if fmt == "PNG":
        return (head.startswith(b"\x89PNG"), "PNG 서명 없음")
    if fmt == "JPG":
        return (head.startswith(b"\xff\xd8\xff"), "JPEG 서명 없음")
    if fmt == "BMP":
        return (head.startswith(b"BM"), "BMP 서명 없음")
    if fmt == "GIF":
        return (head.startswith(b"GIF8"), "GIF 서명 없음")
    if fmt == "RTF":
        return (text_head.lstrip().startswith("{\\rtf"), "RTF 헤더 없음")
    if fmt == "HTML":
        lowered = text_head.lower().lstrip("\ufeff \r\n\t")
        return (
            lowered.startswith(("<!doctype html", "<html")),
            "HTML 문서 구조를 확인하지 못함(경고 수준)",
        )
    if fmt == "TXT":
        return (True, "")
    return (True, "")


def _expected_ext(format_type: str) -> str:
    return str(FORMAT_TYPES[format_type.upper()]["ext"]).lower()


def validate_job_outputs(
    manager: JobManager, job_id: str, *, cfg: McpConfig | None = None
) -> dict:
    del cfg
    record = manager.get(job_id)
    if record.state not in TERMINAL_STATES:
        raise McpError(
            "JOB_NOT_DONE",
            f"아직 끝나지 않은 작업은 검증할 수 없습니다: {record.state}",
        )
    expected_ext = _expected_ext(record.format)
    format_type = record.format.upper()
    output_dir = getattr(record, "output_dir", "")
    root = Path(output_dir).resolve() if output_dir else None
    files: list[dict] = []
    for item in record.items:
        if str(item.get("status", "")) != "성공":
            continue
        outputs = [Path(str(output)) for output in item.get("outputs", []) or [] if output]
        if not outputs:
            files.append(
                {
                    "path": str(item.get("input", "")),
                    "verified": False,
                    "reasons": ["성공 항목에 출력 경로가 없습니다"],
                }
            )
            continue
        html_primary: set[Path] = set()
        if format_type == "HTML":
            roles = item.get("artifact_roles")
            if isinstance(roles, dict):
                html_primary = {path for path in outputs if roles.get(str(path)) == "primary"}
            else:
                # Older saved job results do not carry roles. The HTML body is
                # next to the requested output, above any nested resource files.
                depth = min((len(path.parts) for path in outputs), default=0)
                html_primary = {
                    path for path in outputs
                    if len(path.parts) == depth and path.suffix.lower() in _HTML_EXTENSIONS
                }
        for path in outputs:
            entry: dict = {"path": str(path), "verified": False, "reasons": []}
            files.append(entry)
            try:
                if root is not None and not path.resolve().is_relative_to(root):
                    entry["reasons"].append("출력 폴더 밖의 경로")
                    continue
                if format_type == "HTML" and not html_primary:
                    entry["reasons"].append("HTML 본문 없음")
                    continue
                if not path.is_file():
                    entry["reasons"].append("파일 없음")
                    continue
                size = path.stat().st_size
                if size <= 0:
                    entry["reasons"].append("빈 파일(0 bytes)")
                    continue
                if format_type == "HTML" and path not in html_primary:
                    entry.update(verified=True, size=size)
                    continue
                allowed_extensions = {expected_ext}
                if format_type == "HTML":
                    allowed_extensions = _HTML_EXTENSIONS
                elif format_type == "JPG":
                    allowed_extensions.add(".jpeg")
                if path.suffix.lower() not in allowed_extensions:
                    entry["reasons"].append(f"확장자 불일치(기대 {expected_ext})")
                    continue
                if format_type == "PDF":
                    ok, reason = has_complete_pdf_markers(path), "PDF 헤더 서명 또는 끝 표시(%%EOF) 검사 실패"
                elif format_type in {"HWP", "HWPX"}:
                    document_error = validate_document_signature(path, format_type)
                    ok, reason = document_error is None, document_error or ""
                else:
                    with path.open("rb") as handle:
                        head = handle.read(4096 if format_type == "HTML" else 16)
                    encoding = "utf-16" if head.startswith((b"\xff\xfe", b"\xfe\xff")) else "utf-8"
                    ok, reason = _signature_ok(format_type, head, head.decode(encoding, errors="replace"))
                if not ok:
                    entry["reasons"].append(reason)
                    continue
                entry.update(verified=True, size=size)
            except (OSError, RuntimeError, ValueError) as exc:
                entry["reasons"].append(f"검사 실패: {exc}")
    invalid = [entry for entry in files if not entry["verified"]]
    return ok_envelope(
        job_id=record.job_id,
        state=record.state,
        format=record.format,
        checked=len(files),
        verified=len(files) - len(invalid),
        invalid=invalid,
        all_verified=bool(files) and not invalid,
        verification_state="no_artifacts" if not files else "failed" if invalid else "verified",
    )
