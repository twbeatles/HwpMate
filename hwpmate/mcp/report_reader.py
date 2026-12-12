"""CLI --report JSON 파싱 (ConversionSummary.to_json_dict 형태).

성공 판정: 종료 코드 0 AND 유효한 report AND 실패·취소 0건.
report 누락·손상은 성공으로 보정하지 않는다.
"""

from __future__ import annotations

import json
import os
from pathlib import Path

from ..services.artifact_policy import is_html_document
from .errors import McpError

_REQUIRED_SUMMARY_KEYS = {
    "format_type",
    "total_requested",
    "success_count",
    "failed_count",
    "skipped_count",
    "canceled_count",
}


def read_cli_report(report_path: Path) -> dict:
    try:
        raw = report_path.read_text(encoding="utf-8")
    except OSError as exc:
        raise McpError(
            "REPORT_MISSING",
            f"CLI 결과 보고서를 읽을 수 없습니다: {report_path} ({exc})",
        ) from exc
    try:
        payload = json.loads(raw)
    except (ValueError, UnicodeError) as exc:
        raise McpError(
            "REPORT_MISSING", f"CLI 결과 보고서가 손상되었습니다: {report_path} ({exc})"
        ) from exc
    if not isinstance(payload, dict):
        raise McpError(
            "REPORT_MISSING", f"CLI 결과 보고서 형식이 올바르지 않습니다: {report_path}"
        )
    summary = payload.get("summary")
    tasks = payload.get("tasks")
    if not isinstance(summary, dict) or not isinstance(tasks, list):
        raise McpError(
            "REPORT_MISSING",
            f"CLI 결과 보고서에 summary/tasks가 없습니다: {report_path}",
        )
    missing = _REQUIRED_SUMMARY_KEYS - set(summary.keys())
    if missing:
        raise McpError(
            "REPORT_MISSING",
            f"CLI 결과 보고서에 필수 키가 없습니다({', '.join(sorted(missing))}): {report_path}",
        )
    items = []
    for task in tasks:
        if not isinstance(task, dict):
            continue
        created = task.get("created_files", [])
        outputs = list(created) if isinstance(created, list) else [str(created)]
        if not outputs:
            outputs = [str(task.get("output_file", ""))]
        item = {
                "input": str(task.get("input_file", "")),
                "outputs": [str(path) for path in outputs],
                "status": str(task.get("status", "")),
                "detail": str(task.get("detail", "")),
                "retry_count": task.get("retry_count", 0),
        }
        if summary.get("format_type") == "HTML":
            roles = task.get("artifact_roles")
            if not isinstance(roles, dict):
                target = Path(str(task.get("output_file", "")))
                roles = {
                    str(path): "primary" if is_html_document(Path(path), target) else "auxiliary"
                    for path in item["outputs"]
                }
            item["artifact_roles"] = roles
        items.append(item)
    return {
        "summary": {key: summary.get(key) for key in sorted(_REQUIRED_SUMMARY_KEYS)},
        "warnings": list(summary.get("warnings", []) or []),
        "items": items,
    }


_ALLOWED_STEP_STATUSES = frozenset({"성공", "실패", "건너뜀", "취소됨"})


def _normalize_input_key(value: object) -> str:
    try:
        return os.path.normcase(os.path.normpath(str(value)))
    except (OSError, ValueError):
        return str(value)


def check_step_report(
    report: dict, *, expected_input: str, expected_format: str
) -> str | None:
    """파일별 CLI 보고서를 예상 요청 1건과 대조한다.

    예상 입력·포맷·허용 상태·건수 합계가 맞을 때만 None을 반환한다.
    구버전 리포트의 선택 필드(warnings 등) 유무는 따지지 않는다.
    """
    summary = report.get("summary", {})
    if not isinstance(summary, dict):
        return "리포트 summary 형식이 올바르지 않습니다"
    actual_format = str(summary.get("format_type", "") or "").upper()
    if actual_format and actual_format != expected_format.upper():
        return (
            f"리포트 형식 불일치(예상 {expected_format.upper()}, "
            f"실제 {actual_format})"
        )
    items = report.get("items", [])
    if not isinstance(items, list) or not items:
        return "리포트에 작업 행이 없습니다"
    expected_key = _normalize_input_key(expected_input)
    if not any(
        isinstance(item, dict)
        and _normalize_input_key(item.get("input", "")) == expected_key
        for item in items
    ):
        return f"리포트에 요청 입력이 없습니다: {expected_input}"
    for item in items:
        if not isinstance(item, dict):
            continue
        status = str(item.get("status", ""))
        if status not in _ALLOWED_STEP_STATUSES:
            return f"리포트에 허용되지 않은 상태가 있습니다: {status!r}"

    def _count(key: str) -> int:
        try:
            return int(summary.get(key, 0) or 0)
        except (TypeError, ValueError):
            return -1

    counted = (
        _count("success_count")
        + _count("failed_count")
        + _count("skipped_count")
        + _count("canceled_count")
    )
    if counted != len(items):
        return f"리포트 건수 불일치(합계 {counted}, 행 {len(items)})"
    return None


def classify_job(returncode: int, report: dict) -> tuple[str, str | None]:
    """(상태, 에러코드) 반환. report 누락은 호출 전 처리된다."""
    summary = report["summary"]
    failed = int(summary.get("failed_count", 0) or 0)
    canceled = int(summary.get("canceled_count", 0) or 0)
    success = int(summary.get("success_count", 0) or 0)
    if returncode == 0 and failed == 0 and canceled == 0:
        return "succeeded", None
    if canceled > 0 and success == 0 and failed == 0:
        return "canceled", None
    if success > 0 and (failed > 0 or canceled > 0):
        return "partially_failed", None
    return "failed", None
