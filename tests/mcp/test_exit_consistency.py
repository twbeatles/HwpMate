"""E2 — MCP 변환 결과와 CLI 종료 상태 일치 (live 증명).

가짜 CLI를 실제 subprocess로 실행해 종료 코드와 리포트의 충돌·불일치를
검사한다. 충돌 시 작업을 성공으로 보고하지 않고, 집계된 성공 행은 산출물
검증에서 실제 파일로 확인한다.
"""

from __future__ import annotations

from pathlib import Path

import pytest

from hwpmate.mcp.config import McpConfig
from hwpmate.mcp.jobs import JobManager, JobRecord, wait_for_state
from hwpmate.mcp.planner_adapter import get_plan, preview_conversion
from hwpmate.mcp.schemas import CONFIRMATION_TOKEN
from hwpmate.mcp.validator import validate_job_outputs

FAKE = str(Path(__file__).parent / "fake_cli.py")


def _cfg(tmp_path: Path) -> McpConfig:
    return McpConfig.from_mapping(
        {
            "input_roots": [str(tmp_path / "in")],
            "output_roots": [str(tmp_path / "out")],
            "cli_executable": FAKE,
            "job_dir": str(tmp_path / "jobs"),
            "job_timeout_seconds": 60,
        }
    )


def _seed(tmp_path: Path, names: list[str]) -> Path:
    src = tmp_path / "in"
    src.mkdir(parents=True, exist_ok=True)
    for name in names:
        (src / name).write_bytes(b"dummy")
    return src


def _submit(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
    names: list[str],
    *,
    key: str = "k1",
) -> tuple[JobManager, JobRecord]:
    src = _seed(tmp_path, names)
    cfg = _cfg(tmp_path)
    manager = JobManager(cfg)
    out = str(tmp_path / "out")
    preview = preview_conversion(
        cfg, input_paths=[str(src)], format_type="PDF", output_dir=out
    )
    record = manager.submit(
        get_plan(preview["plan_id"]),
        confirmation=CONFIRMATION_TOKEN,
        idempotency_key=key,
    )
    done = wait_for_state(manager, record.job_id, timeout_seconds=60)
    return manager, done


def test_exit1_with_success_report_is_not_success(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """종료 코드 1 + 성공 리포트: 거짓 성공 금지, 성공 행은 유지."""
    monkeypatch.setenv("HWPMATE_FAKECLI_MODE", "exit1success")
    manager, done = _submit(tmp_path, monkeypatch, ["a.hwp"])
    assert done.state == "partially_failed"
    assert done.error is not None
    details = [item.get("detail", "") for item in done.items]
    assert any("CLI 비정상 종료" in detail for detail in details)
    # 집계 불변식: 성공·실패·건너뜀·취소 합계와 행 개수가 일치한다.
    total = (
        done.success_count
        + done.failed_count
        + done.skipped_count
        + done.canceled_count
    )
    assert total == len(done.items)
    assert done.success_count == 1
    assert done.failed_count == 1
    # 집계된 성공 행의 실제 파일은 검증에서 확인한다.
    result = validate_job_outputs(manager, done.job_id)
    assert result["verified"] >= 1


def test_mismatched_reports_are_not_aggregated(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """다른 입력·포맷, 건수 불일치, 빈 행, 허용 외 상태는 집계하지 않는다."""
    for mode in ("wronginput", "wrongformat", "extrarow", "norows", "badstatus"):
        monkeypatch.setenv("HWPMATE_FAKECLI_MODE", mode)
        _, done = _submit(tmp_path, monkeypatch, ["a.hwp"], key=f"k-{mode}")
        assert done.state == "failed", mode
        assert done.success_count == 0, mode
        assert done.failed_count == 1, mode
        assert len(done.items) == 1, mode
        assert "REPORT_MISMATCH" in done.items[0].get("detail", ""), mode


def test_success_row_without_outputs_fails_validation(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """성공 행에 파일 경로가 없으면 검증이 성공으로 끝나지 않는다."""
    monkeypatch.setenv("HWPMATE_FAKECLI_MODE", "nooutputs")
    manager, done = _submit(tmp_path, monkeypatch, ["a.hwp"])
    assert done.state == "succeeded"
    result = validate_job_outputs(manager, done.job_id)
    assert result["all_verified"] is False
    assert any(
        "출력 경로가 없습니다" in reason
        for entry in result["invalid"]
        for reason in entry["reasons"]
    )


def test_conflicting_report_warnings_are_not_aggregated(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """ISSUE-005: 충돌 리포트의 미검증 경고는 작업 기록에 붙지 않는다."""
    monkeypatch.setenv("HWPMATE_FAKECLI_MODE", "exit1success")
    monkeypatch.setenv("HWPMATE_FAKECLI_WARN", "untrusted-warning")
    _, done = _submit(tmp_path, monkeypatch, ["a.hwp"])
    assert done.state == "partially_failed"
    assert "untrusted-warning" not in done.warnings
    assert done.success_count == 1
    assert done.failed_count == 1


def test_nonzero_exit_without_counts_reports_exit_mismatch(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """G-2: 비정상 종료 + 전부 건너뜀은 CLI_EXIT_MISMATCH로 실패한다."""
    monkeypatch.setenv("HWPMATE_FAKECLI_MODE", "exit1skipped")
    _, done = _submit(tmp_path, monkeypatch, ["a.hwp"])
    assert done.state == "failed"
    assert done.error.get("code") == "CLI_EXIT_MISMATCH"
    assert done.success_count == 0
    assert done.failed_count == 0
    assert done.skipped_count == 1


def test_mixed_failure_counts_match_items(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """정상 성공과 실패가 섞이면 부분 실패이며 건수가 행과 일치한다."""
    monkeypatch.setenv("HWPMATE_FAKECLI_MODE", "ok")
    monkeypatch.setenv("HWPMATE_FAKECLI_FAIL_NAMES", "b.hwp")
    monkeypatch.setenv("HWPMATE_FAKECLI_WARN", "trusted-warning")
    _, done = _submit(tmp_path, monkeypatch, ["a.hwp", "b.hwp"])
    assert done.state == "partially_failed"
    # 일치하는 리포트의 경고는 그대로 집계된다(ISSUE-005 대조군).
    assert "trusted-warning" in done.warnings
    assert done.success_count == 1
    assert done.failed_count == 1
    total = (
        done.success_count
        + done.failed_count
        + done.skipped_count
        + done.canceled_count
    )
    assert total == len(done.items)
