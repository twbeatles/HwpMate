from __future__ import annotations

import json
from pathlib import Path

import pytest

from hwpmate.constants import HWP_PERMISSION_HINT, PRINT_SETTINGS_NOTICE
from hwpmate.models import ConversionSummary, ConversionTask, PlannedConversion
from hwpmate.ui.dialogs import (
    PreflightDialog,
    ResultDialog,
    write_failed_list,
    write_results_csv,
    write_results_json,
)


def build_summary(tmp_path: Path) -> ConversionSummary:
    success = ConversionTask(
        tmp_path / "a.hwp",
        tmp_path / "a.pdf",
        status="성공",
        created_files=[tmp_path / "a.pdf"],
        output_size=123,
        output_mtime=1777777777.0,
        save_format="PDF",
        progid_used="Stub.Hwp",
    )
    failed = ConversionTask(
        tmp_path / "b.hwp",
        tmp_path / "b.pdf",
        status="실패",
        error="save failed",
        retry_count=1,
        backup_file=tmp_path / "backup" / "b.hwp",
        backup_error="",
    )
    skipped = ConversionTask(
        tmp_path / "c.hwpx",
        tmp_path / "c.hwpx",
        status="건너뜀",
        error="이미 HWPX 형식입니다.",
    )
    canceled = ConversionTask(
        tmp_path / "d.hwp", tmp_path / "d.pdf", status="취소됨", error="사용자 취소"
    )
    return ConversionSummary(
        format_type="PDF",
        tasks=[success, failed, skipped, canceled],
        warnings=["동일 형식 1개는 자동으로 건너뜁니다."],
        elapsed_seconds=1.25,
        progid_used="Stub.Hwp",
    )


def test_write_failed_list_only_contains_failed_entries(tmp_path: Path) -> None:
    summary = build_summary(tmp_path)
    output = tmp_path / "failed.txt"

    write_failed_list(output, summary.failed_tasks)
    text = output.read_text(encoding="utf-8")

    assert "b.hwp" in text
    assert "save failed" in text
    assert "c.hwpx" not in text
    assert not list(tmp_path.glob(".failed.txt.*.tmp"))


def test_write_results_csv_contains_all_statuses(tmp_path: Path) -> None:
    summary = build_summary(tmp_path)
    output = tmp_path / "results.csv"

    write_results_csv(output, summary)
    text = output.read_text(encoding="utf-8-sig")

    assert (
        "input_file,output_file,status,detail,retry_count,backup_file,backup_error,created_files,output_size,output_mtime,save_format,export_method,progid_used"
        in text
    )
    assert "성공" in text
    assert "실패" in text
    assert "건너뜀" in text
    assert "취소됨" in text
    assert "backup/b.hwp" in text.replace("\\", "/")
    assert not list(tmp_path.glob(".results.csv.*.tmp"))


def test_preflight_dialog_includes_print_and_permission_notices(
    qapp, tmp_path: Path
) -> None:
    del qapp
    from PySide6.QtWidgets import QTextEdit

    input_file = tmp_path / "doc.hwp"
    input_file.write_text("x", encoding="utf-8")
    plan = PlannedConversion(
        format_type="PDF",
        same_location=True,
        output_path="",
        tasks=[ConversionTask(input_file, tmp_path / "doc.pdf")],
    )
    dialog = PreflightDialog(plan)
    body = "\n".join(widget.toPlainText() for widget in dialog.findChildren(QTextEdit))
    assert PRINT_SETTINGS_NOTICE in body
    assert HWP_PERMISSION_HINT in body
    dialog.close()


def test_preflight_dialog_truncates_large_detail_list(qapp, tmp_path: Path) -> None:
    del qapp
    from PySide6.QtWidgets import QTextEdit

    from hwpmate.constants import PREFLIGHT_DETAIL_MAX_TASKS

    tasks = []
    for i in range(PREFLIGHT_DETAIL_MAX_TASKS + 20):
        src = tmp_path / f"doc{i}.hwp"
        src.write_text("x", encoding="utf-8")
        tasks.append(ConversionTask(src, tmp_path / f"doc{i}.pdf"))

    plan = PlannedConversion(
        format_type="PDF",
        same_location=True,
        output_path="",
        tasks=tasks,
    )
    dialog = PreflightDialog(plan)
    body = "\n".join(widget.toPlainText() for widget in dialog.findChildren(QTextEdit))
    assert "생략" in body
    assert f"전체 {len(tasks)}개" in body
    dialog.close()


def test_write_results_json_contains_summary_and_tasks(tmp_path: Path) -> None:
    summary = build_summary(tmp_path)
    output = tmp_path / "results.json"

    write_results_json(output, summary)
    data = json.loads(output.read_text(encoding="utf-8"))

    assert data["summary"]["success_count"] == 1
    assert data["summary"]["failed_count"] == 1
    assert data["summary"]["skipped_count"] == 1
    assert data["summary"]["canceled_count"] == 1
    assert {task["status"] for task in data["tasks"]} == {
        "성공",
        "실패",
        "건너뜀",
        "취소됨",
    }
    failed = next(task for task in data["tasks"] if task["status"] == "실패")
    assert failed["retry_count"] == 1
    assert failed["backup_file"]
    success = next(task for task in data["tasks"] if task["status"] == "성공")
    assert success["created_files"] == [str(tmp_path / "a.pdf")]
    assert success["output_size"] == 123
    assert success["save_format"] == "PDF"
    assert not list(tmp_path.glob(".results.json.*.tmp"))


def test_preflight_offers_excluding_blocked_items(qapp, tmp_path: Path) -> None:
    """입력 1건이 없어도 나머지는 「문제 제외하고 시작」으로 진행할 수 있다."""
    del qapp
    from hwpmate.ui.dialogs.preflight import exclude_preflight_blocked_tasks

    good = tmp_path / "good.hwp"
    good.write_text("x", encoding="utf-8")
    missing = tmp_path / "missing.hwp"
    good_task = ConversionTask(good, tmp_path / "good.pdf")
    missing_task = ConversionTask(missing, tmp_path / "missing.pdf")
    plan = PlannedConversion(
        format_type="PDF", same_location=True, output_path="", tasks=[good_task, missing_task]
    )
    dialog = PreflightDialog(plan)

    assert dialog.start_button.isEnabled() is False
    assert dialog.exclude_button is not None
    dialog.exclude_button.click()

    assert [task for task, _ in dialog.excluded_tasks] == [missing_task]
    assert exclude_preflight_blocked_tasks(plan, dialog.excluded_tasks) == 1
    assert plan.tasks == [good_task]
    assert plan.skipped_tasks == [missing_task]
    assert missing_task.status == "건너뜀"
    assert "입력 파일 없음" in missing_task.detail
    dialog.close()


def test_preflight_has_no_exclude_option_when_every_item_is_blocked(qapp, tmp_path: Path) -> None:
    del qapp
    plan = PlannedConversion(
        format_type="PDF",
        same_location=True,
        output_path="",
        tasks=[ConversionTask(tmp_path / "missing.hwp", tmp_path / "missing.pdf")],
    )
    dialog = PreflightDialog(plan)

    assert dialog.start_button.isEnabled() is False
    assert dialog.exclude_button is None
    dialog.close()


def test_output_policy_label_prefers_explicit_note() -> None:
    plan = PlannedConversion(format_type="PDF", same_location=False, output_path="C:/out2")
    assert plan.output_policy_label == "C:/out2"
    plan.output_policy_note = "이전 변환과 같은 출력 경로"
    assert plan.output_policy_label == "이전 변환과 같은 출력 경로"


def test_preflight_filter_counts_reasons_and_paths(qapp, tmp_path: Path) -> None:
    """E4: 점검 필터 건수가 집계와 일치하고 차단 행에 사유·경로가 보인다."""
    del qapp
    good = tmp_path / "good.hwp"
    good.write_text("x", encoding="utf-8")
    missing = tmp_path / "missing.hwp"
    skipped = ConversionTask(
        tmp_path / "old.pdf",
        tmp_path / "old.pdf",
        status="건너뜀",
        error="이미 PDF 형식입니다.",
    )
    plan = PlannedConversion(
        format_type="PDF",
        same_location=True,
        output_path="",
        tasks=[
            ConversionTask(good, tmp_path / "good.pdf"),
            ConversionTask(missing, tmp_path / "missing.pdf"),
        ],
        skipped_tasks=[skipped],
    )
    dialog = PreflightDialog(plan)

    labels = [dialog._detail_filter.itemText(i) for i in range(dialog._detail_filter.count())]
    assert labels == ["전체 (3)", "변환 예정 (1)", "건너뜀 (1)", "차단됨 (1)"]
    assert dialog.filter_task_count("전체") == 3
    assert dialog.filter_task_count("변환 예정") == 1
    assert dialog.filter_task_count("건너뜀") == 1
    assert dialog.filter_task_count("차단됨") == 1

    blocked_text = dialog._build_detail_text(plan, "차단됨")
    assert "차단됨" in blocked_text
    assert "입력 파일 없음" in blocked_text
    assert str(tmp_path / "missing.pdf") in blocked_text
    ready_text = dialog._build_detail_text(plan, "변환 예정")
    assert "good.hwp" in ready_text
    assert "missing.hwp" not in ready_text
    dialog.close()


def test_result_filter_counts_paths_and_retry_guidance(
    qapp, tmp_path: Path
) -> None:
    """E4: 결과 필터 건수·표시 경로·실제 산출물·재시도 안내가 일치한다."""
    del qapp
    summary = build_summary(tmp_path)
    dialog = ResultDialog(summary)

    labels = [dialog._detail_filter.itemText(i) for i in range(dialog._detail_filter.count())]
    assert labels == ["전체 (4)", "성공 (1)", "실패 (1)", "건너뜀 (1)", "취소됨 (1)"]
    assert len(dialog._visible_tasks("전체")) == 4
    assert len(dialog._visible_tasks("성공")) == summary.success_count
    assert len(dialog._visible_tasks("실패")) == summary.failed_count

    success_task = summary.tasks[0]
    (tmp_path / "a.pdf").write_bytes(b"%PDF-1.4\n%%EOF\n")
    dialog._detail_filter.setCurrentIndex(1)
    assert dialog._current_category() == "성공"
    assert dialog._visible_output_paths() == [str(tmp_path / "a.pdf")]
    assert dialog._first_visible_artifact() == tmp_path / "a.pdf"
    assert success_task.output_file.name in dialog._detail_text.toPlainText()

    confirm = dialog._retry_confirm_text(list(summary.failed_tasks))
    assert str(tmp_path / "b.pdf") in confirm
    # ISSUE-006: 출력 폴더 설정 미적용이 안내에 그대로 드러난다.
    assert "출력 위치는 이전 경로 유지" in confirm
    dialog.close()


def test_result_retry_failed_confirms_before_callback(
    qapp, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """재시도 확인 대화상자에서 경로를 보여준 뒤에만 콜백을 호출한다."""
    del qapp
    from PySide6.QtWidgets import QMessageBox

    summary = build_summary(tmp_path)
    dialog = ResultDialog(summary)
    seen: dict = {}

    def fake_question(*args, **kwargs):
        seen["text"] = args[2]
        return QMessageBox.StandardButton.Ok

    monkeypatch.setattr(QMessageBox, "question", fake_question)
    called: list = []
    dialog._on_retry_failed = lambda failed: called.append(failed)
    dialog._retry_failed()

    assert str(tmp_path / "b.pdf") in seen["text"]
    assert "출력 위치는 이전 경로 유지" in seen["text"]
    assert len(called) == 1 and len(called[0]) == 1
    dialog.close()


def test_result_retry_failed_cancel_skips_callback(
    qapp, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """확인 취소 시 재시도 콜백을 호출하지 않는다."""
    del qapp
    from PySide6.QtWidgets import QMessageBox

    summary = build_summary(tmp_path)
    dialog = ResultDialog(summary)
    monkeypatch.setattr(
        QMessageBox,
        "question",
        lambda *args, **kwargs: QMessageBox.StandardButton.Cancel,
    )
    called: list = []
    dialog._on_retry_failed = lambda failed: called.append(failed)
    dialog._retry_failed()

    assert called == []
    dialog.close()


def test_result_detail_text_caps_large_lists(qapp, tmp_path: Path) -> None:
    """E4: 대량 목록은 상한까지만 표시하고 생략 규모를 명시한다."""
    del qapp
    tasks = [
        ConversionTask(tmp_path / f"d{i}.hwp", tmp_path / f"d{i}.pdf", status="성공")
        for i in range(210)
    ]
    summary = ConversionSummary(format_type="PDF", tasks=tasks)
    dialog = ResultDialog(summary)
    body = dialog._detail_text.toPlainText()
    assert "생략" in body
    assert "전체 210개" in body
    dialog.close()
