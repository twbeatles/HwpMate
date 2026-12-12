"""변환 결과 다이얼로그."""

from __future__ import annotations

import subprocess
from collections.abc import Callable
from datetime import datetime
from pathlib import Path

from PySide6.QtWidgets import (
    QApplication,
    QComboBox,
    QDialog,
    QFileDialog,
    QFrame,
    QGroupBox,
    QHBoxLayout,
    QLabel,
    QMessageBox,
    QPushButton,
    QTextEdit,
    QVBoxLayout,
    QWidget,
)

from PySide6.QtCore import Qt

from ...logging_config import get_logger
from ...models import ConversionSummary, ConversionTask
from .atomic_io import write_failed_list, write_results_csv, write_results_json

logger = get_logger(__name__)


class ResultDialog(QDialog):
    """변환 결과 다이얼로그"""

    def __init__(
        self,
        summary: ConversionSummary,
        parent: QWidget | None = None,
        *,
        on_retry_failed: Callable[[list[ConversionTask]], None] | None = None,
    ) -> None:
        super().__init__(parent)
        self.summary = summary
        self._on_retry_failed = on_retry_failed
        self.setWindowTitle("변환 결과")
        self.setMinimumSize(640, 480)
        self.setModal(True)

        layout = QVBoxLayout(self)
        layout.setSpacing(15)
        layout.setContentsMargins(25, 25, 25, 25)

        summary_frame = QFrame()
        summary_layout = QVBoxLayout(summary_frame)
        summary_layout.addWidget(
            self._make_heading(f"✅ 성공: {summary.success_count}개")
        )
        summary_layout.addWidget(QLabel(f"❌ 실패: {summary.failed_count}개"))
        summary_layout.addWidget(QLabel(f"⏭️ 건너뜀: {summary.skipped_count}개"))
        summary_layout.addWidget(QLabel(f"🛑 취소됨: {summary.canceled_count}개"))
        summary_layout.addWidget(QLabel(f"📄 전체 요청: {summary.total_requested}개"))
        if summary.elapsed_seconds is not None:
            summary_layout.addWidget(
                QLabel(f"⏱️ 소요 시간: {summary.elapsed_seconds:.1f}초")
            )
        layout.addWidget(summary_frame)

        if summary.warnings:
            warning_group = QGroupBox("경고")
            warning_layout = QVBoxLayout(warning_group)
            warning_text = QTextEdit()
            warning_text.setReadOnly(True)
            warning_text.setPlainText(
                "\n".join(f"- {warning}" for warning in summary.warnings)
            )
            warning_layout.addWidget(warning_text)
            layout.addWidget(warning_group)

        if summary.failed_tasks:
            failed_group = QGroupBox("실패한 파일")
            failed_layout = QVBoxLayout(failed_group)
            text_edit = QTextEdit()
            text_edit.setReadOnly(True)
            for task in summary.failed_tasks:
                text_edit.append(f"📄 {task.input_file.name}")
                text_edit.append(f"   오류: {task.detail}\n")
            failed_layout.addWidget(text_edit)
            layout.addWidget(failed_group)

        detail_group = QGroupBox("항목 상세")
        detail_layout = QVBoxLayout(detail_group)
        self._detail_filter = QComboBox()
        self._detail_filter.setToolTip(
            "상태별로 결과 행을 걸러봅니다 (사유와 원래 경로 확인용)"
        )
        for label in self._filter_labels():
            self._detail_filter.addItem(label)
        default_index = 0
        if summary.failed_tasks:
            default_index = self._detail_filter.findText(
                "실패", Qt.MatchFlag.MatchStartsWith
            )
            default_index = max(0, default_index)
        self._detail_filter.setCurrentIndex(default_index)
        self._detail_filter.currentIndexChanged.connect(self._refresh_detail_text)
        detail_layout.addWidget(self._detail_filter)
        self._detail_text = QTextEdit()
        self._detail_text.setReadOnly(True)
        detail_layout.addWidget(self._detail_text)
        layout.addWidget(detail_group)
        self._refresh_detail_text()

        btn_layout = QHBoxLayout()
        btn_layout.addStretch()

        copy_btn = QPushButton("📋 표시 경로 복사")
        copy_btn.setProperty("secondary", True)
        copy_btn.setToolTip("현재 필터에 표시된 행의 출력 경로를 복사합니다")
        copy_btn.clicked.connect(self._copy_visible_paths)
        copy_btn.setMaximumWidth(170)
        btn_layout.addWidget(copy_btn)

        if summary.failed_tasks:
            export_btn = QPushButton("📋 실패 목록 저장")
            export_btn.setProperty("secondary", True)
            export_btn.setToolTip("실패한 파일 목록을 텍스트 파일로 저장합니다")
            export_btn.clicked.connect(self._export_failed_list)
            export_btn.setMaximumWidth(150)
            btn_layout.addWidget(export_btn)

            if self._on_retry_failed is not None:
                retry_btn = QPushButton("🔁 실패 항목 재변환")
                retry_btn.setProperty("secondary", True)
                retry_btn.setToolTip("실패한 파일만 다시 변환합니다")
                retry_btn.clicked.connect(self._retry_failed)
                retry_btn.setMaximumWidth(160)
                btn_layout.addWidget(retry_btn)

        save_results_btn = QPushButton("💾 결과 저장")
        save_results_btn.setProperty("secondary", True)
        save_results_btn.setToolTip("전체 결과를 CSV 또는 JSON으로 저장합니다")
        save_results_btn.clicked.connect(self._save_results)
        save_results_btn.setMaximumWidth(150)
        btn_layout.addWidget(save_results_btn)

        if summary.output_paths:
            open_folder_btn = QPushButton("📂 폴더 열기")
            open_folder_btn.setProperty("secondary", True)
            open_folder_btn.setToolTip("현재 필터 첫 행의 실제 산출물 위치를 엽니다")
            open_folder_btn.clicked.connect(self._open_output_folder)
            open_folder_btn.setMaximumWidth(150)
            btn_layout.addWidget(open_folder_btn)

        close_btn = QPushButton("닫기")
        close_btn.clicked.connect(self.accept)
        close_btn.setMaximumWidth(150)
        btn_layout.addWidget(close_btn)

        btn_layout.addStretch()
        layout.addLayout(btn_layout)

    def _make_heading(self, text: str) -> QLabel:
        label = QLabel(text)
        label.setProperty("heading", True)
        return label

    def _filter_labels(self) -> list[str]:
        """상태 필터 목록 (건수와 함께)."""
        summary = self.summary
        return [
            f"전체 ({summary.total_requested})",
            f"성공 ({summary.success_count})",
            f"실패 ({summary.failed_count})",
            f"건너뜀 ({summary.skipped_count})",
            f"취소됨 ({summary.canceled_count})",
        ]

    def _visible_tasks(self, category: str) -> list[ConversionTask]:
        if category == "성공":
            return [task for task in self.summary.tasks if task.status == "성공"]
        if category == "실패":
            return list(self.summary.failed_tasks)
        if category == "건너뜀":
            return [task for task in self.summary.tasks if task.status == "건너뜀"]
        if category == "취소됨":
            return [task for task in self.summary.tasks if task.status == "취소됨"]
        return list(self.summary.tasks)

    def _current_category(self) -> str:
        return self._detail_filter.currentText().split(" (")[0]

    def _refresh_detail_text(self) -> None:
        category = self._current_category()
        visible = self._visible_tasks(category)
        lines: list[str] = []
        for index, task in enumerate(visible[:200], start=1):
            lines.append(f"{index}. {task.input_file.name} [{task.status}]")
            lines.append(f"   입력: {task.input_file}")
            lines.append(f"   출력: {task.output_file}")
            if task.conflict_original_output_file is not None:
                lines.append(
                    f"   충돌 조정: {task.conflict_original_output_file}"
                    f" -> {task.output_file}"
                )
            if task.detail:
                lines.append(f"   사유: {task.detail}")
            lines.append("")
        if len(visible) > 200:
            lines.append(
                f"... 외 {len(visible) - 200}개 항목은 목록에서 생략했습니다 "
                f"(전체 {len(visible)}개, 분류: {category})."
            )
        self._detail_text.setPlainText("\n".join(lines).strip() or "해당 항목 없음")

    def _visible_output_paths(self) -> list[str]:
        """현재 필터 행의 출력 경로 (복사·폴더 열기용)."""
        paths: list[str] = []
        for task in self._visible_tasks(self._current_category()):
            paths.append(str(task.output_file))
        return paths

    def _first_visible_artifact(self) -> Path | None:
        """현재 필터 첫 행의 실제 산출물 (생성 파일 우선)."""
        for task in self._visible_tasks(self._current_category()):
            for created in task.created_files:
                if created.exists():
                    return created
            return task.output_file
        return None

    def _copy_visible_paths(self) -> None:
        paths = self._visible_output_paths()
        if not paths:
            QMessageBox.information(self, "경로 복사", "복사할 경로가 없습니다.")
            return
        QApplication.clipboard().setText("\n".join(paths))
        QMessageBox.information(
            self, "경로 복사", f"{len(paths)}개 경로를 복사했습니다."
        )

    def _retry_confirm_text(self, failed: list[ConversionTask]) -> str:
        """재시도 직전 기존 출력 경로 안내.

        재시도 횟수·백업 등은 현재 화면 설정을 적용하되, 출력 위치는 이전
        경로를 그대로 쓴다 (출력 폴더 설정은 적용하지 않음).
        """
        lines = [
            "다음 출력 경로로 다시 시도합니다",
            "(재시도 횟수·백업 등 현재 화면 설정 적용, 출력 위치는 이전 경로 유지):",
            "",
        ]
        for task in failed[:20]:
            lines.append(f"- {task.input_file.name} ➔ {task.output_file}")
        if len(failed) > 20:
            lines.append(f"... 외 {len(failed) - 20}개")
        return "\n".join(lines)

    def _retry_failed(self) -> None:
        if self._on_retry_failed is None or not self.summary.failed_tasks:
            return
        callback = self._on_retry_failed
        failed = list(self.summary.failed_tasks)
        confirm = QMessageBox.question(
            self,
            "실패 항목 재변환",
            self._retry_confirm_text(failed),
            QMessageBox.StandardButton.Ok | QMessageBox.StandardButton.Cancel,
            QMessageBox.StandardButton.Cancel,
        )
        if confirm != QMessageBox.StandardButton.Ok:
            return
        self.accept()
        callback(failed)

    def _export_failed_list(self) -> None:
        file_path, _ = QFileDialog.getSaveFileName(
            self,
            "실패 목록 저장",
            f"변환실패_{datetime.now().strftime('%Y%m%d_%H%M%S')}.txt",
            "텍스트 파일 (*.txt)",
        )

        if file_path:
            try:
                write_failed_list(Path(file_path), self.summary.failed_tasks)
                QMessageBox.information(
                    self, "저장 완료", f"실패 목록이 저장되었습니다:\n{file_path}"
                )
            except Exception as e:
                QMessageBox.warning(self, "저장 실패", f"파일 저장 중 오류 발생:\n{e}")

    def _save_results(self) -> None:
        file_path, selected_filter = QFileDialog.getSaveFileName(
            self,
            "결과 저장",
            f"변환결과_{datetime.now().strftime('%Y%m%d_%H%M%S')}.csv",
            "CSV 파일 (*.csv);;JSON 파일 (*.json)",
        )

        if not file_path:
            return

        output_path = Path(file_path)
        if output_path.suffix.lower() not in {".csv", ".json"}:
            output_path = output_path.with_suffix(
                ".json" if "JSON" in selected_filter else ".csv"
            )

        try:
            if output_path.suffix.lower() == ".json":
                write_results_json(output_path, self.summary)
            else:
                write_results_csv(output_path, self.summary)
            QMessageBox.information(
                self, "저장 완료", f"변환 결과가 저장되었습니다:\n{output_path}"
            )
        except Exception as e:
            QMessageBox.warning(self, "저장 실패", f"결과 저장 중 오류 발생:\n{e}")

    def _open_output_folder(self) -> None:
        first_path = self._first_visible_artifact()
        if first_path is None and self.summary.output_paths:
            first_path = Path(self.summary.output_paths[0])
        if first_path is None:
            return
        if first_path.exists():
            try:
                subprocess.run(
                    ["explorer", "/select,", str(first_path)], check=False
                )
                return
            except Exception as e:
                logger.debug(f"파일 선택 열기 실패: {e}")

        folder = first_path.parent if first_path.is_file() else first_path
        if folder.exists():
            try:
                subprocess.run(["explorer", str(folder)], check=False)
            except Exception as e:
                logger.error(f"폴더 열기 실패: {e}")
