"""메뉴·트레이·설정·종료 컨트롤러."""

from __future__ import annotations

from collections.abc import Callable
from pathlib import Path
from typing import Any

from PySide6.QtCore import QPoint, Qt, QTimer, QUrl
from PySide6.QtGui import QAction, QCloseEvent, QDesktopServices, QKeySequence, QShortcut
from PySide6.QtWidgets import QLabel, QMenu, QMessageBox, QStyle, QSystemTrayIcon

from ....constants import (
    FORMAT_GROUPS,
    FORMAT_TYPES,
    HWP_PERMISSION_HINT,
    PRINT_SETTINGS_NOTICE,
    VERSION,
    WORKER_WAIT_TIMEOUT,
)
from ....logging_config import get_logger
from ....models import AppConfig
from ....services.hwp_save_hook import SaveHookError, launch_hwp_save_hook
from ..state import MainWindowState

logger = get_logger(__name__)


class LifecycleController:
    """Menu, tray, shortcuts, settings persistence, and close handling."""

    def __init__(
        self,
        window: Any,
        state: MainWindowState,
        save_config_func: Callable[[AppConfig], bool],
    ) -> None:
        self.window = window
        self.state = state
        self._save_config = save_config_func
        self.add_files_action: QAction | None = None
        self.add_folder_action: QAction | None = None
        self.remove_selected_action: QAction | None = None
        self.clear_all_action: QAction | None = None
        self.open_hwp_save_action: QAction | None = None
        self._commands_enabled = True
        self._save_hook_starting = False
        self._save_hook_timer: QTimer | None = None
        self.start_shortcut: QShortcut | None = None

    def init_menu_bar(self) -> None:
        menubar = self.window.menuBar()
        assert menubar is not None

        file_menu = menubar.addMenu("파일(&F)")
        assert file_menu is not None

        self.add_files_action = QAction("파일 추가(&A)", self.window)
        self.add_files_action.setShortcut("Ctrl+O")
        self.add_files_action.triggered.connect(self.window._browse_files)
        file_menu.addAction(self.add_files_action)

        self.add_folder_action = QAction("폴더 선택(&F)", self.window)
        self.add_folder_action.setShortcut("Ctrl+Shift+O")
        self.add_folder_action.triggered.connect(self.window._select_folder)
        file_menu.addAction(self.add_folder_action)

        self.open_hwp_save_action = QAction("한글 열기 (HWP 저장 유지)", self.window)
        self.open_hwp_save_action.triggered.connect(lambda: self.open_hwp_save_mode())
        file_menu.addAction(self.open_hwp_save_action)

        file_menu.addSeparator()

        exit_action = QAction("종료(&X)", self.window)
        exit_action.setShortcut("Alt+F4")
        exit_action.triggered.connect(self.window.close)
        file_menu.addAction(exit_action)

        edit_menu = menubar.addMenu("편집(&E)")
        assert edit_menu is not None

        self.remove_selected_action = QAction("선택 파일 제거(&R)", self.window)
        self.remove_selected_action.setShortcut("Delete")
        self.remove_selected_action.triggered.connect(self.window._remove_selected)
        edit_menu.addAction(self.remove_selected_action)

        self.clear_all_action = QAction("전체 제거(&C)", self.window)
        self.clear_all_action.setShortcut("Ctrl+Delete")
        self.clear_all_action.triggered.connect(self.window._clear_all)
        edit_menu.addAction(self.clear_all_action)

        help_menu = menubar.addMenu("도움말(&H)")
        assert help_menu is not None

        usage_action = QAction("사용법(&U)", self.window)
        usage_action.triggered.connect(self.show_usage)
        help_menu.addAction(usage_action)

        help_menu.addSeparator()

        about_action = QAction("프로그램 정보(&A)", self.window)
        about_action.setShortcut("F1")
        about_action.triggered.connect(self.show_about)
        help_menu.addAction(about_action)

    def init_file_context_menu(self) -> None:
        table = self.window.file_table
        table.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        table.customContextMenuRequested.connect(self.show_file_context_menu)

    def show_file_context_menu(self, position: QPoint) -> None:
        table = self.window.file_table
        clicked = table.itemAt(position)
        if clicked is None:
            return
        row = clicked.row()
        if {item.row() for item in table.selectedItems()} != {row}:
            return
        paths = self.window.file_store.paths
        if not 0 <= row < len(paths):
            return
        document = Path(paths[row])
        menu = QMenu(table)
        action = menu.addAction("HWP 저장 유지 모드로 열기")
        action.setEnabled(self._can_open_hwp_save_mode())
        if menu.exec(table.viewport().mapToGlobal(position)) == action:
            self.open_hwp_save_mode(document)

    def _can_open_hwp_save_mode(self) -> bool:
        return self._commands_enabled and not self._save_hook_starting

    def _set_save_hook_starting(self, starting: bool) -> None:
        self._save_hook_starting = starting
        if self.open_hwp_save_action is not None:
            self.open_hwp_save_action.setEnabled(self._can_open_hwp_save_mode())

    def _show_save_hook_warning(self, message: str, log_path: Path) -> None:
        dialog = QMessageBox(QMessageBox.Icon.Warning, "HWP 저장 유지", message, parent=self.window)
        log_button = dialog.addButton("로그 열기", QMessageBox.ButtonRole.ActionRole)
        dialog.addButton(QMessageBox.StandardButton.Close)
        dialog.setDefaultButton(QMessageBox.StandardButton.Close)
        dialog.exec()
        if dialog.clickedButton() is log_button and not QDesktopServices.openUrl(QUrl.fromLocalFile(str(log_path))):
            QMessageBox.warning(self.window, "로그 열기", f"로그를 열 수 없습니다.\n{log_path}")

    def open_hwp_save_mode(self, document: Path | None = None) -> None:
        if not self._can_open_hwp_save_mode():
            return
        if self.state.worker is not None and self.state.worker.isRunning():
            QMessageBox.information(self.window, "HWP 저장 유지", "변환이 끝난 뒤 한글을 여세요.")
            return
        self._set_save_hook_starting(True)
        status_bar = self.window.statusBar()
        try:
            session = launch_hwp_save_hook(document)
        except SaveHookError as exc:
            self._set_save_hook_starting(False)
            QMessageBox.warning(self.window, "HWP 저장 유지", str(exc))
            return

        status_bar.showMessage("한글을 시작하는 중입니다.")
        if self._save_hook_timer is not None:
            self._save_hook_timer.stop()
            self._save_hook_timer.deleteLater()
        timer = QTimer(self.window)
        self._save_hook_timer = timer

        def finish_observation() -> None:
            timer.stop()
            timer.deleteLater()
            self._save_hook_timer = None
            status_bar.clearMessage()

        def check_save_hook() -> None:
            if self._save_hook_starting:
                startup = session.startup_state()
                if startup == "pending":
                    return
                self._set_save_hook_starting(False)
                if startup != "ready":
                    finish_observation()
                    self._show_save_hook_warning("한글 저장 유지 모듈의 시작을 확인하지 못했습니다.", session.log_path)
                    return
                status_bar.showMessage("한글 실행 중 · 저장 유지 모듈 적용 대기")

            state = session.application_state()
            if state == "waiting":
                return
            finish_observation()
            if state == "applied":
                status_bar.showMessage("저장 유지 모듈 적용 확인", 7000)
            elif state == "failed":
                self._show_save_hook_warning("저장 유지 모듈을 적용하지 못했습니다.", session.log_path)

        timer.timeout.connect(check_save_hook)
        timer.start(350)

    def init_status_bar(self) -> None:
        status_bar = self.window.statusBar()
        assert status_bar is not None
        self.window.status_bar = status_bar

        self.window.version_label = QLabel(f"v{VERSION}")
        status_bar.addPermanentWidget(self.window.version_label)

        self.window.hwp_status_label = QLabel("🔵 한글 대기중")
        status_bar.addPermanentWidget(self.window.hwp_status_label)

        self.window.file_count_label = QLabel("📄 파일: 0개")
        status_bar.addPermanentWidget(self.window.file_count_label)

    def init_shortcuts(self) -> None:
        self.start_shortcut = QShortcut(QKeySequence("Ctrl+Return"), self.window)
        self.start_shortcut.activated.connect(self.window._start_conversion)

        cancel_shortcut = QShortcut(QKeySequence("Escape"), self.window)
        cancel_shortcut.activated.connect(self.cancel_conversion_if_running)

    def init_tray_icon(self) -> None:
        self.window.tray_icon = QSystemTrayIcon(self.window)

        style = self.window.style()
        assert style is not None
        self.window.tray_icon.setIcon(
            style.standardIcon(QStyle.StandardPixmap.SP_FileDialogContentsView)
        )
        self.window.tray_icon.setToolTip(f"HWP 변환기 v{VERSION}")

        tray_menu = QMenu()

        show_action = QAction("열기", self.window)
        show_action.triggered.connect(self.show_from_tray)
        tray_menu.addAction(show_action)

        tray_menu.addSeparator()

        quit_action = QAction("종료", self.window)
        quit_action.triggered.connect(self.quit_app)
        tray_menu.addAction(quit_action)

        self.window.tray_icon.setContextMenu(tray_menu)
        self.window.tray_icon.activated.connect(self.on_tray_activated)
        self.window.tray_icon.show()

    def show_from_tray(self) -> None:
        self.window.showNormal()
        self.window.activateWindow()
        self.window.raise_()

    def quit_app(self) -> None:
        self.window.close()

    def on_tray_activated(self, reason: object) -> None:
        try:
            if reason == QSystemTrayIcon.ActivationReason.DoubleClick:
                self.show_from_tray()
        except Exception as e:
            logger.debug(f"트레이 아이콘 이벤트 처리 오류: {e}")

    def cancel_conversion_if_running(self) -> None:
        if self.state.is_converting:
            self.window._cancel_conversion()

    def show_usage(self) -> None:
        format_html = "".join(
            f"<li><b>{group}</b>: {', '.join(f'{key} ({FORMAT_TYPES[key].desc})' for key in keys)}</li>"
            for group, keys in FORMAT_GROUPS.items()
        )
        usage_text = f"""<h3>HWP 변환기 사용법</h3>

    <p><b>1. 변환 모드 선택</b></p>
    <ul>
    <li>폴더 일괄 변환: 폴더 내 실제 변환 가능한 파일만 미리보기 후 변환</li>
    <li>파일 개별 선택: 원하는 파일만 선택하여 변환</li>
    </ul>

    <p><b>2. 변환 형식 선택</b></p>
    <ul>
    {format_html}
    </ul>
    <p>이미지/HTML 변환은 한글 설치 버전에 따라 저장 방식이 다를 수 있으며, 기본 출력 파일과 같은 stem 기반 보조 산출물이 새로 생성·갱신되고 0바이트보다 클 때 성공으로 판단합니다.</p>
    <p>{PRINT_SETTINGS_NOTICE}</p>
    <p>{HWP_PERMISSION_HINT}</p>

    <p><b>3. 단축키</b></p>
    <ul>
    <li>Ctrl+O: 파일 추가</li>
    <li>Ctrl+Shift+O: 폴더 선택 (파일 모드에서는 폴더 안 문서를 목록에 추가)</li>
    <li>Ctrl+Enter: 변환 시작</li>
    <li>Esc: 변환 취소</li>
    <li>Delete: 선택 파일 제거</li>
    <li>Ctrl+Delete: 파일 목록 전체 제거</li>
    </ul>
    """
        QMessageBox.information(self.window, "사용법", usage_text)

    def show_about(self) -> None:
        supported_formats = "".join(
            f"<li><b>{group}</b>: {', '.join(keys)}</li>"
            for group, keys in FORMAT_GROUPS.items()
        )
        about_text = f"""<h2>HWP 변환기 v{VERSION}</h2>
    <p>HWP/HWPX 파일을 다양한 문서/이미지 형식으로 변환하는 프로그램</p>

    <p><b>주요 기능:</b></p>
    <ul>
    <li>폴더 일괄 변환 / 파일 개별 선택</li>
    <li>모드별 드래그 앤 드롭 지원</li>
    <li>다크/라이트 테마</li>
    <li>사전 점검, 결과 리포트, 실패 목록 저장</li>
    <li>원본 백업 옵션과 실패 자동 재시도</li>
    </ul>

    <p><b>지원 형식:</b></p>
    <ul>
    {supported_formats}
    </ul>
    <p>이미지/HTML 변환 결과는 한글 설치 버전에 따라 차이가 있을 수 있으며, 앱은 기본 출력 파일과 같은 stem 기반 보조 산출물의 생성·갱신 여부(0바이트 초과)를 성공 기준으로 사용합니다.</p>
    <p>{PRINT_SETTINGS_NOTICE}</p>
    <p>{HWP_PERMISSION_HINT}</p>

    <p><b>요구사항:</b></p>
    <ul>
    <li>Windows 10/11</li>
    <li>한컴오피스 한글 2018 이상</li>
    <li>관리자 권한</li>
    </ul>

    <p><b>데이터 저장 위치:</b></p>
    <ul>
    <li>설정: 사용자 홈 <code>.hwp_converter_config.json</code></li>
    <li>로그: <code>~/.hwp_converter/logs</code> 또는 <code>%LOCALAPPDATA%\\HwpMate\\logs</code></li>
    <li>단일 인스턴스 잠금: <code>%LOCALAPPDATA%\\HwpMate\\HwpMate.lock</code></li>
    </ul>

    <p>© 2024-2026</p>
    """
        QMessageBox.about(self.window, "프로그램 정보", about_text)

    def set_command_actions_enabled(self, enabled: bool) -> None:
        self._commands_enabled = enabled
        self._set_save_hook_starting(self._save_hook_starting)
        for action in (
            self.add_files_action,
            self.add_folder_action,
            self.remove_selected_action,
            self.clear_all_action,
        ):
            if action is not None:
                action.setEnabled(enabled)
        if self.start_shortcut is not None:
            self.start_shortcut.setEnabled(enabled)

    def save_settings(self) -> bool:
        self.window.config["mode"] = (
            "folder" if self.window.folder_radio.isChecked() else "files"
        )
        self.window.config["format"] = self.state.selected_format

        self.window.config["include_sub"] = self.window.include_sub_check.isChecked()
        self.window.config["same_location"] = (
            self.window.same_location_check.isChecked()
        )
        self.window.config["overwrite"] = self.window.overwrite_check.isChecked()
        self.window.config["backup_enabled"] = self.window.backup_check.isChecked()
        self.window.config["retry_count"] = self.window.retry_spin.value()
        backup_max = getattr(self.window, "backup_max_spin", None)
        if backup_max is not None:
            self.window.config["backup_max_files_per_stem"] = int(backup_max.value())
        auto_accept = getattr(self.window, "auto_accept_security_check", None)
        if auto_accept is not None:
            self.window.config["auto_accept_security_dialog"] = auto_accept.isChecked()
        auto_continue = getattr(self.window, "auto_continue_compat_check", None)
        if auto_continue is not None:
            self.window.config["auto_continue_compat_dialog"] = (
                auto_continue.isChecked()
            )
        pdf_combo = getattr(self.window, "pdf_export_mode_combo", None)
        if pdf_combo is not None:
            data = pdf_combo.currentData()
            if data is not None:
                self.window.config["pdf_export_mode"] = str(data)
            else:
                from ....services.hwp_print_settings import normalize_pdf_export_mode

                self.window.config["pdf_export_mode"] = normalize_pdf_export_mode(
                    pdf_combo.currentText()
                )

        self.window.config["folder_path"] = self.window.folder_entry.text().strip()
        self.window.config["output_path"] = self.window.output_entry.text().strip()
        if self.window.folder_entry.text().strip():
            self.window.config["last_folder"] = self.window.folder_entry.text().strip()
        if self.window.output_entry.text().strip():
            self.window.config["last_output"] = self.window.output_entry.text().strip()

        saved = self._save_config(self.window.config)
        if saved is False:
            self.window.status_label.setText("설정 저장에 실패했습니다")
            if hasattr(self.window, "toast"):
                self.window.toast.show_message("설정 저장에 실패했습니다", "⚠️")
            return False
        return True

    def close_event(self, event: QCloseEvent) -> None:
        logger.info("메인 윈도우 종료 이벤트 수신")

        # 계획(스캔 대기·작업 수립) 중: processEvents 재진입으로 창을 파괴하지 않는다.
        if self.state.is_planning:
            if self.state.close_after_plan:
                self.window.status_label.setText("작업 준비 취소 후 종료 대기 중...")
                event.ignore()
                return

            reply = QMessageBox.question(
                self.window,
                "확인",
                "작업 준비가 진행 중입니다. 취소하고 종료하시겠습니까?",
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            )
            if reply != QMessageBox.StandardButton.Yes:
                event.ignore()
                return

            self.state.close_requested = True
            self.state.close_after_plan = True
            # 스캔 취소를 시도하고, start_conversion 이 close_requested 를 보고 빠져나오게 한다.
            self.window._cancel_active_scan(wait_ms=WORKER_WAIT_TIMEOUT)
            self.window.status_label.setText("작업 준비 취소 후 종료 대기 중...")
            event.ignore()
            return

        if not self.window._cancel_active_scan(wait_ms=WORKER_WAIT_TIMEOUT):
            self.window.status_label.setText("파일 스캔 종료 대기 중...")
            event.ignore()
            return

        if self.state.is_converting:
            if self.state.close_after_worker:
                self.window.status_label.setText("종료 대기 중...")
                event.ignore()
                return

            reply = QMessageBox.question(
                self.window,
                "확인",
                "변환 작업이 진행 중입니다. 종료하시겠습니까?",
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            )

            if reply == QMessageBox.StandardButton.No:
                event.ignore()
                return

            self.state.close_after_worker = True
            if not self.window._request_worker_stop("종료 대기 중..."):
                if self.state.worker and self.state.worker.can_force_terminate():
                    reply2 = QMessageBox.question(
                        self.window,
                        "강제 종료 경고",
                        "앱이 소유한 한글 프로세스만 강제 종료합니다.\n열려 있는 문서가 저장되지 않을 수 있습니다.\n\n계속할까요?",
                        QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
                    )
                    if reply2 == QMessageBox.StandardButton.Yes:
                        self.window._perform_force_terminate()

                if self.state.worker and self.state.worker.isRunning():
                    self.window.status_label.setText("종료 대기 중...")
                    event.ignore()
                    return

        if hasattr(self.window, "toast") and self.window.toast:
            self.window.toast.clear_all()

        if hasattr(self.window, "tray_icon"):
            self.window.tray_icon.hide()

        if not self.save_settings():
            QMessageBox.warning(
                self.window,
                "설정 저장 실패",
                "현재 설정을 저장하지 못했습니다. 다음 실행에서 일부 설정이 복원되지 않을 수 있습니다.",
            )
        logger.info("메인 윈도우 종료 허용")
        event.accept()
