"""Outlook 附件自動分類歸檔工具 — PySide6 圖形介面。"""

from __future__ import annotations

from collections.abc import Callable
import csv
import ctypes
from datetime import datetime
import importlib.util
import logging
from pathlib import Path
import re
import sys

from PySide6.QtCore import QSettings, Qt, QThread, QTime, QUrl, Signal
from PySide6.QtGui import (
    QAction,
    QColor,
    QDesktopServices,
    QFont,
    QIcon,
    QKeySequence,
    QShortcut,
    QTextCharFormat,
    QTextCursor,
)
from PySide6.QtWidgets import (
    QApplication,
    QComboBox,
    QDialog,
    QDialogButtonBox,
    QFileDialog,
    QFormLayout,
    QFrame,
    QGridLayout,
    QGroupBox,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QMainWindow,
    QMenu,
    QMessageBox,
    QPlainTextEdit,
    QPushButton,
    QSpinBox,
    QSplitter,
    QStyle,
    QSystemTrayIcon,
    QTabWidget,
    QTimeEdit,
    QTreeWidget,
    QTreeWidgetItem,
    QVBoxLayout,
    QWidget,
)


def _load_core_module():
    """安全載入核心模組 outlook_archiver（支援直譯與 PyInstaller 打包模式）。"""
    if getattr(sys, "frozen", False):
        import outlook_archiver as mod

        return mod

    module_path = Path(__file__).resolve().parent / "outlook_archiver.py"
    spec = importlib.util.spec_from_file_location("outlook_archiver_core", module_path)
    if not spec or not spec.loader:
        raise ImportError(f"無法載入核心模組：{module_path}")
    mod = importlib.util.module_from_spec(spec)
    sys.modules[spec.name] = mod
    spec.loader.exec_module(mod)
    return mod


oa = _load_core_module()


class QtLogHandler(logging.Handler):
    """將 Python logging 訊息透過 Qt Signal 轉送至主視窗顯示。"""

    def __init__(self, emit_callback) -> None:
        super().__init__()
        self._emit_callback = emit_callback

    def emit(self, record: logging.LogRecord) -> None:
        try:
            msg = self.format(record)
            self._emit_callback(record.levelno, msg)
        except Exception:
            pass


class ArchiveWorker(QThread):
    """在背景執行緒執行 Outlook COM 掃描與附件下載，避免凍結介面。"""

    log_received = Signal(int, str)
    progress_updated = Signal(dict, str)
    finished_run = Signal(dict, str)

    def __init__(
        self,
        *,
        dry_run: bool,
        days_back: int | None,
        account_email: str | None,
        output_root: Path,
        ignore_inline: bool,
        use_datetime_subfolder: bool,
        save_email_html: bool,
    ) -> None:
        super().__init__()
        self.dry_run = dry_run
        self.days_back = days_back
        self.account_email = account_email
        self.output_root = output_root
        self.ignore_inline = ignore_inline
        self.use_datetime_subfolder = use_datetime_subfolder
        self.save_email_html = save_email_html
        self._cancel_flag = False

    def request_cancel(self) -> None:
        self._cancel_flag = True

    def run(self) -> None:
        import pythoncom  # type: ignore

        pythoncom.CoInitialize()
        qt_handler = QtLogHandler(lambda lvl, msg: self.log_received.emit(lvl, msg))
        logger = oa.setup_logging(oa.LOG_FILE_PATH, verbose=False, extra_handlers=[qt_handler])

        stats = {
            "scanned_mails": 0,
            "skipped_checked": 0,
            "saved_attachments": 0,
            "skipped_attachments": 0,
            "errors": 0,
        }
        error_msg = ""

        mode_text = "模擬測試 (Dry-Run)" if self.dry_run else "正式歸檔"
        logger.info("=== [%s] 開始執行 (days_back=%s) ===", mode_text, self.days_back)

        state_store = oa.StateStore(oa.STATE_DB_PATH)
        try:
            rules = oa.parse_rules_markdown(oa.RULES_FILE)
            logger.info("已載入 %d 條分類規則：%s", len(rules), [r.folder_name for r in rules])

            _, namespace = oa.connect_outlook(logger)
            folder = oa.resolve_target_folder(namespace, self.account_email, oa.TARGET_FOLDER_NAME)
            logger.info("已定位目標資料夾：%s", getattr(folder, "FolderPath", getattr(folder, "Name", "")))

            stats = oa.process_mailbox(
                folder=folder,
                rules=rules,
                state_store=state_store,
                output_root=self.output_root,
                logger=logger,
                dry_run=self.dry_run,
                days_back=self.days_back,
                ignore_inline_images=self.ignore_inline,
                use_datetime_subfolder=self.use_datetime_subfolder,
                save_email_html=self.save_email_html,
                cancel_requested=lambda: self._cancel_flag,
                progress_callback=lambda s, subj: self.progress_updated.emit(s, subj),
            )
            logger.info(
                "=== 執行結束 | 掃描: %d | 略過已檢查: %d | 儲存附件: %d | 排除: %d | 錯誤: %d ===",
                stats["scanned_mails"],
                stats["skipped_checked"],
                stats["saved_attachments"],
                stats["skipped_attachments"],
                stats["errors"],
            )
        except Exception as exc:
            error_msg = str(exc)
            logger.exception("執行過程發生錯誤：%s", exc)
        finally:
            state_store.close()
            pythoncom.CoUninitialize()

        self.finished_run.emit(stats, error_msg)


class AuditWorker(QThread):
    """在背景執行緒比對 state.db 與磁碟檔案指紋，避免大量檔案掃描卡住介面。"""

    progress_updated = Signal(int, int, str)
    finished_audit = Signal(object, str)

    def __init__(self) -> None:
        super().__init__()
        self._cancel_flag = False

    def request_cancel(self) -> None:
        self._cancel_flag = True

    def run(self) -> None:
        error_msg = ""
        result = oa.IntegrityAuditResult(0, 0, 0, 0, 0, 0, ())
        if not oa.STATE_DB_PATH.exists():
            self.finished_audit.emit(result, error_msg)
            return

        state_store = oa.StateStore(oa.STATE_DB_PATH)
        try:
            result = oa.inspect_archived_files(
                state_store,
                backfill_legacy=True,
                cancel_requested=lambda: self._cancel_flag,
                progress_callback=lambda idx, total, name: self.progress_updated.emit(
                    idx, total, name
                ),
            )
        except Exception as exc:
            error_msg = str(exc)
        finally:
            state_store.close()

        self.finished_audit.emit(result, error_msg)


class RepairWorker(QThread):
    """在背景執行緒從 Classic Outlook 補齊缺檔與另存已變更檔案之原始檔。"""

    progress_updated = Signal(dict, str)
    finished_repair = Signal(dict, str)

    def __init__(
        self,
        *,
        issues: list[oa.IntegrityIssue],
        account_email: str | None,
    ) -> None:
        super().__init__()
        self.issues = list(issues)
        self.account_email = account_email
        self._cancel_flag = False

    def request_cancel(self) -> None:
        self._cancel_flag = True

    def run(self) -> None:
        import pythoncom  # type: ignore

        pythoncom.CoInitialize()
        logger = oa.setup_logging(oa.LOG_FILE_PATH, verbose=False)
        stats = {
            "checked_mails": 0,
            "restored_missing": 0,
            "saved_original_backups": 0,
            "skipped_existing_backup": 0,
            "not_found": 0,
            "errors": 0,
        }
        error_msg = ""
        state_store = oa.StateStore(oa.STATE_DB_PATH)
        try:
            logger.info("=== [缺檔與變更比對補齊] 開始處理 %d 個項目 ===", len(self.issues))
            _, namespace = oa.connect_outlook(logger)
            folder = oa.resolve_target_folder(namespace, self.account_email, oa.TARGET_FOLDER_NAME)
            stats = oa.repair_archived_files(
                folder=folder,
                state_store=state_store,
                issues=self.issues,
                logger=logger,
                cancel_requested=lambda: self._cancel_flag,
                progress_callback=lambda s, subj: self.progress_updated.emit(s, subj),
            )
            logger.info(
                "=== [缺檔與變更比對補齊] 結束 | 補齊缺檔: %d | 另存原始檔: %d | 已有備份略過: %d | 找不到: %d | 錯誤: %d ===",
                stats["restored_missing"],
                stats["saved_original_backups"],
                stats["skipped_existing_backup"],
                stats["not_found"],
                stats["errors"],
            )
        except Exception as exc:
            error_msg = str(exc)
            logger.exception("補齊作業發生錯誤：%s", exc)
        finally:
            state_store.close()
            pythoncom.CoUninitialize()

        self.finished_repair.emit(stats, error_msg)


_THEMES: dict[str, dict[str, str]] = {
    "light": {
        "window_bg": "#F8FAFC",
        "surface_bg": "#FFFFFF",
        "input_bg": "#FFFFFF",
        "border": "#E2E8F0",
        "input_border": "#CBD5E1",
        "text": "#1E293B",
        "title_text": "#0F172A",
        "muted_text": "#64748B",
        "btn_bg": "#F1F5F9",
        "btn_hover": "#E2E8F0",
        "btn_disabled_bg": "#F8FAFC",
        "btn_disabled_text": "#94A3B8",
        "primary": "#2563EB",
        "primary_border": "#1D4ED8",
        "primary_hover": "#1D4ED8",
        "danger": "#EF4444",
        "danger_border": "#DC2626",
        "danger_hover": "#DC2626",
        "tab_bg": "#E2E8F0",
        "tab_text": "#475569",
        "tab_selected_bg": "#FFFFFF",
        "tab_selected_text": "#2563EB",
        "table_header_bg": "#F1F5F9",
        "table_selection_bg": "#DBEAFE",
        "table_selection_text": "#0F172A",
        "hint_bg": "#EFF6FF",
        "hint_border": "#BFDBFE",
        "hint_text": "#475569",
        "log_info": "#1E293B",
        "log_success": "#15803D",
        "log_warning": "#D97706",
        "log_error": "#DC2626",
    },
    "dark": {
        "window_bg": "#0F172A",
        "surface_bg": "#1E293B",
        "input_bg": "#0F172A",
        "border": "#334155",
        "input_border": "#475569",
        "text": "#E2E8F0",
        "title_text": "#F8FAFC",
        "muted_text": "#94A3B8",
        "btn_bg": "#334155",
        "btn_hover": "#475569",
        "btn_disabled_bg": "#1E293B",
        "btn_disabled_text": "#64748B",
        "primary": "#3B82F6",
        "primary_border": "#2563EB",
        "primary_hover": "#2563EB",
        "danger": "#EF4444",
        "danger_border": "#DC2626",
        "danger_hover": "#DC2626",
        "tab_bg": "#1E293B",
        "tab_text": "#94A3B8",
        "tab_selected_bg": "#0F172A",
        "tab_selected_text": "#60A5FA",
        "table_header_bg": "#334155",
        "table_selection_bg": "#1D4ED8",
        "table_selection_text": "#F8FAFC",
        "hint_bg": "#172554",
        "hint_border": "#1E40AF",
        "hint_text": "#BFDBFE",
        "log_info": "#E2E8F0",
        "log_success": "#4ADE80",
        "log_warning": "#FBBF24",
        "log_error": "#F87171",
    },
}


def _detect_system_theme() -> str:
    """偵測 Windows / Qt 系統色彩模式，回傳 'dark' 或 'light'。"""
    app = QApplication.instance()
    if app is not None:
        scheme = app.styleHints().colorScheme()
        if scheme == Qt.ColorScheme.Dark:
            return "dark"
        if scheme == Qt.ColorScheme.Light:
            return "light"

    try:
        import winreg

        with winreg.OpenKey(
            winreg.HKEY_CURRENT_USER,
            r"Software\Microsoft\Windows\CurrentVersion\Themes\Personalize",
        ) as key:
            val, _ = winreg.QueryValueEx(key, "AppsUseLightTheme")
            return "light" if int(val) == 1 else "dark"
    except Exception:
        return "light"


def _build_stylesheet(t: dict[str, str]) -> str:
    """依主題色票生成主視窗 QSS 樣式表。"""
    return f"""
        QMainWindow, QDialog, QMessageBox {{
            background-color: {t["window_bg"]};
        }}
        QWidget {{
            font-family: "Microsoft JhengHei UI", "Segoe UI", sans-serif;
            font-size: 13px;
            color: {t["text"]};
        }}
        QGroupBox {{
            background-color: {t["surface_bg"]};
            border: 1px solid {t["border"]};
            border-radius: 8px;
            margin-top: 10px;
            padding-top: 12px;
            font-weight: bold;
        }}
        QGroupBox::title {{
            subcontrol-origin: margin;
            left: 12px;
            padding: 0 6px;
            color: {t["text"]};
        }}
        QLineEdit, QSpinBox, QComboBox, QListWidget, QTreeWidget, QPlainTextEdit {{
            background-color: {t["input_bg"]};
            color: {t["text"]};
            border: 1px solid {t["input_border"]};
            border-radius: 6px;
            padding: 5px 8px;
            selection-background-color: {t["table_selection_bg"]};
            selection-color: {t["table_selection_text"]};
        }}
        QLineEdit:focus, QSpinBox:focus, QComboBox:focus, QListWidget:focus, QTreeWidget:focus {{
            border-color: {t["primary"]};
        }}
        QComboBox QAbstractItemView {{
            background-color: {t["surface_bg"]};
            color: {t["text"]};
            border: 1px solid {t["input_border"]};
            selection-background-color: {t["table_selection_bg"]};
            selection-color: {t["table_selection_text"]};
        }}
        QHeaderView::section {{
            background-color: {t["table_header_bg"]};
            color: {t["text"]};
            border: none;
            border-bottom: 1px solid {t["border"]};
            padding: 6px 8px;
            font-weight: 600;
        }}
        QTreeWidget {{
            alternate-background-color: {t["surface_bg"]};
        }}
        QTreeWidget::item:selected {{
            background-color: {t["table_selection_bg"]};
            color: {t["table_selection_text"]};
        }}
        QMenu {{
            background-color: {t["surface_bg"]};
            color: {t["text"]};
            border: 1px solid {t["border"]};
        }}
        QMenu::item:selected {{
            background-color: {t["table_selection_bg"]};
            color: {t["table_selection_text"]};
        }}
        QPushButton {{
            background-color: {t["btn_bg"]};
            color: {t["text"]};
            border: 1px solid {t["input_border"]};
            border-radius: 6px;
            padding: 6px 14px;
            font-weight: 600;
        }}
        QPushButton:hover {{
            background-color: {t["btn_hover"]};
        }}
        QPushButton:disabled {{
            color: {t["btn_disabled_text"]};
            background-color: {t["btn_disabled_bg"]};
        }}
        QPushButton#PrimaryBtn {{
            background-color: {t["primary"]};
            border-color: {t["primary_border"]};
            color: #FFFFFF;
        }}
        QPushButton#PrimaryBtn:hover {{
            background-color: {t["primary_hover"]};
        }}
        QPushButton#DangerBtn {{
            background-color: {t["danger"]};
            border-color: {t["danger_border"]};
            color: #FFFFFF;
        }}
        QPushButton#DangerBtn:hover {{
            background-color: {t["danger_hover"]};
        }}
        QTabWidget::pane {{
            border: 1px solid {t["border"]};
            border-radius: 8px;
            background: {t["window_bg"]};
        }}
        QTabBar::tab {{
            background: {t["tab_bg"]};
            color: {t["tab_text"]};
            padding: 8px 18px;
            margin-right: 4px;
            border-top-left-radius: 6px;
            border-top-right-radius: 6px;
            font-weight: 600;
        }}
        QTabBar::tab:selected {{
            background: {t["tab_selected_bg"]};
            color: {t["tab_selected_text"]};
        }}
    """


class StatCard(QFrame):
    """簡潔統計卡片元件。"""

    def __init__(self, title: str, accent_color: str) -> None:
        super().__init__()
        self._accent_color = accent_color
        self.setObjectName("StatCard")
        layout = QVBoxLayout(self)
        layout.setContentsMargins(6, 4, 6, 4)
        layout.setSpacing(2)

        self.title_label = QLabel(title)
        self.value_label = QLabel("0")
        layout.addWidget(self.title_label)
        layout.addWidget(self.value_label)
        self.apply_theme(_THEMES["light"])

    def apply_theme(self, theme: dict[str, str]) -> None:
        self.setStyleSheet(
            f"""
            QFrame#StatCard {{
                background-color: {theme["surface_bg"]};
                border: 1px solid {theme["border"]};
                border-left: 4px solid {self._accent_color};
                border-radius: 8px;
                padding: 8px 12px;
            }}
            """
        )
        self.title_label.setStyleSheet(f"color: {theme['muted_text']}; font-size: 12px;")
        self.value_label.setStyleSheet(
            f"color: {theme['title_text']}; font-size: 22px; font-weight: bold;"
        )

    def set_value(self, value: int) -> None:
        self.value_label.setText(str(value))


def _resolve_app_icon() -> QIcon:
    """載入應用程式圖示（支援直譯執行與 PyInstaller 打包環境）。"""
    candidates: list[Path] = []
    meipass = getattr(sys, "_MEIPASS", None)
    if meipass:
        candidates.append(Path(meipass) / "app_icon.ico")
    candidates.extend(
        [
            oa.BASE_DIR / "app_icon.ico",
            Path(__file__).resolve().parent / "app_icon.ico",
            Path(__file__).resolve().parent / "app_icon.png",
        ]
    )
    for icon_path in candidates:
        if icon_path.exists():
            icon = QIcon(str(icon_path))
            if not icon.isNull():
                return icon
    return QIcon()


class ScheduleDialog(QDialog):
    """Windows 工作排程器一鍵設定對話框。"""

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWindowTitle("Windows 自動排程設定")
        self.setMinimumWidth(480)
        self._build_ui()
        self._refresh_status()

    def _build_ui(self) -> None:
        layout = QVBoxLayout(self)
        layout.setSpacing(12)

        desc = QLabel(
            "建立後將以目前設定檔（config.json）與分類規則（rules.md）於背景自動執行歸檔。\n"
            "注意：需保持「僅在使用者登入時執行」，以正確連線桌面版 Classic Outlook。"
        )
        desc.setWordWrap(True)
        layout.addWidget(desc)

        status_box = QGroupBox("目前排程狀態")
        status_layout = QVBoxLayout(status_box)
        self.status_label = QLabel("讀取中...")
        self.status_label.setWordWrap(True)
        status_layout.addWidget(self.status_label)
        layout.addWidget(status_box)

        form_box = QGroupBox("排程週期設定")
        form = QFormLayout(form_box)

        self.start_time_edit = QTimeEdit(QTime(8, 30))
        self.start_time_edit.setDisplayFormat("HH:mm")
        form.addRow("每日開始時間：", self.start_time_edit)

        self.interval_combo = QComboBox()
        for minutes in (15, 30, 60, 120):
            self.interval_combo.addItem(f"每 {minutes} 分鐘", minutes)
        self.interval_combo.setCurrentIndex(1)  # 預設 30 分鐘
        form.addRow("重複執行間隔：", self.interval_combo)

        exe_path, arguments, work_dir = oa.build_scheduler_command()
        cmd_preview = f'"{exe_path}" {arguments}'.strip()
        cmd_label = QLabel(cmd_preview)
        cmd_label.setWordWrap(True)
        cmd_label.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
        form.addRow("排程執行指令：", cmd_label)

        dir_label = QLabel(work_dir)
        dir_label.setWordWrap(True)
        form.addRow("工作目錄：", dir_label)
        layout.addWidget(form_box)

        btn_row = QHBoxLayout()
        self.apply_btn = QPushButton("建立 / 更新排程")
        self.apply_btn.setObjectName("PrimaryBtn")
        self.apply_btn.clicked.connect(self._on_apply)

        self.remove_btn = QPushButton("移除排程")
        self.remove_btn.setObjectName("DangerBtn")
        self.remove_btn.clicked.connect(self._on_remove)

        button_box = QDialogButtonBox(QDialogButtonBox.StandardButton.Close)
        button_box.button(QDialogButtonBox.StandardButton.Close).setText("關閉")
        button_box.rejected.connect(self.reject)

        btn_row.addWidget(self.apply_btn)
        btn_row.addWidget(self.remove_btn)
        btn_row.addStretch()
        btn_row.addWidget(button_box)
        layout.addLayout(btn_row)

    def _refresh_status(self) -> None:
        info = oa.query_windows_scheduled_task(oa.DEFAULT_TASK_NAME)
        if info is None:
            self.status_label.setText(f"尚未建立工作排程（名稱：{oa.DEFAULT_TASK_NAME}）。")
            self.remove_btn.setEnabled(False)
            return

        state = info.get("State", "未知")
        next_run = info.get("NextRunTime", "") or "未排定"
        interval = info.get("Interval", "") or ""
        execute = info.get("Execute", "")
        args = info.get("Arguments", "")
        interval_text = f" ｜ 間隔：{interval}" if interval else ""
        self.status_label.setText(
            f"已啟用排程：{oa.DEFAULT_TASK_NAME}（狀態：{state}）\n"
            f"下次執行：{next_run}{interval_text}\n"
            f"執行命令：{execute} {args}".strip()
        )
        self.remove_btn.setEnabled(True)

    def _on_apply(self) -> None:
        start_time = self.start_time_edit.time().toString("HH:mm")
        interval = int(self.interval_combo.currentData() or 30)
        try:
            oa.register_windows_scheduled_task(
                task_name=oa.DEFAULT_TASK_NAME,
                start_time=start_time,
                interval_minutes=interval,
            )
        except Exception as exc:
            QMessageBox.critical(self, "排程設定失敗", f"無法建立或更新 Windows 排程：\n{exc}")
            return

        self._refresh_status()
        QMessageBox.information(
            self,
            "排程已更新",
            f"已建立背景排程「{oa.DEFAULT_TASK_NAME}」\n每日 {start_time} 起，每 {interval} 分鐘自動執行一次。",
        )

    def _on_remove(self) -> None:
        reply = QMessageBox.question(
            self,
            "確認移除排程",
            f"確定要移除 Windows 自動排程「{oa.DEFAULT_TASK_NAME}」嗎？",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            QMessageBox.StandardButton.No,
        )
        if reply != QMessageBox.StandardButton.Yes:
            return
        try:
            oa.remove_windows_scheduled_task(oa.DEFAULT_TASK_NAME)
        except Exception as exc:
            QMessageBox.critical(self, "移除排程失敗", f"無法移除 Windows 排程：\n{exc}")
            return
        self._refresh_status()
        QMessageBox.information(self, "已完成", f"已移除 Windows 自動排程「{oa.DEFAULT_TASK_NAME}」。")


class IntegrityCheckDialog(QDialog):
    """比對 state.db 與磁碟檔案指紋，檢查缺檔與已修改檔案並從 Outlook 補齊/另存原始檔。"""

    def __init__(
        self,
        *,
        account_email: str | None,
        on_repaired: Callable[[], None] | None = None,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self.account_email = account_email
        self.on_repaired = on_repaired
        self.worker: RepairWorker | None = None
        self.audit_worker: AuditWorker | None = None
        self.audit_result: oa.IntegrityAuditResult | None = None
        self.setWindowTitle("檔案完整性檢查（缺檔補齊與指紋比對）")
        self.resize(900, 540)
        self._build_ui()
        self.run_audit()

    def _build_ui(self) -> None:
        layout = QVBoxLayout(self)
        layout.setSpacing(10)

        desc = QLabel(
            "系統會比對 state.db 與本機磁碟檔案的 SHA-256 指紋：\n"
            "• ❌ 缺檔（已刪除或被移走）：從 Outlook 重新抓取並補回原歸檔路徑。\n"
            "• 📝 內容已變更（曾被編輯修改）：保留您修改後的檔案，並於同資料夾另存「_原始檔」備份。"
        )
        desc.setWordWrap(True)
        layout.addWidget(desc)

        self.summary_label = QLabel("正在檢查資料庫與磁碟檔案...")
        self.summary_label.setStyleSheet("font-weight: 600;")
        layout.addWidget(self.summary_label)

        self.issue_tree = QTreeWidget()
        self.issue_tree.setColumnCount(5)
        self.issue_tree.setHeaderLabels(
            ["處理動作", "廠商", "檔名", "詳細說明 / 大小比對", "原歸檔路徑"]
        )
        self.issue_tree.setAlternatingRowColors(True)
        header = self.issue_tree.header()
        header.setSectionResizeMode(0, QHeaderView.ResizeMode.ResizeToContents)
        header.setSectionResizeMode(1, QHeaderView.ResizeMode.ResizeToContents)
        header.setSectionResizeMode(2, QHeaderView.ResizeMode.Interactive)
        header.setSectionResizeMode(3, QHeaderView.ResizeMode.Interactive)
        header.setSectionResizeMode(4, QHeaderView.ResizeMode.Stretch)
        self.issue_tree.setColumnWidth(2, 200)
        self.issue_tree.setColumnWidth(3, 250)
        layout.addWidget(self.issue_tree, stretch=1)

        self.progress_label = QLabel("就緒")
        layout.addWidget(self.progress_label)

        btn_row = QHBoxLayout()
        self.select_all_btn = QPushButton("全選需處理")
        self.select_all_btn.clicked.connect(lambda: self._set_all_checks(True))
        self.unselect_all_btn = QPushButton("取消全選")
        self.unselect_all_btn.clicked.connect(lambda: self._set_all_checks(False))
        self.reaudit_btn = QPushButton("🔍 重新比對")
        self.reaudit_btn.clicked.connect(self.run_audit)

        self.repair_btn = QPushButton("🔧 開始補齊缺檔 / 另存原始檔")
        self.repair_btn.setObjectName("PrimaryBtn")
        self.repair_btn.clicked.connect(self._start_repair)

        self.stop_btn = QPushButton("⏹ 停止")
        self.stop_btn.setObjectName("DangerBtn")
        self.stop_btn.setEnabled(False)
        self.stop_btn.clicked.connect(self._stop_repair)

        close_btn = QPushButton("關閉")
        close_btn.clicked.connect(self.close)

        btn_row.addWidget(self.select_all_btn)
        btn_row.addWidget(self.unselect_all_btn)
        btn_row.addWidget(self.reaudit_btn)
        btn_row.addStretch()
        btn_row.addWidget(self.repair_btn)
        btn_row.addWidget(self.stop_btn)
        btn_row.addWidget(close_btn)
        layout.addLayout(btn_row)

    @staticmethod
    def _format_size(num: int | None) -> str:
        if num is None:
            return "未知"
        if num < 1024:
            return f"{num} B"
        if num < 1024 * 1024:
            return f"{num / 1024:.1f} KB"
        return f"{num / (1024 * 1024):.2f} MB"

    def run_audit(self) -> None:
        if (self.worker and self.worker.isRunning()) or (
            self.audit_worker and self.audit_worker.isRunning()
        ):
            return

        self.issue_tree.clear()
        self.summary_label.setText("正在背景比對資料庫與本機磁碟檔案...")
        self.progress_label.setText("準備開始比對（大型 CAD 圖檔可能需要數秒，可隨時停止）...")
        self.repair_btn.setEnabled(False)
        self.reaudit_btn.setEnabled(False)
        self.select_all_btn.setEnabled(False)
        self.unselect_all_btn.setEnabled(False)
        self.stop_btn.setEnabled(True)

        self.audit_worker = AuditWorker()
        self.audit_worker.progress_updated.connect(self._on_audit_progress)
        self.audit_worker.finished_audit.connect(self._on_audit_finished)
        self.audit_worker.start()

    def _on_audit_progress(self, idx: int, total: int, filename: str) -> None:
        self.summary_label.setText(f"正在比對本機檔案指紋：{idx} / {total}")
        self.progress_label.setText(f"目前檢查：{filename}")

    def _on_audit_finished(self, result_obj: object, error_msg: str) -> None:
        self.stop_btn.setEnabled(False)
        self.reaudit_btn.setEnabled(True)

        if error_msg or not isinstance(result_obj, oa.IntegrityAuditResult):
            self.summary_label.setText("比對失敗")
            self.progress_label.setText(f"比對失敗：{error_msg}")
            if error_msg:
                QMessageBox.warning(self, "檢查失敗", error_msg)
            return

        result = result_obj
        self.audit_result = result
        self.summary_label.setText(
            f"共檢查 {result.total_records} 筆紀錄 ｜ 正常：{result.ok_count} ｜ "
            f"建立舊檔指紋：{result.backfilled_count} ｜ ❌ 缺檔：{result.missing_count} ｜ "
            f"📝 已變更：{result.modified_count} ｜ 💾 已另存備份：{result.backed_up_count}"
        )

        self.issue_tree.setUpdatesEnabled(False)
        try:
            self.issue_tree.clear()
            for issue in result.issues:
                file_name = Path(issue.saved_path).name
                if issue.status == "missing":
                    status_text = "❌ 缺檔（補抓回原路徑）"
                    detail_text = f"檔案已遺失（原大小：{self._format_size(issue.expected_size)}）"
                    checked = True
                elif issue.status == "modified":
                    status_text = "📝 已變更（另存 _原始檔）"
                    detail_text = (
                        f"雜湊不同：{self._format_size(issue.expected_size)} → "
                        f"{self._format_size(issue.actual_size)}"
                    )
                    checked = True
                else:
                    backup_name = Path(issue.existing_backup_path or "").name
                    status_text = "💾 已變更（已有原始備份）"
                    detail_text = f"已存在備份：{backup_name}"
                    checked = False

                item = QTreeWidgetItem(
                    [status_text, issue.target_folder, file_name, detail_text, issue.saved_path]
                )
                item.setFlags(
                    Qt.ItemFlag.ItemIsUserCheckable
                    | Qt.ItemFlag.ItemIsEnabled
                    | Qt.ItemFlag.ItemIsSelectable
                )
                item.setCheckState(
                    0, Qt.CheckState.Checked if checked else Qt.CheckState.Unchecked
                )
                item.setData(0, Qt.ItemDataRole.UserRole, issue)
                self.issue_tree.addTopLevelItem(item)
        finally:
            self.issue_tree.setUpdatesEnabled(True)

        has_actionable = len(result.issues) > 0
        self.repair_btn.setEnabled(has_actionable)
        self.select_all_btn.setEnabled(has_actionable)
        self.unselect_all_btn.setEnabled(has_actionable)
        if not result.issues:
            self.progress_label.setText("太棒了！所有資料庫紀錄之本機檔案皆完整無缺且未遭修改。")
        else:
            self.progress_label.setText("請勾選要補抓或另存原始檔的項目後，點擊「開始補齊缺檔 / 另存原始檔」。")

    def _set_all_checks(self, checked: bool) -> None:
        state = Qt.CheckState.Checked if checked else Qt.CheckState.Unchecked
        for idx in range(self.issue_tree.topLevelItemCount()):
            item = self.issue_tree.topLevelItem(idx)
            if not checked:
                item.setCheckState(0, state)
            else:
                issue = item.data(0, Qt.ItemDataRole.UserRole)
                is_actionable = isinstance(issue, oa.IntegrityIssue) and issue.status in (
                    "missing",
                    "modified",
                )
                item.setCheckState(0, Qt.CheckState.Checked if is_actionable else Qt.CheckState.Unchecked)

    def _collect_checked_issues(self) -> list[oa.IntegrityIssue]:
        selected: list[oa.IntegrityIssue] = []
        for idx in range(self.issue_tree.topLevelItemCount()):
            item = self.issue_tree.topLevelItem(idx)
            if item.checkState(0) == Qt.CheckState.Checked:
                issue = item.data(0, Qt.ItemDataRole.UserRole)
                if isinstance(issue, oa.IntegrityIssue):
                    selected.append(issue)
        return selected

    def _start_repair(self) -> None:
        if self.worker and self.worker.isRunning():
            return
        selected = self._collect_checked_issues()
        if not selected:
            QMessageBox.information(self, "提示", "請至少勾選一筆要補齊或另存原始檔的項目。")
            return

        self.repair_btn.setEnabled(False)
        self.reaudit_btn.setEnabled(False)
        self.select_all_btn.setEnabled(False)
        self.unselect_all_btn.setEnabled(False)
        self.stop_btn.setEnabled(True)
        self.progress_label.setText(f"正在連線 Classic Outlook 搜尋原信件（共 {len(selected)} 項）...")

        self.worker = RepairWorker(issues=selected, account_email=self.account_email)
        self.worker.progress_updated.connect(self._on_repair_progress)
        self.worker.finished_repair.connect(self._on_repair_finished)
        self.worker.start()

    def _stop_repair(self) -> None:
        stopped = False
        if self.audit_worker and self.audit_worker.isRunning():
            self.audit_worker.request_cancel()
            stopped = True
        if self.worker and self.worker.isRunning():
            self.worker.request_cancel()
            stopped = True
        if stopped:
            self.stop_btn.setEnabled(False)
            self.progress_label.setText("正在停止作業...")

    def _on_repair_progress(self, stats: dict, current_subject: str) -> None:
        short_subj = (current_subject[:40] + "...") if len(current_subject) > 40 else current_subject
        self.progress_label.setText(
            f"搜尋信箱中（已查 {stats.get('checked_mails', 0)} 封）｜"
            f"已補缺檔 {stats.get('restored_missing', 0)}、已另存原始檔 {stats.get('saved_original_backups', 0)}｜{short_subj}"
        )

    def _on_repair_finished(self, stats: dict, error_msg: str) -> None:
        self.stop_btn.setEnabled(False)
        self.reaudit_btn.setEnabled(True)
        self.run_audit()
        if self.on_repaired is not None:
            self.on_repaired()

        if error_msg:
            self.progress_label.setText(f"補齊失敗：{error_msg}")
            QMessageBox.warning(self, "補齊作業失敗", error_msg)
            return

        summary = (
            f"補齊作業完成：\n"
            f"• 補齊缺檔：{stats.get('restored_missing', 0)} 筆\n"
            f"• 另存原始檔（_原始檔）：{stats.get('saved_original_backups', 0)} 筆\n"
            f"• 已有相同備份略過：{stats.get('skipped_existing_backup', 0)} 筆\n"
            f"• Outlook 找不到原信件：{stats.get('not_found', 0)} 筆\n"
            f"• 錯誤：{stats.get('errors', 0)} 筆"
        )
        self.progress_label.setText(summary.replace("\n", " ｜ "))
        QMessageBox.information(self, "補齊完成", summary)

    def closeEvent(self, event) -> None:
        if self.audit_worker and self.audit_worker.isRunning():
            self.audit_worker.request_cancel()
            self.audit_worker.wait(5000)
        if self.worker and self.worker.isRunning():
            self.worker.request_cancel()
            self.worker.wait(5000)
        super().closeEvent(event)


class MainWindow(QMainWindow):
    """Outlook 附件自動分類歸檔工具主視窗。"""

    def __init__(self) -> None:
        super().__init__()
        self.setWindowTitle(f"Outlook 附件自動分類歸檔工具 {oa.APP_VERSION}")
        app_icon = _resolve_app_icon()
        if not app_icon.isNull():
            self.setWindowIcon(app_icon)
        self.resize(1040, 720)
        self.worker: ArchiveWorker | None = None
        self.app_config = oa.load_app_config(oa.CONFIG_FILE)
        oa.ensure_rules_file(oa.RULES_FILE)
        self.rules: list[oa.ClassificationRule] = [] # type: ignore
        self._report_records: list[oa.ArchiveReportRecord] = [] # type: ignore
        self._filtered_report_records: list[oa.ArchiveReportRecord] = [] # type: ignore
        self._last_history_sig: tuple[int, str] | None = None
        self._syncing_rule_form = False
        self._force_quit = False
        self._tray_notified = False
        self.tray_icon: QSystemTrayIcon | None = None

        self.settings = QSettings("OutlookArchiver", "CADTool")
        saved_mode = str(self.settings.value("ui/theme_mode", "system"))
        self.theme_mode = saved_mode if saved_mode in ("system", "light", "dark") else "system"
        self._active_theme = _THEMES["light"]

        self._build_ui()
        self._apply_theme()
        self._setup_tray_icon(app_icon)

        app = QApplication.instance()
        if app is not None:
            app.styleHints().colorSchemeChanged.connect(self._on_system_color_scheme_changed)
            app.commitDataRequest.connect(self._on_commit_data_request)
            app.aboutToQuit.connect(self._cleanup_tray_icon)

        self._load_rules_into_editor()
        self._load_history_table()

    def _setup_tray_icon(self, app_icon: QIcon) -> None:
        """初始化系統匣圖示與右鍵常駐選單。"""
        if not QSystemTrayIcon.isSystemTrayAvailable():
            return

        tray_icon = (
            app_icon
            if not app_icon.isNull()
            else self.style().standardIcon(QStyle.StandardPixmap.SP_DesktopIcon)
        )
        tray = QSystemTrayIcon(tray_icon, self)
        tray.setToolTip(f"Outlook 附件自動分類歸檔工具 {oa.APP_VERSION}")

        tray_menu = QMenu(self)
        show_action = tray_menu.addAction("開啟主視窗")
        show_action.triggered.connect(self._restore_from_tray)
        run_action = tray_menu.addAction("立即執行正式歸檔")
        run_action.triggered.connect(self._trigger_run_from_tray)
        open_dir_action = tray_menu.addAction("開啟歸檔根目錄")
        open_dir_action.triggered.connect(self._open_output_dir)
        tray_menu.addSeparator()
        quit_action = tray_menu.addAction("結束程式")
        quit_action.triggered.connect(self._quit_application)

        tray.setContextMenu(tray_menu)
        tray.activated.connect(self._on_tray_activated)
        tray.show()
        self.tray_icon = tray

        app = QApplication.instance()
        if app is not None:
            app.setQuitOnLastWindowClosed(False)

    def _cleanup_tray_icon(self) -> None:
        if self.tray_icon is not None:
            self.tray_icon.hide()

    def _on_commit_data_request(self, _manager) -> None:
        self._force_quit = True

    def _restore_from_tray(self) -> None:
        self.showNormal()
        self.raise_()
        self.activateWindow()
        if hasattr(self, "tabs") and hasattr(self, "_history_tab"):
            if self.tabs.currentWidget() is self._history_tab:
                self._load_history_table()

    def _on_tray_activated(self, reason: QSystemTrayIcon.ActivationReason) -> None:
        if reason in (
            QSystemTrayIcon.ActivationReason.DoubleClick,
            QSystemTrayIcon.ActivationReason.Trigger,
        ):
            self._restore_from_tray()

    def _trigger_run_from_tray(self) -> None:
        if self.worker and self.worker.isRunning():
            self._restore_from_tray()
            return
        self._start_run(dry_run=False)

    def _quit_application(self) -> None:
        self._force_quit = True
        self._save_app_config()
        if self.worker and self.worker.isRunning():
            self.worker.request_cancel()
            self.worker.wait(5000)
        self._cleanup_tray_icon()
        app = QApplication.instance()
        if app is not None:
            app.quit()
        else:
            self.close()

    def _resolve_effective_theme_name(self) -> str:
        if self.theme_mode in ("light", "dark"):
            return self.theme_mode
        return _detect_system_theme()

    def _apply_theme(self) -> None:
        app = QApplication.instance()
        if app is not None:
            hints = app.styleHints()
            try:
                if self.theme_mode == "dark" and hasattr(hints, "setColorScheme"):
                    hints.setColorScheme(Qt.ColorScheme.Dark)
                elif self.theme_mode == "light" and hasattr(hints, "setColorScheme"):
                    hints.setColorScheme(Qt.ColorScheme.Light)
                elif self.theme_mode == "system" and hasattr(hints, "unsetColorScheme"):
                    hints.unsetColorScheme()
            except Exception:
                pass

        effective = self._resolve_effective_theme_name()
        theme = _THEMES[effective]
        self._active_theme = theme

        self.setStyleSheet(_build_stylesheet(theme))
        self.title_label.setStyleSheet(
            f"font-size: 19px; font-weight: bold; color: {theme['title_text']};"
        )
        self.status_label.setStyleSheet(f"color: {theme['muted_text']}; font-size: 12px;")
        self.hint_label.setStyleSheet(
            f"color: {theme['hint_text']}; background: {theme['hint_bg']}; "
            f"border: 1px solid {theme['hint_border']}; border-radius: 6px; padding: 8px;"
        )
        for card in self.stat_cards:
            card.apply_theme(theme)

    def _on_theme_changed(self, _index: int) -> None:
        selected_mode = str(self.theme_combo.currentData() or "system")
        self.theme_mode = selected_mode
        self.settings.setValue("ui/theme_mode", selected_mode)
        self._apply_theme()

    def _on_system_color_scheme_changed(self, _scheme) -> None:
        if self.theme_mode == "system":
            self._apply_theme()

    def _build_ui(self) -> None:
        central = QWidget()
        self.setCentralWidget(central)
        root_layout = QVBoxLayout(central)
        root_layout.setContentsMargins(14, 12, 14, 12)
        root_layout.setSpacing(10)

        # 頂部標題列
        header_layout = QHBoxLayout()
        title_col = QVBoxLayout()
        self.title_label = QLabel(f"Outlook 附件自動分類歸檔工具 {oa.APP_VERSION}")
        self.status_label = QLabel("就緒（使用 Classic Outlook COM 介面）")
        title_col.addWidget(self.title_label)
        title_col.addWidget(self.status_label)

        theme_label = QLabel("主題：")
        self.theme_combo = QComboBox()
        self.theme_combo.addItem("系統設定", "system")
        self.theme_combo.addItem("淺色", "light")
        self.theme_combo.addItem("深色", "dark")
        idx = self.theme_combo.findData(self.theme_mode)
        self.theme_combo.setCurrentIndex(idx if idx >= 0 else 0)
        self.theme_combo.currentIndexChanged.connect(self._on_theme_changed)

        open_out_btn = QPushButton("開啟歸檔根目錄")
        open_out_btn.clicked.connect(self._open_output_dir)
        open_log_btn = QPushButton("開啟 Log 檔")
        open_log_btn.clicked.connect(self._open_log_file)

        header_layout.addLayout(title_col)
        header_layout.addStretch()
        header_layout.addWidget(theme_label)
        header_layout.addWidget(self.theme_combo)
        header_layout.addWidget(open_out_btn)
        header_layout.addWidget(open_log_btn)
        root_layout.addLayout(header_layout)

        # 分頁容器
        self.tabs = QTabWidget()
        self._runner_tab = self._build_runner_tab()
        self._rules_tab = self._build_rules_tab()
        self._history_tab = self._build_history_tab()
        self.tabs.addTab(self._runner_tab, "執行與監控")
        self.tabs.addTab(self._rules_tab, "分類規則設定 (rules.md)")
        self.tabs.addTab(self._history_tab, "已歸檔報表")
        self.tabs.currentChanged.connect(self._on_tab_changed)
        root_layout.addWidget(self.tabs)

    def _on_tab_changed(self, index: int) -> None:
        if self.tabs.widget(index) is self._history_tab:
            self._load_history_table()

    # ------------------------------------------------------------------
    # Tab 1: 執行與監控
    # ------------------------------------------------------------------
    def _build_runner_tab(self) -> QWidget:
        tab = QWidget()
        layout = QVBoxLayout(tab)
        layout.setContentsMargins(12, 12, 12, 12)
        layout.setSpacing(10)

        # 參數區
        cfg_box = QGroupBox("執行參數")
        cfg_grid = QGridLayout(cfg_box)
        cfg_grid.setSpacing(8)

        cfg_grid.addWidget(QLabel("輸出根目錄："), 0, 0)
        self.output_dir_edit = QLineEdit(self.app_config.output_root_dir)
        self.output_dir_edit.editingFinished.connect(self._save_app_config)
        browse_btn = QPushButton("瀏覽...")
        browse_btn.clicked.connect(self._browse_output_dir)
        cfg_grid.addWidget(self.output_dir_edit, 0, 1, 1, 3)
        cfg_grid.addWidget(browse_btn, 0, 4)

        cfg_grid.addWidget(QLabel("掃描最近天數："), 1, 0)
        self.days_spin = QSpinBox()
        self.days_spin.setRange(0, 3650)
        self.days_spin.setValue(self.app_config.days_back)
        self.days_spin.setSpecialValueText("0（不限天數）")
        self.days_spin.valueChanged.connect(lambda _val: self._save_app_config())
        cfg_grid.addWidget(self.days_spin, 1, 1)

        cfg_grid.addWidget(QLabel("目標信箱（選填）："), 1, 2)
        self.account_edit = QLineEdit(self.app_config.target_account_email)
        self.account_edit.setPlaceholderText("留空使用 Outlook 預設帳號")
        self.account_edit.editingFinished.connect(self._save_app_config)
        cfg_grid.addWidget(self.account_edit, 1, 3, 1, 2)
        layout.addWidget(cfg_box)

        # 按鈕列
        btn_row = QHBoxLayout()
        self.run_btn = QPushButton("▶ 開始正式歸檔")
        self.run_btn.setObjectName("PrimaryBtn")
        self.run_btn.clicked.connect(lambda: self._start_run(dry_run=False))

        self.dry_run_btn = QPushButton("🧪 模擬測試 (Dry-Run)")
        self.dry_run_btn.clicked.connect(lambda: self._start_run(dry_run=True))

        self.stop_btn = QPushButton("⏹ 停止")
        self.stop_btn.setObjectName("DangerBtn")
        self.stop_btn.setEnabled(False)
        self.stop_btn.clicked.connect(self._stop_run)

        self.schedule_btn = QPushButton("⏰ 自動排程")
        self.schedule_btn.clicked.connect(self._open_schedule_dialog)

        clear_log_btn = QPushButton("清除畫面日誌")
        clear_log_btn.clicked.connect(lambda: self.log_view.clear())

        btn_row.addWidget(self.run_btn)
        btn_row.addWidget(self.dry_run_btn)
        btn_row.addWidget(self.stop_btn)
        btn_row.addWidget(self.schedule_btn)
        btn_row.addStretch()
        btn_row.addWidget(clear_log_btn)
        layout.addLayout(btn_row)

        # 統計卡片
        cards_row = QHBoxLayout()
        self.card_scanned = StatCard("已掃描信件", "#2563EB")
        self.card_skipped_checked = StatCard("略過已檢查", "#64748B")
        self.card_saved = StatCard("儲存 / 預計儲存附件", "#16A34A")
        self.card_skipped_att = StatCard("排除簽名圖 / 非檔案", "#D97706")
        self.card_errors = StatCard("錯誤數", "#DC2626")
        self.stat_cards = (
            self.card_scanned,
            self.card_skipped_checked,
            self.card_saved,
            self.card_skipped_att,
            self.card_errors,
        )
        for card in self.stat_cards:
            cards_row.addWidget(card)
        layout.addLayout(cards_row)

        # 即時執行日誌
        log_box = QGroupBox("即時執行日誌")
        log_layout = QVBoxLayout(log_box)
        self.log_view = QPlainTextEdit()
        self.log_view.setReadOnly(True)
        self.log_view.setFont(QFont("Consolas", 10))
        self.log_view.setMaximumBlockCount(3000)
        log_layout.addWidget(self.log_view)
        layout.addWidget(log_box, stretch=1)

        return tab

    # ------------------------------------------------------------------
    # Tab 2: 分類規則編輯器
    # ------------------------------------------------------------------
    def _build_rules_tab(self) -> QWidget:
        tab = QWidget()
        layout = QVBoxLayout(tab)
        layout.setContentsMargins(12, 12, 12, 12)
        layout.setSpacing(8)

        self.hint_label = QLabel(
            "說明：由上往下依序比對（兩階段：先比對主旨 / 寄件人 / Email / 附件檔名；全部未命中時再比對內文）。"
            "同一欄位多個關鍵字請用逗號「,」或頓號「、」分隔。"
        )
        self.hint_label.setWordWrap(True)
        layout.addWidget(self.hint_label)

        splitter = QSplitter(Qt.Orientation.Horizontal)

        # 左側規則清單與排序按鈕
        left_widget = QWidget()
        left_layout = QVBoxLayout(left_widget)
        left_layout.setContentsMargins(0, 0, 0, 0)

        self.rule_list = QListWidget()
        self.rule_list.currentRowChanged.connect(self._on_rule_selected)
        left_layout.addWidget(self.rule_list)

        list_btns = QHBoxLayout()
        add_btn = QPushButton("＋ 新增")
        add_btn.clicked.connect(self._add_rule)
        up_btn = QPushButton("↑ 上移")
        up_btn.clicked.connect(lambda: self._move_rule(-1))
        down_btn = QPushButton("↓ 下移")
        down_btn.clicked.connect(lambda: self._move_rule(1))
        del_btn = QPushButton("🗑 刪除")
        del_btn.clicked.connect(self._delete_rule)
        for btn in (add_btn, up_btn, down_btn, del_btn):
            list_btns.addWidget(btn)
        left_layout.addLayout(list_btns)
        splitter.addWidget(left_widget)

        # 右側欄位編輯表單
        right_box = QGroupBox("規則明細（即時暫存，按右下角「儲存至 rules.md」生效）")
        form = QFormLayout(right_box)
        form.setSpacing(10)

        self.rule_folder_edit = QLineEdit()
        self.rule_subjects_edit = QLineEdit()
        self.rule_senders_edit = QLineEdit()
        self.rule_emails_edit = QLineEdit()
        self.rule_attachments_edit = QLineEdit()
        self.rule_bodies_edit = QLineEdit()

        for widget in (
            self.rule_folder_edit,
            self.rule_subjects_edit,
            self.rule_senders_edit,
            self.rule_emails_edit,
            self.rule_attachments_edit,
            self.rule_bodies_edit,
        ):
            widget.textChanged.connect(self._on_rule_form_edited)

        form.addRow("目標資料夾名稱：", self.rule_folder_edit)
        form.addRow("主旨包含：", self.rule_subjects_edit)
        form.addRow("寄件人包含：", self.rule_senders_edit)
        form.addRow("Email 包含：", self.rule_emails_edit)
        form.addRow("附件包含（整封連動）：", self.rule_attachments_edit)
        form.addRow("內文包含（第二階段備援）：", self.rule_bodies_edit)

        splitter.addWidget(right_box)
        splitter.setSizes([300, 660])
        layout.addWidget(splitter, stretch=1)

        bottom_row = QHBoxLayout()
        reload_btn = QPushButton("↻ 從 rules.md 重新載入")
        reload_btn.clicked.connect(self._load_rules_into_editor)
        save_btn = QPushButton("💾 儲存規則至 rules.md")
        save_btn.setObjectName("PrimaryBtn")
        save_btn.clicked.connect(self._save_rules_from_editor)
        bottom_row.addStretch()
        bottom_row.addWidget(reload_btn)
        bottom_row.addWidget(save_btn)
        layout.addLayout(bottom_row)

        return tab

    # ------------------------------------------------------------------
    # Tab 3: 已歸檔報表（依廠商 - 收件日期時間分類）
    # ------------------------------------------------------------------
    def _build_history_tab(self) -> QWidget:
        tab = QWidget()
        layout = QVBoxLayout(tab)
        layout.setContentsMargins(12, 12, 12, 12)
        layout.setSpacing(8)

        # 篩選與智慧搜尋區
        filter_box = QGroupBox("報表篩選與智慧搜尋（同時支援關鍵字與日期時間數字）")
        filter_layout = QVBoxLayout(filter_box)
        filter_layout.setSpacing(6)

        row1 = QHBoxLayout()
        row1.addWidget(QLabel("廠商："))
        self.history_vendor_combo = QComboBox()
        self.history_vendor_combo.setMinimumWidth(130)
        self.history_vendor_combo.addItem("全部廠商", "")
        self.history_vendor_combo.currentIndexChanged.connect(self._render_history_report)
        row1.addWidget(self.history_vendor_combo)

        row1.addWidget(QLabel("智慧搜尋："))
        self.history_search_edit = QLineEdit()
        self.history_search_edit.setClearButtonEnabled(True)
        self.history_search_edit.setPlaceholderText(
            "輸入關鍵字或數字日期時間（例：4070、10220240、10221440、單井 11200345）..."
        )
        self.history_search_edit.textChanged.connect(self._on_history_search_triggered)
        self.history_search_edit.returnPressed.connect(self._on_history_search_triggered)
        row1.addWidget(self.history_search_edit, stretch=1)

        today_btn = QPushButton("今天")
        today_btn.clicked.connect(lambda: self._insert_quick_search(datetime.now().strftime("%Y%m%d")))
        now_btn = QPushButton("目前 ±5分")
        now_btn.clicked.connect(lambda: self._insert_quick_search(datetime.now().strftime("%Y%m%d%H%M")))

        refresh_btn = QPushButton("↻ 重新整理")
        refresh_btn.clicked.connect(self._load_history_table)
        check_integrity_btn = QPushButton("🔍 檢查缺檔 / 變更")
        check_integrity_btn.clicked.connect(self._open_integrity_dialog)
        export_btn = QPushButton("📤 匯出 CSV")
        export_btn.clicked.connect(self._export_history_csv)
        reset_db_btn = QPushButton("🗑 清空防重複紀錄")
        reset_db_btn.setObjectName("DangerBtn")
        reset_db_btn.clicked.connect(self._clear_state_db)

        row1.addWidget(today_btn)
        row1.addWidget(now_btn)
        row1.addWidget(refresh_btn)
        row1.addWidget(check_integrity_btn)
        row1.addWidget(export_btn)
        row1.addWidget(reset_db_btn)
        filter_layout.addLayout(row1)

        self.history_search_hint_label = QLabel("")
        self.history_search_hint_label.setStyleSheet("font-size: 12px;")
        self.history_search_hint_label.setVisible(False)
        filter_layout.addWidget(self.history_search_hint_label)

        layout.addWidget(filter_box)

        # 報表摘要與操作列
        summary_row = QHBoxLayout()
        self.history_summary_label = QLabel("報表統計：0 家廠商 ｜ 0 筆時間批次 ｜ 0 個檔案")
        self.history_summary_label.setStyleSheet("font-weight: 600;")

        expand_all_btn = QPushButton("展開全部")
        expand_all_btn.clicked.connect(lambda: self.history_tree.expandAll())
        collapse_all_btn = QPushButton("收合全部")
        collapse_all_btn.clicked.connect(lambda: self.history_tree.collapseAll())
        open_folder_btn = QPushButton("開啟選取資料夾")
        open_folder_btn.clicked.connect(self._open_selected_history_folder)
        open_html_btn = QPushButton("查看信件內容 (.html)")
        open_html_btn.clicked.connect(self._open_selected_history_html)

        summary_row.addWidget(self.history_summary_label)
        summary_row.addStretch()
        summary_row.addWidget(expand_all_btn)
        summary_row.addWidget(collapse_all_btn)
        summary_row.addWidget(open_folder_btn)
        summary_row.addWidget(open_html_btn)
        layout.addLayout(summary_row)

        # 廠商 - 日期時間樹狀報表
        self.history_tree = QTreeWidget()
        self.history_tree.setColumnCount(5)
        self.history_tree.setHeaderLabels(
            ["廠商 / 收件批次 / 檔名", "副檔名", "收件日期時間", "數量 / 歸檔時間", "完整路徑（雙擊檔案開啟）"]
        )
        self.history_tree.setAlternatingRowColors(True)
        self.history_tree.setSelectionMode(QTreeWidget.SelectionMode.SingleSelection)
        self.history_tree.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        self.history_tree.customContextMenuRequested.connect(self._show_history_context_menu)
        self.history_tree.itemDoubleClicked.connect(self._open_history_item)

        copy_shortcut = QShortcut(QKeySequence.StandardKey.Copy, self.history_tree)
        copy_shortcut.setContext(Qt.ShortcutContext.WidgetWithChildrenShortcut)
        copy_shortcut.activated.connect(self._copy_selected_history_text)

        header = self.history_tree.header()
        header.setSectionResizeMode(0, QHeaderView.ResizeMode.Interactive)
        header.setSectionResizeMode(1, QHeaderView.ResizeMode.ResizeToContents)
        header.setSectionResizeMode(2, QHeaderView.ResizeMode.ResizeToContents)
        header.setSectionResizeMode(3, QHeaderView.ResizeMode.ResizeToContents)
        header.setSectionResizeMode(4, QHeaderView.ResizeMode.Stretch)
        self.history_tree.setColumnWidth(0, 280)

        layout.addWidget(self.history_tree, stretch=1)

        return tab

    # ------------------------------------------------------------------
    # 執行與日誌處理
    # ------------------------------------------------------------------
    def _collect_app_config(self) -> oa.AppConfig:
        output_text = self.output_dir_edit.text().strip() or self.app_config.output_root_dir
        return oa.AppConfig(
            output_root_dir=output_text,
            days_back=self.days_spin.value(),
            target_account_email=self.account_edit.text().strip(),
            target_folder_name=self.app_config.target_folder_name,
        )

    def _save_app_config(self) -> None:
        self.app_config = self._collect_app_config()
        try:
            oa.save_app_config(self.app_config, oa.CONFIG_FILE)
        except Exception as exc:
            self.status_label.setText(f"儲存設定檔失敗：{exc}")

    def _open_schedule_dialog(self) -> None:
        self._save_app_config()
        dialog = ScheduleDialog(self)
        dialog.exec()

    def _browse_output_dir(self) -> None:
        chosen = QFileDialog.getExistingDirectory(self, "選擇附件輸出根目錄", self.output_dir_edit.text())
        if chosen:
            self.output_dir_edit.setText(chosen)
            self._save_app_config()

    def _open_output_dir(self) -> None:
        target = Path(self.output_dir_edit.text().strip() or self.app_config.output_root_dir)
        target.mkdir(parents=True, exist_ok=True)
        QDesktopServices.openUrl(QUrl.fromLocalFile(str(target)))

    def _open_log_file(self) -> None:
        if oa.LOG_FILE_PATH.exists():
            QDesktopServices.openUrl(QUrl.fromLocalFile(str(oa.LOG_FILE_PATH)))
        else:
            QMessageBox.information(self, "提示", "尚未產生日誌檔案。")

    def _start_run(self, *, dry_run: bool) -> None:
        if self.worker and self.worker.isRunning():
            return

        self._save_app_config()
        output_root = Path(self.app_config.output_root_dir)
        days_val = self.app_config.days_back
        days_back = None if days_val == 0 else days_val
        account = self.app_config.target_account_email or None

        for card in (
            self.card_scanned,
            self.card_skipped_checked,
            self.card_saved,
            self.card_skipped_att,
            self.card_errors,
        ):
            card.set_value(0)

        self.run_btn.setEnabled(False)
        self.dry_run_btn.setEnabled(False)
        self.stop_btn.setEnabled(True)
        self.status_label.setText("正在執行模擬測試..." if dry_run else "正在掃描並歸檔 Outlook 附件...")

        self.worker = ArchiveWorker(
            dry_run=dry_run,
            days_back=days_back,
            account_email=account,
            output_root=output_root,
            ignore_inline=oa.IGNORE_INLINE_IMAGES,
            use_datetime_subfolder=oa.USE_DATETIME_SUBFOLDER,
            save_email_html=oa.SAVE_EMAIL_HTML,
        )
        self.worker.log_received.connect(self._append_log_line)
        self.worker.progress_updated.connect(self._on_progress_updated)
        self.worker.finished_run.connect(self._on_run_finished)
        self.worker.start()

    def _stop_run(self) -> None:
        if self.worker and self.worker.isRunning():
            self.worker.request_cancel()
            self.stop_btn.setEnabled(False)
            self.status_label.setText("正在安全停止掃描...")

    def _append_log_line(self, levelno: int, message: str) -> None:
        fmt = QTextCharFormat()
        if levelno >= logging.ERROR:
            fmt.setForeground(QColor(self._active_theme["log_error"]))
        elif levelno >= logging.WARNING:
            fmt.setForeground(QColor(self._active_theme["log_warning"]))
        elif "[DRY-RUN]" in message or "已儲存附件" in message:
            fmt.setForeground(QColor(self._active_theme["log_success"]))
        else:
            fmt.setForeground(QColor(self._active_theme["log_info"]))

        cursor = self.log_view.textCursor()
        cursor.movePosition(QTextCursor.MoveOperation.End)
        cursor.insertText(message + "\n", fmt)
        self.log_view.setTextCursor(cursor)
        self.log_view.ensureCursorVisible()

    def _on_progress_updated(self, stats: dict, current_subject: str) -> None:
        self.card_scanned.set_value(stats.get("scanned_mails", 0))
        self.card_skipped_checked.set_value(stats.get("skipped_checked", 0))
        self.card_saved.set_value(stats.get("saved_attachments", 0))
        self.card_skipped_att.set_value(stats.get("skipped_attachments", 0))
        self.card_errors.set_value(stats.get("errors", 0))
        short_subj = (current_subject[:45] + "...") if len(current_subject) > 45 else current_subject
        self.status_label.setText(f"處理中：{short_subj}")

    def _on_run_finished(self, stats: dict, error_msg: str) -> None:
        self.card_scanned.set_value(stats.get("scanned_mails", 0))
        self.card_skipped_checked.set_value(stats.get("skipped_checked", 0))
        self.card_saved.set_value(stats.get("saved_attachments", 0))
        self.card_skipped_att.set_value(stats.get("skipped_attachments", 0))
        self.card_errors.set_value(stats.get("errors", 0))

        self.run_btn.setEnabled(True)
        self.dry_run_btn.setEnabled(True)
        self.stop_btn.setEnabled(False)
        self._load_history_table()

        if error_msg:
            self.status_label.setText(f"執行失敗：{error_msg}")
            if self.isVisible():
                QMessageBox.warning(self, "執行錯誤", error_msg)
            elif self.tray_icon is not None and self.tray_icon.isVisible():
                self.tray_icon.showMessage(
                    "歸檔執行失敗",
                    error_msg,
                    QSystemTrayIcon.MessageIcon.Warning,
                    4000,
                )
        else:
            summary_msg = (
                f"完成：掃描 {stats.get('scanned_mails', 0)} 封，儲存 {stats.get('saved_attachments', 0)} 個附件"
            )
            self.status_label.setText(summary_msg)
            if (
                not self.isVisible()
                and self.tray_icon is not None
                and self.tray_icon.isVisible()
                and stats.get("saved_attachments", 0) > 0
            ):
                self.tray_icon.showMessage(
                    f"Outlook 附件歸檔完成",
                    summary_msg,
                    QSystemTrayIcon.MessageIcon.Information,
                    3000,
                )

    # ------------------------------------------------------------------
    # 規則編輯器邏輯
    # ------------------------------------------------------------------
    def _load_rules_into_editor(self) -> None:
        try:
            self.rules = oa.parse_rules_markdown(oa.RULES_FILE)
        except Exception as exc:
            QMessageBox.warning(self, "讀取失敗", f"無法讀取 rules.md：{exc}")
            self.rules = []
        self._refresh_rule_list(selected_row=0 if self.rules else -1)

    def _refresh_rule_list(self, selected_row: int) -> None:
        self.rule_list.blockSignals(True)
        self.rule_list.clear()
        for rule in self.rules:
            self.rule_list.addItem(QListWidgetItem(rule.folder_name))
        self.rule_list.blockSignals(False)

        if 0 <= selected_row < len(self.rules):
            self.rule_list.setCurrentRow(selected_row)
            self._on_rule_selected(selected_row)
        else:
            self._clear_rule_form()

    def _clear_rule_form(self) -> None:
        self._syncing_rule_form = True
        for edit in (
            self.rule_folder_edit,
            self.rule_subjects_edit,
            self.rule_senders_edit,
            self.rule_emails_edit,
            self.rule_attachments_edit,
            self.rule_bodies_edit,
        ):
            edit.clear()
            edit.setEnabled(False)
        self._syncing_rule_form = False

    def _on_rule_selected(self, row: int) -> None:
        if row < 0 or row >= len(self.rules):
            self._clear_rule_form()
            return
        rule = self.rules[row]
        self._syncing_rule_form = True
        for edit in (
            self.rule_folder_edit,
            self.rule_subjects_edit,
            self.rule_senders_edit,
            self.rule_emails_edit,
            self.rule_attachments_edit,
            self.rule_bodies_edit,
        ):
            edit.setEnabled(True)
        self.rule_folder_edit.setText(rule.folder_name)
        self.rule_subjects_edit.setText(", ".join(rule.subjects))
        self.rule_senders_edit.setText(", ".join(rule.senders))
        self.rule_emails_edit.setText(", ".join(rule.emails))
        self.rule_attachments_edit.setText(", ".join(rule.attachments))
        self.rule_bodies_edit.setText(", ".join(rule.bodies))
        self._syncing_rule_form = False

    @staticmethod
    def _split_input(text: str) -> tuple[str, ...]:
        return tuple(p.strip() for p in re.split(r"[,、]", text) if p.strip())

    def _on_rule_form_edited(self) -> None:
        if self._syncing_rule_form:
            return
        row = self.rule_list.currentRow()
        if row < 0 or row >= len(self.rules):
            return

        folder_name = self.rule_folder_edit.text().strip() or "未命名資料夾"
        self.rules[row] = oa.ClassificationRule(
            folder_name=oa.sanitize_filename(folder_name),
            subjects=self._split_input(self.rule_subjects_edit.text()),
            senders=self._split_input(self.rule_senders_edit.text()),
            emails=self._split_input(self.rule_emails_edit.text()),
            attachments=self._split_input(self.rule_attachments_edit.text()),
            bodies=self._split_input(self.rule_bodies_edit.text()),
        )
        item = self.rule_list.item(row)
        if item is not None:
            item.setText(self.rules[row].folder_name)

    def _add_rule(self) -> None:
        new_rule = oa.ClassificationRule("新廠商", (), (), (), (), ())
        self.rules.append(new_rule)
        self._refresh_rule_list(len(self.rules) - 1)
        self.rule_folder_edit.setFocus()
        self.rule_folder_edit.selectAll()

    def _move_rule(self, delta: int) -> None:
        row = self.rule_list.currentRow()
        target = row + delta
        if row < 0 or target < 0 or target >= len(self.rules):
            return
        self.rules[row], self.rules[target] = self.rules[target], self.rules[row]
        self._refresh_rule_list(target)

    def _delete_rule(self) -> None:
        row = self.rule_list.currentRow()
        if row < 0 or row >= len(self.rules):
            return
        name = self.rules[row].folder_name
        reply = QMessageBox.question(
            self,
            "確認刪除",
            f"確定要刪除規則「{name}」嗎？（需點擊儲存才會寫入 rules.md）",
        )
        if reply != QMessageBox.StandardButton.Yes:
            return
        del self.rules[row]
        next_row = min(row, len(self.rules) - 1)
        self._refresh_rule_list(next_row)

    def _save_rules_from_editor(self) -> None:
        try:
            oa.save_rules_markdown(oa.RULES_FILE, self.rules)
            self._load_rules_into_editor()
            QMessageBox.information(self, "儲存成功", f"已將 {len(self.rules)} 條規則寫入 rules.md。")
        except Exception as exc:
            QMessageBox.critical(self, "儲存失敗", f"寫入 rules.md 時發生錯誤：{exc}")

    # ------------------------------------------------------------------
    # 歸檔報表檢視器
    # ------------------------------------------------------------------
    def _load_history_table(self) -> None:
        rows: list[tuple[str, str, str]] = []
        sig: tuple[int, str] = (0, "")
        if oa.STATE_DB_PATH.exists():
            store = oa.StateStore(oa.STATE_DB_PATH)
            try:
                sig = store.get_downloaded_signature()
                rows = store.list_downloaded_attachments(limit=5000)
            finally:
                store.close()

        self._last_history_sig = sig
        self._report_records = oa.build_archive_report_records(rows)
        self._refresh_vendor_filter_options()
        self._render_history_report()

    def _refresh_vendor_filter_options(self) -> None:
        current_vendor = str(self.history_vendor_combo.currentData() or "")
        vendors = sorted({rec.vendor for rec in self._report_records})
        self.history_vendor_combo.blockSignals(True)
        self.history_vendor_combo.clear()
        self.history_vendor_combo.addItem("全部廠商", "")
        for vendor in vendors:
            self.history_vendor_combo.addItem(vendor, vendor)
        idx = self.history_vendor_combo.findData(current_vendor)
        self.history_vendor_combo.setCurrentIndex(idx if idx >= 0 else 0)
        self.history_vendor_combo.blockSignals(False)

    def _on_history_search_triggered(self, *_args) -> None:
        """關鍵字搜尋前先快速比對資料庫是否有變動，有新紀錄時自動重新整理。"""
        if oa.STATE_DB_PATH.exists():
            store = oa.StateStore(oa.STATE_DB_PATH)
            try:
                sig = store.get_downloaded_signature()
            finally:
                store.close()
            if sig != self._last_history_sig:
                self._load_history_table()
                return
        elif self._last_history_sig not in (None, (0, "")):
            self._load_history_table()
            return
        self._render_history_report()

    def _insert_quick_search(self, date_token: str) -> None:
        parsed = oa.parse_unified_report_query(self.history_search_edit.text(), tolerance_minutes=5)
        parts = [*parsed.keywords, date_token]
        self.history_search_edit.setText(" ".join(parts))

    def _render_history_report(self) -> None:
        vendor = str(self.history_vendor_combo.currentData() or "") or None
        parsed = oa.parse_unified_report_query(self.history_search_edit.text(), tolerance_minutes=5)

        if parsed.status_text:
            self.history_search_hint_label.setText(parsed.status_text)
            color = (
                self._active_theme["log_success"]
                if parsed.has_datetime_filter
                else self._active_theme["muted_text"]
            )
            self.history_search_hint_label.setStyleSheet(f"font-size: 12px; color: {color};")
            self.history_search_hint_label.setVisible(True)
        else:
            self.history_search_hint_label.setVisible(False)

        filtered = oa.filter_archive_report_records(
            self._report_records,
            vendor=vendor,
            keywords=parsed.keywords,
            time_windows=parsed.time_windows or None,
        )
        self._filtered_report_records = filtered
        grouped = oa.group_report_by_vendor_date(filtered)

        self.history_tree.setUpdatesEnabled(False)
        try:
            self.history_tree.clear()
            total_batches = 0
            bold_font = QFont(self.history_tree.font())
            bold_font.setBold(True)

            for vendor_name, batches in grouped:
                vendor_file_count = sum(len(items) for _, _, items in batches)
                total_batches += len(batches)
                vendor_dir = str(Path(batches[0][2][0].saved_path).parent.parent) if batches else ""

                vendor_item = QTreeWidgetItem(
                    [
                        f"📁 {vendor_name}",
                        "",
                        "",
                        f"共 {len(batches)} 批 / {vendor_file_count} 檔",
                        vendor_dir,
                    ]
                )
                vendor_item.setFont(0, bold_font)
                vendor_item.setData(0, Qt.ItemDataRole.UserRole, {"type": "vendor", "path": vendor_dir})

                for batch_label, batch_dt, items in batches:
                    dt_display = batch_dt.strftime("%Y-%m-%d %H:%M") if batch_dt else batch_label
                    batch_dir = str(Path(items[0].saved_path).parent)
                    html_candidate = Path(batch_dir) / oa.EMAIL_HTML_FILENAME
                    batch_prefix = "🕒" if not html_candidate.exists() else "✉"

                    batch_item = QTreeWidgetItem(
                        [
                            f"{batch_prefix} {batch_label}",
                            "",
                            dt_display,
                            f"{len(items)} 檔",
                            batch_dir,
                        ]
                    )
                    batch_item.setData(0, Qt.ItemDataRole.UserRole, {"type": "batch", "path": batch_dir})

                    for rec in items:
                        rec_dt_str = rec.received_dt.strftime("%Y-%m-%d %H:%M") if rec.received_dt else rec.batch_label
                        archived_str = rec.archived_at.replace("T", " ")
                        file_path_obj = Path(rec.filename)
                        file_item = QTreeWidgetItem(
                            [
                                file_path_obj.stem,
                                file_path_obj.suffix,
                                rec_dt_str,
                                archived_str,
                                rec.saved_path,
                            ]
                        )
                        file_item.setData(
                            0,
                            Qt.ItemDataRole.UserRole,
                            {"type": "file", "path": rec.saved_path, "filename": rec.filename, "stem": file_path_obj.stem},
                        )
                        batch_item.addChild(file_item)

                    vendor_item.addChild(batch_item)

                self.history_tree.addTopLevelItem(vendor_item)
                has_active_filter = bool(self.history_search_edit.text().strip() or vendor is not None)
                if has_active_filter:
                    vendor_item.setExpanded(True)
                    for b_idx in range(min(vendor_item.childCount(), 5)):
                        vendor_item.child(b_idx).setExpanded(True)
        finally:
            self.history_tree.setUpdatesEnabled(True)

        self.history_summary_label.setText(
            f"報表統計：{len(grouped)} 家廠商 ｜ {total_batches} 筆時間批次 ｜ {len(filtered)} 個檔案"
        )

    def _get_selected_node_info(self) -> dict[str, str] | None:
        item = self.history_tree.currentItem()
        if item is None:
            return None
        data = item.data(0, Qt.ItemDataRole.UserRole)
        return data if isinstance(data, dict) else None

    def _open_local_path(self, target_path: Path) -> None:
        if target_path.exists():
            QDesktopServices.openUrl(QUrl.fromLocalFile(str(target_path)))
        elif target_path.parent.exists():
            QDesktopServices.openUrl(QUrl.fromLocalFile(str(target_path.parent)))
        else:
            QMessageBox.warning(self, "路徑不存在", f"找不到檔案或目錄：\n{target_path}")

    def _open_history_item(self, item: QTreeWidgetItem, _col: int) -> None:
        data = item.data(0, Qt.ItemDataRole.UserRole)
        if not isinstance(data, dict):
            return
        if data.get("type") == "file":
            self._open_local_path(Path(data["path"]))

    def _open_selected_history_folder(self) -> None:
        info = self._get_selected_node_info()
        if not info:
            QMessageBox.information(self, "提示", "請先在下方報表中點選一筆廠商、批次或檔案。")
            return
        p = Path(info["path"])
        target_dir = p.parent if info.get("type") == "file" else p
        self._open_local_path(target_dir)

    def _open_selected_history_html(self) -> None:
        info = self._get_selected_node_info()
        if not info:
            QMessageBox.information(self, "提示", "請先點選一筆時間批次或檔案。")
            return
        p = Path(info["path"])
        if info.get("type") == "vendor":
            QMessageBox.information(self, "提示", "請展開廠商節點，點選底下的日期時間批次或檔案。")
            return
        batch_dir = p.parent if info.get("type") == "file" else p
        html_file = batch_dir / oa.EMAIL_HTML_FILENAME
        if html_file.exists():
            QDesktopServices.openUrl(QUrl.fromLocalFile(str(html_file)))
        else:
            QMessageBox.information(self, "未找到信件紀錄", f"此批次資料夾尚未產生 {oa.EMAIL_HTML_FILENAME}：\n{batch_dir}")

    def _copy_to_clipboard(self, text: str) -> None:
        cb = QApplication.clipboard()
        if cb is not None:
            cb.setText(text)
            self.status_label.setText(f"已複製：{text}")

    def _copy_selected_history_text(self) -> None:
        item = self.history_tree.currentItem()
        if item is None:
            return
        data = item.data(0, Qt.ItemDataRole.UserRole)
        if isinstance(data, dict) and data.get("type") == "file":
            self._copy_to_clipboard(data.get("stem", item.text(0)))
        else:
            self._copy_to_clipboard(item.text(0))

    def _show_history_context_menu(self, pos) -> None:
        item = self.history_tree.itemAt(pos)
        if item is None:
            return
        self.history_tree.setCurrentItem(item)
        data = item.data(0, Qt.ItemDataRole.UserRole)
        if not isinstance(data, dict):
            return

        menu = QMenu(self)
        node_type = data.get("type")
        if node_type == "file":
            open_file_act = QAction("開啟檔案", self)
            open_file_act.triggered.connect(lambda: self._open_local_path(Path(data["path"])))
            menu.addAction(open_file_act)

            copy_stem_act = QAction("複製檔名（不含副檔名）", self)
            copy_stem_act.triggered.connect(lambda: self._copy_to_clipboard(data.get("stem", item.text(0))))
            menu.addAction(copy_stem_act)

            copy_name_act = QAction("複製完整檔名", self)
            copy_name_act.triggered.connect(lambda: self._copy_to_clipboard(data.get("filename", "")))
            menu.addAction(copy_name_act)

            copy_path_act = QAction("複製完整路徑", self)
            copy_path_act.triggered.connect(lambda: self._copy_to_clipboard(data.get("path", "")))
            menu.addAction(copy_path_act)
            menu.addSeparator()

        open_dir_act = QAction("開啟所在資料夾", self)
        open_dir_act.triggered.connect(self._open_selected_history_folder)
        menu.addAction(open_dir_act)

        if node_type in ("batch", "file"):
            open_html_act = QAction("查看信件內容 (.html)", self)
            open_html_act.triggered.connect(self._open_selected_history_html)
            menu.addAction(open_html_act)

        menu.exec(self.history_tree.viewport().mapToGlobal(pos))

    def _export_history_csv(self) -> None:
        if not self._filtered_report_records:
            QMessageBox.information(self, "無資料可匯出", "目前篩選結果沒有已歸檔紀錄。")
            return

        default_name = f"歸檔報表_{datetime.now().strftime('%Y%m%d_%H%M')}.csv"
        save_path, _ = QFileDialog.getSaveFileName(
            self,
            "匯出已歸檔報表 (CSV)",
            str(oa.OUTPUT_ROOT_DIR / default_name),
            "CSV 檔案 (*.csv)",
        )
        if not save_path:
            return

        try:
            with open(save_path, "w", newline="", encoding="utf-8-sig") as f:
                writer = csv.writer(f)
                writer.writerow(["廠商名稱", "收件批次", "收件日期時間", "檔名", "副檔名", "歸檔時間", "完整路徑"])
                for rec in self._filtered_report_records:
                    dt_str = rec.received_dt.strftime("%Y-%m-%d %H:%M") if rec.received_dt else rec.batch_label
                    p_name = Path(rec.filename)
                    writer.writerow(
                        [
                            rec.vendor,
                            rec.batch_label,
                            dt_str,
                            p_name.stem,
                            p_name.suffix,
                            rec.archived_at.replace("T", " "),
                            rec.saved_path,
                        ]
                    )
            QMessageBox.information(
                self,
                "匯出完成",
                f"已匯出 {len(self._filtered_report_records)} 筆紀錄至：\n{save_path}",
            )
        except Exception as exc:
            QMessageBox.critical(self, "匯出失敗", f"無法儲存 CSV 檔案：\n{exc}")

    def _clear_state_db(self) -> None:
        if self.worker and self.worker.isRunning():
            QMessageBox.warning(self, "請稍候", "執行中無法清空防重複紀錄。")
            return
        reply = QMessageBox.warning(
            self,
            "確認清空防重複紀錄",
            "清空 state.db 後，下次執行將會重新檢查並下載過去掃描範圍內的信件附件（已存在的檔案會加上 _1、_2 避免覆蓋）。\n\n確定要清空嗎？",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            QMessageBox.StandardButton.No,
        )
        if reply != QMessageBox.StandardButton.Yes:
            return

        store = oa.StateStore(oa.STATE_DB_PATH)
        try:
            store.clear_all()
        finally:
            store.close()
        self._load_history_table()
        QMessageBox.information(self, "完成", "已清空防重複紀錄。")

    def _open_integrity_dialog(self) -> None:
        if self.worker and self.worker.isRunning():
            QMessageBox.warning(self, "請稍候", "正在執行歸檔作業，請稍後再進行缺檔與變更檢查。")
            return
        account = self.account_edit.text().strip() or None
        dialog = IntegrityCheckDialog(
            account_email=account,
            on_repaired=self._load_history_table,
            parent=self,
        )
        dialog.exec()

    def closeEvent(self, event) -> None:
        self._save_app_config()
        if (
            not self._force_quit
            and self.tray_icon is not None
            and self.tray_icon.isVisible()
        ):
            event.ignore()
            self.hide()
            if not self._tray_notified:
                self._tray_notified = True
                self.tray_icon.showMessage(
                    f"Outlook 附件自動分類歸檔工具 {oa.APP_VERSION}",
                    "主視窗已縮至系統列背景常駐；可點擊圖示重新開啟，或右鍵選擇「結束程式」。",
                    QSystemTrayIcon.MessageIcon.Information,
                    3000,
                )
            return

        if self.worker and self.worker.isRunning():
            self.worker.request_cancel()
            self.worker.wait(5000)
        self._cleanup_tray_icon()
        super().closeEvent(event)


def main() -> int:
    if "--auto" in sys.argv:
        return oa.main([])
    if "--cli-dry-run" in sys.argv:
        return oa.main(["--dry-run", "--limit", "5"])

    try:
        ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID(
            f"CADTools.OutlookArchiver.{oa.APP_VERSION}"
        )
    except Exception:
        pass

    app = QApplication(sys.argv)
    app_icon = _resolve_app_icon()
    if not app_icon.isNull():
        app.setWindowIcon(app_icon)
    win = MainWindow()
    win.show()
    return app.exec()


if __name__ == "__main__":
    raise SystemExit(main())
