"""Outlook 附件自動分類歸檔工具 — PySide6 圖形介面。"""

from __future__ import annotations

from collections.abc import Callable, Sequence
import csv
import ctypes
from datetime import datetime, timedelta
import hashlib
import importlib.util
import logging
from pathlib import Path
import re
import sys

from PySide6.QtCore import QByteArray, QRect, QSettings, QSize, Qt, QThread, QTimer, QUrl, Signal
from PySide6.QtGui import (
    QAction,
    QColor,
    QDesktopServices,
    QFont,
    QFontMetrics,
    QIcon,
    QKeySequence,
    QPainter,
    QPen,
    QPixmap,
    QShortcut,
    QTextCharFormat,
    QTextCursor,
)
from PySide6.QtNetwork import QLocalServer, QLocalSocket
from PySide6.QtSvg import QSvgRenderer
from PySide6.QtWidgets import (
    QApplication,
    QCheckBox,
    QComboBox,
    QDialog,
    QDialogButtonBox,
    QFileDialog,
    QFrame,
    QGridLayout,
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
    QScrollArea,
    QSizePolicy,
    QSpinBox,
    QSplitter,
    QStatusBar,
    QStyle,
    QStyledItemDelegate,
    QStyleOptionViewItem,
    QSystemTrayIcon,
    QTabWidget,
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
        source: str = "manual_gui",
    ) -> None:
        super().__init__()
        self.dry_run = dry_run
        self.days_back = days_back
        self.account_email = account_email
        self.output_root = output_root
        self.ignore_inline = ignore_inline
        self.use_datetime_subfolder = use_datetime_subfolder
        self.save_email_html = save_email_html
        self.source = source
        self._cancel_flag = False

    def request_cancel(self) -> None:
        self._cancel_flag = True

    def run(self) -> None:
        import pythoncom  # type: ignore

        pythoncom.CoInitialize()
        qt_handler = QtLogHandler(lambda lvl, msg: self.log_received.emit(lvl, msg))
        logger = oa.setup_logging(verbose=False, extra_handlers=[qt_handler], source=self.source)

        stats = {
            "scanned_mails": 0,
            "skipped_checked": 0,
            "saved_attachments": 0,
            "skipped_attachments": 0,
            "errors": 0,
        }
        error_msg = ""

        mode_text = "模擬測試 (Dry-Run)" if self.dry_run else "正式歸檔"
        owner_label = (
            "排程自動"
            if self.source == "schedule"
            else ("模擬測試" if self.dry_run else "手動執行")
        )
        logger.info("=== [%s] 開始執行 (days_back=%s) ===", mode_text, self.days_back)

        lock = oa.ExecutionLock(
            oa.get_execution_lock_path(oa.STATE_DB_PATH),
            owner_label=owner_label,
        )
        try:
            lock.acquire()
        except oa.ExecutionLockBusyError as exc:
            logger.warning(
                "偵測到%s正在執行中，本次 [%s] 已取消，以避免檔案衝突。",
                exc.holder_desc,
                mode_text,
            )
            error_msg = (
                f"目前有其他作業正在執行中（{exc.holder_desc}），"
                "為避免與排程衝突導致檔案存取錯誤，請待其完成後再試。"
            )
            pythoncom.CoUninitialize()
            self.finished_run.emit(stats, error_msg)
            return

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
            lock.release()
            pythoncom.CoUninitialize()

        self.finished_run.emit(stats, error_msg)


class AuditWorker(QThread):
    """在背景執行緒比對 state.db 與磁碟檔案指紋，避免大量檔案掃描卡住介面。"""

    progress_updated = Signal(int, int, str)
    finished_audit = Signal(object, str)

    def __init__(self, *, target_folders: Sequence[str] | None = None) -> None:
        super().__init__()
        self.target_folders = list(target_folders) if target_folders is not None else None
        self._cancel_flag = False

    def request_cancel(self) -> None:
        self._cancel_flag = True

    def run(self) -> None:
        error_msg = ""
        result = oa.IntegrityAuditResult(0, 0, 0, 0, 0, 0, ())
        if not oa.STATE_DB_PATH.exists():
            self.finished_audit.emit(result, error_msg)
            return

        lock = oa.ExecutionLock(
            oa.get_execution_lock_path(oa.STATE_DB_PATH),
            owner_label="缺檔與變更檢查",
        )
        try:
            lock.acquire()
        except oa.ExecutionLockBusyError as exc:
            error_msg = f"目前有其他作業正在執行中（{exc.holder_desc}），請待其完成後再執行檢查。"
            self.finished_audit.emit(result, error_msg)
            return

        state_store = oa.StateStore(oa.STATE_DB_PATH)
        try:
            result = oa.inspect_archived_files(
                state_store,
                backfill_legacy=True,
                target_folders=self.target_folders,
                cancel_requested=lambda: self._cancel_flag,
                progress_callback=lambda idx, total, name: self.progress_updated.emit(
                    idx, total, name
                ),
            )
        except Exception as exc:
            error_msg = str(exc)
        finally:
            state_store.close()
            lock.release()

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
        logger = oa.setup_logging(verbose=False, source="manual_repair")
        stats = {
            "checked_mails": 0,
            "restored_missing": 0,
            "saved_original_backups": 0,
            "skipped_existing_backup": 0,
            "not_found": 0,
            "errors": 0,
        }
        error_msg = ""
        lock = oa.ExecutionLock(
            oa.get_execution_lock_path(oa.STATE_DB_PATH),
            owner_label="手動補檔",
        )
        try:
            lock.acquire()
        except oa.ExecutionLockBusyError as exc:
            logger.warning("偵測到%s正在執行中，本次 [手動補檔] 已取消。", exc.holder_desc)
            error_msg = f"目前有其他作業正在執行中（{exc.holder_desc}），請待其完成後再執行補檔。"
            pythoncom.CoUninitialize()
            self.finished_repair.emit(stats, error_msg)
            return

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
            lock.release()
            pythoncom.CoUninitialize()

        self.finished_repair.emit(stats, error_msg)


_THEMES: dict[str, dict[str, str]] = {
    "light": {
        "window_bg": "#F8FAFC",
        "surface_bg": "#FFFFFF",
        "surface_subtle": "#F1F5F9",
        "input_bg": "#FFFFFF",
        "border": "#E2E8F0",
        "input_border": "#CBD5E1",
        "row_divider": "#F1F5F9",
        "hover_row": "#F1F5F9",
        "zebra_row": "#F8FAFC",
        "text": "#334155",
        "title_text": "#0F172A",
        "card_title_text": "#1E293B",
        "muted_text": "#64748B",
        "btn_bg": "#F8FAFC",
        "btn_hover": "#E2E8F0",
        "btn_disabled_bg": "#F1F5F9",
        "btn_disabled_text": "#94A3B8",
        "btn_disabled_border": "#E2E8F0",
        "primary": "#2563EB",
        "primary_border": "#1D4ED8",
        "primary_hover": "#1D4ED8",
        "secondary_accent_bg": "#FFFFFF",
        "secondary_accent_hover": "#EFF6FF",
        "secondary_accent_border": "#2563EB",
        "secondary_accent_text": "#2563EB",
        "danger": "#EF4444",
        "danger_border": "#DC2626",
        "danger_hover": "#DC2626",
        "danger_text": "#DC2626",
        "dirty_accent": "#EA580C",
        "dirty_bg": "#FFF7ED",
        "dirty_border": "#F97316",
        "tab_bg": "transparent",
        "tab_text": "#64748B",
        "tab_hover_text": "#0F172A",
        "tab_selected_bg": "#FFFFFF",
        "tab_selected_text": "#2563EB",
        "table_header_bg": "#F8FAFC",
        "table_selection_bg": "#EFF6FF",
        "table_selection_text": "#1E3A8A",
        "selection_bar": "#2563EB",
        "badge_bg": "#F1F5F9",
        "badge_text": "#475569",
        "pill_bg": "#EFF6FF",
        "pill_border": "#BFDBFE",
        "pill_text": "#1D4ED8",
        "chip_bg": "#F1F5F9",
        "chip_border": "#CBD5E1",
        "chip_text": "#334155",
        "chip_hover": "#E2E8F0",
        "chip_active_bg": "#DBEAFE",
        "chip_active_border": "#2563EB",
        "chip_active_text": "#1D4ED8",
        "hint_bg": "#EFF6FF",
        "hint_border": "#BFDBFE",
        "hint_text": "#1E40AF",
        "status_bar_bg": "#FFFFFF",
        "terminal_bg": "#1E293B",
        "terminal_border": "#334155",
        "terminal_text": "#E2E8F0",
        "terminal_ts": "#94A3B8",
        "terminal_info": "#7DD3FC",
        "terminal_success": "#4ADE80",
        "terminal_warning": "#FBBF24",
        "terminal_error": "#F87171",
        "log_success": "#15803D",
        "log_warning": "#D97706",
        "log_error": "#DC2626",
    },
    "dark": {
        "window_bg": "#0F172A",
        "surface_bg": "#1E293B",
        "surface_subtle": "#263349",
        "input_bg": "#0F172A",
        "border": "#334155",
        "input_border": "#475569",
        "row_divider": "#263349",
        "hover_row": "#263349",
        "zebra_row": "#172133",
        "text": "#E2E8F0",
        "title_text": "#F8FAFC",
        "card_title_text": "#F1F5F9",
        "muted_text": "#94A3B8",
        "btn_bg": "#334155",
        "btn_hover": "#475569",
        "btn_disabled_bg": "#1E293B",
        "btn_disabled_text": "#64748B",
        "btn_disabled_border": "#334155",
        "primary": "#3B82F6",
        "primary_border": "#2563EB",
        "primary_hover": "#2563EB",
        "secondary_accent_bg": "#1E293B",
        "secondary_accent_hover": "#172554",
        "secondary_accent_border": "#60A5FA",
        "secondary_accent_text": "#60A5FA",
        "danger": "#EF4444",
        "danger_border": "#DC2626",
        "danger_hover": "#DC2626",
        "danger_text": "#F87171",
        "dirty_accent": "#FB923C",
        "dirty_bg": "#431407",
        "dirty_border": "#F97316",
        "tab_bg": "transparent",
        "tab_text": "#94A3B8",
        "tab_hover_text": "#F8FAFC",
        "tab_selected_bg": "#1E293B",
        "tab_selected_text": "#60A5FA",
        "table_header_bg": "#263349",
        "table_selection_bg": "#172554",
        "table_selection_text": "#DBEAFE",
        "selection_bar": "#60A5FA",
        "badge_bg": "#334155",
        "badge_text": "#CBD5E1",
        "pill_bg": "#172554",
        "pill_border": "#1E40AF",
        "pill_text": "#93C5FD",
        "chip_bg": "#263349",
        "chip_border": "#475569",
        "chip_text": "#E2E8F0",
        "chip_hover": "#334155",
        "chip_active_bg": "#1E3A8A",
        "chip_active_border": "#60A5FA",
        "chip_active_text": "#DBEAFE",
        "hint_bg": "#172554",
        "hint_border": "#1E40AF",
        "hint_text": "#BFDBFE",
        "status_bar_bg": "#1E293B",
        "terminal_bg": "#0B1120",
        "terminal_border": "#334155",
        "terminal_text": "#E2E8F0",
        "terminal_ts": "#94A3B8",
        "terminal_info": "#7DD3FC",
        "terminal_success": "#4ADE80",
        "terminal_warning": "#FBBF24",
        "terminal_error": "#F87171",
        "log_success": "#4ADE80",
        "log_warning": "#FBBF24",
        "log_error": "#F87171",
    },
}

_SVG_ICONS: dict[str, str] = {
    "play": '<polygon points="6 3 20 12 6 21 6 3"/>',
    "flask": '<path d="M10 2v7.527a2 2 0 0 1-.211.896L4.72 20.55a1 1 0 0 0 .9 1.45h12.76a1 1 0 0 0 .9-1.45l-5.069-10.127A2 2 0 0 1 14 9.527V2"/><path d="M8.5 2h7"/><path d="M7 16h10"/>',
    "square": '<rect x="5" y="5" width="14" height="14" rx="2"/>',
    "clock": '<circle cx="12" cy="12" r="10"/><polyline points="12 6 12 12 16 14"/>',
    "eraser": '<path d="m7 21-4.3-4.3c-1-1-1-2.5 0-3.4l9.6-9.6c1-1 2.5-1 3.4 0l5.6 5.6c1 1 1 2.5 0 3.4L13 21"/><path d="M22 21H7"/><path d="m5 11 9 9"/>',
    "trash": '<path d="M3 6h18"/><path d="M19 6v14c0 1-1 2-2 2H7c-1 0-2-1-2-2V6"/><path d="M8 6V4c0-1 1-2 2-2h4c1 0 2 1 2 2v2"/><line x1="10" x2="10" y1="11" y2="17"/><line x1="14" x2="14" y1="11" y2="17"/>',
    "plus": '<path d="M5 12h14"/><path d="M12 5v14"/>',
    "arrow_up": '<path d="m18 15-6-6-6 6"/>',
    "arrow_down": '<path d="m6 9 6 6 6-6"/>',
    "refresh": '<path d="M3 12a9 9 0 0 1 9-9 9.75 9.75 0 0 1 6.74 2.74L21 8"/><path d="M21 3v5h-5"/><path d="M21 12a9 9 0 0 1-9 9 9.75 9.75 0 0 1-6.74-2.74L3 16"/><path d="M8 16H3v5"/>',
    "rotate_ccw": '<path d="M3 12a9 9 0 1 0 9-9 9.75 9.75 0 0 0-6.74 2.74L3 8"/><path d="M3 3v5h5"/>',
    "save": '<path d="M15.2 3a2 2 0 0 1 1.4.6l3.8 3.8a2 2 0 0 1 .6 1.4V19a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2z"/><path d="M17 21v-7a1 1 0 0 0-1-1H8a1 1 0 0 0-1 1v7"/><path d="M7 3v4a1 1 0 0 0 1 1h7"/>',
    "search": '<circle cx="11" cy="11" r="8"/><path d="m21 21-4.3-4.3"/>',
    "shield_check": '<path d="M20 13c0 5-3.5 7.5-7.66 8.95a1 1 0 0 1-.67-.01C7.5 20.5 4 18 4 13V6a1 1 0 0 1 1-1c2 0 4.5-1.2 6.24-2.72a1.17 1.17 0 0 1 1.52 0C14.51 3.81 17 5 19 5a1 1 0 0 1 1 1z"/><path d="m9 12 2 2 4-4"/>',
    "download": '<path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/><polyline points="7 10 12 15 17 10"/><line x1="12" x2="12" y1="15" y2="3"/>',
    "more_vertical": '<circle cx="12" cy="12" r="1"/><circle cx="12" cy="5" r="1"/><circle cx="12" cy="19" r="1"/>',
    "folder": '<path d="M20 20a2 2 0 0 0 2-2V8a2 2 0 0 0-2-2h-7.9a2 2 0 0 1-1.69-.9L9.6 3.9A2 2 0 0 0 7.93 3H4a2 2 0 0 0-2 2v13a2 2 0 0 0 2 2Z"/>',
    "folder_open": '<path d="m6 14 1.5-2.9A2 2 0 0 1 9.24 10H20a2 2 0 0 1 1.94 2.5l-1.54 6a2 2 0 0 1-1.95 1.5H4a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h3.9a2 2 0 0 1 1.69.9l.81 1.2a2 2 0 0 0 1.67.9H18a2 2 0 0 1 2 2v2"/>',
    "file_text": '<path d="M15 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V7Z"/><path d="M14 2v4a2 2 0 0 0 2 2h4"/><path d="M10 9H8"/><path d="M16 13H8"/><path d="M16 17H8"/>',
    "mail": '<rect width="20" height="16" x="2" y="4" rx="2"/><path d="m22 7-8.97 5.7a1.94 1.94 0 0 1-2.06 0L2 7"/>',
    "sun": '<circle cx="12" cy="12" r="4"/><path d="M12 2v2"/><path d="M12 20v2"/><path d="m4.93 4.93 1.41 1.41"/><path d="m17.66 17.66 1.41 1.41"/><path d="M2 12h2"/><path d="M20 12h2"/><path d="m6.34 17.66-1.41 1.41"/><path d="m19.07 4.93-1.41 1.41"/>',
    "moon": '<path d="M12 3a6 6 0 0 0 9 9 9 9 0 1 1-9-9Z"/>',
    "wrench": '<path d="M14.7 6.3a1 1 0 0 0 0 1.4l1.6 1.6a1 1 0 0 0 1.4 0l3.77-3.77a6 6 0 0 1-7.94 7.94l-6.91 6.91a2.12 2.12 0 0 1-3-3l6.91-6.91a6 6 0 0 1 7.94-7.94l-3.76 3.76z"/>',
    "maximize": '<polyline points="15 3 21 3 21 9"/><polyline points="9 21 3 21 3 15"/><line x1="21" x2="14" y1="3" y2="10"/><line x1="3" x2="10" y1="21" y2="14"/>',
    "minimize": '<polyline points="4 14 10 14 10 20"/><polyline points="20 10 14 10 14 4"/><line x1="14" x2="21" y1="10" y2="3"/><line x1="3" x2="10" y1="21" y2="14"/>',
    "alert_circle": '<circle cx="12" cy="12" r="10"/><line x1="12" x2="12" y1="8" y2="12"/><line x1="12" x2="12.01" y1="16" y2="16"/>',
    "edit": '<path d="M12 20h9"/><path d="M16.376 3.622a1 1 0 0 1 3.002 3.002L7.368 18.635a2 2 0 0 1-.855.506l-2.872.838a.5.5 0 0 1-.62-.62l.838-2.872a2 2 0 0 1 .506-.854z"/>',
    "check_circle": '<path d="M22 11.08V12a10 10 0 1 1-5.93-9.14"/><path d="m9 11 3 3L22 4"/>',
}


def _render_svg_pixmap(name: str, color: str, size: int = 16, dot_color: str | None = None) -> QPixmap:
    """將單色 Lucide 風格 SVG 模板著色渲染為 HiDPI QPixmap。"""
    body = _SVG_ICONS.get(name, _SVG_ICONS["file_text"])
    dot_svg = f'<circle cx="19.5" cy="4.5" r="3.5" fill="{dot_color}" stroke="none"/>' if dot_color else ""
    svg = (
        '<svg xmlns="http://www.w3.org/2000/svg" width="24" height="24" viewBox="0 0 24 24" '
        f'fill="none" stroke="{color}" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">'
        f"{body}{dot_svg}</svg>"
    )
    dpr = 2
    px_size = size * dpr
    pixmap = QPixmap(px_size, px_size)
    pixmap.fill(Qt.GlobalColor.transparent)
    renderer = QSvgRenderer(QByteArray(svg.encode("utf-8")))
    painter = QPainter(pixmap)
    painter.setRenderHint(QPainter.RenderHint.Antialiasing)
    renderer.render(painter)
    painter.end()
    pixmap.setDevicePixelRatio(float(dpr))
    return pixmap


def _render_svg_icon(
    name: str,
    color: str,
    disabled_color: str | None = None,
    size: int = 16,
    dot_color: str | None = None,
) -> QIcon:
    """建立支援 Normal / Disabled 雙狀態的單色向量 QIcon。"""
    icon = QIcon()
    icon.addPixmap(_render_svg_pixmap(name, color, size=size, dot_color=dot_color), QIcon.Mode.Normal)
    if disabled_color:
        icon.addPixmap(_render_svg_pixmap(name, disabled_color, size=size), QIcon.Mode.Disabled)
    return icon


def _create_mono_font(point_size: int = 10) -> QFont:
    """建立等寬字體（優先 Consolas，其次 JetBrains Mono）。"""
    font = QFont("Consolas", point_size)
    font.setFamilies(["Consolas", "JetBrains Mono", "Courier New"])
    font.setStyleHint(QFont.StyleHint.Monospace)
    return font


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
    """依主題色票生成主視窗現代化 QSS 樣式表。"""
    return f"""
        QMainWindow, QDialog, QMessageBox {{
            background-color: {t["window_bg"]};
        }}
        QWidget {{
            font-family: "Microsoft JhengHei UI", "Segoe UI", sans-serif;
            font-size: 13px;
            color: {t["text"]};
        }}
        QScrollArea#TransparentScroll, QWidget#TransparentScrollContent {{
            background: transparent;
            border: none;
        }}
        QFrame#Card {{
            background-color: {t["surface_bg"]};
            border: 1px solid {t["border"]};
            border-radius: 8px;
        }}
        QLabel#CardTitle {{
            font-size: 14px;
            font-weight: 600;
            color: {t["card_title_text"]};
            background: transparent;
        }}
        QLabel#HelperText {{
            font-size: 12px;
            color: {t["muted_text"]};
            background: transparent;
        }}
        QLabel#FormLabel {{
            font-size: 13px;
            font-weight: 600;
            color: {t["text"]};
            background: transparent;
        }}
        QLabel#DirtyIndicator {{
            font-size: 12px;
            font-weight: 600;
            color: {t["dirty_accent"]};
            background: {t["dirty_bg"]};
            border: 1px solid {t["dirty_border"]};
            border-radius: 10px;
            padding: 3px 10px;
        }}
        QFrame#ToolbarDivider {{
            background-color: {t["border"]};
            max-width: 1px;
            min-width: 1px;
        }}
        QLineEdit, QSpinBox, QComboBox, QTimeEdit, QListWidget, QTreeWidget {{
            background-color: {t["input_bg"]};
            color: {t["text"]};
            border: 1px solid {t["input_border"]};
            border-radius: 6px;
            padding: 6px 10px;
            selection-background-color: {t["table_selection_bg"]};
            selection-color: {t["table_selection_text"]};
        }}
        QLineEdit#GroupedLeftInput {{
            border-top-right-radius: 0px;
            border-bottom-right-radius: 0px;
        }}
        QLineEdit:focus, QSpinBox:focus, QComboBox:focus, QTimeEdit:focus, QListWidget:focus, QTreeWidget:focus {{
            border-color: {t["primary"]};
        }}
        QLineEdit:disabled {{
            background-color: {t["btn_disabled_bg"]};
            color: {t["btn_disabled_text"]};
        }}
        QPlainTextEdit#TerminalLog {{
            background-color: {t["terminal_bg"]};
            color: {t["terminal_text"]};
            border: 1px solid {t["terminal_border"]};
            border-radius: 6px;
            padding: 8px 10px;
            font-family: "Consolas", "JetBrains Mono", monospace;
            font-size: 12px;
            selection-background-color: #334155;
            selection-color: #F8FAFC;
        }}
        QLabel#StatusRowLabel {{
            font-size: 13px;
            font-weight: 600;
            color: {t["muted_text"]};
            background: transparent;
        }}
        QLabel#StatusValueLabel {{
            font-size: 14px;
            font-weight: 600;
            color: {t["text"]};
            background: transparent;
        }}
        QLabel#StatusTimeLabel {{
            font-size: 14px;
            font-weight: 600;
            color: {t["text"]};
            background: transparent;
        }}
        QComboBox QAbstractItemView {{
            background-color: {t["surface_bg"]};
            color: {t["text"]};
            border: 1px solid {t["input_border"]};
            selection-background-color: {t["table_selection_bg"]};
            selection-color: {t["table_selection_text"]};
        }}
        QListWidget {{
            padding: 4px;
        }}
        QTreeWidget {{
            background-color: {t["surface_bg"]};
            alternate-background-color: {t["zebra_row"]};
            padding: 0px;
        }}
        QTreeWidget::item {{
            height: 34px;
            padding: 2px 6px;
        }}
        QTreeWidget::item:hover {{
            background-color: {t["hover_row"]};
        }}
        QTreeWidget::item:selected {{
            background-color: {t["table_selection_bg"]};
            color: {t["table_selection_text"]};
        }}
        QHeaderView::section {{
            background-color: {t["table_header_bg"]};
            color: {t["muted_text"]};
            border: none;
            border-bottom: 1px solid {t["border"]};
            padding: 8px 10px;
            font-size: 12px;
            font-weight: 600;
        }}
        QMenu {{
            background-color: {t["surface_bg"]};
            color: {t["text"]};
            border: 1px solid {t["border"]};
            border-radius: 6px;
            padding: 4px;
        }}
        QMenu::item {{
            padding: 6px 14px;
            border-radius: 4px;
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
            border-color: {t["btn_disabled_border"]};
        }}
        QPushButton#GroupedRightBtn {{
            border-top-left-radius: 0px;
            border-bottom-left-radius: 0px;
            border-left: none;
            padding: 6px 14px;
        }}
        QPushButton#IconBtn {{
            background-color: {t["surface_bg"]};
            border: 1px solid {t["border"]};
            border-radius: 6px;
            padding: 6px;
        }}
        QPushButton#IconBtn:hover {{
            background-color: {t["btn_hover"]};
            border-color: {t["input_border"]};
        }}
        QPushButton#PrimaryBtn {{
            background-color: {t["primary"]};
            border: 1px solid {t["primary_border"]};
            color: #FFFFFF;
        }}
        QPushButton#PrimaryBtn:hover {{
            background-color: {t["primary_hover"]};
        }}
        QPushButton#PrimaryBtn:disabled {{
            color: {t["btn_disabled_text"]};
            background-color: {t["btn_disabled_bg"]};
            border-color: {t["btn_disabled_border"]};
        }}
        QPushButton#SaveRulesBtn {{
            background-color: {t["primary"]};
            border: 1px solid {t["primary_border"]};
            color: #FFFFFF;
        }}
        QPushButton#SaveRulesBtn:hover {{
            background-color: {t["primary_hover"]};
        }}
        QPushButton#SaveRulesBtn[dirty="true"] {{
            background-color: {t["dirty_accent"]};
            border: 1px solid {t["dirty_border"]};
            color: #FFFFFF;
        }}
        QPushButton#SaveRulesBtn[dirty="true"]:hover {{
            background-color: #C2410C;
        }}
        QPushButton#SecondaryAccentBtn {{
            background-color: {t["secondary_accent_bg"]};
            border: 1px solid {t["secondary_accent_border"]};
            color: {t["secondary_accent_text"]};
        }}
        QPushButton#SecondaryAccentBtn:hover {{
            background-color: {t["secondary_accent_hover"]};
        }}
        QPushButton#SecondaryAccentBtn:disabled {{
            color: {t["btn_disabled_text"]};
            background-color: {t["btn_disabled_bg"]};
            border-color: {t["btn_disabled_border"]};
        }}
        QPushButton#DangerBtn {{
            background-color: {t["danger"]};
            border: 1px solid {t["danger_border"]};
            color: #FFFFFF;
        }}
        QPushButton#DangerBtn:hover {{
            background-color: {t["danger_hover"]};
        }}
        QPushButton#DangerBtn:disabled {{
            color: {t["btn_disabled_text"]};
            background-color: {t["btn_disabled_bg"]};
            border-color: {t["btn_disabled_border"]};
        }}
        QPushButton#FilterChip {{
            background-color: {t["chip_bg"]};
            color: {t["chip_text"]};
            border: 1px solid {t["chip_border"]};
            border-radius: 13px;
            min-height: 24px;
            padding: 1px 12px;
            font-size: 12px;
            font-weight: 600;
        }}
        QPushButton#FilterChip:hover {{
            background-color: {t["chip_hover"]};
        }}
        QPushButton#FilterChip:checked {{
            background-color: {t["chip_active_bg"]};
            color: {t["chip_active_text"]};
            border-color: {t["chip_active_border"]};
        }}
        QPushButton#SubtleBtn {{
            background-color: transparent;
            color: {t["text"]};
            border: 1px solid {t["border"]};
            border-radius: 6px;
            padding: 5px 10px;
            font-size: 12px;
            font-weight: 600;
        }}
        QPushButton#SubtleBtn:hover {{
            background-color: {t["btn_hover"]};
        }}
        QTabWidget::pane {{
            border: none;
            background: transparent;
            margin-top: 6px;
        }}
        QTabBar::tab {{
            background: {t["tab_bg"]};
            color: {t["tab_text"]};
            padding: 9px 18px;
            margin-right: 4px;
            border: 1px solid transparent;
            border-bottom: 2px solid transparent;
            border-top-left-radius: 6px;
            border-top-right-radius: 6px;
            font-weight: 600;
        }}
        QTabBar::tab:hover {{
            color: {t["tab_hover_text"]};
        }}
        QTabBar::tab:selected {{
            background: {t["tab_selected_bg"]};
            color: {t["tab_selected_text"]};
            border: 1px solid {t["border"]};
            border-bottom: 2px solid {t["primary"]};
        }}
        QStatusBar#MainStatusBar {{
            background-color: {t["status_bar_bg"]};
            border-top: 1px solid {t["border"]};
            color: {t["muted_text"]};
            font-size: 12px;
            min-height: 26px;
        }}
        QStatusBar#MainStatusBar::item {{
            border: none;
        }}
    """


class CardFrame(QFrame):
    """現代化純白圓角卡片容器，取代傳統 QGroupBox。"""

    def __init__(
        self,
        title: str = "",
        *,
        right_widget: QWidget | None = None,
        margins: tuple[int, int, int, int] = (18, 16, 18, 16),
        spacing: int = 12,
    ) -> None:
        super().__init__()
        self.setObjectName("Card")
        self._root_layout = QVBoxLayout(self)
        self._root_layout.setContentsMargins(*margins)
        self._root_layout.setSpacing(spacing)

        self.title_label: QLabel | None = None
        if title or right_widget is not None:
            header_row = QHBoxLayout()
            header_row.setContentsMargins(0, 0, 0, 0)
            header_row.setSpacing(8)
            if title:
                self.title_label = QLabel(title)
                self.title_label.setObjectName("CardTitle")
                header_row.addWidget(self.title_label)
            header_row.addStretch()
            if right_widget is not None:
                header_row.addWidget(right_widget)
            self._root_layout.addLayout(header_row)

        self.body_layout = QVBoxLayout()
        self.body_layout.setContentsMargins(0, 0, 0, 0)
        self.body_layout.setSpacing(spacing)
        self._root_layout.addLayout(self.body_layout)


class StatCard(QFrame):
    """儀表板統計卡片元件。"""

    def __init__(self, title: str, accent_color: str) -> None:
        super().__init__()
        self._accent_color = accent_color
        self.setObjectName("StatCard")
        self.setMinimumHeight(140)
        self.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Expanding)
        layout = QVBoxLayout(self)
        layout.setContentsMargins(20, 22, 20, 22)
        layout.setSpacing(10)

        self.title_label = QLabel(title)
        self.title_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.title_label.setWordWrap(True)
        self.value_label = QLabel("0")
        self.value_label.setFont(_create_mono_font(34))
        self.value_label.setAlignment(Qt.AlignmentFlag.AlignCenter)

        layout.addStretch(1)
        layout.addWidget(self.title_label)
        layout.addWidget(self.value_label)
        layout.addStretch(1)
        self.apply_theme(_THEMES["light"])

    def apply_theme(self, theme: dict[str, str]) -> None:
        self.setStyleSheet(
            f"""
            QFrame#StatCard {{
                background-color: {theme["surface_bg"]};
                border: 1px solid {theme["border"]};
                border-left: 5px solid {self._accent_color};
                border-radius: 10px;
            }}
            """
        )
        self.title_label.setStyleSheet(
            f"color: {theme['muted_text']}; font-size: 14px; font-weight: 600; background: transparent;"
        )
        self.value_label.setStyleSheet(
            f"color: {theme['title_text']}; font-size: 48px; font-weight: bold; background: transparent;"
        )

    def set_value(self, value: int) -> None:
        self.value_label.setText(f"{value:,}")


class RuleItemDelegate(QStyledItemDelegate):
    """繪製左側分類規則清單的內距、選取藍條與關鍵字總數徽章。"""

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._theme = _THEMES["light"]

    def set_theme(self, theme: dict[str, str]) -> None:
        self._theme = theme

    def sizeHint(self, option: QStyleOptionViewItem, index) -> QSize:
        base = super().sizeHint(option, index)
        return QSize(base.width(), 42)

    def paint(self, painter: QPainter, option: QStyleOptionViewItem, index) -> None:
        painter.save()
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)

        rect = option.rect.adjusted(2, 2, -2, -2)
        is_selected = bool(option.state & QStyle.StateFlag.State_Selected)
        is_hovered = bool(option.state & QStyle.StateFlag.State_MouseOver)

        if is_selected:
            painter.setPen(Qt.PenStyle.NoPen)
            painter.setBrush(QColor(self._theme["table_selection_bg"]))
            painter.drawRoundedRect(rect, 6, 6)
            bar_rect = QRect(rect.left(), rect.top() + 6, 3, rect.height() - 12)
            painter.setBrush(QColor(self._theme["selection_bar"]))
            painter.drawRoundedRect(bar_rect, 1, 1)
        elif is_hovered:
            painter.setPen(Qt.PenStyle.NoPen)
            painter.setBrush(QColor(self._theme["hover_row"]))
            painter.drawRoundedRect(rect, 6, 6)

        kw_count = index.data(Qt.ItemDataRole.UserRole)
        badge_text = f"{int(kw_count)} 詞" if isinstance(kw_count, int) else ""

        content_rect = rect.adjusted(12, 0, -10, 0)
        badge_right = content_rect.right()
        text_right = content_rect.right()

        if badge_text:
            badge_font = QFont(option.font)
            badge_font.setPixelSize(11)
            badge_font.setBold(True)
            fm = QFontMetrics(badge_font)
            badge_w = fm.horizontalAdvance(badge_text) + 14
            badge_h = 20
            badge_y = content_rect.top() + (content_rect.height() - badge_h) // 2
            badge_rect = QRect(badge_right - badge_w, badge_y, badge_w, badge_h)
            text_right = badge_rect.left() - 8

            if is_selected:
                b_bg = self._theme["pill_bg"]
                b_fg = self._theme["pill_text"]
            else:
                b_bg = self._theme["badge_bg"]
                b_fg = self._theme["badge_text"]

            painter.setPen(Qt.PenStyle.NoPen)
            painter.setBrush(QColor(b_bg))
            painter.drawRoundedRect(badge_rect, 10, 10)
            painter.setFont(badge_font)
            painter.setPen(QColor(b_fg))
            painter.drawText(badge_rect, Qt.AlignmentFlag.AlignCenter, badge_text)

        title_font = QFont(option.font)
        title_font.setBold(is_selected)
        painter.setFont(title_font)
        painter.setPen(QColor(self._theme["table_selection_text"] if is_selected else self._theme["text"]))
        text_rect = QRect(content_rect.left(), content_rect.top(), max(20, text_right - content_rect.left()), content_rect.height())
        elided = QFontMetrics(title_font).elidedText(
            str(index.data(Qt.ItemDataRole.DisplayRole) or ""),
            Qt.TextElideMode.ElideRight,
            text_rect.width(),
        )
        painter.drawText(text_rect, Qt.AlignmentFlag.AlignVCenter | Qt.AlignmentFlag.AlignLeft, elided)
        painter.restore()


class HistoryTreeDelegate(QStyledItemDelegate):
    """優化已歸檔報表樹狀表格：34px 列高、水平分隔線與數量膠囊標籤。"""

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._theme = _THEMES["light"]

    def set_theme(self, theme: dict[str, str]) -> None:
        self._theme = theme

    def sizeHint(self, option: QStyleOptionViewItem, index) -> QSize:
        base = super().sizeHint(option, index)
        return QSize(base.width(), 34)

    def paint(self, painter: QPainter, option: QStyleOptionViewItem, index) -> None:
        data = index.siblingAtColumn(0).data(Qt.ItemDataRole.UserRole)
        node_type = data.get("type") if isinstance(data, dict) else None

        if index.column() == 3 and node_type in ("vendor", "batch"):
            opt = QStyleOptionViewItem(option)
            self.initStyleOption(opt, index)
            badge_text = opt.text
            opt.text = ""
            style = opt.widget.style() if opt.widget else QApplication.style()
            style.drawControl(QStyle.ControlElement.CE_ItemViewItem, opt, painter, opt.widget)

            if badge_text:
                painter.save()
                painter.setRenderHint(QPainter.RenderHint.Antialiasing)
                badge_font = QFont(opt.font)
                badge_font.setPixelSize(11)
                badge_font.setBold(node_type == "vendor")
                fm = QFontMetrics(badge_font)
                pill_w = min(option.rect.width() - 10, fm.horizontalAdvance(badge_text) + 16)
                pill_h = 22
                pill_rect = QRect(
                    option.rect.left() + 6,
                    option.rect.top() + (option.rect.height() - pill_h) // 2,
                    max(24, pill_w),
                    pill_h,
                )
                if node_type == "vendor":
                    bg, border, fg = (
                        self._theme["pill_bg"],
                        self._theme["pill_border"],
                        self._theme["pill_text"],
                    )
                else:
                    bg, border, fg = (
                        self._theme["badge_bg"],
                        self._theme["border"],
                        self._theme["badge_text"],
                    )
                painter.setPen(QPen(QColor(border), 1))
                painter.setBrush(QColor(bg))
                painter.drawRoundedRect(pill_rect, 11, 11)
                painter.setFont(badge_font)
                painter.setPen(QColor(fg))
                painter.drawText(pill_rect, Qt.AlignmentFlag.AlignCenter, badge_text)
                painter.restore()
        else:
            super().paint(painter, option, index)

        painter.save()
        painter.setPen(QPen(QColor(self._theme["row_divider"]), 1))
        painter.drawLine(option.rect.bottomLeft(), option.rect.bottomRight())
        painter.restore()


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
    """程式內建自動排程與 Windows 開機自動啟動設定對話框。"""

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._theme = getattr(parent, "_active_theme", _THEMES["light"])
        self._main_win = parent
        self.setWindowTitle("自動排程與開機啟動設定")
        self.setMinimumWidth(560)
        self._build_ui()
        self._load_builtin_settings()
        self._refresh_status()

    def _build_ui(self) -> None:
        layout = QVBoxLayout(self)
        layout.setContentsMargins(16, 16, 16, 16)
        layout.setSpacing(14)

        desc = QLabel(
            "定時掃描已全權交由本工具內建排程執行，不會重複啟動多個背景程式；\n"
            "Windows 工作排程器僅負責在開機登入後自動開啟本工具並縮至系統列常駐。"
        )
        desc.setObjectName("HelperText")
        desc.setWordWrap(True)
        layout.addWidget(desc)

        # 卡片 1：程式內建自動排程
        builtin_card = CardFrame("程式內建自動排程（由本工具定時執行）")
        builtin_form = QGridLayout()
        builtin_form.setHorizontalSpacing(14)
        builtin_form.setVerticalSpacing(10)

        self.enable_auto_cb = QCheckBox("啟用內建自動排程（工具開啟或常駐系統列時自動定時歸檔）")
        self.enable_auto_cb.toggled.connect(self._on_builtin_controls_changed)
        builtin_form.addWidget(self.enable_auto_cb, 0, 0, 1, 2)

        lbl_interval = QLabel("重複執行間隔")
        lbl_interval.setObjectName("FormLabel")
        self.interval_combo = QComboBox()
        for minutes in (5, 10, 15, 30, 60, 120):
            self.interval_combo.addItem(f"每 {minutes} 分鐘", minutes)
        self.interval_combo.setFixedWidth(160)
        builtin_form.addWidget(lbl_interval, 1, 0)
        builtin_form.addWidget(self.interval_combo, 1, 1, alignment=Qt.AlignmentFlag.AlignLeft)

        self.run_startup_cb = QCheckBox("啟動本工具時先自動執行一次")
        builtin_form.addWidget(self.run_startup_cb, 2, 0, 1, 2)

        self.builtin_status_label = QLabel("")
        self.builtin_status_label.setObjectName("HelperText")
        self.builtin_status_label.setWordWrap(True)
        builtin_form.addWidget(self.builtin_status_label, 3, 0, 1, 2)
        builtin_form.setColumnStretch(1, 1)

        builtin_card.body_layout.addLayout(builtin_form)
        layout.addWidget(builtin_card)

        # 卡片 2：Windows 開機自動執行（工作排程器）
        win_card = CardFrame("Windows 開機自動啟動設定（工作排程器）")
        win_layout = QVBoxLayout()
        win_layout.setContentsMargins(0, 0, 0, 0)
        win_layout.setSpacing(10)

        self.status_label = QLabel("讀取中...")
        self.status_label.setWordWrap(True)
        win_layout.addWidget(self.status_label)

        cmd_form = QGridLayout()
        cmd_form.setHorizontalSpacing(14)
        cmd_form.setVerticalSpacing(6)
        exe_path, arguments, work_dir = oa.build_scheduler_command(mode="startup")
        cmd_preview = f'"{exe_path}" {arguments}'.strip()
        lbl_cmd = QLabel("開機啟動指令")
        lbl_cmd.setObjectName("FormLabel")
        cmd_label = QLabel(cmd_preview)
        cmd_label.setFont(_create_mono_font(9))
        cmd_label.setWordWrap(True)
        cmd_label.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
        cmd_form.addWidget(lbl_cmd, 0, 0, alignment=Qt.AlignmentFlag.AlignTop)
        cmd_form.addWidget(cmd_label, 0, 1)

        lbl_dir = QLabel("工作目錄")
        lbl_dir.setObjectName("FormLabel")
        dir_label = QLabel(work_dir)
        dir_label.setFont(_create_mono_font(9))
        dir_label.setWordWrap(True)
        cmd_form.addWidget(lbl_dir, 1, 0, alignment=Qt.AlignmentFlag.AlignTop)
        cmd_form.addWidget(dir_label, 1, 1)
        cmd_form.setColumnStretch(1, 1)
        win_layout.addLayout(cmd_form)

        win_card.body_layout.addLayout(win_layout)
        layout.addWidget(win_card)

        btn_row = QHBoxLayout()
        btn_row.setSpacing(8)
        self.apply_btn = QPushButton("儲存並建立開機啟動")
        self.apply_btn.setObjectName("PrimaryBtn")
        self.apply_btn.setIcon(_render_svg_icon("clock", "#FFFFFF", self._theme["btn_disabled_text"]))
        self.apply_btn.setIconSize(QSize(16, 16))
        self.apply_btn.clicked.connect(self._on_apply_with_startup)

        self.save_builtin_btn = QPushButton("僅套用內建排程")
        self.save_builtin_btn.setObjectName("SecondaryAccentBtn")
        self.save_builtin_btn.clicked.connect(self._on_save_builtin_only)

        self.remove_btn = QPushButton("移除開機排程")
        self.remove_btn.setObjectName("DangerBtn")
        self.remove_btn.setIcon(_render_svg_icon("trash", "#FFFFFF", self._theme["btn_disabled_text"]))
        self.remove_btn.setIconSize(QSize(16, 16))
        self.remove_btn.clicked.connect(self._on_remove)

        button_box = QDialogButtonBox(QDialogButtonBox.StandardButton.Close)
        button_box.button(QDialogButtonBox.StandardButton.Close).setText("關閉")
        button_box.rejected.connect(self.reject)

        btn_row.addWidget(self.apply_btn)
        btn_row.addWidget(self.save_builtin_btn)
        btn_row.addWidget(self.remove_btn)
        btn_row.addStretch()
        btn_row.addWidget(button_box)
        layout.addLayout(btn_row)

    def _load_builtin_settings(self) -> None:
        cfg = getattr(self._main_win, "app_config", None) or oa.load_app_config(oa.CONFIG_FILE)
        self.enable_auto_cb.setChecked(bool(cfg.auto_schedule_enabled))
        self.run_startup_cb.setChecked(bool(cfg.auto_schedule_run_on_startup))

        interval = int(cfg.auto_schedule_interval_minutes or 30)
        idx = self.interval_combo.findData(interval)
        if idx < 0:
            self.interval_combo.addItem(f"每 {interval} 分鐘", interval)
            idx = self.interval_combo.findData(interval)
        self.interval_combo.setCurrentIndex(max(0, idx))
        self._on_builtin_controls_changed(self.enable_auto_cb.isChecked())

    def _on_builtin_controls_changed(self, enabled: bool) -> None:
        self.interval_combo.setEnabled(enabled)
        self.run_startup_cb.setEnabled(enabled)
        next_dt = getattr(self._main_win, "_next_auto_run_at", None)
        if enabled and next_dt is not None:
            self.builtin_status_label.setText(
                f"目前狀態：已啟用 ｜ 下次自動執行：{next_dt.strftime('%Y-%m-%d %H:%M:%S')}"
            )
        elif enabled:
            self.builtin_status_label.setText("目前狀態：已啟用（套用後立即開始計時）")
        else:
            self.builtin_status_label.setText("目前狀態：已停用（僅保留手動執行）")

    def _persist_builtin_settings(self) -> oa.AppConfig:
        base_cfg = getattr(self._main_win, "app_config", None) or oa.load_app_config(oa.CONFIG_FILE)
        updated = oa.AppConfig(
            output_root_dir=base_cfg.output_root_dir,
            days_back=base_cfg.days_back,
            target_account_email=base_cfg.target_account_email,
            target_folder_name=base_cfg.target_folder_name,
            auto_schedule_enabled=self.enable_auto_cb.isChecked(),
            auto_schedule_interval_minutes=int(self.interval_combo.currentData() or 30),
            auto_schedule_run_on_startup=self.run_startup_cb.isChecked(),
        )
        oa.save_app_config(updated, oa.CONFIG_FILE)
        if hasattr(self._main_win, "reload_auto_schedule"):
            self._main_win.reload_auto_schedule(updated)
        self._on_builtin_controls_changed(updated.auto_schedule_enabled)
        return updated

    def _refresh_status(self) -> None:
        info = oa.query_windows_scheduled_task(oa.DEFAULT_TASK_NAME)
        if info is None:
            self.status_label.setText(f"尚未建立開機啟動排程（名稱：{oa.DEFAULT_TASK_NAME}）。")
            self.remove_btn.setEnabled(False)
            return

        state = info.get("State", "未知")
        trig_type = info.get("TriggerType", "")
        execute = info.get("Execute", "")
        args = info.get("Arguments", "")
        if trig_type == "AtLogOn":
            mode_desc = "登入時啟動（縮至系統列）"
        elif trig_type == "Interval":
            mode_desc = "舊版定時重複模式（建議點擊「儲存並建立開機啟動」更新為僅開機啟動）"
        else:
            mode_desc = trig_type or "已設定"
        self.status_label.setText(
            f"已啟用開機排程：{oa.DEFAULT_TASK_NAME}（狀態：{state} ｜ 模式：{mode_desc}）\n"
            f"執行命令：{execute} {args}".strip()
        )
        self.remove_btn.setEnabled(True)

    def _on_save_builtin_only(self) -> None:
        try:
            updated = self._persist_builtin_settings()
        except Exception as exc:
            QMessageBox.critical(self, "儲存失敗", f"無法儲存內建排程設定：\n{exc}")
            return

        if updated.auto_schedule_enabled:
            msg = f"已啟用程式內建自動排程：每 {updated.auto_schedule_interval_minutes} 分鐘執行一次。"
        else:
            msg = "已停用程式內建自動排程。"
        QMessageBox.information(self, "已套用", msg)

    def _on_apply_with_startup(self) -> None:
        try:
            updated = self._persist_builtin_settings()
            oa.register_windows_scheduled_task(
                task_name=oa.DEFAULT_TASK_NAME,
                mode="startup",
            )
        except Exception as exc:
            QMessageBox.critical(self, "排程設定失敗", f"無法建立或更新 Windows 開機啟動排程：\n{exc}")
            return

        self._refresh_status()
        sched_msg = (
            f"程式內建排程：每 {updated.auto_schedule_interval_minutes} 分鐘自動執行一次"
            if updated.auto_schedule_enabled
            else "程式內建排程：目前為停用狀態"
        )
        QMessageBox.information(
            self,
            "設定完成",
            f"已建立 Windows 開機（登入）自動啟動「{oa.DEFAULT_TASK_NAME}」！\n"
            f"{sched_msg}。",
        )

    def _on_remove(self) -> None:
        reply = QMessageBox.question(
            self,
            "確認移除開機排程",
            f"確定要移除 Windows 開機啟動排程「{oa.DEFAULT_TASK_NAME}」嗎？\n"
            "（工具開啟期間的內建自動排程不會受影響）",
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
        QMessageBox.information(self, "已完成", f"已移除 Windows 開機啟動排程「{oa.DEFAULT_TASK_NAME}」。")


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
        self._theme = getattr(parent, "_active_theme", _THEMES["light"])
        self.account_email = account_email
        self.on_repaired = on_repaired
        self.worker: RepairWorker | None = None
        self.audit_worker: AuditWorker | None = None
        self.audit_result: oa.IntegrityAuditResult | None = None
        self._vendor_checkboxes: list[QCheckBox] = []
        self._last_target_folders: list[str] | None = None
        self.setWindowTitle("檔案完整性檢查（缺檔補齊與指紋比對）")
        self.resize(960, 620)
        self._build_ui()
        self.run_audit()

    def _build_ui(self) -> None:
        layout = QVBoxLayout(self)
        layout.setContentsMargins(16, 16, 16, 16)
        layout.setSpacing(12)

        desc_card = CardFrame(margins=(14, 12, 14, 12), spacing=6)
        desc = QLabel(
            "系統會比對 state.db 與本機磁碟檔案的 SHA-256 指紋：\n"
            "• 缺檔（已刪除或被移走）：從 Outlook 重新抓取並補回原歸檔路徑。\n"
            "• 內容已變更（曾被編輯修改）：保留您修改後的檔案，並於同資料夾另存「_原始檔」備份。"
        )
        desc.setObjectName("HelperText")
        desc.setWordWrap(True)
        desc_card.body_layout.addWidget(desc)

        self.summary_label = QLabel("正在檢查資料庫與磁碟檔案...")
        self.summary_label.setStyleSheet("font-weight: 600; background: transparent;")
        desc_card.body_layout.addWidget(self.summary_label)
        layout.addWidget(desc_card)

        # 分類規則廠商（資料夾）指定掃描開關卡片
        filter_card = CardFrame(margins=(14, 10, 14, 10), spacing=8)
        filter_top = QHBoxLayout()
        filter_top.setContentsMargins(0, 0, 0, 0)
        filter_top.setSpacing(8)

        self.filter_vendor_cb = QCheckBox("僅掃描指定分類廠商（資料夾）")
        self.filter_vendor_cb.setToolTip(
            "關閉時掃描全部資料庫紀錄；開啟後僅比對下方勾選的分類廠商資料夾。"
        )
        self.filter_vendor_cb.toggled.connect(self._on_vendor_filter_toggled)

        self.vendor_select_all_btn = QPushButton("全選廠商")
        self.vendor_select_all_btn.clicked.connect(lambda: self._set_all_vendors(True))
        self.vendor_clear_all_btn = QPushButton("全不選")
        self.vendor_clear_all_btn.clicked.connect(lambda: self._set_all_vendors(False))
        self.apply_filter_btn = QPushButton("依範圍掃描")
        self.apply_filter_btn.setObjectName("SecondaryAccentBtn")
        self.apply_filter_btn.setIcon(
            _render_svg_icon("search", self._theme["secondary_accent_text"], self._theme["btn_disabled_text"])
        )
        self.apply_filter_btn.setIconSize(QSize(15, 15))
        self.apply_filter_btn.clicked.connect(self.run_audit)

        filter_top.addWidget(self.filter_vendor_cb)
        filter_top.addStretch()
        filter_top.addWidget(self.vendor_select_all_btn)
        filter_top.addWidget(self.vendor_clear_all_btn)
        filter_top.addWidget(self.apply_filter_btn)
        filter_card.body_layout.addLayout(filter_top)

        self._vendor_container = QWidget()
        self._vendor_grid = QGridLayout(self._vendor_container)
        self._vendor_grid.setContentsMargins(2, 2, 2, 2)
        self._vendor_grid.setHorizontalSpacing(14)
        self._vendor_grid.setVerticalSpacing(4)

        self._vendor_scroll = QScrollArea()
        self._vendor_scroll.setWidgetResizable(True)
        self._vendor_scroll.setFrameShape(QFrame.Shape.NoFrame)
        self._vendor_scroll.setMaximumHeight(96)
        self._vendor_scroll.setWidget(self._vendor_container)
        filter_card.body_layout.addWidget(self._vendor_scroll)
        layout.addWidget(filter_card)

        self._populate_vendor_checkboxes()
        self._on_vendor_filter_toggled(False)

        self.issue_tree = QTreeWidget()
        self.issue_tree.setColumnCount(5)
        self.issue_tree.setHeaderLabels(
            ["處理動作", "廠商", "檔名", "詳細說明 / 大小比對", "原歸檔路徑"]
        )
        self.issue_tree.setAlternatingRowColors(True)
        self.issue_tree.setRootIsDecorated(False)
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
        self.progress_label.setObjectName("HelperText")
        layout.addWidget(self.progress_label)

        btn_row = QHBoxLayout()
        btn_row.setSpacing(8)
        self.select_all_btn = QPushButton("全選需處理")
        self.select_all_btn.clicked.connect(lambda: self._set_all_checks(True))
        self.unselect_all_btn = QPushButton("取消全選")
        self.unselect_all_btn.clicked.connect(lambda: self._set_all_checks(False))
        self.reaudit_btn = QPushButton("重新比對")
        self.reaudit_btn.setIcon(
            _render_svg_icon("search", self._theme["text"], self._theme["btn_disabled_text"])
        )
        self.reaudit_btn.setIconSize(QSize(16, 16))
        self.reaudit_btn.clicked.connect(self.run_audit)

        self.repair_btn = QPushButton("開始補齊缺檔 / 另存原始檔")
        self.repair_btn.setObjectName("PrimaryBtn")
        self.repair_btn.setIcon(
            _render_svg_icon("wrench", "#FFFFFF", self._theme["btn_disabled_text"])
        )
        self.repair_btn.setIconSize(QSize(16, 16))
        self.repair_btn.clicked.connect(self._start_repair)

        self.stop_btn = QPushButton("停止")
        self.stop_btn.setObjectName("DangerBtn")
        self.stop_btn.setIcon(
            _render_svg_icon("square", "#FFFFFF", self._theme["btn_disabled_text"])
        )
        self.stop_btn.setIconSize(QSize(16, 16))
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

    def _populate_vendor_checkboxes(self) -> None:
        while self._vendor_grid.count():
            child = self._vendor_grid.takeAt(0)
            if child.widget() is not None:
                child.widget().deleteLater()
        self._vendor_checkboxes.clear()

        rule_folders: list[str] = []
        try:
            if oa.RULES_FILE.exists():
                rule_folders = [r.folder_name for r in oa.parse_rules_markdown(oa.RULES_FILE)]
        except Exception:
            rule_folders = []

        db_folders: list[str] = []
        if oa.STATE_DB_PATH.exists():
            store = oa.StateStore(oa.STATE_DB_PATH)
            try:
                db_folders = store.list_tracked_folders()
            except Exception:
                db_folders = []
            finally:
                store.close()

        options: list[tuple[str, str]] = []
        seen: set[str] = set()
        for name in rule_folders:
            if name and name not in seen:
                seen.add(name)
                options.append((name, name))

        if oa.DEFAULT_FOLDER not in seen:
            seen.add(oa.DEFAULT_FOLDER)
            options.append((oa.DEFAULT_FOLDER, oa.DEFAULT_FOLDER))

        for name in db_folders:
            if name and name not in seen:
                seen.add(name)
                options.append((name, f"{name} (歷史紀錄)"))

        cols = 5
        for idx, (folder_name, label) in enumerate(options):
            cb = QCheckBox(label)
            cb.setProperty("folder_name", folder_name)
            cb.setChecked(False)
            self._vendor_grid.addWidget(cb, idx // cols, idx % cols)
            self._vendor_checkboxes.append(cb)

    def _on_vendor_filter_toggled(self, enabled: bool) -> None:
        self._vendor_scroll.setVisible(enabled)
        self.vendor_select_all_btn.setVisible(enabled)
        self.vendor_clear_all_btn.setVisible(enabled)
        self.apply_filter_btn.setVisible(enabled)
        for cb in self._vendor_checkboxes:
            cb.setEnabled(enabled)

    def _set_all_vendors(self, checked: bool) -> None:
        for cb in self._vendor_checkboxes:
            cb.setChecked(checked)

    def _selected_target_folders(self) -> list[str] | None:
        if not self.filter_vendor_cb.isChecked():
            return None
        return [
            str(cb.property("folder_name"))
            for cb in self._vendor_checkboxes
            if cb.isChecked() and cb.property("folder_name")
        ]

    def _set_filter_controls_enabled(self, enabled: bool) -> None:
        self.filter_vendor_cb.setEnabled(enabled)
        self.vendor_select_all_btn.setEnabled(enabled)
        self.vendor_clear_all_btn.setEnabled(enabled)
        self.apply_filter_btn.setEnabled(enabled)
        sub_enabled = enabled and self.filter_vendor_cb.isChecked()
        for cb in self._vendor_checkboxes:
            cb.setEnabled(sub_enabled)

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

        target_folders = self._selected_target_folders()
        if target_folders is not None and len(target_folders) == 0:
            QMessageBox.information(
                self,
                "提示",
                "請至少勾選一個要掃描的分類廠商（資料夾），或取消勾選「僅掃描指定分類廠商」。",
            )
            return

        self._last_target_folders = target_folders
        self.issue_tree.clear()
        self.summary_label.setText("正在背景比對資料庫與本機磁碟檔案...")
        self.progress_label.setText("準備開始比對（大型 CAD 圖檔可能需要數秒，可隨時停止）...")
        self.repair_btn.setEnabled(False)
        self.reaudit_btn.setEnabled(False)
        self.select_all_btn.setEnabled(False)
        self.unselect_all_btn.setEnabled(False)
        self._set_filter_controls_enabled(False)
        self.stop_btn.setEnabled(True)

        self.audit_worker = AuditWorker(target_folders=target_folders)
        self.audit_worker.progress_updated.connect(self._on_audit_progress)
        self.audit_worker.finished_audit.connect(self._on_audit_finished)
        self.audit_worker.start()

    def _on_audit_progress(self, idx: int, total: int, filename: str) -> None:
        self.summary_label.setText(f"正在比對本機檔案指紋：{idx} / {total}")
        self.progress_label.setText(f"目前檢查：{filename}")

    def _on_audit_finished(self, result_obj: object, error_msg: str) -> None:
        self.stop_btn.setEnabled(False)
        self.reaudit_btn.setEnabled(True)
        self._set_filter_controls_enabled(True)

        if error_msg or not isinstance(result_obj, oa.IntegrityAuditResult):
            self.summary_label.setText("比對失敗")
            self.progress_label.setText(f"比對失敗：{error_msg}")
            if error_msg:
                QMessageBox.warning(self, "檢查失敗", error_msg)
            return

        result = result_obj
        self.audit_result = result
        if self._last_target_folders is None:
            scope_text = "全部廠商"
        elif len(self._last_target_folders) <= 4:
            scope_text = "、".join(self._last_target_folders)
        else:
            scope_text = f"{'、'.join(self._last_target_folders[:3])} 等 {len(self._last_target_folders)} 家"
        self.summary_label.setText(
            f"範圍：{scope_text} ｜ 共檢查 {result.total_records} 筆紀錄 ｜ 正常：{result.ok_count} ｜ "
            f"建立舊檔指紋：{result.backfilled_count} ｜ 缺檔：{result.missing_count} ｜ "
            f"已變更：{result.modified_count} ｜ 已另存備份：{result.backed_up_count}"
        )

        self.issue_tree.setUpdatesEnabled(False)
        try:
            self.issue_tree.clear()
            mono_font = _create_mono_font(9)
            for issue in result.issues:
                file_name = Path(issue.saved_path).name
                if issue.status == "missing":
                    status_text = "缺檔（補抓回原路徑）"
                    status_icon = _render_svg_icon("alert_circle", self._theme["danger_text"])
                    detail_text = f"檔案已遺失（原大小：{self._format_size(issue.expected_size)}）"
                    checked = True
                elif issue.status == "modified":
                    status_text = "已變更（另存 _原始檔）"
                    status_icon = _render_svg_icon("edit", self._theme["log_warning"])
                    detail_text = (
                        f"雜湊不同：{self._format_size(issue.expected_size)} → "
                        f"{self._format_size(issue.actual_size)}"
                    )
                    checked = True
                else:
                    backup_name = Path(issue.existing_backup_path or "").name
                    status_text = "已變更（已有原始備份）"
                    status_icon = _render_svg_icon("check_circle", self._theme["log_success"])
                    detail_text = f"已存在備份：{backup_name}"
                    checked = False

                item = QTreeWidgetItem(
                    [status_text, issue.target_folder, file_name, detail_text, issue.saved_path]
                )
                item.setIcon(0, status_icon)
                item.setFont(4, mono_font)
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
        self._set_filter_controls_enabled(False)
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
        self._set_filter_controls_enabled(True)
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
        self.resize(1100, 760)
        self.setMinimumSize(940, 640)
        self.worker: ArchiveWorker | None = None
        self.app_config = oa.load_app_config(oa.CONFIG_FILE)
        oa.ensure_rules_file(oa.RULES_FILE)
        self.rules: list[oa.ClassificationRule] = []  # type: ignore
        self._saved_rules_snapshot: list[oa.ClassificationRule] = []  # type: ignore
        self._report_records: list[oa.ArchiveReportRecord] = []  # type: ignore
        self._filtered_report_records: list[oa.ArchiveReportRecord] = []  # type: ignore
        self._last_history_sig: tuple[int, str] | None = None
        self._syncing_rule_form = False
        self._force_quit = False
        self._tray_notified = False
        self.tray_icon: QSystemTrayIcon | None = None
        self._themed_buttons: list[tuple[QPushButton, str, str]] = []
        self._last_run_source = "manual_gui"
        self._next_auto_run_at: datetime | None = None
        self._exec_state_kind = "idle"
        self._exec_state_text = "待命中"
        self._local_server: QLocalServer | None = None
        self._auto_timer = QTimer(self)
        self._auto_timer.timeout.connect(self._on_auto_schedule_tick)

        self.settings = QSettings("OutlookArchiver", "CADTool")
        saved_mode = str(self.settings.value("ui/theme_mode", "light"))
        if saved_mode not in ("light", "dark"):
            saved_mode = _detect_system_theme()
        self.theme_mode = saved_mode
        self._active_theme = _THEMES[self.theme_mode]

        self._build_ui()
        self._apply_theme()
        self._setup_tray_icon(app_icon)

        app = QApplication.instance()
        if app is not None:
            app.commitDataRequest.connect(self._on_commit_data_request)
            app.aboutToQuit.connect(self._cleanup_tray_icon)

        self._load_rules_into_editor()
        self._load_history_table()
        self._apply_auto_schedule_settings(trigger_startup_if_enabled=True)

    def _register_icon_button(self, btn: QPushButton, icon_name: str, role: str = "default") -> QPushButton:
        """註冊按鈕的向量圖示，隨主題切換自動更新顏色。"""
        btn.setIconSize(QSize(16, 16))
        self._themed_buttons.append((btn, icon_name, role))
        return btn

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
        self._auto_timer.stop()
        self._save_app_config()
        if self.worker and self.worker.isRunning():
            self.worker.request_cancel()
            self.worker.wait(5000)
        if self._local_server is not None:
            try:
                self._local_server.close()
            except Exception:
                pass
            self._local_server = None
        self._cleanup_tray_icon()
        app = QApplication.instance()
        if app is not None:
            app.quit()
        else:
            self.close()

    def _resolve_effective_theme_name(self) -> str:
        return self.theme_mode if self.theme_mode in ("light", "dark") else "light"

    def _apply_theme(self) -> None:
        app = QApplication.instance()
        effective = self._resolve_effective_theme_name()
        if app is not None:
            hints = app.styleHints()
            try:
                if effective == "dark" and hasattr(hints, "setColorScheme"):
                    hints.setColorScheme(Qt.ColorScheme.Dark)
                elif effective == "light" and hasattr(hints, "setColorScheme"):
                    hints.setColorScheme(Qt.ColorScheme.Light)
            except Exception:
                pass

        theme = _THEMES[effective]
        self._active_theme = theme

        self.setStyleSheet(_build_stylesheet(theme))
        self.title_label.setStyleSheet(
            f"font-size: 18px; font-weight: bold; color: {theme['title_text']}; background: transparent;"
        )
        self.hint_label.setStyleSheet(
            f"color: {theme['hint_text']}; background: {theme['hint_bg']}; "
            f"border: 1px solid {theme['hint_border']}; border-radius: 6px; padding: 10px 12px; font-size: 12px;"
        )
        for card in self.stat_cards:
            card.apply_theme(theme)
        self._apply_exec_state_pill_style()

        if hasattr(self, "_rule_delegate"):
            self._rule_delegate.set_theme(theme)
            self.rule_list.viewport().update()
        if hasattr(self, "_history_delegate"):
            self._history_delegate.set_theme(theme)
            self.history_tree.viewport().update()

        # 主題切換按鈕：淺色顯示月亮（切換深色）、深色顯示太陽（切換淺色）
        if effective == "light":
            self.theme_toggle_btn.setIcon(_render_svg_icon("moon", theme["text"], size=16))
            self.theme_toggle_btn.setToolTip("切換至深色模式")
        else:
            self.theme_toggle_btn.setIcon(_render_svg_icon("sun", theme["text"], size=16))
            self.theme_toggle_btn.setToolTip("切換至淺色模式")

        for btn, icon_name, role in self._themed_buttons:
            if role == "primary":
                fg = "#FFFFFF"
            elif role == "danger":
                fg = "#FFFFFF"
            elif role == "secondary_accent":
                fg = theme["secondary_accent_text"]
            else:
                fg = theme["text"]
            btn.setIcon(_render_svg_icon(icon_name, fg, theme["btn_disabled_text"], size=16))

        if hasattr(self, "_search_icon_action"):
            self._search_icon_action.setIcon(_render_svg_icon("search", theme["muted_text"], size=15))
        if hasattr(self, "_clear_db_action"):
            self._clear_db_action.setIcon(_render_svg_icon("trash", theme["danger_text"], size=15))

        if hasattr(self, "save_rules_btn"):
            self._update_rules_dirty_ui()
        if self._report_records:
            self._render_history_report()

    def _toggle_theme(self) -> None:
        self.theme_mode = "dark" if self._resolve_effective_theme_name() == "light" else "light"
        self.settings.setValue("ui/theme_mode", self.theme_mode)
        self._apply_theme()

    def _build_ui(self) -> None:
        central = QWidget()
        self.setCentralWidget(central)
        root_layout = QVBoxLayout(central)
        root_layout.setContentsMargins(18, 14, 18, 10)
        root_layout.setSpacing(12)

        # 精簡頂部標題列
        header_layout = QHBoxLayout()
        header_layout.setContentsMargins(0, 0, 0, 2)
        header_layout.setSpacing(8)
        self.title_label = QLabel(f"Outlook 附件自動分類歸檔工具 {oa.APP_VERSION}")

        self.theme_toggle_btn = QPushButton()
        self.theme_toggle_btn.setObjectName("IconBtn")
        self.theme_toggle_btn.setFixedSize(34, 34)
        self.theme_toggle_btn.setIconSize(QSize(16, 16))
        self.theme_toggle_btn.clicked.connect(self._toggle_theme)

        open_out_btn = self._register_icon_button(QPushButton("開啟歸檔根目錄"), "folder_open")
        open_out_btn.clicked.connect(self._open_output_dir)
        open_log_btn = self._register_icon_button(QPushButton("開啟 Log 檔"), "file_text")
        open_log_btn.clicked.connect(self._open_log_file)

        header_layout.addWidget(self.title_label)
        header_layout.addStretch()
        header_layout.addWidget(open_out_btn)
        header_layout.addWidget(open_log_btn)
        header_layout.addWidget(self.theme_toggle_btn)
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
        root_layout.addWidget(self.tabs, stretch=1)

        # 底部標準細長型 Status Bar
        status_bar = QStatusBar(self)
        status_bar.setObjectName("MainStatusBar")
        status_bar.setSizeGripEnabled(False)
        self.setStatusBar(status_bar)

        self.status_label = QLabel("")
        self.status_label.setContentsMargins(6, 0, 0, 0)
        self.config_status_label = QLabel("")
        self.config_status_label.setContentsMargins(0, 0, 8, 0)
        status_bar.addWidget(self.status_label, 1)
        status_bar.addPermanentWidget(self.config_status_label)
        self._update_config_status_bar()

    def _update_config_status_bar(self) -> None:
        if not hasattr(self, "config_status_label"):
            return
        dirty_suffix = "（未儲存）" if self._is_rules_dirty() else ""
        self.config_status_label.setText(
            f"設定：config.json ｜ 規則：{len(self.rules)} 條 (rules.md{dirty_suffix})"
        )

    def _update_schedule_ui_indicators(self) -> None:
        if hasattr(self, "schedule_btn"):
            if self.app_config.auto_schedule_enabled:
                self.schedule_btn.setText(f"自動排程 ({self.app_config.auto_schedule_interval_minutes}m)")
                next_txt = (
                    self._next_auto_run_at.strftime("%H:%M:%S")
                    if self._next_auto_run_at is not None
                    else "待排定"
                )
                self.schedule_btn.setToolTip(
                    f"內建排程已啟用：每 {self.app_config.auto_schedule_interval_minutes} 分鐘自動歸檔\n"
                    f"下次預計執行：{next_txt}"
                )
            else:
                self.schedule_btn.setText("自動排程 (關)")
                self.schedule_btn.setToolTip("內建自動排程已停用，點擊進行設定")

        if hasattr(self, "next_check_label"):
            if self.app_config.auto_schedule_enabled:
                next_full = (
                    self._next_auto_run_at.strftime("%Y-%m-%d %H:%M:%S")
                    if self._next_auto_run_at is not None
                    else "待排定"
                )
                self.next_check_label.setText(next_full)
            else:
                self.next_check_label.setText("未啟用")

        if self.tray_icon is not None:
            sched_tip = (
                f"內建排程：每 {self.app_config.auto_schedule_interval_minutes} 分鐘"
                if self.app_config.auto_schedule_enabled
                else "內建排程：已停用"
            )
            self.tray_icon.setToolTip(f"Outlook 附件自動分類歸檔工具 {oa.APP_VERSION}\n{sched_tip}")
        self._update_config_status_bar()

    def _apply_exec_state_pill_style(self) -> None:
        if not hasattr(self, "exec_state_pill"):
            return
        theme = self._active_theme
        kind = self._exec_state_kind
        if kind == "running":
            label, color = "執行中", theme["primary"]
        elif kind == "stopping":
            label, color = "停止中", theme["log_warning"]
        elif kind == "success":
            label, color = "已完成", theme["log_success"]
        elif kind == "error":
            label, color = "錯誤", theme["log_error"]
        elif kind == "warning":
            label, color = "略過", theme["log_warning"]
        else:
            label, color = "待命中", theme["muted_text"]

        self.exec_state_pill.setText(f"● {label}")
        self.exec_state_pill.setStyleSheet(
            f"font-size: 12px; font-weight: 600; color: {color}; "
            f"background: {theme['surface_subtle']}; "
            f"border: 1px solid {theme['border']}; border-radius: 10px; "
            f"padding: 3px 10px;"
        )

    def _set_execution_status(self, kind: str, text: str) -> None:
        self._exec_state_kind = kind
        self._exec_state_text = text
        if hasattr(self, "exec_state_label"):
            self.exec_state_label.setText(text)
        self._apply_exec_state_pill_style()

    def _apply_auto_schedule_settings(self, *, trigger_startup_if_enabled: bool = False) -> None:
        self._auto_timer.stop()
        if self.app_config.auto_schedule_enabled:
            interval_min = max(1, int(self.app_config.auto_schedule_interval_minutes))
            self._auto_timer.start(interval_min * 60 * 1000)
            self._next_auto_run_at = datetime.now() + timedelta(minutes=interval_min)
            if trigger_startup_if_enabled and self.app_config.auto_schedule_run_on_startup:
                QTimer.singleShot(3000, self._on_auto_schedule_tick)
        else:
            self._next_auto_run_at = None
        self._update_schedule_ui_indicators()

    def reload_auto_schedule(self, updated_cfg: oa.AppConfig) -> None:
        self.app_config = updated_cfg
        self._apply_auto_schedule_settings(trigger_startup_if_enabled=False)

    def _on_auto_schedule_tick(self) -> None:
        if not self.app_config.auto_schedule_enabled:
            return
        interval_min = max(1, int(self.app_config.auto_schedule_interval_minutes))
        self._next_auto_run_at = datetime.now() + timedelta(minutes=interval_min)
        self._update_schedule_ui_indicators()
        if self.worker and self.worker.isRunning():
            self._set_execution_status("warning", "執行中（上一次歸檔尚未完成，已略過本次定時排程）")
            return
        self._start_run(dry_run=False, source="schedule")

    def _on_tab_changed(self, index: int) -> None:
        if self.tabs.widget(index) is self._history_tab:
            self._load_history_table()

    # ------------------------------------------------------------------
    # Tab 1: 執行與監控
    # ------------------------------------------------------------------
    def _build_runner_tab(self) -> QWidget:
        tab = QWidget()
        layout = QVBoxLayout(tab)
        layout.setContentsMargins(0, 8, 0, 0)
        layout.setSpacing(16)

        # 執行參數卡片
        cfg_card = CardFrame("執行參數")
        cfg_grid = QGridLayout()
        cfg_grid.setHorizontalSpacing(14)
        cfg_grid.setVerticalSpacing(12)

        lbl_out = QLabel("輸出根目錄")
        lbl_out.setObjectName("FormLabel")
        self.output_dir_edit = QLineEdit(self.app_config.output_root_dir)
        self.output_dir_edit.setObjectName("GroupedLeftInput")
        self.output_dir_edit.setFont(_create_mono_font(10))
        self.output_dir_edit.editingFinished.connect(self._save_app_config)

        browse_btn = self._register_icon_button(QPushButton("瀏覽..."), "folder_open")
        browse_btn.setObjectName("GroupedRightBtn")
        browse_btn.clicked.connect(self._browse_output_dir)

        out_group = QHBoxLayout()
        out_group.setContentsMargins(0, 0, 0, 0)
        out_group.setSpacing(0)
        out_group.addWidget(self.output_dir_edit, stretch=1)
        out_group.addWidget(browse_btn)

        cfg_grid.addWidget(lbl_out, 0, 0)
        cfg_grid.addLayout(out_group, 0, 1, 1, 3)

        lbl_days = QLabel("掃描最近天數")
        lbl_days.setObjectName("FormLabel")
        self.days_spin = QSpinBox()
        self.days_spin.setRange(0, 3650)
        self.days_spin.setFixedWidth(104)
        self.days_spin.setFont(_create_mono_font(10))
        self.days_spin.setValue(self.app_config.days_back)
        self.days_spin.setSpecialValueText("0 (不限)")
        self.days_spin.setToolTip("設為 0 表示不限制掃描天數")
        self.days_spin.valueChanged.connect(lambda _val: self._save_app_config())

        lbl_acc = QLabel("目標信箱（選填）")
        lbl_acc.setObjectName("FormLabel")
        lbl_acc.setContentsMargins(12, 0, 0, 0)
        self.account_edit = QLineEdit(self.app_config.target_account_email)
        self.account_edit.setFont(_create_mono_font(10))
        self.account_edit.setPlaceholderText("留空使用 Outlook 預設帳號")
        self.account_edit.editingFinished.connect(self._save_app_config)

        cfg_grid.addWidget(lbl_days, 1, 0)
        cfg_grid.addWidget(self.days_spin, 1, 1)
        cfg_grid.addWidget(lbl_acc, 1, 2)
        cfg_grid.addWidget(self.account_edit, 1, 3)
        cfg_grid.setColumnStretch(3, 1)
        cfg_card.body_layout.addLayout(cfg_grid)
        layout.addWidget(cfg_card)

        # 操作按鈕列
        btn_row = QHBoxLayout()
        btn_row.setSpacing(10)
        self.run_btn = self._register_icon_button(QPushButton("開始正式歸檔"), "play", role="primary")
        self.run_btn.setObjectName("PrimaryBtn")
        self.run_btn.clicked.connect(lambda: self._start_run(dry_run=False))

        self.dry_run_btn = self._register_icon_button(
            QPushButton("模擬測試 (Dry-Run)"), "flask", role="secondary_accent"
        )
        self.dry_run_btn.setObjectName("SecondaryAccentBtn")
        self.dry_run_btn.clicked.connect(lambda: self._start_run(dry_run=True))

        self.stop_btn = self._register_icon_button(QPushButton("停止"), "square", role="danger")
        self.stop_btn.setObjectName("DangerBtn")
        self.stop_btn.setEnabled(False)
        self.stop_btn.clicked.connect(self._stop_run)

        self.schedule_btn = self._register_icon_button(QPushButton("自動排程"), "clock")
        self.schedule_btn.clicked.connect(self._open_schedule_dialog)

        btn_row.addWidget(self.run_btn)
        btn_row.addWidget(self.dry_run_btn)
        btn_row.addWidget(self.stop_btn)
        btn_row.addWidget(self.schedule_btn)
        btn_row.addStretch()
        layout.addLayout(btn_row)

        # 數據儀表板卡片（5 張等寬）
        cards_row = QHBoxLayout()
        cards_row.setSpacing(12)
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
            cards_row.addWidget(card, 1)
        layout.addLayout(cards_row, stretch=1)

        # 執行狀態卡片
        self.exec_state_pill = QLabel("● 待命中")
        status_card = CardFrame("執行狀態", right_widget=self.exec_state_pill, spacing=12)
        status_grid = QGridLayout()
        status_grid.setHorizontalSpacing(20)
        status_grid.setVerticalSpacing(12)

        lbl_state = QLabel("當前狀態")
        lbl_state.setObjectName("StatusRowLabel")
        self.exec_state_label = QLabel(self._exec_state_text)
        self.exec_state_label.setObjectName("StatusValueLabel")
        self.exec_state_label.setWordWrap(True)

        lbl_next = QLabel("下次檢查時間")
        lbl_next.setObjectName("StatusRowLabel")
        self.next_check_label = QLabel("待排定")
        self.next_check_label.setObjectName("StatusTimeLabel")
        self.next_check_label.setFont(_create_mono_font(11))

        status_grid.addWidget(lbl_state, 0, 0)
        status_grid.addWidget(self.exec_state_label, 0, 1)
        status_grid.addWidget(lbl_next, 1, 0)
        status_grid.addWidget(self.next_check_label, 1, 1)
        status_grid.setColumnStretch(1, 1)
        status_card.body_layout.addLayout(status_grid)
        layout.addWidget(status_card)

        return tab

    # ------------------------------------------------------------------
    # Tab 2: 分類規則編輯器
    # ------------------------------------------------------------------
    def _build_rules_tab(self) -> QWidget:
        tab = QWidget()
        layout = QVBoxLayout(tab)
        layout.setContentsMargins(0, 8, 0, 0)
        layout.setSpacing(14)

        self.hint_label = QLabel(
            "說明：由上往下依序比對（兩階段：先比對主旨 / 寄件人 / Email / 附件檔名；全部未命中時再比對內文）。"
            "同一欄位多個關鍵字請用逗號「,」或頓號「、」分隔。"
        )
        self.hint_label.setWordWrap(True)
        layout.addWidget(self.hint_label)

        splitter = QSplitter(Qt.Orientation.Horizontal)
        splitter.setHandleWidth(12)

        # 左側規則清單卡片
        left_card = CardFrame("分類規則清單", margins=(14, 14, 14, 14), spacing=10)
        self.rule_list = QListWidget()
        self.rule_list.setMouseTracking(True)
        self._rule_delegate = RuleItemDelegate(self.rule_list)
        self.rule_list.setItemDelegate(self._rule_delegate)
        self.rule_list.currentRowChanged.connect(self._on_rule_selected)
        left_card.body_layout.addWidget(self.rule_list, stretch=1)

        list_btns = QHBoxLayout()
        list_btns.setSpacing(6)
        add_btn = self._register_icon_button(QPushButton("新增"), "plus")
        add_btn.clicked.connect(self._add_rule)
        up_btn = self._register_icon_button(QPushButton("上移"), "arrow_up")
        up_btn.clicked.connect(lambda: self._move_rule(-1))
        down_btn = self._register_icon_button(QPushButton("下移"), "arrow_down")
        down_btn.clicked.connect(lambda: self._move_rule(1))
        del_btn = self._register_icon_button(QPushButton("刪除"), "trash")
        del_btn.clicked.connect(self._delete_rule)
        for btn in (add_btn, up_btn, down_btn, del_btn):
            list_btns.addWidget(btn)
        left_card.body_layout.addLayout(list_btns)
        splitter.addWidget(left_card)

        # 右側欄位編輯表單卡片
        right_card = CardFrame("規則明細編輯", margins=(18, 16, 18, 16), spacing=8)
        scroll = QScrollArea()
        scroll.setObjectName("TransparentScroll")
        scroll.setWidgetResizable(True)
        scroll.setFrameShape(QFrame.Shape.NoFrame)

        form_host = QWidget()
        form_host.setObjectName("TransparentScrollContent")
        form_grid = QGridLayout(form_host)
        form_grid.setContentsMargins(0, 2, 4, 2)
        form_grid.setHorizontalSpacing(16)
        form_grid.setVerticalSpacing(12)

        self.rule_folder_edit = QLineEdit()
        self.rule_subjects_edit = QLineEdit()
        self.rule_senders_edit = QLineEdit()
        self.rule_emails_edit = QLineEdit()
        self.rule_attachments_edit = QLineEdit()
        self.rule_bodies_edit = QLineEdit()

        field_specs: list[tuple[str, QLineEdit, str]] = [
            ("目標資料夾", self.rule_folder_edit, "分類後在輸出根目錄建立的資料夾名稱（會自動過濾非法路徑字元）"),
            ("主旨關鍵字", self.rule_subjects_edit, "第一階段優先比對；多個關鍵字請以逗號「,」或頓號「、」分隔"),
            ("寄件人", self.rule_senders_edit, "第一階段比對寄件人顯示名稱"),
            ("Email", self.rule_emails_edit, "第一階段比對寄件人 Email 位址或網域（可用逗號分隔多筆）"),
            ("附件檔名", self.rule_attachments_edit, "整封連動：任一附件檔名命中時，整封信件的所有附件皆歸類至此資料夾"),
            ("內文關鍵字", self.rule_bodies_edit, "第二階段備援：僅在第一階段所有欄位皆未命中時，才比對信件內文"),
        ]

        for row_idx, (label_text, edit, helper_text) in enumerate(field_specs):
            edit.textChanged.connect(self._on_rule_form_edited)

            lbl = QLabel(label_text)
            lbl.setObjectName("FormLabel")
            lbl.setMinimumWidth(86)
            lbl.setAlignment(Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter)

            field_col = QVBoxLayout()
            field_col.setContentsMargins(0, 0, 0, 0)
            field_col.setSpacing(4)
            field_col.addWidget(edit)

            helper = QLabel(helper_text)
            helper.setObjectName("HelperText")
            helper.setWordWrap(True)
            field_col.addWidget(helper)

            form_grid.addWidget(lbl, row_idx, 0, alignment=Qt.AlignmentFlag.AlignTop)
            form_grid.addLayout(field_col, row_idx, 1)

        form_grid.setColumnStretch(1, 1)
        form_grid.setRowStretch(len(field_specs), 1)
        scroll.setWidget(form_host)
        right_card.body_layout.addWidget(scroll)
        splitter.addWidget(right_card)

        splitter.setSizes([310, 720])
        layout.addWidget(splitter, stretch=1)

        # 底部還原與儲存列
        bottom_row = QHBoxLayout()
        bottom_row.setSpacing(10)
        self.revert_btn = self._register_icon_button(QPushButton("還原變更"), "rotate_ccw")
        self.revert_btn.setEnabled(False)
        self.revert_btn.clicked.connect(self._revert_rules_changes)

        self.dirty_indicator_label = QLabel("有未儲存的規則變更")
        self.dirty_indicator_label.setObjectName("DirtyIndicator")
        self.dirty_indicator_label.setVisible(False)

        self.reload_btn = self._register_icon_button(QPushButton("從 rules.md 重新載入"), "refresh")
        self.reload_btn.clicked.connect(self._load_rules_into_editor)

        self.save_rules_btn = QPushButton("儲存規則至 rules.md")
        self.save_rules_btn.setObjectName("SaveRulesBtn")
        self.save_rules_btn.setIconSize(QSize(16, 16))
        self.save_rules_btn.clicked.connect(self._save_rules_from_editor)

        bottom_row.addWidget(self.revert_btn)
        bottom_row.addWidget(self.dirty_indicator_label)
        bottom_row.addStretch()
        bottom_row.addWidget(self.reload_btn)
        bottom_row.addWidget(self.save_rules_btn)
        layout.addLayout(bottom_row)

        return tab

    # ------------------------------------------------------------------
    # Tab 3: 已歸檔報表（依廠商 - 收件日期時間分類）
    # ------------------------------------------------------------------
    def _build_history_tab(self) -> QWidget:
        tab = QWidget()
        layout = QVBoxLayout(tab)
        layout.setContentsMargins(0, 8, 0, 0)
        layout.setSpacing(16)

        # 篩選與智慧搜尋卡片（右側操作鍵與危險操作選單分離）
        filter_actions_widget = QWidget()
        filter_actions_layout = QHBoxLayout(filter_actions_widget)
        filter_actions_layout.setContentsMargins(0, 0, 0, 0)
        filter_actions_layout.setSpacing(8)

        refresh_btn = self._register_icon_button(QPushButton("重新整理"), "refresh")
        refresh_btn.setObjectName("SubtleBtn")
        refresh_btn.clicked.connect(self._load_history_table)
        check_integrity_btn = self._register_icon_button(QPushButton("檢查缺檔 / 變更"), "shield_check")
        check_integrity_btn.setObjectName("SubtleBtn")
        check_integrity_btn.clicked.connect(self._open_integrity_dialog)
        export_btn = self._register_icon_button(QPushButton("匯出 CSV"), "download")
        export_btn.setObjectName("SubtleBtn")
        export_btn.clicked.connect(self._export_history_csv)

        divider = QFrame()
        divider.setObjectName("ToolbarDivider")
        divider.setFixedHeight(20)

        # 高風險操作隔離至「更多操作」下拉選單
        self.more_history_btn = self._register_icon_button(QPushButton("更多操作 ▾"), "more_vertical")
        self.more_history_btn.setObjectName("SubtleBtn")
        more_menu = QMenu(self.more_history_btn)
        self._clear_db_action = QAction("清空防重複紀錄...", self)
        self._clear_db_action.setIcon(_render_svg_icon("trash", self._active_theme["danger_text"], size=15))
        self._clear_db_action.triggered.connect(self._clear_state_db)
        more_menu.addAction(self._clear_db_action)
        self.more_history_btn.setMenu(more_menu)

        filter_actions_layout.addWidget(refresh_btn)
        filter_actions_layout.addWidget(check_integrity_btn)
        filter_actions_layout.addWidget(export_btn)
        filter_actions_layout.addWidget(divider)
        filter_actions_layout.addWidget(self.more_history_btn)

        filter_card = CardFrame(
            "報表篩選與智慧搜尋",
            right_widget=filter_actions_widget,
            margins=(16, 14, 16, 14),
            spacing=10,
        )

        row1 = QHBoxLayout()
        row1.setSpacing(8)
        vendor_lbl = QLabel("廠商")
        vendor_lbl.setObjectName("FormLabel")
        row1.addWidget(vendor_lbl)

        self.history_vendor_combo = QComboBox()
        self.history_vendor_combo.setMinimumWidth(140)
        self.history_vendor_combo.addItem("全部廠商", "")
        self.history_vendor_combo.currentIndexChanged.connect(self._render_history_report)
        row1.addWidget(self.history_vendor_combo)

        self.history_search_edit = QLineEdit()
        self.history_search_edit.setMinimumWidth(260)
        self.history_search_edit.setClearButtonEnabled(True)
        self._search_icon_action = self.history_search_edit.addAction(
            _render_svg_icon("search", self._active_theme["muted_text"], size=15),
            QLineEdit.ActionPosition.LeadingPosition,
        )
        self.history_search_edit.setPlaceholderText(
            "搜尋關鍵字或日期時間（例：4070、10221440、單井 11200345）..."
        )
        self.history_search_edit.textChanged.connect(self._on_history_search_triggered)
        self.history_search_edit.returnPressed.connect(self._on_history_search_triggered)
        row1.addWidget(self.history_search_edit, stretch=1)

        # 膠囊型快速篩選標籤 (Filter Chips)
        self.chip_today_btn = QPushButton("今天")
        self.chip_today_btn.setObjectName("FilterChip")
        self.chip_today_btn.setCheckable(True)
        self.chip_today_btn.setToolTip("快速篩選今天的歸檔紀錄")
        self.chip_today_btn.clicked.connect(self._on_today_chip_clicked)

        self.chip_now_btn = QPushButton("目前 ±5分")
        self.chip_now_btn.setObjectName("FilterChip")
        self.chip_now_btn.setCheckable(True)
        self.chip_now_btn.setToolTip("快速篩選目前時間前後 5 分鐘內的收件批次")
        self.chip_now_btn.clicked.connect(self._on_now_chip_clicked)

        row1.addWidget(self.chip_today_btn)
        row1.addWidget(self.chip_now_btn)
        filter_card.body_layout.addLayout(row1)

        self.history_search_hint_label = QLabel("")
        self.history_search_hint_label.setObjectName("HelperText")
        self.history_search_hint_label.setVisible(False)
        filter_card.body_layout.addWidget(self.history_search_hint_label)

        layout.addWidget(filter_card)

        # 報表結果與樹狀表格卡片
        report_actions_widget = QWidget()
        summary_actions = QHBoxLayout(report_actions_widget)
        summary_actions.setContentsMargins(0, 0, 0, 0)
        summary_actions.setSpacing(6)

        expand_all_btn = QPushButton("展開全部")
        expand_all_btn.setObjectName("SubtleBtn")
        expand_all_btn.clicked.connect(lambda: self.history_tree.expandAll())

        collapse_all_btn = QPushButton("收合全部")
        collapse_all_btn.setObjectName("SubtleBtn")
        collapse_all_btn.clicked.connect(lambda: self.history_tree.collapseAll())

        open_folder_btn = self._register_icon_button(QPushButton("開啟選取資料夾"), "folder_open")
        open_folder_btn.setObjectName("SubtleBtn")
        open_folder_btn.clicked.connect(self._open_selected_history_folder)

        open_html_btn = self._register_icon_button(QPushButton("查看信件內容 (.html)"), "mail")
        open_html_btn.setObjectName("SubtleBtn")
        open_html_btn.clicked.connect(self._open_selected_history_html)

        summary_actions.addWidget(expand_all_btn)
        summary_actions.addWidget(collapse_all_btn)
        summary_actions.addWidget(open_folder_btn)
        summary_actions.addWidget(open_html_btn)

        report_card = CardFrame(
            "報表統計：0 家廠商 ｜ 0 筆時間批次 ｜ 0 個檔案",
            right_widget=report_actions_widget,
            margins=(16, 14, 16, 14),
            spacing=10,
        )
        self.history_summary_label = report_card.title_label  # type: ignore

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
        self._history_delegate = HistoryTreeDelegate(self.history_tree)
        self.history_tree.setItemDelegate(self._history_delegate)

        copy_shortcut = QShortcut(QKeySequence.StandardKey.Copy, self.history_tree)
        copy_shortcut.setContext(Qt.ShortcutContext.WidgetWithChildrenShortcut)
        copy_shortcut.activated.connect(self._copy_selected_history_text)

        header = self.history_tree.header()
        header.setSectionResizeMode(0, QHeaderView.ResizeMode.Interactive)
        header.setSectionResizeMode(1, QHeaderView.ResizeMode.ResizeToContents)
        header.setSectionResizeMode(2, QHeaderView.ResizeMode.ResizeToContents)
        header.setSectionResizeMode(3, QHeaderView.ResizeMode.ResizeToContents)
        header.setSectionResizeMode(4, QHeaderView.ResizeMode.Stretch)
        self.history_tree.setColumnWidth(0, 290)

        report_card.body_layout.addWidget(self.history_tree, stretch=1)
        layout.addWidget(report_card, stretch=1)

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
            auto_schedule_enabled=self.app_config.auto_schedule_enabled,
            auto_schedule_interval_minutes=self.app_config.auto_schedule_interval_minutes,
            auto_schedule_run_on_startup=self.app_config.auto_schedule_run_on_startup,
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
        log_target = oa.get_latest_log_path(oa.LOG_DIR)
        if log_target is not None and log_target.exists():
            QDesktopServices.openUrl(QUrl.fromLocalFile(str(log_target)))
        else:
            QMessageBox.information(self, "提示", "尚未產生日誌檔案。")

    def _start_run(self, *, dry_run: bool, source: str = "manual_gui") -> None:
        if self.worker and self.worker.isRunning():
            return

        self._last_run_source = source
        self._save_app_config()
        output_root = Path(self.app_config.output_root_dir)
        days_val = self.app_config.days_back
        days_back = None if days_val == 0 else days_val
        account = self.app_config.target_account_email or None

        for card in self.stat_cards:
            card.set_value(0)

        self.run_btn.setEnabled(False)
        self.dry_run_btn.setEnabled(False)
        self.stop_btn.setEnabled(True)
        if dry_run:
            self._set_execution_status("running", "模擬測試執行中")
        elif source == "schedule":
            self._set_execution_status("running", "自動排程歸檔執行中")
        else:
            self._set_execution_status("running", "正式歸檔執行中")
        self.status_label.setText("")

        self.worker = ArchiveWorker(
            dry_run=dry_run,
            days_back=days_back,
            account_email=account,
            output_root=output_root,
            ignore_inline=oa.IGNORE_INLINE_IMAGES,
            use_datetime_subfolder=oa.USE_DATETIME_SUBFOLDER,
            save_email_html=oa.SAVE_EMAIL_HTML,
            source=source,
        )
        self.worker.progress_updated.connect(self._on_progress_updated)
        self.worker.finished_run.connect(self._on_run_finished)
        self.worker.start()

    def _stop_run(self) -> None:
        if self.worker and self.worker.isRunning():
            self.worker.request_cancel()
            self.stop_btn.setEnabled(False)
            self._set_execution_status("stopping", "正在安全停止掃描...")

    def _on_progress_updated(self, stats: dict, current_subject: str) -> None:
        self.card_scanned.set_value(stats.get("scanned_mails", 0))
        self.card_skipped_checked.set_value(stats.get("skipped_checked", 0))
        self.card_saved.set_value(stats.get("saved_attachments", 0))
        self.card_skipped_att.set_value(stats.get("skipped_attachments", 0))
        self.card_errors.set_value(stats.get("errors", 0))
        short_subj = (current_subject[:45] + "...") if len(current_subject) > 45 else current_subject
        self._set_execution_status("running", f"處理中：{short_subj}")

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
            self._set_execution_status("error", f"執行失敗：{error_msg}")
            if self._last_run_source != "schedule" and self.isVisible():
                QMessageBox.warning(self, "執行錯誤", error_msg)
            elif self.tray_icon is not None and self.tray_icon.isVisible():
                self.tray_icon.showMessage(
                    "歸檔執行失敗",
                    error_msg,
                    QSystemTrayIcon.MessageIcon.Warning,
                    4000,
                )
        else:
            finished_at = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            self._set_execution_status("success", f"上次完成於 {finished_at}")
            summary_msg = (
                f"完成：掃描 {stats.get('scanned_mails', 0)} 封，儲存 {stats.get('saved_attachments', 0)} 個附件"
            )
            if (
                not self.isVisible()
                and self.tray_icon is not None
                and self.tray_icon.isVisible()
                and stats.get("saved_attachments", 0) > 0
            ):
                self.tray_icon.showMessage(
                    "Outlook 附件歸檔完成",
                    summary_msg,
                    QSystemTrayIcon.MessageIcon.Information,
                    3000,
                )

    # ------------------------------------------------------------------
    # 規則編輯器邏輯
    # ------------------------------------------------------------------
    @staticmethod
    def _count_rule_keywords(rule: oa.ClassificationRule) -> int:
        return (
            len(rule.subjects)
            + len(rule.senders)
            + len(rule.emails)
            + len(rule.attachments)
            + len(rule.bodies)
        )

    def _is_rules_dirty(self) -> bool:
        return self.rules != self._saved_rules_snapshot

    def _update_rules_dirty_ui(self) -> None:
        if not hasattr(self, "save_rules_btn"):
            return
        dirty = self._is_rules_dirty()
        self.revert_btn.setEnabled(dirty)
        self.dirty_indicator_label.setVisible(dirty)
        self.save_rules_btn.setProperty("dirty", "true" if dirty else "false")
        self.save_rules_btn.style().unpolish(self.save_rules_btn)
        self.save_rules_btn.style().polish(self.save_rules_btn)

        if dirty:
            self.save_rules_btn.setText("儲存規則至 rules.md（未儲存）")
            self.save_rules_btn.setIcon(
                _render_svg_icon(
                    "save",
                    "#FFFFFF",
                    self._active_theme["btn_disabled_text"],
                    size=16,
                    dot_color="#FDE047",
                )
            )
        else:
            self.save_rules_btn.setText("儲存規則至 rules.md")
            self.save_rules_btn.setIcon(
                _render_svg_icon("save", "#FFFFFF", self._active_theme["btn_disabled_text"], size=16)
            )
        self._update_config_status_bar()

    def _load_rules_into_editor(self) -> None:
        try:
            self.rules = oa.parse_rules_markdown(oa.RULES_FILE)
        except Exception as exc:
            QMessageBox.warning(self, "讀取失敗", f"無法讀取 rules.md：{exc}")
            self.rules = []
        self._saved_rules_snapshot = list(self.rules)
        self._refresh_rule_list(selected_row=0 if self.rules else -1)
        self._update_rules_dirty_ui()

    def _revert_rules_changes(self) -> None:
        if not self._is_rules_dirty():
            return
        current_row = self.rule_list.currentRow()
        self.rules = list(self._saved_rules_snapshot)
        next_row = min(max(0, current_row), len(self.rules) - 1) if self.rules else -1
        self._refresh_rule_list(selected_row=next_row)
        self._update_rules_dirty_ui()
        self.status_label.setText("已還原至上次儲存的 rules.md 規則")

    def _refresh_rule_list(self, selected_row: int) -> None:
        self.rule_list.blockSignals(True)
        self.rule_list.clear()
        for rule in self.rules:
            item = QListWidgetItem(rule.folder_name)
            item.setData(Qt.ItemDataRole.UserRole, self._count_rule_keywords(rule))
            self.rule_list.addItem(item)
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
        updated_rule = oa.ClassificationRule(
            folder_name=oa.sanitize_filename(folder_name),
            subjects=self._split_input(self.rule_subjects_edit.text()),
            senders=self._split_input(self.rule_senders_edit.text()),
            emails=self._split_input(self.rule_emails_edit.text()),
            attachments=self._split_input(self.rule_attachments_edit.text()),
            bodies=self._split_input(self.rule_bodies_edit.text()),
        )
        self.rules[row] = updated_rule
        item = self.rule_list.item(row)
        if item is not None:
            item.setText(updated_rule.folder_name)
            item.setData(Qt.ItemDataRole.UserRole, self._count_rule_keywords(updated_rule))
        self._update_rules_dirty_ui()

    def _add_rule(self) -> None:
        new_rule = oa.ClassificationRule("新廠商", (), (), (), (), ())
        self.rules.append(new_rule)
        self._refresh_rule_list(len(self.rules) - 1)
        self._update_rules_dirty_ui()
        self.rule_folder_edit.setFocus()
        self.rule_folder_edit.selectAll()

    def _move_rule(self, delta: int) -> None:
        row = self.rule_list.currentRow()
        target = row + delta
        if row < 0 or target < 0 or target >= len(self.rules):
            return
        self.rules[row], self.rules[target] = self.rules[target], self.rules[row]
        self._refresh_rule_list(target)
        self._update_rules_dirty_ui()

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
        self._update_rules_dirty_ui()

    def _save_rules_from_editor(self) -> None:
        try:
            oa.save_rules_markdown(oa.RULES_FILE, self.rules)
            self._load_rules_into_editor()
            self.status_label.setText(f"已將 {len(self.rules)} 條規則儲存至 rules.md")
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
                rows = store.list_downloaded_attachments(limit=None)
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
        self._sync_quick_chip_states()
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

    def _sync_quick_chip_states(self) -> None:
        tokens = self.history_search_edit.text().split()
        today_str = datetime.now().strftime("%Y%m%d")
        self.chip_today_btn.blockSignals(True)
        self.chip_now_btn.blockSignals(True)
        self.chip_today_btn.setChecked(today_str in tokens)
        self.chip_now_btn.setChecked(any(len(tok) == 12 and tok.isdigit() for tok in tokens))
        self.chip_today_btn.blockSignals(False)
        self.chip_now_btn.blockSignals(False)

    def _on_today_chip_clicked(self, checked: bool) -> None:
        if checked:
            self._insert_quick_search(datetime.now().strftime("%Y%m%d"))
        else:
            parsed = oa.parse_unified_report_query(self.history_search_edit.text(), tolerance_minutes=5)
            self.history_search_edit.setText(" ".join(parsed.keywords))

    def _on_now_chip_clicked(self, checked: bool) -> None:
        if checked:
            self._insert_quick_search(datetime.now().strftime("%Y%m%d%H%M"))
        else:
            parsed = oa.parse_unified_report_query(self.history_search_edit.text(), tolerance_minutes=5)
            self.history_search_edit.setText(" ".join(parsed.keywords))

    def _insert_quick_search(self, date_token: str) -> None:
        parsed = oa.parse_unified_report_query(self.history_search_edit.text(), tolerance_minutes=5)
        parts = [*parsed.keywords, date_token]
        self.history_search_edit.setText(" ".join(parts))

    def _render_history_report(self) -> None:
        vendor = str(self.history_vendor_combo.currentData() or "") or None
        parsed = oa.parse_unified_report_query(self.history_search_edit.text(), tolerance_minutes=5)
        self._sync_quick_chip_states()

        if parsed.status_text:
            self.history_search_hint_label.setText(parsed.status_text)
            color = (
                self._active_theme["log_success"]
                if parsed.has_datetime_filter
                else self._active_theme["muted_text"]
            )
            self.history_search_hint_label.setStyleSheet(
                f"font-size: 12px; color: {color}; background: transparent;"
            )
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

        theme = self._active_theme
        folder_icon = _render_svg_icon("folder", theme["primary"], size=16)
        mail_icon = _render_svg_icon("mail", theme["text"], size=15)
        clock_icon = _render_svg_icon("clock", theme["muted_text"], size=15)
        file_icon = _render_svg_icon("file_text", theme["muted_text"], size=14)
        mono_font = _create_mono_font(9)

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
                        vendor_name,
                        "",
                        "",
                        f"共 {len(batches)} 批 / {vendor_file_count} 檔",
                        vendor_dir,
                    ]
                )
                vendor_item.setIcon(0, folder_icon)
                vendor_item.setFont(0, bold_font)
                vendor_item.setFont(4, mono_font)
                vendor_item.setData(0, Qt.ItemDataRole.UserRole, {"type": "vendor", "path": vendor_dir})

                for batch_label, batch_dt, items in batches:
                    dt_display = batch_dt.strftime("%Y-%m-%d %H:%M") if batch_dt else batch_label
                    batch_dir = str(Path(items[0].saved_path).parent)
                    html_candidate = Path(batch_dir) / oa.EMAIL_HTML_FILENAME
                    has_html = html_candidate.exists()

                    batch_item = QTreeWidgetItem(
                        [
                            batch_label,
                            "",
                            dt_display,
                            f"{len(items)} 檔",
                            batch_dir,
                        ]
                    )
                    batch_item.setIcon(0, mail_icon if has_html else clock_icon)
                    batch_item.setFont(2, mono_font)
                    batch_item.setFont(4, mono_font)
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
                        file_item.setIcon(0, file_icon)
                        file_item.setFont(2, mono_font)
                        file_item.setFont(3, mono_font)
                        file_item.setFont(4, mono_font)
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
        busy, holder = oa.ExecutionLock.is_busy(oa.get_execution_lock_path(oa.STATE_DB_PATH))
        if busy:
            QMessageBox.warning(self, "請稍候", f"目前有其他作業正在執行中（{holder}），請稍候再清空防重複紀錄。")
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

        self._auto_timer.stop()
        if self.worker and self.worker.isRunning():
            self.worker.request_cancel()
            self.worker.wait(5000)
        if self._local_server is not None:
            try:
                self._local_server.close()
            except Exception:
                pass
            self._local_server = None
        self._cleanup_tray_icon()
        super().closeEvent(event)


def build_single_instance_server_name(base_dir: Path = oa.BASE_DIR) -> str:
    """依工具資料夾路徑產生單實例 IPC 名稱，避免同目錄重複開啟 GUI。"""
    digest = hashlib.sha1(str(base_dir.resolve()).lower().encode("utf-8")).hexdigest()[:12]
    return f"OutlookArchiver_GUI_{digest}"


def main() -> int:
    if "--auto" in sys.argv:
        return oa.main(["--source", "schedule"])
    if "--cli-dry-run" in sys.argv:
        return oa.main(["--dry-run", "--limit", "5", "--source", "manual"])

    start_minimized = "--minimized" in sys.argv

    try:
        ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID(
            f"CADTools.OutlookArchiver.{oa.APP_VERSION}"
        )
    except Exception:
        pass

    app = QApplication(sys.argv)

    server_name = build_single_instance_server_name(oa.BASE_DIR)
    probe_socket = QLocalSocket()
    probe_socket.connectToServer(server_name)
    if probe_socket.waitForConnected(250):
        if not start_minimized:
            probe_socket.write(b"SHOW\n")
            probe_socket.waitForBytesWritten(300)
        probe_socket.disconnectFromServer()
        return 0

    app.setFont(QFont("Microsoft JhengHei UI", 10))
    app_icon = _resolve_app_icon()
    if not app_icon.isNull():
        app.setWindowIcon(app_icon)
    win = MainWindow()

    QLocalServer.removeServer(server_name)
    local_server = QLocalServer(app)
    if local_server.listen(server_name):
        def _on_new_instance_connection() -> None:
            while local_server.hasPendingConnections():
                conn = local_server.nextPendingConnection()
                if conn is None:
                    continue
                conn.waitForReadyRead(200)
                payload = bytes(conn.readAll())
                conn.close()
                if b"SHOW" in payload:
                    win._restore_from_tray()

        local_server.newConnection.connect(_on_new_instance_connection)
        win._local_server = local_server

    if start_minimized:
        if win.tray_icon is not None and win.tray_icon.isVisible():
            win.hide()
        else:
            win.showMinimized()
    else:
        win.show()
    return app.exec()


if __name__ == "__main__":
    raise SystemExit(main())
