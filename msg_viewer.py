"""
MSG Viewer - Local offline viewer and converter for Outlook .msg files.
"""

import html as html_lib
import logging
import os
from pathlib import Path
import re
import shutil
import sys

try:
    import extract_msg  # noqa: F401 - ensure dependency is installed before GUI startup
except ImportError:
    print("Error: Missing 'extract-msg' package.")
    print("Install dependencies with: pip install extract-msg PyQt6")
    sys.exit(1)

from PyQt6.QtCore import QByteArray, QSize, Qt, QThread, pyqtSignal
from PyQt6.QtGui import QAction, QColor, QDragEnterEvent, QDropEvent, QIcon, QPainter, QPixmap
from PyQt6.QtSvg import QSvgRenderer
from PyQt6.QtWidgets import (
    QApplication,
    QFileDialog,
    QFormLayout,
    QFrame,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QMainWindow,
    QMenu,
    QMessageBox,
    QProgressBar,
    QPushButton,
    QStatusBar,
    QTabWidget,
    QTextBrowser,
    QTreeWidget,
    QTreeWidgetItem,
    QVBoxLayout,
    QWidget,
)

from core import MessageCache, adapt_html_for_dark_mode, format_size, msg_to_eml, parse_msg

logger = logging.getLogger(__name__)

DARK_BG = "#1a1d23"
PANEL_BG = "#21252e"
SIDEBAR_BG = "#191c23"
ACCENT = "#4f8ef7"
ACCENT_HOVER = "#6ba3ff"
ACCENT_PRESSED = "#3d7ae0"
TEXT_PRIMARY = "#ffffff"
TEXT_SECONDARY = "#8892a4"
BORDER = "#2d3240"
BORDER_SUBTLE = "rgba(255, 255, 255, 0.08)"
SUCCESS = "#4caf7d"
SUCCESS_PRESSED = "#3d9468"
DANGER = "#e05c5c"
DANGER_PRESSED = "#c24949"
ITEM_HOVER = "#2a2f3d"
ITEM_PRESSED = "#252a36"
ITEM_SELECT = "#2e3650"

LUCIDE_PATHS = {
    "plus": '<path d="M5 12h14"/><path d="M12 5v14"/>',
    "folder": '<path d="M20 20a2 2 0 0 0 2-2V8a2 2 0 0 0-2-2h-7.9a2 2 0 0 1-1.69-.9L9.6 3.9A2 2 0 0 0 7.93 3H4a2 2 0 0 0-2 2v13a2 2 0 0 0 2 2Z"/>',
    "x": '<path d="M18 6 6 18"/><path d="m6 6 12 12"/>',
    "search": '<circle cx="11" cy="11" r="8"/><path d="m21 21-4.3-4.3"/>',
    "download": '<path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/><polyline points="7 10 12 15 17 10"/><line x1="12" x2="12" y1="15" y2="3"/>',
    "file-output": '<path d="M4 22h14a2 2 0 0 0 2-2V7l-5-5H6a2 2 0 0 0-2 2v4"/><path d="M14 2v4a2 2 0 0 0 2 2h4"/><path d="M2 15h10"/><path d="m9 18 3-3-3-3"/>',
    "paperclip": '<path d="m21.44 11.05-9.19 9.19a6 6 0 0 1-8.49-8.49l8.57-8.57A4 4 0 1 1 18 8.84l-8.59 8.57a2 2 0 0 1-2.83-2.83l8.49-8.48"/>',
    "archive": '<rect width="20" height="5" x="2" y="3" rx="1"/><path d="M4 8v11a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8"/><path d="M10 12h4"/>',
    "folder-open": '<path d="m6 14 1.5-2.9A2 2 0 0 1 9.24 10H20a2 2 0 0 1 1.94 2.5l-1.54 6a2 2 0 0 1-1.95 1.5H4a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h3.9a2 2 0 0 1 1.69.9l.81 1.2a2 2 0 0 0 1.67.9H18a2 2 0 0 1 2 2v2"/>',
    "mail": '<rect width="20" height="16" x="2" y="4" rx="2"/><path d="m22 7-8.97 5.7a1.94 1.94 0 0 1-2.06 0L2 7"/>',
}


def make_lucide_icon(
    name: str,
    color: str = TEXT_PRIMARY,
    disabled_color: str = TEXT_SECONDARY,
    size: int = 16,
) -> QIcon:
    """Render a crisp Lucide-style SVG icon with consistent 1.75 stroke width."""
    paths = LUCIDE_PATHS[name]
    icon = QIcon()
    for mode, stroke in ((QIcon.Mode.Normal, color), (QIcon.Mode.Disabled, disabled_color)):
        svg = (
            f'<svg xmlns="http://www.w3.org/2000/svg" width="{size}" height="{size}" '
            f'viewBox="0 0 24 24" fill="none" stroke="{stroke}" '
            f'stroke-width="1.75" stroke-linecap="round" stroke-linejoin="round">'
            f"{paths}</svg>"
        )
        renderer = QSvgRenderer(QByteArray(svg.encode("utf-8")))
        scale = 2
        pixmap = QPixmap(size * scale, size * scale)
        pixmap.fill(Qt.GlobalColor.transparent)
        painter = QPainter(pixmap)
        renderer.render(painter)
        painter.end()
        pixmap.setDevicePixelRatio(scale)
        icon.addPixmap(pixmap, mode)
    return icon


STYLESHEET = f"""
QMainWindow, QWidget {{
    background-color: {DARK_BG};
    color: {TEXT_PRIMARY};
    font-family: 'Segoe UI', sans-serif;
    font-size: 13px;
}}

#sidebar {{
    background-color: {SIDEBAR_BG};
    border-right: 1px solid {BORDER_SUBTLE};
}}

QListWidget {{
    background-color: transparent;
    border: none;
    outline: none;
    padding: 4px;
}}

QListWidget::item {{
    background-color: transparent;
    border-radius: 8px;
    padding: 8px 12px;
    margin: 2px 4px;
    color: {TEXT_PRIMARY};
}}

QListWidget::item:hover {{
    background-color: {ITEM_HOVER};
}}

QListWidget::item:selected {{
    background-color: {ITEM_SELECT};
    color: white;
    border-left: 3px solid {ACCENT};
}}

QPushButton {{
    background-color: {PANEL_BG};
    color: {TEXT_PRIMARY};
    border: 1px solid {BORDER_SUBTLE};
    border-radius: 8px;
    padding: 0px 16px 0px 12px;
    font-weight: 500;
    outline: none;
}}

QPushButton[btnSize="sm"] {{
    padding: 0px 12px 0px 8px;
    font-size: 12px;
}}

QPushButton[btnSize="md"] {{
    padding: 0px 16px 0px 12px;
    font-size: 13px;
}}

QPushButton:hover {{
    background-color: {ITEM_HOVER};
    border-color: {ACCENT};
}}

QPushButton:pressed {{
    background-color: {ITEM_PRESSED};
}}

QPushButton:focus {{
    border-color: {ACCENT};
}}

QPushButton:disabled {{
    color: {TEXT_SECONDARY};
    border-color: {BORDER_SUBTLE};
}}

QPushButton#primaryBtn {{
    background-color: {ACCENT};
    color: white;
    border: 1px solid transparent;
    font-weight: 600;
}}

QPushButton#primaryBtn:hover {{
    background-color: {ACCENT_HOVER};
}}

QPushButton#primaryBtn:pressed {{
    background-color: {ACCENT_PRESSED};
}}

QPushButton#primaryBtn:focus {{
    border-color: white;
}}

QPushButton#primaryBtn:disabled {{
    background-color: {BORDER};
    color: {TEXT_SECONDARY};
}}

QPushButton#dangerBtn {{
    background-color: transparent;
    color: {DANGER};
    border: 1px solid {DANGER};
}}

QPushButton#dangerBtn:hover {{
    background-color: {DANGER};
    color: white;
}}

QPushButton#dangerBtn:pressed {{
    background-color: {DANGER_PRESSED};
    border-color: {DANGER_PRESSED};
    color: white;
}}

QPushButton#successBtn {{
    background-color: transparent;
    color: {SUCCESS};
    border: 1px solid {SUCCESS};
}}

QPushButton#successBtn:hover {{
    background-color: {SUCCESS};
    color: white;
}}

QPushButton#successBtn:pressed {{
    background-color: {SUCCESS_PRESSED};
    border-color: {SUCCESS_PRESSED};
    color: white;
}}

QPushButton#successBtn:disabled {{
    background-color: transparent;
    color: {TEXT_SECONDARY};
    border-color: {BORDER_SUBTLE};
}}

QLineEdit {{
    background-color: {PANEL_BG};
    border: 1px solid {BORDER_SUBTLE};
    border-radius: 8px;
    padding: 0px 12px 0px 8px;
    color: {TEXT_PRIMARY};
}}

QLineEdit:hover {{
    border-color: {BORDER};
}}

QLineEdit:focus {{
    border-color: {ACCENT};
}}

QTabWidget::pane {{
    border: none;
    border-top: 1px solid {BORDER_SUBTLE};
    background-color: {PANEL_BG};
}}

QTabBar::tab {{
    background-color: {DARK_BG};
    color: {TEXT_SECONDARY};
    padding: 8px 16px;
    border: 1px solid {BORDER_SUBTLE};
    border-bottom: none;
    margin-right: 4px;
    border-radius: 8px 8px 0 0;
}}

QTabBar::tab:selected {{
    background-color: {PANEL_BG};
    color: {TEXT_PRIMARY};
    border-bottom: 2px solid {ACCENT};
}}

QTabBar::tab:hover {{
    background-color: {ITEM_HOVER};
    color: {TEXT_PRIMARY};
}}

QTextBrowser {{
    background-color: {PANEL_BG};
    border: none;
    color: {TEXT_PRIMARY};
    padding: 16px 20px;
}}

QFrame#attCard {{
    background-color: {DARK_BG};
    border: 1px solid {BORDER_SUBTLE};
    border-radius: 12px;
    padding: 4px;
}}

QTreeWidget {{
    background-color: transparent;
    border: none;
    outline: none;
}}

QTreeWidget::item {{
    padding: 8px 12px;
    border-radius: 8px;
}}

QTreeWidget::item:hover {{
    background-color: {ITEM_HOVER};
}}

QTreeWidget::item:selected {{
    background-color: {ITEM_SELECT};
    color: white;
}}

QTreeWidget QHeaderView::section {{
    background-color: {SIDEBAR_BG};
    color: {TEXT_SECONDARY};
    border: none;
    border-bottom: 1px solid {BORDER_SUBTLE};
    padding: 8px 12px;
    font-size: 11px;
    font-weight: 600;
    letter-spacing: 1px;
    text-transform: uppercase;
}}

QProgressBar {{
    background-color: {PANEL_BG};
    border: none;
    border-radius: 2px;
    height: 4px;
}}

QProgressBar::chunk {{
    background-color: {ACCENT};
    border-radius: 2px;
}}

QStatusBar {{
    background-color: {SIDEBAR_BG};
    border-top: 1px solid {BORDER_SUBTLE};
    color: {TEXT_SECONDARY};
    font-size: 12px;
}}

QMenu {{
    background-color: {PANEL_BG};
    border: 1px solid {BORDER_SUBTLE};
    border-radius: 8px;
    padding: 4px;
}}

QMenu::item {{
    padding: 8px 16px;
    border-radius: 4px;
}}

QMenu::item:selected {{
    background-color: {ITEM_SELECT};
}}

QScrollBar:vertical {{
    background-color: transparent;
    width: 8px;
    margin: 0;
}}

QScrollBar::handle:vertical {{
    background-color: {BORDER};
    border-radius: 4px;
    min-height: 32px;
}}

QScrollBar::handle:vertical:hover {{
    background-color: {TEXT_SECONDARY};
}}

QScrollBar::add-line:vertical, QScrollBar::sub-line:vertical {{
    height: 0;
}}

QScrollBar:horizontal {{
    background-color: transparent;
    height: 8px;
}}

QScrollBar::handle:horizontal {{
    background-color: {BORDER};
    border-radius: 4px;
}}
"""

class LoadThread(QThread):
    progress = pyqtSignal(int, int)
    loaded = pyqtSignal(dict)
    finished_all = pyqtSignal()

    def __init__(self, items: list, cache: MessageCache, from_cache: bool = False):
        super().__init__()
        self.items = items
        self.cache = cache
        self.from_cache = from_cache

    def run(self):
        total = len(self.items)
        for idx, item in enumerate(self.items, 1):
            if self.isInterruptionRequested():
                break
            if self.from_cache:
                data = parse_msg(item["cached_path"], cache_entry=item)
            else:
                try:
                    entry = self.cache.store(item)
                    data = parse_msg(item, cache_entry=entry)
                except Exception as exc:
                    logger.warning("Failed to cache/load %s: %s", item, exc)
                    data = {
                        "hash": "",
                        "filepath": item,
                        "cached_path": item,
                        "filename": os.path.basename(item),
                        "subject": os.path.basename(item),
                        "sender": "",
                        "to": "",
                        "cc": "",
                        "bcc": "",
                        "date": "",
                        "body_html": None,
                        "body_plain": "",
                        "attachments": [],
                        "error": str(exc),
                    }
            self.loaded.emit(data)
            self.progress.emit(idx, total)
        self.finished_all.emit()


class DropListWidget(QListWidget):
    files_dropped = pyqtSignal(list)

    def __init__(self):
        super().__init__()
        self.setAcceptDrops(True)
        self.setDragDropMode(QListWidget.DragDropMode.NoDragDrop)

    def dragEnterEvent(self, event: QDragEnterEvent):
        if event.mimeData().hasUrls():
            event.acceptProposedAction()

    def dragMoveEvent(self, event):
        if event.mimeData().hasUrls():
            event.acceptProposedAction()

    def dropEvent(self, event: QDropEvent):
        paths = []
        for url in event.mimeData().urls():
            path = url.toLocalFile()
            if os.path.isdir(path):
                paths.extend(str(f) for f in Path(path).rglob("*.msg"))
            elif path.lower().endswith(".msg"):
                paths.append(path)
        if paths:
            self.files_dropped.emit(paths)


class MSGViewer(QMainWindow):
    def __init__(self, initial_files: list[str] | None = None, cache_root: Path | None = None):
        super().__init__()
        self.cache = MessageCache(cache_root=cache_root)
        self.messages: list[dict] = []
        self.current: dict | None = None
        self._pending_files = initial_files or []
        self._pending_batches: list[tuple[list, bool]] = []
        self._thread: LoadThread | None = None

        self.setWindowTitle("MSG Viewer")
        self.setMinimumSize(1100, 700)
        self.resize(1280, 780)
        self._build_ui()
        self._connect_signals()
        self._load_initial_state()

    def _build_ui(self):
        central = QWidget()
        self.setCentralWidget(central)
        root = QHBoxLayout(central)
        root.setContentsMargins(0, 0, 0, 0)
        root.setSpacing(0)

        # Left sidebar
        sidebar = QWidget()
        sidebar.setObjectName("sidebar")
        sidebar.setFixedWidth(310)
        sidebar_layout = QVBoxLayout(sidebar)
        sidebar_layout.setContentsMargins(0, 0, 0, 0)
        sidebar_layout.setSpacing(0)

        header = QWidget()
        header.setStyleSheet(f"background-color: {SIDEBAR_BG};")
        header_layout = QVBoxLayout(header)
        header_layout.setContentsMargins(12, 16, 12, 12)
        header_layout.setSpacing(8)

        title_lbl = QLabel("MSG VIEWER")
        title_lbl.setStyleSheet(f"color: {ACCENT}; font-size: 12px; font-weight: 700; letter-spacing: 2px;")
        header_layout.addWidget(title_lbl)

        btn_row = QHBoxLayout()
        btn_row.setSpacing(8)
        self.btn_add_files = QPushButton("Files")
        self.btn_add_files.setIcon(make_lucide_icon("plus", TEXT_PRIMARY, TEXT_SECONDARY, 14))
        self.btn_add_folder = QPushButton("Folder")
        self.btn_add_folder.setIcon(make_lucide_icon("folder", TEXT_PRIMARY, TEXT_SECONDARY, 14))
        self.btn_clear = QPushButton("Clear")
        self.btn_clear.setObjectName("dangerBtn")
        self.btn_clear.setIcon(make_lucide_icon("x", DANGER, TEXT_SECONDARY, 14))
        for btn in (self.btn_add_files, self.btn_add_folder, self.btn_clear):
            btn.setProperty("btnSize", "sm")
            btn.setFixedHeight(32)
            btn.setIconSize(QSize(14, 14))
            btn_row.addWidget(btn)
        header_layout.addLayout(btn_row)

        self.search_box = QLineEdit()
        self.search_box.setPlaceholderText("Search messages...")
        self.search_box.addAction(
            make_lucide_icon("search", TEXT_SECONDARY, TEXT_SECONDARY, 16),
            QLineEdit.ActionPosition.LeadingPosition,
        )
        self.search_box.setFixedHeight(36)
        header_layout.addWidget(self.search_box)

        sidebar_layout.addWidget(header)

        self.stat_lbl = QLabel("No messages")
        self.stat_lbl.setStyleSheet(f"color: {TEXT_SECONDARY}; font-size: 11px; padding: 4px 16px;")
        sidebar_layout.addWidget(self.stat_lbl)

        self.msg_list = DropListWidget()
        self.msg_list.setStyleSheet("QListWidget { font-size: 12px; }")
        self.msg_list.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        sidebar_layout.addWidget(self.msg_list)

        self.progress_bar = QProgressBar()
        self.progress_bar.setFixedHeight(4)
        self.progress_bar.setTextVisible(False)
        self.progress_bar.hide()
        sidebar_layout.addWidget(self.progress_bar)

        root.addWidget(sidebar)

        # Right panel
        content = QWidget()
        content.setStyleSheet(f"background-color: {PANEL_BG};")
        content_layout = QVBoxLayout(content)
        content_layout.setContentsMargins(0, 0, 0, 0)
        content_layout.setSpacing(0)

        toolbar = QWidget()
        toolbar.setStyleSheet(f"background-color: {DARK_BG}; border-bottom: 1px solid {BORDER_SUBTLE};")
        toolbar_layout = QHBoxLayout(toolbar)
        toolbar_layout.setContentsMargins(16, 8, 16, 8)
        toolbar_layout.setSpacing(8)

        self.btn_save_msg = QPushButton("Save .MSG")
        self.btn_save_msg.setIcon(make_lucide_icon("download", TEXT_PRIMARY, TEXT_SECONDARY, 16))
        self.btn_eml = QPushButton("Export EML")
        self.btn_eml.setObjectName("successBtn")
        self.btn_eml.setIcon(make_lucide_icon("file-output", SUCCESS, TEXT_SECONDARY, 16))
        self.btn_save_atts = QPushButton("Save Attachments")
        self.btn_save_atts.setObjectName("primaryBtn")
        self.btn_save_atts.setIcon(make_lucide_icon("paperclip", "white", TEXT_SECONDARY, 16))
        self.btn_eml_all = QPushButton("Export All EML")
        self.btn_eml_all.setIcon(make_lucide_icon("archive", TEXT_PRIMARY, TEXT_SECONDARY, 16))
        self.btn_open_cache = QPushButton("Cache Folder")
        self.btn_open_cache.setIcon(make_lucide_icon("folder-open", TEXT_PRIMARY, TEXT_SECONDARY, 16))

        for btn in (self.btn_save_msg, self.btn_eml, self.btn_save_atts, self.btn_eml_all):
            btn.setProperty("btnSize", "md")
            btn.setFixedHeight(36)
            btn.setIconSize(QSize(16, 16))
            btn.setEnabled(False)
            toolbar_layout.addWidget(btn)

        self.btn_open_cache.setProperty("btnSize", "md")
        self.btn_open_cache.setFixedHeight(36)
        self.btn_open_cache.setIconSize(QSize(16, 16))
        toolbar_layout.addWidget(self.btn_open_cache)

        toolbar_layout.addStretch()

        self.info_lbl = QLabel("")
        self.info_lbl.setStyleSheet(f"color: {TEXT_SECONDARY}; font-size: 12px;")
        toolbar_layout.addWidget(self.info_lbl)

        content_layout.addWidget(toolbar)

        # Tabs (Content + Attachments only)
        self.tabs = QTabWidget()
        self.tabs.setDocumentMode(True)
        self.tabs.setIconSize(QSize(16, 16))
        content_layout.addWidget(self.tabs)

        # Tab 1: Content (General Information + Message Body)
        content_tab = QWidget()
        content_tab_layout = QVBoxLayout(content_tab)
        content_tab_layout.setContentsMargins(0, 0, 0, 0)
        content_tab_layout.setSpacing(0)

        self.info_panel = QWidget()
        self.info_panel.setStyleSheet(f"background-color: {DARK_BG}; border-bottom: 1px solid {BORDER_SUBTLE};")
        info_panel_layout = QVBoxLayout(self.info_panel)
        info_panel_layout.setContentsMargins(20, 16, 20, 16)
        info_panel_layout.setSpacing(8)

        self.lbl_subject = QLabel("")
        self.lbl_subject.setStyleSheet(
            f"color: {TEXT_PRIMARY}; font-size: 16px; font-weight: 600; letter-spacing: -0.3px;"
        )
        self.lbl_subject.setWordWrap(True)
        self.lbl_subject.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
        info_panel_layout.addWidget(self.lbl_subject)

        self.meta_form = QFormLayout()
        self.meta_form.setContentsMargins(0, 0, 0, 0)
        self.meta_form.setHorizontalSpacing(16)
        self.meta_form.setVerticalSpacing(4)
        self.meta_form.setLabelAlignment(Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignTop)

        self.lbl_from = self._create_meta_value_label()
        self.lbl_to = self._create_meta_value_label()
        self.lbl_cc = self._create_meta_value_label()
        self.lbl_bcc = self._create_meta_value_label()
        self.lbl_date = self._create_meta_value_label()
        self.lbl_file = self._create_meta_value_label()
        self.lbl_att_summary = self._create_meta_value_label()

        self._meta_rows = {
            "from": (self._create_meta_key_label("From:"), self.lbl_from),
            "to": (self._create_meta_key_label("To:"), self.lbl_to),
            "cc": (self._create_meta_key_label("CC:"), self.lbl_cc),
            "bcc": (self._create_meta_key_label("BCC:"), self.lbl_bcc),
            "date": (self._create_meta_key_label("Date:"), self.lbl_date),
            "file": (self._create_meta_key_label("File:"), self.lbl_file),
            "atts": (self._create_meta_key_label("Attachments:"), self.lbl_att_summary),
        }
        for key_lbl, val_lbl in self._meta_rows.values():
            self.meta_form.addRow(key_lbl, val_lbl)

        info_panel_layout.addLayout(self.meta_form)
        content_tab_layout.addWidget(self.info_panel)

        self.body_browser = QTextBrowser()
        self.body_browser.setOpenExternalLinks(True)
        content_tab_layout.addWidget(self.body_browser, stretch=1)

        self.tabs.addTab(
            content_tab,
            make_lucide_icon("mail", TEXT_PRIMARY, TEXT_SECONDARY, 16),
            "Content",
        )

        # Tab 2: Attachments
        att_widget = QWidget()
        att_layout = QVBoxLayout(att_widget)
        att_layout.setContentsMargins(16, 16, 16, 16)
        att_layout.setSpacing(12)

        att_card = QFrame()
        att_card.setObjectName("attCard")
        att_card_layout = QVBoxLayout(att_card)
        att_card_layout.setContentsMargins(0, 0, 0, 0)
        att_card_layout.setSpacing(0)

        self.att_tree = QTreeWidget()
        self.att_tree.setHeaderLabels(["FILE NAME", "SIZE"])
        self.att_tree.headerItem().setTextAlignment(1, Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
        self.att_tree.header().setStretchLastSection(False)
        self.att_tree.header().setSectionResizeMode(0, QHeaderView.ResizeMode.Stretch)
        self.att_tree.header().setSectionResizeMode(1, QHeaderView.ResizeMode.ResizeToContents)
        self.att_tree.setRootIsDecorated(False)
        att_card_layout.addWidget(self.att_tree)
        att_layout.addWidget(att_card)

        self.btn_save_sel = QPushButton("Save Selected Attachment")
        self.btn_save_sel.setObjectName("primaryBtn")
        self.btn_save_sel.setProperty("btnSize", "md")
        self.btn_save_sel.setIcon(make_lucide_icon("download", "white", TEXT_SECONDARY, 16))
        self.btn_save_sel.setIconSize(QSize(16, 16))
        self.btn_save_sel.setFixedHeight(36)
        self.btn_save_sel.setEnabled(False)
        att_layout.addWidget(self.btn_save_sel)

        self.tabs.addTab(
            att_widget,
            make_lucide_icon("paperclip", TEXT_PRIMARY, TEXT_SECONDARY, 16),
            "Attachments (0)",
        )

        # Welcome view
        self.welcome = QWidget()
        welcome_layout = QVBoxLayout(self.welcome)
        welcome_layout.setAlignment(Qt.AlignmentFlag.AlignCenter)
        welcome_layout.setSpacing(12)

        w_badge = QLabel()
        w_badge.setFixedSize(64, 64)
        w_badge.setAlignment(Qt.AlignmentFlag.AlignCenter)
        w_badge.setStyleSheet(
            f"background-color: {DARK_BG}; border: 1px solid {BORDER_SUBTLE}; border-radius: 16px;"
        )
        w_badge.setPixmap(make_lucide_icon("mail", ACCENT, TEXT_SECONDARY, 28).pixmap(28, 28))

        w_title = QLabel("No message selected")
        w_title.setStyleSheet(
            f"color: {TEXT_PRIMARY}; font-size: 16px; font-weight: 600; letter-spacing: -0.3px;"
        )
        w_title.setAlignment(Qt.AlignmentFlag.AlignCenter)

        w_text = QLabel(
            "Click '+ Files' or drag and drop .msg files here.\n"
            "Opened messages are automatically cached for offline access."
        )
        w_text.setStyleSheet(f"color: {TEXT_SECONDARY}; font-size: 13px;")
        w_text.setAlignment(Qt.AlignmentFlag.AlignCenter)

        welcome_layout.addWidget(w_badge, alignment=Qt.AlignmentFlag.AlignCenter)
        welcome_layout.addWidget(w_title)
        welcome_layout.addWidget(w_text)
        content_layout.addWidget(self.welcome)

        self.tabs.hide()
        root.addWidget(content)

        self.status = QStatusBar()
        self.setStatusBar(self.status)
        self.status.showMessage("Ready — Drag & drop .msg files or click '+ Files'")

    @staticmethod
    def _create_meta_key_label(text: str) -> QLabel:
        lbl = QLabel(text)
        lbl.setStyleSheet(f"color: {TEXT_SECONDARY}; font-size: 12px; font-weight: 600;")
        return lbl

    @staticmethod
    def _create_meta_value_label() -> QLabel:
        lbl = QLabel("")
        lbl.setStyleSheet(f"color: {TEXT_PRIMARY}; font-size: 12px;")
        lbl.setWordWrap(True)
        lbl.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
        return lbl

    def _set_meta_row(self, key: str, value: str, always_show: bool = False):
        key_lbl, val_lbl = self._meta_rows[key]
        visible = bool(value) or always_show
        val_lbl.setText(value or "—")
        key_lbl.setVisible(visible)
        val_lbl.setVisible(visible)

    def _connect_signals(self):
        self.btn_add_files.clicked.connect(self._add_files)
        self.btn_add_folder.clicked.connect(self._add_folder)
        self.btn_clear.clicked.connect(self._clear_all)
        self.msg_list.currentItemChanged.connect(self._on_select)
        self.msg_list.files_dropped.connect(self._load_paths)
        self.msg_list.customContextMenuRequested.connect(self._show_list_context_menu)
        self.search_box.textChanged.connect(self._filter_list)
        self.btn_save_msg.clicked.connect(self._save_msg_current)
        self.btn_eml.clicked.connect(self._export_eml_current)
        self.btn_save_atts.clicked.connect(lambda: self._save_attachments(self.current))
        self.btn_eml_all.clicked.connect(self._export_eml_all)
        self.btn_open_cache.clicked.connect(self._open_cache_folder)
        self.btn_save_sel.clicked.connect(self._save_selected_att)
        self.att_tree.itemDoubleClicked.connect(lambda *_: self._save_selected_att())
        self.att_tree.itemSelectionChanged.connect(
            lambda: self.btn_save_sel.setEnabled(bool(self.att_tree.selectedItems()))
        )

    def _load_initial_state(self):
        cached_entries = self.cache.list_entries()
        if cached_entries:
            self._start_loader(cached_entries, from_cache=True)
        elif self._pending_files:
            files = self._pending_files
            self._pending_files = []
            self._load_paths(files)

    def _add_files(self):
        paths, _ = QFileDialog.getOpenFileNames(
            self, "Select MSG Files", "", "Outlook MSG (*.msg);;All Files (*)"
        )
        if paths:
            self._load_paths(paths)

    def _add_folder(self):
        folder = QFileDialog.getExistingDirectory(self, "Select Folder")
        if folder:
            paths = [str(p) for p in Path(folder).rglob("*.msg")]
            if paths:
                self._load_paths(paths)
            else:
                self.status.showMessage("No .msg files found in the selected folder.")

    def _load_paths(self, paths: list[str]):
        existing_paths = {os.path.abspath(m["filepath"]) for m in self.messages}
        seen_batch: set[str] = set()
        new_paths = []
        first_existing_idx = None

        for path in paths:
            if not os.path.exists(path):
                continue
            abs_path = os.path.abspath(path)
            if abs_path in existing_paths:
                first_existing_idx = next(
                    (i for i, m in enumerate(self.messages) if os.path.abspath(m["filepath"]) == abs_path),
                    first_existing_idx,
                )
                continue
            if abs_path in seen_batch:
                continue
            seen_batch.add(abs_path)
            new_paths.append(abs_path)

        if not new_paths:
            if first_existing_idx is not None:
                self._select_message_by_index(first_existing_idx)
                self.status.showMessage("Selected file is already loaded from cache.")
            return

        self._start_loader(new_paths, from_cache=False)

    def _start_loader(self, items: list, from_cache: bool):
        if self._thread is not None and self._thread.isRunning():
            self._pending_batches.append((items, from_cache))
            self.status.showMessage(f"Queued {len(items)} file(s) for loading...")
            return

        self.progress_bar.setMaximum(len(items))
        self.progress_bar.setValue(0)
        self.progress_bar.show()
        self.btn_add_files.setEnabled(False)
        self.btn_add_folder.setEnabled(False)

        self._thread = LoadThread(items, self.cache, from_cache=from_cache)
        self._thread.loaded.connect(self._on_msg_loaded)
        self._thread.progress.connect(lambda c, _t: self.progress_bar.setValue(c))
        self._thread.finished_all.connect(self._on_load_done)
        self._thread.start()

    def _on_msg_loaded(self, data: dict):
        if data.get("hash") and any(m.get("hash") == data["hash"] for m in self.messages):
            return
        self.messages.append(data)
        item = QListWidgetItem()
        subject = data["subject"] or data["filename"]
        sender = data["sender"] or "Unknown sender"
        date = data["date"] or ""
        suffix = f"  ·  {date}" if date else ""
        item.setText(f"{subject}\n{sender}{suffix}")
        item.setData(Qt.ItemDataRole.UserRole, len(self.messages) - 1)
        if data["error"]:
            item.setForeground(QColor(DANGER))
        self.msg_list.addItem(item)
        self._update_stats()

    def _on_load_done(self):
        if self._pending_batches:
            next_items, next_from_cache = self._pending_batches.pop(0)
            self._thread = None
            self._start_loader(next_items, from_cache=next_from_cache)
            return

        self.progress_bar.hide()
        self.btn_add_files.setEnabled(True)
        self.btn_add_folder.setEnabled(True)
        count = self.msg_list.count()
        self.btn_eml_all.setEnabled(count > 0)
        self.status.showMessage(f"Loaded {count} message{'s' if count != 1 else ''} (cached locally).")

        if self._pending_files:
            pending = self._pending_files
            self._pending_files = []
            self._load_paths(pending)
            return

        if count > 0 and self.msg_list.currentRow() < 0:
            self.msg_list.setCurrentRow(count - 1)

    def closeEvent(self, event):
        if self._thread is not None and self._thread.isRunning():
            self._thread.requestInterruption()
            self._thread.wait(3000)
        super().closeEvent(event)

    def _select_message_by_index(self, msg_index: int):
        for row in range(self.msg_list.count()):
            item = self.msg_list.item(row)
            if item.data(Qt.ItemDataRole.UserRole) == msg_index:
                self.msg_list.setCurrentRow(row)
                break

    def _show_list_context_menu(self, pos):
        item = self.msg_list.itemAt(pos)
        if not item:
            return
        self.msg_list.setCurrentItem(item)
        menu = QMenu(self)

        act_save_msg = QAction("Save Copy as .MSG...", self)
        act_export_eml = QAction("Export as .EML...", self)
        act_remove = QAction("Remove from Cache", self)

        act_save_msg.triggered.connect(self._save_msg_current)
        act_export_eml.triggered.connect(self._export_eml_current)
        act_remove.triggered.connect(lambda: self._remove_item(item))

        menu.addAction(act_save_msg)
        menu.addAction(act_export_eml)
        menu.addSeparator()
        menu.addAction(act_remove)
        menu.exec(self.msg_list.mapToGlobal(pos))

    def _remove_item(self, item: QListWidgetItem):
        idx = item.data(Qt.ItemDataRole.UserRole)
        msg = self.messages[idx]
        if msg.get("hash"):
            self.cache.remove(msg["hash"])

        del self.messages[idx]
        self.msg_list.takeItem(self.msg_list.row(item))

        # Re-index remaining list items
        for row in range(self.msg_list.count()):
            list_item = self.msg_list.item(row)
            old_idx = list_item.data(Qt.ItemDataRole.UserRole)
            if old_idx > idx:
                list_item.setData(Qt.ItemDataRole.UserRole, old_idx - 1)

        if not self.messages:
            self.current = None
            self._show_welcome()
        self._update_stats()
        self.status.showMessage(f"Removed '{msg['filename']}' from cache.")

    def _clear_all(self):
        if not self.messages:
            return
        reply = QMessageBox.question(
            self,
            "Clear Cache",
            "Remove all messages from the list and delete their cached copies?",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
        )
        if reply == QMessageBox.StandardButton.Yes:
            self.cache.clear()
            self.messages.clear()
            self.msg_list.clear()
            self.current = None
            self._show_welcome()
            self._update_stats()
            self.status.showMessage("All messages and cached copies cleared.")

    def _open_cache_folder(self):
        cache_dir = str(self.cache.files_dir)
        try:
            if sys.platform == "win32":
                os.startfile(cache_dir)
            else:
                QMessageBox.information(self, "Cache Location", cache_dir)
        except Exception as exc:
            QMessageBox.warning(self, "Cache Folder", f"{cache_dir}\n\n{exc}")

    def _update_stats(self):
        n = len(self.messages)
        atts = sum(len(m["attachments"]) for m in self.messages)
        self.stat_lbl.setText(f"{n} message{'s' if n != 1 else ''}  ·  {atts} attachment{'s' if atts != 1 else ''}" if n else "No messages")
        self.btn_eml_all.setEnabled(n > 0)

    def _filter_list(self, query: str):
        query = query.lower()
        for i in range(self.msg_list.count()):
            item = self.msg_list.item(i)
            idx = item.data(Qt.ItemDataRole.UserRole)
            msg = self.messages[idx]
            match = (
                query in (msg["subject"] or "").lower()
                or query in (msg["sender"] or "").lower()
                or query in (msg["to"] or "").lower()
                or query in (msg["body_plain"] or "").lower()
                or query in (msg["filename"] or "").lower()
            )
            item.setHidden(not match)

    def _on_select(self, current, _previous):
        if not current:
            return
        idx = current.data(Qt.ItemDataRole.UserRole)
        self.current = self.messages[idx]
        self._display(self.current)

    def _display(self, msg: dict):
        self.welcome.hide()
        self.tabs.show()

        atts = msg["attachments"]
        total_att_size = sum(a["size"] for a in atts)
        original_exists = os.path.exists(msg["filepath"])
        file_info = (
            f"{msg['filepath']}  (Cached)"
            if original_exists
            else f"{msg['filename']}  (Loaded from cache — original file removed)"
        )
        att_summary = f"{len(atts)} file{'s' if len(atts) != 1 else ''} ({format_size(total_att_size)})" if atts else "None"

        self.lbl_subject.setText(msg["subject"] or "(No Subject)")
        self._set_meta_row("from", msg["sender"], always_show=True)
        self._set_meta_row("to", msg["to"], always_show=True)
        self._set_meta_row("cc", msg["cc"], always_show=False)
        self._set_meta_row("bcc", msg["bcc"], always_show=False)
        self._set_meta_row("date", msg["date"], always_show=True)
        self._set_meta_row("file", file_info, always_show=True)
        self._set_meta_row("atts", att_summary, always_show=True)

        can_save_msg = os.path.exists(msg.get("cached_path", ""))
        self.btn_save_msg.setEnabled(can_save_msg)
        self.btn_eml.setEnabled(True)
        self.btn_eml_all.setEnabled(bool(self.messages))
        self.btn_save_atts.setEnabled(bool(atts))

        if msg["error"]:
            escaped_err = html_lib.escape(msg["error"])
            self.body_browser.setHtml(
                f"<div style='color:{DANGER}; font-family:monospace; padding:12px;'>"
                f"<b>Failed to open file:</b><br>{escaped_err}</div>"
            )
        elif msg["body_html"]:
            self.body_browser.setHtml(adapt_html_for_dark_mode(msg["body_html"]))
        else:
            plain_escaped = html_lib.escape(msg["body_plain"] or "(No content)")
            self.body_browser.setHtml(
                f"<pre style='color:{TEXT_PRIMARY}; font-family:\"Segoe UI\",sans-serif; "
                f"font-size:13px; white-space:pre-wrap; margin:0;'>{plain_escaped}</pre>"
            )

        self.att_tree.clear()
        self.tabs.setTabText(1, f"Attachments ({len(atts)})")
        for att_idx, att in enumerate(atts):
            tree_item = QTreeWidgetItem([att["name"], format_size(att["size"])])
            tree_item.setTextAlignment(1, Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
            tree_item.setData(0, Qt.ItemDataRole.UserRole, att_idx)
            self.att_tree.addTopLevelItem(tree_item)

        self.info_lbl.setText(f"{len(atts)} attachment{'s' if len(atts) != 1 else ''}" if atts else "")
        self.status.showMessage(f"Viewing: {msg['filename']}")

    def _show_welcome(self):
        self.tabs.hide()
        self.welcome.show()
        self.info_lbl.setText("")
        for btn in (self.btn_save_msg, self.btn_eml, self.btn_save_atts, self.btn_eml_all):
            btn.setEnabled(False)

    def _save_msg_current(self):
        if not self.current:
            return
        cached_path = self.current.get("cached_path", "")
        if not os.path.exists(cached_path):
            QMessageBox.warning(self, "Not Found", "Cached .msg file could not be found.")
            return
        path, _ = QFileDialog.getSaveFileName(
            self, "Save MSG File", self.current["filename"], "Outlook MSG (*.msg)"
        )
        if path:
            try:
                shutil.copy2(cached_path, path)
                self.status.showMessage(f"Saved MSG copy: {path}")
            except Exception as exc:
                QMessageBox.critical(self, "Error", str(exc))

    def _export_eml_current(self):
        if not self.current:
            return
        default_name = os.path.splitext(self.current["filename"])[0] + ".eml"
        path, _ = QFileDialog.getSaveFileName(self, "Export as EML", default_name, "EML (*.eml)")
        if path:
            try:
                with open(path, "w", encoding="utf-8") as f:
                    f.write(msg_to_eml(self.current))
                self.status.showMessage(f"Exported: {path}")
            except Exception as exc:
                QMessageBox.critical(self, "Error", str(exc))

    def _export_eml_all(self):
        folder = QFileDialog.getExistingDirectory(self, "Select Destination Folder for EML Files")
        if not folder:
            return
        success = 0
        failed = 0
        for msg in self.messages:
            try:
                safe_name = re.sub(r'[<>:"/\\|?*]', "_", msg["filename"])
                out = os.path.join(folder, os.path.splitext(safe_name)[0] + ".eml")
                if os.path.exists(out):
                    base, ext = os.path.splitext(out)
                    out = f"{base}_{success}{ext}"
                with open(out, "w", encoding="utf-8") as f:
                    f.write(msg_to_eml(msg))
                success += 1
            except Exception as exc:
                failed += 1
                logger.warning("Failed to export %s to EML: %s", msg.get("filename"), exc)
        summary = f"Converted {success} of {len(self.messages)} file(s) to EML."
        if failed:
            summary += f" ({failed} failed — see logs for details.)"
        QMessageBox.information(self, "Export Complete", summary)
        self.status.showMessage(f"Batch export finished: {folder}")

    def _save_attachments(self, msg: dict | None):
        if not msg or not msg["attachments"]:
            return
        folder = QFileDialog.getExistingDirectory(self, "Select Folder to Save Attachments")
        if not folder:
            return
        saved = 0
        failed = 0
        for att in msg["attachments"]:
            try:
                safe_name = re.sub(r'[<>:"/\\|?*]', "_", att["name"])
                out = os.path.join(folder, safe_name)
                with open(out, "wb") as f:
                    f.write(att["data"])
                saved += 1
            except Exception as exc:
                failed += 1
                logger.warning("Failed to save attachment %s: %s", att.get("name"), exc)
        if failed:
            self.status.showMessage(f"Saved {saved} attachment(s) to {folder} ({failed} failed).")
        else:
            self.status.showMessage(f"Saved {saved} attachment(s) to {folder}")

    def _save_selected_att(self):
        if not self.current:
            return
        selected = self.att_tree.selectedItems()
        if not selected:
            return
        att_idx = selected[0].data(0, Qt.ItemDataRole.UserRole)
        atts = self.current["attachments"]
        if att_idx is None or not (0 <= att_idx < len(atts)):
            return
        att = atts[att_idx]
        path, _ = QFileDialog.getSaveFileName(self, "Save Attachment", att["name"])
        if path:
            try:
                with open(path, "wb") as f:
                    f.write(att["data"])
                self.status.showMessage(f"Saved attachment: {path}")
            except Exception as exc:
                QMessageBox.critical(self, "Error", str(exc))


def main():
    app = QApplication(sys.argv)
    app.setApplicationName("MSG Viewer")
    app.setStyleSheet(STYLESHEET)

    cli_files = [a for a in sys.argv[1:] if a.lower().endswith(".msg") and os.path.exists(a)]
    window = MSGViewer(initial_files=cli_files)
    window.show()
    sys.exit(app.exec())


if __name__ == "__main__":
    main()
