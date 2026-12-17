"""PDF彙編器主視窗應用程式。"""

from __future__ import annotations

import os
from typing import Dict, List, Optional

from PySide6.QtCore import QSize, Qt, QUrl
from PySide6.QtGui import QAction, QColor, QDesktopServices, QIcon, QImage, QPainter, QPixmap, QTransform
from PySide6.QtWidgets import (
    QApplication,
    QCheckBox,
    QComboBox,
    QFileDialog,
    QFrame,
    QGridLayout,
    QGroupBox,
    QHBoxLayout,
    QInputDialog,
    QLabel,
    QLineEdit,
    QListWidgetItem,
    QMainWindow,
    QMenu,
    QMessageBox,
    QProgressBar,
    QPushButton,
    QScrollArea,
    QSlider,
    QSpinBox,
    QSplitter,
    QVBoxLayout,
    QWidget,
)

from .icons import fa_icon
from .models import (
    A4_SIZE,
    BLANK_DOC_ID,
    DocumentRegistry,
    ExportOptions,
    HistoryManager,
    OverlaySettings,
    PageItemData,
    ThumbnailCache,
)
from .overlay import (
    OVERLAY_COLORS,
    OVERLAY_ORIENTATIONS,
    OVERLAY_POSITIONS,
    get_available_fonts,
)
from .styles import LIGHT_THEME_QSS
from .widgets import (
    ModernStepper,
    PDFPageList,
    PagePreviewDialog,
    apply_item_data,
    extract_item_data,
)
from .workers import LoadFilesWorker, SaveWorker, render_page_thumbnail_bytes


def _create_blank_thumbnail() -> QImage:
    """建立一張帶細邊框與標示的 A4 空白頁基礎縮圖。"""
    img = QImage(180, 255, QImage.Format_RGB32)
    img.fill(QColor("#ffffff"))
    painter = QPainter(img)
    painter.setPen(QColor("#cbd5e1"))
    painter.drawRect(0, 0, 179, 254)
    painter.setPen(QColor("#94a3b8"))
    painter.drawText(img.rect(), Qt.AlignCenter, "空白頁\n(A4)")
    painter.end()
    return img


class PDFEditor(QMainWindow):
    """PDF彙編器主視窗。"""

    def __init__(self) -> None:
        super().__init__()
        self.setWindowTitle("PDF彙編器")
        self.resize(1360, 860)
        self.setMinimumSize(1020, 680)

        # 核心狀態管理
        self.registry = DocumentRegistry()
        self.thumbnail_cache = ThumbnailCache(max_items=800)
        self.history = HistoryManager(max_stack=50)
        self._blank_thumb = _create_blank_thumbnail()

        # 背景工作執行緒追蹤（避免被 GC 提早回收造成崩潰）
        self._load_workers: List[LoadFilesWorker] = []
        self._save_worker: Optional[SaveWorker] = None

        # 記錄目前作用中的清單，根治按鈕點擊搶走焦點導致的操作錯亂
        self.active_list: Optional[PDFPageList] = None

        self.setup_ui()
        self.setup_shortcuts()
        self.setStyleSheet(LIGHT_THEME_QSS)
        self.active_list = self.main_list
        self._update_counters_and_buttons()

    # =========================================================================
    # UI 建置
    # =========================================================================

    def setup_ui(self) -> None:
        central_widget = QWidget()
        central_widget.setObjectName("MainCentral")
        self.setCentralWidget(central_widget)

        root_vbox = QVBoxLayout(central_widget)
        root_vbox.setContentsMargins(0, 0, 0, 0)
        root_vbox.setSpacing(0)

        # 主體橫向配置（左側工具箱 + 右側工作區）
        body_hbox = QHBoxLayout()
        body_hbox.setContentsMargins(0, 0, 0, 0)
        body_hbox.setSpacing(0)

        sidebar = self._create_sidebar()
        body_hbox.addWidget(sidebar)

        right_panel = QWidget()
        right_panel.setObjectName("RightPanel")
        right_layout = QVBoxLayout(right_panel)
        right_layout.setContentsMargins(14, 12, 14, 10)
        right_layout.setSpacing(10)

        # 頂部總覽與縮圖縮放列
        top_strip = QFrame()
        top_strip.setObjectName("ToolbarStrip")
        top_hbox = QHBoxLayout(top_strip)
        top_hbox.setContentsMargins(12, 7, 12, 7)

        lbl_tip = QLabel("雙擊頁面或按 Space 開啟高畫質預覽；拖曳 PDF 或圖片至下方即可匯入")
        lbl_tip.setObjectName("StatusLabel")
        top_hbox.addWidget(lbl_tip, 1)

        top_hbox.addWidget(QLabel("縮圖大小"))
        self.zoom_slider = QSlider(Qt.Horizontal)
        self.zoom_slider.setRange(85, 240)
        self.zoom_slider.setValue(130)
        self.zoom_slider.setFixedWidth(130)
        self.zoom_slider.valueChanged.connect(self._on_zoom_changed)
        top_hbox.addWidget(self.zoom_slider)

        self.lbl_zoom_val = QLabel("130 px")
        self.lbl_zoom_val.setFixedWidth(48)
        top_hbox.addWidget(self.lbl_zoom_val)

        right_layout.addWidget(top_strip)

        # 上下分割器：主要頁面 + 預備區
        self.splitter = QSplitter(Qt.Vertical)
        self.main_area_widget = self._create_main_area()
        self.splitter.addWidget(self.main_area_widget)

        self.staging_area_widget = self._create_staging_area()
        self.splitter.addWidget(self.staging_area_widget)

        self.splitter.setStretchFactor(0, 3)
        self.splitter.setStretchFactor(1, 2)
        right_layout.addWidget(self.splitter, 1)

        # 進度條與狀態列
        bottom_hbox = QHBoxLayout()
        self.status_label = QLabel("就緒")
        self.status_label.setObjectName("StatusLabel")
        bottom_hbox.addWidget(self.status_label, 1)

        self.progress_bar = QProgressBar()
        self.progress_bar.setVisible(False)
        self.progress_bar.setFixedWidth(240)
        bottom_hbox.addWidget(self.progress_bar)

        self.btn_cancel_task = QPushButton("取消")
        self.btn_cancel_task.setObjectName("MiniBtn")
        self.btn_cancel_task.setVisible(False)
        self.btn_cancel_task.clicked.connect(self._cancel_background_tasks)
        bottom_hbox.addWidget(self.btn_cancel_task)

        right_layout.addLayout(bottom_hbox)
        body_hbox.addWidget(right_panel, 1)
        root_vbox.addLayout(body_hbox, 1)

        # 全視窗底部置中頁尾列（低調 FB 粉絲專頁 + 版權文字）
        footer = QFrame()
        footer.setObjectName("FooterBar")
        footer_vbox = QVBoxLayout(footer)
        footer_vbox.setContentsMargins(10, 4, 10, 5)
        footer_vbox.setSpacing(1)

        fb_url = "https://www.facebook.com/happyliyuchilltiger/"
        icon_fb_normal = fa_icon("facebook", "#94a3b8", 13)
        icon_fb_hover = fa_icon("facebook", "#475569", 13)
        btn_fb = QPushButton(icon_fb_normal, " 快樂鯉魚秋老虎")
        btn_fb.setObjectName("SocialLinkBtn")
        btn_fb.setIconSize(QSize(13, 13))
        btn_fb.setCursor(Qt.PointingHandCursor)
        btn_fb.setToolTip(f"前往 Facebook 粉絲專頁：{fb_url}")
        btn_fb.enterEvent = lambda e: (btn_fb.setIcon(icon_fb_hover), QPushButton.enterEvent(btn_fb, e))
        btn_fb.leaveEvent = lambda e: (btn_fb.setIcon(icon_fb_normal), QPushButton.leaveEvent(btn_fb, e))
        btn_fb.clicked.connect(lambda: QDesktopServices.openUrl(QUrl(fb_url)))

        fb_row = QHBoxLayout()
        fb_row.setContentsMargins(0, 0, 0, 0)
        fb_row.addStretch()
        fb_row.addWidget(btn_fb)
        fb_row.addStretch()
        footer_vbox.addLayout(fb_row)

        lbl_copy = QLabel("Copyright © Liyuchiutiger Gongminshen")
        lbl_copy.setObjectName("CopyrightLabel")
        lbl_copy.setAlignment(Qt.AlignCenter)
        footer_vbox.addWidget(lbl_copy)
        root_vbox.addWidget(footer)

    def _create_main_area(self) -> QWidget:
        widget = QWidget()
        vbox = QVBoxLayout(widget)
        vbox.setContentsMargins(0, 0, 0, 4)
        vbox.setSpacing(6)

        header = QHBoxLayout()
        header.setSpacing(6)
        lbl = QLabel("主要頁面（最終輸出順序）")
        lbl.setObjectName("SectionHeader")
        header.addWidget(lbl)

        self.lbl_main_count = QLabel("0 頁")
        self.lbl_main_count.setObjectName("BadgeLabel")
        header.addWidget(self.lbl_main_count)
        header.addStretch()

        btn_blank = QPushButton(fa_icon("file-plus", "#334155", 13), " 插入空白頁")
        btn_blank.setObjectName("MiniBtn")
        btn_blank.setIconSize(QSize(13, 13))
        btn_blank.setToolTip("在選取位置後方或末端插入一張 A4 空白頁")
        btn_blank.clicked.connect(self.insert_blank_page)
        header.addWidget(btn_blank)

        btn_reverse = QPushButton(fa_icon("arrows-swap", "#334155", 13), " 反轉頁序")
        btn_reverse.setObjectName("MiniBtn")
        btn_reverse.setIconSize(QSize(13, 13))
        btn_reverse.setToolTip("將主要頁面的所有頁面順序完全反轉")
        btn_reverse.clicked.connect(self.reverse_main_pages)
        header.addWidget(btn_reverse)

        btn_interleave = QPushButton(fa_icon("layer-group", "#334155", 13), " 交錯合併")
        btn_interleave.setObjectName("MiniBtn")
        btn_interleave.setIconSize(QSize(13, 13))
        btn_interleave.setToolTip("將前半部與後半部頁面交錯排列（適合雙面掃描的奇偶頁合併）")
        btn_interleave.clicked.connect(self.interleave_main_pages)
        header.addWidget(btn_interleave)

        btn_batch_rename = QPushButton(fa_icon("pen", "#334155", 13), " 批次命名")
        btn_batch_rename.setObjectName("MiniBtn")
        btn_batch_rename.setIconSize(QSize(13, 13))
        btn_batch_rename.setToolTip("使用樣板批次重新命名選取的頁面（若未選取則套用至全部主要頁面）")
        btn_batch_rename.clicked.connect(self.batch_rename_pages)
        header.addWidget(btn_batch_rename)

        btn_clear_main = QPushButton("清空")
        btn_clear_main.setObjectName("MiniBtn")
        btn_clear_main.clicked.connect(self.clear_main_list)
        header.addWidget(btn_clear_main)

        vbox.addLayout(header)

        self.main_list = PDFPageList(list_role="main")
        self.main_list.aboutToChange.connect(self.capture_state)
        self.main_list.itemsChanged.connect(self._on_main_items_changed)
        self.main_list.filesDropped.connect(self.load_files_to_staging)
        self.main_list.customContextMenuRequested.connect(self.show_context_menu)
        self.main_list.previewRequested.connect(lambda item: self.open_preview_dialog(self.main_list, item))
        self.main_list.itemSelectionChanged.connect(lambda: self._on_list_selection_changed(self.main_list))
        vbox.addWidget(self.main_list)

        return widget

    def _create_staging_area(self) -> QWidget:
        widget = QWidget()
        vbox = QVBoxLayout(widget)
        vbox.setContentsMargins(0, 4, 0, 0)
        vbox.setSpacing(6)

        header = QHBoxLayout()
        header.setSpacing(6)
        lbl = QLabel("預備區（匯入素材區）")
        lbl.setObjectName("SectionHeader")
        header.addWidget(lbl)

        self.lbl_staging_count = QLabel("0 頁")
        self.lbl_staging_count.setObjectName("BadgeLabel")
        header.addWidget(self.lbl_staging_count)
        header.addStretch()

        self.txt_staging_filter = QLineEdit()
        self.txt_staging_filter.setPlaceholderText("篩選檔名或頁名...")
        self.txt_staging_filter.setFixedWidth(160)
        self.txt_staging_filter.setClearButtonEnabled(True)
        self.txt_staging_filter.textChanged.connect(self._filter_staging_list)
        header.addWidget(self.txt_staging_filter)

        btn_add_sel = QPushButton(fa_icon("arrow-up", "#334155", 13), " 加入選取")
        btn_add_sel.setObjectName("MiniBtn")
        btn_add_sel.setIconSize(QSize(13, 13))
        btn_add_sel.clicked.connect(self.add_selected_staging_to_main)
        header.addWidget(btn_add_sel)

        btn_add_all = QPushButton(fa_icon("angles-up", "#334155", 13), " 全部加入")
        btn_add_all.setObjectName("MiniBtn")
        btn_add_all.setIconSize(QSize(13, 13))
        btn_add_all.clicked.connect(self.add_all_staging_to_main)
        header.addWidget(btn_add_all)

        btn_clear_staging = QPushButton("清空預備區")
        btn_clear_staging.setObjectName("MiniBtn")
        btn_clear_staging.clicked.connect(self.clear_staging_list)
        header.addWidget(btn_clear_staging)

        vbox.addLayout(header)

        self.staging_list = PDFPageList(list_role="staging")
        self.staging_list.filesDropped.connect(self.load_files_to_staging)
        self.staging_list.customContextMenuRequested.connect(self.show_context_menu)
        self.staging_list.previewRequested.connect(lambda item: self.open_preview_dialog(self.staging_list, item))
        self.staging_list.itemSelectionChanged.connect(lambda: self._on_list_selection_changed(self.staging_list))
        vbox.addWidget(self.staging_list)

        return widget

    def _create_sidebar(self) -> QFrame:
        sidebar_frame = QFrame()
        sidebar_frame.setObjectName("SidebarFrame")
        sidebar_frame.setFixedWidth(382)

        outer_layout = QVBoxLayout(sidebar_frame)
        outer_layout.setContentsMargins(0, 0, 0, 0)

        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)

        content = QWidget()
        content.setObjectName("SidebarContent")
        layout = QVBoxLayout(content)
        layout.setContentsMargins(14, 12, 14, 12)
        layout.setSpacing(8)

        lbl_title = QLabel("PDF彙編器")
        lbl_title.setObjectName("AppTitle")
        layout.addWidget(lbl_title)

        # --- 檔案群組：兩顆主要動作並排同一列，省空間又俐落 ---
        grp_file = QGroupBox("檔案")
        hbox_file = QHBoxLayout(grp_file)
        hbox_file.setSpacing(8)

        btn_add = QPushButton(fa_icon("folder-open", "#ffffff", 14), " 加入檔案")
        btn_add.setObjectName("PrimaryBtn")
        btn_add.setIconSize(QSize(14, 14))
        btn_add.setMinimumWidth(0)
        btn_add.clicked.connect(self.open_files_dialog)
        hbox_file.addWidget(btn_add)

        self.btn_save = QPushButton(fa_icon("floppy-disk", "#ffffff", 14), " 儲存 PDF")
        self.btn_save.setObjectName("SuccessBtn")
        self.btn_save.setIconSize(QSize(14, 14))
        self.btn_save.setMinimumWidth(0)
        self.btn_save.clicked.connect(self.save_pdf)
        hbox_file.addWidget(self.btn_save)
        layout.addWidget(grp_file)

        # --- 頁面編輯群組：高效率緊湊 3 列佈局（前後左右同一排） ---
        grp_edit = QGroupBox("頁面編輯")
        vbox_edit = QVBoxLayout(grp_edit)
        vbox_edit.setSpacing(6)

        # 第 1 列：左轉 / 右轉 / 前移 / 後移（4 顆同一排）
        row1 = QHBoxLayout()
        row1.setSpacing(5)

        btn_ccw = QPushButton(fa_icon("rotate-left", "#334155", 13), " 左轉")
        btn_ccw.setObjectName("CompactBtn")
        btn_ccw.setIconSize(QSize(13, 13))
        btn_ccw.setMinimumWidth(0)
        btn_ccw.setToolTip("向左旋轉 90°")
        btn_ccw.clicked.connect(lambda: self.rotate_pages(-90))

        btn_cw = QPushButton(fa_icon("rotate-right", "#334155", 13), " 右轉")
        btn_cw.setObjectName("CompactBtn")
        btn_cw.setIconSize(QSize(13, 13))
        btn_cw.setMinimumWidth(0)
        btn_cw.setToolTip("向右旋轉 90°")
        btn_cw.clicked.connect(lambda: self.rotate_pages(90))

        btn_left = QPushButton(fa_icon("arrow-left", "#334155", 13), " 前移")
        btn_left.setObjectName("CompactBtn")
        btn_left.setIconSize(QSize(13, 13))
        btn_left.setMinimumWidth(0)
        btn_left.setToolTip("將選取頁面往前移動一格")
        btn_left.clicked.connect(self.move_page_left)

        btn_right = QPushButton(fa_icon("arrow-right", "#334155", 13), " 後移")
        btn_right.setObjectName("CompactBtn")
        btn_right.setIconSize(QSize(13, 13))
        btn_right.setMinimumWidth(0)
        btn_right.setToolTip("將選取頁面往後移動一格")
        btn_right.clicked.connect(self.move_page_right)

        row1.addWidget(btn_ccw)
        row1.addWidget(btn_cw)
        row1.addWidget(btn_left)
        row1.addWidget(btn_right)
        vbox_edit.addLayout(row1)

        # 第 2 列：復原 / 重做 / 預覽 / 刪除（4 顆同一排）
        row2 = QHBoxLayout()
        row2.setSpacing(5)

        self.btn_undo = QPushButton(fa_icon("undo", "#334155", 13), " 復原")
        self.btn_undo.setObjectName("CompactBtn")
        self.btn_undo.setIconSize(QSize(13, 13))
        self.btn_undo.setMinimumWidth(0)
        self.btn_undo.setToolTip("復原 (Ctrl+Z)")
        self.btn_undo.clicked.connect(self.undo_operation)

        self.btn_redo = QPushButton(fa_icon("redo", "#334155", 13), " 重做")
        self.btn_redo.setObjectName("CompactBtn")
        self.btn_redo.setIconSize(QSize(13, 13))
        self.btn_redo.setMinimumWidth(0)
        self.btn_redo.setToolTip("重做 (Ctrl+Y)")
        self.btn_redo.clicked.connect(self.redo_operation)

        btn_preview = QPushButton(fa_icon("eye", "#334155", 13), " 預覽")
        btn_preview.setObjectName("CompactBtn")
        btn_preview.setIconSize(QSize(13, 13))
        btn_preview.setMinimumWidth(0)
        btn_preview.setToolTip("高畫質即時預覽 (Space)")
        btn_preview.clicked.connect(self.preview_selected_page)

        btn_del = QPushButton(fa_icon("trash", "#b91c1c", 13), " 刪除")
        btn_del.setObjectName("DangerBtn")
        btn_del.setIconSize(QSize(13, 13))
        btn_del.setMinimumWidth(0)
        btn_del.setToolTip("刪除選取頁面 (Delete)")
        btn_del.clicked.connect(self.delete_pages)

        row2.addWidget(self.btn_undo)
        row2.addWidget(self.btn_redo)
        row2.addWidget(btn_preview)
        row2.addWidget(btn_del)
        vbox_edit.addLayout(row2)

        # 第 3 列：複製 / 加入 與 重新命名（2 顆同一排）
        row3 = QHBoxLayout()
        row3.setSpacing(6)

        btn_dup = QPushButton(fa_icon("copy", "#334155", 13), " 複製 / 加入")
        btn_dup.setIconSize(QSize(13, 13))
        btn_dup.setMinimumWidth(0)
        btn_dup.setToolTip("複製主區頁面或將預備區頁面加入主區 (Ctrl+D)")
        btn_dup.clicked.connect(self.duplicate_pages_op)

        btn_rename = QPushButton(fa_icon("pen", "#334155", 13), " 重新命名")
        btn_rename.setIconSize(QSize(13, 13))
        btn_rename.setMinimumWidth(0)
        btn_rename.clicked.connect(lambda: self.rename_page_op(None))

        row3.addWidget(btn_dup)
        row3.addWidget(btn_rename)
        vbox_edit.addLayout(row3)
        layout.addWidget(grp_edit)

        # --- 頁碼與浮水印設定（緊湊網格排版） ---
        grp_overlay = QGroupBox("頁碼與浮水印")
        vbox_ov = QVBoxLayout(grp_overlay)
        vbox_ov.setSpacing(6)

        self.chk_overlay_enable = QCheckBox("啟用頁碼 / 浮水印文字")
        self.chk_overlay_enable.setChecked(False)
        vbox_ov.addWidget(self.chk_overlay_enable)

        self.txt_overlay = QLineEdit("{n} / {total}")
        self.txt_overlay.setPlaceholderText("例如：第 {n} 頁 / 共 {total} 頁")
        self.txt_overlay.setToolTip("可用變數：{n}=目前頁碼, {total}=總頁數, {name}=頁面名稱")
        vbox_ov.addWidget(self.txt_overlay)

        hbox_vars = QHBoxLayout()
        hbox_vars.setSpacing(5)
        self.btn_ins_n = QPushButton("插入頁碼")
        self.btn_ins_n.setObjectName("MiniBtn")
        self.btn_ins_n.setMinimumWidth(0)
        self.btn_ins_n.setToolTip("插入 {n}")
        self.btn_ins_n.clicked.connect(lambda: self.insert_overlay_text("{n}"))

        self.btn_ins_total = QPushButton("插入總頁")
        self.btn_ins_total.setObjectName("MiniBtn")
        self.btn_ins_total.setMinimumWidth(0)
        self.btn_ins_total.setToolTip("插入 {total}")
        self.btn_ins_total.clicked.connect(lambda: self.insert_overlay_text("{total}"))

        self.btn_ins_name = QPushButton("插入頁名")
        self.btn_ins_name.setObjectName("MiniBtn")
        self.btn_ins_name.setMinimumWidth(0)
        self.btn_ins_name.setToolTip("插入 {name}")
        self.btn_ins_name.clicked.connect(lambda: self.insert_overlay_text("{name}"))

        hbox_vars.addWidget(self.btn_ins_n)
        hbox_vars.addWidget(self.btn_ins_total)
        hbox_vars.addWidget(self.btn_ins_name)
        vbox_ov.addLayout(hbox_vars)

        grid_ov = QGridLayout()
        grid_ov.setHorizontalSpacing(6)
        grid_ov.setVerticalSpacing(5)

        grid_ov.addWidget(QLabel("位置"), 0, 0)
        self.combo_pos = QComboBox()
        self.combo_pos.setSizeAdjustPolicy(QComboBox.AdjustToMinimumContentsLengthWithIcon)
        self.combo_pos.setMinimumContentsLength(4)
        self.combo_pos.setMinimumWidth(0)
        self.combo_pos.addItems(OVERLAY_POSITIONS)
        grid_ov.addWidget(self.combo_pos, 0, 1)

        grid_ov.addWidget(QLabel("方向"), 0, 2)
        self.combo_orientation = QComboBox()
        self.combo_orientation.setSizeAdjustPolicy(QComboBox.AdjustToMinimumContentsLengthWithIcon)
        self.combo_orientation.setMinimumContentsLength(4)
        self.combo_orientation.setMinimumWidth(0)
        self.combo_orientation.addItems(OVERLAY_ORIENTATIONS)
        grid_ov.addWidget(self.combo_orientation, 0, 3)

        grid_ov.addWidget(QLabel("字體"), 1, 0)
        self.combo_font = QComboBox()
        self.combo_font.setSizeAdjustPolicy(QComboBox.AdjustToMinimumContentsLengthWithIcon)
        self.combo_font.setMinimumContentsLength(10)
        self.combo_font.setMinimumWidth(0)
        available_fonts = list(get_available_fonts().keys()) or ["預設中文字體"]
        self.combo_font.addItems(available_fonts)
        grid_ov.addWidget(self.combo_font, 1, 1, 1, 3)

        grid_ov.addWidget(QLabel("顏色"), 2, 0)
        self.combo_color = QComboBox()
        self.combo_color.setSizeAdjustPolicy(QComboBox.AdjustToMinimumContentsLengthWithIcon)
        self.combo_color.setMinimumContentsLength(5)
        self.combo_color.setMinimumWidth(0)
        self.combo_color.addItems(list(OVERLAY_COLORS.keys()))
        grid_ov.addWidget(self.combo_color, 2, 1)

        grid_ov.addWidget(QLabel("字級"), 2, 2)
        self.spin_size = ModernStepper()
        self.spin_size.setRange(6, 96)
        self.spin_size.setValue(12)
        self.spin_size.setSuffix(" pt")
        grid_ov.addWidget(self.spin_size, 2, 3)

        grid_ov.addWidget(QLabel("邊距"), 3, 0)
        self.spin_margin = ModernStepper()
        self.spin_margin.setRange(0, 120)
        self.spin_margin.setValue(20)
        self.spin_margin.setSuffix(" pt")
        grid_ov.addWidget(self.spin_margin, 3, 1)

        grid_ov.addWidget(QLabel("起始"), 3, 2)
        self.spin_start_num = ModernStepper()
        self.spin_start_num.setRange(1, 999)
        self.spin_start_num.setValue(1)
        grid_ov.addWidget(self.spin_start_num, 3, 3)

        grid_ov.setColumnStretch(1, 1)
        grid_ov.setColumnStretch(3, 1)
        vbox_ov.addLayout(grid_ov)

        hbox_op = QHBoxLayout()
        hbox_op.setSpacing(6)
        hbox_op.addWidget(QLabel("透明度"))
        self.slider_opacity = QSlider(Qt.Horizontal)
        self.slider_opacity.setRange(10, 100)
        self.slider_opacity.setValue(100)
        self.lbl_opacity = QLabel("100%")
        self.lbl_opacity.setAlignment(Qt.AlignRight | Qt.AlignVCenter)
        self.lbl_opacity.setFixedWidth(38)
        self.slider_opacity.valueChanged.connect(lambda v: self.lbl_opacity.setText(f"{v}%"))
        hbox_op.addWidget(self.slider_opacity, 1)
        hbox_op.addWidget(self.lbl_opacity)
        vbox_ov.addLayout(hbox_op)

        self._overlay_controls = [
            self.txt_overlay,
            self.btn_ins_n,
            self.btn_ins_total,
            self.btn_ins_name,
            self.combo_pos,
            self.combo_orientation,
            self.combo_font,
            self.combo_color,
            self.spin_size,
            self.spin_margin,
            self.spin_start_num,
            self.slider_opacity,
        ]
        self.chk_overlay_enable.toggled.connect(self._toggle_overlay_controls)
        self._toggle_overlay_controls(False)
        layout.addWidget(grp_overlay)

        # --- 進階輸出設定 ---
        grp_opt = QGroupBox("輸出設定")
        vbox_opt = QVBoxLayout(grp_opt)
        vbox_opt.setSpacing(5)

        self.chk_subset_compress = QCheckBox("字體子集化與最佳化壓縮")
        self.chk_subset_compress.setChecked(True)
        self.chk_subset_compress.setToolTip("自動裁剪未使用的中文字體字形並壓縮串流，大幅縮小檔案體積")
        vbox_opt.addWidget(self.chk_subset_compress)

        self.chk_bookmarks = QCheckBox("依頁面名稱自動建立書籤目錄")
        self.chk_bookmarks.setChecked(False)
        vbox_opt.addWidget(self.chk_bookmarks)

        self.txt_password = QLineEdit()
        self.txt_password.setEchoMode(QLineEdit.Password)
        self.txt_password.setPlaceholderText("選填：PDF 開啟密碼 (AES-256)")
        self.txt_password.setClearButtonEnabled(True)
        vbox_opt.addWidget(self.txt_password)
        layout.addWidget(grp_opt)

        layout.addStretch()

        scroll.setWidget(content)
        outer_layout.addWidget(scroll)
        return sidebar_frame

    def setup_shortcuts(self) -> None:
        """設定作用域隔離的快捷鍵，避免干擾文字輸入框的複製、刪除與復原。"""
        for lst in (self.main_list, self.staging_list):
            act_del = QAction("Delete", lst)
            act_del.setShortcut("Delete")
            act_del.setShortcutContext(Qt.WidgetShortcut)
            act_del.triggered.connect(self.delete_pages)
            lst.addAction(act_del)

            act_dup = QAction("Duplicate", lst)
            act_dup.setShortcut("Ctrl+D")
            act_dup.setShortcutContext(Qt.WidgetShortcut)
            act_dup.triggered.connect(self.duplicate_pages_op)
            lst.addAction(act_dup)

            act_space = QAction("Preview", lst)
            act_space.setShortcut("Space")
            act_space.setShortcutContext(Qt.WidgetShortcut)
            act_space.triggered.connect(self.preview_selected_page)
            lst.addAction(act_space)

        self.undo_action = QAction("Undo", self)
        self.undo_action.setShortcut("Ctrl+Z")
        self.undo_action.triggered.connect(self._shortcut_undo)
        self.addAction(self.undo_action)

        self.redo_action = QAction("Redo", self)
        self.redo_action.setShortcuts(["Ctrl+Y", "Ctrl+Shift+Z"])
        self.redo_action.triggered.connect(self._shortcut_redo)
        self.addAction(self.redo_action)

    def _shortcut_undo(self) -> None:
        focus = QApplication.focusWidget()
        if isinstance(focus, QLineEdit):
            focus.undo()
            return
        self.undo_operation()

    def _shortcut_redo(self) -> None:
        focus = QApplication.focusWidget()
        if isinstance(focus, QLineEdit):
            focus.redo()
            return
        self.redo_operation()

    # =========================================================================
    # 狀態同步與輔助函式
    # =========================================================================

    def _toggle_overlay_controls(self, enabled: bool) -> None:
        for w in self._overlay_controls:
            w.setEnabled(enabled)

    def _on_zoom_changed(self, value: int) -> None:
        self.lbl_zoom_val.setText(f"{value} px")
        self.main_list.set_zoom_width(value)
        self.staging_list.set_zoom_width(value)

    def _on_list_selection_changed(self, source_list: PDFPageList) -> None:
        if source_list.selectedItems():
            self.active_list = source_list
            other = self.staging_list if source_list is self.main_list else self.main_list
            if other.selectedItems():
                other.blockSignals(True)
                other.clearSelection()
                other.blockSignals(False)

    def _get_target_list(self) -> Optional[PDFPageList]:
        if self.active_list is not None and self.active_list.selectedItems():
            return self.active_list
        if self.main_list.selectedItems():
            return self.main_list
        if self.staging_list.selectedItems():
            return self.staging_list
        return self.active_list

    def _on_main_items_changed(self) -> None:
        for i in range(self.main_list.count()):
            item = self.main_list.item(i)
            if item.icon().isNull():
                self.update_item_thumbnail(item)
        self._update_counters_and_buttons()

    def _update_counters_and_buttons(self) -> None:
        self.lbl_main_count.setText(f"{self.main_list.count()} 頁")
        self.lbl_staging_count.setText(f"{self.staging_list.count()} 頁")
        self.btn_undo.setEnabled(self.history.can_undo())
        self.btn_redo.setEnabled(self.history.can_redo())

    def get_overlay_settings(self) -> OverlaySettings:
        return OverlaySettings(
            enabled=self.chk_overlay_enable.isChecked(),
            text=self.txt_overlay.text(),
            pos=self.combo_pos.currentText(),
            color=self.combo_color.currentText(),
            size=self.spin_size.value(),
            opacity=self.slider_opacity.value() / 100.0,
            margin=self.spin_margin.value(),
            start_number=self.spin_start_num.value(),
            font_name=self.combo_font.currentText(),
            orientation=self.combo_orientation.currentText(),
        )

    def insert_overlay_text(self, token: str) -> None:
        if not self.chk_overlay_enable.isChecked():
            return
        self.txt_overlay.insert(token)
        self.txt_overlay.setFocus()

    # =========================================================================
    # 非同步載入 PDF / 圖片
    # =========================================================================

    def open_files_dialog(self) -> None:
        paths, _ = QFileDialog.getOpenFileNames(
            self,
            "選擇 PDF 或圖片檔案",
            "",
            "支援的檔案 (*.pdf *.png *.jpg *.jpeg *.bmp *.webp *.tif *.tiff);;"
            "PDF 檔案 (*.pdf);;圖片檔案 (*.png *.jpg *.jpeg *.bmp *.webp *.tif *.tiff)",
        )
        if paths:
            self.load_files_to_staging(paths)

    def load_files_to_staging(self, paths: List[str]) -> None:
        if not paths:
            return
        self.status_label.setText(f"背景載入 {len(paths)} 個檔案中...")
        self.progress_bar.setVisible(True)
        self.progress_bar.setRange(0, len(paths))
        self.progress_bar.setValue(0)
        self.btn_cancel_task.setVisible(True)

        worker = LoadFilesWorker(paths, self.registry, batch_size=6)
        worker.batch_ready.connect(self._on_load_batch_ready)
        worker.progress.connect(self._on_load_progress)
        worker.error_occurred.connect(self._on_load_error)
        worker.all_finished.connect(lambda files, pages, w=worker: self._on_load_finished(w, files, pages))
        self._load_workers.append(worker)
        worker.start()

    def _on_load_batch_ready(self, batch: list) -> None:
        filter_text = self.txt_staging_filter.text().strip().lower()
        for doc_id, page_num, img_bytes, source_name in batch:
            img = QImage.fromData(img_bytes)
            self.thumbnail_cache.set_image(doc_id, page_num, img)

            short_name = os.path.splitext(source_name)[0]
            label = f"{short_name} - P{page_num + 1}" if len(short_name) <= 14 else f"P{page_num + 1}"
            data = PageItemData(
                doc_id=doc_id,
                page_num=page_num,
                rotation=0,
                text=label,
                source_name=source_name,
            )
            item = QListWidgetItem(QIcon(QPixmap.fromImage(img)), label)
            apply_item_data(item, data)
            item.setToolTip(f"來源：{source_name}\n頁次：第 {page_num + 1} 頁 | 旋轉：0°")
            self.staging_list.addItem(item)

            if filter_text:
                matched = filter_text in label.lower() or filter_text in source_name.lower()
                item.setHidden(not matched)

        self._update_counters_and_buttons()

    def _on_load_progress(self, current: int, total: int, msg: str) -> None:
        self.progress_bar.setRange(0, max(1, total))
        self.progress_bar.setValue(current)
        self.status_label.setText(msg)

    def _on_load_error(self, err_msg: str) -> None:
        self.status_label.setText(err_msg)
        QMessageBox.warning(self, "載入警告", err_msg)

    def _on_load_finished(self, worker: LoadFilesWorker, loaded_files: int, loaded_pages: int) -> None:
        if worker in self._load_workers:
            self._load_workers.remove(worker)
        worker.deleteLater()

        if not self._load_workers and self._save_worker is None:
            self.progress_bar.setVisible(False)
            self.btn_cancel_task.setVisible(False)

        self.status_label.setText(f"載入完成：共 {loaded_files} 個檔案、{loaded_pages} 頁已加入預備區")
        self._update_counters_and_buttons()

    def _cancel_background_tasks(self) -> None:
        for w in list(self._load_workers):
            w.cancel()
        if self._save_worker is not None:
            self._save_worker.cancel()
        self.status_label.setText("正在取消背景作業...")

    # =========================================================================
    # 縮圖更新與預覽
    # =========================================================================

    def update_item_thumbnail(self, item: QListWidgetItem) -> None:
        data = extract_item_data(item)

        if data.doc_id == BLANK_DOC_ID:
            base_img = self._blank_thumb
        else:
            base_img = self.thumbnail_cache.get_image(data.doc_id, data.page_num)
            if base_img is None:
                doc = self.registry.get_doc(data.doc_id)
                if doc is not None:
                    with self.registry.get_lock():
                        page = doc.load_page(data.page_num)
                        img_bytes = render_page_thumbnail_bytes(page)
                    base_img = QImage.fromData(img_bytes)
                    self.thumbnail_cache.set_image(data.doc_id, data.page_num, base_img)

        if base_img is not None:
            if data.rotation != 0:
                tr = QTransform()
                tr.rotate(data.rotation)
                final_img = base_img.transformed(tr, Qt.SmoothTransformation)
            else:
                final_img = base_img
            item.setIcon(QIcon(QPixmap.fromImage(final_img)))

        src_label = data.source_name or ("空白頁" if data.doc_id == BLANK_DOC_ID else f"Doc #{data.doc_id}")
        item.setToolTip(f"來源：{src_label}\n頁次：第 {data.page_num + 1} 頁 | 旋轉：{data.rotation}°")

    def preview_selected_page(self) -> None:
        target = self._get_target_list()
        if target is None:
            return
        selected = target.selectedItems()
        if not selected:
            if target.count() > 0:
                self.open_preview_dialog(target, target.item(0))
            return
        self.open_preview_dialog(target, selected[0])

    def open_preview_dialog(self, list_widget: PDFPageList, item: QListWidgetItem) -> None:
        row = list_widget.row(item)
        if row < 0:
            return
        dlg = PagePreviewDialog(
            list_widget=list_widget,
            current_row=row,
            registry=self.registry,
            overlay_provider=self.get_overlay_settings,
            on_rotate_callback=self._rotate_single_row_from_preview,
            parent=self,
        )
        dlg.exec()

    def _rotate_single_row_from_preview(self, list_widget: PDFPageList, row: int, angle: int) -> None:
        item = list_widget.item(row)
        if item is None:
            return
        if list_widget is self.main_list:
            self.capture_state()
        data = extract_item_data(item)
        data.rotation = (data.rotation + angle) % 360
        apply_item_data(item, data)
        self.update_item_thumbnail(item)
        self._update_counters_and_buttons()

    # =========================================================================
    # 歷史紀錄 (Undo / Redo)
    # =========================================================================

    def get_current_main_state(self) -> List[Dict]:
        return [extract_item_data(self.main_list.item(i)).to_dict() for i in range(self.main_list.count())]

    def capture_state(self) -> None:
        self.history.push_state(self.get_current_main_state())
        self._update_counters_and_buttons()

    def restore_main_state(self, state: List[Dict]) -> None:
        self.main_list.clear()
        for raw in state:
            data = PageItemData.from_dict(raw)
            item = QListWidgetItem()
            apply_item_data(item, data)
            self.main_list.addItem(item)
            self.update_item_thumbnail(item)
        self._update_counters_and_buttons()

    def undo_operation(self) -> None:
        if not self.history.can_undo():
            self.status_label.setText("沒有可復原的操作")
            return
        self.history.push_to_redo(self.get_current_main_state())
        prev_state = self.history.pop_undo()
        if prev_state is not None:
            self.restore_main_state(prev_state)
            self.status_label.setText("已復原上一步操作")

    def redo_operation(self) -> None:
        if not self.history.can_redo():
            self.status_label.setText("沒有可重做的操作")
            return
        self.history.push_to_undo_direct(self.get_current_main_state())
        next_state = self.history.pop_redo()
        if next_state is not None:
            self.restore_main_state(next_state)
            self.status_label.setText("已重做操作")

    # =========================================================================
    # 頁面操作（旋轉、移動、刪除、複製、命名、空白頁、反轉、交錯合併）
    # =========================================================================

    def rotate_pages(self, angle: int) -> None:
        target = self._get_target_list()
        if target is None:
            return
        items = target.selectedItems()
        if not items:
            return

        if target is self.main_list:
            self.capture_state()

        for item in items:
            data = extract_item_data(item)
            data.rotation = (data.rotation + angle) % 360
            apply_item_data(item, data)
            self.update_item_thumbnail(item)

        self.status_label.setText(f"已旋轉 {len(items)} 頁 ({angle:+d}°)")
        self._update_counters_and_buttons()

    def delete_pages(self) -> None:
        target = self._get_target_list()
        if target is None:
            return
        items = target.selectedItems()
        if not items:
            return

        if target is self.main_list:
            self.capture_state()

        rows = sorted([target.row(item) for item in items], reverse=True)
        for row in rows:
            target.takeItem(row)

        self.status_label.setText(f"已刪除 {len(rows)} 頁")
        self._update_counters_and_buttons()

    def move_page_left(self) -> None:
        self._move_page_selection(-1)

    def move_page_right(self) -> None:
        self._move_page_selection(1)

    def _move_page_selection(self, delta: int) -> None:
        target = self.main_list
        items = target.selectedItems()
        if not items:
            return

        rows = sorted([target.row(item) for item in items])
        if delta < 0 and rows[0] == 0:
            return
        if delta > 0 and rows[-1] == target.count() - 1:
            return

        self.capture_state()

        if delta < 0:
            for row in rows:
                item = target.takeItem(row)
                target.insertItem(row - 1, item)
                item.setSelected(True)
        else:
            for row in reversed(rows):
                item = target.takeItem(row)
                target.insertItem(row + 1, item)
                item.setSelected(True)

        target.scrollToItem(target.item(rows[0] + delta))
        self._update_counters_and_buttons()

    def duplicate_pages_op(self) -> None:
        source = self._get_target_list()
        if source is None:
            return
        items = source.selectedItems()
        if not items:
            return

        self.capture_state()

        ordered_items = sorted(items, key=lambda it: source.row(it))
        insert_row = (
            self.main_list.row(ordered_items[-1]) + 1
            if source is self.main_list
            else self.main_list.count()
        )

        for src_item in ordered_items:
            data = extract_item_data(src_item)
            if source is self.main_list:
                data.text = f"{data.text} (複本)"
            new_item = QListWidgetItem()
            apply_item_data(new_item, data)
            self.main_list.insertItem(insert_row, new_item)
            self.update_item_thumbnail(new_item)
            insert_row += 1

        action_name = "複製" if source is self.main_list else "加入主要頁面"
        self.status_label.setText(f"已{action_name} {len(ordered_items)} 頁")
        self._update_counters_and_buttons()

    def add_selected_staging_to_main(self) -> None:
        items = self.staging_list.selectedItems()
        if not items:
            self.status_label.setText("請先在預備區選取至少一頁")
            return
        self.active_list = self.staging_list
        self.duplicate_pages_op()

    def add_all_staging_to_main(self) -> None:
        visible_items = [
            self.staging_list.item(i)
            for i in range(self.staging_list.count())
            if not self.staging_list.item(i).isHidden()
        ]
        if not visible_items:
            return

        self.capture_state()
        for src_item in visible_items:
            data = extract_item_data(src_item)
            new_item = QListWidgetItem()
            apply_item_data(new_item, data)
            self.main_list.addItem(new_item)
            self.update_item_thumbnail(new_item)

        self.status_label.setText(f"已將預備區 {len(visible_items)} 頁全部加入主要頁面")
        self._update_counters_and_buttons()

    def insert_blank_page(self) -> None:
        self.capture_state()
        selected = self.main_list.selectedItems()
        if selected:
            row = max(self.main_list.row(it) for it in selected) + 1
        else:
            row = self.main_list.count()

        data = PageItemData(
            doc_id=BLANK_DOC_ID,
            page_num=0,
            rotation=0,
            text="空白頁",
            source_name="空白頁 (A4)",
            blank_size=A4_SIZE,
        )
        item = QListWidgetItem()
        apply_item_data(item, data)
        self.main_list.insertItem(row, item)
        self.update_item_thumbnail(item)
        self.status_label.setText("已插入 A4 空白頁")
        self._update_counters_and_buttons()

    def reverse_main_pages(self) -> None:
        count = self.main_list.count()
        if count < 2:
            return
        self.capture_state()
        state = self.get_current_main_state()
        state.reverse()
        self.restore_main_state(state)
        self.status_label.setText(f"已反轉 {count} 頁順序")

    def interleave_main_pages(self) -> None:
        """交錯合併前半與後半頁面：適合雙面掃描後的奇偶頁快速穿插。"""
        count = self.main_list.count()
        if count < 3:
            QMessageBox.information(self, "交錯合併", "主要頁面至少需要 3 頁才能進行奇偶交錯合併。")
            return

        self.capture_state()
        state = self.get_current_main_state()
        mid = (count + 1) // 2
        first_half = state[:mid]
        second_half = state[mid:]

        interleaved: List[Dict] = []
        for idx in range(mid):
            interleaved.append(first_half[idx])
            if idx < len(second_half):
                interleaved.append(second_half[idx])

        self.restore_main_state(interleaved)
        self.status_label.setText(f"已完成 {count} 頁交錯合併（前半 {len(first_half)} 頁與後半 {len(second_half)} 頁）")

    def rename_page_op(self, item_arg: Optional[QListWidgetItem] = None) -> None:
        item = item_arg
        if item is None:
            target = self._get_target_list()
            if target is not None and target.selectedItems():
                item = target.selectedItems()[0]
        if item is None:
            return

        old_text = item.text()
        new_text, ok = QInputDialog.getText(self, "重新命名頁面", "輸入新名稱：", text=old_text)
        if ok and new_text.strip():
            if item.listWidget() is self.main_list:
                self.capture_state()
            item.setText(new_text.strip())
            self.status_label.setText(f"已重新命名：{old_text} -> {new_text.strip()}")
            self._update_counters_and_buttons()

    def batch_rename_pages(self) -> None:
        if self.main_list.count() == 0:
            return
        selected = self.main_list.selectedItems()
        targets = (
            sorted(selected, key=lambda it: self.main_list.row(it))
            if selected
            else [self.main_list.item(i) for i in range(self.main_list.count())]
        )

        pattern, ok = QInputDialog.getText(
            self,
            "批次重新命名",
            f"將套用至 {len(targets)} 頁，可用 {{n}} 代表序號（從 1 開始）：",
            text="第 {n} 頁",
        )
        if not ok or not pattern.strip():
            return

        self.capture_state()
        tmpl = pattern.strip()
        for idx, item in enumerate(targets, start=1):
            item.setText(tmpl.replace("{n}", str(idx)))

        self.status_label.setText(f"已批次重新命名 {len(targets)} 頁")
        self._update_counters_and_buttons()

    def clear_main_list(self) -> None:
        if self.main_list.count() == 0:
            return
        self.capture_state()
        self.main_list.clear()
        self.status_label.setText("已清空主要頁面")
        self._update_counters_and_buttons()

    def clear_staging_list(self) -> None:
        if self.staging_list.count() == 0:
            return
        self.staging_list.clear()
        self.status_label.setText("已清空預備區")
        self._update_counters_and_buttons()

    def _filter_staging_list(self, keyword: str) -> None:
        kw = keyword.strip().lower()
        for i in range(self.staging_list.count()):
            item = self.staging_list.item(i)
            if not kw:
                item.setHidden(False)
                continue
            data = extract_item_data(item)
            matched = kw in data.text.lower() or kw in data.source_name.lower()
            item.setHidden(not matched)

    # =========================================================================
    # 右鍵選單
    # =========================================================================

    def show_context_menu(self, pos) -> None:
        sender = self.sender()
        if not isinstance(sender, PDFPageList):
            sender = self.main_list

        item = sender.itemAt(pos)
        if item is not None and not item.isSelected():
            sender.clearSelection()
            item.setSelected(True)
        self.active_list = sender

        menu = QMenu(self)
        if item is not None:
            act_preview = QAction(fa_icon("eye", "#334155", 14), "高畫質預覽 (Space)", self)
            act_preview.triggered.connect(lambda: self.open_preview_dialog(sender, item))
            menu.addAction(act_preview)
            menu.addSeparator()

            copy_label = "複製頁面 (Ctrl+D)" if sender is self.main_list else "加入主要頁面 (Ctrl+D)"
            act_copy = QAction(fa_icon("copy", "#334155", 14), copy_label, self)
            act_copy.triggered.connect(self.duplicate_pages_op)
            menu.addAction(act_copy)

            act_rename = QAction(fa_icon("pen", "#334155", 14), "重新命名", self)
            act_rename.triggered.connect(lambda: self.rename_page_op(item))
            menu.addAction(act_rename)

            menu.addSeparator()

            act_cw = QAction(fa_icon("rotate-right", "#334155", 14), "向右旋轉 90°", self)
            act_cw.triggered.connect(lambda: self.rotate_pages(90))
            menu.addAction(act_cw)

            act_ccw = QAction(fa_icon("rotate-left", "#334155", 14), "向左旋轉 90°", self)
            act_ccw.triggered.connect(lambda: self.rotate_pages(-90))
            menu.addAction(act_ccw)

            menu.addSeparator()

            act_del = QAction(fa_icon("trash", "#b91c1c", 14), "刪除 (Delete)", self)
            act_del.triggered.connect(self.delete_pages)
            menu.addAction(act_del)
        else:
            if sender is self.main_list:
                act_blank = QAction(fa_icon("file-plus", "#334155", 14), "插入空白頁", self)
                act_blank.triggered.connect(self.insert_blank_page)
                menu.addAction(act_blank)

        if not menu.isEmpty():
            menu.exec(sender.mapToGlobal(pos))

    # =========================================================================
    # PDF 儲存與最佳化匯出
    # =========================================================================

    def save_pdf(self) -> None:
        if self.main_list.count() == 0:
            QMessageBox.warning(self, "提醒", "主要頁面目前是空的，請先從預備區加入頁面。")
            return

        out_path, _ = QFileDialog.getSaveFileName(self, "儲存並匯出 PDF", "", "PDF 檔案 (*.pdf)")
        if not out_path:
            return

        items_data = [
            extract_item_data(self.main_list.item(i))
            for i in range(self.main_list.count())
        ]
        options = ExportOptions(
            overlay=self.get_overlay_settings(),
            subset_fonts=self.chk_subset_compress.isChecked(),
            compress=self.chk_subset_compress.isChecked(),
            create_bookmarks=self.chk_bookmarks.isChecked(),
            password=self.txt_password.text(),
        )

        self.status_label.setText("正在組裝並最佳化 PDF...")
        self.progress_bar.setVisible(True)
        self.progress_bar.setRange(0, len(items_data))
        self.progress_bar.setValue(0)
        self.btn_cancel_task.setVisible(True)
        self.btn_save.setEnabled(False)

        self._save_worker = SaveWorker(items_data, self.registry, out_path, options)
        self._save_worker.progress.connect(self._on_save_progress)
        self._save_worker.finished.connect(self._on_save_finished)
        self._save_worker.start()

    def _on_save_progress(self, current: int, total: int) -> None:
        self.progress_bar.setValue(current)
        self.status_label.setText(f"正在處理第 {current} / {total} 頁...")

    def _on_save_finished(self, success: bool, msg: str, out_path: str) -> None:
        if self._save_worker is not None:
            self._save_worker.deleteLater()
            self._save_worker = None

        self.btn_save.setEnabled(True)
        if not self._load_workers:
            self.progress_bar.setVisible(False)
            self.btn_cancel_task.setVisible(False)

        if success:
            self.status_label.setText(f"匯出成功：{os.path.basename(out_path)}")
            box = QMessageBox(self)
            box.setIcon(QMessageBox.Information)
            box.setWindowTitle("匯出成功")
            box.setText(msg)
            btn_open_file = box.addButton("開啟 PDF", QMessageBox.AcceptRole)
            btn_open_dir = box.addButton("開啟所在資料夾", QMessageBox.ActionRole)
            box.addButton("關閉", QMessageBox.RejectRole)
            box.exec()

            clicked = box.clickedButton()
            if clicked is btn_open_file:
                QDesktopServices.openUrl(QUrl.fromLocalFile(out_path))
            elif clicked is btn_open_dir:
                QDesktopServices.openUrl(QUrl.fromLocalFile(os.path.dirname(out_path)))
        else:
            self.status_label.setText("儲存失敗或已取消")
            QMessageBox.critical(self, "匯出失敗", f"儲存失敗：\n{msg}")

    # =========================================================================
    # 視窗關閉安全清理
    # =========================================================================

    def closeEvent(self, event) -> None:
        for w in list(self._load_workers):
            w.cancel()
            w.wait(2000)
        self._load_workers.clear()

        if self._save_worker is not None:
            self._save_worker.cancel()
            self._save_worker.wait(2000)
            self._save_worker = None

        self.thumbnail_cache.clear()
        self.registry.close_all()
        super().closeEvent(event)
