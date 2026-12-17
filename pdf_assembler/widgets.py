"""自訂互動介面元件：支援智慧拖放的頁面清單與高解析度即時燈箱預覽視窗。"""

from __future__ import annotations

import os
from typing import Callable, List, Optional

import fitz
from PySide6.QtCore import Qt, QSize, Signal
from PySide6.QtGui import QImage, QKeyEvent, QPixmap
from PySide6.QtWidgets import (
    QAbstractItemView,
    QAbstractSpinBox,
    QDialog,
    QFrame,
    QHBoxLayout,
    QLabel,
    QListWidget,
    QListWidgetItem,
    QPushButton,
    QScrollArea,
    QSpinBox,
    QVBoxLayout,
)

from .icons import fa_icon

from .models import (
    A4_SIZE,
    BLANK_DOC_ID,
    DocumentRegistry,
    OverlaySettings,
    PageItemData,
    SUPPORTED_EXTENSIONS,
)
from .overlay import apply_overlay_to_page

# 自訂 Item Data 角色常數
ROLE_PAGE_NUM = Qt.UserRole
ROLE_ROTATION = Qt.UserRole + 1
ROLE_DOC_ID = Qt.UserRole + 2
ROLE_SOURCE_NAME = Qt.UserRole + 3
ROLE_BLANK_SIZE = Qt.UserRole + 4


def extract_item_data(item: QListWidgetItem) -> PageItemData:
    """從 QListWidgetItem 安全取出結構化 PageItemData。"""
    blank_size = item.data(ROLE_BLANK_SIZE)
    if not blank_size or len(blank_size) != 2:
        blank_size = A4_SIZE
    return PageItemData(
        doc_id=int(item.data(ROLE_DOC_ID)),
        page_num=int(item.data(ROLE_PAGE_NUM)),
        rotation=int(item.data(ROLE_ROTATION) or 0) % 360,
        text=item.text(),
        source_name=str(item.data(ROLE_SOURCE_NAME) or ""),
        blank_size=(float(blank_size[0]), float(blank_size[1])),
    )


def apply_item_data(item: QListWidgetItem, data: PageItemData) -> None:
    """將 PageItemData 寫入 QListWidgetItem。"""
    item.setText(data.text)
    item.setData(ROLE_PAGE_NUM, data.page_num)
    item.setData(ROLE_ROTATION, data.rotation % 360)
    item.setData(ROLE_DOC_ID, data.doc_id)
    item.setData(ROLE_SOURCE_NAME, data.source_name)
    item.setData(ROLE_BLANK_SIZE, list(data.blank_size))


class PDFPageList(QListWidget):
    """自訂頁面清單：支援 PDF/圖片外部拖放、跨區複製加入、區內排序與即時縮放。"""

    filesDropped = Signal(list)
    aboutToChange = Signal()
    itemsChanged = Signal()
    previewRequested = Signal(object)  # QListWidgetItem

    def __init__(self, list_role: str = "main", parent=None) -> None:
        super().__init__(parent)
        self.list_role = list_role  # "main" 或 "staging"

        self.setViewMode(QListWidget.IconMode)
        self.setIconSize(QSize(130, 175))
        self.setGridSize(QSize(156, 215))
        self.setSpacing(8)
        self.setResizeMode(QListWidget.Adjust)
        self.setMovement(QListWidget.Snap)
        self.setWordWrap(True)
        self.setTextElideMode(Qt.ElideMiddle)

        # 拖放與選取設定
        self.setDragEnabled(True)
        self.setAcceptDrops(True)
        self.setDropIndicatorShown(True)
        self.setDragDropMode(QAbstractItemView.DragDrop)
        self.setSelectionMode(QAbstractItemView.ExtendedSelection)
        self.setDefaultDropAction(Qt.MoveAction if list_role == "main" else Qt.CopyAction)

        # 右鍵選單
        self.setContextMenuPolicy(Qt.CustomContextMenu)

        # 雙擊觸發高解析度燈箱預覽
        self.itemDoubleClicked.connect(self.previewRequested.emit)

    def set_zoom_width(self, width: int) -> None:
        """依據縮放寬度動態調整縮圖與卡片格線尺寸。"""
        w = max(80, min(260, int(width)))
        h = int(w * 1.35)
        self.setIconSize(QSize(w, h))
        self.setGridSize(QSize(w + 26, h + 42))

    def _extract_supported_paths(self, urls) -> List[str]:
        paths: List[str] = []
        for url in urls:
            local_path = url.toLocalFile()
            if not local_path or not os.path.isfile(local_path):
                continue
            ext = os.path.splitext(local_path)[1].lower()
            if ext in SUPPORTED_EXTENSIONS:
                paths.append(local_path)
        return paths

    def dragEnterEvent(self, event) -> None:
        if event.mimeData().hasUrls():
            if self._extract_supported_paths(event.mimeData().urls()):
                event.acceptProposedAction()
                return
            event.ignore()
            return

        source = event.source()
        if isinstance(source, PDFPageList):
            # 禁止把主要頁面拖回預備區造成誤刪
            if self.list_role == "staging" and source.list_role == "main":
                event.ignore()
                return
            if self.list_role == "main" and source.list_role == "staging":
                event.setDropAction(Qt.CopyAction)
                event.accept()
                return
        super().dragEnterEvent(event)

    def dragMoveEvent(self, event) -> None:
        if event.mimeData().hasUrls():
            event.acceptProposedAction()
            return

        source = event.source()
        if isinstance(source, PDFPageList):
            if self.list_role == "staging" and source.list_role == "main":
                event.ignore()
                return
            if self.list_role == "main" and source.list_role == "staging":
                event.setDropAction(Qt.CopyAction)
                event.accept()
                return
        super().dragMoveEvent(event)

    def dropEvent(self, event) -> None:
        if event.mimeData().hasUrls():
            paths = self._extract_supported_paths(event.mimeData().urls())
            if paths:
                event.acceptProposedAction()
                self.filesDropped.emit(paths)
            else:
                event.ignore()
            return

        source = event.source()
        if isinstance(source, PDFPageList):
            if self.list_role == "staging" and source.list_role == "main":
                event.ignore()
                return

            if self.list_role == "main":
                self.aboutToChange.emit()

            # 跨區拖曳 (Staging -> Main) 強制採用 CopyAction，保留預備區原始素材
            if self.list_role == "main" and source.list_role == "staging":
                event.setDropAction(Qt.CopyAction)
                super().dropEvent(event)
                self.itemsChanged.emit()
                return

            # 同區拖曳排序
            event.setDropAction(Qt.MoveAction)
            super().dropEvent(event)
            self.itemsChanged.emit()
            return

        super().dropEvent(event)


class ModernStepper(QFrame):
    """現代化極簡扁平步進器：取代 Windows 預設醜陋的 SpinBox 上下按鈕。"""

    valueChanged = Signal(int)

    def __init__(self, parent=None) -> None:
        super().__init__(parent)
        self.setObjectName("ModernStepper")
        self.setFixedHeight(28)
        self.setMaximumWidth(104)

        layout = QHBoxLayout(self)
        layout.setContentsMargins(2, 1, 2, 1)
        layout.setSpacing(0)

        self.btn_dec = QPushButton(fa_icon("minus", "#475569", 11), "")
        self.btn_dec.setObjectName("StepperBtn")
        self.btn_dec.setIconSize(QSize(11, 11))
        self.btn_dec.setFixedSize(20, 24)
        self.btn_dec.setAutoRepeat(True)
        self.btn_dec.setAutoRepeatDelay(300)
        self.btn_dec.setAutoRepeatInterval(60)
        self.btn_dec.setFocusPolicy(Qt.NoFocus)

        self.spin = QSpinBox()
        self.spin.setObjectName("StepperInnerSpin")
        self.spin.setButtonSymbols(QAbstractSpinBox.NoButtons)
        self.spin.setAlignment(Qt.AlignCenter)
        self.spin.setMinimumWidth(28)
        self.spin.setMaximumWidth(56)

        self.btn_inc = QPushButton(fa_icon("plus", "#475569", 11), "")
        self.btn_inc.setObjectName("StepperBtn")
        self.btn_inc.setIconSize(QSize(11, 11))
        self.btn_inc.setFixedSize(20, 24)
        self.btn_inc.setAutoRepeat(True)
        self.btn_inc.setAutoRepeatDelay(300)
        self.btn_inc.setAutoRepeatInterval(60)
        self.btn_inc.setFocusPolicy(Qt.NoFocus)

        self.btn_dec.clicked.connect(self.spin.stepDown)
        self.btn_inc.clicked.connect(self.spin.stepUp)
        self.spin.valueChanged.connect(self.valueChanged.emit)

        layout.addWidget(self.btn_dec)
        layout.addWidget(self.spin, 1)
        layout.addWidget(self.btn_inc)

    def setRange(self, minimum: int, maximum: int) -> None:
        self.spin.setRange(minimum, maximum)

    def setValue(self, value: int) -> None:
        self.spin.setValue(value)

    def value(self) -> int:
        return self.spin.value()

    def setSuffix(self, suffix: str) -> None:
        self.spin.setSuffix(suffix)

    def setEnabled(self, enabled: bool) -> None:
        super().setEnabled(enabled)
        self.btn_dec.setEnabled(enabled)
        self.spin.setEnabled(enabled)
        self.btn_inc.setEnabled(enabled)


class PagePreviewDialog(QDialog):
    """高解析度燈箱預覽視窗：即時所見即所得 (WYSIWYG) 檢視旋轉與頁碼/浮水印疊加效果。"""

    def __init__(
        self,
        list_widget: PDFPageList,
        current_row: int,
        registry: DocumentRegistry,
        overlay_provider: Callable[[], OverlaySettings],
        on_rotate_callback: Optional[Callable[[PDFPageList, int, int], None]] = None,
        parent=None,
    ) -> None:
        super().__init__(parent)
        self.list_widget = list_widget
        self.current_row = current_row
        self.registry = registry
        self.overlay_provider = overlay_provider
        self.on_rotate_callback = on_rotate_callback
        self.zoom_factor = 1.5

        self.setWindowTitle("高畫質即時預覽")
        self.resize(900, 920)
        self._build_ui()
        self._render_current_page()

    def _build_ui(self) -> None:
        layout = QVBoxLayout(self)
        layout.setContentsMargins(12, 12, 12, 12)
        layout.setSpacing(10)

        # 頂部控制列
        top_bar = QHBoxLayout()
        self.lbl_info = QLabel()
        self.lbl_info.setObjectName("SectionHeader")
        top_bar.addWidget(self.lbl_info)
        top_bar.addStretch()

        self.btn_prev = QPushButton("上一頁")
        self.btn_prev.clicked.connect(lambda: self._step_page(-1))
        top_bar.addWidget(self.btn_prev)

        self.btn_next = QPushButton("下一頁")
        self.btn_next.clicked.connect(lambda: self._step_page(1))
        top_bar.addWidget(self.btn_next)

        btn_ccw = QPushButton("向左旋轉")
        btn_ccw.clicked.connect(lambda: self._rotate_current(-90))
        top_bar.addWidget(btn_ccw)

        btn_cw = QPushButton("向右旋轉")
        btn_cw.clicked.connect(lambda: self._rotate_current(90))
        top_bar.addWidget(btn_cw)

        btn_zoom_out = QPushButton("縮小")
        btn_zoom_out.clicked.connect(lambda: self._adjust_zoom(-0.25))
        top_bar.addWidget(btn_zoom_out)

        btn_zoom_in = QPushButton("放大")
        btn_zoom_in.clicked.connect(lambda: self._adjust_zoom(0.25))
        top_bar.addWidget(btn_zoom_in)

        layout.addLayout(top_bar)

        # 預覽捲動區
        self.scroll_area = QScrollArea()
        self.scroll_area.setWidgetResizable(True)
        self.scroll_area.setAlignment(Qt.AlignCenter)

        self.image_label = QLabel("載入預覽中...")
        self.image_label.setAlignment(Qt.AlignCenter)
        self.image_label.setStyleSheet("background-color: #e2e8f0; padding: 20px; border-radius: 6px;")
        self.scroll_area.setWidget(self.image_label)
        layout.addWidget(self.scroll_area)

        # 底部提示列
        hint = QLabel("快捷鍵：左右方向鍵切換頁面 / + 與 - 縮放 / R 向右旋轉 / Esc 關閉（主要頁面將即時顯示頁碼與浮水印）")
        hint.setObjectName("StatusLabel")
        layout.addWidget(hint)

    def _step_page(self, delta: int) -> None:
        count = self.list_widget.count()
        if count == 0:
            return
        new_row = self.current_row + delta
        if 0 <= new_row < count:
            self.current_row = new_row
            self._render_current_page()

    def _adjust_zoom(self, delta: float) -> None:
        self.zoom_factor = max(0.5, min(4.0, self.zoom_factor + delta))
        self._render_current_page()

    def _rotate_current(self, angle: int) -> None:
        if self.on_rotate_callback:
            self.on_rotate_callback(self.list_widget, self.current_row, angle)
            self._render_current_page()

    def _render_current_page(self) -> None:
        count = self.list_widget.count()
        if count == 0 or not (0 <= self.current_row < count):
            self.image_label.setText("無可預覽頁面")
            return

        item = self.list_widget.item(self.current_row)
        data = extract_item_data(item)
        area_label = "主要頁面" if self.list_widget.list_role == "main" else "預備區"

        self.lbl_info.setText(
            f"[{area_label}] 第 {self.current_row + 1} / {count} 頁 — {data.text}"
            f"  (旋轉 {data.rotation}° | 縮放 {int(self.zoom_factor * 100)}%)"
        )
        self.btn_prev.setEnabled(self.current_row > 0)
        self.btn_next.setEnabled(self.current_row < count - 1)

        temp_doc = None
        try:
            temp_doc = fitz.open()
            if data.doc_id == BLANK_DOC_ID:
                w, h = data.blank_size
                page = temp_doc.new_page(width=w, height=h)
            else:
                src_doc = self.registry.get_doc(data.doc_id)
                if src_doc is None:
                    self.image_label.setText("找不到來源文件。")
                    return
                with self.registry.get_lock():
                    temp_doc.insert_pdf(src_doc, from_page=data.page_num, to_page=data.page_num)
                page = temp_doc[-1]

            if data.rotation != 0:
                page.set_rotation((page.rotation + data.rotation) % 360)

            # 在主要頁面即時套用頁碼/浮水印，達成所見即所得
            if self.list_widget.list_role == "main":
                settings = self.overlay_provider()
                apply_overlay_to_page(
                    page=page,
                    settings=settings,
                    page_index_1based=self.current_row + 1,
                    total_pages=count,
                    page_name=data.text,
                )

            pix = page.get_pixmap(matrix=fitz.Matrix(self.zoom_factor, self.zoom_factor), alpha=False)
            qimg = QImage.fromData(pix.tobytes("png"))
            self.image_label.setPixmap(QPixmap.fromImage(qimg))
        except Exception as exc:
            self.image_label.setText(f"預覽渲染失敗：{exc}")
        finally:
            if temp_doc is not None:
                temp_doc.close()

    def keyPressEvent(self, event: QKeyEvent) -> None:
        key = event.key()
        if key == Qt.Key_Left:
            self._step_page(-1)
        elif key == Qt.Key_Right:
            self._step_page(1)
        elif key in (Qt.Key_Plus, Qt.Key_Equal):
            self._adjust_zoom(0.25)
        elif key == Qt.Key_Minus:
            self._adjust_zoom(-0.25)
        elif key == Qt.Key_R:
            self._rotate_current(90)
        else:
            super().keyPressEvent(event)
