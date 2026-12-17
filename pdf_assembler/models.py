"""核心資料模型、LRU 縮圖快取、文件註冊表與歷史紀錄管理。"""

from __future__ import annotations

import copy
import threading
from collections import OrderedDict
from dataclasses import dataclass, field, asdict
from typing import Any, Dict, List, Optional, Tuple

import fitz
from PySide6.QtGui import QImage

# 支援的檔案副檔名（包含 PDF 與常見圖片格式）
SUPPORTED_IMAGE_EXTS = (".png", ".jpg", ".jpeg", ".bmp", ".webp", ".tif", ".tiff")
SUPPORTED_EXTENSIONS = (".pdf",) + SUPPORTED_IMAGE_EXTS

# 空白頁專用 doc_id 常數
BLANK_DOC_ID = -1
A4_SIZE: Tuple[float, float] = (595.0, 842.0)


@dataclass
class PageItemData:
    """單一頁面的結構化資料。"""

    doc_id: int
    page_num: int
    rotation: int = 0
    text: str = ""
    source_name: str = ""
    blank_size: Tuple[float, float] = A4_SIZE

    def to_dict(self) -> Dict[str, Any]:
        return {
            "doc_id": self.doc_id,
            "page_num": self.page_num,
            "rotation": self.rotation % 360,
            "text": self.text,
            "source_name": self.source_name,
            "blank_size": list(self.blank_size),
        }

    @classmethod
    def from_dict(cls, data: Dict[str, Any]) -> "PageItemData":
        size = data.get("blank_size", A4_SIZE)
        return cls(
            doc_id=int(data["doc_id"]),
            page_num=int(data["page_num"]),
            rotation=int(data.get("rotation", 0)) % 360,
            text=str(data.get("text", "")),
            source_name=str(data.get("source_name", "")),
            blank_size=(float(size[0]), float(size[1])),
        )


@dataclass
class OverlaySettings:
    """頁碼與浮水印疊加設定。"""

    enabled: bool = False
    text: str = "{n} / {total}"
    pos: str = "Bottom-Right"
    color: str = "Black"
    size: int = 12
    opacity: float = 1.0
    margin: int = 20
    start_number: int = 1
    font_name: str = "微軟正黑體"
    orientation: str = "橫式"  # "橫式" 或 "直式"

    def to_dict(self) -> Dict[str, Any]:
        return asdict(self)


@dataclass
class ExportOptions:
    """PDF 匯出與最佳化選項。"""

    overlay: OverlaySettings = field(default_factory=OverlaySettings)
    subset_fonts: bool = True
    compress: bool = True
    create_bookmarks: bool = False
    password: str = ""


class ThumbnailCache:
    """具備 LRU 上限機制的縮圖快取，避免長時間操作造成記憶體洩漏。"""

    def __init__(self, max_items: int = 800) -> None:
        self._max_items = max_items
        self._cache: "OrderedDict[Tuple[int, int], QImage]" = OrderedDict()

    def get_image(self, doc_id: int, page_num: int) -> Optional[QImage]:
        key = (doc_id, page_num)
        img = self._cache.get(key)
        if img is not None:
            self._cache.move_to_end(key)
        return img

    def set_image(self, doc_id: int, page_num: int, image: QImage) -> None:
        key = (doc_id, page_num)
        self._cache[key] = image
        self._cache.move_to_end(key)
        while len(self._cache) > self._max_items:
            self._cache.popitem(last=False)

    def remove_doc(self, doc_id: int) -> None:
        keys = [k for k in self._cache if k[0] == doc_id]
        for k in keys:
            del self._cache[k]

    def clear(self) -> None:
        self._cache.clear()


class DocumentRegistry:
    """執行緒安全的文件註冊表，提供 O(1) 查詢與安全資源釋放。"""

    def __init__(self) -> None:
        self._lock = threading.RLock()
        self._docs: Dict[int, Dict[str, Any]] = {}
        self._counter = 0

    def register(self, doc: fitz.Document, path: str, name: str) -> int:
        with self._lock:
            doc_id = self._counter
            self._counter += 1
            self._docs[doc_id] = {
                "id": doc_id,
                "doc": doc,
                "path": path,
                "name": name,
            }
            return doc_id

    def get_doc(self, doc_id: int) -> Optional[fitz.Document]:
        with self._lock:
            entry = self._docs.get(doc_id)
            return entry["doc"] if entry else None

    def get_entry(self, doc_id: int) -> Optional[Dict[str, Any]]:
        with self._lock:
            return self._docs.get(doc_id)

    def snapshot_docs(self) -> Dict[int, fitz.Document]:
        """回傳目前所有文件的淺拷貝映射，供背景儲存執行緒使用。"""
        with self._lock:
            return {doc_id: entry["doc"] for doc_id, entry in self._docs.items()}

    def get_lock(self) -> threading.RLock:
        return self._lock

    def close_all(self) -> None:
        with self._lock:
            for entry in self._docs.values():
                doc = entry.get("doc")
                if doc is not None:
                    try:
                        doc.close()
                    except Exception:
                        pass
            self._docs.clear()


class HistoryManager:
    """管理復原 (Undo) 與重做 (Redo) 歷史紀錄。"""

    def __init__(self, max_stack: int = 50) -> None:
        self.undo_stack: List[List[Dict[str, Any]]] = []
        self.redo_stack: List[List[Dict[str, Any]]] = []
        self.max_stack = max_stack

    def push_state(self, state: List[Dict[str, Any]]) -> None:
        """將新狀態壓入復原堆疊並清空重做堆疊。"""
        snapshot = copy.deepcopy(state)
        if self.undo_stack and self.undo_stack[-1] == snapshot:
            return
        self.undo_stack.append(snapshot)
        self.redo_stack.clear()
        if len(self.undo_stack) > self.max_stack:
            self.undo_stack.pop(0)

    def push_to_redo(self, state: List[Dict[str, Any]]) -> None:
        self.redo_stack.append(copy.deepcopy(state))

    def push_to_undo_direct(self, state: List[Dict[str, Any]]) -> None:
        """僅在重做時將當前狀態存回復原堆疊，不清空重做堆疊。"""
        self.undo_stack.append(copy.deepcopy(state))
        if len(self.undo_stack) > self.max_stack:
            self.undo_stack.pop(0)

    def pop_undo(self) -> Optional[List[Dict[str, Any]]]:
        if not self.undo_stack:
            return None
        return self.undo_stack.pop()

    def pop_redo(self) -> Optional[List[Dict[str, Any]]]:
        if not self.redo_stack:
            return None
        return self.redo_stack.pop()

    def can_undo(self) -> bool:
        return len(self.undo_stack) > 0

    def can_redo(self) -> bool:
        return len(self.redo_stack) > 0

    def clear(self) -> None:
        self.undo_stack.clear()
        self.redo_stack.clear()
