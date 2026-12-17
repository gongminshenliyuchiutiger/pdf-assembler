"""非同步背景工作執行緒（串流載入縮圖與最佳化 PDF 匯出）。"""

from __future__ import annotations

import os
from typing import Any, Dict, List, Tuple

import fitz
from PySide6.QtCore import QThread, Signal

from .models import (
    BLANK_DOC_ID,
    DocumentRegistry,
    ExportOptions,
    PageItemData,
)
from .overlay import apply_overlay_to_page


def render_page_thumbnail_bytes(page: fitz.Page, target_max_dim: int = 260) -> bytes:
    """依據頁面實際尺寸自適應計算縮放矩陣，產生清晰且省記憶體的縮圖 PNG 位元組。"""
    rect = page.rect
    max_side = max(rect.width, rect.height, 1.0)
    scale = min(max(target_max_dim / max_side, 0.05), 2.0)
    pix = page.get_pixmap(matrix=fitz.Matrix(scale, scale), alpha=False)
    return pix.tobytes("png")


class LoadFilesWorker(QThread):
    """背景非同步載入 PDF / 圖片並分批串流回傳縮圖，完全不阻塞 UI。"""

    # 批次傳回: list of (doc_id, page_num, img_bytes, source_name)
    batch_ready = Signal(list)
    progress = Signal(int, int, str)  # current, total_pages_or_files, message
    error_occurred = Signal(str)
    all_finished = Signal(int, int)   # loaded_files_count, loaded_pages_count

    def __init__(self, paths: List[str], registry: DocumentRegistry, batch_size: int = 6) -> None:
        super().__init__()
        self.paths = list(paths)
        self.registry = registry
        self.batch_size = max(1, batch_size)
        self._cancelled = False

    def cancel(self) -> None:
        self._cancelled = True

    def run(self) -> None:
        loaded_files = 0
        loaded_pages = 0
        total_files = len(self.paths)

        for file_idx, path in enumerate(self.paths):
            if self._cancelled:
                break

            base_name = os.path.basename(path)
            self.progress.emit(file_idx, total_files, f"正在讀取 {base_name}...")

            try:
                with open(path, "rb") as f:
                    file_bytes = f.read()

                ext = os.path.splitext(path)[1].lower().strip(".") or "pdf"
                doc = fitz.open(stream=file_bytes, filetype=ext)

                if doc.needs_pass:
                    doc.close()
                    self.error_occurred.emit(f"略過加密檔案（需要密碼）：{base_name}")
                    continue

                # 圖片檔在記憶體中轉換為 PDF
                if not doc.is_pdf:
                    pdf_bytes = doc.convert_to_pdf()
                    doc.close()
                    doc = fitz.open(stream=pdf_bytes, filetype="pdf")
                    doc.set_metadata({"title": base_name})

                doc_id = self.registry.register(doc, path, base_name)
                page_count = len(doc)
                loaded_files += 1

                batch: List[Tuple[int, int, bytes, str]] = []
                for pno in range(page_count):
                    if self._cancelled:
                        break
                    with self.registry.get_lock():
                        page = doc.load_page(pno)
                        img_bytes = render_page_thumbnail_bytes(page)
                    batch.append((doc_id, pno, img_bytes, base_name))
                    loaded_pages += 1

                    if len(batch) >= self.batch_size:
                        self.batch_ready.emit(batch)
                        batch = []
                        self.progress.emit(
                            file_idx + 1,
                            total_files,
                            f"載入 {base_name} ({pno + 1}/{page_count} 頁)...",
                        )

                if batch and not self._cancelled:
                    self.batch_ready.emit(batch)

            except Exception as exc:
                self.error_occurred.emit(f"無法載入 {base_name}：{exc}")

        self.all_finished.emit(loaded_files, loaded_pages)


class SaveWorker(QThread):
    """背景組裝並匯出最佳化 PDF（支援字體子集化、壓縮、書籤目錄與 AES-256 加密）。"""

    finished = Signal(bool, str, str)  # success, message, out_path
    progress = Signal(int, int)        # current, total

    def __init__(
        self,
        items_data: List[PageItemData],
        registry: DocumentRegistry,
        out_path: str,
        options: ExportOptions,
    ) -> None:
        super().__init__()
        self.items_data = items_data
        self.registry = registry
        self.out_path = out_path if out_path.lower().endswith(".pdf") else f"{out_path}.pdf"
        self.options = options
        self._cancelled = False

    def cancel(self) -> None:
        self._cancelled = True

    def run(self) -> None:
        out_doc = None
        try:
            out_doc = fitz.open()
            docs_map = self.registry.snapshot_docs()
            total = len(self.items_data)
            toc: List[List[Any]] = []

            for i, item in enumerate(self.items_data):
                if self._cancelled:
                    out_doc.close()
                    self.finished.emit(False, "已取消儲存作業。", self.out_path)
                    return

                if item.doc_id == BLANK_DOC_ID:
                    w, h = item.blank_size
                    page = out_doc.new_page(width=w, height=h)
                else:
                    src_doc = docs_map.get(item.doc_id)
                    if src_doc is None:
                        continue
                    with self.registry.get_lock():
                        out_doc.insert_pdf(
                            src_doc,
                            from_page=item.page_num,
                            to_page=item.page_num,
                        )
                    page = out_doc[-1]

                # 先套用旋轉，再計算並繪製頁碼/浮水印
                if item.rotation != 0:
                    page.set_rotation((page.rotation + item.rotation) % 360)

                apply_overlay_to_page(
                    page=page,
                    settings=self.options.overlay,
                    page_index_1based=i + 1,
                    total_pages=total,
                    page_name=item.text,
                )

                if self.options.create_bookmarks:
                    title = (item.text or f"第 {i + 1} 頁").strip()
                    toc.append([1, title, i + 1])

                self.progress.emit(i + 1, total)

            if self.options.create_bookmarks and toc:
                out_doc.set_toc(toc)

            # 字體子集化：大幅縮小嵌入中文字體造成的檔案膨脹
            if self.options.subset_fonts and self.options.overlay.enabled:
                try:
                    out_doc.subset_fonts()
                except Exception:
                    pass

            save_kwargs: Dict[str, Any] = {
                "garbage": 4 if self.options.compress else 2,
                "deflate": bool(self.options.compress),
                "clean": bool(self.options.compress),
            }

            if self.options.password:
                save_kwargs["encryption"] = fitz.PDF_ENCRYPT_AES_256
                save_kwargs["user_pw"] = self.options.password
                save_kwargs["owner_pw"] = self.options.password

            out_doc.save(self.out_path, **save_kwargs)
            out_doc.close()
            out_doc = None

            size_kb = os.path.getsize(self.out_path) / 1024.0
            size_str = f"{size_kb / 1024.0:.2f} MB" if size_kb >= 1024 else f"{size_kb:.1f} KB"
            self.finished.emit(
                True,
                f"檔案已成功儲存 ({size_str})：\n{self.out_path}",
                self.out_path,
            )

        except Exception as exc:
            if out_doc is not None:
                try:
                    out_doc.close()
                except Exception:
                    pass
            self.finished.emit(False, str(exc), self.out_path)
