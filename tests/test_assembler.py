"""PDF 彙編器自動化單元與整合測試。"""

import os
import sys
import tempfile
import unittest

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

import fitz
from PySide6.QtGui import QColor, QImage
from PySide6.QtWidgets import QApplication

# 確保專案根目錄在 sys.path 中
ROOT_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if ROOT_DIR not in sys.path:
    sys.path.insert(0, ROOT_DIR)

from pdf_assembler.app import PDFEditor
from pdf_assembler.models import (
    BLANK_DOC_ID,
    DocumentRegistry,
    ExportOptions,
    HistoryManager,
    OverlaySettings,
    PageItemData,
    ThumbnailCache,
)
from pdf_assembler.widgets import PagePreviewDialog, extract_item_data
from pdf_assembler.workers import LoadFilesWorker, SaveWorker


class TestPDFAssembler(unittest.TestCase):
    """涵蓋模型、背景執行緒、匯出最佳化與 GUI 互動的完整測試。"""

    @classmethod
    def setUpClass(cls) -> None:
        cls.app = QApplication.instance() or QApplication([])

    def setUp(self) -> None:
        self.tmp_dir = tempfile.TemporaryDirectory()
        self.sample_pdf = os.path.join(self.tmp_dir.name, "sample.pdf")
        self.sample_img = os.path.join(self.tmp_dir.name, "sample.png")

        # 建立 4 頁測試用 PDF
        doc = fitz.open()
        for i in range(4):
            page = doc.new_page(width=595, height=842)
            page.insert_text((72, 100), f"Sample Page {i + 1}", fontsize=24)
        doc.save(self.sample_pdf)
        doc.close()

        # 建立測試用 PNG 圖片
        img = QImage(300, 200, QImage.Format_RGB32)
        img.fill(QColor("#336699"))
        img.save(self.sample_img, "PNG")

    def tearDown(self) -> None:
        self.tmp_dir.cleanup()

    def test_thumbnail_cache_lru(self) -> None:
        cache = ThumbnailCache(max_items=2)
        img1 = QImage(10, 10, QImage.Format_RGB32)
        img2 = QImage(10, 10, QImage.Format_RGB32)
        img3 = QImage(10, 10, QImage.Format_RGB32)

        cache.set_image(1, 0, img1)
        cache.set_image(1, 1, img2)
        # 存取 (1, 0) 使其成為最新
        self.assertIsNotNone(cache.get_image(1, 0))
        # 插入第 3 筆，應淘汰 (1, 1)
        cache.set_image(1, 2, img3)
        self.assertIsNone(cache.get_image(1, 1))
        self.assertIsNotNone(cache.get_image(1, 0))
        self.assertIsNotNone(cache.get_image(1, 2))

    def test_history_manager_undo_redo(self) -> None:
        hm = HistoryManager(max_stack=3)
        hm.push_state([{"id": 1}])
        hm.push_state([{"id": 1}])  # 重複狀態應忽略
        self.assertEqual(len(hm.undo_stack), 1)

        hm.push_state([{"id": 2}])
        self.assertTrue(hm.can_undo())
        hm.push_to_redo([{"id": 3}])
        self.assertEqual(hm.pop_undo(), [{"id": 2}])
        self.assertTrue(hm.can_redo())
        self.assertEqual(hm.pop_redo(), [{"id": 3}])

    def test_async_load_and_optimized_save_worker(self) -> None:
        registry = DocumentRegistry()
        batches = []
        errors = []
        finished_info = []

        loader = LoadFilesWorker([self.sample_pdf, self.sample_img], registry, batch_size=2)
        loader.batch_ready.connect(lambda b: batches.extend(b))
        loader.error_occurred.connect(lambda e: errors.append(e))
        loader.all_finished.connect(lambda f, p: finished_info.append((f, p)))
        loader.start()
        self.assertTrue(loader.wait(10000))
        self.app.processEvents()

        self.assertEqual(errors, [])
        self.assertEqual(finished_info, [(2, 5)])  # 4 頁 PDF + 1 頁 PNG
        self.assertEqual(len(batches), 5)

        # 組裝匯出清單：含各種旋轉 + 1 張空白頁
        items = [
            PageItemData(doc_id=batches[0][0], page_num=0, rotation=0, text="封面"),
            PageItemData(doc_id=batches[1][0], page_num=1, rotation=90, text="橫式圖表"),
            PageItemData(doc_id=BLANK_DOC_ID, page_num=0, rotation=0, text="分隔空白頁"),
            PageItemData(doc_id=batches[4][0], page_num=0, rotation=180, text="附圖"),
        ]

        out_pdf = os.path.join(self.tmp_dir.name, "exported_test.pdf")
        options = ExportOptions(
            overlay=OverlaySettings(
                enabled=True,
                text="第 {n} 頁 / 共 {total} 頁 - {name}",
                pos="Bottom-Right",
                color="Blue",
                size=12,
                opacity=0.75,
                margin=20,
                start_number=1,
                font_name="標楷體",
                orientation="直式",
            ),
            subset_fonts=True,
            compress=True,
            create_bookmarks=True,
            password="secret",
        )

        save_results = []
        saver = SaveWorker(items, registry, out_pdf, options)
        saver.finished.connect(lambda ok, msg, p: save_results.append((ok, msg, p)))
        saver.start()
        self.assertTrue(saver.wait(15000))
        self.app.processEvents()

        self.assertEqual(len(save_results), 1)
        ok, msg, saved_path = save_results[0]
        self.assertTrue(ok, f"儲存失敗：{msg}")
        self.assertTrue(os.path.exists(saved_path))

        # 驗證中文字體子集化生效：檔案應遠小於過去未子集化的 21MB（小於 1MB）
        file_size_kb = os.path.getsize(saved_path) / 1024.0
        self.assertLess(file_size_kb, 1024.0, f"字體子集化未達預期，檔案過大：{file_size_kb:.1f} KB")

        # 驗證 AES-256 加密、頁數、旋轉與書籤目錄
        verify_doc = fitz.open(saved_path)
        self.assertTrue(verify_doc.needs_pass)
        self.assertTrue(verify_doc.authenticate("secret"))
        self.assertEqual(len(verify_doc), 4)
        self.assertEqual(verify_doc[1].rotation, 90)
        self.assertEqual(verify_doc[3].rotation, 180)
        toc = verify_doc.get_toc()
        self.assertEqual(len(toc), 4)
        self.assertEqual(toc[0][1], "封面")
        self.assertEqual(toc[2][1], "分隔空白頁")
        verify_doc.close()
        registry.close_all()

    def test_editor_gui_operations(self) -> None:
        editor = PDFEditor()
        try:
            # 透過背景執行緒載入測試檔案
            editor.load_files_to_staging([self.sample_pdf])
            for w in list(editor._load_workers):
                self.assertTrue(w.wait(10000))
            self.app.processEvents()

            self.assertEqual(editor.staging_list.count(), 4)
            self.assertEqual(editor.main_list.count(), 0)

            # 全部加入主要頁面
            editor.add_all_staging_to_main()
            self.assertEqual(editor.main_list.count(), 4)

            # 反轉頁序 (P1, P2, P3, P4 -> P4, P3, P2, P1)
            editor.reverse_main_pages()
            page_nums = [extract_item_data(editor.main_list.item(i)).page_num for i in range(4)]
            self.assertEqual(page_nums, [3, 2, 1, 0])

            # 復原反轉
            editor.undo_operation()
            page_nums = [extract_item_data(editor.main_list.item(i)).page_num for i in range(4)]
            self.assertEqual(page_nums, [0, 1, 2, 3])

            # 交錯合併 ([0, 1, 2, 3] -> [0, 2, 1, 3])
            editor.interleave_main_pages()
            page_nums = [extract_item_data(editor.main_list.item(i)).page_num for i in range(4)]
            self.assertEqual(page_nums, [0, 2, 1, 3])

            # 插入空白頁
            editor.insert_blank_page()
            self.assertEqual(editor.main_list.count(), 5)
            self.assertEqual(extract_item_data(editor.main_list.item(4)).doc_id, BLANK_DOC_ID)

            # 驗證焦點互斥與刪除修復：選取預備區第 0 頁並呼叫 delete_pages，不應誤刪主要頁面
            editor.main_list.item(0).setSelected(True)
            editor.staging_list.item(0).setSelected(True)
            editor.delete_pages()
            self.assertEqual(editor.staging_list.count(), 3)
            self.assertEqual(editor.main_list.count(), 5)

            # 驗證高畫質預覽對話框能正常初始化與渲染（含啟用浮水印）
            editor.chk_overlay_enable.setChecked(True)
            dlg = PagePreviewDialog(
                list_widget=editor.main_list,
                current_row=0,
                registry=editor.registry,
                overlay_provider=editor.get_overlay_settings,
                parent=editor,
            )
            self.assertIsNotNone(dlg.image_label.pixmap())
            self.assertFalse(dlg.image_label.pixmap().isNull())
            dlg.close()
        finally:
            editor.close()


if __name__ == "__main__":
    unittest.main(verbosity=2)
