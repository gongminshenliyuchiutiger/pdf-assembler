"""PDF 彙編器主程式進入點。"""

import sys
from PySide6.QtGui import QFont
from PySide6.QtWidgets import QApplication

from pdf_assembler.app import PDFEditor


def main() -> int:
    app = QApplication(sys.argv)
    app.setFont(QFont("Microsoft JhengHei", 10))
    window = PDFEditor()
    window.show()
    return app.exec()


if __name__ == "__main__":
    sys.exit(main())
