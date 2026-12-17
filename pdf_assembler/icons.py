"""Font Awesome 6 Free (Solid) 單色向量圖示繪製引擎。

零外部依賴、不增加執行檔體積，並依據指定色碼即時繪製高解析度防鋸齒 QIcon。
"""

from __future__ import annotations

from typing import Dict, Tuple

from PySide6.QtCore import QByteArray, Qt
from PySide6.QtGui import QColor, QIcon, QPainter, QPainterPath, QPixmap

# 採用 Font Awesome 6 Free Solid 官方幾何結構的精簡指令（標準 512x512 viewBox）
# 為確保不依賴 QtSvg 模組（維持 41MB 輕量化 exe），使用原生 QPainterPath 繪製純向量圖示。


def _make_icon(draw_fn, color: str = "#334155", size: int = 16) -> QIcon:
    """以 2x 超採樣繪製清晰銳利的單色向量圖示。"""
    scale = 2
    px = size * scale
    pixmap = QPixmap(px, px)
    pixmap.fill(Qt.transparent)

    painter = QPainter(pixmap)
    painter.setRenderHint(QPainter.Antialiasing, True)
    painter.setRenderHint(QPainter.SmoothPixmapTransform, True)
    painter.scale(px / 24.0, px / 24.0)

    qcolor = QColor(color)
    draw_fn(painter, qcolor)
    painter.end()

    pixmap.setDevicePixelRatio(scale)
    return QIcon(pixmap)


def _pen(color: QColor, width: float = 2.0):
    from PySide6.QtGui import QPen
    pen = QPen(color, width, Qt.SolidLine, Qt.RoundCap, Qt.RoundJoin)
    return pen


def _draw_folder_open(p: QPainter, c: QColor) -> None:
    p.setPen(_pen(c, 1.9))
    p.setBrush(Qt.NoBrush)
    path = QPainterPath()
    path.moveTo(3, 7)
    path.lineTo(3, 18.5)
    path.lineTo(19.5, 18.5)
    path.lineTo(21.5, 10.5)
    path.lineTo(6.5, 10.5)
    path.lineTo(4.5, 18.5)
    p.drawPath(path)
    top = QPainterPath()
    top.moveTo(3, 7)
    top.lineTo(3, 5.5)
    top.lineTo(9.5, 5.5)
    top.lineTo(11.5, 7.5)
    top.lineTo(19, 7.5)
    top.lineTo(19, 10.5)
    p.drawPath(top)


def _draw_floppy_disk(p: QPainter, c: QColor) -> None:
    p.setPen(_pen(c, 1.9))
    p.setBrush(Qt.NoBrush)
    path = QPainterPath()
    path.moveTo(4, 4)
    path.lineTo(17, 4)
    path.lineTo(20, 7)
    path.lineTo(20, 20)
    path.lineTo(4, 20)
    path.closeSubpath()
    p.drawPath(path)
    p.drawRect(8, 4, 7, 5)
    p.drawRect(7, 13, 10, 7)


def _draw_rotate_left(p: QPainter, c: QColor) -> None:
    p.setPen(_pen(c, 2.0))
    p.setBrush(Qt.NoBrush)
    p.drawArc(5, 5, 14, 14, 150 * 16, -290 * 16)
    arrow = QPainterPath()
    arrow.moveTo(5, 5)
    arrow.lineTo(5, 10)
    arrow.lineTo(10, 10)
    p.drawPath(arrow)


def _draw_rotate_right(p: QPainter, c: QColor) -> None:
    p.setPen(_pen(c, 2.0))
    p.setBrush(Qt.NoBrush)
    p.drawArc(5, 5, 14, 14, 30 * 16, 290 * 16)
    arrow = QPainterPath()
    arrow.moveTo(19, 5)
    arrow.lineTo(19, 10)
    arrow.lineTo(14, 10)
    p.drawPath(arrow)


def _draw_arrow_left(p: QPainter, c: QColor) -> None:
    p.setPen(_pen(c, 2.1))
    p.drawLine(19, 12, 5, 12)
    path = QPainterPath()
    path.moveTo(11, 6)
    path.lineTo(5, 12)
    path.lineTo(11, 18)
    p.drawPath(path)


def _draw_arrow_right(p: QPainter, c: QColor) -> None:
    p.setPen(_pen(c, 2.1))
    p.drawLine(5, 12, 19, 12)
    path = QPainterPath()
    path.moveTo(13, 6)
    path.lineTo(19, 12)
    path.lineTo(13, 18)
    p.drawPath(path)


def _draw_undo(p: QPainter, c: QColor) -> None:
    p.setPen(_pen(c, 2.0))
    path = QPainterPath()
    path.moveTo(9, 7)
    path.lineTo(4, 11)
    path.lineTo(9, 15)
    p.drawPath(path)
    arc = QPainterPath()
    arc.moveTo(5, 11)
    arc.lineTo(15, 11)
    arc.cubicTo(19, 11, 20, 14, 20, 16)
    arc.cubicTo(20, 18, 18, 19, 15, 19)
    arc.lineTo(12, 19)
    p.drawPath(arc)


def _draw_redo(p: QPainter, c: QColor) -> None:
    p.setPen(_pen(c, 2.0))
    path = QPainterPath()
    path.moveTo(15, 7)
    path.lineTo(20, 11)
    path.lineTo(15, 15)
    p.drawPath(path)
    arc = QPainterPath()
    arc.moveTo(19, 11)
    arc.lineTo(9, 11)
    arc.cubicTo(5, 11, 4, 14, 4, 16)
    arc.cubicTo(4, 18, 6, 19, 9, 19)
    arc.lineTo(12, 19)
    p.drawPath(arc)


def _draw_eye(p: QPainter, c: QColor) -> None:
    p.setPen(_pen(c, 1.9))
    p.setBrush(Qt.NoBrush)
    path = QPainterPath()
    path.moveTo(2.5, 12)
    path.cubicTo(6, 6.5, 18, 6.5, 21.5, 12)
    path.cubicTo(18, 17.5, 6, 17.5, 2.5, 12)
    p.drawPath(path)
    p.drawEllipse(9.2, 9.2, 5.6, 5.6)


def _draw_copy(p: QPainter, c: QColor) -> None:
    p.setPen(_pen(c, 1.9))
    p.setBrush(Qt.NoBrush)
    p.drawRoundedRect(8, 8, 11, 12, 1.8, 1.8)
    back = QPainterPath()
    back.moveTo(6, 15)
    back.lineTo(5, 15)
    back.lineTo(5, 4)
    back.lineTo(15, 4)
    back.lineTo(15, 6)
    p.drawPath(back)


def _draw_pen(p: QPainter, c: QColor) -> None:
    p.setPen(_pen(c, 1.9))
    p.setBrush(Qt.NoBrush)
    path = QPainterPath()
    path.moveTo(4, 20)
    path.lineTo(8.5, 19)
    path.lineTo(19.5, 8)
    path.lineTo(16, 4.5)
    path.lineTo(5, 15.5)
    path.closeSubpath()
    p.drawPath(path)


def _draw_trash(p: QPainter, c: QColor) -> None:
    p.setPen(_pen(c, 1.9))
    p.setBrush(Qt.NoBrush)
    p.drawLine(4, 7, 20, 7)
    p.drawLine(9, 4, 15, 4)
    path = QPainterPath()
    path.moveTo(6, 7)
    path.lineTo(7, 20)
    path.lineTo(17, 20)
    path.lineTo(18, 7)
    p.drawPath(path)
    p.drawLine(10, 11, 10, 16.5)
    p.drawLine(14, 11, 14, 16.5)


def _draw_file_plus(p: QPainter, c: QColor) -> None:
    p.setPen(_pen(c, 1.8))
    p.setBrush(Qt.NoBrush)
    path = QPainterPath()
    path.moveTo(6, 3.5)
    path.lineTo(14.5, 3.5)
    path.lineTo(18.5, 7.5)
    path.lineTo(18.5, 20.5)
    path.lineTo(6, 20.5)
    path.closeSubpath()
    p.drawPath(path)
    p.drawLine(12, 11, 12, 17)
    p.drawLine(9, 14, 15, 14)


def _draw_arrows_swap(p: QPainter, c: QColor) -> None:
    p.setPen(_pen(c, 1.9))
    p.drawLine(5, 8, 19, 8)
    p.drawLine(15, 4.5, 19, 8)
    p.drawLine(15, 11.5, 19, 8)
    p.drawLine(19, 16, 5, 16)
    p.drawLine(9, 12.5, 5, 16)
    p.drawLine(9, 19.5, 5, 16)


def _draw_layer_group(p: QPainter, c: QColor) -> None:
    p.setPen(_pen(c, 1.8))
    p.setBrush(Qt.NoBrush)
    top = QPainterPath()
    top.moveTo(12, 4)
    top.lineTo(20, 8.5)
    top.lineTo(12, 13)
    top.lineTo(4, 8.5)
    top.closeSubpath()
    p.drawPath(top)
    mid = QPainterPath()
    mid.moveTo(4, 13)
    mid.lineTo(12, 17.5)
    mid.lineTo(20, 13)
    p.drawPath(mid)
    bot = QPainterPath()
    bot.moveTo(4, 17)
    bot.lineTo(12, 21)
    bot.lineTo(20, 17)
    p.drawPath(bot)


def _draw_arrow_up(p: QPainter, c: QColor) -> None:
    p.setPen(_pen(c, 2.0))
    p.drawLine(12, 19, 12, 5)
    path = QPainterPath()
    path.moveTo(6.5, 10.5)
    path.lineTo(12, 5)
    path.lineTo(17.5, 10.5)
    p.drawPath(path)


def _draw_angles_up(p: QPainter, c: QColor) -> None:
    p.setPen(_pen(c, 2.0))
    p1 = QPainterPath()
    p1.moveTo(6, 12)
    p1.lineTo(12, 6)
    p1.lineTo(18, 12)
    p.drawPath(p1)
    p2 = QPainterPath()
    p2.moveTo(6, 18)
    p2.lineTo(12, 12)
    p2.lineTo(18, 18)
    p.drawPath(p2)


def _draw_facebook(p: QPainter, c: QColor) -> None:
    """Font Awesome 標準圓形 Facebook 圖示（實心圓底＋鏤空 f）。"""
    p.setPen(Qt.NoPen)
    p.setBrush(c)
    p.drawEllipse(2.0, 2.0, 20.0, 20.0)

    # 使用 Clear 模式將標準 f 字形鏤空至圓形下緣
    p.save()
    p.setCompositionMode(QPainter.CompositionMode_Clear)
    p.setBrush(Qt.black)
    path = QPainterPath()
    path.moveTo(15.6, 8.2)
    path.lineTo(13.8, 8.2)
    path.cubicTo(13.2, 8.2, 13.0, 8.5, 13.0, 9.2)
    path.lineTo(13.0, 11.0)
    path.lineTo(15.5, 11.0)
    path.lineTo(15.1, 13.7)
    path.lineTo(13.0, 13.7)
    path.lineTo(13.0, 22.2)
    path.lineTo(10.3, 22.2)
    path.lineTo(10.3, 13.7)
    path.lineTo(8.3, 13.7)
    path.lineTo(8.3, 11.0)
    path.lineTo(10.3, 11.0)
    path.lineTo(10.3, 8.8)
    path.cubicTo(10.3, 6.7, 11.5, 5.5, 13.6, 5.5)
    path.cubicTo(14.5, 5.5, 15.2, 5.6, 15.6, 5.7)
    path.closeSubpath()
    p.drawPath(path)
    p.restore()


def _draw_minus(p: QPainter, c: QColor) -> None:
    p.setPen(_pen(c, 2.0))
    p.drawLine(6, 12, 18, 12)


def _draw_plus(p: QPainter, c: QColor) -> None:
    p.setPen(_pen(c, 2.0))
    p.drawLine(6, 12, 18, 12)
    p.drawLine(12, 6, 12, 18)


def _draw_chevron_down(p: QPainter, c: QColor) -> None:
    p.setPen(_pen(c, 2.0))
    path = QPainterPath()
    path.moveTo(6.5, 9.5)
    path.lineTo(12, 15)
    path.lineTo(17.5, 9.5)
    p.drawPath(path)


_ICON_REGISTRY = {
    "folder-open": _draw_folder_open,
    "floppy-disk": _draw_floppy_disk,
    "rotate-left": _draw_rotate_left,
    "rotate-right": _draw_rotate_right,
    "arrow-left": _draw_arrow_left,
    "arrow-right": _draw_arrow_right,
    "undo": _draw_undo,
    "redo": _draw_redo,
    "eye": _draw_eye,
    "copy": _draw_copy,
    "pen": _draw_pen,
    "trash": _draw_trash,
    "file-plus": _draw_file_plus,
    "arrows-swap": _draw_arrows_swap,
    "layer-group": _draw_layer_group,
    "arrow-up": _draw_arrow_up,
    "angles-up": _draw_angles_up,
    "facebook": _draw_facebook,
    "minus": _draw_minus,
    "plus": _draw_plus,
    "chevron-down": _draw_chevron_down,
}

_ICON_CACHE: Dict[Tuple[str, str, int], QIcon] = {}


def fa_icon(name: str, color: str = "#334155", size: int = 15) -> QIcon:
    """取得 Font Awesome 風格的單色向量 QIcon（含快取）。"""
    key = (name, color, size)
    cached = _ICON_CACHE.get(key)
    if cached is not None:
        return cached
    fn = _ICON_REGISTRY.get(name)
    if fn is None:
        return QIcon()
    icon = _make_icon(fn, color=color, size=size)
    _ICON_CACHE[key] = icon
    return icon
