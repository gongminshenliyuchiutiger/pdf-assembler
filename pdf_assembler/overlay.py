"""頁碼與浮水印疊加引擎（支援多字體快取、直式/橫式排版、旋轉座標轉換與透明度）。"""

from __future__ import annotations

import os
from typing import Dict, List, Optional, Tuple

import fitz

from .models import OverlaySettings

# 內建顏色對應表 (RGB 0~1)
OVERLAY_COLORS: Dict[str, Tuple[float, float, float]] = {
    "Black": (0.0, 0.0, 0.0),
    "White": (1.0, 1.0, 1.0),
    "Red": (0.85, 0.12, 0.12),
    "Blue": (0.05, 0.35, 0.85),
    "Gray": (0.45, 0.45, 0.45),
    "Green": (0.10, 0.55, 0.25),
}

# 9 宮格位置選項（繁體中文直覺標示，同時向下相容英文鍵值）
OVERLAY_POSITIONS = [
    "右下",
    "中下",
    "左下",
    "右上",
    "中上",
    "左上",
    "右中",
    "正中",
    "左中",
]

_POS_ALIAS_MAP = {
    "右下": "Bottom-Right",
    "中下": "Bottom-Center",
    "左下": "Bottom-Left",
    "右上": "Top-Right",
    "中上": "Top-Center",
    "左上": "Top-Left",
    "右中": "Middle-Right",
    "正中": "Middle-Center",
    "左中": "Middle-Left",
}

# 文字方向選項
OVERLAY_ORIENTATIONS = ["橫式", "直式"]

# 系統字體候選清單：(顯示名稱, 檔案路徑)
_SYSTEM_FONT_CANDIDATES: List[Tuple[str, str]] = [
    ("微軟正黑體", "C:/Windows/Fonts/msjh.ttc"),
    ("微軟正黑體 (粗體)", "C:/Windows/Fonts/msjhbd.ttc"),
    ("標楷體", "C:/Windows/Fonts/kaiu.ttf"),
    ("細明體", "C:/Windows/Fonts/mingliu.ttc"),
    ("微軟雅黑", "C:/Windows/Fonts/msyh.ttc"),
    ("宋體", "C:/Windows/Fonts/simsun.ttc"),
    ("Arial", "C:/Windows/Fonts/arial.ttf"),
    ("Times New Roman", "C:/Windows/Fonts/times.ttf"),
]

_available_fonts_cache: Optional[Dict[str, str]] = None
_loaded_font_objects: Dict[str, fitz.Font] = {}


def get_available_fonts() -> Dict[str, str]:
    """掃描並快取系統中實際存在的字體清單 {顯示名稱: 檔案路徑}。"""
    global _available_fonts_cache
    if _available_fonts_cache is not None:
        return _available_fonts_cache

    found: Dict[str, str] = {}
    for display_name, path in _SYSTEM_FONT_CANDIDATES:
        if os.path.exists(path):
            found[display_name] = path

    _available_fonts_cache = found
    return found


def resolve_font_by_name(font_name: str) -> Tuple[Optional[fitz.Font], Optional[str], str]:
    """依據顯示名稱取得快取的 (fitz.Font, font_path, pdf_font_alias)。"""
    available = get_available_fonts()
    path = available.get(font_name)
    if path is None and available:
        # 若指定字體不存在，回退至第一個可用系統字體
        font_name, path = next(iter(available.items()))

    if not path:
        return None, None, "china-ts"

    font_obj = _loaded_font_objects.get(path)
    if font_obj is None:
        try:
            font_obj = fitz.Font(fontfile=path)
            _loaded_font_objects[path] = font_obj
        except Exception:
            return None, None, "china-ts"

    # 依據檔名產生穩定的英數字體別名，供 PDF 內嵌資源表識別
    stem = os.path.splitext(os.path.basename(path))[0].lower()
    alias = f"cjk_{stem}"
    return font_obj, path, alias


def format_overlay_text(
    template: str,
    page_index_1based: int,
    total_pages: int,
    page_name: str,
    start_number: int = 1,
) -> str:
    """替換樣板中的佔位符變數。"""
    display_num = page_index_1based + (start_number - 1)
    display_total = total_pages + (start_number - 1)
    return (
        template.replace("{n}", str(display_num))
        .replace("{total}", str(display_total))
        .replace("{name}", str(page_name))
    )


def _measure_text(font: Optional[fitz.Font], text: str, size: int) -> float:
    if font is not None:
        return float(font.text_length(text, fontsize=size))
    return float(sum(size if ord(c) > 255 else size * 0.5 for c in text))


def apply_overlay_to_page(
    page: fitz.Page,
    settings: OverlaySettings,
    page_index_1based: int,
    total_pages: int,
    page_name: str,
) -> None:
    """將頁碼或浮水印文字（支援橫式與直式）精準繪製到已套用旋轉的 PDF 頁面上。"""
    if not settings.enabled:
        return

    template = (settings.text or "").strip()
    if not template:
        return

    text = format_overlay_text(
        template=template,
        page_index_1based=page_index_1based,
        total_pages=total_pages,
        page_name=page_name,
        start_number=settings.start_number,
    )
    if not text:
        return

    rgb = OVERLAY_COLORS.get(settings.color, (0.0, 0.0, 0.0))
    size = max(6, int(settings.size))
    margin = max(0, int(settings.margin))
    opacity = max(0.05, min(1.0, float(settings.opacity)))
    pos_raw = settings.pos or "Bottom-Right"
    pos = _POS_ALIAS_MAP.get(pos_raw, pos_raw)
    orientation = settings.orientation or "橫式"

    font, font_path, font_alias = resolve_font_by_name(settings.font_name)

    rect = page.rect
    w = rect.width
    h = rect.height
    mat = page.derotation_matrix
    text_rot = page.rotation

    insert_kwargs = {
        "fontsize": size,
        "color": rgb,
        "rotate": text_rot,
        "fill_opacity": opacity,
    }
    if font_path:
        insert_kwargs["fontfile"] = font_path
        insert_kwargs["fontname"] = font_alias
    else:
        insert_kwargs["fontname"] = "china-ts"

    if orientation == "直式":
        # 直式排版：逐字由上往下排列，每個字元水平置中於文字欄內
        chars = list(text)
        line_step = size * 1.15
        char_widths = [_measure_text(font, ch, size) for ch in chars]
        col_width = max(char_widths) if char_widths else float(size)
        total_height = line_step * len(chars)

        if "Left" in pos:
            col_left = float(margin)
        elif "Right" in pos:
            col_left = w - margin - col_width
        else:
            col_left = (w - col_width) / 2.0

        if "Top" in pos:
            start_y = margin + size
        elif "Bottom" in pos:
            start_y = h - margin - total_height + size
        else:
            start_y = (h - total_height) / 2.0 + size

        col_left = max(2.0, min(col_left, max(2.0, w - col_width - 2.0)))
        start_y = max(float(size), min(start_y, max(float(size), h - 2.0)))

        for idx, (ch, ch_w) in enumerate(zip(chars, char_widths)):
            vx = col_left + (col_width - ch_w) / 2.0
            vy = start_y + idx * line_step
            if vy > h - 2.0:
                break
            p_phys = fitz.Point(vx, vy) * mat
            page.insert_text(p_phys, ch, **insert_kwargs)
        return

    # 橫式排版
    if "Top" in pos:
        vy = margin + size
    elif "Bottom" in pos:
        vy = h - margin
    else:
        vy = (h / 2.0) + (size * 0.35)

    if "Left" in pos:
        vx = float(margin)
        align = 0
    elif "Right" in pos:
        vx = w - margin
        align = 2
    else:
        vx = w / 2.0
        align = 1

    text_width = _measure_text(font, text, size)
    if align == 2:
        vx -= text_width
    elif align == 1:
        vx -= text_width / 2.0

    vx = max(2.0, min(vx, max(2.0, w - 2.0)))
    vy = max(float(size), min(vy, max(float(size), h - 2.0)))

    p_phys = fitz.Point(vx, vy) * mat
    page.insert_text(p_phys, text, **insert_kwargs)
