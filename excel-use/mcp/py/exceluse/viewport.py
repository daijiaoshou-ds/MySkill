# -*- coding: utf-8 -*-
"""视窗：把表格的一段渲染成"带标尺的图片"，并给出像素与单元格的对应关系。

设计上刻意不做任何结构识别：
  - 不判断哪一行是表头，不识别合并块，不猜小计行
  - 只负责：选一块区域 -> 渲染 -> 标上行列座标 -> 告诉你每行每列在图上占多少像素
结构从图里读出来，是模型自己的事。
"""
from __future__ import annotations

import json
import pathlib
import re
from copy import copy

from PIL import Image, ImageDraw, ImageFont

from . import com
from . import render as fast_render
from .sheetfast import FastBook

# openpyxl 只有在走 COM 后端时才用得上（导入一次约 0.4s，还连带 numpy）。
# 快速路径完全不碰它，所以做成按需加载——见 _need_openpyxl()。
load_workbook = None
get_column_letter = None
range_boundaries = None


def _need_openpyxl() -> None:
    """走 COM 后端前把 openpyxl 的符号补进本模块的全局。"""
    global load_workbook, get_column_letter, range_boundaries
    if load_workbook is not None:
        return
    from openpyxl import load_workbook as _lw
    from openpyxl.utils import get_column_letter as _gcl, range_boundaries as _rb
    load_workbook, get_column_letter, range_boundaries = _lw, _gcl, _rb

PX_PER_PT = 1.897          # 与 render.py 同一实测值：导出图 1.897 px/point
DEFAULT_ROW_PT = 15.0
GUTTER_LEFT = 46
GUTTER_TOP = 48
PAD = 4


# ---------------------------------------------------------------- geometry

def _row_heights(ws, r1: int, r2: int):
    default = DEFAULT_ROW_PT
    try:
        if ws.sheet_format and ws.sheet_format.defaultRowHeight:
            default = float(ws.sheet_format.defaultRowHeight)
    except Exception:
        pass
    heights, hidden = [], []
    for r in range(r1, r2 + 1):
        dim = ws.row_dimensions.get(r)
        h = float(dim.height) if dim is not None and dim.height else default
        if dim is not None and dim.hidden:
            hidden.append(r)
        heights.append(h)
    return heights, hidden


def _col_widths(ws, c1: int, c2: int):
    default = 8.43
    widths, hidden = [], []
    for c in range(c1, c2 + 1):
        letter = get_column_letter(c)
        dim = ws.column_dimensions.get(letter)
        w = float(dim.width) if dim is not None and dim.width else default
        if dim is not None and dim.hidden:
            hidden.append(letter)
        widths.append(w)
    return widths, hidden


def _width_pt(w_chars: float) -> float:
    """Excel 列宽（字符数）-> point。近似 7px/字符 + 5px 边距，按 96dpi 折算。"""
    return (w_chars * 7.0 + 5.0) * 0.75


def _bands(sizes, total_pt, img_px, hidden_idx):
    """把每个行/列在图上占据的像素区间算出来；用图片实际尺寸校准缩放。"""
    scale = img_px / total_pt if total_pt else 1.0
    bands, acc = [], 0.0
    for i, s in enumerate(sizes):
        start = acc
        acc += s
        if i in hidden_idx:
            bands.append(None)
            continue
        bands.append((start * scale, acc * scale))
    return bands, scale


# ---------------------------------------------------------------- rendering

CJK_FONT_CANDIDATES = [
    ("C:/Windows/Fonts/msyh.ttc", 0),
    ("C:/Windows/Fonts/msyh.ttf", 0),
    ("C:/Windows/Fonts/simhei.ttf", 0),
    ("C:/Windows/Fonts/simsun.ttc", 0),
    ("/System/Library/Fonts/PingFang.ttc", 0),
    ("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf", 0),
]


def _font(size: int):
    """带中文字形的字体；找不到就退回 PIL 内置字体（英文/数字仍可读）。"""
    for path, index in CJK_FONT_CANDIDATES:
        try:
            return ImageFont.truetype(path, size, index=index)
        except Exception:
            continue
    try:
        return ImageFont.load_default(size=size)
    except TypeError:
        return ImageFont.load_default()


def _compose(img_path, row_bands, col_bands, r1, c1, title: str, sub: str):
    src = Image.open(img_path).convert("RGB")
    gutter_fill = (242, 242, 242)
    line_color = (196, 196, 196)
    text_color = (60, 60, 60)

    w = GUTTER_LEFT + src.width + PAD
    h = GUTTER_TOP + src.height + PAD
    canvas = Image.new("RGB", (w, h), (255, 255, 255))
    canvas.paste(src, (GUTTER_LEFT, GUTTER_TOP))

    d = ImageDraw.Draw(canvas)
    f_row = _font(11)
    f_col = _font(11)

    # 先铺两条留白，再画标题（顺序反了会把标题左端盖掉）
    d.rectangle([0, 0, GUTTER_LEFT - 1, h], fill=gutter_fill)
    d.rectangle([0, 0, w, GUTTER_TOP - 1], fill=gutter_fill)

    # 行号标尺（只在左侧留白里画，绝不盖住单元格内容）
    for i, band in enumerate(row_bands):
        if band is None:
            continue
        y0, y1 = band
        d.line([GUTTER_LEFT - 4, GUTTER_TOP + y0, GUTTER_LEFT - 1, GUTTER_TOP + y0], fill=line_color)
        if y1 - y0 >= 9:
            label = str(r1 + i)
            tw = d.textlength(label, font=f_row)
            d.text((GUTTER_LEFT - 7 - tw, GUTTER_TOP + (y0 + y1) / 2 - 6), label,
                   font=f_row, fill=text_color)

    for j, band in enumerate(col_bands):
        if band is None:
            continue
        x0, x1 = band
        d.line([GUTTER_LEFT + x0, GUTTER_TOP - 3, GUTTER_LEFT + x0, GUTTER_TOP - 1], fill=line_color)
        if x1 - x0 >= 10:
            label = get_column_letter(c1 + j)
            tw = d.textlength(label, font=f_col)
            d.text((GUTTER_LEFT + (x0 + x1) / 2 - tw / 2, GUTTER_TOP - 16), label,
                   font=f_col, fill=text_color)

    d.rectangle([GUTTER_LEFT - 1, GUTTER_TOP - 1, GUTTER_LEFT + src.width, GUTTER_TOP + src.height],
                outline=(120, 120, 120))
    d.text((6, 3), title[:90], font=_font(11), fill=text_color)
    d.text((6, 22), sub[:110], font=_font(11), fill=(120, 120, 120))
    return canvas


def _plan_pages(heights, max_px: int, overlap: int):
    """按像素预算切页；每页最多 max_px 高，页间重叠 overlap 行。"""
    pages, cur, cur_px = [], [], 0.0
    px = [h * PX_PER_PT for h in heights]
    start = 0
    n = len(heights)
    while start < n:
        cur, cur_px, i = [], 0.0, start
        while i < n and (cur_px + px[i] <= max_px or not cur):
            cur.append(i)
            cur_px += px[i]
            i += 1
        pages.append((start, start + len(cur) - 1))
        if i >= n:
            break
        start = max(i - overlap, start + 1)
    return pages


# ---------------------------------------------------------------- overlays

OVERLAY_FILL = {
    "formula": ("FFE9A8", ),      # 公式格：淡黄
}


def _apply_formula_overlay(src: pathlib.Path, dst: pathlib.Path) -> int:
    """把含公式的单元格涂成淡黄，存成渲染用的临时副本（原文件不动）。"""
    wb = load_workbook(src, data_only=False)
    from openpyxl.styles import PatternFill
    n = 0
    fill = PatternFill("solid", fgColor="FFE9A8")
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                if cell.data_type == "f":
                    cell.fill = fill
                    n += 1
    wb.save(dst)
    return n


# ---------------------------------------------------------------- public API

def look(file: str, sheet: str, region: str | None = None, mode: str = "auto",
         max_px: int = 1400, overlap: int = 2, scale: float = 1.0,
         overlay: str | None = None, outdir: str | None = None,
         page: int | None = None, engine: str = "fast",
         gridlines: bool = True, max_col_px: int = 1500,
         page_col: int | None = None) -> dict:
    """渲染一段区域，返回图片路径 + 像素/坐标对照 + 分页信息。

    engine="fast"（默认）：自己画，不开 Excel。5 万行的表看一页 ~0.2s。
    engine="com"：走真 Excel 的 CopyPicture，慢但与原版逐像素一致，作为回退与对拍基准。
    page 翻纵向，page_col 翻横向（宽表）。
    """
    if engine == "fast":
        with FastBook(file) as book:
            return fast_render.render_page(
                book, sheet, region=region, page=page, max_px=max_px, scale=scale,
                overlay=overlay, gridlines=gridlines, outdir=outdir,
                max_col_px=max_col_px, page_col=page_col)

    _need_openpyxl()
    file_p = pathlib.Path(file)
    wb = load_workbook(file_p, data_only=False)
    if sheet not in wb.sheetnames:
        raise ValueError(f"no sheet {sheet!r}; have {wb.sheetnames}")
    ws = wb[sheet]
    sheet_index = wb.sheetnames.index(sheet) + 1

    if region is None:
        region = ws.dimensions if ws.max_row > 1 else f"A1:{get_column_letter(max(ws.max_column,1))}{max(ws.max_row,1)}"
    c1, r1, c2, r2 = range_boundaries(region)
    r1 = max(r1, 1); c1 = max(c1, 1)

    heights, hidden_rows = _row_heights(ws, r1, r2)
    widths, hidden_cols = _col_widths(ws, c1, c2)
    height_pt = sum(heights)
    width_pt = sum(_width_pt(w) for w in widths)

    # 分页
    pages = _plan_pages(heights, int(max_px / max(scale, 1e-6)), overlap) if mode != "single" else [(0, len(heights) - 1)]
    total_pages = len(pages)
    idx = 0 if page is None else max(1, min(page, total_pages)) - 1
    s_idx, e_idx = pages[idx]
    pr1, pr2 = r1 + s_idx, r1 + e_idx
    sub_h = heights[s_idx:e_idx + 1]
    sub_hidden = {i - s_idx for i in range(s_idx, e_idx + 1) if r1 + i in hidden_rows}
    sub_hidden |= {i - s_idx for i in range(s_idx, e_idx + 1) if (r1 + i) in hidden_rows}
    sub_hidden = {i for i in sub_hidden if 0 <= i < len(sub_h)}

    region_used = f"{get_column_letter(c1)}{pr1}:{get_column_letter(c2)}{pr2}"

    # 渲染源（含 overlay 时先做临时副本）
    src = file_p
    overlay_note = ""
    tmp_overlay = None
    if overlay == "formula":
        tmp_overlay = com.workdir() / "overlay.xlsx"
        n = _apply_formula_overlay(file_p, tmp_overlay)
        src = tmp_overlay
        overlay_note = f"淡黄底 = 含公式的格子（{n} 个）"

    out_dir = pathlib.Path(outdir or (com.workdir() / "shots"))
    out_dir.mkdir(parents=True, exist_ok=True)
    safe = f"s{sheet_index}_" + re.sub(r"[^0-9A-Za-z]+", "-",
                                       f"{region_used}_{overlay or 'plain'}").strip("-")
    png_name = f"{safe}_p{idx + 1}of{total_pages}.png"
    rendered = com.render([{"file": src, "sheet_index": sheet_index,
                            "region": region_used, "png": png_name}])[0]

    img = Image.open(rendered["path"])
    row_bands, rscale = _bands(sub_h, sum(sub_h), img.height, sub_hidden)
    col_bands, cscale = _bands([_width_pt(w) for w in widths], width_pt, img.width, set())

    title = f"{file_p.name} / {sheet} / {region_used}"
    sub = f"第 {idx + 1}/{total_pages} 页 · 行 {pr1}-{pr2} · 列 {get_column_letter(c1)}-{get_column_letter(c2)}"
    if overlay_note:
        sub += f" · {overlay_note}"

    final = _compose(rendered["path"], row_bands, col_bands, pr1, c1, title, sub)
    if scale != 1.0:
        final = final.resize((int(final.width * scale), int(final.height * scale)), Image.LANCZOS)

    final_path = out_dir / png_name
    final.save(final_path)

    meta = {
        "image": str(final_path),
        "file": str(file_p),
        "sheet": sheet,
        "region_requested": region,
        "region_rendered": region_used,
        "page": {"index": idx + 1, "count": total_pages,
                 "rows": [pr1, pr2],
                 "note": (None if total_pages == 1 else
                          (f"共 {total_pages} 页；下一页用 page={idx + 2}"
                           if idx + 1 < total_pages
                           else f"共 {total_pages} 页；本页是最后一页"))},
        "pixels": {"width": final.width, "height": final.height, "px_per_point": round(rscale, 4)},
        "rows": {"first": pr1, "last": pr2, "count": len(sub_h),
                 "y_offsets": [round(b[0], 1) if b else None for b in row_bands],
                 "heights": [round(h, 2) for h in sub_h]},
        "cols": {"first": get_column_letter(c1), "last": get_column_letter(c2),
                 "x_offsets": [round(b[0], 1) if b else None for b in col_bands],
                 "width_pt": [round(_width_pt(w), 2) for w in widths]},
        "hidden_rows": hidden_rows,
        "hidden_cols": hidden_cols,
        "overlay": overlay,
        "scale": scale,
    }
    return meta


def overview(file: str, sheet: str, target_px: int = 1450, max_h: int = 1500,
             overlay: str | None = None, outdir: str | None = None,
             engine: str = "fast", rows: int = 60,
             region: str | None = None) -> dict:
    """头部缩略：横向压到 target_px，纵向按比例。只为拿"结构长相"，默认只画前 rows 行。"""
    if engine == "fast":
        with FastBook(file) as book:
            meta = fast_render.render_overview(book, sheet, target_px=target_px,
                                               max_h=max_h, overlay=overlay, outdir=outdir,
                                               max_rows=rows, region=region)
        meta["px_per_row"] = meta.get("px_per_row", 0)
        return meta

    file_p = pathlib.Path(file)
    wb = load_workbook(file_p, data_only=False)
    ws = wb[sheet]
    c1, r1, c2, r2 = range_boundaries(ws.dimensions)
    heights, _ = _row_heights(ws, r1, r2)
    widths, _ = _col_widths(ws, c1, c2)
    height_pt = sum(heights)
    width_pt = sum(_width_pt(w) for w in widths)

    region = f"{get_column_letter(c1)}{r1}:{get_column_letter(c2)}{r2}"
    src = file_p
    overlay_note = ""
    if overlay == "formula":
        tmp = com.workdir() / "overlay_ov.xlsx"
        n = _apply_formula_overlay(file_p, tmp)
        src = tmp
        overlay_note = f"淡黄底 = 含公式的格子（{n} 个）"

    out_dir = pathlib.Path(outdir or (com.workdir() / "shots"))
    out_dir.mkdir(parents=True, exist_ok=True)
    sheet_index = wb.sheetnames.index(sheet) + 1
    rendered = com.render([{"file": src, "sheet_index": sheet_index,
                            "region": region, "png": "overview.png"}])[0]

    img = Image.open(rendered["path"])
    factor = min(target_px / max(img.width, 1), max_h / max(img.height, 1))
    small = img.resize((max(1, int(img.width * factor)), max(1, int(img.height * factor))), Image.LANCZOS)

    canvas = Image.new("RGB", (small.width + GUTTER_LEFT + PAD, small.height + GUTTER_TOP + PAD), (255, 255, 255))
    canvas.paste(small, (GUTTER_LEFT, GUTTER_TOP))
    d = ImageDraw.Draw(canvas)
    d.rectangle([0, 0, canvas.width, GUTTER_TOP - 1], fill=(242, 242, 242))
    d.rectangle([0, 0, GUTTER_LEFT - 1, canvas.height], fill=(242, 242, 242))
    d.text((6, 3), f"{file_p.name} / {sheet}", font=_font(11), fill=(60, 60, 60))
    d.text((6, 22), overlay_note or "整表概览（字不可读，只用来看布局）", font=_font(11), fill=(120, 120, 120))
    d.text((6, GUTTER_TOP + 2), str(r1), font=_font(11), fill=(60, 60, 60))
    d.rectangle([GUTTER_LEFT - 1, GUTTER_TOP - 1, GUTTER_LEFT + small.width, GUTTER_TOP + small.height],
                outline=(120, 120, 120))

    sheet_index = wb.sheetnames.index(sheet) + 1
    out_path = out_dir / f"s{sheet_index}_overview_{overlay or 'plain'}.png"
    canvas.save(out_path)
    return {
        "image": str(out_path), "region": region,
        "pixels": {"width": canvas.width, "height": canvas.height},
        "px_per_row": round(small.height / max(len(heights), 1), 2),
        "note": "整表缩略：用来判断表从哪开始、哪块是标题、哪块是明细、有没有合并块",
    }
