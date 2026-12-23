# -*- coding: utf-8 -*-
"""render：自己把一段表格画成 PNG，不开 Excel。

为什么要自己画：COM 那条路每次要冷启一个 Excel（实测 5~6s），
而格子里的东西——边框、填充、字体、字号、颜色、合并、对齐、数字格式——
全都原样存在 xlsx 里，本来就不需要问 Excel。

图给的是"这表长什么样"：谁和谁合并了、哪块有底色、哪行是粗体小计、
哪列金额挤成了 ######、哪些格是公式。这些都在像素上，不靠语义识别。
"""
from __future__ import annotations

import pathlib
import re
from functools import lru_cache

from PIL import Image, ImageDraw, ImageFont

from .numfmt import display_text_ex
from .sheetfast import Cell, Xf, col_letter, split_ref

PX_PER_PT = 1.897          # 实测 Excel CopyPicture 导出为 1.897 px/point（约 137 dpi）
GUTTER_LEFT = 46
GUTTER_TOP = 48
PAD = 4
CELL_PAD = 4               # 单元格内左右留白（约 2pt）
GRID_COLOR = (216, 216, 216)
FORMULA_FILL = "FFE9A8"

FONT_FILES = {
    "宋体": ["simsun.ttc"],
    "simsun": ["simsun.ttc"],
    "新宋体": ["simsun.ttc"],
    "黑体": ["simhei.ttf"],
    "simhei": ["simhei.ttf"],
    "微软雅黑": ["msyh.ttc"],
    "microsoft yahei": ["msyh.ttc"],
    "等线": ["Deng.ttf", "msyh.ttc"],
    "楷体": ["simkai.ttf", "simsun.ttc"],
    "仿宋": ["simfang.ttf", "simsun.ttc"],
    "calibri": ["calibri.ttf", "segoeui.ttf", "arial.ttf"],
    "arial": ["arial.ttf"],
}
FALLBACK_FONTS = ["msyh.ttc", "simsun.ttc", "simhei.ttf", "arial.ttf"]

# 这些字体本身带像样的拉丁字形，数字也用它；其余（Calibri/Arial/未知名）
# 遇到纯 ASCII 内容就换拉丁字体，否则数字宽度会被中文字体撑大，列宽对不上。
CJK_FONT_NAMES = {"宋体", "simsun", "新宋体", "黑体", "simhei", "微软雅黑",
                  "microsoft yahei", "等线", "楷体", "仿宋"}

# 边框样式 -> (线宽px, 是否双线)
BORDER_STYLE = {
    "thin": (1, False), "hair": (1, False), "medium": (2, False), "thick": (3, False),
    "double": (1, True), "dotted": (1, False), "dashed": (1, False),
    "dashDot": (1, False), "dashDotDot": (1, False),
    "mediumDashed": (2, False), "mediumDashDot": (2, False),
    "mediumDashDotDot": (2, False), "slantDashDot": (1, False),
}


# ---------------------------------------------------------------- 字体

def _font_dir() -> pathlib.Path:
    return pathlib.Path("C:/Windows/Fonts")


@lru_cache(maxsize=256)
def _load_font(name: str, px: int) -> ImageFont.FreeTypeFont:
    key = (name or "").strip().lower()
    for fname in FONT_FILES.get(key, []) + FALLBACK_FONTS:
        path = _font_dir() / fname
        if path.exists():
            try:
                return ImageFont.truetype(str(path), px)
            except OSError:
                continue
    try:
        return ImageFont.load_default(size=px)
    except TypeError:
        return ImageFont.load_default()


_EXT_LATIN = re.compile(r"[\u0100-\u2e7f]")


def _pick_font(font_name: str, px: int, text: str):
    """按内容选字体。

    表里声明的常是 Calibri/Arial，它们没有中文字形——直接拿去画中文会得到
    一排缺字符方框。所以：内容含中文 → 必须落在带中文字形的字体上（声明的是
    中文字体就用它，否则退回微软雅黑）；纯 ASCII → 用声明的拉丁字体，
    数字宽度才跟 Excel 对得上。

    还有一层：**宋体没有越南语的声调字**（Ổ Ầ Ấ Ậ Ẩ 实测全缺）。越南子公司的
    供应商名是 "CÔNG TY CỔ PHẦN..."，用宋体画出来声调位置是空白，
    看上去像数据被吞了。带拉丁扩展的内容一律走微软雅黑（中文与越南语都覆盖）。
    """
    key = (font_name or "").strip().lower()
    if _EXT_LATIN.search(text):
        return _load_font("微软雅黑", px)
    has_cjk = any(ord(ch) > 0x2E7F for ch in text)
    if has_cjk:
        return _load_font(font_name if key in CJK_FONT_NAMES else "微软雅黑", px)
    if key in CJK_FONT_NAMES:
        return _load_font(font_name, px)
    return _load_font(key or "calibri", px)


COL_PX = 1.508             # 列宽（字符数）-> 像素：实测拟合，逐列误差 0


def _col_px(width: float) -> int:
    """列宽换算。实测与 Excel 导出逐列相差 ≤1px。"""
    return int((width * 7 + 5) * COL_PX + 0.5)


def _rgb(hex6: str | None, default=(0, 0, 0)) -> tuple[int, int, int]:
    if not hex6 or len(hex6) < 6:
        return default
    try:
        return tuple(int(hex6[i:i + 2], 16) for i in (0, 2, 4))  # type: ignore[return-value]
    except ValueError:
        return default


# ---------------------------------------------------------------- 分页

def plan_pages(heights_px: list[float], max_px: int, overlap: int = 2) -> list[tuple[int, int]]:
    pages, start, n = [], 0, len(heights_px)
    while start < n:
        cur, cur_px, i = 0.0, 0.0, start
        while i < n and (cur_px + heights_px[i] <= max_px or cur == 0):
            cur += 1
            cur_px += heights_px[i]
            i += 1
        pages.append((start, start + int(cur) - 1))
        if i >= n:
            break
        start = max(i - overlap, start + 1)
    return pages


# ---------------------------------------------------------------- 排版

def _text_width(draw: ImageDraw.ImageDraw, s: str, font, bold: bool) -> float:
    return draw.textlength(s, font=font) + (2 if bold else 0)


def _wrap(draw, text: str, font, max_w: float, bold: bool) -> list[str]:
    out = []
    for para in text.split("\n"):
        if not para:
            out.append("")
            continue
        cur = ""
        for ch in para:
            cand = cur + ch
            if _text_width(draw, cand, font, bold) <= max_w or not cur:
                cur = cand
            else:
                out.append(cur)
                cur = ch
        out.append(cur)
    return out


def _fit(draw, text: str, font, max_w: float, bold: bool) -> str:
    if _text_width(draw, text, font, bold) <= max_w:
        return text
    cur = ""
    for ch in text:
        if _text_width(draw, cur + ch, font, bold) > max_w:
            break
        cur += ch
    return cur


class _Unit:
    """一个要画的东西：普通格，或一个合并块。"""
    __slots__ = ("r", "c", "r2", "c2", "xf", "cell", "rect", "covered")

    def __init__(self, r, c, r2, c2, xf, cell, rect, covered=False):
        self.r, self.c, self.r2, self.c2 = r, c, r2, c2
        self.xf, self.cell, self.rect = xf, cell, rect
        self.covered = covered


def _build_units(scan, sh, pr1, pr2, c1, c2, col_x, row_y, col_w, row_h):
    cells: dict[tuple[int, int], Cell] = scan["cells"]
    covered: dict[tuple[int, int], tuple[int, int]] = {}
    union: dict[tuple[int, int], tuple[int, int, int, int]] = {}
    for mr1, mc1, mr2, mc2 in scan["merges"]:
        if mr2 < pr1 or mr1 > pr2 or mc2 < c1 or mc1 > c2:
            continue
        union[(mr1, mc1)] = (mr1, mc1, mr2, mc2)
        for r in range(max(mr1, pr1), min(mr2, pr1 + len(row_y) - 1) + 1):
            for c in range(max(mc1, c1), min(mc2, c1 + len(col_x) - 1) + 1):
                covered[(r, c)] = (mr1, mc1)

    units: list[_Unit] = []
    for r in sorted(row_y):
        for c in sorted(col_x):
            if (r, c) in covered and covered[(r, c)] != (r, c):
                continue
            r2, c2u = union.get((r, c), (r, c, r, c))[2:]
            x0, y0 = col_x[c], row_y[r]
            w = sum(col_w.get(cc, 0) for cc in range(c, c2u + 1))
            h = sum(row_h.get(rr, 0) for rr in range(r, r2 + 1))
            if w <= 0 or h <= 0:
                continue
            cell = cells.get((r, c))
            style = cell.style if cell is not None else scan["rows"].get(r, {}).get("style", 0)
            units.append(_Unit(r, c, r2, c2u, sh.xf(style), cell, (x0, y0, w, h)))
    return units


def _hline(d, x0, y0, x1, width, rgb, double=False):
    if double:
        d.line([(x0, y0), (x1, y0)], fill=rgb, width=1)
        d.line([(x0, y0 + 2), (x1, y0 + 2)], fill=rgb, width=1)
    else:
        d.line([(x0, y0), (x1, y0)], fill=rgb, width=width)


def _vline(d, x0, y0, y1, width, rgb, double=False):
    if double:
        d.line([(x0, y0), (x0, y1)], fill=rgb, width=1)
        d.line([(x0 + 2, y0), (x0 + 2, y1)], fill=rgb, width=1)
    else:
        d.line([(x0, y0), (x0, y1)], fill=rgb, width=width)


def _paint(d, units: list[_Unit], overlay: str | None, gridlines: bool, px_per_pt: float):
    # 1) 底色
    for u in units:
        fill = u.xf.fill
        if overlay == "formula" and u.cell is not None and u.cell.is_formula:
            fill = FORMULA_FILL
        if fill:
            x, y, w, h = u.rect
            d.rectangle([x, y, x + w - 1, y + h - 1], fill=_rgb(fill))

    # 2) 网格线（Excel 屏幕默认有；CopyPicture 没有，这边补上，肉眼更像打开的样子）
    if gridlines:
        for u in units:
            x, y, w, h = u.rect
            d.line([(x, y), (x + w, y)], fill=GRID_COLOR, width=1)
            d.line([(x, y), (x, y + h)], fill=GRID_COLOR, width=1)

    # 3) 边框
    for u in units:
        x, y, w, h = u.rect
        sides = u.xf.border
        for side, horiz, pos in (
            (sides.top, True, y),
            (sides.bottom, True, y + h),
            (sides.left, False, x),
            (sides.right, False, x + w),
        ):
            if not side.style:
                continue
            width, double = BORDER_STYLE.get(side.style, (1, False))
            rgb = _rgb(side.color)
            if horiz:
                _hline(d, x, pos, x + w, width, rgb, double)
            else:
                _vline(d, pos, y, y + h, width, rgb, double)


def _overflow_map(scan, col_w: dict, c1: int, c2: int, pr1: int, pr2: int) -> dict:
    """每个格子右边连续空格子的总宽——左对齐文字可以往这里溢。"""
    occ = {key for key, cell in scan["cells"].items() if cell.raw not in (None, "")}
    out: dict[tuple[int, int], int] = {}
    for r in range(pr1, pr2 + 1):
        for c in range(c1, c2 + 1):
            extra, cc = 0, c + 1
            while cc <= c2 and (r, cc) not in occ:
                extra += col_w.get(cc, 0)
                cc += 1
            if extra:
                out[(r, c)] = extra
    return out


def _paint_text(d, units: list[_Unit], px_per_pt: float, spill: dict | None = None):
    spill = spill or {}
    for u in units:
        cell = u.cell
        if cell is None:
            continue
        text, fmt_color = display_text_ex(cell.raw, cell.kind, u.xf.numfmt)
        if not text:
            continue
        x, y, w, h = u.rect
        font_spec = u.xf.font
        px = max(6, int(round(font_spec.size * px_per_pt)))
        font = _pick_font(font_spec.name, px, text)
        bold = font_spec.bold
        color = _rgb(fmt_color or font_spec.color)
        max_w = max(1, w - CELL_PAD * 2)

        align = (u.xf.align.horizontal or "").lower()
        if not align or align == "general":
            align = "right" if cell.kind == "num" else "left"
        elif align == "centercontinuous":
            # 合并块内连续居中。rect 本来就按合并块算过，等价于 center；
            # 不认这个值会落到 else 分支当左对齐，文字跑偏到块左边。
            align = "center"
        valign = (u.xf.align.vertical or "bottom").lower()

        if u.xf.align.shrink and not u.xf.align.wrap:
            # Excel 的"缩小字体填充"：放不下就整串压小，而不是 ###### 或截断。
            # 不认这个属性，图上会出现 Excel 里根本不存在的 ######，
            # 模型据此得出"这列太窄"的反向结论。
            while px > 6 and d.textlength(text, font=font) > max_w:
                px = max(6, int(px * 0.9))
                font = _pick_font(font_spec.name, px, text)

        if u.xf.align.wrap:
            lines = _wrap(d, text, font, max_w, bold)
        else:
            # 左对齐的文字会往右边的空格子里溢出去，Excel 就是这么显示的；
            # 不给它这个空间，备注就被截成半句话，看起来像"表里只写了这些"。
            fit_w = max_w + (spill.get((u.r, u.c), 0) if align == "left" else 0)
            one = _fit(d, text, font, fit_w, bold)
            if cell.kind == "num" and one != text:
                # 金额列太窄：Excel 显示 ######，这个信号必须留给模型看见
                hash_w = max(1.0, d.textlength("#", font=font))
                one = "#" * max(1, int(max_w // hash_w))
            lines = [one]

        line_h = px * 1.28
        total_h = line_h * len(lines)
        if valign == "top":
            top = y + CELL_PAD
        elif valign == "center":
            top = y + (h - total_h) / 2
        else:
            top = y + h - total_h - CELL_PAD
        if top < y:
            top = y

        for i, line in enumerate(lines):
            cy = top + line_h * i + line_h / 2
            if cy - line_h / 2 > y + h:
                break
            if align == "center":
                ax, anchor = x + w / 2, "mm"
            elif align == "right":
                ax, anchor = x + w - CELL_PAD, "rm"
            else:
                ax, anchor = x + CELL_PAD, "lm"
            d.text((ax, cy), line, font=font, fill=color, anchor=anchor,
                   stroke_width=1 if bold else 0, stroke_fill=color)

            if font_spec.strike or font_spec.underline:
                tw = _text_width(d, line, font, bold)
                if anchor == "mm":
                    x0, x1 = ax - tw / 2, ax + tw / 2
                elif anchor == "rm":
                    x0, x1 = ax - tw, ax
                else:
                    x0, x1 = ax, ax + tw
                ascent, descent = font.getmetrics()
                baseline = cy + (ascent - descent) / 2
                if font_spec.strike:
                    sy = baseline - px * 0.30
                    d.line([(x0, sy), (x1, sy)], fill=color, width=1)
                if font_spec.underline:
                    d.line([(x0, baseline + 2), (x1, baseline + 2)], fill=color, width=1)


# ---------------------------------------------------------------- 主干

def render_page(book, sheet_name: str, region: str | None = None, page: int | None = None,
                max_px: int = 1400, scale: float = 1.0, overlay: str | None = None,
                gridlines: bool = True, outdir: str | None = None,
                px_per_pt: float = PX_PER_PT, max_col_px: int = 1500,
                page_col: int | None = None) -> dict:
    sh = book.sheet(sheet_name)
    sheet_index = book.sheet_index(sheet_name)

    if not region:
        scan0 = sh.geometry(1, 1)
        max_r = max(scan0["max_row"], 1)
        max_c = max(scan0["max_col"], 1)
        region = f"A1:{col_letter(max_c)}{max_r}"

    c1, r1, c2, r2 = _boundaries(region)
    scan = dict(sh.geometry(r1, r2))       # 几何先行：分页只依赖行高

    default_h = scan["default_row_height"]
    pt_h: dict[int, float] = {}
    hidden_rows = []
    for r in range(r1, r2 + 1):
        info = scan["rows"].get(r, {})
        hidden = bool(info.get("hidden"))
        # 隐藏行占 0 高：Excel 屏幕上就是不占地方，图里也不该留空
        pt_h[r] = 0.0 if hidden else float(info.get("height") or default_h)
        if hidden:
            hidden_rows.append(r)

    pages = plan_pages([pt_h[r] * px_per_pt for r in range(r1, r2 + 1)],
                       int(max_px / max(scale, 1e-6)))
    total = len(pages)
    idx = 0 if page is None else max(1, min(page, total)) - 1
    s_idx, e_idx = pages[idx]
    pr1, pr2 = r1 + s_idx, r1 + e_idx

    # 行高按"累计点值 * 比例"取整，不是逐行取整再相加：
    # Excel 就是这么算的（15pt 一行实际 28.455px，累到第 7 行才是 29px），
    # 逐行取整会每行多算 1px，一整页下来错出十几像素。
    row_pt = {r: pt_h[r] for r in range(pr1, pr2 + 1) if pt_h[r] > 0}
    row_y, row_px, cum = {}, {}, 0.0
    for r in sorted(row_pt):
        y0 = int(round(cum * px_per_pt))
        cum += row_pt[r]
        y1 = int(round(cum * px_per_pt))
        row_y[r] = y0
        row_px[r] = max(0, y1 - y0)
    content_h = int(round(cum * px_per_pt))

    # 单元格只为这一页解析：看第 500 页时不必把前 499 页的格子都读出来
    scan["cells"] = sh.cells(pr1, pr2)

    default_w = scan["default_col_width"]
    col_w, hidden_cols = {}, []
    for c in range(c1, c2 + 1):
        width, hid = scan["cols"].get(c, (default_w, False))
        if hid:
            hidden_cols.append(col_letter(c))
        # 隐藏列占 0 宽，和隐藏行占 0 高对称。之前这里仍按存储宽度算，
        # 于是图上出现了一列 Excel 里根本看不见的数据，而文案还写着
        # "图上不占宽度"——模型据此算出的像素→列映射会整体错位。
        col_w[c] = 0 if hid else _col_px(width)

    # 列方向也要分页。只按行切页时，宽表会被整张压进一张图：
    # 50 列挤到 1400px，每列 28px，视觉模型降采样之后列与列就不分家了，
    # 图上的 x 坐标随即失去意义（"图上 x≈600 是哪一列"这个问题不再有答案）。
    # 所以列按同一套像素预算切，页内保持 1:1，只牺牲视野不牺牲分辨率。
    col_pages = plan_pages([float(col_w[c]) for c in range(c1, c2 + 1)],
                           int(max_col_px / max(scale, 1e-6)), overlap=0)
    total_cols = len(col_pages)
    cidx = 0 if page_col is None else max(1, min(page_col, total_cols)) - 1
    cs_idx, ce_idx = col_pages[cidx]
    c1, c2 = c1 + cs_idx, c1 + ce_idx

    col_x, acc = {}, 0
    for c in range(c1, c2 + 1):
        if col_w.get(c, 0) <= 0:
            col_w[c] = 0
            col_x[c] = acc
            continue
        col_x[c] = acc
        acc += col_w[c]
    content_w = acc

    row_y, acc = {}, 0
    for r in sorted(row_px):
        row_y[r] = acc
        acc += row_px[r]
    content_h = acc

    if content_w <= 0 or content_h <= 0:
        raise ValueError(f"区域 {region} 没有可渲染的宽高（列宽/行高全为 0 或全隐藏）")

    canvas = Image.new("RGB", (GUTTER_LEFT + content_w + PAD, GUTTER_TOP + content_h + PAD),
                       (255, 255, 255))
    d = ImageDraw.Draw(canvas)

    units = _build_units(scan, sh, pr1, pr2, c1, c2,
                         {c: x + GUTTER_LEFT for c, x in col_x.items()},
                         {r: y + GUTTER_TOP for r, y in row_y.items()},
                         col_w, row_px)

    _paint(d, units, overlay, gridlines, px_per_pt)
    _paint_text(d, units, px_per_pt, _overflow_map(scan, col_w, c1, c2, pr1, pr2))

    _paint_gutter(canvas, d, pr1, pr2, c1, c2, col_x, row_y, col_w, row_px,
                  book.path.name, sheet_name, pr1, pr2, idx + 1, total, overlay, px_per_pt,
                  col_page=(cidx + 1, total_cols))

    region_used = f"{col_letter(c1)}{pr1}:{col_letter(c2)}{pr2}"
    out_dir = pathlib.Path(outdir or (pathlib.Path.home() / ".exceluse" / "shots"))
    out_dir.mkdir(parents=True, exist_ok=True)
    safe = "".join(ch if ch.isalnum() or ch in "-_." else "-" for ch in f"{region_used}_{overlay or 'plain'}")
    col_tag = f"c{cidx + 1}of{total_cols}_" if total_cols > 1 else ""
    # scale 进文件名：不给的话 1.0 和 1.5 两次调用会写同一个 png，
    # 后一张静默覆盖前一张，而调用方拿着旧路径看的是新图。
    scale_tag = f"x{scale:g}_" if scale != 1.0 else ""
    png = f"s{sheet_index}_{safe}_{scale_tag}{col_tag}p{idx + 1}of{total}.png"

    if scale != 1.0:
        canvas = canvas.resize((int(canvas.width * scale), int(canvas.height * scale)), Image.LANCZOS)
    final = out_dir / png
    canvas.save(final)

    row_note = None if total == 1 else (
        f"纵向共 {total} 页；下一页用 page={idx + 2}" if idx + 1 < total
        else f"纵向已到最后一页（共 {total} 页）")
    col_note = None if total_cols == 1 else (
        f"横向共 {total_cols} 页；下一页用 page_col={cidx + 2}" if cidx + 1 < total_cols
        else f"横向已到最后一页（共 {total_cols} 页）")
    note = "；".join(x for x in (row_note, col_note) if x) or None

    # 坐标一律按 scale 换算：图已经被 resize 过了，这里再给原尺寸坐标就是错的契约。
    # heights / width_pt 不乘——它们量的是 Excel 里的点值，与图片分辨率无关。
    sx = scale

    return {
        "image": str(final),
        "file": str(book.path),
        "sheet": sheet_name,
        "region_requested": region,
        "region_rendered": region_used,
        "page": {"index": idx + 1, "count": total, "rows": [pr1, pr2],
                 "col_index": cidx + 1, "col_count": total_cols,
                 "cols": [col_letter(c1), col_letter(c2)],
                 "note": note},
        "pixels": {"width": canvas.width, "height": canvas.height,
                   "px_per_point": round(px_per_pt * sx, 4)},
        "rows": {"first": pr1, "last": pr2, "count": len(row_y),
                 "y_offsets": [round(row_y[r] * sx, 1) if r in row_y else None
                               for r in range(pr1, pr2 + 1)],
                 "heights": [round(row_pt.get(r, 0.0), 2)
                             for r in range(pr1, pr2 + 1)]},
        "cols": {"first": col_letter(c1), "last": col_letter(c2),
                 "x_offsets": [round(col_x.get(c, 0) * sx, 1) for c in range(c1, c2 + 1)],
                 "width_pt": [round(col_w.get(c, 0) / px_per_pt, 2) for c in range(c1, c2 + 1)]},
        "hidden_rows": hidden_rows,
        "hidden_cols": hidden_cols,
        "overlay": overlay,
        "scale": scale,
        "engine": "fast",
        # 有公式但文件里没有缓存结果的格子：openpyxl 写出来的文件必然如此
        # （它写的是 <v></v>，空串而不是没有 v 标签），Excel 打开会算，我们不会。
        # 这个数不为 0 就说明图上的空白是"还没算"，不是"没有"。
        "formula_no_cache": sum(1 for c in scan["cells"].values()
                                if c.is_formula and not c.raw),
    }


def _paint_gutter(canvas, d, pr1, pr2, c1, c2, col_x, row_y, col_w, row_h,
                  fname, sheet, _pr1, _pr2, page_no, total, overlay, px_per_pt,
                  col_page: tuple[int, int] = (1, 1)):
    gutter_fill = (242, 242, 242)
    line_color = (196, 196, 196)
    text_color = (60, 60, 60)
    w, h = canvas.size

    d.rectangle([0, 0, GUTTER_LEFT - 1, h], fill=gutter_fill)
    d.rectangle([0, 0, w, GUTTER_TOP - 1], fill=gutter_fill)

    f = _load_font("微软雅黑", 11)
    for r in sorted(row_y):
        y0 = GUTTER_TOP + row_y[r]
        y1 = y0 + row_h.get(r, 0)
        d.line([GUTTER_LEFT - 4, y0, GUTTER_LEFT - 1, y0], fill=line_color)
        if y1 - y0 >= 9:
            label = str(r)
            tw = d.textlength(label, font=f)
            d.text((GUTTER_LEFT - 7 - tw, (y0 + y1) / 2), label, font=f,
                   fill=text_color, anchor="lm")

    for c in range(c1, c2 + 1):
        x0 = GUTTER_LEFT + col_x.get(c, 0)
        cw = col_w.get(c, 0)
        if cw <= 0:
            continue
        d.line([x0, GUTTER_TOP - 3, x0, GUTTER_TOP - 1], fill=line_color)
        if cw >= 10:
            label = col_letter(c)
            tw = d.textlength(label, font=f)
            d.text((x0 + cw / 2 - tw / 2, GUTTER_TOP - 16), label, font=f, fill=text_color)

    d.rectangle([GUTTER_LEFT - 1, GUTTER_TOP - 1,
                 GUTTER_LEFT + (w - GUTTER_LEFT - PAD), GUTTER_TOP + (h - GUTTER_TOP - PAD)],
                outline=(120, 120, 120))
    title = f"{fname} / {sheet}"
    d.text((6, 3), title[:90], font=f, fill=text_color)
    sub = f"第 {page_no}/{total} 页 · 行 {pr1}-{pr2} · 列 {col_letter(c1)}-{col_letter(c2)}"
    ci, cn = col_page
    if cn > 1:
        sub += f"（横向第 {ci}/{cn} 页）"
    if overlay:
        sub += " · 淡黄=公式格"
    d.text((6, 22), sub[:110], font=f, fill=(120, 120, 120))


def _boundaries(region: str) -> tuple[int, int, int, int]:
    if ":" in region:
        a, b = region.split(":")
        r1, c1 = split_ref(a)
        r2, c2 = split_ref(b)
    else:
        r1, c1 = split_ref(region)
        r2, c2 = r1, c1
    return min(c1, c2), min(r1, r2), max(c1, c2), max(r1, r2)


def render_overview(book, sheet_name: str, target_px: int = 1450, max_h: int = 1500,
                    overlay: str | None = None, outdir: str | None = None,
                    max_rows: int = 60, region: str | None = None) -> dict:
    """头部缩略：把 used range 的前 max_rows 行压成一张小图。

    行数从 400 收到 60 是量出来的，不是审美问题：
    整图被 target_px 约束时，每行像素 = 画布高 / 行数。400 行时每行约 3px，
    表头、边框、字号全部糊成一片灰条——连"哪一行是表头"都看不出来，
    更别说读列名。60 行时每行约 13px，表头可读。

    "看结构"和"看全表"是两件事：前者只需要开头一小段（表的语义全在表头），
    后者是"某个标签/异常散落在第 3200 行"这类问题，那不是缩略图能解决的，
    归 xl_sql（按条件查）或 xl_look（指定 region 翻页）。
    所以这里不假装"整表"：画了多少行、还剩多少行，一起返回。
    """
    sh = book.sheet(sheet_name)
    probe = sh.geometry(1, 1)
    total_row = max(probe["max_row"], 1)
    total_col = max(probe["max_col"], 1)
    explicit = bool(region)
    if not explicit:
        region = f"A1:{col_letter(total_col)}{min(total_row, max_rows)}"

    meta = render_page(book, sheet_name, region=region, max_px=10 ** 9, overlay=overlay,
                       outdir=outdir, max_col_px=10 ** 9)
    # 这里**不能**传 px_per_pt=1.0。那个参数只缩放行高，列宽走 `_col_px`
    # （COL_PX=1.508，按字符数→像素，与 px_per_pt 无关）。传 1.0 的结果是：
    # 行高被压到 1/1.897，列宽原样 → 图纵向压扁 53%，11pt 的字画成 11px，
    # 60 行 947px 高（预算 1500px 只用了 63%），表头汉字糊成一团黑点。
    # 两个倍率都是对着真实 Excel 导出校准的，只有都取 PX_PER_PT 时两轴才一致。
    img = Image.open(meta["image"])
    factor = min(target_px / max(img.width, 1), max_h / max(img.height, 1), 1.0)
    small = img.resize((max(1, int(img.width * factor)), max(1, int(img.height * factor))),
                       Image.LANCZOS)
    small.save(meta["image"])

    # 缩放之后坐标必须跟着换算：meta 的约定是"y 为该行顶端在图片中的像素纵坐标"，
    # 而图片已经按 factor 缩过。不换算，模型拿到的坐标整体偏移——与 v0.8 里
    # look 的 scale 是同一个错误（那次是放大，这次是缩小）。
    if factor < 1.0:
        for key, off in (("rows", "y_offsets"), ("cols", "x_offsets")):
            meta[key][off] = [None if v is None else round(v * factor, 1)
                              for v in meta[key].get(off) or []]
        meta["px_per_point"] = round((meta.get("px_per_point") or PX_PER_PT) * factor, 3)
    meta["scale"] = round(factor, 3)

    drawn = meta["rows"]["count"]
    if explicit:
        note = (f"指定范围 {region}：{drawn} 行 × {len(meta['cols']['x_offsets'])} 列，"
                f"按 target_px 缩放到 {small.width}×{small.height}px")
        full = True
    else:
        full = drawn >= total_row
        head = f"整表缩略（全部 {total_row} 行）" if full else \
            f"头部缩略（画了 {drawn}/{total_row} 行）"
        tail = ("用来判断表从哪开始、哪块是标题、哪块是明细、有没有合并块"
                if full else
                f"结构（表头/列名/起始行）看这张就够；还有 {total_row - drawn} 行没画，"
                f"要找落在后面的东西用 region 指定范围，或 xl_sql 按条件查（结果带 _row）")
        note = f"{head}：{tail}"
    meta.update({
        "region": region,
        "pixels": {"width": small.width, "height": small.height},
        "px_per_row": round(small.height / max(drawn, 1), 2),
        "row_count": total_row,
        "col_count": total_col,
        "shown_rows": drawn,
        "note": note,
        "truncated": not full,
    })
    return meta
