# -*- coding: utf-8 -*-
"""样式/批注/合并/行高/数字格式的结构化概览（xl_read as="styles"）。

为什么要有它：真实底稿的"哪些格是黄底、哪些格有批注、哪列是百分比格式"
本身就是表意的一部分。以前只能 xl_look 看图，或退回 openpyxl 只读脚本——
后者违反"别两套混用"，而且每个任务都要重写一遍同样的探索代码。

这里只报事实、不做判断：把同一属性相同的格子压成矩形范围，省 token；
批注文本、合并区、显式行高/列宽、数字格式都原样给出。不猜哪种颜色代表什么。
"""
from __future__ import annotations

import pathlib
import posixpath
import re
import xml.etree.ElementTree as ET

from openpyxl.utils import range_boundaries

from .sheetfast import NS, FastBook, Xf, col_letter, split_ref

MAX_RANGES = 24          # 每组属性最多列多少段范围（多了就只给计数）
MAX_COMMENTS = 30        # 最多列多少条批注
COMMENT_TEXT_MAX = 300   # 单条批注文本封顶
MAX_DICT_ITEMS = 60      # 行高/列宽这种映射最多列多少项

_WHITE = {"FFFFFF", "FFFFFFFF"}


def _default_xf() -> Xf:
    return Xf()


def _ranges(cells: list[tuple[int, int]]) -> list[str]:
    """把格子集合压成矩形范围串（同一行连续列 → 段；连续行同样的列段 → 合并）。

    例：{(1,1),(1,2),(1,3)} → ["A1:C1"]；{(1,1),(2,1),(3,1)} → ["A1:A3"]。
    """
    if not cells:
        return []
    by_row: dict[int, list[int]] = {}
    for r, c in cells:
        by_row.setdefault(r, []).append(c)
    runs: dict[tuple[int, int], list[int]] = {}
    for r, cs in by_row.items():
        cs = sorted(set(cs))
        start = prev = cs[0]
        for c in cs[1:] + [None]:
            if c is not None and c == prev + 1:
                prev = c
                continue
            runs.setdefault((start, prev), []).append(r)
            if c is not None:
                start = prev = c

    out: list[str] = []
    for (c1, c2), rows in runs.items():
        rows = sorted(set(rows))
        s = e = rows[0]
        for r in rows[1:] + [None]:
            if r is not None and r == e + 1:
                e = r
                continue
            a = f"{col_letter(c1)}{s}"
            b = f"{col_letter(c2)}{e}"
            out.append(a if a == b else f"{a}:{b}")
            if r is not None:
                s = e = r
    out.sort(key=_range_key)
    return out


def _range_key(addr: str) -> tuple[int, int]:
    first = addr.split(":")[0]
    r, c = split_ref(first)
    return (r, c)


def _in_region(addr: str, r1: int, c1: int, r2: int, c2: int) -> bool:
    try:
        r, c = split_ref(addr)
    except ValueError:
        return False
    return r1 <= r <= r2 and c1 <= c <= c2


def _comments_for(zf, names: set[str], member: str) -> list[dict]:
    """读一张表的传统批注（commentsN.xml）。走 rels 找，不猜文件名。"""
    rels = posixpath.join(posixpath.dirname(member), "_rels",
                          posixpath.basename(member) + ".rels")
    if rels not in names:
        return []
    try:
        root = ET.fromstring(zf.read(rels))
    except (ET.ParseError, KeyError):
        return []
    target = None
    for rel in root:
        rtype = rel.get("Type") or ""
        if rtype.rsplit("/", 1)[-1] == "comments":
            t = rel.get("Target") or ""
            target = t.lstrip("/") if t.startswith("/") else posixpath.normpath(
                posixpath.join(posixpath.dirname(member), t))
            break
    if not target or target not in names:
        return []
    try:
        croot = ET.fromstring(zf.read(target))
    except (ET.ParseError, KeyError):
        return []
    authors = [a.text or "" for a in croot.iter(f"{NS}author")]
    out = []
    for cm in croot.iter(f"{NS}comment"):
        ref = cm.get("ref") or ""
        try:
            ai = int(cm.get("authorId") or 0)
        except ValueError:
            ai = 0
        txt_el = cm.find(f"{NS}text")
        parts: list[str] = []
        if txt_el is not None:
            for t in txt_el.iter(f"{NS}t"):
                parts.append(t.text or "")
        text = "".join(parts)
        out.append({"cell": ref,
                    "author": authors[ai] if 0 <= ai < len(authors) else "",
                    "text": text})
    return out


def _bucket() -> dict:
    return {"cells": [], "count": 0}


def _emit(groups: dict[str, dict]) -> list[dict]:
    out = []
    for key, g in groups.items():
        ranges = _ranges(g["cells"])
        item = {"value": key, "cells": g["count"], "ranges": ranges[:MAX_RANGES]}
        if len(ranges) > MAX_RANGES:
            item["more_ranges"] = len(ranges) - MAX_RANGES
        out.append(item)
    out.sort(key=lambda x: (-x["cells"], str(x["value"])))
    return out


def summary(path: str | pathlib.Path, sheet: str, region: str | None = None) -> dict:
    with FastBook(path) as book:
        sh = book.sheet(sheet)
        rows_n, cols_n = sh.content_extent()
        if rows_n >= 100_000:
            # 被整列格式撑到百万行的表：按"有值的行"给默认范围
            last_r, _ = sh.content_rows()
            rows_n = last_r or rows_n
        if region:
            c1, r1, c2, r2 = range_boundaries(region)
            if c1 is None:
                raise ValueError(f"region 写法不对：{region}（要 A1:C40 这种）")
        else:
            c1, r1, c2, r2 = 1, 1, max(1, cols_n), max(1, rows_n)
        r1, c1 = max(1, r1), max(1, c1)
        r2, c2 = max(r1, r2), max(c1, c2)

        geo = sh.geometry(r1, r2)
        cells = sh.cells(r1, r2)
        styles = book.styles()
        xfs = styles.xfs

        fills: dict[str, dict] = {}
        bold = _bucket()
        fonts: dict[str, dict] = {}
        fmts: dict[str, dict] = {}

        for (r, c), cell in cells.items():
            if c < c1 or c > c2 or r < r1 or r > r2:
                continue
            try:
                xf = xfs[cell.style] if 0 <= cell.style < len(xfs) else _default_xf()
            except Exception:                       # 坏样式下标不该拖垮整张概览
                xf = _default_xf()
            if xf.fill and xf.fill.upper() not in _WHITE:
                fills.setdefault(xf.fill.upper(), _bucket())
                fills[xf.fill.upper()]["cells"].append((r, c))
                fills[xf.fill.upper()]["count"] += 1
            if xf.font.bold:
                bold["cells"].append((r, c))
                bold["count"] += 1
            if xf.font.color and xf.font.color.upper() not in ("000000", "FFFFFF"):
                fonts.setdefault(xf.font.color.upper(), _bucket())
                fonts[xf.font.color.upper()]["cells"].append((r, c))
                fonts[xf.font.color.upper()]["count"] += 1
            if xf.numfmt and xf.numfmt != "General":
                fmts.setdefault(xf.numfmt, _bucket())
                fmts[xf.numfmt]["cells"].append((r, c))
                fmts[xf.numfmt]["count"] += 1

        merges = []
        for mr1, mc1, mr2, mc2 in geo.get("merges") or []:
            if mr2 < r1 or mr1 > r2 or mc2 < c1 or mc1 > c2:
                continue
            merges.append(f"{col_letter(mc1)}{mr1}:{col_letter(mc2)}{mr2}")

        row_heights: dict[str, float] = {}
        hidden_rows: list[int] = []
        for r, info in (geo.get("rows") or {}).items():
            if not (r1 <= r <= r2):
                continue
            if info.get("hidden"):
                hidden_rows.append(r)
            if info.get("height") is not None:
                row_heights[str(r)] = float(info["height"])
        col_widths: dict[str, float] = {}
        hidden_cols: list[str] = []
        for c, (w, hid) in (geo.get("cols") or {}).items():
            if not (c1 <= c <= c2):
                continue
            col_widths[col_letter(c)] = float(w)
            if hid:
                hidden_cols.append(col_letter(c))

        comments = [x for x in _comments_for(book.zf, book.zf.namelist(), sh.member)
                    if _in_region(x["cell"], r1, c1, r2, c2)]

    # 批注文本截断：太长会吃掉整次读取的 token
    comments.sort(key=lambda x: _range_key(x["cell"]))
    comment_total = len(comments)
    comments_out = []
    for x in comments[:MAX_COMMENTS]:
        text = x["text"]
        item = {"cell": x["cell"], "author": x["author"], "text": text[:COMMENT_TEXT_MAX]}
        if len(text) > COMMENT_TEXT_MAX:
            item["text_truncated"] = len(text) - COMMENT_TEXT_MAX
        comments_out.append(item)

    def capped(d: dict) -> tuple[dict, int]:
        if len(d) <= MAX_DICT_ITEMS:
            return d, 0
        keys = sorted(d, key=lambda k: (int(k) if k.isdigit() else 10**9, k))[:MAX_DICT_ITEMS]
        return {k: d[k] for k in keys}, len(d) - MAX_DICT_ITEMS

    row_heights, rh_more = capped(row_heights)
    col_widths, cw_more = capped(col_widths)

    out: dict = {
        "sheet": sheet,
        "region": f"{col_letter(c1)}{r1}:{col_letter(c2)}{r2}",
        "rows": r2 - r1 + 1,
        "cols": c2 - c1 + 1,
        "fills": _emit(fills),
        "bold": _emit({"bold": bold} if bold["count"] else {}),
        "font_colors": _emit(fonts),
        "number_formats": _emit(fmts),
        "merges": merges[:60],
        "row_heights": row_heights,
        "col_widths": col_widths,
        "hidden_rows": hidden_rows,
        "hidden_cols": hidden_cols,
        "comments": comments_out,
        "comments_total": comment_total,
        "default_col_width": geo.get("default_col_width"),
        "default_row_height": geo.get("default_row_height"),
    }
    if rh_more:
        out["row_heights_more"] = rh_more
    if cw_more:
        out["col_widths_more"] = cw_more
    if len(merges) > 60:
        out["merges_more"] = len(merges) - 60
    if comment_total > MAX_COMMENTS:
        out["comments_more"] = comment_total - MAX_COMMENTS
    return out
