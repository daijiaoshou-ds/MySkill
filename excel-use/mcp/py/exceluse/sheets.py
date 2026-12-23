# -*- coding: utf-8 -*-
"""工作簿盘点：一本或多本 xlsx 里到底有哪些工作表，各有多大，哪些是隐藏的。

为什么它必须是一个工具，而不是每次现场写一段脚本：

真实工作簿常有 20~40 张表——封面、目录、明细、审定明细、核对、透视、
上年版本、以及几张 veryHidden 的底稿。**"这本里到底有哪几张、各多大、
哪些看不见"是每一次搬运、核对、取数的第一个问题**，而且这个问题跟
会计科目、客户、事务所全都没关系。它只回答文件系统的物理事实。

判据一句话：它不含任何业务推断。"哪张像明细表"仍然由模型看着
名字、行数、以及 xl_look 的图自己判断，这里一个字都不猜。

成本：`<dimension>` 几乎总在文件最前面，读前 512KB 就能回答一张表。
30 张表的盘点通常在 0.3 秒内，比一张渲染图还便宜。
"""
from __future__ import annotations

import pathlib

from .sheetfast import FastBook, col_letter

# 纯规模分档，无业务含义；只是让模型扫一眼就知道哪几张值得看
BANDS = ((20, "tiny"), (200, "small"), (5000, "medium"), (10 ** 9, "large"))

# 列数超过这个数才去量"真实内容到第几列"：量一次要整表解压，宽表白付这笔钱
CONTENT_CHECK_COLS = 256
# 行数超过这个数也问一句：真有一百万行数据，还是整列格式把 used range 撑满了。
# 实测一份底稿的「占比核对」只有 209 行有值，却被整列格式撑成 1,048,576 行。
ROWS_CHECK_AT = 100_000


def _band(rows: int) -> str:
    for limit, name in BANDS:
        if rows < limit:
            return name
    return "large"


def _one(path: pathlib.Path, top: int) -> dict:
    if not path.exists():
        return {"file": str(path), "error": f"文件不存在：{path}"}
    try:
        with FastBook(path) as book:
            sheets = []
            phantom = []
            phantom_rows = []
            for meta in book.sheets_meta():
                sh = book.sheet(meta["name"])
                rows, cols = sh.size_fast()
                item = {
                    "index": meta["index"],
                    "name": meta["name"],
                    "state": meta["state"],
                    "rows": rows,
                    "cols": cols,
                    "size": _band(rows),
                    "region": f"A1:{col_letter(max(cols, 1))}{max(rows, 1)}",
                }
                if rows >= ROWS_CHECK_AT:
                    try:
                        last_r, n_rows = sh.content_rows()
                    except Exception:                 # noqa: BLE001 - 量不出来就不报
                        last_r = n_rows = 0
                    if last_r and (last_r < rows or n_rows < rows // 2):
                        item["content_rows"] = last_r
                        item["non_empty_rows"] = n_rows
                        # 规模分档按真实有值的行算，不然 209 行的表会被排成 large
                        item["size"] = _band(last_r)
                        item["region"] = f"A1:{col_letter(max(cols, 1))}{max(last_r, 1)}"
                        phantom_rows.append((meta["name"], rows, last_r, n_rows))
                # 列数异常宽时才量一次真实内容。不加这段，"977 行 × 16366 列"
                # 会让调用方（包括 xl_read 的默认区域）按 1.6 万个空列去圈范围。
                if cols > CONTENT_CHECK_COLS:
                    try:
                        crows, ccols = sh.content_extent()
                    except Exception:                 # noqa: BLE001 - 量不出来就不报
                        crows = ccols = 0
                    if ccols and ccols < cols:
                        item["content_cols"] = ccols
                        item["content_rows"] = item.get("content_rows") or crows or rows
                        item["region"] = (f"A1:{col_letter(ccols)}"
                                          f"{max(crows or rows, 1)}")
                        if "content_rows" in item:
                            item["region"] = (f"A1:{col_letter(ccols)}"
                                              f"{max(item['content_rows'], 1)}")
                        phantom.append((meta["name"], cols, ccols))
                sheets.append(item)
    except Exception as exc:                      # noqa: BLE001 - 坏文件要如实报
        return {"file": str(path), "error": f"{type(exc).__name__}: {exc}"[:300]}

    effective_rows = lambda s: s.get("content_rows") or s["rows"]
    by_rows = sorted((s for s in sheets if effective_rows(s) > 0),
                     key=lambda s: -effective_rows(s))[:top]
    hidden = [s["name"] for s in sheets if s["state"] != "visible"]
    out = {
        "file": str(path),
        "sheet_count": len(sheets),
        "hidden": hidden,
        "sheets": sheets,
        # 只是"行数最多的几张"，不是"最像明细表的几张"——排序依据是事实
        "by_rows": [{"name": s["name"], "rows": effective_rows(s), "cols": s["cols"],
                     **({"used_range_rows": s["rows"]} if s.get("content_rows") else {})}
                    for s in by_rows],
    }
    if phantom:
        out["phantom_cols"] = [
            {"sheet": n, "cols": c, "content_cols": cc} for n, c, cc in phantom]
        out["phantom_note"] = (
            "有工作表被残留格式撑宽（dimension 到 "
            + "、".join(f"{n}: {c} 列" for n, c, _ in phantom[:3])
            + "）。content_cols 是真实内容的最右列；圈区域、估代价按 content_cols 算，"
              "不要按 cols。")
    if phantom_rows:
        out["phantom_rows"] = [
            {"sheet": n, "rows": r, "content_rows": c, "non_empty_rows": k}
            for n, r, c, k in phantom_rows]
        note = (
            "有工作表的 used range 被残留格式撑到行尾（"
            + "、".join(f"{n}: {r} 行" for n, r, _, _ in phantom_rows[:3])
            + "），实际有值的最后一行是 "
            + "、".join(f"{n}: 第 {c} 行（{k} 行非空）" for n, _, c, k in phantom_rows[:3])
            + "。content_rows 是实际范围；圈区域、估规模别按 rows（含样式空行）。")
        out["phantom_note"] = (out["phantom_note"] + " " if out.get("phantom_note") else "") + note
    return out


def survey(files, top: int = 5) -> dict:
    if isinstance(files, (str, pathlib.Path)):
        files = [files]
    books = [_one(pathlib.Path(f), top) for f in files]
    ok = [b for b in books if "error" not in b]
    return {
        "books": books,
        "note": (f"盘点了 {len(ok)}/{len(books)} 本。这里只有名字、行数、列数和可见性，"
                 f"没有任何「哪张是明细表」的判断——那要看着图和内容自己定。"
                 f"候选表用 xl_look 看，要精确取值用 xl_read。"),
    }
