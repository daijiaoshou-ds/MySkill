# -*- coding: utf-8 -*-
"""全表扫描：把一段表格读进内存 SQL 库，让模型用 SELECT 表达"扫全表"。

为什么读不用 duckdb 的 read_xlsx：
  实测它在「文本型数字」上直接崩——`示例_乱表.xlsx` 的 C15 是 `' 11,657.44 '`
  （系统导出表里最常见的脏数据），read_xlsx 把整列推断成 DOUBLE 之后遇到它就
  抛 InvalidInputException，**整个查询失败**，而不是退化成文本。
  加 all_varchar=true 能绕过，但那等于让模型在每条 SQL 里手写 CAST，
  把脏数据的处理推给模型 —— 那正是这一层该吸收掉的东西。

所以分工是：读用 sheetfast（原样返回字符串，快且不崩），
清洗与类型推断在这里做一次，SQL 只负责聚合、筛选、关联。

为什么用 sqlite 而不是 duckdb：
  Python 自带，零依赖、零联网；建表 + 分组聚合与 duckdb 同量级
  （实测 5 万行：sqlite 2.38s / duckdb 2.31s，差在解析不在引擎）。
  duckdb 的优势是 read_xlsx 直读 0.35s，但它处理不了脏表，只适合干净文件。
"""
from __future__ import annotations

import pathlib
import re
import sqlite3

from .sheetfast import FastBook, col_letter, split_ref
from . import sheetfast, sqlcache

# 表头行超过这个数还没找到文字，就认为这张表没有表头
MAX_HEADER_SCAN = 20
SAMPLE_ROWS = 300          # 类型推断只看前 N 行，避免为了判类型再扫一遍全表

# 千分位、货币符号、百分号、括号负数——Excel 里"看着是数字"的字符串
_NUM_CLEAN = re.compile(r"[,\s\u00a0\u00a5\uffe5$]")
_BLANK = ("", "-", "—", "/", "N/A", "n/a", "NA")


def _to_number(v):
    """把 Excel 里"长得像数字的字符串"转成 float；转不了返回 None。

    这一层必须宽容：`' 11,657.44 '`、`'1,234'`、`'(500)'`、`'13%'` 都要能认。
    认不出来的（真正的文字）留给 TEXT 列，不在这里猜。
    """
    if isinstance(v, (int, float)):
        return float(v)
    if not isinstance(v, str):
        return None
    s = v.strip()
    if s in _BLANK:
        return None
    # 文本型编号不是金额。前导零（01157281）是编号的一部分；超过 15 位的
    # 纯整数（报关单号、发票号码）转成 float 会静默改数，甚至把两个编号并成
    # 一个。它们留在 TEXT 里，SQL 的 = / COUNT(DISTINCT) / 输出才能保真。
    if re.fullmatch(r"[+-]?\d+", s):
        digits = s.lstrip("+-")
        if (len(digits) > 1 and digits.startswith("0")) or len(digits) > 15:
            return None
    pct = s.endswith("%")
    if pct:
        s = s[:-1].strip()
    neg = False
    if s.startswith("(") and s.endswith(")"):
        neg, s = True, s[1:-1].strip()
    s2 = _NUM_CLEAN.sub("", s)
    if not re.fullmatch(r"[+-]?\d*\.?\d+(?:[eE][+-]?\d+)?", s2 or ""):
        return None
    try:
        x = float(s2)
    except ValueError:
        return None
    if pct:
        x /= 100.0
    return -x if neg else x


def _clean_name(raw: str | None, idx: int, used: set[str]) -> str:
    """列名：空表头补 `未命名{n}`，重名加 _2，其余原样（中文在 SQL 里可直接用）。

    命名踩过两次坑：先叫 `Col7`、后叫 `c7`，两次都让模型推出一条并不存在的规则——
    "所有列都能按位置引用"，于是去查 `c25`，撞上 no such column。经验是：**任何
    带列号的名字都会被当成位置别名**。现在叫 `未命名7`，一眼看出"这列没表头"，
    不再暗示有什么位置命名法。真要用位置，报错里给了 `名(位置)` 全表。
    """
    name = (raw or "").strip().replace("\n", " ")
    if not name:
        name = f"未命名{idx}"
    name = re.sub(r"\s+", " ", name)
    base, n = name, 2
    while name in used:
        name = f"{base}_{n}"
        n += 1
    used.add(name)
    return name


def query(file: str | pathlib.Path, sheet: str, sql: str, header_row: int | None = None,
          region: str | None = None, limit: int = 200, chunk_rows: int = 20000) -> dict:
    """在 `t` 上执行一条 SQL，返回列名与行。

    header_row 默认取 region 的起始行；region 默认整张 used range。
    表名固定为 `t`，列为表头那一行的文字。

    全表按 chunk_rows 分块扫，边扫边灌进 sqlite，**不把整张表物化到内存**。
    50 万行的表一次造 500 万个 Cell 对象要约 1.2 GB，分块之后峰值只等于一块。
    """
    stmt = sql.strip().rstrip(";")
    if not stmt:
        raise ValueError("sql 不能为空")
    if not re.match(r"(?is)^(select|with)\b", stmt):
        raise ValueError("只允许 SELECT / WITH：这个工具是用来查的，改表请用 xl_write")

    fpath = pathlib.Path(file)

    # 每次都重新解析一百多万格是本工具最贵的一笔开销（11 万行实测 5~6 秒），
    # 而 DSH 每次调用都是新进程，进程内缓存用不上。建好的表按内容指纹落盘，
    # 同一份文件再查就是打开一个 sqlite 文件。
    key = sqlcache.cache_key(fpath, sheet, header_row, region)
    hit = sqlcache.load(key)
    if hit is not None:
        con0, meta0 = hit
        try:
            out = _answer(con0, meta0, stmt, limit, fpath, sheet)
        finally:
            con0.close()
        return out

    # 普通表继续用 FastSheet；只有单张 sheet XML 解压后超过快读上限时才切流式回退。
    # 先只查 zip 目录里的大小，不读整块 XML；超限路径把原样值流写进磁盘 SQLite，
    # 不建整表 Cell / 内存库。用模块属性而非 import 常量，阈值可被测试/部署统一调整。
    with FastBook(fpath) as probe:
        psh = probe.sheet(sheet)
        xml_size = probe.zf.getinfo(psh.member).file_size
    if xml_size > sheetfast.MAX_SHEET_XML:
        from . import streamq
        return streamq.query(fpath, sheet, stmt, header_row, region, limit, key,
                             chunk_rows, xml_size=xml_size)

    kept_rows = 0
    no_cache = 0
    coerce_count = 0
    # 按列记账，不按格子记账：调用方要的是"哪一列脏、脏了多少格"，
    # 而"如 三"这种样本既说不清位置，又在每次查询里重复一遍——纯噪声。
    coerce_by_col: dict[str, int] = {}
    coerce_first: dict[str, str] = {}

    meta: dict | None = None
    con = sqlite3.connect(":memory:")
    try:
        with FastBook(fpath) as book:
            sh = book.sheet(sheet)
            # 用真实内容圈范围，不按 <dimension>：977 行 × 16366 列那种被残留
            # 格式撑宽的表，按 dimension 建表会先撞上 sqlite 的列数上限，
            # 或者造出 1.6 万个空列。
            max_row, max_col = sh.content_extent()
            max_row = max(max_row, 1)
            max_col = max(max_col, 1)

            if region:
                a, _, b = region.partition(":")
                r1, c1 = split_ref(a) if a else (1, 1)
                r2, c2 = split_ref(b) if b else (max_row, max_col)
            else:
                r1, c1, r2, c2 = 1, 1, max_row, max_col
            r1, c1 = max(r1, 1), max(c1, 1)
            r2, c2 = min(r2, max_row), min(c2, max_col)

            if header_row:
                hrow = header_row
            else:
                # 不给 header_row 时原来直接拿区域首行当表头——而真实底稿的
                # 首行往往是"XX公司余额明细表"这种标题行。改成自动探一次，
                # 探不出来再退回首行。
                from . import profile as _pf
                band_end = min(r2, r1 + _pf._HEADER_SCAN_LIMIT)
                band = sh.cells(r1, band_end)

                def _at(rr, cc, _b=band):
                    x = _b.get((rr, cc))
                    return None if x is None or x.raw in (None, "") else x.raw

                det, _why = _pf._detect_header_rows(_at, r1, band_end, c1, c2)
                hrow = (r1 + det - 1) if det > 0 else r1
            if not (r1 <= hrow <= r2):
                raise ValueError(f"header_row={hrow} 不在区域 {col_letter(c1)}{r1}:"
                                 f"{col_letter(c2)}{r2} 里")

            head = sh.cells(hrow, hrow)
            used: set[str] = {"_row"}
            names = [_clean_name(
                (head.get((hrow, c)).raw if head.get((hrow, c)) else None), c - c1 + 1, used)
                for c in range(c1, c2 + 1)]
            ncols = c2 - c1 + 1
            letters = [col_letter(c1 + i) for i in range(ncols)]

            # 类型推断只看采样段：为判类型再扫一遍全表不值得
            data_r1 = hrow + 1
            sample_end = min(data_r1 + SAMPLE_ROWS - 1, r2)
            sample_cells = sh.cells(data_r1, sample_end) if data_r1 <= sample_end else {}

            # 第一列固定是 _row：SQL 查完要能回到表上看那一行，
            # 否则"查到 6 个小计"这句话没法落地成"第 20/37/54/71/88/105 行"。
            cols_meta = [{"name": "_row", "type": "INTEGER", "non_empty": 0}]
            numeric: list[bool] = []
            for i, name in enumerate(names):
                cc = c1 + i
                vals = []
                for rr in range(data_r1, sample_end + 1):
                    cell = sample_cells.get((rr, cc))
                    if cell is not None and cell.raw not in (None, ""):
                        vals.append(cell.raw)
                hits = sum(1 for v in vals if _to_number(v) is not None)
                is_num = bool(vals) and hits >= max(1, int(len(vals) * 0.8))
                numeric.append(is_num)
                cols_meta.append({"name": name, "col": letters[i],
                                  "type": "REAL" if is_num else "TEXT",
                                  "non_empty": 0})
            del sample_cells

            # 多块表头的底稿里同名列会出现两次（"1年以内" 期末一块、审定一块），
            # 按表头文字取列必然歧义，而 SQL 又没法写 t.AR。
            # 实体表用列字母命名，再建一张视图 t 同时暴露两种别名——
            # 视图只是改名，不复制数据，5 万行也不多占内存。
            raw = [f'"_col_{L}"' for L in letters]
            decl = ", ".join(["_row INTEGER"] + [
                f"{raw[i]} {'' if numeric[i] else 'TEXT'}" for i in range(ncols)])
            con.execute(f"CREATE TABLE _raw ({decl})")
            sel = ["_row"]
            for i, nm in enumerate(names):
                sel.append(f'{raw[i]} AS "{str(nm).replace(chr(34), chr(34) * 2)}"')
                sel.append(f'{raw[i]} AS "_col_{letters[i]}"')
            con.execute(f"CREATE VIEW t AS SELECT {', '.join(sel)} FROM _raw")
            marks = ",".join("?" * (ncols + 1))
            insert = f"INSERT INTO _raw VALUES ({marks})"

            # 分块：解析一块 -> 转换 -> 灌库 -> 丢掉。峰值内存只等于一块
            for a, b, chunk in sh.iter_cells(data_r1, r2, chunk_rows=chunk_rows):
                batch = []
                for rr in range(a, b + 1):
                    row = [rr]
                    has = False
                    for i in range(ncols):
                        cell = chunk.get((rr, c1 + i))
                        if cell is None:
                            row.append(None)
                            continue
                        if cell.is_formula and not cell.raw:
                            no_cache += 1
                        v = cell.raw
                        if v not in (None, ""):
                            has = True
                        if not numeric[i]:
                            row.append(v if v != "" else None)
                            continue
                        n = _to_number(v)
                        if n is not None:
                            row.append(n)
                        elif v is None or (isinstance(v, str) and v.strip() in _BLANK):
                            row.append(None)
                        else:
                            # 数值列里混进来的真文字：原样保留并计数。
                            # 静默变 NULL 会让 SUM 少算而不报警，这比报错更危险。
                            row.append(v)
                            coerce_count += 1
                            col = names[i]
                            coerce_by_col[col] = coerce_by_col.get(col, 0) + 1
                            coerce_first.setdefault(col, v)
                    if not has:
                        continue
                    kept_rows += 1
                    for i, v in enumerate(row[1:]):
                        if v is not None:
                            cols_meta[i + 1]["non_empty"] += 1
                    batch.append(row)
                if batch:
                    con.executemany(insert, batch)
                del chunk, batch

            cols_meta[0]["non_empty"] = kept_rows
            meta = {
                "cols_meta": cols_meta,
                "kept_rows": kept_rows,
                "no_cache": no_cache,
                "coerce_count": coerce_count,
                "coerce_by_column": coerce_by_col,
                "coerce_first": coerce_first,
                "hrow": hrow, "c1": c1, "c2": c2, "r2": r2,
                "cells": kept_rows * ncols,
            }
            return _answer(con, meta, stmt, limit, fpath, sheet)
    finally:
        # 表建好了就落盘，哪怕这次 SQL 本身写错了——错的是查询，不是数据。
        if meta and meta.get("cells", 0) >= sqlcache.MIN_CELLS:
            sqlcache.store(key, con, meta)
        con.close()


def _missing_hint(msg: str, cols_meta: list[dict]) -> str | None:
    """把「no such column: 规格型号」认回真表头，直接把该写的样子贴出去。

    真实底稿的表头带 `/`、空格、括号是常态（`规格型号/技术要求`）。SQL 里不加
    双引号时，`/` 被当除法、空格被当断词——SQLite 报出来的只是前半截
    「规格型号」，而它跟表里任何一列都不相等。调用方看到的是「没有这列」，
    其实列就在那儿，只是名字得整个括起来。一次真实任务里这一步花了整轮。
    """
    if "no such column:" not in msg:
        return None
    tail = msg.split("no such column:", 1)[1].strip()
    token = tail.strip("\"'`[] ")
    if not token or len(token) > 40:
        return None
    # 表格里写的是 A、AB 这种列字母；xl_read/xl_align 也按它报坐标。到了 SQL，
    # 表 t 只有表头原文和 `_col_A` 这种逃生列名，**没有**裸 A。模型第一轮实测就
    # 两次写下 COUNT(A)，旧报错只回一长串列名，没把它指回正确写法。
    base = token.rsplit(".", 1)[-1].strip("\"'`[] ").upper()
    if re.fullmatch(r"[A-Z]{1,3}", base) and any(
            str(m.get("col") or "").upper() == base for m in cols_meta):
        return (f"「{token}」里的 {base} 是 Excel 表格列字母，不是 SQL 列名。"
                f"表 t 没有按位置命名的裸字母列；按列锁定时写 \"_col_{base}\""
                f"（例如 COUNT(\"_col_{base}\") 或 t.\"_col_{base}\"），"
                "或者用双引号写表头原文。只有 _row 是内置的真实行号列。")
    names = [str(m.get("name")) for m in cols_meta]
    picks = [n for n in names if n == token] or [
        n for n in names if n != token and n.startswith(token)]
    if not picks:
        return None
    shown = []
    for n in picks[:3]:
        col = next((m.get("col") for m in cols_meta if str(m.get("name")) == n), None)
        quoted = '"' + n.replace('"', '""') + '"'
        shown.append(f"{quoted}" + (f"（列 {col}）" if col else ""))
    more = f" 等 {len(picks)} 个" if len(picks) > 3 else ""
    col0 = next((m.get("col") for m in cols_meta if str(m.get("name")) == picks[0]), None)
    esc = (f'不想碰引号就直接用 "_col_{col0}"' if col0
           else '不想碰引号就用 "_col_<列字母>"')
    return (f"没有叫「{token}」的列，表头里对得上的是 {'、'.join(shown)}{more}——"
            "表头原文带 / 空格 括号时，SQL 里必须整体加双引号；" + esc)


def _answer(con: sqlite3.Connection, meta: dict, stmt: str, limit: int,
            fpath: pathlib.Path, sheet: str) -> dict:
    """在（刚建好或缓存读回的）表上执行一条 SQL，拼返回。

    缓存命中和现场建库走的是同一段代码：两条路各写一遍"怎么执行、怎么报错"，
    迟早在一条上改、另一条上不改，而那种不一致只会以"缓存了的表报错不一样"
    这种最难查的形式出现。
    """
    cols_meta = meta["cols_meta"]
    try:
        cur = con.execute(stmt)
    except sqlite3.OperationalError as exc:
        # 「no such column: Col5」是最常见的返工来源：表头是中文，模型却按位置
        # 猜了个列名。把真实列名贴回去，省掉一整轮"试错—看报错—再试"。
        msg = str(exc)
        if "no such column" in msg:
            # 列名(位置) 一起给：只要位置，模型下次就不用猜列名。
            listed = " | ".join(
                f"{m['name']}({i})" for i, m in enumerate(cols_meta)
            )
            hint = _missing_hint(msg, cols_meta)
            raise ValueError(
                ((hint + "\n") if hint else "")
                + f"{msg}。表 t 的列（名(位置)）：{listed}"
                "。列名是表头原文，含空格或 SQL 保留字（AS/ORDER/GROUP…）要加双引号；"
                "没有表头的那几列叫「未命名7」这种"
            ) from None
        if "no such table" in msg:
            raise ValueError(
                f"{msg}。每次 xl_sql 只把本次选的 sheet 建成表 t，没有别的 "
                "sheet 名，也不是多表 join；跨表请分两次查询，再在调用方按 "
                "业务键/值域对齐合并。"
            ) from None
        raise
    fetched = cur.fetchmany(limit + 1)
    truncated = len(fetched) > limit
    rows = [list(r) for r in fetched[:limit]]
    columns = [d[0] for d in cur.description] if cur.description else []
    no_cache = meta["no_cache"]
    c1, c2, hrow, r2 = meta["c1"], meta["c2"], meta["hrow"], meta["r2"]
    return {
        "file": str(fpath), "sheet": sheet, "sql": stmt,
        "region": f"{col_letter(c1)}{hrow}:{col_letter(c2)}{r2}",
        "columns": columns,
        "types": [m["type"] for m in cols_meta],
        "rows": rows,
        "row_count": len(rows),
        "table_rows": meta["kept_rows"],
        "truncated": truncated,
        "limit": limit,
        "formula_no_cache": no_cache,
        "coerce_failed": {"count": meta["coerce_count"],
                          "by_column": meta.get("coerce_by_column") or {},
                          "samples": [{"column": c, "value": v}
                                      for c, v in list(
                                          (meta.get("coerce_first") or {}).items())[:3]]},
        "note": (f"{no_cache} 个公式格没有缓存值，这些格在 SQL 里是 NULL——"
                 f"要参与计算得先 xl_recalc" if no_cache else None),
    }
