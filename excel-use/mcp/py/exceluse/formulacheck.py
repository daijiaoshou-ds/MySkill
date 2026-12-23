# -*- coding: utf-8 -*-
"""公式模式体检：找"同列里唯一不像多数派"的那几格。

这是审计场景最怕的一类静默损坏：整列 `=B4-C4`，有一行被拖成了 `=B4-C3`。
**值算出来还是个数字**，Excel 不报错，人也看不出来——只有把它和同列其它行比。

判据不来自我们：多数派是从这一列自己的公式里数出来的，所以它换一个行业照样成立。
这也是它能进工具、而"哪一列是币种"不能进的原因（见 AGENTS.md 第三条）。

做法只有两步：

1. 把公式压成"形状"——引用按相对宿主格的行列偏移归一化，数字变 `#`、
   字符串变 `"S"`、函数名和运算符原样保留。于是 `=E9*F9` 和 `=E10*F10`
   形状相同，而 `=E9*F8` 不同。
2. 按列投票。多数派的占比就是置信度，没有阈值魔法。
"""
from __future__ import annotations

import re

# 引用与函数名的分界靠"后面跟不跟 ("：LOG10( 是函数，LOG10 是引用。
_REF = re.compile(r"(\$?)([A-Za-z]{1,3})(\$?)(\d{1,7})")

# 少于 3 个公式格时，多数派没有意义（2 个格子的"多数派"要么全同要么五五开）。
MIN_PER_COL = 3
# 多数派要真的占多数；60% 以下说明这列本来就写法不一，不报。
MIN_CONFIDENCE = 0.6


def _skip_string(s: str, i: int) -> int:
    """跳过一个 "..." 字面量（Excel 里两个连续引号是转义），返回结束位置。"""
    n = len(s)
    i += 1
    while i < n:
        if s[i] == '"':
            if i + 1 < n and s[i + 1] == '"':
                i += 2
                continue
            return i + 1
        i += 1
    return n


def _skip_quoted(s: str, i: int) -> int:
    """跳过 'My Sheet' 这种带引号的工作表名。"""
    n = len(s)
    i += 1
    while i < n:
        if s[i] == "'":
            if i + 1 < n and s[i + 1] == "'":
                i += 2
                continue
            return i + 1
        i += 1
    return n


def _norm(m: re.Match, row: int, col: int) -> str:
    """把一个引用归一化：绝对的保留字面，相对的换成相对宿主格的偏移。"""
    a1, letters, a2, digits = m.group(1), m.group(2).upper(), m.group(3), m.group(4)
    letters = letters.upper()
    if a1 and a2:
        return f"${letters}${digits}"
    cpart = f"${letters}" if a1 else str(_col_num(letters) - col)
    rpart = f"${digits}" if a2 else str(int(digits) - row)
    return f"<{cpart}|{rpart}>"


def _col_num(letters: str) -> int:
    n = 0
    for ch in letters:
        n = n * 26 + (ord(ch) - 64)
    return n


def shape(formula: str, row: int, col: int) -> str:
    """把一条公式压成与具体行列无关的"形状"，用来跟同列其它公式比。

    数字一律变 `#`：坏账计提比例列里 0.05/0.15/0.5/1 是**正常**的，
    按字面比会把整列都判成异常。
    """
    s = formula[1:] if formula[:1] == "=" else formula
    out: list[str] = []
    i, n = 0, len(s)
    while i < n:
        ch = s[i]
        if ch in " \t\r\n":
            i += 1
            continue
        if ch == '"':
            i = _skip_string(s, i)
            out.append('"S"')
            continue
        if ch == "'":
            j = _skip_quoted(s, i)
            out.append(s[i:j])
            i = j
            continue
        if ch.isdigit() or (ch == "." and i + 1 < n and s[i + 1].isdigit()):
            j = i
            while j < n and (s[j].isdigit() or s[j] == "."):
                j += 1
            # 科学计数法：1E5 是一个数字，不是"1E5"这个引用
            if j < n and s[j] in "eE":
                k = j + 1
                if k < n and s[k] in "+-":
                    k += 1
                if k < n and s[k].isdigit():
                    j = k
                    while j < n and s[j].isdigit():
                        j += 1
            out.append("#")
            i = j
            continue
        m = _REF.match(s, i)
        if m and not (i > 0 and (s[i - 1].isalnum() or s[i - 1] in "$_.")):
            j = m.end()
            k = j
            while k < n and s[k] == " ":
                k += 1
            if not (k < n and s[k] == "("):          # 后面跟 ( 就是函数名，不是引用
                if j < n and s[j] == ":":
                    m2 = _REF.match(s, j + 1)
                    if m2:
                        out.append(_norm(m, row, col) + ":" + _norm(m2, row, col))
                        i = m2.end()
                        continue
                out.append(_norm(m, row, col))
                i = j
                continue
        if ch.isalpha() or ch in "_\\":
            j = i
            while j < n and (s[j].isalnum() or s[j] in "_."):
                j += 1
            out.append(s[i:j])
            i = j
            continue
        out.append(ch)
        i += 1
    return "".join(out)


def check(book, sheet: str, region: str, max_total: int = 40) -> dict:
    """按列投票，返回偏离多数派的那些格子。

    `book` 是 kit.Book（公式视图）。不判断"哪边是对的"——多数派只是证据，
    判断权在调用方。
    """
    from collections import Counter

    from openpyxl.utils.cell import column_index_from_string, coordinate_from_string

    cells = book.formula_map(sheet, region)
    groups: dict[str, list[tuple[str, str, str]]] = {}
    arrays = 0
    for item in cells:
        if item.get("array"):
            # 数组公式一格管一片，跟同行其它格没有可比性
            arrays += 1
            continue
        letters, rnum = coordinate_from_string(item["cell"])
        col = column_index_from_string(letters)
        groups.setdefault(letters.upper(), []).append(
            (item["cell"], item["formula"], shape(item["formula"], rnum, col)))

    columns, anomalies, no_majority = [], [], []
    for colname in sorted(groups, key=column_index_from_string):
        rows = groups[colname]
        total = len(rows)
        counts = Counter(s for _, _, s in rows)
        top_shape, top_n = counts.most_common(1)[0]
        entry = {"col": colname, "formulas": total, "majority": top_n,
                 "confidence": round(top_n / total, 2)}
        if total < MIN_PER_COL or top_n / total < MIN_CONFIDENCE or top_n < 2:
            no_majority.append(colname)
            columns.append({**entry, "pattern": None})
            continue
        # 拿一格"多数派"当例子：形状字符串给人看没用，真实公式才有用。
        ref_cell, ref_formula = next((c, f) for c, f, s in rows if s == top_shape)
        entry["example"] = {"cell": ref_cell, "formula": ref_formula}
        columns.append({**entry, "pattern": top_shape})
        for cell, formula, s in rows:
            if s != top_shape:
                anomalies.append({"cell": cell, "formula": formula, "like": ref_cell,
                                  "like_formula": ref_formula,
                                  "confidence": entry["confidence"]})

    anomalies.sort(key=lambda a: (len(a["cell"]), a["cell"]))
    return {
        "sheet": sheet,
        "region": region,
        "scanned": {"formulas": len(cells), "columns": len(groups),
                    "array_skipped": arrays, "no_majority": no_majority},
        "columns": columns,
        "anomalies": anomalies[:max_total],
        "anomalies_total": len(anomalies),
        "truncated": len(anomalies) > max_total,
    }
