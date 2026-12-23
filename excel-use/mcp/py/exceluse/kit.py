# -*- coding: utf-8 -*-
"""kit：改表的手脚。稳定的、笨的小 API，故意不认识"结构"。

为什么不做 xl_detect_header() 之类的？因为表格结构无法穷举。
工具只提供：读一格、写一格、按模板往下填、留痕、重算、核对。
"""
from __future__ import annotations

import csv
import io
import json
import pathlib
import posixpath
import re
import zipfile
from contextlib import ExitStack, closing
from copy import copy
from datetime import datetime
from unicodedata import east_asian_width

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter, range_boundaries

# "不改这个格子的值"的哨兵。用它把"没给 value"和"给了 value=null"分开：
# op 里只写 number_format 时，前者是"只想改格式"，后者是"我要清空"。
# 不分的结果是：调格式顺手把数据抹了，而且不报错。
_KEEP = object()


from .numfmt import format_number

# Excel 能写进格子的错误值，**只留这一份**。以前这里只有七种，而 Excel 365
# 的动态数组（#SPILL! / #CALC!）、Python in Excel（#PYTHON!）、外部数据
# （#GETTING_DATA）全都扫不到——体检报"没发现错误"，图上却是一片红。
# 按长度倒序：将来要做前缀匹配时，短的那个不会先把长的抢走。
ERROR_TOKENS = (
    "#GETTING_DATA",
    "#BLOCKED!", "#UNKNOWN!", "#CONNECT!", "#TIMEOUT!",
    "#PYTHON!",
    "#DIV/0!", "#VALUE!", "#SPILL!", "#FIELD!",
    "#NAME?", "#NULL!", "#CALC!", "#BUSY!",
    "#NUM!", "#REF!",
    "#N/A",
)


def _has_formula(value) -> bool:
    """这一格是不是公式格（普通公式和 CSE 数组公式都算）。"""
    return (isinstance(value, str) and value.startswith("=")) or hasattr(value, "text")


def has_vba(path) -> bool:
    """这份工作簿里到底有没有宏（`vbaProject.bin`）。

    按内容判断，不按后缀：实测一份叫 .xlsm 的审计 TB 里根本没有 vbaProject.bin——
    扩展名是 macro-enabled，内容不是。按后缀拦会把这类文件无谓地挡在门外。
    """
    import zipfile
    try:
        with zipfile.ZipFile(path) as z:
            return any(n.lower().endswith("vbaproject.bin") for n in z.namelist())
    except (OSError, zipfile.BadZipFile):
        return False


_H_ALIGN = {"general", "left", "center", "right", "fill", "justify",
            "centerContinuous", "distributed"}
_V_ALIGN = {"top", "center", "bottom", "justify", "distributed"}
_BORDER_STYLES = {
    "thin": "thin", "medium": "medium", "thick": "thick", "double": "double",
    "dashed": "dashed", "dotted": "dotted", "hair": "hair",
    "dashdot": "dashDot", "dashdotdot": "dashDotDot",
    "mediumdashed": "mediumDashed", "mediumdashdot": "mediumDashDot",
    "mediumdashdotdot": "mediumDashDotDot", "slantdashdot": "slantDashDot",
}
_BORDER_SIDES = ("left", "right", "top", "bottom")


def _norm_color(value: str) -> str:
    """6 位或 8 位十六进制 → openpyxl 的 RRGGBBAA/ARGB 串。"""
    c = str(value).strip().lstrip("#")
    if len(c) == 6:
        c = "FF" + c
    if len(c) != 8 or any(ch not in "0123456789abcdefABCDEF" for ch in c):
        raise ValueError(f"颜色写法不对：{value!r}（要 FFFF00 这种 6 位或 8 位十六进制）")
    return c.upper()


def _make_border(spec):
    """border 可以是 "thin"（四边）或 {"style":"thin","sides":["bottom"],"color":"000000"}。"""
    from openpyxl.styles import Border, Side
    if isinstance(spec, str):
        raw = spec.strip()
        if raw.lower() in ("", "none"):
            return Border()
        style = _BORDER_STYLES.get(raw.lower())
        if not style:
            raise ValueError(f"不认识的边框样式：{spec!r}；可选 {', '.join(sorted(_BORDER_STYLES))} 或 none")
        return Border(**{s: Side(style=style) for s in _BORDER_SIDES})
    if isinstance(spec, dict):
        raw = str(spec.get("style") or "thin")
        if raw.lower() in ("", "none"):
            return Border()
        style = _BORDER_STYLES.get(raw.lower())
        if not style:
            raise ValueError(f"不认识的边框样式：{raw!r}；可选 {', '.join(sorted(_BORDER_STYLES))} 或 none")
        sides = spec.get("sides") or _BORDER_SIDES
        if isinstance(sides, str):
            sides = [sides]
        color = _norm_color(spec.get("color") or "000000")
        kw = {}
        for s in sides:
            if s not in _BORDER_SIDES:
                raise ValueError(f"border.sides 只能是 {'/'.join(_BORDER_SIDES)}：{s!r}")
            kw[s] = Side(style=style, color=color)
        return Border(**kw)
    raise ValueError("border 要给样式字符串（如 thin）或对象 {style, sides?, color?}")


def _style_cell(cell, *, bold=None, fill=None, wrap=None, horizontal=None,
                vertical=None, font_color=None, border=None) -> None:
    """把一次写入里所有"外观"参数落到一个格上；两个入口共用，行为只留一份。"""
    if fill is not None:
        from openpyxl.styles import PatternFill
        cell.fill = PatternFill("solid", fgColor=_norm_color(fill))
    if wrap is not None or horizontal is not None or vertical is not None:
        al = copy(cell.alignment)
        if wrap is not None:
            al.wrap_text = bool(wrap)
        if horizontal is not None:
            if horizontal not in _H_ALIGN:
                raise ValueError(f"horizontal 只能是 {'/'.join(sorted(_H_ALIGN))}：{horizontal!r}")
            al.horizontal = horizontal
        if vertical is not None:
            if vertical not in _V_ALIGN:
                raise ValueError(f"vertical 只能是 {'/'.join(sorted(_V_ALIGN))}：{vertical!r}")
            al.vertical = vertical
        cell.alignment = al
    if bold is not None or font_color is not None:
        fnt = copy(cell.font)
        if bold is not None:
            fnt.bold = bool(bold)
        if font_color is not None:
            fnt.color = _norm_color(font_color)
        cell.font = fnt
    if border is not None:
        cell.border = _make_border(border)


class Book:
    def __init__(self, path: str | pathlib.Path, create: bool = False):
        self.path = pathlib.Path(path)
        if create:
            # 交付表常常是**从零生成**的：以前 file 必须已存在，逼得人用 openpyxl
            # 造表再拿 xl_recalc 补缓存——"别两套混用"那条规矩就此作废。新建也是
            # 机制（一张空表 + 写入），不是业务语义。
            from openpyxl import Workbook
            self.wb = Workbook()
            self._created = True
        else:
            # 从内存读，不是从路径读：openpyxl 的读取器把 ZipFile 留在引用环里，
            # 文件句柄要等 gc 才放。Windows 上原地写（out == file）最后那步
            # os.replace 就会报 PermissionError——看着像权限问题，其实是自己
            # 开着的句柄，而且 gc 恰好跑到时又能过，时灵时不灵。
            self.wb = load_workbook(io.BytesIO(self.path.read_bytes()), data_only=False)
            self._created = False
        self._wv = None                                        # 值视图（只读，懒加载）
        self.log: list[dict] = []

    def values_wb(self):
        """缓存值视图。

        openpyxl 一个工作簿只能选一种视图：data_only=False 拿到公式原文，
        data_only=True 拿到上次 Excel 算完存下的结果。所以读"值"必须换一本书。
        以前 read(as="value") 用的还是公式视图，公式格返回的是 "=SUM(...)" 本身，
        和 as="formula" 完全一样——这个坑是拿它真做一遍账才发现的。
        """
        if self._wv is None:
            self._wv = self.wb if not self.path.exists() else \
                load_workbook(io.BytesIO(self.path.read_bytes()), data_only=True)
        return self._wv

    # ------------------------------------------------------------ read
    def formula_map(self, sheet: str, region: str) -> list[dict]:
        """列出区域里的公式格：坐标 + 公式全文。"""
        ws = self.wb[sheet]
        c1, r1, c2, r2 = range_boundaries(region)
        hits = []
        for r in range(r1, r2 + 1):
            for c in range(c1, c2 + 1):
                cell = ws.cell(row=r, column=c)
                if isinstance(cell.value, str) and cell.value.startswith("="):
                    hits.append({"cell": cell.coordinate, "formula": cell.value})
                elif hasattr(cell.value, "text"):
                    hits.append({"cell": cell.coordinate,
                                 "formula": getattr(cell.value, "text", None),
                                 "array": True, "ref": getattr(cell.value, "ref", None)})
        return hits

    # ------------------------------------------------------------ write
    def set(self, sheet: str, a1: str, value=_KEEP, number_format: str | None = None,
            style_from: str | None = None, bold: bool | None = None,
            fill: str | None = None, wrap: bool | None = None,
            source: str | None = None,
            horizontal: str | None = None, vertical: str | None = None,
            font_color: str | None = None, border=None, row_height: float | None = None) -> dict:
        ws = self.wb[sheet]
        cell = ws[a1]
        before = _jsonable(cell.value)
        if value is not _KEEP:
            cell.value = value
        if number_format:
            cell.number_format = number_format
        if style_from:
            src = ws[style_from]
            cell.font = copy(src.font)
            cell.alignment = copy(src.alignment)
            cell.border = copy(src.border)
            cell.fill = copy(src.fill)
        _style_cell(cell, bold=bold, fill=fill, wrap=wrap, horizontal=horizontal,
                    vertical=vertical, font_color=font_color, border=border)
        if row_height is not None:
            self.set_row_height(sheet, cell.row, cell.row, row_height)
        if isinstance(value, str) and value.startswith("="):
            cell.data_type = "f"
        self.log.append({"sheet": sheet, "cell": a1,
                         "before": before,
                         "after": "（只改格式，值未动）" if value is _KEEP else value,
                         "kind": "format" if value is _KEEP
                         else ("formula" if isinstance(value, str) and value.startswith("=") else "value"),
                         "source": source})
        return self.log[-1]

    def set_row_height(self, sheet: str, r1: int, r2: int, height: float) -> None:
        """设置一段行的行高。抽出来是为了让 cell / merge / range 三种写法走同一个口。"""
        ws = self.wb[sheet]
        for r in range(r1, r2 + 1):
            ws.row_dimensions[r].height = height

    def set_width(self, sheet: str, col: str, width: float) -> dict:
        self.wb[sheet].column_dimensions[col].width = width
        self.log.append({"sheet": sheet, "cell": f"{col}:列宽", "before": None,
                         "after": width, "kind": "column_width"})
        return self.log[-1]

    def insert_rows(self, sheet: str, at: int, count: int = 1,
                    template_row: int | None = None,
                    extend_totals: bool = True) -> dict:
        """在 at 行之前插 count 行，可从 template_row 继承样式与公式。

        为什么需要它：底稿的明细区通常只留固定几行（比如 3 行），客户有 5 个
        科目就没有落点了。人做这件事是"右键插入行"，引擎会把合计区自动撑开；
        openpyxl 的 insert_rows 只挪格子、**不动公式文本**——实测插完两行，
        合计仍然是 =SUM(C4:C6)，新行不进合计，而且不报错。审计里这叫静默少算。

        这里做三件事，并逐条写进改动记录：
          1. 插行
          2. 新行的字体/边框/填充/数字格式/公式从 template_row 复制（公式用
             Translator 逐行平移：=ROUND(F6*0.05,2) → =ROUND(F7*0.05,2)）
          3. 全表公式的引用跟着调整（规则见 _shift_range），并报告改了哪些

        extend_totals 控制"刚好贴在插入点上方"的区间要不要一并撑开：
        合计行通常紧贴明细区下一行，=SUM(C4:C6) 在第 7 行前插行时，按"只移不改"
        的规则不会包含新行。默认撑开——这是底稿里绝大多数情况下的意图。
        """
        ws = self.wb[sheet]
        if at < 1:
            raise ValueError("at 必须 >= 1")
        if count < 1:
            raise ValueError("count 必须 >= 1")
        if template_row is not None and template_row >= at:
            raise ValueError(
                f"template_row={template_row} 必须在 at={at} 之上："
                f"插行会把模板行自己也推下去，复制到的就不是你想的那一行")

        from openpyxl.worksheet.formula import ArrayFormula
        max_col = ws.max_column or 1
        tmpl: list[dict] = []
        if template_row is not None:
            for c in range(1, max_col + 1):
                cell = ws.cell(row=template_row, column=c)
                tmpl.append({
                    "col": c,
                    "font": copy(cell.font), "border": copy(cell.border),
                    "fill": copy(cell.fill), "align": copy(cell.alignment),
                    "fmt": cell.number_format,
                    "formula": cell.value if isinstance(cell.value, str)
                    and cell.value.startswith("=") else None,
                    # CSE/数组公式不是 str，isinstance 判断会把它当"这格没公式"，
                    # 于是插出来的行是空的——而模板行的承诺恰恰是"继承公式"。
                    # 实测：模板行 S4 是 ArrayFormula，插 10 行后 S5:S14 全空。
                    "array": cell.value if hasattr(cell.value, "text")
                    and hasattr(cell.value, "ref") else None,
                })

        # 插行前记下所有公式的位置与文本——插完后位置被推走，文本却还是旧的
        before: list[tuple[int, int, str]] = []
        arrays: list[tuple[int, int, object]] = []
        for row in ws.iter_rows():
            for cell in row:
                if isinstance(cell.value, str) and cell.value.startswith("="):
                    before.append((cell.row, cell.column, cell.value))
                elif hasattr(cell.value, "ref") and hasattr(cell.value, "text"):
                    arrays.append((cell.row, cell.column, cell.value))

        # 别的表里指向本表的引用，openpyxl 一律不动（它只挪本表的格子）。
        # 不猜、不改，但必须报——静默指向旧行号在审计里比报错难查得多。
        stale = self._cross_sheet_refs(sheet)

        ws.insert_rows(at, count)
        _shift_merges(ws, "row", at, count, +1)
        _shift_sizes(ws, "row", at, count, +1)

        # 数组公式的 ref 必须跟着走。openpyxl 的 insert_rows 只搬格子，
        # 搬过去的那份 ArrayFormula 里还写着旧 ref——公式在 S8、ref 还写 S5，
        # Excel 打开就是把公式和区域对不上。
        for row, _col, arr in arrays:
            if row >= at:
                try:
                    arr.ref = _shift_range(arr.ref, at, count, False)
                except Exception:            # ref 形状不认识就留着，别因此整单失败
                    pass

        arrays_uncloneable: list[str] = []
        filled = 0
        for i in range(count):
            r = at + i
            for t in tmpl:
                cell = ws.cell(row=r, column=t["col"])
                cell.font = copy(t["font"])
                cell.border = copy(t["border"])
                cell.fill = copy(t["fill"])
                cell.alignment = copy(t["align"])
                cell.number_format = t["fmt"]
                if t["formula"]:
                    from openpyxl.formula.translate import Translator
                    origin = f"{get_column_letter(t['col'])}{template_row}"
                    target = f"{get_column_letter(t['col'])}{r}"
                    cell.value = Translator(t["formula"], origin=origin).translate_formula(target)
                    cell.data_type = "f"
                if t.get("array") is not None:
                    origin = f"{get_column_letter(t['col'])}{template_row}"
                    target = f"{get_column_letter(t['col'])}{r}"
                    text = _array_text(t["array"])
                    if text:
                        from openpyxl.formula.translate import Translator
                        cell.value = ArrayFormula(
                            target,
                            Translator(text, origin=origin).translate_formula(target))
                        cell.data_type = "f"
                    else:
                        # 跨多格的数组公式没法按行克隆（一个 ref 管一片），
                        # 不猜，点名让人自己处理。
                        arrays_uncloneable.append(f"{origin}→{target}")
                filled += 1

        moved: list[dict] = []
        for row, col, text in before:
            new_text, changed = _adjust_formula(text, at, count, extend_totals)
            new_row = row + count if row >= at else row
            if changed:
                cell = ws.cell(row=new_row, column=col)
                cell.value = new_text
                cell.data_type = "f"
                moved.append({"cell": cell.coordinate, "before": text, "after": new_text})

        risky = [h for h in stale if not h["safe"]]
        entry = {"sheet": sheet, "cell": f"{at}:插入{count}行", "before": None,
                 "after": (f"第 {at} 行前插入 {count} 行"
                           + (f"，样式与公式继承自第 {template_row} 行" if template_row else "")
                           + (f"；公式引用调整 {len(moved)} 处" if moved else "")
                           + (f"；{len(risky)} 处跨表引用未调整" if risky else "")
                           + (f"；{len(arrays_uncloneable)} 处数组公式跨多格，未克隆"
                              if arrays_uncloneable else "")),
                 "kind": "insert_rows", "cells": filled, "moved": moved,
                 "totals": [m for m in moved
                            if any(k in (m.get("before") or "").upper()
                                   for k in ("SUBTOTAL", "SUM("))][:20],
                 "arrays_uncloneable": arrays_uncloneable[:20],
                 "cross_sheet_stale": risky[:20],
                 "cross_sheet_stale_total": len(risky),
                 "cross_sheet_safe_total": len(stale) - len(risky)}
        if len(risky) > 20:
            entry["cross_sheet_stale_note"] = f"只列前 20 处，共 {len(risky)} 处"
        self.log.append(entry)
        return entry

    # ------------------------------------------------------------ sheet
    def add_sheet(self, name: str, index: int | None = None,
                  after: str | None = None) -> dict:
        """新增一张空工作表，默认追加在最后。

        为什么需要它：原来只能往**已有**工作表里写，于是「搬运说明」「核对」这类
        交付时几乎必加的说明表，唯一出路是绕开工具去用 openpyxl——一旦绕开，
        插行撑合计、公式继承、改动记录就全都拿不到了。一次真实搬运任务里，
        工具负责读、openpyxl 负责写，写的那半边一个操作都没用上。

        为什么还要位置：交付表的顺序是给看的人排的——「主要物料小结」该在第 2 张，
        而"只能在最后"的代价是整本重建（真实任务里为此把 6 张表全重写了一遍）。
        位置只是顺序，不动任何单元格，所以它不会碰到合计区间和公式引用。

        `index` 是 1-based（第几张），`after` 是"插到哪张表后面"，二选一。
        用表名比用序号稳：序号会因为别人的增删而漂。

        同名必须报错：静默复用会把两张表的记录混在一起。
        """
        if name in self.wb.sheetnames:
            raise ValueError(f"工作表 {name!r} 已存在，不重复新建")
        if index is not None and after is not None:
            raise ValueError("index 与 after 二选一：给位置用 index，给参照表用 after")
        total = len(self.wb.sheetnames)
        if after is not None:
            if after not in self.wb.sheetnames:
                raise ValueError(
                    f"after={after!r} 不存在；现在是这 {total} 张："
                    + "、".join(map(repr, self.wb.sheetnames)))
            pos = self.wb.sheetnames.index(after) + 2       # after 的下一张
        elif index is not None:
            pos = int(index)
            if not (1 <= pos <= total + 1):
                raise ValueError(
                    f"index={index} 越界：现在 {total} 张，能插的位置是 "
                    f"1~{total + 1}（1 = 最前，{total + 1} = 最后）")
        else:
            pos = total + 1
        self.wb.create_sheet(title=name, index=pos - 1)     # openpyxl 是 0-based
        where = self.wb.sheetnames.index(name) + 1
        self.log.append({"sheet": name, "cell": "整表", "before": None,
                         "after": f"新增工作表，在第 {where} 张（共 {len(self.wb.sheetnames)} 张）",
                         "kind": "add_sheet"})
        return self.log[-1]

    def merge(self, sheet: str, region: str) -> dict:
        """合并一块区域。只有左上角的值留得下来，其余格会被丢弃。

        所以合并前先查：右上角以外还有非空格就报错——`merge_cells` 不会告诉你
        "我把三个数吃了"，它只是安静地合并。这跟插行不撑合计是同一类失败。
        """
        ws = self.wb[sheet]
        c1, r1, c2, r2 = range_boundaries(region)
        if (r1, c1) != (r2, c2):
            lost = [ws.cell(row=r, column=c).coordinate
                    for r in range(r1, r2 + 1) for c in range(c1, c2 + 1)
                    if (r, c) != (r1, c1)
                    and ws.cell(row=r, column=c).value not in (None, "")]
            if lost:
                raise ValueError(f"合并 {region} 会吞掉 {len(lost)} 个非空格"
                                 f"（{'、'.join(lost[:6])}）；先把值挪到左上角再合")
        ws.merge_cells(start_row=r1, start_column=c1, end_row=r2, end_column=c2)
        self.log.append({"sheet": sheet, "cell": region, "before": None,
                         "after": "合并单元格", "kind": "merge"})
        return self.log[-1]

    def delete_rows(self, sheet: str, at: int, count: int = 1) -> dict:
        """删掉 at 起的 count 行，并把公式引用收回来。

        insert_rows 的反向操作，同样是 openpyxl 的死角：delete_rows 只把格子
        往上挪，**公式文本不动**。删掉明细区 5 行之后 =SUM(C4:C9) 仍然写着
        C4:C9，合计多算 5 行。不报错，而且比插行更隐蔽——插行是少算，删行是多算，
        两个方向都不报警。

        规则与插行对称：
          - 引用整段在被删块下方：整体上移 count
          - 引用与被删块交叠：被删的那几行从区间里剪掉
          - 引用整段落在被删块里：改不动，原样留着并点名（换成任何别的行号都是猜）
        """
        ws = self.wb[sheet]
        if at < 1:
            raise ValueError("at 必须 >= 1")
        if count < 1:
            raise ValueError("count 必须 >= 1")
        last = ws.max_row or 0
        if at + count - 1 > last:
            raise ValueError(f"要删第 {at}~{at + count - 1} 行，但这张表只到第 {last} 行")

        stale = self._cross_sheet_refs(sheet)
        before = [(c.row, c.column, c.value) for row in ws.iter_rows() for c in row
                  if isinstance(c.value, str) and c.value.startswith("=")]

        ws.delete_rows(at, count)
        merged_dropped = _shift_merges(ws, "row", at, count, -1)
        size_dropped = _shift_sizes(ws, "row", at, count, -1)

        moved, lost_cells = [], []
        for row, col, text in before:
            if at <= row < at + count:
                continue                       # 公式随行一起没了
            new_text, changed, lost = _adjust_formula_del(text, at, count)
            new_row = row - count if row >= at + count else row
            if changed:
                cell = ws.cell(row=new_row, column=col)
                cell.value = new_text
                cell.data_type = "f"
                moved.append({"cell": cell.coordinate, "before": text, "after": new_text})
            if lost:
                lost_cells.append({"cell": f"{get_column_letter(col)}{new_row}",
                                   "refs": lost})

        risky = [h for h in stale if not h["safe"]]
        entry = {"sheet": sheet, "cell": f"{at}:删除{count}行", "before": None,
                 "after": f"删除第 {at}~{at + count - 1} 行"
                          + (f"；公式引用收回 {len(moved)} 处" if moved else "")
                          + (f"；{len(lost_cells)} 处引用整个落在被删行里，未改"
                             if lost_cells else "")
                          + (f"；{merged_dropped} 个合并区间随之消失"
                             if merged_dropped else "")
                          + (f"；{size_dropped} 条行高没了" if size_dropped else "")
                          + (f"；{len(risky)} 处跨表引用未调整" if risky else ""),
                 "kind": "delete_rows", "moved": moved,
                 "merges_dropped": merged_dropped,
                 "sizes_dropped": size_dropped,
                 "totals": [m for m in moved
                            if any(k in (m.get("before") or "").upper()
                                   for k in ("SUBTOTAL", "SUM("))][:20],
                 "unresolvable": lost_cells[:20],
                 "cross_sheet_stale": risky[:20],
                 # 与 insert_rows 对齐：有总数才能在投递层说清"几处里列了几处"
                 "cross_sheet_stale_total": len(risky),
                 "cross_sheet_safe_total": len(stale) - len(risky)}
        self.log.append(entry)
        return entry

    def delete_cols(self, sheet: str, at, count: int = 1) -> dict:
        """删掉 at 起的 count 列（at 收列字母，也收数字）。

        与 delete_rows 有一处**故意的不同**：不调整公式引用，只点名。

        为什么：删列在真实任务里几乎都是版面清理——布局留下的空列、自己加错的
        列、源表带来的不要的列。这三种里，被删的列本来就不该再参与计算，引用它的
        公式通常也是该一起没的。而"删掉中间一列之后 =SUM(K2:L2) 该收成 K2:L2
        还是整段不动"，取决于作者想让这一格算什么，工具猜就是替人做主。
        这条和跨表引用一个规矩：**不猜，但必须可见。**

        值、合并区间、列宽这三样是机械的，必须跟着走——不跟就会坏，而且多半是
        "一打开就看得见"的坏：合并还盖到 M 而数据只到 L，列宽留在原字母上。
        """
        from openpyxl.utils import column_index_from_string, get_column_letter

        ws = self.wb[sheet]
        if isinstance(at, str):
            s = at.strip().replace("$", "")
            if s.isdigit():
                col = int(s)
            else:
                try:
                    col = column_index_from_string(s.upper())
                except ValueError:
                    raise ValueError(
                        f"at={at!r} 不是一个列：给列字母（K）或列号（11）") from None
        else:
            col = int(at)
        count = int(count)
        if col < 1:
            raise ValueError("at 必须 >= 1")
        if count < 1:
            raise ValueError("count 必须 >= 1")
        last = ws.max_column or 0
        if col + count - 1 > last:
            raise ValueError(
                f"要删第 {get_column_letter(col)}~"
                f"{get_column_letter(col + count - 1)} 列，但这张表只到 "
                f"{get_column_letter(max(last, 1))} 列")

        # 删掉的内容要报：删错列是这类操作最可能的失误
        dropped, samples = 0, []
        for r in range(1, (ws.max_row or 0) + 1):
            for c in range(col, col + count):
                v = ws.cell(row=r, column=c).value
                if v not in (None, ""):
                    dropped += 1
                    if len(samples) < 3:
                        samples.append(_preview(v))

        stale = _formulas_touching_cols(self.wb, sheet, col)

        ws.delete_cols(col, count)
        merged_dropped = _shift_merges(ws, "col", col, count, -1)
        size_dropped = _shift_sizes(ws, "col", col, count, -1)

        where = (get_column_letter(col) if count == 1
                 else f"{get_column_letter(col)}~{get_column_letter(col + count - 1)}")
        desc = f"删除第 {where} 列"
        if dropped:
            desc += f"；带走 {dropped} 个非空格（{'、'.join(samples)}）"
        if merged_dropped:
            desc += f"；{merged_dropped} 个合并区间随之消失"
        if size_dropped:
            desc += f"；{size_dropped} 条列宽/行高没了"
        if stale:
            desc += f"；{len(stale)} 处公式引用了这几列右侧，未调整"
        entry = {"sheet": sheet, "cell": f"{where}:删除{count}列", "before": None,
                 "after": desc, "kind": "delete_col",
                 "cells_dropped": dropped, "samples": samples,
                 "formula_stale": stale[:50], "formula_stale_count": len(stale)}
        self.log.append(entry)
        return entry

    def _cross_sheet_refs(self, sheet: str) -> list[dict]:
        """扫全簿，找出引用了本表的公式（含本表里写全名的自引用）。

        `=SUM(明细!C4:C6)` 写在本表或其他表里，插行后都会指向旧行号，而
        openpyxl 只挪格子不改公式文本。整列/整行引用（`明细!C:C`）不受插行
        影响，标 safe 不报——报它只会稀释真正要看的那几条。
        """
        from openpyxl.formula import Tokenizer

        hits: list[dict] = []
        seen: set[tuple[str, str]] = set()
        for other in self.wb.worksheets:
            if (other.max_row or 1) * (other.max_column or 1) > 300_000:
                continue                    # 超大表跳过：插入本来也不是它的场景
            for row in other.iter_rows():
                for cell in row:
                    v = cell.value
                    if not (isinstance(v, str) and v.startswith("=")):
                        continue
                    key = (other.title, cell.coordinate)
                    if key in seen:
                        continue
                    try:
                        items = Tokenizer(v).items
                    except Exception:
                        continue
                    for t in items:
                        if t.type != "OPERAND" or t.subtype != "RANGE" or "!" not in t.value:
                            continue
                        ref_sheet, _, addr = t.value.rpartition("!")
                        if ref_sheet.strip("'").replace("''", "'") != sheet:
                            continue
                        seen.add(key)
                        whole = bool(_WHOLE_COL.match(addr) or _WHOLE_ROW.match(addr))
                        hits.append({"sheet": other.title, "cell": cell.coordinate,
                                     "ref": t.value, "formula": v, "safe": whole})
                        break
        return hits

    def set_range(self, sheet: str, region: str, values=None, formula: str | None = None,
                  number_format: str | None = None, style_from: str | None = None,
                  source: str | None = None, values_file: str | None = None,
                  encoding: str | None = None, fill: str | None = None,
                  wrap: bool | None = None, row_height: float | None = None,
                  allow_array_break: bool = False, bold: bool | None = None,
                  horizontal: str | None = None, vertical: str | None = None,
                  font_color: str | None = None, border=None) -> dict:
        """往一整块区域写：要么给一条公式（相对引用逐格平移），要么给算好的值矩阵。

        两种写法各有各的用途，别混：
          - formula：`=E5+D5` 写进 F5:F113。人做这件事是"填一个、双击右下角"，
            Excel 自己把行号加一。模型手算 109 条相对引用必然出错——这不是模型不行，
            是让人去干"按一下 FillDown"的活。这里用 openpyxl 的 Translator 平移。
          - values：Python/SQL 把脏活（去空格、拆括号负数、跨表匹配）干完，
            算出干净的矩阵一次灌进去。2000 行 1 次调用，而不是 2000 条 ops JSON。
          - values_file：同上，但数据在 CSV/TSV/JSON 里。**几百行以上就该用它**——
            624 行 × 20 列的内联 JSON 是 117KB，50 万行是 100MB，这种体量不该
            经过 JSON 和命令行。

        两种都可以只给一部分行：区域 100 行、矩阵给 20 行，就只写前 20 行，
        返回里的 rows_written 会说清楚写了多少，不静默补空。
        """
        ws = self.wb[sheet]
        c1, r1, c2, r2 = range_boundaries(region)
        nr, nc = r2 - r1 + 1, c2 - c1 + 1
        if nr <= 0 or nc <= 0:
            raise ValueError(f"区域 {region} 无效")
        if values_file and values is not None:
            raise ValueError("values 与 values_file 二选一")
        if values_file and formula is not None:
            raise ValueError("formula 与 values_file 二选一：一个写公式，一个灌数据")

        from_file = values_file is not None
        first_before = _jsonable(ws.cell(row=r1, column=c1).value)
        styled = ws[style_from] if style_from else None

        fmt_only = (values is None and formula is None and not from_file)

        # 数据先读进来：单格 region 要按它的实际形状撑开，而"撑开"必须发生在
        # 数组公式检查之前——否则撑进 CSE 区里时，检查只看了 A1 那一格。
        if from_file:
            values = read_matrix(values_file, encoding)
        start_ref = f"{get_column_letter(c1)}{r1}"
        expanded = False
        if formula is None and nr == 1 and nc == 1:
            grow_r, grow_c = _shape_of(values)
            if grow_r > 1 or grow_c > 1:
                nr, nc = grow_r, grow_c
                r2, c2 = r1 + grow_r - 1, c1 + grow_c - 1
                region = f"{start_ref}:{get_column_letter(c2)}{r2}"
                expanded = True

        # 只刷格式可以落在数组公式上（不动值），真要写值/写公式才拦
        if not fmt_only and not allow_array_break:
            spans = _array_spans_in(ws, c1, r1, c2, r2)
            if spans:
                raise ValueError(
                    f"{region} 里有数组公式（CSE）：{'、'.join(spans[:4])}"
                    f"{' 等' if len(spans) > 4 else ''}。整块重写会把它拆成"
                    "一格一条独立公式——聚合型 CSE 会算错且不报错。"
                    "确认要拆就给 allow_array_break=true；只想改别的列就绕开这几列")

        if formula is not None:
            from openpyxl.formula.translate import Translator
            anchor = ws.cell(row=r1, column=c1).coordinate
            tr = Translator(formula, origin=anchor)
            targets = [(r, c, tr.translate_formula(ws.cell(row=r, column=c).coordinate))
                       for r in range(r1, r2 + 1) for c in range(c1, c2 + 1)]
        elif fmt_only:
            # 只给 number_format / style_from 时，"刷格式"是合法需求（金额列改千分位、
            # 整块套边框）。原来这里走 _normalize_values(None) 直接报"没有数据行"，
            # 而单格路径（Book.set）遇到同样意图却是把值清成 None——同一个意图两种
            # 行为，其中一种是数据丢失。统一成"不动值"。
            targets = [(r, c, _KEEP)
                       for r in range(r1, r2 + 1) for c in range(c1, c2 + 1)]
        else:
            grid = _normalize_values(values, nr, nc, region)
            if not grid:
                raise ValueError(f"{values_file or 'values'} 里没有数据行")
            targets = [(r1 + ri, c1 + ci_, val)
                       for ri, row in enumerate(grid) for ci_, val in enumerate(row)]

        for r, c, val in targets:
            cell = ws.cell(row=r, column=c)
            if val is not _KEEP:
                cell.value = val
            if val is not _KEEP and isinstance(val, str) and val.startswith("="):
                # 文件里 `=` 开头的一律当文本：凭证号、备注、以等号开头的编码都常见。
                # 内联 values 保持原语义（= 开头即公式）——要写公式请用 formula 或内联。
                cell.data_type = "s" if from_file else "f"
            if number_format:
                cell.number_format = number_format
            elif styled is not None:
                cell.number_format = styled.number_format
            if styled is not None:
                cell.font = copy(styled.font)
                cell.alignment = copy(styled.alignment)
                cell.border = copy(styled.border)
                cell.fill = copy(styled.fill)
            _style_cell(cell, bold=bold, fill=fill, wrap=wrap, horizontal=horizontal,
                        vertical=vertical, font_color=font_color, border=border)

        if row_height is not None:
            self.set_row_height(sheet, r1, r2, row_height)

        rows_written = len({r for r, _, _ in targets})
        if formula is not None:
            desc = f"{formula}  →  逐格平移，共 {len(targets)} 格"
        elif fmt_only:
            desc = f"只改格式（{number_format or style_from}），{len(targets)} 格的值未动"
        else:
            origin = f"来自 {pathlib.Path(values_file).name}，" if from_file else ""
            desc = f"{origin}{len(targets)} 个值（首格 {_preview(targets[0][2])}）"
            if expanded:
                desc += f"；单格 {start_ref} 已按数据撑开到 {region}"
        entry = {"sheet": sheet, "cell": region, "before": first_before,
                 "after": desc,
                 "kind": ("range_formula" if formula is not None
                          else "range_format" if fmt_only else "range_values"),
                 "cells": len(targets), "rows_written": rows_written,
                 "source": source}
        if expanded:
            # 让调用方在**返回值里**看到实际落到哪儿了，不必再开一次文件确认
            entry["expanded"] = region
        self.log.append(entry)
        return entry

    def fill(self, sheet: str, region: str, formula: str,
             number_format: str | None = None, style_from: str | None = None) -> dict:
        """按一条模板公式往下填。等价于 Excel 的"填一个 + 双击右下角"。

        以前这里是 `template.format(r=r)`，让调用方自己写 `{r}` 拼行号——
        那正是"让模型手算相对引用"的另一种形式，而且实测根本没跑通（抛 NotImplementedError）。
        现在交给 openpyxl 的 Translator，`=E5+D5` 填到 F113 会自动变成 `=E113+D113`。
        """
        return self.set_range(sheet, region, formula=formula,
                              number_format=number_format, style_from=style_from)

    # ------------------------------------------------------------ save
    def save(self, out: str | pathlib.Path, changelog: bool = True,
             pivot_extend: list[str] | None = None) -> dict:
        out = pathlib.Path(out)
        if changelog:
            self._write_changelog_sheet()
            # _来源 只在真的给了 source 时才建。以前无条件建一张隐藏表，
            # 用户没要、交付时还得解释；而它的用途本来就是"这批数据从哪来"，
            # 没给来源就没有内容可放。
            if any(it.get("source") for it in self.log):
                self._write_source_sheet()
        self.wb.calculation.fullCalcOnLoad = True
        self.wb.save(out)
        self._wv = None          # 文件换了，值视图作废，下次读重新加载
        side = out.with_name(out.stem + "_changes.json")
        if changelog:
            side.write_text(json.dumps({"source": str(self.path), "output": str(out),
                                        "written_at": datetime.now().isoformat(timespec="seconds"),
                                        "changes": self.log}, ensure_ascii=False, indent=1),
                            encoding="utf-8")
        expanded = None
        if pivot_extend:
            plan = {n: (self.wb[n].max_row or 1, self.wb[n].max_column or 1)
                    for n in pivot_extend if n in self.wb.sheetnames}
            expanded = _extend_pivot_rows(out, plan)
        return {"output": str(out), "changelog": str(side) if changelog else None,
                "changes": len(self.log),
                # pivot_sources 放在撑范围之后取：要报的是成品实际指向哪里
                "pivot_sources": _pivot_sources(out),
                **({"pivot_extended": expanded[0], "pivot_skipped": expanded[1]}
                   if expanded else {})}

    def _write_changelog_sheet(self) -> None:
        if not self.log:
            return
        name = "_改动记录"
        # 累加，不是覆盖。原来无条件 del + 重建，于是同一份文件被 xl_write
        # 调几次，成品里只剩最后一批记录——一次 1049 行写入的 30 项记录，
        # 被后面 10 项格式调整全冲掉了。对审计向工具，"变更可追溯"是最不该
        # 丢的东西，而且丢了不报错，只能靠事后翻 _changes.json 才发现。
        kept: list[list] = []
        if name in self.wb.sheetnames:
            for row in self.wb[name].iter_rows(min_row=2, values_only=True):
                if any(v not in (None, "") for v in row):
                    kept.append(list(row))
            del self.wb[name]
        ws = self.wb.create_sheet(name)
        ws.append(["工作表", "单元格", "改动前", "改动后", "类型", "来源", "时间"])
        for row in ws[1]:
            row.font = row.font.copy(bold=True)
        stamp = datetime.now().strftime("%Y-%m-%d %H:%M")
        for r in kept:
            ws.append(r)
        for item in self.log:
            ws.append([item["sheet"], item["cell"], item["before"], item["after"],
                       item["kind"], item.get("source"), stamp])
        for row in ws.iter_rows(min_row=2):
            for cell in row:
                if isinstance(cell.value, str) and cell.value.startswith("="):
                    cell.data_type = "s"      # 强制按文本存，别让 openpyxl 写出 <f>
        for col, width in zip("ABCDEFG", (12, 10, 26, 40, 12, 34, 18)):
            ws.column_dimensions[col].width = width

    def _write_source_sheet(self) -> None:
        """来源标记单独落一张隐藏表：目标位置 -> 来源。

        审计底稿的规矩是"这个数从哪来"，复核人要能抽凭。这段信息不能塞进
        业务表（会多出一列、破坏底稿版式），所以放隐藏表，格式是机器可读的，
        导出/打印时不影响交付物长相。
        """
        rows = [e for e in self.log if e.get("source")]
        if not rows:
            return
        name = "_来源"
        if name in self.wb.sheetnames:
            del self.wb[name]
        ws = self.wb.create_sheet(name)
        ws.append(["工作表", "写入位置", "来源", "格数", "类型"])
        for row in ws[1]:
            row.font = row.font.copy(bold=True)
        for e in rows:
            ws.append([e["sheet"], e["cell"], e["source"], e.get("cells"), e["kind"]])
        for col, width in zip("ABCDE", (16, 18, 48, 8, 16)):
            ws.column_dimensions[col].width = width
        ws.sheet_state = "hidden"        # 不占交付物的版面


# ---------------------------------------------------------------- 读格子

DEFAULT_MAX_ROWS = 500


def _both_needs_full_workbook(path: str | pathlib.Path, sheet: str,
                              region: tuple[int, int, int, int]) -> bool:
    """只读模式不处理合并占位与超链接默认值，旧版本还会把累计时长当成日期。"""
    from openpyxl.styles.numbers import BUILTIN_FORMATS, is_timedelta_format
    from openpyxl.xml.constants import ARC_STYLE, ARC_WORKBOOK, ARC_WORKBOOK_RELS, REL_NS, SHEET_MAIN_NS
    from openpyxl.xml.functions import fromstring

    ns = "{" + SHEET_MAIN_NS + "}"
    try:
        archive = zipfile.ZipFile(path)
    except zipfile.BadZipFile:
        return True
    with archive:
        names = set(archive.namelist())
        if ARC_WORKBOOK not in names or ARC_WORKBOOK_RELS not in names:
            # 其它工作簿布局仍交给 openpyxl。
            return True
        workbook = fromstring(archive.read(ARC_WORKBOOK))
        declaration = next((node for node in workbook.iter(ns + "sheet")
                            if node.get("name") == sheet), None)
        if declaration is None:
            return True
        rel_id = declaration.get(f"{{{REL_NS}}}id")
        relationships = fromstring(archive.read(ARC_WORKBOOK_RELS))
        target = next((rel.get("Target") for rel in relationships if rel.get("Id") == rel_id), None)
        if not target:
            return True
        member = posixpath.normpath(posixpath.join("xl", target)).lstrip("/")
        if member not in names:
            return True
        if ARC_STYLE in names:
            root = fromstring(archive.read(ARC_STYLE))
            formats = {int(n.get("numFmtId")): n.get("formatCode")
                       for n in root.iter(ns + "numFmt")}
            for xf in root.findall(f"{ns}cellXfs/{ns}xf"):
                fmt_id = int(xf.get("numFmtId", "0"))
                if is_timedelta_format(formats.get(fmt_id, BUILTIN_FORMATS.get(fmt_id))):
                    return True
        tags = re.compile(rb"<(?:[\w.-]+:)?(?:mergeCell|hyperlink)(?=[\s/>])")
        refs = re.compile(rb"""\sref\s*=\s*(["'])([^"']+)\1""")
        c1, r1, c2, r2 = region
        # 合并区在 sheetData 之后，分块检查标记，不构造其余行的 Cell。
        with archive.open(member) as stream:
            chunk = stream.read(512 * 1024)
            if b"\0" in chunk:
                return True           # UTF-16/32 交给 openpyxl
            while chunk:
                for match in tags.finditer(chunk):
                    end = chunk.find(b">", match.end())
                    if end < 0:
                        return True
                    ref = refs.search(chunk, match.end(), end)
                    if ref is None:
                        return True
                    address = ref.group(2).decode("ascii", errors="replace")
                    try:
                        left, top, right, bottom = range_boundaries(address)
                    except ValueError:
                        return True
                    if None in (left, top, right, bottom):
                        return True
                    if left <= c2 and right >= c1 and top <= r2 and bottom >= r1:
                        return True
                following = stream.read(512 * 1024)
                if not following:
                    break
                chunk = chunk[-128:] + following
    return False


def read_region(path: str | pathlib.Path, sheet: str, region: str,
                as_: str = "value", max_rows: int = DEFAULT_MAX_ROWS) -> dict:
    """读一块区域，**默认封顶 500 行**。

    为什么要封顶：xl_read 是最高频的动作，也是最容易一把烧掉上下文的一个。
    5 万行读成 JSON 是 60 万 token，模型给个 A1:J50000 就没了。截断不是说
    "只给你这么多"，而是给一个明确的 next_region，让它自己去翻。

    value/formula 直接用只读迭代。both 以相同的区域按行配对两个视图，
    需要完整工作表语义时改用常规模式。
    """
    c1, r1, c2, r2 = range_boundaries(region)
    r1, c1 = max(r1, 1), max(c1, 1)
    total = max(0, r2 - r1 + 1)
    max_rows = max(1, int(max_rows))
    last = min(r2, r1 + max_rows - 1)

    if as_ == "both":
        suffix = pathlib.Path(path).suffix.lower() if isinstance(path, (str, pathlib.PurePath)) else ""
        supported_path = suffix in (".xlsx", ".xlsm", ".xltx", ".xltm")
        read_only = supported_path and not _both_needs_full_workbook(path, sheet, (c1, r1, c2, last))
        source = path
        if supported_path and not read_only:
            # 和 Book 一样，用内存副本隔离全量读法可能延迟释放的 Windows 句柄。
            source = io.BytesIO(pathlib.Path(path).read_bytes())
        bounds = dict(min_row=r1, max_row=last, min_col=c1, max_col=c2)
        with closing(load_workbook(source, read_only=read_only, data_only=False)) as wbf, \
             closing(load_workbook(source, read_only=read_only, data_only=True)) as wbv:
            wsf, wsv = wbf[sheet], wbv[sheet]
            formulas = wsf.iter_rows(**bounds) if last >= r1 else iter(())
            values = wsv.iter_rows(values_only=True, **bounds) if last >= r1 else iter(())
            rows = []
            for formula_row, value_row in zip(formulas, values, strict=True):
                row = []
                for cf, cached in zip(formula_row, value_row, strict=True):
                    v = cf.value
                    # CSE 数组公式的原文和覆盖范围是 ArrayFormula 的属性。
                    if hasattr(v, "text") and hasattr(v, "ref"):
                        row.append({"v": cached,
                                    "f": getattr(v, "text", None),
                                    "t": "array", "ref": getattr(v, "ref", None)})
                        continue
                    is_f = isinstance(v, str) and v.startswith("=")
                    row.append({"v": cached, "f": v if is_f else None, "t": cf.data_type})
                rows.append(row)
            while len(rows) < last - r1 + 1:
                rows.append([{"v": None, "f": None, "t": "n"} for _ in range(c1, c2 + 1)])
    else:
        wb = load_workbook(path, read_only=True, data_only=(as_ == "value"))
        try:
            ws = wb[sheet]
            ncol = c2 - c1 + 1
            rows = [list(v) for v in ws.iter_rows(
                min_row=r1, max_row=last, min_col=c1, max_col=c2, values_only=True)]
            # read_only 会为中间的空行产出 None（行号不错位），但请求超出
            # 实际数据的尾部它不补——补上，保证返回行数严格等于 region 行数。
            while len(rows) < last - r1 + 1:
                rows.append([None] * ncol)
        finally:
            wb.close()

    truncated = total > max_rows
    out = {
        "rows": rows,
        "row_count": len(rows),
        "truncated": truncated,
        "total_rows": total,
    }
    if truncated:
        out["next_region"] = f"A{last + 1}:{get_column_letter(c2)}{r2}"
        out["hint"] = (f"只返回前 {len(rows)} 行（区域共 {total} 行）。"
                       f"接着取用 region={out['next_region']}；"
                       f"要合计/分组/去重就用 xl_sql，别用 xl_read 搬全表。")
    return out


def _jsonable(v):
    """写进 _changes.json 的值必须能序列化；日期/Decimal 之类一律转字符串。"""
    if v is None or isinstance(v, (str, int, float, bool)):
        return v
    return str(v)


# ---------------------------------------------------------------- 插行后的引用调整

_REF_RANGE = re.compile(r"^(\$?[A-Za-z]{1,3}\$?\d+)(?::(\$?[A-Za-z]{1,3}\$?\d+))?$")
# 整列 C:C / 整行 4:4：插行不改变它的含义，不必报警
_WHOLE_COL = re.compile(r"^\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}$")
_WHOLE_ROW = re.compile(r"^\$?\d+:\$?\d+$")


def _row_of(ref: str) -> int:
    return int(re.sub(r"[^0-9]", "", ref))


def _with_row(ref: str, row: int) -> str:
    """只换行号，保留 $ 之类的绝对标记。"""
    return re.sub(r"\d+", str(row), ref, count=1)


def _shift_range(val: str, at: int, count: int, extend_edge: bool) -> str:
    """把 at 行前插入 count 行这件事，反映到一个 A1 引用上。

    三条规则，对应引擎里的三种情况：
      - 整个引用在插入点下方（起始行 >= at）：整体下移 count
      - 引用跨过插入点（起始行 < at <= 结束行）：尾端撑开 count（块变长了）
      - 引用正好贴在插入点上方（结束行 == at-1）：extend_edge 时撑开，
        否则不动。合计行紧贴明细区就是这么个位置
      - 其余（全在插入点上方）：不动

    撑开只对**跨行**区间生效（起始行 < 结束行）。行内区间（L9:Q9 这种同一行
    的六列）不在此列：它算的是"这一行的账龄加起来等于这一行的余额"，插入
    多少行都和它无关。把它撑成 L9:Q443 会让整列校验变成一堆天文数字——
    而且在 Excel 里不报错，只是每行的校验列全错。
    """
    m = _REF_RANGE.match(val)
    if not m:
        return val
    a, b = m.group(1), m.group(2)
    if b is None:
        ra = _row_of(a)
        return _with_row(a, ra + count) if ra >= at else val
    ra, rb = _row_of(a), _row_of(b)
    if ra >= at:
        return f"{_with_row(a, ra + count)}:{_with_row(b, rb + count)}"
    if at <= rb:
        return f"{a}:{_with_row(b, rb + count)}"
    if extend_edge and rb == at - 1 and ra < rb:
        return f"{a}:{_with_row(b, rb + count)}"
    return val


def _adjust_formula(text: str, at: int, count: int, extend_edge: bool) -> tuple[str, bool]:
    """扫一条公式里的所有区域引用，返回 (可能改写过的公式, 是否改过)。

    跨表引用（含 `!`）一律不动：那是另一个容器的行号，跟这次插行无关，
    猜错了就是静默错。
    """
    from openpyxl.formula import Tokenizer
    tk = Tokenizer(text)
    changed = False
    for t in tk.items:
        if t.type == "OPERAND" and t.subtype == "RANGE" and "!" not in t.value:
            nv = _shift_range(t.value, at, count, extend_edge)
            if nv != t.value:
                t.value = nv
                changed = True
    if not changed:
        return text, False
    # Tokenizer 的 item 里不含开头的 "="，拼回去要自己补；
    # 少了它写进文件就是一条没有等号的"公式"，引擎读出来是 #NAME?
    rebuilt = "".join(t.value for t in tk.items)
    if text.startswith("=") and not rebuilt.startswith("="):
        rebuilt = "=" + rebuilt
    return rebuilt, True


_PIVOT_TAG = re.compile(r"<worksheetSource[^>]*>")


def _pivot_sources(path) -> list[dict]:
    """这份成品里，哪些工作表是透视缓存的数据源。

    为什么要报：透视表的缓存是一份独立快照（pvCacheDefinition 里存着
    worksheetSource 的 sheet+ref）。把那张表从 9 行写成 1052 行，透视表
    本身不会跟着变，而且不会报错——它会继续显示旧快照。实测一次搬运任务里，
    目标表正好是 3 个透视缓存的数据源，是靠拆 zip 扒
    pivotCacheDefinition*.xml 才发现的，工具当时一声不吭。
    """
    import zipfile
    out: list[dict] = []
    try:
        with zipfile.ZipFile(path) as z:
            for name in z.namelist():
                if "pivotCacheDefinition" not in name or not name.endswith(".xml"):
                    continue
                try:
                    xml = z.read(name).decode("utf-8", "replace")
                except Exception:
                    continue
                m = _PIVOT_TAG.search(xml)
                if not m:
                    continue
                tag = m.group(0)
                sh = re.search(r'sheet="([^"]*)"', tag)
                ref = re.search(r'ref="([^"]*)"', tag)
                out.append({"cache": pathlib.Path(name).name,
                            "sheet": (sh.group(1) if sh else None),
                            "ref": (ref.group(1) if ref else None)})
    except Exception:
        return []
    return out


_ROOT_TAG = re.compile(r"<pivotCacheDefinition\b[^>]*>")


def _force_refresh_on_load(xml: str) -> str:
    """把 open 时自动刷新打开。只改 ref 不刷，透视表还是旧快照。"""
    m = _ROOT_TAG.search(xml)
    if not m:
        return xml
    tag = m.group(0)
    if "refreshOnLoad" in tag:
        new = re.sub(r'refreshOnLoad="[^"]*"', 'refreshOnLoad="1"', tag)
    elif tag.endswith("/>"):
        new = tag[:-2].rstrip() + ' refreshOnLoad="1"/>'
    else:
        new = tag[:-1].rstrip() + ' refreshOnLoad="1">'
    return xml.replace(tag, new, 1)


def _extend_pivot_rows(path, plan: dict[str, tuple[int, int]]):
    """把指向这些表的透视缓存「数据源行范围」撑到成品里的 used range。

    只撑**行**、不碰列：缓存字段是按列顺序记的，列范围一改字段就对不上，
    Excel 打开会报数据源无效。列真的变宽了就不做，记进 skipped 让人判断。

    为什么必须连 refreshOnLoad 一起写：缓存里存的是上次刷新的快照
    （pivotCacheRecords），只改 ref 不刷，透视表显示的还是旧数字——而且不报错。
    返回 (扩了哪些, 跳过了哪些)。两个都要回给调用方：跳过也是信息。
    """
    import zipfile

    done: list[dict] = []
    skipped: list[dict] = []
    edits: dict[str, str] = {}
    with zipfile.ZipFile(path) as z:
        raw = {n: z.read(n) for n in z.namelist()
               if "pivotCacheDefinition" in n and n.endswith(".xml")}
    for name, blob in raw.items():
        xml = blob.decode("utf-8", "replace")
        m = _PIVOT_TAG.search(xml)
        if not m:
            continue
        tag = m.group(0)
        sh = re.search(r'sheet="([^"]*)"', tag)
        rf = re.search(r'ref="([^"]*)"', tag)
        if not sh or sh.group(1) not in plan:
            continue
        if not rf:
            skipped.append({"cache": pathlib.Path(name).name, "sheet": sh.group(1),
                            "ref": None, "why": "缓存源没有 ref（表对象/外部源），不猜"})
            continue
        cur = rf.group(1)
        try:
            c1, r1, c2, r2 = range_boundaries(cur)
        except Exception:
            skipped.append({"cache": pathlib.Path(name).name, "sheet": sh.group(1),
                            "ref": cur, "why": "ref 认不出来，不动"})
            continue
        max_row, _max_col = plan[sh.group(1)]
        if max_row <= r2:
            continue                                   # 本来就没长高，不用扩
        # 列范围一律不动：缓存字段是按列顺序记的，缓存覆盖到哪一列是它自己
        # 的事（这份真实文件里 4 个缓存分别覆盖到 T/Q/S/J 列）。撑行不会
        # 影响字段映射，改列才会。
        new_ref = f"{get_column_letter(c1)}{r1}:{get_column_letter(c2)}{max_row}"
        xml = xml.replace(tag, tag.replace(f'ref="{cur}"', f'ref="{new_ref}"'), 1)
        xml = _force_refresh_on_load(xml)
        edits[name] = xml
        done.append({"cache": pathlib.Path(name).name, "sheet": sh.group(1),
                     "from": cur, "to": new_ref})

    if edits:
        tmp = path.with_name(path.name + ".pivot")
        with zipfile.ZipFile(path) as zin, \
                zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                data = edits.get(item.filename)
                zout.writestr(item, data.encode("utf-8") if data is not None
                              else zin.read(item.filename))
        tmp.replace(path)                  # 同盘，原子换名
    return done, skipped


def _array_text(arr) -> str | None:
    """单格数组公式的文本；跨多格的返回 None——一个 ref 管一片，按行克隆是错的。"""
    body = (getattr(arr, "ref", "") or "").split("!")[-1]
    text = getattr(arr, "text", "") or ""
    if ":" in body or not text:
        return None
    return text if text.startswith("=") else "=" + text


def _array_spans_in(ws, c1: int, r1: int, c2: int, r2: int) -> list[str]:
    """目标区域里有哪些「一个 ref 管一片」的数组公式锚点。

    为什么要在写之前查：CSE 数组只在锚点上存一份文本，ref 覆盖的那一片
    其余格子是空的。拿普通公式整块重写，等于把 1 个数组换成 N 个独立公式，
    聚合型 CSE（`{=SUM(A1:A5*B1:B5)}` 之类）会**算错而且不报错**。实测过：
    C1:C5 的 `=A1:A5*B1:B5` 被逐格覆盖后读回来是 5 条独立公式，没有任何提示。

    只查区域内：锚点在区域外、写入范围落在 ref 内部的情况扫不到（要全表扫
    一遍才准，代价与收益不成比例）。这是已知的窄口子。
    """
    spans = []
    for row in ws.iter_rows(min_row=r1, max_row=r2, min_col=c1, max_col=c2):
        for cell in row:
            ref = getattr(cell.value, "ref", None)
            if ref and ":" in str(ref).split("!")[-1]:
                spans.append(f"{cell.coordinate}={ref.split('!')[-1]}")
    return spans



def _shrink_range(val: str, at: int, count: int):
    """把「删掉 at 起的 count 行」反映到一个 A1 引用上；None 表示整段被删没了。"""
    m = _REF_RANGE.match(val)
    if not m:
        return val
    a, b = m.group(1), m.group(2)
    lo, hi = at, at + count - 1
    if b is None:
        ra = _row_of(a)
        if ra < lo:
            return val
        if ra <= hi:
            return None
        return _with_row(a, ra - count)
    ra, rb = _row_of(a), _row_of(b)
    if rb < lo:                                    # 整段在被删块上方
        return val
    if ra > hi:                                    # 整段在下方，整体上移
        return f"{_with_row(a, ra - count)}:{_with_row(b, rb - count)}"
    new_ra = ra if ra < lo else lo                 # 起点留在上方，或落到被删块的头上
    new_rb = lo - 1 if rb <= hi else rb - count    # 终点被剪，或随下方一起上移
    if new_rb < new_ra:
        return None
    return f"{_with_row(a, new_ra)}:{_with_row(b, new_rb)}"


def _adjust_formula_del(text: str, at: int, count: int):
    """删行版 _adjust_formula：返回 (公式, 是否改过, 改不动的引用)。

    改不动的不硬改。引用整段落在被删行里时，换成任何一个别的行号都是猜，
    猜错的后果是公式指向一条无关的数据——比留着一条明显指错的好查，但没必要。
    所以原样保留，连同位置一起在 unresolvable 里点名。
    """
    from openpyxl.formula import Tokenizer
    tk = Tokenizer(text)
    changed = False
    lost: list[str] = []
    for t in tk.items:
        if t.type == "OPERAND" and t.subtype == "RANGE" and "!" not in t.value:
            nv = _shrink_range(t.value, at, count)
            if nv is None:
                lost.append(t.value)
            elif nv != t.value:
                t.value = nv
                changed = True
    if not changed:
        return text, False, lost
    rebuilt = "".join(t.value for t in tk.items)
    if text.startswith("=") and not rebuilt.startswith("="):
        rebuilt = "=" + rebuilt
    return rebuilt, True, lost


def _preview(v, limit: int = 24) -> str:
    s = "空" if v is None else str(v)
    return s if len(s) <= limit else s[:limit] + "…"


# ---------------------------------------------------------------- 合并区间与尺寸

def _axis_map(x: int, at: int, count: int, delta: int) -> int | None:
    """一个端点经过「在 at 处插入(+) 或删除(-) count 个」之后落在哪。

    None 表示它本身落在被删掉的那一段里。
    """
    if delta > 0:                        # 插入：at 及其后整体后移
        return x + count if x >= at else x
    if x < at:                           # 删除：区段之前不动
        return x
    if x > at + count - 1:               # 区段之后整体前移
        return x - count
    return None


def _shift_span(lo: int, hi: int, at: int, count: int, delta: int):
    """一段区间的两个端点同时映射；None = 整段没了。"""
    nlo, nhi = _axis_map(lo, at, count, delta), _axis_map(hi, at, count, delta)
    if nlo is None and nhi is None:
        return None
    if nlo is None:                      # 上端被删 → 从挪进来的那一格开始
        nlo = at
    if nhi is None:                      # 下端被删 → 收到前一格
        nhi = at - 1
    return None if nhi < nlo else (nlo, nhi)


def _shift_merges(ws, axis: str, at: int, count: int, delta: int) -> int:
    """合并区间跟着插入/删除挪。返回因此消失的合并个数。

    openpyxl 的 insert_rows / delete_rows / delete_cols **只挪值**：合并区间原样
    留在原地。表现是「表头 A1:M1 还盖到 M，而数据只剩到 L」——交付表一打开就
    看得见的那种坏，而断言全绿。行方向以前只补了公式，这块一直是空的。
    """
    boxes = [(r.min_row, r.min_col, r.max_row, r.max_col)
             for r in ws.merged_cells.ranges]
    if not boxes:
        return 0
    out, dropped = [], 0
    for r1, c1, r2, c2 in boxes:
        if axis == "row":
            sp = _shift_span(r1, r2, at, count, delta)
            if sp is None:
                dropped += 1
                continue
            r1, r2 = sp
        else:
            sp = _shift_span(c1, c2, at, count, delta)
            if sp is None:
                dropped += 1
                continue
            c1, c2 = sp
        if r1 == r2 and c1 == c2:        # 缩成单格的"合并"没有意义
            dropped += 1
            continue
        out.append((r1, c1, r2, c2))
    for rng in list(ws.merged_cells.ranges):
        ws.merged_cells.ranges.remove(rng)
    for r1, c1, r2, c2 in out:
        ws.merge_cells(start_row=r1, start_column=c1, end_row=r2, end_column=c2)
    return dropped


def _shift_sizes(ws, axis: str, at: int, count: int, delta: int) -> int:
    """行高 / 列宽跟着挪。openpyxl 同样不管，宽度会留在原来的字母上。

    尺寸是"跟着内容走"的：删掉 K 列之后，L 列那 30 字符的宽度应该变成 K 列的，
    而不是留在 L 上、让新的 L 列顶着 8.43 的默认值。返回丢掉的条数。
    """
    from openpyxl.utils import column_index_from_string, get_column_letter
    holder = ws.row_dimensions if axis == "row" else ws.column_dimensions
    saved = list(holder.items())
    if not saved:
        return 0
    for k, _v in saved:
        del holder[k]
    dropped = 0
    for k, v in saved:
        idx = int(k) if axis == "row" else column_index_from_string(k)
        n = _axis_map(idx, at, count, delta)
        if n is None:
            dropped += 1
            continue
        if axis == "row":
            d = ws.row_dimensions[n]
            d.height = v.height
            d.hidden = v.hidden
        else:
            d = ws.column_dimensions[get_column_letter(n)]
            d.width = v.width
            d.hidden = v.hidden
            d.bestFit = getattr(v, "bestFit", False)
    return dropped


def _formulas_touching_cols(wb, sheet: str, at: int, skip_row: int | None = None,
                            skip_col: int | None = None) -> list[dict]:
    """扫全簿，找出引用了 `sheet` 第 at 列及其右侧的公式。

    删列不猜引用（见 Book.delete_cols 的说明），但必须让它可见：不然
    `=SUM(K2:L2)` 在删掉 K 之后还指着 K2:L2，而数已经整体左移一格——
    SUM 不报错，只是算的是旁边那两格。
    """
    from openpyxl.formula import Tokenizer
    from openpyxl.utils import column_index_from_string, range_boundaries

    hits: list[dict] = []
    for other in wb.worksheets:
        if (other.max_row or 1) * (other.max_column or 1) > 300_000:
            continue                     # 超大表跳过：删列本来也不是它的场景
        for row in other.iter_rows():
            for cell in row:
                v = cell.value
                if not (isinstance(v, str) and v.startswith("=")):
                    continue
                if (skip_row is not None and other.title == sheet
                        and cell.row == skip_row and cell.column == skip_col):
                    continue             # 这一格本身就在被删的列里，会一起没
                try:
                    items = Tokenizer(v).items
                except Exception:
                    continue
                for t in items:
                    if t.type != "OPERAND" or t.subtype != "RANGE":
                        continue
                    addr = t.value
                    if "!" in addr:
                        ref_sheet, _, addr = addr.rpartition("!")
                        if ref_sheet.strip("'").replace("''", "'") != sheet:
                            continue
                    elif other.title != sheet:
                        continue
                    if _WHOLE_ROW.match(addr):
                        continue             # 整行引用跟删列无关
                    if _WHOLE_COL.match(addr):
                        c1 = c2 = column_index_from_string(addr.split(":")[0].strip("$"))
                    else:
                        try:
                            _, c1, _, c2 = range_boundaries(addr.replace("$", ""))
                        except ValueError:
                            continue
                    if max(c1, c2) >= at:
                        hits.append({"sheet": other.title, "cell": cell.coordinate,
                                     "ref": t.value, "formula": v})
                        break
    return hits


# 只认"纯数值字面量"：整数、小数、科学计数法。前面加 v 是为了用 fullmatch 更清楚
_NUM_RE = re.compile(r"-?(?:\d+\.?\d*|\.\d+)(?:[eE][-+]?\d+)?")


def _coerce_cell(text: str):
    """CSV 里的一个字符串 → 要写进格子的东西。

    **保守优先：写进底稿的东西宁可保持原样。** 所以下面这些一律留文本——

      - `'007'`      前导零是编号，转成 7 就毁了（工号、凭证号、科目编码都这样）
      - `'1,234.56'` 可能是金额也可能是编号；转错就是静默改数
      - `'2025-01-31'` 日期格式不唯一，转了反而破坏原样（要用日期请显式给 number_format）
      - `'=ABC'`      CSV 里 `=` 开头多半是凭证号/备注，不是公式

    只转换纯数值字面量。剩下的原样交给 openpyxl，Excel 自己会判断怎么显示。
    """
    if text is None:
        return None
    s = text.strip()
    if s == "":
        return None
    if not _NUM_RE.fullmatch(s):
        return s
    body = s.lstrip("-")
    if len(body) > 1 and body.startswith("0") and "." not in body:
        return s                                   # 007 / 0012：编号，保持文本
    if "." in s or "e" in s or "E" in s:
        return float(s)
    return int(s)


def count_nonempty(path, sheet: str, region: str) -> int:
    """区域里有多少个非空格。

    只有一个用途：区分「区域整块是空的（多半区域或表名给错了）」和
    「区域有内容但没有公式（这里的数是常量）」。两种情况下 `cells: []`
    长得一模一样，而该做的事完全不同。
    """
    wb = load_workbook(path, data_only=True, read_only=True)
    try:
        ws = wb[sheet]
        c1, r1, c2, r2 = range_boundaries(region)
        n = 0
        for row in ws.iter_rows(min_row=r1, max_row=r2, min_col=c1, max_col=c2,
                                values_only=True):
            n += sum(1 for v in row if v not in (None, ""))
        return n
    finally:
        wb.close()


def read_matrix(path: str | pathlib.Path, encoding: str | None = None,
                delimiter: str | None = None) -> list[list]:
    """读一个二维数据文件：.csv / .tsv 按分隔符切，.json 直接读二维数组。

    为什么要有它：624 行 × 20 列的内联 JSON 是 117KB，50 万行就是 100MB——
    这种体量的数据不该先反序列化成一个巨大的 Python 列表，更不该经过命令行参数。
    实测 CSV 只比 JSON 小 1.2~1.5 倍，收益不主要在体积：它可流式读、脚本侧
    一行 `csv.writer` 就写完、而且能被 Excel 直接打开人工核对。
    """
    p = pathlib.Path(path)
    if not p.exists():
        raise ValueError(f"values_file 不存在：{p}")
    suffix = p.suffix.lower()

    if suffix == ".json":
        data = json.loads(p.read_text(encoding=encoding or "utf-8-sig"))
        if not isinstance(data, list) or (data and not isinstance(data[0], list)):
            raise ValueError("JSON 必须是二维数组：[[a, b], [c, d]]")
        return [list(row) for row in data]

    if suffix not in (".csv", ".tsv", ".tab", ".txt"):
        raise ValueError(f"values_file 只认 .csv/.tsv/.json，收到 {suffix!r}")

    enc = encoding or "utf-8-sig"                  # 吃 Excel 导出的 BOM，否则首列表头会带 \ufeff
    delim = delimiter or ("\t" if suffix in (".tsv", ".tab") else ",")
    with p.open("r", encoding=enc, newline="") as f:
        rows = [[_coerce_cell(v) for v in row] for row in csv.reader(f, delimiter=delim)]

    # 列数不一致必须报错：CSV 里一个多余的逗号会让整行右移一列，
    # 静默补 None 的后果是"金额跑到备注列"，而且合计还能对上别的列。
    widths = [len(r) for r in rows if r]
    if widths and len(set(widths)) > 1:
        mode = max(set(widths), key=widths.count)
        bad = next(i for i, n in enumerate(widths, 1) if n != mode)
        raise ValueError(
            f"CSV 各行列数不一致（{sorted(set(widths))}），第 {bad} 行有 {widths[bad - 1]} 列、"
            f"其余行 {mode} 列——多半是多了一个或漏了一个分隔符，写进去会整行错位")
    return rows


def _shape_of(values) -> tuple[int, int]:
    """数据本身占几行几列。只服务于"单格 region 当起点"这一种情况。

    `range="A1"` 配 125 行数据，人的意思是"从 A1 开始写"，不是"只许写一格"。
    以前这里直接报「A1 只有 1 行，却给了 125 行数据」，调用方只能先数一遍 CSV
    的行列、再拼出 `A1:J126` 重来——多一轮调用，而那一轮什么信息也没产生。

    多格区域（`A1:B10` 给了 12 行）仍然严格报错：那是真的错位，不该被悄悄撑开。
    """
    if not isinstance(values, list) or not values:
        return 1, 1
    rows = [x if isinstance(x, list) else [x] for x in values]
    return len(rows), max(len(r) for r in rows)


def _normalize_values(values, nr: int, nc: int, region: str) -> list[list]:
    """把 values 摊成 n 行 × m 列的矩阵。支持：单值铺满 / 一行铺满 / 完整矩阵 / 部分行。"""
    if values is None:
        raise ValueError("values 为空：要么给 values（要写的内容），要么给 formula（模板公式）")
    if not isinstance(values, list):
        return [[values] * nc for _ in range(nr)]
    rows = [list(x) if isinstance(x, list) else [x] for x in values]
    if len(rows) == 1 and len(rows[0]) == nc:
        # 一行、正好一列一个：当作"每行都这样"（典型用法是给表头下的每一列填同一个默认值）
        return [list(rows[0]) for _ in range(nr)]
    if len(rows) > nr:
        raise ValueError(f"{region} 只有 {nr} 行，却给了 {len(rows)} 行数据")
    for i, row in enumerate(rows):
        if len(row) > nc:
            raise ValueError(f"{region} 只有 {nc} 列，第 {i + 1} 行却给了 {len(row)} 个值")
        rows[i] = row + [None] * (nc - len(row))
    return rows



# ---------------------------------------------------------------- verify

def recalc(path: str | pathlib.Path) -> dict:
    from . import com
    info = com.recalc(pathlib.Path(path))
    return {"recalculated": str(path), **info}


def check(path: str | pathlib.Path, expect: list[dict] | None = None,
          sheet: str | None = None, region: str | None = None) -> dict:
    """回读缓存值：逐条断言 + 扫错误令牌。

    断言有两种期望来源：
      equals          直接给一个数（"我猜它是 1350"）
      equals_sum_of   给另一个文件的一块区域（"它应该等于来源表的这几行之和"）

    第二种是搬运的验收条件：搬完要能证明"B 的合计 = A 里那些明细之和"，
    而且这个比较必须由工具做、每次都一样，不能靠模型临场读两个数再心算。
    """
    report = {"file": str(path), "assertions": [], "errors": [], "error_texts": [], "ok": True}

    with ExitStack() as books:
        wb = books.enter_context(closing(load_workbook(path, data_only=True)))
        wbf = None

        def scan_errors(ws, c1, r1, c2, r2):
            nonlocal wbf
            for r in range(r1, r2 + 1):
                for c in range(c1, c2 + 1):
                    value = ws.cell(row=r, column=c).value
                    if not isinstance(value, str) or value not in ERROR_TOKENS:
                        continue
                    # 错误令牌和占位文本可能同值。遇到首个候选时打开公式视图，
                    # 断言和区域扫描共用这一本。
                    if wbf is None:
                        wbf = books.enter_context(closing(load_workbook(path, data_only=False)))
                    cell = wbf[ws.title].cell(row=r, column=c)
                    entry = {"sheet": ws.title, "cell": cell.coordinate, "value": value}
                    if _has_formula(cell.value):
                        report["errors"].append({**entry, "formula": cell.value})
                        report["ok"] = False
                    else:
                        report["error_texts"].append(entry)

        for item in expect or []:
            sh = item.get("sheet") or sheet
            ws = wb[sh]
            cellref = item["cell"]
            # 区域的聚合断言：cell 给 "A4:U1052" 就是"这块的和/条数/均值/极值"。
            # 真实核对里一大半是这种形态（14 项校验有 5 项是"某区域之和 == 常数"），
            # 只支持单格的话调用方只能先自己 SUM 一遍再断言，等于把工具该干的活搬回去。
            if ":" in cellref:
                c1, ra, c2, rb = range_boundaries(cellref)
                vals = []
                for r in range(ra, rb + 1):
                    for c in range(c1, c2 + 1):
                        x = ws.cell(row=r, column=c).value
                        if isinstance(x, (int, float)) and not isinstance(x, bool):
                            vals.append(x)
                agg = str(item.get("agg") or "sum").lower()
                if agg == "count":
                    actual = len(vals)
                elif agg == "avg":
                    actual = (sum(vals) / len(vals)) if vals else None
                elif agg == "min":
                    actual = min(vals) if vals else None
                elif agg == "max":
                    actual = max(vals) if vals else None
                else:
                    agg, actual = "sum", sum(vals)
                base = {"sheet": sh, "region": cellref, "agg": agg,
                        "cells": len(vals)}
            else:
                actual = ws[cellref].value
                base = {"sheet": sh, "cell": cellref}

            src = item.get("equals_sum_of")
            if src:
                want, origin = _sum_over(src)
                good = (_close(actual, want) if isinstance(actual, (int, float))
                        and want is not None else False)
                report["assertions"].append({**base, "expected_from": origin,
                                             "expected": want, "actual": actual, "ok": good})
                if not good:
                    report["ok"] = False
                continue

            want = item.get("equals")
            good = (_close(actual, want) if isinstance(actual, (int, float)) and want is not None
                    else actual == want)
            report["assertions"].append({**base, "expected": want, "actual": actual, "ok": good})
            if not good:
                report["ok"] = False

        for item in expect or []:
            sh = item.get("sheet") or sheet
            if not sh:
                continue
            ref = item["cell"]
            scan_errors(wb[sh], *range_boundaries(ref))

        if region and sheet:
            ws = wb[sheet]
            c1, r1, c2, r2 = range_boundaries(region)
            scan_errors(ws, c1, r1, c2, r2)
            # 0 个也要报。不报的话「扫过了、确实没问题」和「这段根本没跑」
            # 长得一模一样——第三轮那次就是当成"没检测到"又去看图，多花 4 轮。
            report["width_overflow"] = _width_overflow(ws, c1, r1, c2, r2)
    return report


# ------------------------------------------------------- 渲染会变成 ### 的格

def _disp_width(s: str) -> float:
    """屏幕上占几个字符宽：东亚全角算 2，其余算 1。

    够用来判断"这串数字放不放得下"，不需要拿真实字体量一遍。
    """
    return sum(2.0 if east_asian_width(ch) in ("W", "F") else 1.0 for ch in s)


def _num_width(s: str) -> float:
    """数字串的显示宽度。

    半角数字在 Arial/Calibri 这类字体里比"标准字符"窄，实测约 0.9：
    `179,708,006,539.00` 是 18 个字符，能塞进 16.45 的列里（看图确认过）。
    按 1.0 算会把这种边缘情形全报成 ###，报多了就没人信这个字段了。
    """
    return sum(2.0 if east_asian_width(ch) in ("W", "F") else 0.9 for ch in s)


def _col_width(ws, idx: int, default_w: float) -> float:
    """取第 idx 列的实际宽度。

    不能只看 `column_dimensions[letter]`：模板常把连续几列写成一个列组
    （`<col min=12 max=17 width=14/>`），openpyxl 只按 min 那一列存一条，
    组内其它列查出来是 None。第一版拿 None 就退回默认 8.66，于是把 M~Q
    五列全部当成"没设宽度"，报了一堆假的 ###。
    """
    letter = get_column_letter(idx)
    d = ws.column_dimensions.get(letter)
    if d is not None and d.width:
        return d.width
    for dd in ws.column_dimensions.values():
        if (dd.width and dd.min is not None and dd.max is not None
                and dd.min <= idx <= dd.max):
            return dd.width
    return default_w


def _width_overflow(ws, c1: int, r1: int, c2: int, r2: int) -> dict:
    """哪些数字格在图上会显示成 `###`。

    纯物理预警，不猜任何业务：Excel 的规则是"数字列宽不够就整格填 ####"，
    而文本是溢出到右边或截断，永远不会变 `###`。所以只看数字。
    日期也走这条（它本质是数字 + 格式）。

    为什么值得单列一项：这个信号以前只能靠看图撞见——图只画一页，超宽的
    那一格在第 218 行就漏了。工具里能算的东西不该留给运气。
    """
    default_w = getattr(ws.sheet_format, "defaultColWidth", None) or 8.43
    cols: dict[str, int] = {}
    sample: list[dict] = []
    widths: dict[str, float] = {}
    need_max: dict[str, float] = {}
    total = 0
    for c in range(c1, c2 + 1):
        letter = get_column_letter(c)
        width = _col_width(ws, c, default_w)
        widths[letter] = round(width, 2)
        for r in range(r1, r2 + 1):
            cell = ws.cell(row=r, column=c)
            v = cell.value
            if isinstance(v, bool) or not isinstance(v, (int, float)):
                continue
            text = format_number(v, cell.number_format).strip()
            # 两头空白不算：会计格式 `_-` 会在两边各留一个占位空格，那是排版用的，
            # 不占可见宽度。第一版没 strip，把 H 列 23 个正常的十亿级数字全报了 ###，
            # 渲染出来一看全是完整数字——误报比不报更糟，会让人不再信这个字段。
            need = _num_width(text)
            need_max[letter] = max(need_max.get(letter, 0.0), need)
            if need > width + 0.2:
                total += 1
                cols[letter] = cols.get(letter, 0) + 1
                if len(sample) < 6:
                    sample.append({"cell": cell.coordinate, "text": text[:22],
                                   "col_width": round(width, 2), "need": round(need, 1)})
    # 把用到的列宽和最宽的数字一并带回去。第三轮出现过"检测器说 0 个、
    # 图里满屏 ###"的争论，双方都对不了账——因为返回里只有结论、没有依据。
    # 现在 count=0 时也能看出"J 列宽 8.66、最宽数字需要 12.6"这种矛盾，
    # 或者"J 列已经是 18，本来就不该溢出"这种解释。
    ranked = sorted(need_max.items(), key=lambda kv: -kv[1])[:12]
    out: dict = {"count": total, "cols": cols,
                 "scanned": max(0, c2 - c1 + 1) * max(0, r2 - r1 + 1),
                 "region": f"{get_column_letter(c1)}{r1}:{get_column_letter(c2)}{r2}",
                 "col_widths": {k: widths[k] for k, _ in ranked},
                 "max_need": {k: round(v, 1) for k, v in ranked}}
    if total:
        out["sample"] = sample
        out["note"] = ("这些数字的显示宽度超过列宽，图上会变成 ###；数值本身是对的，"
                       "但看图会误以为是空格或异常。加宽对应列即可消除")
    else:
        out["note"] = "扫过，没有被列宽截断的数字格"
    return out


def _close(a, b, tol: float = 1e-6) -> bool:
    try:
        return abs(float(a) - float(b)) <= tol * max(1.0, abs(float(b)))
    except (TypeError, ValueError):
        return False


def _sum_over(src: dict) -> tuple[float | None, str]:
    """把 {file, sheet, region} 里的数字加起来，作为断言的期望值。

    来源文件必须已经算过（公式格没有缓存值就是 None，会被跳过）——
    跳过的格子会让和偏小，所以这里如实返回参与求和的格数。
    """
    fpath = pathlib.Path(src["file"])
    if not fpath.exists():
        raise ValueError(f"equals_sum_of 的来源文件不存在：{fpath}")
    wb = load_workbook(fpath, data_only=True)
    try:
        ws = wb[src["sheet"]]
        c1, r1, c2, r2 = range_boundaries(src["region"])
        total, used = 0.0, 0
        for row in ws.iter_rows(min_row=r1, max_row=r2, min_col=c1, max_col=c2):
            for cell in row:
                if isinstance(cell.value, (int, float)):
                    total += float(cell.value)
                    used += 1
        origin = f"{fpath.name}#{src['sheet']}!{src['region']}（{used} 格）"
        return (total if used else None), origin
    finally:
        wb.close()


def formulas_survived(path: str | pathlib.Path, sheet: str, region: str) -> dict:
    wf = load_workbook(path, data_only=False)[sheet]
    wv = load_workbook(path, data_only=True)[sheet]
    c1, r1, c2, r2 = range_boundaries(region)
    out = []
    for r in range(r1, r2 + 1):
        for c in range(c1, c2 + 1):
            f, v = wf.cell(row=r, column=c).value, wv.cell(row=r, column=c).value
            if isinstance(f, str) and f.startswith("="):
                out.append({"cell": wf.cell(row=r, column=c).coordinate,
                            "formula": f, "value": v})
    return {"file": str(path), "sheet": sheet, "region": region,
            "formula_cells": len(out), "cells": out}
