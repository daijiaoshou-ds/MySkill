# -*- coding: utf-8 -*-
"""convert：把老格式 / 宏工作簿另存为 .xlsx。

两种用途，一句话分得开：

  .xls / .xlsb   **读不了**——整条读取链路只认 OOXML，不转就一点都看不见。
  .xlsm / .xltm  **读得了，但改不得**——openpyxl 存一次就把 VBA 剥了。要改就先
                 转成 .xlsx（宏不跟过去，这是转换的定义），再在转出来的表上动手。

转换走本机表格引擎（和 recalc 同一个后端），不引入 xlrd 之类的第三方解析器：
xls 是 BIFF 二进制格式，能读它的库和能读 OOXML 的库是两套完全不同的东西，
为了偶尔一次转换去养一个解析器不划算。走引擎而不是 openpyxl，是因为 SaveAs
比 openpyxl 重写保真得多（切片器、形状这些它没建模的东西只有引擎存得下来）。

**转换是有损的**：宏、部分自定义数字格式在 SaveAs 到 xlsx 时不保证保留。
这里只用它取单元格值和表头结构，别的不要指望。
"""
from __future__ import annotations

import pathlib

from . import com
from .sheetfast import FastBook

# 老格式（读不了）+ 宏工作簿（改不得）。两类都要过一遍引擎才算拿到能改的表。
LEGACY = {".xls", ".xlsb", ".xltx", ".xltm", ".xlt", ".xlsm"}

_VBS = """
On Error Resume Next
Dim xl, wb, src, dst
src = WScript.Arguments(0)
dst = WScript.Arguments(1)
Set xl = CreateObject("Excel.Application")
If xl Is Nothing Then
  WScript.Echo "NOENGINE " & Err.Description
  WScript.Quit 1
End If
xl.Visible = False
xl.DisplayAlerts = False
Set wb = xl.Workbooks.Open(src)
If wb Is Nothing Then
  WScript.Echo "OPENFAIL " & Err.Description
  WScript.Quit 1
End If
wb.SaveAs dst, 51
If Err.Number <> 0 Then
  WScript.Echo "SAVEFAIL " & Err.Description
  WScript.Quit 1
End If
wb.Close False
xl.Quit
WScript.Echo "DONE"
"""


def needs_convert(path: str | pathlib.Path) -> bool:
    return pathlib.Path(path).suffix.lower() in LEGACY


def to_xlsx(src: str | pathlib.Path, dst: str | pathlib.Path | None = None,
            force: bool = False) -> dict:
    """把一本老格式工作簿另存为 xlsx，返回转换结果。

    dst 省略时落在源文件旁边（同名 .xlsx）。已存在且 force=False 时跳过——
    转一次要好几秒，重复调用同一批文件不该反复付这个钱。
    """
    src_p = pathlib.Path(src).resolve()
    if not src_p.exists():
        raise FileNotFoundError(f"文件不存在：{src_p}")
    if not needs_convert(src_p):
        raise ValueError(f"{src_p.suffix} 不用转换：读取链路本来就能读")
    if not com.available():
        raise com.ComError(
            "转换要本机装 Excel 或 WPS：.xls 是 BIFF 二进制，纯 Python 侧没有"
            "零依赖的读法；.xlsm 也只有引擎才存得干净")
    dst_p = pathlib.Path(dst).resolve() if dst else src_p.with_suffix(".xlsx")
    if dst_p.exists() and not force:
        info = _describe(dst_p)
        return {"source": str(src_p), "output": str(dst_p), "skipped": True, **info}

    # SaveAs 不会替你建目录，父目录不存在时报的是"无效的过程调用或参数"，
    # 完全看不出跟路径有关
    dst_p.parent.mkdir(parents=True, exist_ok=True)
    com._run_vbs(_VBS, [str(src_p), str(dst_p)], timeout=300)
    if not dst_p.exists() or dst_p.stat().st_size == 0:
        raise com.ComError(f"引擎报告成功但没生成文件：{dst_p}")
    info = _describe(dst_p)
    out = {"source": str(src_p), "output": str(dst_p), "skipped": False, **info}
    from .kit import has_vba
    if has_vba(src_p):
        out["note"] = ("源文件带宏（vbaProject.bin），转换不把它带过去——"
                       "要保留宏只能在 Excel 里改原文件。")
    return out


def _describe(p: pathlib.Path) -> dict:
    """转完立刻读一遍：确认它是能打开的 OOXML，顺便把表名带回去。

    不验这一步的话，"转换成功"可能只是一个 0 字节或半截的文件，
    要到后面 xl_sheets 才炸，错误信息就离现场很远了。
    """
    with FastBook(p) as b:
        names = list(b.sheet_names)
    return {"sheets": len(names), "names": names[:12],
            "bytes": p.stat().st_size,
            "more": max(0, len(names) - 12)}
