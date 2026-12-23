# -*- coding: utf-8 -*-
"""Excel Use —— 不猜结构，只给观察手段。

三个原语：
  viewport  视窗：把表格的一段渲染成带行列座标的图片，分页、缩放、公式高亮
  kit       手脚：安全的读写、填充、改动留痕、真引擎重算与断言
  sheetfast 只解析需要的那几行（openpyxl 是"全量物化"，看图用不着）

设计约定（比代码重要）：
  1. 本包不包含任何"表头在第几行""合并块在哪"之类的识别逻辑。结构由模型看出来的。
  2. 一切改动都要能被回读证明；重算用真 Excel，不自己模拟。
  3. 产物必须还是人能接着手工编辑的 .xlsx。

子模块按需导入：openpyxl 一家就占 0.4s 启动（还连带 numpy），
而看图/看图这条主路径完全不需要它。
"""
from __future__ import annotations

import importlib

_LAZY = ("com", "kit", "viewport", "sheetfast", "render", "numfmt", "bridge",
         "exceld", "align")

__all__ = list(_LAZY)
__version__ = "0.8.2"


def __getattr__(name: str):
    if name in _LAZY:
        return importlib.import_module(f".{name}", __name__)
    raise AttributeError(f"module {__name__!r} has no attribute {name!r}")
