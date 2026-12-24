# -*- coding: utf-8 -*-
"""工具层：一份规格、一份格式化、一份 instructions，两个前端共用。

这一层不认识「前端」：返回的内容块只有两种——

    {"type": "text",  "text": "..."}
    {"type": "image", "path": "C:/.../p1.png"}

图片给的是**路径**，不是字节：MCP 前端要的是内联 base64（图直接进模型上下文），
DSH 前端要的是 filesystem 路径（再交给 attachments.saveImage 走 harness 的降采样）。
把字节塞进这一层，两边都会被对方的约束绑住。

所以：

  mcp.py   传输层：stdio JSON-RPC，把 image 块编码成 base64
  dsh.py   传输层：一次性调用，把 image 块留给 JS 去读文件

改工具行为只改这里；改传输只改那两个适配器。这两件事以前是混在一起的。
"""
from __future__ import annotations

import json
import os
import pathlib
import traceback

# 可选工具：对齐诊断与公式清单。两边前端默认都给全，留着这个集合是为了
# 做 harness 之间的对照时能把工具集裁成同一份（把名字从这个集合里去掉即可）。
EXTRA_TOOLS = {"xl_align", "xl_formulas"}

INSTRUCTIONS = """Excel Use｜Excel 工作簿工具包（.xlsx）：读懂真实底稿并精确取数、汇总、修改、重算、校验。
布局画成带坐标的图由你判断，值按坐标精确读取；写入保活公式与合计区间，重算交真 Excel。

碰到 Excel 任务请先盘点、再看、再动手，
不要一上来就写 openpyxl 脚本——那等于把「怎么读这张表」重新猜一遍。
分工：结构发现、写入、校验用 xl_*；成百上千行的抽取/折算/汇总放本地脚本做，别用 xl_read 逐行搬。

标准顺序：
1. xl_sheets 盘点。真实工作簿常有 20~40 张表（封面/明细/审定/核对/上年版本/隐藏底稿），
   「到底有哪几张、各多大」是每次取数或搬运的第一步，且与科目无关。
2. xl_look 看图定结构（whole=true 出头部缩略图：整表只画前 60 行，只为看布局）。
   工具不做任何结构识别——它只把表画出来，
   表头在第几行、哪块是合并、哪行是小计、哪列是公式，都要你自己看着图判断。
   宽表要翻 page_col，否则列被压扁、坐标失去意义。
3. xl_read 取精确值（位置已知）或 xl_sql 扫全表（答案不在已知位置上）。
4. xl_write 写入。底稿的合计/勾稽用 formula 保持活公式；批量数据先算干净再灌 values。
   明细区行数不够用 insert，它会连带把合计区间撑开。
   清示例行/模板行用 delete，删列用 delete_col——绕开等于放弃合计区间和公式继承。
   新建表用 add_sheet。
   recalc=true 写完顺手重算；out=file 可原地写。
5. xl_recalc → xl_check → xl_look 三步复核，缺一不可。
   openpyxl 写完公式文件里没有结果，不重算就是开环；
   check 只读值，看不见「列宽不够显示成 ###」和对齐错乱，那些只有 look 看得见。

几条硬规矩：
- 数字从 xl_read 取，不要从图上的像素读。图负责拓扑，数字才算数。
- 合计/分组/去重不要用 xl_read 搬全表（5 万行是 60 万 token），用 xl_sql；
  多块表头同名列重时用 "_col_<列字母>"（如 t."_col_AR"）锁死到列，别按表头文字猜。
- 同一份文件要看/读多个位置，一次给 targets 数组，不要来回调 N 次。
- 不知道某个数落在哪张表时用 xl_find，别写脚本扫全库；它只列候选，命中不等于对上。
- 看不出某列是什么口径时，先 xl_read(as="profile") 看列的形态（类型/空值率/区间/中位），别先猜。
- 宽底稿的表头用 xl_read(as="headers") 一次摊成列号+路径+类型+样本，别自己写脚本 dump；
  表头行数自动探（含判定依据），别硬给；给多给少都会提示。
- 看底色/批注/合并/行高/数字格式用 xl_read(as="styles")，别退回 openpyxl 只读脚本。
- 互不依赖的调用放进同一条消息一次发；每个请求都重发上下文，一步一调最贵。
- 改既有工作簿一律走 xl_*；新建交付表用 xl_write(create=true)。别和 office / office-xlsx 技能混用同一份文件：两边各自整本重写，后写的把前一次的结果冲掉。openpyxl 会丢的是宏（.xlsm）和切片器；透视表、图表都保留。
- .xls/.xlsb 先 xl_convert；.xlsm 能读，带宏的要改也得先转（宏不带过去）。
- 跨文件核对用 xl_check 的 equals_sum_of，由工具比，不要自己读两个数心算。
- 多张表结构对不齐时先用 xl_align 看列路径差异，不要逐个打开猜。
- 返回里 pivot_sources 非空 = 这张表是透视表的数据源，透视缓存不会跟着更新（显示旧快照，且不报错），要在交付说明里写明。
"""

# 按需加载时给模型看的目录（一句话一个工具）。DSH 与 MCP 两个前端共用。
# 完整用法在加载后才作为工具结果返回——这里只负责让模型知道"值不值得加载"。
CATALOG = {
    "xl_sheets": "盘点工作簿：表清单、行列、隐藏、真实内容范围",
    "xl_align": "多表列头路径对齐、查同名异义",
    "xl_look": "渲染带坐标的图片看结构（宽表翻 page_col）",
    "xl_read": "精确读值/公式，或表头/列形态/样式批注概览",
    "xl_sql": "一条 SQL 扫全表：汇总/分组/筛选",
    "xl_write": "按 ops 写入：values/formula/insert/delete/add_sheet/样式",
    "xl_recalc": "真 Excel 重算并落盘（公式才有值）",
    "xl_check": "回读断言 + 错误值/列宽检查",
    "xl_convert": ".xls/.xlsb/.xlsm 另存为 .xlsx",
    "xl_formulas": "列公式原文 / 公式模式体检",
    "xl_find": "跨文件找这个值落在哪一格",
}


# ----------------------------------------------------------------- 路径

def _root() -> pathlib.Path:
    """相对路径的解析基准。

    MCP 客户端拉起本进程时 cwd 由它决定（通常是会话工作目录），所以默认用 cwd；
    需要固定时给 EXCELUSE_ROOT 环境变量。子进程 cwd 与用户看到的目录不一致是
    「文件明明在却报不存在」的常见来源，所以这里只在一处做解析，别的地方不再猜。
    """
    env = os.environ.get("EXCELUSE_ROOT")
    return pathlib.Path(env).resolve() if env else pathlib.Path.cwd()


def _abs(p: str) -> str:
    if not isinstance(p, str) or not p:
        raise ValueError("路径不能为空")
    path = pathlib.Path(p)
    if not path.is_absolute():
        path = _root() / path
    return str(path)


# --------------------------------------------------------------- 输出块

def _text(s: str) -> dict:
    return {"type": "text", "text": str(s)}


def _image(path: str) -> dict:
    """只给路径。编码成什么形状由前端决定，见模块文档串。"""
    return {"type": "image", "path": str(path)}


def _json_default(o):
    """openpyxl 会把「时间/日期格式的数值」直接给成 datetime 对象，json 不认。

    实测：一张底稿的勾选格 `=IF(AND(...),"√",0)`，缓存值 0、单元格是时间格式，
    openpyxl 给 `datetime.time(0,0)`，于是整个返回在 `json.dumps` 当场抛
    `TypeError: Object of type time is not JSON serializable`——**一格坏，整批丢**。
    值本身没错，错在没人兜底。

    转成「Excel 会显示成什么样」：日期 → `2025-12-31`，时间 → `00:00:00`，
    Decimal → float。这是显示口径，不是业务判断。
    """
    from datetime import date, datetime, time
    from decimal import Decimal
    if isinstance(o, datetime):
        return o.strftime("%Y-%m-%d %H:%M:%S")
    if isinstance(o, date):
        return o.isoformat()
    if isinstance(o, time):
        return o.strftime("%H:%M:%S")
    if isinstance(o, Decimal):
        return float(o)
    raise TypeError(f"Object of type {type(o).__name__} is not JSON serializable")


# ------------------------------------------------------- 格式化（照搬插件）

def _compact_hidden(values, *, columns: bool = False, max_runs: int = 6) -> str:
    """隐藏行列只报连续区间，别把一个三千行的清单逐个念给模型。

    数据层仍返回完整列表供程序用；这里只压模型看到的文字。最坏情况（隐藏/可见
    逐行交替）也只列前几个区间，再报总段数和总数，输出有上限。
    """
    if not values:
        return ""
    if columns:
        from openpyxl.utils import column_index_from_string, get_column_letter
        nums = sorted({column_index_from_string(str(v)) for v in values})
        label = lambda n: get_column_letter(n)  # noqa: E731
        unit = "列"
    else:
        nums = sorted({int(v) for v in values})
        label = str
        unit = "行"
    runs: list[tuple[int, int]] = []
    start = prev = nums[0]
    for n in nums[1:]:
        if n == prev + 1:
            prev = n
            continue
        runs.append((start, prev))
        start = prev = n
    runs.append((start, prev))
    parts = [label(a) if a == b else f"{label(a)}-{label(b)}" for a, b in runs]
    shown = "、".join(parts[:max_runs])
    if len(parts) > max_runs:
        shown += f" 等 {len(parts)} 段"
    return f"{shown}（共 {len(nums)} {unit}）"


def _fmt_look(meta: dict, coords: bool = True) -> str:
    """图必须配坐标对照，否则「看图」只能得出形容词。

    coords=False 把 y/x 那两行关掉：一页 110 行就是 110 个数，而多数时候只需要
    知道「画的是第几行到第几行」。要按像素定位某一格时才打开。
    """
    p = meta.get("page") or {}
    rows = meta.get("rows") or {}
    cols = meta.get("cols") or {}
    pix = meta.get("pixels") or {}
    lines = [f"{meta.get('file')} / {meta.get('sheet')} / {meta.get('region_rendered')}",
             f"纵向第 {p.get('index')}/{p.get('count')} 页："
             f"行 {rows.get('first')}-{rows.get('last')}（{rows.get('count')} 行）",
             f"列 {cols.get('first')}-{cols.get('last')}"
             + (f"（横向第 {p.get('col_index')}/{p.get('col_count')} 页，翻列用 page_col）"
                if (p.get("col_count") or 1) > 1 else "")]
    if (p.get("col_count") or 1) > 1:
        # 以前只写在"列 A-A（横向第 1/2 页）"那一行的括号里，模型略读就当成
        # 整块 region 都画了——真实反馈：看 A1:B18 只拿到 A 列，以为表缺列。
        lines.insert(1, f"⚠ 横向分页：你请求的 {meta.get('region_requested')} 被分成 "
                        f"{p.get('col_count')} 页，本图只含列 {cols.get('first')}-{cols.get('last')}"
                        f"（第 {p.get('col_index')}/{p.get('col_count')} 页）；"
                        f"其余列用 page_col=1..{p.get('col_count')} 翻，不要当成表缺列。")
    if p.get("note"):
        lines.append(f"分页：{p['note']}")
    if meta.get("overlay"):
        lines.append("淡黄底 = 含公式的格子（不是识别，只是把已有属性投影上去）")
    if meta.get("formula_no_cache"):
        lines.append(f"注意：有 {meta['formula_no_cache']} 个公式格在这份文件里没有缓存结果，"
                     "图上显示为空白——不是「没有值」，要看得先 xl_recalc")
    lines.append("")
    if coords:
        lines.append("像素/坐标对照（y 为该行顶端在图片中的像素纵坐标，x 为该列左端）：")
        y = [("-" if v is None else str(round(v))) for v in (rows.get("y_offsets") or [])]
        lines.append(f"  行 {rows.get('first')} 起：y = {', '.join(y)}")
        x = [("-" if v is None else str(round(v))) for v in (cols.get("x_offsets") or [])]
        lines.append(f"  列 {cols.get('first')} 起：x = {', '.join(x)}")
        lines.append(f"  图片 {pix.get('width')}x{pix.get('height')}px，"
                     f"{(meta.get('pixels') or {}).get('px_per_point', '?')} px/point")
        if meta.get("scale") and meta["scale"] != 1:
            lines.append(f"  这张图已放大 {meta['scale']}×，上面的坐标与 px/point 都按该倍数换算过")
    else:
        lines.append(f"  图片 {pix.get('width')}x{pix.get('height')}px（坐标表已关，要定位单格加 coords=true）")
    if meta.get("hidden_rows"):
        lines.append(f"注意：区域内有隐藏行 {_compact_hidden(meta['hidden_rows'])}；图上不占高度")
    if meta.get("hidden_cols"):
        lines.append(f"注意：区域内有隐藏列 {_compact_hidden(meta['hidden_cols'], columns=True)}；图上不占宽度")
    lines.append("")
    lines.append("看图只读结构（层级/合并/边框/颜色/对齐/删除线/谁挤成了 ######），"
                 "精确数字用 xl_read 取值，不要从像素里读数字。")
    return "\n".join(lines)


def _fmt_profile(r: dict) -> str:
    """列形态摊成一张表。每列一行，宽的是"空不空 / 几个值"，不是值本身。"""
    head = (f"列形态 {r['region']}（{r['rows']} 行"
            + ("，只扫了前 %d 行" % r["rows"] if r.get("sampled") else "，全扫")
            + "）。只看形态，不含业务判断：\n")
    lines = []
    for c in r["cols"]:
        col = f"{c['col']:3}"
        ne, tot = c["non_empty"], c["total"]
        if c["kind"] == "empty":
            lines.append(f"{col} —  {ne}/{tot} 整列为空")
            continue
        if ne < tot:
            # 一位小数：round() 会把 3/937 报成「100% 空」，那是个假的绝对值
            empty = 100 - ne * 100 / tot
            ratio = f"{ne}/{tot}({empty:.1f}%空)".replace(".0%", "%")
        else:
            ratio = f"{ne}/{tot}"
        kind = "文本" if c["kind"] == "text" else "数字"
        vals = c.get("values")
        if c["kind"] == "num":
            if c.get("distinct") == 1:
                body = f"全为 {vals[0][0]:,.10g}" if vals else "全为同一个值"
            elif vals:
                body = "  ".join(f"{v:,.10g}×{n}" for v, n in vals)
            else:
                body = (f"{c['distinct']} 种，{c['min']:,.2f} ~ {c['max']:,.2f}，"
                        f"中位 {c['median']:,.2f}")
        else:
            if vals:
                body = "  ".join(f"{v}×{n}" for v, n in vals)
            else:
                body = f"{c['distinct']} 种不同文本"
        lines.append(f"{col} {kind} {ratio}  {body}")
    return head + "\n".join(lines)


def _fmt_styles(r: dict) -> str:
    """把样式概览摊成几行字：按属性分组，同属性格子压成范围。"""
    lines = [f"样式 {r['sheet']}!{r['region']}（{r['rows']} 行 × {r['cols']} 列）。"
             "只报事实：范围是同一属性格子压成的矩形，不代表业务含义。"]

    def group(label: str, items: list[dict], fmtv=lambda v: v, none: str = "无") -> None:
        if not items:
            lines.append(f"{label}：{none}")
            return
        parts = []
        for it in items:
            rs = "、".join(it["ranges"][:5])
            if len(it["ranges"]) > 5:
                rs += f" 等（共 {it['cells']} 格）"
            more = f"；另有 {it['more_ranges']} 段未列" if it.get("more_ranges") else ""
            parts.append(f"{fmtv(it['value'])} {it['cells']} 格 → {rs}{more}")
        lines.append(f"{label}：" + "；".join(parts))

    group("填充", r.get("fills") or [], fmtv=lambda v: f"#{v}", none="无（只看实心填充，白色不算）")
    group("加粗", r.get("bold") or [], fmtv=lambda v: "是")
    group("字体色", r.get("font_colors") or [], fmtv=lambda v: f"#{v}", none="无非默认色")
    group("数字格式", r.get("number_formats") or [], none="全是 General")

    merges = r.get("merges") or []
    if merges:
        more = f" …另有 {r['merges_more']} 处" if r.get("merges_more") else ""
        lines.append(f"合并 {len(merges) + (r.get('merges_more') or 0)} 处："
                     + "、".join(merges) + more)
    else:
        lines.append("合并：无")

    def packed(d: dict, is_row: bool) -> str:
        """连续且同值的行/列压成一段，如 73-80行=14.75、B-G=14.2727。"""
        if not d:
            return ""
        from openpyxl.utils import column_index_from_string, get_column_letter
        items = sorted(((int(k) if is_row else column_index_from_string(k), v)
                        for k, v in d.items()))
        out = []
        s = prev = items[0][0]
        val = items[0][1]
        for idx, v in items[1:] + [(None, None)]:
            if idx is not None and idx == prev + 1 and v == val:
                prev = idx
                continue
            if is_row:
                label = f"{s}行" if s == prev else f"{s}-{prev}行"
            else:
                label = get_column_letter(s) if s == prev else f"{get_column_letter(s)}-{get_column_letter(prev)}"
            out.append(f"{label}={val:g}")
            if idx is not None:
                s = prev = idx
                val = v
        return "、".join(out)

    rh = r.get("row_heights") or {}
    rh_more = f" …另有 {r['row_heights_more']} 行" if r.get("row_heights_more") else ""
    lines.append("自定义行高：" + (packed(rh, True) + rh_more if rh else
                                  f"无（默认 {r.get('default_row_height'):g}）"))
    cw = r.get("col_widths") or {}
    cw_more = f" …另有 {r['col_widths_more']} 列" if r.get("col_widths_more") else ""
    lines.append("列宽：" + (packed(cw, False) + cw_more if cw else
                            f"无显式列宽（默认 {r.get('default_col_width'):g}）"))
    if r.get("hidden_rows") or r.get("hidden_cols"):
        hid = []
        if r.get("hidden_rows"):
            hid.append("行 " + _compact_hidden(r["hidden_rows"]))
        if r.get("hidden_cols"):
            hid.append("列 " + _compact_hidden(r["hidden_cols"], columns=True))
        lines.append("隐藏：" + "；".join(hid))

    comments = r.get("comments") or []
    total = r.get("comments_total") or 0
    if not comments:
        lines.append("批注：无")
    else:
        lines.append(f"批注 {total} 条：")
        for cm in comments:
            body = str(cm.get("text") or "").replace("\r", "").replace("\n", " / ")
            trunc = f"…（截断 {cm['text_truncated']} 字）" if cm.get("text_truncated") else ""
            au = f" [{cm['author']}]" if cm.get("author") else ""
            lines.append(f"  {cm['cell']}{au}：{body}{trunc}")
        if r.get("comments_more"):
            lines.append(f"  …另有 {r['comments_more']} 条未列（缩小 region 看）")
    return "\n".join(lines)


def _fmt_overview(meta: dict, sheet: str) -> str:
    """缩略图的说明。它不参与分页，所以只说"画了多少行、还剩多少"。"""
    pix = meta.get("pixels") or {}
    ppr = meta.get("px_per_row") or 0
    # 宽表缩略后每行可能只剩两三像素，表头读不出来——但图照旧返回，模型会以为
    # "看过了"。这种"看过了却什么都没看见"必须明说，否则它按错的结构往下走。
    warn = ("\n**每行只有 %spx，表头读不出来**——这张表 %s 列，缩略时被横向压扁。"
            "改用 xl_look(region=...) 分块看，或翻 page_col。" % (ppr, meta.get("col_count"))
            ) if 0 < ppr < 6 else ""
    return (f"{meta.get('file')} / {sheet} / {meta.get('region')}\n"
            f"缩略图 {pix.get('width')}x{pix.get('height')}px，约 {meta.get('px_per_row')}px/行，"
            f"画了 {meta.get('shown_rows')}/{meta.get('row_count')} 行、"
            f"{meta.get('col_count')} 列。\n{meta.get('note')}{warn}\n"
            "这张图只解决「结构长什么样」。列认出来之后，取数用 xl_read（位置已知）"
            "或 xl_sql（要扫全表）。")


def _fmt_sheets(r: dict) -> str:
    out = []
    missing = False
    for b in r.get("books") or []:
        name = pathlib.Path(b.get("file", "")).name
        if b.get("error"):
            out.append(f"【{name}】读不了：{b['error']}")
            out.append("  如果这是 .xls / .xlsb 老格式，先用 xl_convert 转成 xlsx")
            out.append("")
            missing = missing or "文件不存在" in str(b["error"])
            continue
        # 表名里可能有看不见的字符。Excel 允许 '明细表' 和 '明细表 ' 并存，列表里
        # 印出来一模一样，而按名字取数会落到其中一张——**不报错，读的是另一张表**。
        # 与去空格后不同的名字加引号打出来，那个空格就肉眼可见了。
        def shown(nm) -> str:
            nm = str(nm)
            return repr(nm) if nm != nm.strip() else nm

        hidden = b.get("hidden") or []
        hid = (f"，隐藏 {len(hidden)} 张：{', '.join(shown(h) for h in hidden)}"
               if hidden else "")
        out.append(f"【{name}】{b.get('sheet_count')} 张表{hid}")
        for s in b.get("sheets") or []:
            mark = "" if s.get("state") == "visible" else f" [{s.get('state')}]"
            # 被残留格式撑宽的表：物理宽度和真实内容宽度一起给。
            # 只报 16366 列会让人以为真有一万六千列，圈区域时白圈。
            cc = s.get("content_cols")
            size_txt = (f"{s.get('cols')}列（实 {cc}）" if cc
                        else f"{s.get('cols')}列")
            cr = s.get("content_rows")
            rows_txt = (f"{s.get('rows')}行（实 {cr}）" if cr
                        else f"{s.get('rows')}行")
            out.append(f"  {str(s.get('index')).rjust(2)}. {shown(s.get('name'))}"
                       f"  {rows_txt}×{size_txt}  {s.get('size')}{mark}  {s.get('region')}")
        clash: dict[str, list] = {}
        for s in b.get("sheets") or []:
            clash.setdefault(str(s.get("name")).strip(), []).append(s.get("index"))
        clash = {k: v for k, v in clash.items() if len(v) > 1}
        if clash:
            out.append("  ⚠ 有表名去掉首尾空格后重名：" + "、".join(
                f"{k}（第 {'、'.join(str(i) for i in v)} 张）" for k, v in clash.items())
                + "。Excel 允许，看着一模一样；取数时用上面带引号的那个名字，"
                  "引号里的空格也要一起传")
        if b.get("by_rows"):
            out.append("  行数最多：" + " / ".join(
                f"{s['name']}({s['rows']}×{s['cols']})" for s in b["by_rows"]))
        if b.get("phantom_note"):
            out.append("  ⚠ " + b["phantom_note"])
        out.append("")
    if missing:
        # 批量这条路径不走 friendly，报错里只有解析后的绝对路径。模型看见
        # `C:\task\x.xlsx` 会以为文件该在那，而真实原因是「相对路径的基准不是它想的地方」。
        # 把基准写出来，它才知道该改用绝对路径还是改 EXCELUSE_ROOT。
        out.append(f"（相对路径基准：{_root()}，来自 EXCELUSE_ROOT 或进程 cwd）")
        out.append("")
    if r.get("note"):
        out.append(r["note"])
    return "\n".join(out)


def _fmt_sql(r: dict) -> str:
    head = (f"表 {r.get('table_rows')} 行 · 返回 {r.get('row_count')} 行"
            + (f"（已截断到 {r.get('limit')}）" if r.get("truncated") else ""))
    cols = " | ".join(map(str, r.get("columns") or []))
    body = ["\t".join("" if v is None else str(v) for v in row) for row in r.get("rows") or []]
    warn = []
    if r.get("note"):
        warn.append(r["note"])
    # 同一列里数字和文本混着，基本是「选错列」的签名：勾选列（√）混进借方金额、
    # 备注混进编码。它**不报错**，返回照样一行一行给你看，只有列里有"√"这种
    # 明显不属于金额的东西时才该提醒。纯文本列（主体/名称）不会被误报——它是均质的。
    cols_all = list(r.get("columns") or [])
    mixed = []
    for ci, cname in enumerate(cols_all):
        vals = [row[ci] for row in (r.get("rows") or []) if ci < len(row)]
        nums = [v for v in vals if isinstance(v, (int, float)) and not isinstance(v, bool)]
        txts = [v for v in vals if isinstance(v, str) and v.strip()]
        if nums and txts:
            mixed.append((cname, len(nums), len(txts), txts[0]))
    if mixed:
        warn.append("这些列里数字和文本混着，很可能选错了列：" + "；".join(
            f"{c}（数字 {n}／文本 {t}，如 {json.dumps(s0, ensure_ascii=False)}）"
            for c, n, t, s0 in mixed[:3]))
    cf = r.get("coerce_failed") or {}
    if cf.get("count"):
        by = cf.get("by_column") or {}
        where = "、".join(f"「{k}」{v} 格" for k, v in list(by.items())[:3])
        warn.append(f"有 {cf['count']} 个格子看着是数字却转不成数值"
                    + (f"（{where}）" if where else "")
                    + "；它们在这几列里是文本，SUM 会跳过——是脏数据，"
                      "先看清是什么，或按文本口径处理")
    # 不再回显列类型：它每行都占一整行，而"某列意外是 TEXT"这件事
    # 已经被 coerce_failed 单独报了，重复一遍只是噪声。
    return "\n".join([head, f"列：{cols}", *body, *([""] + warn if warn else [])])


def _fmt_check(result: dict) -> str:
    out = []
    # 长得像错误值的文本顶在前面：它们不是 Excel 算错的，和 errors 混在一起
    # 会让"200 处错误值"盖住真正算错的那几格。
    texts = result.get("error_texts") or []
    if texts:
        sample = "、".join(f"{t['cell']} {t['value']}" for t in texts[:5])
        more = "" if len(texts) <= 5 else f" 等 {len(texts)} 格"
        out.append(f"注意：{sample}{more} 的内容是**文本**，不是 Excel 算错的错误值"
                   "（多半是占位符）；真错误值在 errors 里")
    # 列宽溢出顶在最前面：它不影响 ok，只有单独读这个字段才知道
    # 「图上的 ### 是宽度问题，不是数据问题」
    w = result.get("width_overflow")
    if w and w.get("count"):
        cols = "、".join(f"{k} 列 {n} 格" for k, n in (w.get("cols") or {}).items())
        out.append(f"注意：列宽装不下，图上会显示成 ### —— {cols}（数值是对的，加宽这几列即可）")
        for s in w.get("sample") or []:
            out.append(f"  {s['cell']} = {s['text']}（列宽 {s['col_width']}，需要 {s['need']}）")
    out.append(json.dumps(result, ensure_ascii=False, indent=1))
    return "\n".join(out)


def _fmt_align(r: dict) -> str:
    out = ["=== 容器 ==="]
    for c in r.get("containers") or []:
        hint = f"  ⚠ {c['header_hint']}" if c.get("header_hint") else ""
        out.append(f"  {c.get('id')}  {pathlib.Path(c.get('file', '')).name} / {c.get('sheet')}"
                   f"  {c.get('cols')} 列（取名 {c.get('named_cols')}）{hint}")
    pairs = r.get("pairs") or []
    if pairs:
        out.append("=== 两两差异 ===")
    for p in pairs:
        same = p.get("same_path")
        out.append(f"  {p['a']} vs {p['b']}：同路径 {same} 条，"
                   f"仅前者 {p.get('only_a_total')}，仅后者 {p.get('only_b_total')}"
                   f"，列序{'一致' if p.get('order_identical') else '不同'}")
        for x in (p.get("only_a") or [])[:4]:
            out.append(f"    - 只在 {p['a']}：{x['col']} {x['path']}  样本 {x.get('samples')}")
        for x in (p.get("only_b") or [])[:4]:
            out.append(f"    - 只在 {p['b']}：{x['col']} {x['path']}  样本 {x.get('samples')}")
        for x in p.get("leaf_collide") or []:
            out.append(f"    ! 叶子撞名「{x['leaf']}」：前者 {x['in_a']} 处、后者 {x['in_b']} 处")
        for x in p.get("renamed") or []:
            out.append(f"    ~ 疑似改名：{x['a']} → {x['b']}（相似度 {x['score']}）")
        for x in p.get("ambiguous_renames") or []:
            cand = " / ".join(x.get("candidates") or [])
            out.append(f"    ? 可能改名但候选不唯一：{x['a']} → {cand}"
                       f"（并列相似度 {x['score']}，须看值域）")
    paths = r.get("paths")
    if paths:
        # 全量列路径：这是 paths=true 唯一的意义所在。60 列 × 6 张表就是 360 行，
        # 但那正是调用方要的东西——按容器一行一条，紧凑到"列=路径 列=路径"。
        # 之前这里根本没读 r["paths"]，算了不打印，等于参数无效。
        out.append("=== 全量列路径 ===")
        for cid, items in paths.items():
            pairs = "  ".join(f"{p['col']}={p['path']}" for p in items if p.get("path"))
            out.append(f"  {cid}: {pairs or '（这张表没有可读的列名）'}")

    amb = r.get("ambiguity") or []
    if amb:
        out.append("=== 同名歧义（按列名匹配就会混口径）===")
        for a in amb[:12]:
            out.append(f"  「{a['leaf']}」 → {len(a['paths'])} 条不同路径")
            for p in a["paths"]:
                out.append(f"      {p['path']}  样本 {p.get('samples')}")
    into = r.get("into")
    if into:
        out.append(f"=== 以第 {into.get('target')} 个为目标，逐列能不能对上 ===")
        for row in into.get("cols") or []:
            det = ""
            if row["tier"] == "exact":
                det = f" → {row['exact'][:2]}"
            elif row["tier"] == "leaf":
                det = f" → 同叶子多处 {row['same_leaf'][:2]}，自己选口径"
            elif row["tier"] == "fuzzy":
                hits = row["fuzzy"]
                if len(hits) == 1:
                    det = f" → 疑似 {hits[0]['hit']}（{hits[0]['score']}）"
                else:
                    det = (" → 疑似候选不唯一："
                           + " / ".join(x["hit"] for x in hits)
                           + f"（并列 {hits[0]['score']}，须看值域）")
            out.append(f"  {row['col']:>3} {row['path']}  [{row['tier']}]{det}")
    return "\n".join(out)


# ----------------------------------------------------------------- 工具

# ------------------------------------------------------------ 批量目标

MAX_TARGETS = 16


def _each(args: dict) -> list[dict]:
    """把「单目标」和「targets 数组」统一成一份目标列表。

    批量不是每个工具各加一套 flags，而是一条统一约定：targets 里每项都是一次
    独立的单目标调用，顶层参数作默认值，单项可覆盖。处理器只要循环一次，
    不必知道自己是单个还是批量。

    为什么不让调用方传平行数组（files[] + sheets[]）：那种形状要求两列严格对齐，
    少写一个就整体错位，而且没法给不同目标不同的 region。xl_align 早期就是那样，
    只好在 CLI 里补一个 spread() 去猜——这里不再重复那个毛病。
    """
    items = args.get("targets")
    if not items:
        if not args.get("file"):
            raise ValueError("需要 file，或给 targets 数组（批量时每项自带 file/sheet）")
        return [args]
    if not isinstance(items, list):
        raise ValueError("targets 必须是数组")
    if len(items) > MAX_TARGETS:
        raise ValueError(f"一次最多 {MAX_TARGETS} 个目标（给了 {len(items)} 个），分批调用")
    base = {k: v for k, v in args.items() if k != "targets"}
    out = []
    for i, it in enumerate(items, 1):
        if not isinstance(it, dict):
            raise ValueError(f"targets 第 {i} 项必须是对象，不能是字符串")
        out.append({**base, **it})
    return out


def _label(i: int, many: bool, t: dict) -> str:
    """批量时每个结果前面必须有编号和来源，否则一串图/一段段 JSON 分不清谁是谁。"""
    if not many:
        return ""
    return f"【{i}】{pathlib.Path(str(t.get('file', ''))).name} / {t.get('sheet', '')}"


def _content_region(file: str, sheet: str) -> str:
    """区域省略 = 整表，按真实内容量取，不按 <dimension>。

    被格式撑宽的表（977×16366）按 dimension 会读回一万六千列空值。
    """
    from .sheetfast import FastBook, col_letter
    with FastBook(file) as bk:
        cr, cc = bk.sheet(sheet).content_extent()
    return f"A1:{col_letter(max(1, cc))}{max(1, cr)}"


def _fail_block(blocks: list[dict], fails: list[str], pre: str,
                exc: BaseException, what: str = "失败") -> None:
    """批量里一个目标失败：记下是谁，正文里留一块，最后统一点名。"""
    fails.append(pre or "某个目标")
    blocks.append(_text(f"{pre} {what}：{friendly(exc)}"))


def _partial_note(fails: list[str], total: int) -> list[dict]:
    """批量里没全成，抬头必须先说一句。

    失败块和正常块并排时，模型略读会当成"都成了"——真发生过：一批 7 个目标，
    其中一个抛错，报告里照抄了另外 6 个的结果。这里也不能指望 isError：传输层是
    stderr + 退出码，一置错，已经拿到的 6 份数据一起丢。放抬头而不是收尾，是因为
    长的批量结果尾部可能被截断，错误得活到截断之后。
    """
    if not fails:
        return []
    who = "、".join(fails[:6]) + ("等" if len(fails) > 6 else "")
    return [_text(f"⚠ {total} 个目标里 {len(fails)} 个失败：{who}——其余结果可用")]


def _look(args: dict) -> list[dict]:
    from . import viewport
    items = _each(args)
    many = len(items) > 1
    blocks: list[dict] = []
    fails: list[str] = []
    for i, t in enumerate(items, 1):
        pre = _label(i, many, t)
        try:
            if t.get("whole"):
                meta = viewport.overview(
                    _abs(t["file"]), t["sheet"],
                    target_px=t.get("max_px") or 1450, overlay=t.get("overlay"),
                    engine=t.get("engine") or "fast", rows=t.get("rows") or 60,
                    region=t.get("region"))
                head = _fmt_overview(meta, t["sheet"])
            else:
                meta = viewport.look(
                    _abs(t["file"]), t["sheet"], t.get("region"),
                    page=t.get("page"), max_px=t.get("max_px") or 1400,
                    scale=t.get("scale") or 1.0, overlay=t.get("overlay"),
                    engine=t.get("engine") or "fast",
                    max_col_px=t.get("max_col_px") or 1500, page_col=t.get("page_col"))
                head = _fmt_look(meta, coords=bool(t.get("coords", True)))
        except Exception as exc:
            if not many:
                raise          # 单张表失败照旧报错；批量才做隔离
            _fail_block(blocks, fails, pre, exc)
            continue
        blocks.append(_text(f"{pre}\n{head}" if pre else head))
        blocks.append(_image(meta["image"]))
    return _partial_note(fails, len(items)) + blocks


def _fmt_headers(r: dict) -> str:
    """把列摊成一张一条一行的表：列号 / 多层表头路径 / 类型 / 空率 / 样本。

    不判断哪列是币种、哪列是账龄——只把表头路径原样拼起来。
    表头跨度是自己探出来的还是调用方给的，抬头里写清楚：两者不一致时
    「表头给少了」会把表头行当数据读，而这件事在结果里看不出来。
    """
    origin = "自动" if r.get("given_header_rows") is None else f"调用方给 {r['given_header_rows']}"
    head = (f"表头 {pathlib.Path(r['file']).name} · {r['sheet']}!{r['region']}"
            f"（{r['cols_n']} 列，表头 {r['header_rows']} 行·{origin}")
    if r.get("data_from"):
        # 写「数据区」而不是「共 N 行」：N 是区域跨度，含表尾合计行与空行，
        # 不是明细条数。上一版写成「共 25 行」，被读成了 25 条记录。
        head += (f"，数据区第 {r.get('data_span') or r['data_from']} 行"
                 f"（{r.get('data_rows', 0)} 行"
                 + (f"；原始跨度 {r['raw_rows']} 行，尾部空行已排除"
                    if r.get("raw_rows", 0) > r.get("data_rows", 0) else "")
                 + "；含表尾合计/说明行）")
    head += "）。只摊列，不判断哪列是什么：\n"
    if r.get("detect_why"):
        head += f"（表头判定依据：{r['detect_why']}）\n"
    if r.get("warning"):
        head = f"⚠ {r['warning']}\n" + head
    lines = [f"列 | 表头路径 | 类型 | 非空/{r.get('data_rows') or 0} 行 | 样本"]
    for c in r["cols"]:
        path = c.get("path") or "—"
        if len(path) > 32:
            path = path[:31] + "…"
        kind = {"empty": "空列", "num": "数字", "text": "文本"}[c["kind"]]
        samp = "、".join(c.get("samples") or [])
        lines.append(f"{c['col']} | {path} | {kind} | {c['non_empty']}/{c['total']} | {samp}")
    if r.get("sample_rows") and r.get("data_rows") and r["sample_rows"] < r["data_rows"]:
        lines.append(f"（非空数、类型按全表 {r['data_rows']} 行统计；"
                     "样本只列前两个非空值）")
    return head + "\n".join(lines)


def _read(args: dict) -> list[dict]:
    from . import kit
    items = _each(args)
    many = len(items) > 1
    blocks: list[dict] = []
    fails: list[str] = []
    for i, t in enumerate(items, 1):
        pre = _label(i, many, t)
        if (t.get("as") or "value") == "headers":
            # 第五种读法：只摊列。宽底稿的两三层表头，读值要几十个 {v,f,t} 对象，
            # 看图又会被压成 3.8px/行；这个模式一条列一行，60 列也就 60 行。
            from . import profile as profile_mod
            try:
                hr = profile_mod.headers(
                    _abs(t["file"]), t["sheet"], t.get("region"),
                    header_rows=t.get("header_rows"))
                body = _fmt_headers(hr)
                # 同名叶子是"按名字取列会串口径"的信号。工具现在知道自己什么时候
                # 该被换掉：这种表拿去 xl_sql 按表头取列必错，该先看 xl_align。
                dup: dict[str, int] = {}
                for c in hr["cols"]:
                    leaf = (c.get("path") or "").split(" / ")[-1].strip()
                    if leaf:
                        dup[leaf] = dup.get(leaf, 0) + 1
                same = [k for k, n in dup.items() if n > 1]
                if same:
                    body += (f"\n⚠ 有 {len(same)} 个同名叶子（{('、'.join(same[:5]))}）——"
                             "按表头文字取列会串口径；多表对齐先用 xl_align，"
                             "取数用 xl_sql 的 \"_col_<列字母>\""  )
            except Exception as exc:
                if not many:
                    raise
                _fail_block(blocks, fails, pre, exc)
                continue
            blocks.append(_text(f"{pre}\n{body}" if pre else body))
            continue
        if (t.get("as") or "value") == "profile":
            # 第四种读法：不读值，读"这一列的形态"。摊成一张表之后，
            # 「币种 24 美元 1 人民币」和「汇率 24 个 1.0 1 个 7.0288」形状一致
            # 这件事会自己浮出来——那正是"这张表在说什么"的入口。
            from . import profile as profile_mod
            try:
                body = _fmt_profile(profile_mod.profile(
                    _abs(t["file"]), t["sheet"], t.get("region")))
            except Exception as exc:
                if not many:
                    raise
                _fail_block(blocks, fails, pre, exc)
                continue
            blocks.append(_text(f"{pre}\n{body}" if pre else body))
            continue
        if (t.get("as") or "value") == "styles":
            # 样式/批注/合并/行高/数字格式概览。以前模型只能退回 openpyxl 只读脚本
            # 来问"哪些格有底色、哪列是百分比"——违反别两套混用，本可避免。
            from . import styles as styles_mod
            try:
                body = _fmt_styles(styles_mod.summary(
                    _abs(t["file"]), t["sheet"], t.get("region")))
            except Exception as exc:
                if not many:
                    raise
                _fail_block(blocks, fails, pre, exc)
                continue
            blocks.append(_text(f"{pre}\n{body}" if pre else body))
            continue
        # region 省略 = 整表。原来直接抛「缺少参数 region」，而"整表"是
        # 最常见的意图，白浪费一步。
        region = t.get("region")
        if not region:
            region = _content_region(_abs(t["file"]), t["sheet"])
        try:
            r = kit.read_region(_abs(t["file"]), t["sheet"], region,
                                t.get("as") or "value", max_rows=t.get("max_rows") or 500)
        except Exception as exc:
            # 单个目标失败就是整体失败——别降级成一段文字，让调用方看见 isError。
            # 只有批量才做隔离：6 张表有一张名字写错，剩下 5 张仍然要看。
            if not many:
                raise
            _fail_block(blocks, fails, pre, exc)
            continue
        out = {"sheet": t["sheet"], "region": region,
               "row_count": r.get("row_count"), "total_rows": r.get("total_rows"),
               "truncated": r.get("truncated"), "rows": r.get("rows")}
        # 截断信息必须留在返回里：只回 rows 的话，模型拿到 500 行会当成「表就这么多」
        if r.get("next_region"):
            out["next_region"] = r["next_region"]
        if r.get("hint"):
            out["hint"] = r["hint"]
        # 知道自己什么时候该被换掉：看到数组公式，原文在 xl_formulas 里。
        if (t.get("as") or "value") == "both":
            arr = sum(1 for row in (r.get("rows") or [])
                      for c in row if isinstance(c, dict) and c.get("t") == "array")
            if arr:
                extra = f"{arr} 格是数组公式（CSE），全部公式原文用 xl_formulas"
                out["hint"] = (out["hint"] + "；" + extra) if out.get("hint") else extra
        want_tsv = (t.get("fmt") or "json").lower() == "tsv"
        if want_tsv and (t.get("as") or "value") == "both":
            # fmt 是排版偏好，as 是语义——两者冲突时该让排版让步，不该否掉整次取数。
            # 原来这里直接抛错，实测两次（A2:D110、A2:D71）都是零个格子回来；而模型
            # 从「不能配」里学到的是"参数非法"，其实只是两栏装不下 {v,f,t} 而已。
            want_tsv = False
            note = ("你要了 fmt=tsv，但 as=both 的值+公式挤不进两栏，这次按 json 给；"
                    "要压体积就用 as=value 或 as=formula 配 tsv")
            out["hint"] = (out["hint"] + "；" + note) if out.get("hint") else note
        if want_tsv:
            # 每格 `{"v":..,"f":..,"t":..}` 在几百行时是纯浪费：同样内容 TSV 小一个量级。
            # 缺省仍是 json（结构稳定），要压体积时才显式要 tsv。
            # 第一行必须是列字母。以前只有值、没有列名，空格子又让肉眼看不出
            # 一列该对哪个值——模型真的会因此整条路放弃、回头写 Python 重新
            # dump（实测 6 次）。列字母每列 1 token，换的是这条路可信。
            from openpyxl.utils import get_column_letter, range_boundaries
            _c1, _r1, _c2, _ = range_boundaries(region)
            # 行号必须出来。只给列字母时，要取 C64 得自己数「第几行」——实测
            # 有人数错一行，把「其他应付款」读成下一行的「应付分保账款 0」，
            # 差点交付一笔 177 万的假差异。每行多 3~4 个字符，换的是不会错位。
            lines = ["# row\t" + "\t".join(get_column_letter(c)
                                          for c in range(_c1, _c2 + 1))]
            lines += [str(_r1 + i) + "\t"
                      + "\t".join("" if v is None else str(v) for v in row)
                      for i, row in enumerate(out["rows"])]
            body = "\n".join(lines)
            if out.get("truncated"):
                body += f"\n# 已截断：{out['row_count']}/{out['total_rows']} 行，下一页 {out.get('next_region')}"
        else:
            try:
                body = json.dumps(out, ensure_ascii=False, default=_json_default)
            except Exception as exc:
                # 序列化也要按 target 隔离：一个坏格不该带走整批。
                if not many:
                    raise
                _fail_block(blocks, fails, pre, exc, what="序列化失败")
                continue
        blocks.append(_text(f"{pre}\n{body}" if pre else body))
    return _partial_note(fails, len(items)) + blocks


def _fmt_find(r: dict) -> str:
    sc = r.get("scanned") or {}
    n = r.get("query_count") or 1
    # 有表只扫了一部分时，"命中 0 处"不能再说成"根本不存在"——
    # 在核对里"没找到"是一个结论，而这个结论此刻不成立。
    partly = bool(r.get("partial") or r.get("skipped") or r.get("stopped"))
    lines = [f"扫了 {sc.get('files')} 个文件 / {sc.get('sheets')} 张表 / "
             f"{sc.get('cells', 0):,} 格" + (f"，{n} 个查询" if n > 1 else "")]
    for item in r.get("results") or []:
        q = item.get("query")
        hits = item.get("hits") or []
        if not hits:
            if partly:
                lines.append(f"  {q} —— 已扫的部分里 0 处（有表没扫完，不能据此断定不存在）")
            else:
                lines.append(f"  {q} —— 命中 0 处：这个值在候选文件里根本不存在"
                             "（在核对里这是一个结论，不是失败）")
            continue
        lines.append(f"  {q} —— 命中 {item.get('hit_count')} 处"
                     + ("（已截断）" if item.get("truncated") else ""))
        for h in hits:
            lab = f"  ← {h['label']}" if h.get("label") else ""
            lines.append(f"    {h['file']} / {h['sheet']}!{h['cell']} = {h['value']}{lab}")
        if item.get("note"):
            lines.append(f"    （{item['note']}）")
    if r.get("stopped"):
        # 扫到一半停了必须说，否则半份结果看着像全份
        lines.append(f"⚠ {r['stopped']}")
    if r.get("note"):
        lines.append(f"（{r['note']}）")
    if r.get("skipped"):
        lines.append("未扫：" + "；".join(
            f"{x['file']}/{x['sheet']} {x['why']}" for x in r["skipped"][:3]))
    if r.get("partial"):
        # 扫了一部分的表：命中数在这几张上不是全表结论
        lines.append("只扫了一部分：" + "；".join(
            f"{x['file']}/{x['sheet']} {x['why']}" for x in r["partial"][:3]))
        lines.append(f"（{r.get('partial_note')}）")
    lines.append("命中只是候选，不等于对上；想知道「这张表在讲什么」，"
                 "用 xl_look / xl_read(as=\"headers\")，别从命中里推结构。")
    return "\n".join(lines)


def _find(args: dict) -> list[dict]:
    from . import find as find_mod
    files = args.get("files")
    if isinstance(files, str):
        files = [files]
    if not files:
        raise ValueError("files 不能为空：要扫哪几个文件")
    tol = args.get("tolerance")
    r = find_mod.find([_abs(f) for f in files], args.get("value"),
                      sheet=args.get("sheet"),
                      tolerance=0.005 if tol is None else float(tol),
                      max_hits=int(args.get("max_hits") or 20))
    return [_text(_fmt_find(r))]


def _sheets(args: dict) -> list[dict]:
    from . import sheets
    files = args.get("files")
    if isinstance(files, str):
        files = [files]                      # 模型偶尔把数组写成单个字符串
    return [_text(_fmt_sheets(sheets.survey([_abs(f) for f in files],
                                            top=args.get("top") or 5)))]


def _convert(args: dict) -> list[dict]:
    from . import convert
    files = args.get("files")
    if isinstance(files, str):
        files = [files]
    out_dir = _abs(args["out_dir"]) if args.get("out_dir") else None
    done = []
    for f in files:
        src = _abs(f)
        dst = (pathlib.Path(out_dir) / (pathlib.Path(src).stem + ".xlsx")) if out_dir else None
        done.append(convert.to_xlsx(src, dst, force=bool(args.get("force"))))
    lines = []
    for x in done:
        name = pathlib.Path(x["source"]).name
        if x.get("skipped"):
            lines.append(f"跳过 {name}：同名 .xlsx 已存在（要重转给 force=true）")
            continue
        lines.append(f"已转换 {name} → {pathlib.Path(x['output']).name}"
                     f"（{x.get('sheets')} 张表，{round((x.get('bytes') or 0) / 1024)} KB）")
        lines.append("  " + " / ".join(x.get("names") or [])
                     + (f" …还有 {x['more']} 张" if x.get("more") else ""))
    return [_text("\n".join(lines))]


def _rotate_backup(out: str, keep: int = 2) -> str | None:
    """覆盖已有文件之前先留一份：<名>.bak1.xlsx，旧的往后挪，留 keep 份。

    openpyxl 存一次会丢透视表、图表、外部链接，而 `_changes.json` 记的是值不是
    结构——写坏了靠它回不去。一次 copyfile 比丢一份底稿便宜。
    """
    p = pathlib.Path(out)
    if not p.exists() or not p.is_file():
        return None                        # 新建没有"原件"，不用备份
    stem, suffix = p.stem, p.suffix or ".xlsx"

    def bak(i: int) -> pathlib.Path:
        return p.with_name(f"{stem}.bak{i}{suffix}")

    try:
        import shutil
        if bak(keep).exists():
            bak(keep).unlink()
        for i in range(keep - 1, 0, -1):
            if bak(i).exists():
                os.replace(bak(i), bak(i + 1))
        shutil.copy2(p, bak(1))
        return str(bak(1))
    except OSError:
        # 备份失败不该挡住这次写入，但也不能假装备份过——返回 None 让结果里没有 backup
        return None


def _write(args: dict) -> list[dict]:
    from . import kit
    file = _abs(args["file"])
    create = bool(args.get("create"))
    if args.get("out"):
        out = _abs(args["out"])
    elif create:
        out = file                       # 新建时 file 就是产物，不再改后缀
    else:
        out = str(pathlib.Path(file).with_name(pathlib.Path(file).stem + "_edited.xlsx"))

    # 存成 .xlsm 会把 VBA 剥掉（我们没开 keep_vba），产物是"按钮还在、宏没了"的
    # 文件，要等谁点一下才发现。按**内容**判断而不是后缀：实测有 .xlsm 里根本没有
    # vbaProject.bin，那种照写不误。真带宏的，要么先 xl_convert 转成 .xlsx，
    # 要么用 Excel 改原文件。
    if pathlib.Path(out).suffix.lower() in (".xlsm", ".xltm") and kit.has_vba(file):
        raise ValueError(
            f"这份工作簿带宏（vbaProject.bin），openpyxl 存回去会把宏剥掉，"
            "产物是「按钮还在、宏没了」。两条路：先用 xl_convert 转成 .xlsx 再改，"
            "或者直接用 Excel 打开改。")

    if args.get("ops_file"):
        op_path = pathlib.Path(_abs(args["ops_file"]))
        spec = json.loads(op_path.read_text(encoding="utf-8"))
        for op in spec.get("ops") or []:
            vf = op.get("values_file")
            if vf and not pathlib.Path(vf).is_absolute():
                op["values_file"] = str((op_path.parent / vf).resolve())
    else:
        spec = {"ops": args.get("ops") or []}
        for op in spec["ops"]:
            if op.get("values_file"):
                op["values_file"] = _abs(op["values_file"])
    # widths 两种来源：ops_file 里的 spec.widths，或参数 widths。
    # 原来这里无条件赋值，等于把 ops_file 里的 widths 清空——调用方明明写了却
    # 没生效，而且不报错，只能靠"列没变宽"发现。参数没给就保留文件里的。
    if args.get("widths"):
        spec["widths"] = args["widths"]
    else:
        spec.setdefault("widths", [])

    book = kit.Book(file, create=create)
    # create=true 时默认带着一张 openpyxl 造的 "Sheet"，那不是人的意图。原来这里是
    # 把它的标题改成"第一个 op 的表名"——于是每张表都 add_sheet 那种最自然的写法
    # （新建工作簿就是加表）会撞上"已存在，不重复新建"，两次都失败，最后退回 openpyxl
    # 重建整本。现在改成：写操作碰到没有的表就地建，收尾时把没人用过的默认表删掉。
    default_sheet = book.wb.active if create else None
    born: set[str] = set()
    for op in spec.get("ops") or []:
        if not op.get("sheet"):
            raise ValueError(
                "这个 op 没有 sheet：" + json.dumps(op, ensure_ascii=False)[:120]
                + "。ops 里每一项都要指明写哪张表（add_sheet 也一样）")
        if op.get("cell") and op.get("formula") is not None:
            raise ValueError(
                "formula 不能配 cell：这样写会被忽略，什么都没写。"
                "单格公式请用 range（可只写这一格），如 "
                '{"sheet": "S", "range": "B6", "formula": "=SUM(B3:B5)"}；'
                '或把公式写进 value：{"sheet": "S", "cell": "B6", "value": "=SUM(B3:B5)"}。')
        name = op["sheet"]
        if create and "add_sheet" not in op and name not in book.wb.sheetnames:
            book.wb.create_sheet(name)
            born.add(name)
        if "add_sheet" in op:
            # 用 in 而不是 get()：{"add_sheet": {}} 是 falsy，会被静默跳过
            if name in born:
                pass                       # 这一批里前面已经按同名建过了
            else:
                opt = op.get("add_sheet") or {}
                book.add_sheet(name, index=opt.get("index"), after=opt.get("after"))
                born.add(name)
        elif op.get("delete"):
            d = op["delete"]
            book.delete_rows(op["sheet"], int(d["at"]), int(d.get("count", 1)))
        elif op.get("delete_col"):
            d = op["delete_col"]
            book.delete_cols(op["sheet"], d.get("at"), int(d.get("count", 1)))
        elif op.get("insert"):
            ins = op["insert"]
            book.insert_rows(op["sheet"], int(ins["at"]), int(ins.get("count", 1)),
                             template_row=ins.get("template_row"),
                             extend_totals=bool(ins.get("extend_totals", True)))
        elif op.get("range") or op.get("values_file"):
            # range 配 value 是模型最容易顺手写出的一种（单格 range + value=常量）。
            # 原来这里只认 values，没给 values 就整个 op 静默不执行——不报错、
            # 也没进改动记录，只有"这块怎么还是空的"能发现。
            vals = op["values"] if "values" in op else (
                op["value"] if "value" in op else None)
            # range 可省略：values_file 里有多少行、多少列，就写到哪。默认从 A1 起，
            # 单格 region（A1）同样按数据实际形状撑开——"从这里开始"和"只许这一格"
            # 是两件事，前者才是几乎每次都想要的。
            book.set_range(op["sheet"], op.get("range") or "A1", values=vals,
                           formula=op.get("formula"),
                           number_format=op.get("number_format"),
                           style_from=op.get("style_from"), source=op.get("source"),
                           values_file=op.get("values_file"), encoding=op.get("encoding"),
                           fill=op.get("fill"), wrap=op.get("wrap"),
                           row_height=op.get("row_height"),
                           allow_array_break=bool(op.get("allow_array_break")),
                           bold=op.get("bold"),
                           horizontal=op.get("horizontal"), vertical=op.get("vertical"),
                           font_color=op.get("font_color"), border=op.get("border"))
        elif op.get("cell") or "value" in op:
            # "没给 value"和"给了 value=null"是两件事：前者只想改格式/抄样式，
            # 后者是要清空。op.get("value") 把两者都取成 None，于是"调格式"
            # 顺手把数据抹了——而且不报错，只有事后看合计变零才发现。
            book.set(op["sheet"], op["cell"],
                     op["value"] if "value" in op else kit._KEEP,
                     number_format=op.get("number_format"),
                     style_from=op.get("style_from"), bold=op.get("bold"),
                     fill=op.get("fill"), wrap=op.get("wrap"),
                     source=op.get("source"),
                     horizontal=op.get("horizontal"), vertical=op.get("vertical"),
                     font_color=op.get("font_color"), border=op.get("border"),
                     row_height=op.get("row_height"))
        elif not op.get("merge"):
            # 既没有 cell/range，也没有 insert/delete/add_sheet/merge：
            # 这个 op 什么都不会做。以前它会静默跳过，成品里少一块也没人知道。
            raise ValueError("这个 op 什么也没做（没有 cell/range/insert/delete/"
                             "add_sheet/merge）：" + json.dumps(op, ensure_ascii=False)[:120])
        if op.get("merge"):
            # 合并放在写完值之后：先写后合，左上角那个值才留得下来。
            book.merge(op["sheet"], op["merge"])
            if op.get("row_height") is not None and not (
                    op.get("range") or op.get("values_file") or op.get("cell") or "value" in op):
                from openpyxl.utils import range_boundaries
                _, mr1, _, mr2 = range_boundaries(op["merge"])
                book.set_row_height(op["sheet"], mr1, mr2, op["row_height"])
        # row_height 写在 add_sheet / insert / delete / delete_col 这类没有行目标的 op 上时，
        # 以前是静默忽略：工具正常返回，打开却发现行高没落。一律报错，让它改写法。
        if op.get("row_height") is not None and not (
                op.get("range") or op.get("values_file") or op.get("cell")
                or "value" in op or op.get("merge")):
            raise ValueError(
                "row_height 没有落到任何行：它要配 range / cell / merge "
                "（例如 {\"sheet\": \"S\", \"range\": \"A5:T5\", \"row_height\": 24}）")
    for w in spec.get("widths") or []:
        book.set_width(w["sheet"], w["col"], w["width"])

    # 收尾：默认那张 "Sheet" 一整批都没人碰过，就是 openpyxl 的残渣，删掉。
    # 留一张空表在交付件里，打开的人还得先想"这是干嘛的"。
    if (default_sheet is not None and default_sheet.title in book.wb.sheetnames
            and len(book.wb.sheetnames) > 1
            and not any(op.get("sheet") == default_sheet.title
                        for op in spec.get("ops") or [])):
        book.wb.remove(default_sheet)
        book.wb.active = 0

    # out == file 允许原地写，但要走临时名再换名：openpyxl 是边写边吐，
    # 半路失败会把原文件留成半截。审计场景里多一次 rename 比丢一次底稿便宜。
    # 覆盖前再留一份 .bak：rename 只挡得住"写一半"，挡不住"写完了但写坏了"。
    backup = (_rotate_backup(out)
              if bool(args.get("changelog", True)) else None)
    same = pathlib.Path(out).resolve() == pathlib.Path(file).resolve()
    target = out + ".saving" if same else out
    # pivot_extend：把指向这些表的透视缓存数据源行范围一起撑开。默认不开——
    # 撑开会改变别人文件中透视表的快照，属于"看得见后果才好按"的开关。
    piv = ([op.get("sheet") for op in (spec.get("ops") or []) if op.get("sheet")]
           if args.get("pivot_extend") else None)
    saved = book.save(target, pivot_extend=piv,
                      changelog=bool(args.get("changelog", True)))
    if backup:
        saved["backup"] = backup
    if (pathlib.Path(out).suffix.lower() == ".xlsx"
            and pathlib.Path(file).suffix.lower() in (".xlsm", ".xltm")
            and kit.has_vba(file)):
        saved["note"] = ("源文件带宏（vbaProject.bin）：这份 .xlsx 是有意另存的，"
                         "不含宏。要连宏一起交付得用 Excel 改原文件。")
    if same:
        os.replace(target, out)
        side = pathlib.Path(target).with_name(pathlib.Path(target).stem + "_changes.json")
        saved = {**saved, "output": out}
        if side.exists():                 # changelog=false 时它压根没被写出来
            moved = pathlib.Path(out).with_name(pathlib.Path(out).stem + "_changes.json")
            os.replace(side, moved)
            saved["changelog"] = str(moved)
        else:
            # 原来这里无条件写了一个"看起来还在"的路径，而文件根本没生成——
            # 调用方照着路径去找只会扑空。没写就是 null。
            saved["changelog"] = None
    # 写完顺手重算：一个循环从「write → 改名 → recalc → check」四步压成两步。
    # 不开这个开关就是原来的行为（写完不算，公式只有文本没有值）。
    if args.get("recalc"):
        saved["recalc"] = kit.recalc(out)
    # 单格 range 被撑开的，把实际落点回给调用方：不然"写进去了吗、写到哪"还得再开一次文件看
    grew = [{"sheet": e["sheet"], "to": e["expanded"]}
            for e in book.log if e.get("expanded")]
    if grew:
        saved["range_expanded"] = grew
    # 删列不调整引用，但"哪几处公式会被这件事影响"必须回到调用方手里——
    # 只写进改动记录等于让它再开一次文件找。
    dc = [{"sheet": e["sheet"], "cell": e.get("cell"),
           "dropped": e.get("cells_dropped"), "samples": e.get("samples"),
           "formula_stale_count": e.get("formula_stale_count"),
           "formula_stale": (e.get("formula_stale") or [])[:10]}
          for e in book.log if e.get("kind") == "delete_col"]
    if dc:
        saved["delete_col"] = dc
    # 结构 op 有三类后果：做了不报错，不做就错——
    #   跨表引用没跟着动 / 引用整段落在被删行里 / 数组公式跨多格没克隆。
    # 它们以前只写进 _changes.json，而模型不读侧文件，等于警告发给了一个不会去看
    # 的地方（插行/删行的描述里明写着"会在 cross_sheet_stale 里点名"）。
    xs, ur, au = [], [], []
    for e in book.log:
        if e.get("kind") not in ("insert_rows", "delete_rows"):
            continue
        bad = e.get("cross_sheet_stale") or []
        if bad:
            xs.append({"sheet": e["sheet"], "cell": e.get("cell"),
                       "unsafe": e.get("cross_sheet_stale_total", len(bad)),
                       "safe": e.get("cross_sheet_safe_total", 0),
                       "samples": bad[:10]})
        for u in e.get("unresolvable") or []:
            ur.append({"sheet": e["sheet"], **u})
        for p in e.get("arrays_uncloneable") or []:
            au.append({"sheet": e["sheet"], "pair": p})
    if xs:
        saved["cross_sheet_stale"] = xs
    if ur:
        saved["unresolvable"] = ur
    if au:
        saved["arrays_uncloneable"] = au
    return [_text(json.dumps(saved, ensure_ascii=False, indent=1))]


def _check(args: dict) -> list[dict]:
    from . import kit
    expect = args.get("expect")
    if expect:
        # equals_sum_of 里的来源文件也按同一个根解析
        for e in expect:
            src = e.get("equals_sum_of")
            if src and src.get("file"):
                src["file"] = _abs(src["file"])
    return [_text(_fmt_check(kit.check(_abs(args["file"]), expect,
                                      sheet=args.get("sheet"), region=args.get("region"))))]


def _sql(args: dict) -> list[dict]:
    from . import sqlq
    items = _each(args)
    many = len(items) > 1
    blocks: list[dict] = []
    fails: list[str] = []
    for i, t in enumerate(items, 1):
        pre = _label(i, many, t)
        if not t.get("query"):
            # query 可以放在顶层（同一句 SQL 跑多本表），也可以逐项给
            raise ValueError(f"第 {i} 个目标没有 query：顶层给一句，或每项各自带")
        try:
            r = sqlq.query(_abs(t["file"]), t["sheet"], t["query"],
                           header_row=t.get("header_row"), region=t.get("region"),
                           limit=t.get("limit") or 200)
        except Exception as exc:
            # 单个目标失败就是整体失败——别降级成一段文字，让调用方看见 isError。
            # 只有批量才做隔离：6 张表有一张名字写错，剩下 5 张仍然要看。
            if not many:
                raise
            _fail_block(blocks, fails, pre, exc)
            continue
        body = _fmt_sql(r)
        blocks.append(_text(f"{pre}\n{body}" if pre else body))
    return _partial_note(fails, len(items)) + blocks


def _align(args: dict) -> list[dict]:
    from . import align as align_mod
    files = args.get("files")
    sheets_ = args.get("sheets")
    if isinstance(files, str):
        files = [files]
    if isinstance(sheets_, str):
        sheets_ = [sheets_]
    if len(files) != len(sheets_):
        raise ValueError("files 与 sheets 要一一对应（各给 N 个）")
    n = len(files)

    def spread(vals, default):
        # 只给一个的情形，schema 说数组、人（和模型）都会写成标量：
        #   "header_row": 4     而不是   "header_row": [4]
        # 这里容错一次，比让调用方记两套形状便宜。
        if vals is None:
            v = [default]
        elif isinstance(vals, (list, tuple)):
            v = list(vals) or [default]
        else:
            v = [vals]
        if len(v) == 1:
            return v * n
        if len(v) != n:
            raise ValueError(f"header_rows / header_row 要么只给一个，要么与 files 数量一致（{n} 个）")
        return v

    hrow = spread(args.get("header_row"), 1)
    hrows = spread(args.get("header_rows"), 1)
    cs = [align_mod.read_container(_abs(f), s, a, b, args.get("max_cols") or 200)
          for f, s, a, b in zip(files, sheets_, hrow, hrows)]
    return [_text(_fmt_align(align_mod.align(cs, into=args.get("into"),
                                             with_paths=bool(args.get("paths")))))]


def _fmt_pattern(r: dict) -> str:
    """公式模式体检的报告。

    只给证据，不下结论：多数派是**这一列自己的写法**，不是业务口径。
    "这一格和邻居不一样"和"这一格算错了"是两件事，后者要人看。
    """
    sc = r["scanned"]
    head = (f"公式模式体检 {r['sheet']}!{r['region']}：{sc['formulas']} 个公式格 / "
            f"{sc['columns']} 列")
    if not sc["formulas"]:
        return head + "\n这个区域里没有公式格（区域要选到有公式的那几列）。"
    noted = [c for c in r["columns"] if c.get("pattern")]
    notes = []
    if sc["array_skipped"]:
        notes.append(f"{sc['array_skipped']} 格数组公式没参与比较（一格管一片）")
    if sc["no_majority"]:
        notes.append(f"{len(sc['no_majority'])} 列没有多数派（写法本来就不统一）："
                     + "、".join(sc["no_majority"][:8]))
    lines = [head, f"{len(noted)} 列有一致写法" + ("；" + "；".join(notes) if notes else "")]
    if not r["anomalies"]:
        lines.append("没有发现偏离同列多数派的格子。")
        return "\n".join(lines)
    lines.append(f"⚠ {r['anomalies_total']} 处偏离同列多数派：")
    for a in r["anomalies"]:
        lines.append(f"  {a['cell']:<7}{a['formula']:<26}同列 {round(a['confidence'] * 100)}% 像 "
                     f"{a['like']} {a['like_formula']}")
    if r["truncated"]:
        lines.append(f"（还有 {r['anomalies_total'] - len(r['anomalies'])} 处没列出）")
    lines.append("多数派只是这一列自己的写法，不是业务口径：它说明不了哪边对——"
                 "值算出来还是个数字，Excel 也不会报错，所以这类损坏才要专门比一遍。")
    return "\n".join(lines)


def _formulas(args: dict) -> list[dict]:
    from . import kit
    items = _each(args)
    many = len(items) > 1
    blocks: list[dict] = []
    fails: list[str] = []
    for i, t in enumerate(items, 1):
        pre = _label(i, many, t)
        try:
            region = t.get("region") or _content_region(_abs(t["file"]), t["sheet"])
            if (t.get("mode") or "list") == "pattern":
                from . import formulacheck
                rep = formulacheck.check(
                    kit.Book(_abs(t["file"])), t["sheet"], region)
            else:
                rep = None
                m = kit.Book(_abs(t["file"])).formula_map(t["sheet"], region)
        except Exception as exc:
            # 单个目标失败就是整体失败——别降级成一段文字，让调用方看见 isError。
            # 只有批量才做隔离：6 张表有一张名字写错，剩下 5 张仍然要看。
            if not many:
                raise
            _fail_block(blocks, fails, pre, exc)
            continue
        if rep is not None:
            body = _fmt_pattern(rep)
            blocks.append(_text(f"{pre}\n{body}" if pre else body))
            continue
        out = {"sheet": t["sheet"], "region": region, "cells": m}
        if not m:
            # 空数组有两种含义，而它们要做的事完全不同：区域给错了，还是这一块
            # 本来就是常量？原来两者都是 `cells: []`，只能靠再读一次才知道。
            n = kit.count_nonempty(_abs(t["file"]), t["sheet"], region)
            out["non_empty"] = n
            out["note"] = ("区域里有 %d 个非空格，但没有一条公式——这里的数是常量" % n
                           if n else "区域整块是空的：区域或工作表可能给错了")
        body = json.dumps(out, ensure_ascii=False, default=_json_default)
        blocks.append(_text(f"{pre}\n{body}" if pre else body))
    return _partial_note(fails, len(items)) + blocks


def _recalc(args: dict) -> list[dict]:
    from . import kit
    items = _each(args)
    many = len(items) > 1
    blocks: list[dict] = []
    fails: list[str] = []
    for i, t in enumerate(items, 1):
        pre = _label(i, many, t)
        try:
            src = _abs(t["file"])
            if t.get("out"):
                # 重算会**原地**写回缓存值。核对场景里原件一个字节都不该动，
                # 所以先复制到副本再算——这一步原来要靠调用方 Copy-Item。
                import shutil
                dst = _abs(t["out"])
                pathlib.Path(dst).parent.mkdir(parents=True, exist_ok=True)
                shutil.copyfile(src, dst)
                src = dst
            r = kit.recalc(src)
            if t.get("out"):
                r["recalculated_copy"] = src
            if (r.get("secs") or 0) > 30:
                # 慢不是因为数据量大：82KB 的文件比 3.8MB 的慢 12 倍，只可能是
                # 易失函数（INDIRECT/OFFSET/TODAY/NOW）、循环引用或外部链接。
                r["note"] = (f"重算用了 {r['secs']:.0f}s。这通常不是数据量，而是模板里的"
                             "易失函数（INDIRECT/OFFSET/TODAY/NOW）、循环引用或外部链接；"
                             "同一本书第二次会快些（Excel 常驻）")
        except Exception as exc:
            # 单个目标失败就是整体失败——别降级成一段文字，让调用方看见 isError。
            # 只有批量才做隔离：6 张表有一张名字写错，剩下 5 张仍然要看。
            if not many:
                raise
            _fail_block(blocks, fails, pre, exc)
            continue
        body = json.dumps(r, ensure_ascii=False)
        blocks.append(_text(f"{pre}\n{body}" if pre else body))
    return _partial_note(fails, len(items)) + blocks


# ------------------------------------------------------------------ 规格

FILES = {"type": "array", "items": {"type": "string"},
         "description": "一个或多个 xlsx 绝对路径；一批一次盘点完"}

# 四个读取类工具共用：一次给多个目标，替掉 N 次往返。
# 结构上就是"单目标调用的数组"，不给平行数组（files[]+sheets[]）——
# 那种形状少写一个就整体错位，而且没法给不同目标不同的 region。
TARGETS = {
    "type": "array",
    "description": "批量：每项 {file, sheet, region?} 或覆盖任意顶层参数，按序编号返回，"
                   "某项失败不影响其余。给了它就不用再给 file/sheet",
    "items": {"type": "object"},
}

TOOLS: list[dict] = [
    {
        "name": "xl_sheets",
        "description": "盘点工作簿：有哪些工作表、各多少行多少列、哪些隐藏（含 veryHidden 旧稿）。"
                       "只给物理事实，**不猜哪张是明细表**——那要你结合名字、by_rows、再用 xl_look 看图定。"
                       "30 张表约 0.4 秒。每次取数/搬运都从这一步开始，别现场写脚本列工作表。",
        "inputSchema": {"type": "object", "properties": {
            "files": FILES,
            "top": {"type": "integer", "description": "by_rows 列出前几张，默认 5"}},
            "required": ["files"], "additionalProperties": False},
        "run": _sheets,
    },
    {
        "name": "xl_look",
        "description": "看 Excel：渲染成带行列标尺的图片，结构（表头在哪、哪块合并、"
                       "哪行小计、哪些是公式）由你看着图判断，工具不做识别。"
                       "默认按 region 看一段并按像素预算分页（page 翻上下、page_col 翻左右，"
                       "**宽表必须翻列**否则列被压扁、坐标失效）；"
                       "whole=true 改成把前 rows 行压成一张缩略图，用来定整体结构。"
                       "targets 可一次看多张表——6 本底稿各看一眼只要一次调用。"
                       "overlay=formula 把公式格涂淡黄（图本身看不见公式）。",
        "inputSchema": {"type": "object", "properties": {
            "file": {"type": "string", "description": "xlsx 绝对路径"},
            "sheet": {"type": "string"},
            "targets": TARGETS,
            "whole": {"type": "boolean", "description": "缩略模式：把前 rows 行压成一张图看整体"},
            "rows": {"type": "integer", "description": "whole 模式画前多少行，默认 60"},
            "region": {"type": "string", "description": "A1 区域，如 A1:F40；省略取整表 used range"},
            "page": {"type": "integer", "description": "纵向第几页，默认 1"},
            "page_col": {"type": "integer", "description": "横向第几页，默认 1"},
            "max_px": {"type": "integer", "description": "单页高度预算，默认 1400（约 50 行）"},
            "max_col_px": {"type": "integer", "description": "单页宽度预算，默认 1500，超出横向分页"},
            "overlay": {"type": "string", "enum": ["formula"]},
            "scale": {"type": "number", "description": "放大倍数，默认 1；返回坐标已按倍数换算"},
            "coords": {"type": "boolean",
                       "description": "是否回「像素/坐标对照」那两行。默认 true；"
                                      "一页上百行时它会有上百个数字，只看结构就给 false"},
            "engine": {"type": "string", "enum": ["fast", "com"]}},
            "required": [], "additionalProperties": False},
        "run": _look,
    },
    {
        "name": "xl_read",
        "description": "读值或公式原文（精确通道）：看图负责拓扑，数字在这里才算数。"
                       "as=profile 换成读列的形态（非空率/不同值个数/全同/量级），判断列义时先用它。"
                       "as=styles 看样式概览（填色/加粗/字体色/批注/合并/行高/列宽/数字格式）——"
                       "批量知道哪些格有底色、哪些格有批注，不用退回 openpyxl 脚本。"
                       "一次最多 max_rows 行（默认 500），超了截断并给 next_region；要合计/分组用 xl_sql，别用它搬全表。"
                       "targets 可一次读多块。",
        "inputSchema": {"type": "object", "properties": {
            "file": {"type": "string"},
            "sheet": {"type": "string"},
            "targets": TARGETS,
            "region": {"type": "string", "description": "A1 区域，如 A2:E5"},
            "as": {"type": "string", "enum": ["value", "formula", "both", "profile", "headers", "styles"],
                   "description": "value=值，formula=公式原文，both=两者，"
                                  "profile=不读值、只读每列的形态（非空率/几个不同值/全同/量级）——"
                                  "判断「这列装的是什么」时先用它，比逐格读省一个量级；"
                                  "headers=只摊列（列号+多层表头路径+类型+空率+2 个样本），"
                                  "宽底稿两三层表头时用它，别自己写 dump 脚本；"
                                  "styles=样式/批注/合并/行高/列宽/数字格式概览（按属性压缩成范围）"},
            "header_rows": {"type": "integer",
                            "description": "as=headers 时表头占几行；省略或给 0 = 自动探测"
                                           "（标题行/单位行/分组行一起算进去）。"
                                           "给错了会提示。注意：数据首行金额为空时"
                                           "（新设主体/本期已结清）那一行会被算进表头，"
                                           "这种情况请显式给行数"},
            "max_rows": {"type": "integer", "description": "最多返回多少行，默认 500"},
            "fmt": {"type": "string", "enum": ["json", "tsv"],
                    "description": "tsv 只返回值、制表符分隔，几百行时比 json 小一个量级。"
                                   "配 as=both 时自动退回 json（两栏装不下值+公式），hint 里说明"}},
            "required": [], "additionalProperties": False},
        "run": _read,
    },
    {
        "name": "xl_sql",
        "description": "把一段表格读进内存 SQL 库，一条 SELECT 扫全表——汇总、去重、查不匹配都不用写循环。"
                       "表名 t，列名是表头那行的文字（中文可直接用，含空格的加双引号），额外一列 _row=真实行号。"
                       "列名不是 Excel 列字母：不能写 COUNT(A)/SELECT B；按列字母锁定时写 \"_col_A\"。"
                       "多块表头同名列会重（\"1年以内\" 出现两次），重名自动变 xxx_2；"
                       "要锁死到某一列就写 \"_col_AR\"（列字母），不看表头文字。只允许 SELECT/WITH。"
                       "每次只把当前 sheet 建成表 t；targets 多张表是逐张执行，不能 FROM 另一张 sheet 名。"
                       "答案不在已知位置时用它；位置已知用 xl_read。5 万行约 3.5 秒只回几十行，而 xl_read 读全表是 60 万 token。"
                       "读的是缓存值，公式没算过就是 NULL（SUM 会静默少算），先 xl_recalc。"
                       "小表走内存快路径；单张 sheet XML 解压后超过512MB时自动切流式回退："
                       "首次按行读并建磁盘缓存较慢，随后复用。region 只限定查询范围，不会把超限表变回快路径；"
                       "不需要也没有 engine 参数，COM 只是 xl_look 的回退。",
        "inputSchema": {"type": "object", "properties": {
            "file": {"type": "string"},
            "sheet": {"type": "string"},
            "targets": TARGETS,
            "query": {"type": "string",
                      "description": "SELECT 语句，表名只用 t。列名是表头原文；Excel 列字母不是 SQL 列名，"
                                     "要按列定位写 \"_col_A\"。放顶层则所有目标各自执行这一句；逐项给可各查各的，"
                                     "都不能在一条 SQL 里 join 多张 sheet"},
            "header_row": {"type": "integer", "description": "表头在第几行；省略取 region 起始行"},
            "region": {"type": "string", "description": "限定范围，如 A4:F113；省略整表。"
                                                        "它只限定查询范围；整表 XML 解压后 >512MB 时仍自动走流式回退，"
                                                        "不会改回快速路径"},
            "limit": {"type": "integer", "description": "最多返回多少行，默认 200"}},
            "required": [], "additionalProperties": False},
        "run": _sql,
    },
    {
        "name": "xl_write",
        "description": "按 ops 改表（file 不存在可 create=true 新建），另存并留改动记录。"
                       "分工：清洗/匹配/搬运先在脚本里算干净再灌 values——别写 TRIM/VLOOKUP 套娃公式；"
                       "几百行以上用 values_file 传 CSV/TSV/JSON。"
                       "合计/勾稽位用 formula 保活公式（相对引用逐格平移，只写左上角那条）。"
                       "插行/删行/加表用 insert/delete/add_sheet：合计区间会跟着撑开/收回，"
                       "拿 openpyxl 自己做就等于放弃这个，而它不报错。"
                       "跨表引用不动，会在 cross_sheet_stale 里点名。",
        "inputSchema": {"type": "object", "properties": {
            "file": {"type": "string",
                     "description": "源 xlsx（不改原件）。要保留复杂版式（合并/多级表头/字体/列宽）"
                                    "就别从零堆样式：拿模板当 file、成品当 out，只写值——"
                                    "版式跟着模板走，比一件件重建稳"},
            "out": {"type": "string", "description": "输出路径；省略则 <原名>_edited.xlsx。"
                                                       "允许等于 file（原地写，走临时名再换名）"},
            "create": {"type": "boolean",
                       "description": "file 不存在时新建。新建后 ops 里每项写哪张就建哪张，"
                                      "不需要先 add_sheet（要指定顺序才用）"},
            "changelog": {"type": "boolean",
                          "description": "是否写 _改动记录 表和 _changes.json，默认 true；"
                                         "对外交付给 false。覆盖已有文件时还会先留 "
                                         "<名>.bak1.xlsx（留 2 份），false 就不留"},
            "recalc": {"type": "boolean",
                       "description": "写完顺手用真 Excel 重算并落缓存值，省掉「write→改名→recalc」两跳"},
            "pivot_extend": {"type": "boolean",
                             "description": "把指向这些表的透视缓存数据源行范围撑到新 used range 并置为打开时刷新；"
                                            "否则透视表仍显示旧快照且不报错。只撑行不碰列"},
            "ops_file": {"type": "string",
                         "description": "把 {\"ops\":[...],\"widths\":[...]} 放 JSON 文件里传路径。"
                                        "几百行载荷走不了 ops，给了它就不看 ops"},
            "ops": {"type": "array", "description":
                    "把同一工作簿的多笔修改放在一次 ops 里，只加载和保存一次。"
                    "每项按目标选写法：cell+value（公式用 value='=SUM(...)'）；"
                    "range+values/values_file/formula（range 可省略时仅配 values/values_file，默认 A1 起按数据撑开）",
                    "items": {
                "type": "object",
                "properties": {
                    "sheet": {"type": "string"},
                    "cell": {"type": "string", "description":
                             "单个格子，如 B3；配 value（公式用 value='=SUM(...)'）；不要配 formula/values"},
                    "range": {"type": "string", "description":
                              "一整块，如 F5:F113。配 values/values_file 时可以省略（默认 A1）；"
                              "只给单格（A1）时按数据的实际行列自动撑开，多格区域仍严格校验"},
                    "insert": {"type": "object", "description":
                               "插行，上方紧贴的合计区间自动撑开。at=在这行之前插；count=几行；"
                               "template_row=从哪行继承样式与公式（须小于 at）",
                               "properties": {
                                   "at": {"type": "integer", "description": "在这一行之前插入"},
                                   "count": {"type": "integer", "description": "插几行，默认 1"},
                                   "template_row": {"type": "integer", "description": "从哪行继承格式/公式（须小于 at）"},
                                   "extend_totals": {"type": "boolean", "description": "紧贴插入点上方的区间是否撑开，默认 true"}},
                               "required": ["at"], "additionalProperties": False},
                    "add_sheet": {"type": "object", "description":
                                  "新增工作表，名字用 sheet；已存在会报错。同一批 ops 里接着写它。"
                                  "要指定位置就给 {\"after\": \"明细\"} 或 {\"index\": 2}"
                                  "（index 是第几张，1=最前），不给就追加在最后",
                                  "properties": {
                                      "after": {"type": "string",
                                                "description": "插到这张表后面（按表名更稳）"},
                                      "index": {"type": "integer",
                                                "description": "插到第几张，1-based；与 after 二选一"}},
                                  "additionalProperties": False},
                    "delete": {"type": "object", "description":
                               "删行，引用区间自动收回。at=从这行开始；count=几行。"
                               "整段落在被删行里的引用不动，会在 unresolvable 里点名",
                               "properties": {
                                   "at": {"type": "integer", "description": "从这一行开始删"},
                                   "count": {"type": "integer", "description": "删几行，默认 1"}},
                               "required": ["at"], "additionalProperties": False},
                    "delete_col": {"type": "object", "description":
                                   "删列（版面清理用）。at=列字母或列号，如 K 或 11；count=几列。"
                                   "值/合并区间/列宽跟着左移；引用它的公式**不调整**，"
                                   "在 formula_stale 里点名。删掉的内容会报出来",
                                   "properties": {
                                       "at": {"type": "string", "description": "列字母，如 K（也收数字 11）"},
                                       "count": {"type": "integer", "description": "删几列，默认 1"}},
                                   "required": ["at"], "additionalProperties": False},
                    "value": {"description": "cell 的值；以 = 开头即公式"},
                    "formula": {"type": "string", "description":
                                "模板公式，只配 range（可只写单格如 B6），写满 range，只写左上角那条；"
                                "配 cell 会报错，单格请用 value='=SUM(...)'"},
                    "values": {"description": "单值铺满 / 一行铺满 / 二维矩阵"},
                    "values_file": {"type": "string", "description": ".csv/.tsv/.json 路径，与 values/formula 三选一"},
                    "encoding": {"type": "string", "description": "values_file 编码，默认 utf-8-sig；老系统给 gbk"},
                    "number_format": {"type": "string", "description": "如 #,##0.00"},
                    "fill": {"type": "string", "description": "底色，十六进制如 FFFF00（清示例行黄底靠它）"},
                    "bold": {"type": "boolean", "description": "加粗（交付表的表头行）"},
                    "font_color": {"type": "string", "description": "字体颜色，十六进制如 C00000"},
                    "horizontal": {"type": "string", "enum": ["left", "center", "right", "justify", "centerContinuous", "distributed"],
                                    "description": "水平对齐"},
                    "vertical": {"type": "string", "enum": ["top", "center", "bottom", "justify", "distributed"],
                                  "description": "垂直对齐；多行说明/高行用 center 更易读"},
                    "border": {"description": "边框：\"thin\"/\"medium\"/\"thick\"/\"double\"/\"dashed\"/\"dotted\" 等作用于四边，"
                                               "\"none\" 清除；或 {\"style\":\"thin\",\"sides\":[\"bottom\"],\"color\":\"999999\"} 只画某几边"},
                    "merge": {"type": "string",
                              "description": "合并这块，如 A1:M1。只有左上角的值留得下来——"
                                             "区域内其它格有值会直接报错，不静默丢弃"},
                    "wrap": {"type": "boolean", "description": "自动换行（说明表的长文本要用）"},
                    "row_height": {"type": "number", "description": "行高，作用于本次 op 覆盖的行（range / cell / merge 都生效；写不进去会报错，不再静默忽略）"},
                    "style_from": {"type": "string", "description": "复制样式来源格，如 A2"},
                    "allow_array_break": {"type": "boolean",
                                          "description": "默认 false：range 里有跨格数组公式就报错"
                                                         "（会拆散，聚合型算错且不报错）。确认要拆才给 true"},
                    "source": {"type": "string", "description": "这批数据从哪来，如 科目余额表!B4:G8；搬运数据一定要给"},
                },
                "required": ["sheet"], "additionalProperties": False}},
            "widths": {"type": "array", "description": "列宽；金额列放不下会显示 ######，图上很显眼",
                       "items": {"type": "object", "properties": {
                           "sheet": {"type": "string"}, "col": {"type": "string"},
                           "width": {"type": "number"}},
                           "required": ["sheet", "col", "width"], "additionalProperties": False}},
        }, "required": ["file"], "additionalProperties": False},
        "run": _write,
    },
    {
        "name": "xl_recalc",
        "description": "用真 Excel 全量重算并把计算值落盘（原地）。openpyxl 不算数，这一步才让公式有结果。"
                       "首次调用会在后台拉起一个常驻 Excel（约 5 秒），之后每次 0.1 秒级。",
        "inputSchema": {"type": "object", "properties": {
            "file": {"type": "string", "description": "xlsx（不给 out 时会被原地更新）"},
            "targets": TARGETS,
            "out": {"type": "string",
                    "description": "重算到副本：先复制到这里再算，原件不动。核对/取证时用它"}},
            "required": [], "additionalProperties": False},
        "run": _recalc,
    },
    {
        "name": "xl_check",
        "description": "回读重算后的缓存值：逐条断言 + 扫 #N/A/#REF! 等错误令牌。"
                       "期望值两种给法：equals 直接给数；equals_sum_of 指向另一个文件的一块区域，"
                       "断言「这里等于那里之和」——跨文件搬运的验收就靠它，必须由工具比，"
                       "不能靠你自己读两个数再心算。"
                       "**要断言「这一格是不是我要的那一行」，再加一条指着同行标签格的 equals**"
                       "（如 {cell:\"B64\", equals:\"预收款项\"}）——取数错一行不会报错，"
                       "它会安静地给你隔壁行的数。"
                       "给了 sheet + region 时顺带算「哪些数字格列宽装不下、图上会变成 ###」"
                       "（纯物理判断，数值本身是对的）。字形、对齐、合并这类还是得 xl_look。",
        "inputSchema": {"type": "object", "properties": {
            "file": {"type": "string"},
            "expect": {"type": "array", "items": {
                "type": "object",
                "properties": {
                    "sheet": {"type": "string"},
                    "cell": {"type": "string"},
                    "equals": {},
                    "equals_sum_of": {"type": "object", "description": "期望值 = 另一文件某块区域数字之和",
                                      "properties": {"file": {"type": "string"}, "sheet": {"type": "string"},
                                                     "region": {"type": "string"}},
                                      "required": ["file", "sheet", "region"],
                                      "additionalProperties": False}},
                "required": ["cell"], "additionalProperties": False}},
            "sheet": {"type": "string", "description": "扫错误令牌用哪张表"},
            "region": {"type": "string", "description": "扫错误令牌的区域"}},
            "required": ["file"], "additionalProperties": False},
        "run": _check,
    },
    {
        "name": "xl_convert",
        "description": "另存为 .xlsx。两种时候用：① .xls / .xlsb 老格式——整条读取链路只认"
                       "OOXML，直接读会报「读不出 OOXML 包」；② .xlsm / .xltm 宏工作簿——"
                       "读得了但改不得（openpyxl 存一次就把 VBA 剥了），要改就先转成 .xlsx。"
                       "**普通 xlsx 不要调**。走本机表格引擎（与 xl_recalc 同一后端），"
                       "一本 2~5 秒；同名 .xlsx 已存在会跳过并返回 skipped，要重转给 force=true。"
                       "**有损**：宏不跟过去；部分自定义格式不保证保留——只当取值和看结构用。"
                       "转完返回表名清单，接着用 xl_sheets 或 xl_look。",
        "inputSchema": {"type": "object", "properties": {
            "files": {"type": "array", "items": {"type": "string"},
                      "description": ".xls/.xlsb/.xlsm 路径，可多本"},
            "out_dir": {"type": "string", "description": "输出目录；省略落在源文件旁边"},
            "force": {"type": "boolean", "description": "同名 .xlsx 已存在是否重转"}},
            "required": ["files"], "additionalProperties": False},
        "run": _convert,
    },
    {
        "name": "xl_formulas",
        "description": "列出区域内公式格（地址 → 公式原文）。给 mode=pattern 换成体检：按列投票，"
                       "挑出和同列多数派写法不一样的格子——整列 =B4-C4 里被拖成 =B4-C3 的那种，"
                       "值照样是个数字、Excel 不报错、人也看不出来。只想确认某列是不是活公式、"
                       "援引范围有没有被插行改坏，用默认的 list 就够，比 xl_read 的 both 模式省。",
        "inputSchema": {"type": "object", "properties": {
            "file": {"type": "string"}, "sheet": {"type": "string"},
            "targets": TARGETS,
            "region": {"type": "string",
                       "description": "省略 = 按真实内容量取整表（体检时最常用，别手写了）"},
            "mode": {"type": "string", "enum": ["list", "pattern"],
                     "description": "list=列公式原文（默认）；pattern=公式模式体检"}},
            "required": [], "additionalProperties": False},
        "run": _formulas,
    },
]

if "xl_align" in EXTRA_TOOLS:
    TOOLS.insert(1, {
        "name": "xl_align",
        "description": "多容器对齐诊断：把每张表的多层表头还原成「列路径」（分组/子列名），"
                       "再两两比对，并算目标表每一列在别处能不能对上。只读表头，不改任何文件。"
                       "**列的身份是路径不是名字**：真实底稿里「1年以内」常出现两次，分属"
                       "「期初审定金额账龄」和「期末审定金额账龄」，只按名字匹配必然混口径——"
                       "这个工具就是专门查这类同名异义。"
                       "N 张表时它把「逐个打开猜结构」压成一次调用，省的是步数不是算力。"
                       "它只给证据：判同义、决定怎么合并，仍由你自己看输出做。",
        "inputSchema": {"type": "object", "properties": {
            "files": {"type": "array", "items": {"type": "string"}, "description": "N 个文件"},
            "sheets": {"type": "array", "items": {"type": "string"}, "description": "N 个工作表名，与 files 一一对应"},
            "header_row": {"type": "array", "items": {"type": "integer"},
                           "description": "表头起始行（底稿常是第 4 行）；给一个则应用到全部，默认 1"},
            "header_rows": {"type": "array", "items": {"type": "integer"},
                            "description": "表头占几行；给一个则应用到全部，默认 1"},
            "into": {"type": "integer", "description": "以第 N 个容器（从 1 数）为目标，算它每列能不能在别处对上"},
            "paths": {"type": "boolean", "description": "附上每个容器的全量列路径"},
            "max_cols": {"type": "integer", "description": "最多看多少列，默认 200"}},
            "required": ["files", "sheets"], "additionalProperties": False},
        "run": _align,
    })

TOOLS.append({
    "name": "xl_find",
    "description": "跨文件/跨表找「这个值（或这段字）在不在这、落在哪」——**探针，"
                   "不是主力**：它只回答「有、在这几个格子」，不回答「这张表在讲什么」，"
                   "结构和口径仍要 xl_look / xl_read(as=\"headers\")。"
                   "value 给数组就是批量（≤50 个），一次扫描查完——逐个查要把整表重解析 N 遍。"
                   "每处回 `表!格` + 同行左侧标签；数值按容差比（默认 ±0.005），文本按子串包含。"
                   "**只列候选，不下结论**：拿答案当搜索键去扫表是核对里最容易自证的动作，"
                   "命中几处、各自在哪本身就是证据。",
    "inputSchema": {"type": "object", "properties": {
        "files": FILES,
        "value": {"description": "要找的值：JSON 数字按容差比；字符串一律按子串包含（纯数字串也是文本，"
                                   "要按数值查请直接传数字）；给数组就是批量查找（最多 50 个）"},
        "sheet": {"type": "string", "description": "只在这个表名的表里找（跨文件同名表也适用）"},
        "tolerance": {"type": "number", "description": "数值容差，默认 0.005（半分）"},
        "max_hits": {"type": "integer", "description": "每个值最多回多少处，默认 20；更多命中会标已截断"},
    }, "required": ["files", "value"], "additionalProperties": False},
    "run": _find,
})

# 裁掉不在 EXTRA_TOOLS 里的那两个，工具顺序保持稳定（客户端会按顺序展示）
_DROP = {"xl_align", "xl_formulas"} - EXTRA_TOOLS
if _DROP:
    TOOLS = [t for t in TOOLS if t["name"] not in _DROP]


# ------------------------------------------------------------------ 调度

# 对外的规格：不含 run（那是 Python 内部的事），顺序固定——
# 客户端按顺序展示工具，模型也按顺序读。
SPECS: list[dict] = [{k: t[k] for k in ("name", "description", "inputSchema")} for t in TOOLS]

# ---------------------------------------------------------- 按需加载器（DSH 前端）

LOADER_NAME = "xl_load"

# 门面：先讲清"这是什么、什么时候用"，再给加载协议。DSH 插件的常驻入口读这里。
# MCP 这一版直接列出 11 个工具（WorkBuddy 的入口由 excel-use skill 承担），不再用加载器。
LOADER_ROLE = (
    "Excel Use｜Excel 工作簿的 AI 工具包：读懂真实 .xlsx 表格并精确取数、汇总、修改、重算和校验。"
    "面对多工作表、合并单元格、多层表头、隐藏行列、公式、样式与批注，"
    "布局画成带坐标的图由你判断，值按坐标精确读取，不替你猜；"
    "写入保留活公式与合计区间，重算交给真 Excel，最后回读断言校验。"
    "\n用法：用户要查看、分析、编辑、核对或重算 Excel 文件时，这就是专用工具，"
    "先调用本工具（无参数）一次，不要一上来就自己写 openpyxl 猜结构。"
)


def loader_description() -> str:
    """DSH 常驻只有这一条时的完整描述：门面 + 目录。"""
    catalog = "；".join(f"{name} {brief}" for name, brief in CATALOG.items())
    return (LOADER_ROLE
            + f"调用后加载全部 {len(SPECS)} 个 xl_* 工具并返回完整用法；"
              "加载前它们不在工具列表里，不要直接调用。"
              f"加载后可用：{catalog}。")


LOADER_SPEC: dict = {
    "name": LOADER_NAME,
    "description": loader_description(),
    "inputSchema": {"type": "object", "properties": {}, "additionalProperties": False},
}

def _basis_note() -> str:
    basis = _root()
    if os.environ.get("EXCELUSE_ROOT"):
        return f"相对路径基准：{basis}（EXCELUSE_ROOT）。"
    return (f"相对路径基准：{basis}（进程 cwd，未必是你的会话目录）。"
            f"拿不准就直接给绝对路径。")


def instructions_text() -> str:
    """INSTRUCTIONS + 相对路径基准。两个前端都调它，别各拼一份。

    为什么必须写进系统提示：模型看不见进程的 cwd，也看不见 EXCELUSE_ROOT。
    撞上「文件不存在」时它只知道路径错了，不知道错在基准——于是去猜另一个目录。
    具体基准写出来，它才能判断该改用绝对路径还是改配置。

    DSH 有 `config.fileRoot`，MCP 没有这个字段（cwd 由客户端给，实测从 `C:\\`
    启动过），所以后半句对 MCP 尤其重要；但 DSH 也可能没配 fileRoot 而回退到
    进程 cwd，两边都该说清楚。
    """
    return f"{INSTRUCTIONS}\n\n{_basis_note()}"


def friendly(exc: BaseException) -> str:
    """把异常翻成「模型看了能据此改」的一句话。

    抛 traceback 的代价很具体：模型只知道崩了，不知道该换个参数还是换个工具。
    而这里最常发生的两件事——工作表名写错、路径写错——都能被指回正确的下一步。
    """
    if isinstance(exc, KeyError):
        key = str(exc).strip("'\"")
        # KeyError 有两个来源：参数字典缺键（file/sheet/region），或工作表名查不到。
        # 前者该说"缺参数"，后者该说"表名错并给出可选表"——混成一句就没用了。
        if key in ("file", "sheet", "region", "query", "targets", "lines", "cells"):
            # 这几个键原来共用一句"多张用 targets 数组"：缺 region 时被这么一劝，
            # 模型会去拆 batch（真发生过）。只有缺 file 时才该说那句。
            if key == "file":
                return ("缺少参数 file。单张表要给 file+sheet；"
                        "多张用 targets 数组（每项自带 file/sheet）")
            return f"缺少参数 {key}。这次调用少了它。"
        if key.lower().startswith("worksheet") or "does not exist" in key:
            return f"工作表不存在（{key}）。先用 xl_sheets 盘点这个文件里有哪些表。"
        return f"工作表不存在：{key}。先用 xl_sheets 盘点这个文件里有哪些表。"
    if isinstance(exc, FileNotFoundError):
        # 必须把**实际的**解析基准写出来。只说「按 cwd 解析」等于没说：
        # 模型看不见进程的 cwd，它只看到「文件不存在」，然后可能去猜另一个目录。
        # MCP 那边 cwd 由客户端定（可能是 C:\ 或用户主目录），这条尤其要具体。
        try:
            basis = f"当前基准是 {_root()}（EXCELUSE_ROOT）" if os.environ.get("EXCELUSE_ROOT") \
                else f"当前基准是 {_root()}（进程 cwd）"
        except Exception:
            basis = "当前基准未知"
        return (f"文件不存在：{exc.filename}。{basis}。"
                "拿不准就给绝对路径——相对路径只按这个基准解析，不会去别处找。")
    if isinstance(exc, PermissionError):
        return (f"没有权限读写：{exc.filename}。文件可能正被 Excel/WPS 打开，"
                "先关掉那个窗口。")
    if isinstance(exc, SyntaxError):
        # 只有改仓库源码时才会出现。它和"参数写错"是两回事，混在一起会让模型回头
        # 怀疑自己的用法；更不能把 File "...\\kit.py", line 28 和源码行漏出去——
        # 上一次真发生了，模型真去改 openpyxl 调用。
        return ("这个工具的内部代码有语法错误（插件自身的 bug，不是你的参数问题）。"
                f"位置：第 {exc.lineno} 行。同一件事换条路通常还能做；"
                "要报给维护者就把这句原样贴过去。")
    text = "".join(traceback.format_exception_only(type(exc), exc)).strip()
    # 去掉 "ValueError: " 这类类名：模型据此判断不了该改什么，读起来还像内部崩了。
    # 判据都在消息里（"A1:ZZZ is not a valid coordinate or range"）。
    name = type(exc).__name__
    if text.startswith(name + ": "):
        text = text[len(name) + 2:]
    if os.environ.get("EXCELUSE_DEBUG"):
        text += "\n[debug] " + "".join(traceback.format_tb(exc.__traceback__))[:400]
    return text or name


def call(name: str, args: dict) -> list[dict]:
    """跑一个工具，返回内容块。未知工具直接抛错，由前端决定怎么呈现。

    顺带记一次耗时：**只在超过 1 秒时**回一行。慢不慢是模型判断"要不要换条路"
    的依据（比如 114 秒的重算该不该等），但每次调用都报字数会白白占 token。
    """
    tool = next((t for t in TOOLS if t["name"] == name), None)
    if tool is None:
        raise ValueError(f"未知工具：{name}")
    import time
    t0 = time.perf_counter()
    out = tool["run"](args or {})
    ms = (time.perf_counter() - t0) * 1000
    if ms >= 1000:
        out = list(out) + [_text(f"⏱ 这次 {name} 用了 {ms / 1000:.1f}s")]
    return out
