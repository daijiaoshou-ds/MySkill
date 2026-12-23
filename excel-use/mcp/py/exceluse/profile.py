# -*- coding: utf-8 -*-
"""列的形态剖面：这一列装的是什么、空不空、是不是只有几个值。

不诊断任何业务含义。它回答的是模型在读一张表时最先要问的几个问题：

  这列是类别还是连续量？           → 少数几个值 vs 几百个不同值
  这列是不是几乎全空？             → 非空率（"关联方关系 3/937"这种事实）
  这列是不是被填成了同一个值？     → 全同（"供应商全称 25 行都是公司1"）
  这列的量级和范围？               → min/max/中位

为什么这件事值得工具做：这些数字靠逐格读要花掉几百行 token，而且模型很容易
"看见列名就当懂了"。摊成一张表之后，「币种 24 美元 1 人民币」和「汇率 24 个 1.0
1 个 7.0288」形状一致这件事会自己浮出来——那正是"这张表在说什么"的入口。

刻意**不做**的：不判断哪列是币种、不判断本位币、不做一致性检查。
问题空间穷举不完，而运算符是有限的——但连"恒等式"那一层这次也没做，
因为直接输出全是噪声（全零列会让任何组合都成立），见 README 的教训记录。
"""
from __future__ import annotations

import pathlib
import re

from .sheetfast import FastBook, col_letter

_REF = re.compile(r"^([A-Za-z]+)(\d+)(?::([A-Za-z]+)(\d+))?$")

# 低基数列列出值+频次；超过这个数就只说"多少个不同值"
MAX_VALUES = 8
# 采样上限：5 万行的表不必为了看形态而全扫
SAMPLE_ROWS = 5000


def _bounds(region: str | None, max_row: int, max_col: int) -> tuple[int, int, int, int]:
    if not region:
        # 顺序是 (c1, r1, c2, r2)：原来这里写成了 (1, 1, max_row, max_col)，
        # 行列对调——不给 region 时，一张 946 行 × 61 列的表会被当成
        # 61 行 × 946 列去扫，读出来的"列形态"整片是错的，而且不报错。
        return 1, 1, max(1, max_col), max(1, max_row)
    m = _REF.match(region.strip())
    if not m:
        raise ValueError(f"region 写法不对：{region}（要 A1:C40 这种）")
    c1s, r1s, c2s, r2s = m.groups()
    def to_col(s: str) -> int:
        return sum((ord(ch.upper()) - 64) * 26 ** i for i, ch in enumerate(reversed(s)))
    c1 = to_col(c1s)
    r1 = int(r1s)
    return c1, r1, to_col(c2s) if c2s else c1, int(r2s) if r2s else r1


def _num(v):
    if isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    try:
        return float(str(v).strip().replace(",", ""))
    except ValueError:
        return None


def profile(file: str | pathlib.Path, sheet: str, region: str | None = None,
            sample_rows: int = SAMPLE_ROWS) -> dict:
    with FastBook(file) as book:
        sh = book.sheet(sheet)
        g_r, g_c = sh.content_extent()
        c1, r1, c2, r2 = _bounds(region, g_r, g_c)
        available = max(0, r2 - r1 + 1)          # 区域本来有多少行
        r2 = min(r2, r1 + sample_rows - 1)       # 实际扫多少行
        cells = sh.scan(r1, r2)["cells"]
        total_rows = r2 - r1 + 1

    cols = []
    for c in range(c1, c2 + 1):
        vals = []
        for r in range(r1, r2 + 1):
            x = cells.get((r, c))
            if x is None or x.raw in (None, ""):
                continue
            vals.append(x.raw)
        item = {"col": col_letter(c), "non_empty": len(vals), "total": total_rows}
        if not vals:
            item["kind"] = "empty"
            cols.append(item)
            continue

        nums = [f for f in (_num(v) for v in vals) if f is not None]
        is_num = len(nums) >= len(vals) * 0.8
        item["kind"] = "num" if is_num else "text"
        if is_num:
            uniq = sorted({round(v, 6) for v in nums})
            item["distinct"] = len(uniq)
            item["min"], item["max"] = min(nums), max(nums)
            s = sorted(nums)
            item["median"] = s[len(s) // 2]
            if len(uniq) <= MAX_VALUES:
                cnt: dict[float, int] = {}
                for v in nums:
                    k = round(v, 6)
                    cnt[k] = cnt.get(k, 0) + 1
                item["values"] = sorted(cnt.items())
        else:
            texts = [str(v).strip() for v in vals]
            cnt: dict[str, int] = {}
            for t in texts:
                cnt[t] = cnt.get(t, 0) + 1
            item["distinct"] = len(cnt)
            if len(cnt) <= MAX_VALUES:
                item["values"] = sorted(cnt.items(), key=lambda kv: -kv[1])
        cols.append(item)

    return {"file": str(file), "sheet": sheet,
            "region": f"{col_letter(c1)}{r1}:{col_letter(c2)}{r2}",
            "rows": total_rows, "available_rows": available,
            "sampled": available > total_rows, "cols": cols}


HEADER_SAMPLE = 200
_SAMPLE_TEXT = 24
_HEADER_SCAN_LIMIT = 12


def _row_kind(vals: list) -> str:
    """一行是「表头行」还是「数据行」。

    判据只有一个：非空格里，能转成数字的占不到 60% 就是表头行。
    标题行、单位行、分组行都落在这里；表头带一个编号列也不会整体翻成数据，
    因为那一列只占一小部分。

    **这个判据单用不可靠**，只在 _detect_header_rows 的兜底分支里用：
    明细表的数据行本来就以文字为主（编码、名称、性质、分类），金额列还常是
    0 或空，于是数据行被算成表头。实测 ZH-1明细表 因此把 9~10 行当表头，
    真相是 5~7 行，数据从第 8 行起——差两条就是漏记两条、合计全错。
    """
    vals = [v for v in vals if v is not None]
    if not vals:
        return "blank"
    num = sum(1 for v in vals if _num(v) is not None)
    return "data" if num >= len(vals) * 0.6 else "text"


# 内置的日期/时间数字格式 id：14~22 是日期时间，45~47 是分秒
_DATE_FMT_IDS = set(range(14, 23)) | {45, 46, 47}


def _is_date_cell(v, numfmt: str | None, numfmt_id: int | None) -> bool:
    """这格是不是日期。

    FastBook 给的是原始字符串，日期就是序列号 "46022"，不是 datetime——
    所以只能看数字格式。原来按"整数落在 1900~2100 就是年份"排除，
    对序列号无效：标题块里一个"编制日期 2025-12-31"就会把表头判成数据，
    列路径全变成「—」。这个形状（日期写在标题块）比这份测试数据通用得多。
    """
    if numfmt_id in _DATE_FMT_IDS:
        return True
    f = (numfmt or "").lower()
    if not f or f == "general":
        return False
    f = re.sub(r'"[^"]*"', "", f)              # 去掉引号里的字面量，避免「年」字误判
    return bool(re.search(r"[ydhs]", f))


def _has_data_number(vals: list, fmts: list | None = None) -> bool:
    """这一行里有没有「像数据的数字」。

    排除三类：日期（见 _is_date_cell）、年份（1900~2100 的整数）、
    以及空格。剩下的任何数字都算——金额、汇率、带小数的数。
    """
    for i, v in enumerate(vals):
        n = _num(v)
        if n is None:
            continue
        if fmts:
            f = fmts[i]
            if f and _is_date_cell(v, f[0], f[1]):
                continue
        if float(n).is_integer() and 1900 <= n <= 2100:
            continue
        return True
    return False


def _detect_header_rows(at, r1: int, r2: int, c1: int, c2: int,
                        limit: int = _HEADER_SCAN_LIMIT, fmt=None):
    """探表头占几行，返回 (行数, 依据)。-1 表示探不出来。

    主判据：**从某行起连续几行里大多带数字**，那几行就是数据区。
    表头区不会有金额，数据区几乎每行都有——比"文字多还是数字多"稳得多，
    因为明细表的编码列、名称列本来就是文字。

    兜底：整块没有数字（纯名单），退回逐行"文字为主"的比例判据；
    连它也探到上限，就返回 -1 让调用方显式给。
    """
    end = min(r2, r1 + limit - 1)
    rows, flags = [], []
    for r in range(r1, end + 1):
        vals = [at(r, c) for c in range(c1, c2 + 1)]
        fmts = [fmt(r, c) if fmt else None for c in range(c1, c2 + 1)]
        rows.append((r, vals))
        flags.append(_has_data_number(vals, fmts))

    # 必须**从带数字的那行起算**，不能让窗口横跨边界：表头 2 行 + 数据 3 行
    # 也能凑出"5 行里 3 行带数字"，于是表头被吃掉两行。这个坑我踩过。
    for i in range(len(flags)):
        if not flags[i]:
            continue
        # 光看"后面几行里还有数字"不够：标题块里一个"页次 3"也会满足，
        # 因为再往后就是真数据区。要求数据区**从这里或下一行就开始**。
        if i + 1 < len(flags) and not flags[i + 1]:
            continue
        ahead = flags[i + 1:i + 5]
        if not ahead or sum(ahead) >= min(2, len(ahead)):
            first = rows[i][0]
            return first - r1, f"第一个连续出现数字的行是第 {first} 行"

    detected = 0
    for _, vals in rows:
        if _row_kind(vals) == "data":
            break
        detected += 1
    if detected >= limit:
        return -1, "整块没有数字，自动探测不可信"
    return detected, "整块没有数字，按「文字为主」的行数推的"

def headers(file: str | pathlib.Path, sheet: str, region: str | None = None,
            header_rows=None, sample_rows: int = HEADER_SAMPLE) -> dict:
    """一条一行地把「这表有哪些列」摊出来：列号 + 多层表头路径 + 类型 + 2 个样本。

    为什么要有这个读法：宽底稿是两层三层表头（第 4 行分组、第 5 行子列），
    `xl_read` 读 A1:BH5 返回的是几十个 {v,f,t} 对象，模型得自己拼；而
    `xl_look(whole=true)` 对 60 列的表会压成每行 3.8 像素，表头根本看不见。

    header_rows 给 "auto" 或 0 就自己探：从区域第一行往下，逐行看"非空格里
    能转成数字的占多少"，第一个数据行之前都算表头（标题行、单位行、分组行
    一起进来）。给了具体行数也不盲信——表头下方紧跟的那行如果仍以文本为主，
    返回值里会有 warning，`_fmt_headers` 会把它印在最上面。

    非空数、类型都按**数据区全量**统计，不是只看前 200 行。第一版把 200 行的
    采样当分母；后来只改了分母，分子和类型仍来自采样，于是 20502 个非空年份
    被印成 200/20507，前 200 行没值的列还会被印成「空列」。宽表分析首先问
    「哪列缺值、缺多少」，这一步不能拿采样冒充全量。样本只取前两个非空值。
    """
    auto = isinstance(header_rows, str) and header_rows.strip().lower() == "auto"
    given = None if (auto or header_rows in (0, None, "")) else max(1, int(header_rows))

    with FastBook(file) as book:
        sh = book.sheet(sheet)
        g_r, g_c = sh.content_extent()
        c1, r1, c2, r2 = _bounds(region, g_r, g_c)
        band_end = min(r2, r1 + max(1, int(sample_rows)) + _HEADER_SCAN_LIMIT + 1)
        cells = sh.scan(min(r1, r2), max(r1, band_end))["cells"]
        # 日期要按数字格式判，而格式只在 FastBook 开着的时候拿得到
        fmtmap: dict[tuple[int, int], tuple[str, int]] = {}
        for (rr, cc), cell in cells.items():
            try:
                xf = sh.xf(cell.style)
                fmtmap[(rr, cc)] = (xf.numfmt, xf.numfmt_id)
            except Exception:
                pass
        # 尾部常有一大片"有格式没内容"的行，它会把空率的分母稀释掉
        tail = sh.scan(max(1, r2 - 39), r2)["cells"]
        last_content = r2
        for rr in range(r2, max(1, r2 - 39) - 1, -1):
            if any(tail.get((rr, c)) is not None
                   and tail[(rr, c)].raw not in (None, "") for c in range(c1, c2 + 1)):
                last_content = rr
                break

    def at(r: int, c: int):
        x = cells.get((r, c))
        return None if x is None or x.raw in (None, "") else x.raw

    def fmt_of(r: int, c: int):
        return fmtmap.get((r, c))

    def kind_of(r: int) -> str:
        return _row_kind([at(r, c) for c in range(c1, c2 + 1)])

    # 自动探测：第一个"后面几行也都有数字"的行之前都是表头
    detected, why = _detect_header_rows(at, r1, r2, c1, c2, fmt=fmt_of)
    blind = detected < 0
    detected = max(0, detected)
    h_rows = given if given is not None else (detected or 1)
    h_end = min(r2, r1 + h_rows - 1)
    d1 = h_end + 1
    d2 = min(r2, d1 + max(1, int(sample_rows)) - 1) if d1 <= r2 else h_end
    # 分母用"到最后一个有内容的行"，尾部纯空行不算——否则空率会被稀释，
    # 而空率正是抓"某列缺值"最灵敏的那个字段。
    data_end = max(d1 - 1, min(r2, last_content))
    data_rows = max(0, data_end - d1 + 1)
    raw_rows = max(0, r2 - d1 + 1)
    # 分块扫全数据区，只累计每列的计数/类型票数/前两个样本；不把整表留在内存。
    full_nonempty = [0] * (c2 - c1 + 1)
    full_numeric = [0] * (c2 - c1 + 1)
    full_samples: list[list[str]] = [[] for _ in range(c2 - c1 + 1)]
    if d1 <= data_end:
        with FastBook(file) as fullbook:
            fullsh = fullbook.sheet(sheet)
            for _a, _b, chunk in fullsh.iter_cells(d1, data_end, chunk_rows=20000):
                for (_rr, cc), cell in chunk.items():
                    if not (c1 <= cc <= c2) or cell.raw in (None, ""):
                        continue
                    i = cc - c1
                    full_nonempty[i] += 1
                    if _num(cell.raw) is not None:
                        full_numeric[i] += 1
                    if len(full_samples[i]) < 2:
                        full_samples[i].append(str(cell.raw)[:_SAMPLE_TEXT])

    warning = None
    if blind:
        warning = ("整块没有数字列，自动探测表头跨度不可信，按 1 行处理；"
                   "请显式给 header_rows")
    elif given is not None and detected and given < detected:
        # 只在"调用方给少了"时提示。自动探测出来的行数不用再警告自己。
        warning = (f"你给的表头是 {given} 行，自动探测认为是 {detected} 行（{why}）"
                   "——表头给少了会把表头当数据读")
    elif given is not None and detected and given > detected:
        # 反方向也要提示。给少了是读错数据，给多了是读错路径——列名里混进
        # 一行金额，而 headers 输出只表现为"路径长得怪"，不报错，也看不出是
        # 自己给多了（实测有模型把 2 行表头给成 5 行，一路错下去）。
        rows = [r for r in range(r1 + detected, min(h_end, r2) + 1)
                if _has_data_number([at(r, c) for c in range(c1, c2 + 1)],
                                    [fmt_of(r, c) for c in range(c1, c2 + 1)])]
        if rows:
            warning = (f"你给的表头是 {given} 行，自动探测认为是 {detected} 行（{why}）"
                       f"——第 {rows[0]} 行起已经有金额这类数字了，给多了会把数据行"
                       "当表头，列路径里混进数字")

    # 整行只有一个非空格的表头行是"标题/说明"，不是某一列的表头。
    # 合并单元格只在左上角存值，于是标题会变成 A 列独有的上级路径
    # （"XX公司结算书汇总 / 科目1"），而 B~F 只有"科目2"——xl_align 按路径
    # 匹配时，同一个表头就因为这一格对不上，看起来像两张表结构不同。
    banner: set[int] = set()
    if c2 > c1:
        filled = {r: sum(1 for c in range(c1, c2 + 1) if at(r, c) is not None)
                  for r in range(r1, h_end + 1)}
        banner = {r for r, n in filled.items() if n == 1}
        if len(banner) == len(filled):
            banner = set()                    # 每一行都只有一格 = 单列表，别乱跳

    cols = []
    for c in range(c1, c2 + 1):
        parts: list[str] = []
        for r in range(r1, h_end + 1):
            if r in banner:
                continue
            v = at(r, c)
            if v is None:
                continue
            s = str(v).strip()
            if s and _num(s) is not None and not re.search(r"[年月日]", s):
                continue                       # 标题块里的孤立数字（页次 3）不进路径
            if s and (not parts or parts[-1] != s):
                parts.append(s)               # 合并单元格会重复报同一个上级表头
        i = c - c1
        ne = full_nonempty[i]
        item = {"col": col_letter(c), "path": " / ".join(parts) or None,
                "non_empty": ne, "total": data_rows,
                "sampled": data_rows > d2 - d1 + 1}
        if not ne:
            item["kind"] = "empty"
        else:
            item["kind"] = "num" if full_numeric[i] >= ne * 0.8 else "text"
            item["samples"] = full_samples[i]
        cols.append(item)

    return {"file": str(file), "sheet": sheet,
            "region": f"{col_letter(c1)}{r1}:{col_letter(c2)}{r2}",
            "cols_n": len(cols), "header_rows": h_rows,
            "given_header_rows": given, "detected_header_rows": detected,
            "data_from": d1 if d1 <= r2 else None, "data_to": d2,
            "data_rows": data_rows, "raw_rows": raw_rows,
            "data_span": f"{d1}~{data_end}" if data_rows else None,
            "sample_rows": len(range(d1, d2 + 1)),
            "detect_why": why, "warning": warning, "cols": cols}
