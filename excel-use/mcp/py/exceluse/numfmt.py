# -*- coding: utf-8 -*-
"""numfmt：把单元格的值按它的数字格式渲染成"Excel 会显示的那串字"。

只覆盖业务表里真会出现的格式：General、千分位、百分比、货币、正负分节、
括号负数、红色负数、以及 y/m/d h:mm 这类日期。冷门格式（分数、科学计数、
条件节、国际货币前缀的边角情况）退回 General —— 宁可显示得朴素，也不能显示错。
"""
from __future__ import annotations

import re
from datetime import datetime, timedelta
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP

_CTRL = re.compile(r"\[(?:\$[^\]]*|[A-Za-z]+|[<>=!][^\]]*)\]")
_MONEY = re.compile(r"\[\$([^\-\]]*)[^\]]*\]")
_SKIP = re.compile(r"_.")
_FILL = re.compile(r"\*.")
_QUOTED = re.compile(r'"([^"]*)"')
_ESCAPED = re.compile(r"\\(.)")
_DATE_CHARS = re.compile(r"[ymdhs]", re.I)


def _general(v: float) -> str:
    if v != v or v in (float("inf"), float("-inf")):
        return str(v)
    if float(v).is_integer() and abs(v) < 1e15:
        return f"{int(v)}"
    s = f"{v:.10g}"
    if "e" in s:
        mant, exp = s.split("e")
        return f"{mant}E{int(exp):+03d}"
    return s


def _is_date_code(code: str) -> bool:
    bare = _QUOTED.sub("", code)
    bare = _ESCAPED.sub("", bare)
    bare = _CTRL.sub("", bare)
    if "%" in bare:
        return False
    # 有 y/d 就是日期；只有 m/h/s 时，出现 ':' 才算时间
    if re.search(r"[yd]", bare, re.I):
        return True
    if re.search(r"[hs]", bare, re.I) and ":" in bare:
        return True
    return False


def _split_sections(code: str) -> list[str]:
    out, buf, in_q = [], [], False
    for ch in code:
        if ch == '"':
            in_q = not in_q
            buf.append(ch)
        elif ch == ";" and not in_q:
            out.append("".join(buf))
            buf = []
        else:
            buf.append(ch)
    out.append("".join(buf))
    return out


def _section_literals(sec: str) -> tuple[str, str, str]:
    """把一节拆成 (前缀字面量, 数字骨架, 后缀字面量)。"""
    sec = _MONEY.sub(lambda m: m.group(1) or "", sec)
    sec = _CTRL.sub("", sec)
    sec = _SKIP.sub(" ", sec)
    sec = _FILL.sub("", sec)
    sec = _QUOTED.sub(lambda m: "\x00" + m.group(1) + "\x00", sec)
    sec = _ESCAPED.sub(lambda m: "\x00" + m.group(1) + "\x00", sec)

    m = re.search(r"[0#?][0#?,.]*%*", sec)
    if not m:
        lit = sec.replace("\x00", "")
        return lit, "", ""
    pre, skel, post = sec[:m.start()], m.group(0), sec[m.end():]
    return pre.replace("\x00", ""), skel, post.replace("\x00", "")


def _fixed(v: float, decimals: int, thousands: bool) -> str:
    """定点格式化，取整规则与 Excel 一致：四舍五入（远离零）。

    Python 的 `f"{v:.0f}"` 走的是银行家舍入——1234.5 得 1234、0.5 得 0，
    而 Excel 的 TEXT(1234.5,"0") 是 1235。金额取整到元时，图上就比 Excel 小 1，
    模型据此报的差异全是假差异。

    用 `Decimal(repr(v))` 而不是 `Decimal(v)`：后者的 1.005 是
    1.00499999999999989，量化到两位得 1.00；Excel 把它当 15 位有效数字，
    得 1.01。repr 给的是最短往返表示，正好是"人看到的那个数"。
    """
    try:
        d = Decimal(repr(float(v)))
        d = d.quantize(Decimal(1).scaleb(-decimals), rounding=ROUND_HALF_UP)
        return format(d, f",.{decimals}f" if thousands else f".{decimals}f")
    except (InvalidOperation, ValueError, OverflowError):
        # 非有限数或超出 Decimal 精度：退回原来的格式化，至少不出错
        return f"{v:,.{decimals}f}" if thousands else f"{v:.{decimals}f}"


def _apply_skeleton(value: float, skel: str) -> str:
    if not skel:
        return ""
    neg = value < 0
    v = abs(value)
    pct = skel.count("%")
    for _ in range(pct):
        v *= 100

    # 末尾逗号表示按千缩放（如 0, → 千元）
    scale_commas = 0
    while skel.rstrip("%").endswith(","):
        scale_commas += 1
        skel = skel.rstrip("%")[:-1] + ("%" * pct)
    for _ in range(scale_commas):
        v /= 1000

    core = re.sub(r"[^0#?.,]", "", skel)
    if "." in core:
        int_part, dec_part = core.split(".", 1)
    else:
        int_part, dec_part = core, ""
    thousands = "," in int_part
    # 占位符分两类：`0` 必须占位，`#` 是"有就显示"、`?` 是"没有就留空格"。
    # 原来把 `#` 当 `0` 数小数位，于是 `0.##` 对 5 画成 "5.00"——真 Excel 是 "5."。
    # 这条错在图上不报错，只会让看图的模型得出"格式没写进去"这种假结论
    # （实测 workbubby 侧的模型就这么判的，退 General、白改两列宽；文件里
    # 存的是对的）。整数位同理：`#.##` 对 0.25 该显示 ".25" 而不是 "0.25"。
    int_need = int_part.count("0")
    dec_max = len(re.sub(r"[^0#?]", "", dec_part))

    body = _fixed(v, dec_max, thousands)
    if dec_max:
        ip, _, dp = body.partition(".")
    else:
        ip, dp = body, ""
    # 补齐最少整数位；int_need 为 0 时允许整数位是空的（.25 / 空串）
    digits = ip.replace(",", "").lstrip("0")
    if len(digits) < int_need:
        digits = digits.rjust(int_need, "0")
    if thousands and len(digits) > 3:
        chunks = []
        while len(digits) > 3:
            chunks.insert(0, digits[-3:])
            digits = digits[:-3]
        chunks.insert(0, digits)
        ip = ",".join(chunks)
    else:
        ip = digits
    # 小数位按模板逐位定：`0` 必须出、`#` 的零位抹掉、`?` 的零位留空格。
    # 只从右往左抹**尾部**的零——中间那个 0 是有效数字，抹了 1.2345678901
    # 就变成 1.234567891（先这么错过一次）。
    dec = list(dp[:dec_max].ljust(dec_max))
    tmpl = [ch for ch in dec_part if ch in "0#?"]
    for i in range(dec_max - 1, -1, -1):
        if tmpl[i] == "0" or dec[i] != "0":
            break
        dec[i] = "" if tmpl[i] == "#" else " "
    dp = "".join(dec)
    # 四舍五入之后是零的话，Excel 不出负号：-0.001 按 #,##0.00 显示 "0.00"
    # 而不是 "-0.00"。判据要放在取整之后，不能拿原值判。
    if neg and not (ip + dp).replace(",", "").strip("0"):
        neg = False
    return ("-" if neg else "") + ip + (("." + dp) if dec_max else "") + ("%" * pct)


def _serial_to_dt(v: float) -> datetime:
    base = datetime(1899, 12, 30)
    if v < 61:
        v += 1
    return base + timedelta(days=v)


_DATE_TOK = re.compile(
    r'"(?P<lit>[^"]*)"|\\(?P<esc>.)|(?P<ampm>AM/PM|A/P)'
    r"|(?P<y>y+)|(?P<m>m+)|(?P<d>d+)|(?P<h>h+)|(?P<s>s+)|(?P<frac>\.0+)"
    r"|(?P<other>.)",
    re.I,
)


def _format_date(v: float, code: str) -> str:
    dt = _serial_to_dt(v)
    code = _CTRL.sub("", code)
    tokens = list(_DATE_TOK.finditer(code))

    has_ymd = any(t.lastgroup in ("y", "d") for t in tokens)
    in_time = False
    out = []
    for t in tokens:
        g = t.lastgroup
        raw = t.group(0)
        if g == "lit":
            out.append(t.group("lit"))
        elif g == "esc":
            out.append(t.group("esc"))
        elif g == "ampm":
            out.append("AM" if dt.hour < 12 else "PM")
        elif g == "y":
            out.append(f"{dt.year:04d}" if len(raw) >= 3 else f"{dt.year % 100:02d}")
        elif g == "d":
            if len(raw) >= 4:
                out.append("星期" + "一二三四五六日"[dt.weekday()])
            elif len(raw) == 3:
                out.append("Mon Tue Wed Thu Fri Sat Sun".split()[dt.weekday()])
            else:
                out.append(f"{dt.day:02d}" if len(raw) == 2 else str(dt.day))
        elif g == "h":
            in_time = True
            h = dt.hour % 24
            if re.search(r"AM/PM|A/P", code, re.I):
                h = h % 12 or 12
            out.append(f"{h:02d}" if len(raw) == 2 else str(h))
        elif g == "m":
            if in_time or (not has_ymd and code.count(":") > 0):
                out.append(f"{dt.minute:02d}" if len(raw) >= 2 else str(dt.minute))
            elif len(raw) >= 3:
                out.append("Jan Feb Mar Apr May Jun Jul Aug Sep Oct Nov Dec".split()[dt.month - 1])
            else:
                out.append(f"{dt.month:02d}" if len(raw) == 2 else str(dt.month))
        elif g == "s":
            out.append(f"{dt.second:02d}" if len(raw) >= 2 else str(dt.second))
        elif g == "frac":
            out.append(f"{dt.microsecond // 1000:03d}"[: len(raw) - 1])
        else:
            out.append(raw)
    return "".join(out)


NAMED_COLORS = {
    "black": "000000", "blue": "0000FF", "cyan": "00FFFF", "green": "00FF00",
    "magenta": "FF00FF", "red": "FF0000", "white": "FFFFFF", "yellow": "FFFF00",
}
_COLOR_TOKEN = re.compile(r"\[([A-Za-z]+)\]")


def _section_color(sec: str) -> str | None:
    """节里的 [Red] / [Color10] 决定这一节的字色。"""
    for m in _COLOR_TOKEN.finditer(sec):
        word = m.group(1).lower()
        if word in NAMED_COLORS:
            return NAMED_COLORS[word]
        if word.startswith("color") and word[5:].isdigit():
            idx = int(word[5:]) + 7          # Color1..56 == indexed 8..63
            from .sheetfast import INDEXED
            if 0 <= idx < len(INDEXED):
                return INDEXED[idx]
    return None


def format_number_ex(v: float, code: str | None) -> tuple[str, str | None]:
    """(显示文本, 该节指定的字色)。字色来自 [Red] 这类节修饰。"""
    code = (code or "General").strip() or "General"
    if code in ("General", "@"):
        return _general(v), None

    if _is_date_code(code):
        try:
            return _format_date(float(v), code), _section_color(code)
        except (ValueError, OverflowError, OSError):
            return _general(v), None

    sections = _split_sections(code)
    if v > 0 or len(sections) == 1:
        sec, sign = sections[0], ""
    elif v < 0:
        sec = sections[1] if len(sections) > 1 else sections[0]
        sign = "" if len(sections) > 1 else "-"
    else:
        sec = sections[2] if len(sections) > 2 else sections[0]
        sign = ""

    color = _section_color(sec)
    pre, skel, post = _section_literals(sec)
    scale = abs(v) if len(sections) > 1 or v >= 0 else v
    body = _apply_skeleton(scale, skel)
    if not body:
        return pre + post, color
    if sign == "-" and "-" not in pre:
        pre = "-" + pre
    return pre + body + post, color


def format_number(v: float, code: str | None) -> str:
    return format_number_ex(v, code)[0]


def display_text_ex(raw: str | None, kind: str, code: str | None) -> tuple[str, str | None]:
    """Cell.raw + kind + 数字格式 -> (屏幕上那串字, 该格指定的字色)。"""
    if raw is None or kind == "empty":
        return "", None
    if kind == "str":
        return raw, None
    if kind == "bool":
        return ("TRUE" if raw in ("1", "TRUE", "true") else "FALSE"), None
    if kind == "err":
        return raw, None
    try:
        return format_number_ex(float(raw), code)
    except (TypeError, ValueError):
        return raw, None


def display_text(raw: str | None, kind: str, code: str | None) -> str:
    """Cell.raw + kind + 数字格式 -> 屏幕上那串字。"""
    return display_text_ex(raw, kind, code)[0]
