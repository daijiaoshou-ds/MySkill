# -*- coding: utf-8 -*-
"""sheetfast：只解析需要的那几行，不物化整张表。

openpyxl 的 load_workbook 会把每个单元格变成 Cell 对象（5 万行 ≈ 5.4s、200MB 峰值），
而画一页只需要那 50 行。这里直接读 xlsx 里的 zip + OOXML，一次解压取三个窗口：

  head  前 512KB    <dimension> / <sheetFormatPr> / <cols>
  win   r1..r2      <row>/<c>（按 <row> 标签定位字节偏移，不建 Python 对象）
  tail  后 2MB      <mergeCells>（OOXML 把它放在 sheetData 之后）

内存与行数基本无关；5 万行取 51 行实测 ~50ms（openpyxl 5.4s）。

不做的事：不算公式、不写字、不判断结构。算公式仍交给真 Excel。
"""
from __future__ import annotations

import html
import re
import zipfile
from dataclasses import dataclass, field
from pathlib import Path

NS = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"

HEAD_KEEP = 512 * 1024
TAIL_KEEP = 2 * 1024 * 1024
MAX_SHEET_XML = 512 * 1024 * 1024      # 解压后超过这个数就不走快读，见 FastSheet._data

# ---------------------------------------------------------------- 颜色

# OOXML 的 indexed 调色板（前 56 个是标准色，其后是系统色）
INDEXED = [
    "000000", "FFFFFF", "FF0000", "00FF00", "0000FF", "FFFF00", "FF00FF", "00FFFF",
    "000000", "FFFFFF", "FF0000", "00FF00", "0000FF", "FFFF00", "FF00FF", "00FFFF",
    "800000", "008000", "000080", "808000", "800080", "008080", "C0C0C0", "808080",
    "9999FF", "993366", "FFFFCC", "CCFFFF", "660066", "FF8080", "0066CC", "CCCCFF",
    "000080", "FF00FF", "FFFF00", "00FFFF", "800080", "800000", "008080", "0000FF",
    "00CCFF", "CCFFFF", "CCFFCC", "FFFF99", "99CCFF", "FF99CC", "CC99FF", "FFCC99",
    "3366FF", "33CCCC", "99CC00", "FFCC00", "FF9900", "FF6600", "666699", "969696",
    "003366", "339966", "003300", "333300", "993300", "993366", "333399", "333333",
]

# theme 属性的下标顺序是 lt1,dk1,lt2,dk2 —— 跟 theme1.xml 里 clrScheme 的元素
# 顺序（dk1,lt1,dk2,lt2）正好相反。搞错就会把默认的黑色字体解析成白色。
THEME_ORDER = ["lt1", "dk1", "lt2", "dk2",
               "accent1", "accent2", "accent3", "accent4", "accent5", "accent6",
               "hlink", "folHlink"]

DEFAULT_THEME = ["FFFFFF", "000000", "E7E6E6", "44546A",
                 "4472C4", "ED7D31", "A5A5A5", "FFC000", "5B9BD5", "70AD47",
                 "0563C1", "954F72"]


def _tint(rgb: str, tint: float | None) -> str:
    """Excel 的 tint 近似：正数向白靠，负数向黑靠。"""
    if not tint:
        return rgb
    r, g, b = (int(rgb[i:i + 2], 16) for i in (0, 2, 4))
    if tint < 0:
        r, g, b = (int(c * (1 + tint)) for c in (r, g, b))
    else:
        r, g, b = (int(c + (255 - c) * tint) for c in (r, g, b))
    return f"{r:02X}{g:02X}{b:02X}"


@dataclass
class Font:
    name: str = "宋体"
    size: float = 11.0
    bold: bool = False
    italic: bool = False
    underline: bool = False
    strike: bool = False
    color: str = "000000"


@dataclass
class Border:
    style: str | None = None
    color: str = "000000"


@dataclass
class Sides:
    left: Border = field(default_factory=Border)
    right: Border = field(default_factory=Border)
    top: Border = field(default_factory=Border)
    bottom: Border = field(default_factory=Border)


@dataclass
class Align:
    horizontal: str | None = None      # left/center/right/justify/general
    vertical: str | None = None        # top/center/bottom
    wrap: bool = False
    indent: int = 0
    shrink: bool = False               # 缩小字体填充：Excel 会在格内把字压小


@dataclass
class Xf:
    font: Font = field(default_factory=Font)
    fill: str | None = None            # 实心底色 RGB；None = 无填充
    border: Sides = field(default_factory=Sides)
    align: Align = field(default_factory=Align)
    numfmt: str = "General"
    numfmt_id: int = 0


@dataclass
class Cell:
    row: int
    col: int
    raw: str | None                    # <v> 原文
    kind: str                          # num / str / bool / err / empty
    is_formula: bool = False
    style: int = 0                     # cellXfs 下标

    @property
    def ref(self) -> str:
        return f"{col_letter(self.col)}{self.row}"


# ---------------------------------------------------------------- 列号

def col_letter(n: int) -> str:
    s = ""
    while n > 0:
        n, rem = divmod(n - 1, 26)
        s = chr(65 + rem) + s
    return s


def col_index(letters: str) -> int:
    n = 0
    for ch in letters:
        n = n * 26 + (ord(ch.upper()) - 64)
    return n


_REF = re.compile(r"^([A-Z]+)(\d+)$")


def split_ref(ref: str) -> tuple[int, int]:
    m = _REF.match(ref.strip().upper())
    if not m:
        raise ValueError(f"bad cell ref: {ref!r}")
    return int(m.group(2)), col_index(m.group(1))


# ---------------------------------------------------------------- 样式

BUILTIN_NUMFMT = {
    0: "General", 1: "0", 2: "0.00", 3: "#,##0", 4: "#,##0.00",
    9: "0%", 10: "0.00%", 11: "0.00E+00", 12: "# ?/?", 13: "# ??/??",
    14: "mm-dd-yy", 15: "d-mmm-yy", 16: "d-mmm", 17: "mmm-yy",
    18: "h:mm AM/PM", 19: "h:mm:ss AM/PM", 20: "h:mm", 21: "h:mm:ss",
    22: "m/d/yy h:mm", 37: "#,##0 ;(#,##0)", 38: "#,##0 ;[Red](#,##0)",
    39: "#,##0.00;(#,##0.00)", 40: "#,##0.00;[Red](#,##0.00)",
    41: '_(* #,##0_);_(* (#,##0);_(* "-"_);_(@_)',
    42: '_("¥"* #,##0_);_("¥"* (#,##0);_("¥"* "-"_);_(@_)',
    43: '_(* #,##0.00_);_(* (#,##0.00);_(* "-"??_);_(@_)',
    44: '_("¥"* #,##0.00_);_("¥"* (#,##0.00);_("¥"* "-"??_);_(@_)',
    45: "mm:ss", 46: "[h]:mm:ss", 47: "mmss.0", 48: "##0.0E+0", 49: "@",
}

_ATTR = re.compile(r'([A-Za-z_][\w.:-]*)="([^"]*)"')


def _attrs(el) -> dict[str, str]:
    return dict(el.attrib)


def _color(el) -> str | None:
    """<color rgb="FF0000"/> / indexed= / theme= + tint。取不到返回 None。"""
    if el is None:
        return None
    a = _attrs(el)
    if "rgb" in a:
        v = a["rgb"]
        return v[-6:].upper() if len(v) >= 6 else None
    if "indexed" in a:
        try:
            i = int(a["indexed"])
        except ValueError:
            return None
        if 0 <= i < len(INDEXED):
            return INDEXED[i]
        return None
    if "theme" in a:
        theme = el.getparent() if hasattr(el, "getparent") else None   # ET 无 parent
        return None
    return None


class Styles:
    """styles.xml 很小（几 KB），用 ET 全量解析不吃亏。"""

    def __init__(self, xml: bytes, theme: list[str]):
        import xml.etree.ElementTree as ET
        self.theme = theme
        root = ET.fromstring(xml)
        self.numfmts: dict[int, str] = dict(BUILTIN_NUMFMT)
        for n in root.iter(f"{NS}numFmt"):
            try:
                self.numfmts[int(n.get("numFmtId"))] = n.get("formatCode") or "General"
            except (TypeError, ValueError):
                pass
        self.fonts = [self._font(f) for f in self._block(root, "fonts", "font")]
        self.fills = [self._fill(f) for f in self._block(root, "fills", "fill")]
        self.borders = [self._border(b) for b in self._block(root, "borders", "border")]
        self.xfs = [self._xf(x) for x in self._block(root, "cellXfs", "xf")]

    @staticmethod
    def _block(root, container: str, item: str):
        box = root.find(f"{NS}{container}")
        return [] if box is None else list(box.findall(f"{NS}{item}"))

    def _color_el(self, el) -> str | None:
        a = el.attrib
        if "rgb" in a:
            v = a["rgb"]
            return v[-6:].upper() if len(v) >= 6 else None
        if "indexed" in a:
            try:
                i = int(a["indexed"])
            except ValueError:
                return None
            return INDEXED[i] if 0 <= i < len(INDEXED) else None
        if "theme" in a:
            try:
                i = int(a["theme"])
            except ValueError:
                return None
            base = self.theme[i] if 0 <= i < len(self.theme) else "000000"
            return _tint(base, float(a["tint"]) if "tint" in a else None)
        return None

    def _font(self, f) -> Font:
        size = f.find(f"{NS}sz")
        name = f.find(f"{NS}name")
        col = f.find(f"{NS}color")
        return Font(
            name=(name.get("val") if name is not None else "宋体") or "宋体",
            size=float(size.get("val")) if size is not None else 11.0,
            bold=f.find(f"{NS}b") is not None,
            italic=f.find(f"{NS}i") is not None,
            underline=f.find(f"{NS}u") is not None,
            strike=f.find(f"{NS}strike") is not None,
            color=(self._color_el(col) or "000000") if col is not None else "000000",
        )

    def _fill(self, f) -> str | None:
        pf = f.find(f"{NS}patternFill")
        if pf is None:
            return None
        ptype = pf.get("patternType")
        fg = pf.find(f"{NS}fgColor")
        rgb = self._color_el(fg) if fg is not None else None
        if ptype in (None, "none"):
            return None
        if ptype == "solid":
            return rgb
        return rgb          # 其它图案用前景色近似

    def _border(self, b) -> Sides:
        out = Sides()
        for side in ("left", "right", "top", "bottom"):
            el = b.find(f"{NS}{side}")
            if el is None:
                continue
            style = el.get("style")
            if not style:
                continue
            c = el.find(f"{NS}color")
            setattr(out, side, Border(style, (self._color_el(c) or "000000") if c is not None else "000000"))
        return out

    def _xf(self, x) -> Xf:
        nid = int(x.get("numFmtId") or 0)
        fields = {}
        for key, slot in (("fontId", "font"), ("fillId", "fill"), ("borderId", "border")):
            try:
                idx = int(x.get(key) or 0)
            except ValueError:
                idx = 0
            pool = {"font": self.fonts, "fill": self.fills, "border": self.borders}[slot]
            fields[slot] = pool[idx] if 0 <= idx < len(pool) else None
        al = x.find(f"{NS}alignment")
        align = Align()
        if al is not None:
            align = Align(horizontal=al.get("horizontal"), vertical=al.get("vertical"),
                          wrap=al.get("wrapText") in ("1", "true"),
                          indent=int(al.get("indent") or 0),
                          shrink=al.get("shrinkToFit") in ("1", "true"))
        return Xf(font=fields["font"] or Font(),
                  fill=fields["fill"],
                  border=fields["border"] or Sides(),
                  align=align,
                  numfmt=self.numfmts.get(nid, "General"),
                  numfmt_id=nid)


# ---------------------------------------------------------------- 包

_REL_NS = "{http://schemas.openxmlformats.org/package/2006/relationships}"


def _read_theme(zf: zipfile.ZipFile) -> list[str]:
    name = next((n for n in zf.namelist() if n.endswith("theme/theme1.xml")), None)
    if not name:
        return DEFAULT_THEME
    xml = zf.read(name).decode("utf-8", "replace")
    colors = list(DEFAULT_THEME)
    for i, key in enumerate(THEME_ORDER):
        m = re.search(rf"<a:{key}>(.*?)</a:{key}>", xml, re.S)
        if not m:
            continue
        inner = m.group(1)
        c = re.search(r'srgbClr val="([0-9A-Fa-f]{6})"', inner) or \
            re.search(r'lastClr="([0-9A-Fa-f]{6})"', inner)
        if c:
            colors[i] = c.group(1).upper()
    return colors


class FastBook:
    """一个 xlsx 的轻量只读视图。风格/主题/共享串懒加载并缓存。"""

    def __init__(self, path: str | Path):
        self.path = Path(path)
        self.zf = zipfile.ZipFile(self.path)
        self._names = set(self.zf.namelist())
        self._sheets: list[tuple[str, str]] = []       # (name, member path)
        self._states: list[str] = []                   # visible / hidden / veryHidden
        self._shared: list[str] | None = None
        self._styles: Styles | None = None
        self._theme: list[str] | None = None
        self._load_workbook()

    # -------------------------------------------------- 包结构
    def _load_workbook(self) -> None:
        import xml.etree.ElementTree as ET
        wb = ET.fromstring(self.zf.read("xl/workbook.xml"))
        rels = {}
        if "xl/_rels/workbook.xml.rels" in self._names:
            rroot = ET.fromstring(self.zf.read("xl/_rels/workbook.xml.rels"))
            for r in rroot.findall(f"{_REL_NS}Relationship"):
                target = r.get("Target") or ""
                target = target.lstrip("/")
                if not target.startswith("xl/"):
                    target = "xl/" + target
                rels[r.get("Id")] = target
        rid_key = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
        for s in wb.iter(f"{NS}sheet"):
            target = rels.get(s.get(rid_key) or "")
            if not target or target not in self._names:
                continue
            self._sheets.append((s.get("name") or "", target))
            # state 缺省即 visible；hidden / veryHidden 都要报出来，
            # 因为"看不见的表"恰恰常是上年度底稿所在（真跑时踩过）
            self._states.append(s.get("state") or "visible")

    @property
    def sheet_names(self) -> list[str]:
        return [n for n, _ in self._sheets]

    def sheets_meta(self) -> list[dict]:
        """只来自 workbook.xml 的事实：名字、目标部件、可见性。不读任何 sheet XML。"""
        return [{"index": i, "name": n, "member": p, "state": s}
                for i, ((n, p), s) in enumerate(zip(self._sheets, self._states), 1)]

    def sheet_index(self, name: str) -> int:
        return self.sheet_names.index(name) + 1

    def sheet(self, name: str) -> "FastSheet":
        for n, p in self._sheets:
            if n == name:
                return FastSheet(self, n, p)
        raise KeyError(name)

    # -------------------------------------------------- 懒加载
    def theme(self) -> list[str]:
        if self._theme is None:
            self._theme = _read_theme(self.zf)
        return self._theme

    def styles(self) -> Styles:
        if self._styles is None:
            xml = self.zf.read("xl/styles.xml") if "xl/styles.xml" in self._names else b"<x/>"
            self._styles = Styles(xml, self.theme())
        return self._styles

    def shared_strings(self) -> list[str]:
        if self._shared is not None:
            return self._shared
        name = next((n for n in self._names if n.startswith("xl/sharedStrings")), None)
        if not name:
            self._shared = []
            return self._shared
        import xml.etree.ElementTree as ET
        root = ET.fromstring(self.zf.read(name))
        out: list[str] = []
        for si in root.findall(f"{NS}si"):
            parts = [t.text or "" for t in si.iter(f"{NS}t")]
            out.append("".join(parts))
        self._shared = out
        return out

    def close(self) -> None:
        try:
            self.zf.close()
        except Exception:
            pass

    def __enter__(self):
        return self

    def __exit__(self, *exc):
        self.close()


# ---------------------------------------------------------------- sheet

_CELL = re.compile(rb"<c\b([^>]*?)(?:/>|>(.*?)</c>)", re.S)
_ROW = re.compile(rb"<row\b([^>]*?)(?:/>|>(.*?)</row>)", re.S)
_ROW_TAG_ONLY = re.compile(rb"<row\b([^>]*?)/?>")
# 只取 ref 里的列字母：`<c r="AR12"` 里的 AR
_CELL_REF = re.compile(rb'<c\b[^>]*?\br="([A-Z]{1,3})\d+"')
# 有值的格才会出现这三种标签（共享串/数字/公式都带 <v> 或 <f>，内联串带 <is>）。
_VALUE_TOKEN = re.compile(rb"<(?:v|f|is)(?:[ >/])")
_TAG_ATTR = re.compile(rb'([A-Za-z_][\w.:-]*)="([^"]*)"')
_V = re.compile(rb"<v>(.*?)</v>", re.S)
_INNER = re.compile(rb"<t\b[^>]*>(.*?)</t>", re.S)


def _attr_dict(raw: bytes) -> dict[str, str]:
    return {k.decode(): v.decode("utf-8", "replace") for k, v in _TAG_ATTR.findall(raw)}


_C_ATTR = re.compile(rb'(?:^|\s)(r|t|s)="([^"]*)"')


def _cell_attrs(raw: bytes) -> tuple[bytes | None, str, int]:
    """从 <c ...> 的属性串里只取需要的三样：ref / 类型 / 样式下标。

    整串属性通常有 1~4 个键值，这里只抓 r/t/s，省掉给每格建 dict、连键名
    一起 decode 的开销（50 万格下这是几百毫秒）。
    """
    ref = None
    t = "n"
    style = 0
    for k, v in _C_ATTR.findall(raw):
        if k == b"r":
            ref = v
        elif k == b"t":
            t = v.decode()
        else:
            try:
                style = int(v)
            except ValueError:
                style = 0
    return ref, t, style


def _col_of(ref: bytes) -> int:
    """b"AB12" -> 28。只数前导字母，不碰行号（行号来自 <row r="N">）。"""
    c = 0
    for ch in ref:
        if 65 <= ch <= 90:            # A-Z
            c = c * 26 + ch - 64
        elif 97 <= ch <= 122:         # a-z
            c = c * 26 + ch - 96
        else:
            break
    return c


class FastSheet:
    def __init__(self, book: FastBook, name: str, member: str):
        self.book = book
        self.name = name
        self.member = member
        self._scan_cache: dict[tuple, dict] = {}
        self._blob: bytes | None = None
        self._size: tuple[int, int] | None = None
        self._content: tuple[int, int] | None = None
        self._extent: tuple[int, int] | None = None
        self._content_rows: tuple[int, int] | None = None

    def size_fast(self, head_bytes: int = 512 * 1024) -> tuple[int, int]:
        """只要 used range (max_row, max_col)，不物化任何单元格。

        为"盘点 30 张表"这个场景设计：`<dimension>` 几乎总在文件最前面，
        读到前 512KB 就能回答。没有该标签时才把流读完（尾部留 2MB 取最大行号），
        全程峰值内存 2.5MB，不碰 MAX_SHEET_XML 上限。
        """
        if self._size is not None:
            return self._size

        with self.book.zf.open(self.member) as f:
            head = f.read(head_bytes)
            got = self._dimension_tag(head)
            if got and got[0] and got[1]:
                self._size = got
                return self._size
            tail = head[-TAIL_KEEP:]
            while True:
                chunk = f.read(1 << 20)
                if not chunk:
                    break
                tail = (tail + chunk)[-TAIL_KEEP:]

        self._size = self._dimension(head, tail)
        return self._size

    # ------------------------------------------------------------ 单次解压
    def _data(self) -> bytes:
        if self._blob is None:
            info = self.book.zf.getinfo(self.member)
            if info.file_size > MAX_SHEET_XML:
                raise ValueError(
                    f"工作表 XML 解压后 {info.file_size / 1e6:.0f} MB，超过快速读取上限"
                    f"（{MAX_SHEET_XML // 1024 // 1024} MB）。快速路径会把整张 sheet 一次"
                    "解压进内存，region 只限定解析范围，不能降低加载量；这条快读路径不处理"
                    "超限整表。xl_sql 对超限工作表会自动改走流式回退（需随包 xl_stream），"
                    "xl_read 可用值/公式读法流式取小区域；xl_look 的真 Excel 回退可用 "
                    "engine=\"com\"。")
            self._blob = self.book.zf.read(self.member)
        return self._blob

    def geometry(self, r1: int, r2: int) -> dict:
        """行高/隐藏/列宽/合并/整表尺寸——不含单元格内容。

        只扫 <row> 标签、不看 <c>，所以"要看第 500 页"这种请求付的是
        标签扫描的钱，不是 50 万个单元格的钱。
        """
        key = ("geom", r1, r2)
        if key in self._scan_cache:
            return self._scan_cache[key]

        data = self._data()
        head, tail = data[:HEAD_KEEP], data[-TAIL_KEEP:]
        max_row, max_col = self._dimension(head, tail)
        default_w, default_h = self._defaults(head)
        result = {
            "max_row": max_row, "max_col": max_col,
            "default_col_width": default_w, "default_row_height": default_h,
            "cols": self._cols(head),
            "merges": self._merges(tail),
            "rows": self._row_meta(data, r1, r2),
        }
        self._scan_cache[key] = result
        return result

    def cells(self, r1: int, r2: int) -> dict[tuple[int, int], Cell]:
        """只解析 r1..r2 这几行的单元格。"""
        key = ("cells", r1, r2)
        if key in self._scan_cache:
            return self._scan_cache[key]
        data = self._data()
        out = self._parse_cells(data, r1, r2)
        self._scan_cache[key] = out
        return out

    def iter_cells(self, r1: int, r2: int, chunk_rows: int = 20000):
        """按行分块产出 (起行, 止行, cells)。

        全表扫描**不能**用 cells()：50 万行会一次性造出 500 万个 Cell 对象
        （实测约 1.2 GB），而且每一块都会留在 _scan_cache 里永不释放。
        这里按块解析、用完即弃，峰值内存只等于一块。

        块与块之间把字节游标顺着传下去（`start=pos`），而不是每块都从文件
        开头重新找 `<row>`。后者是 O(块数的平方)：50 万行分 25 块时，
        光定位就要重扫 325 次前缀，实测把 16 秒变成 134 秒。
        """
        data = self._data()
        pos = self._row_offset(data, r1)
        if pos is None:
            return
        row = r1
        while row <= r2:
            end = min(row + chunk_rows - 1, r2)
            nxt = self._row_offset(data, end + 1, start=pos)
            win = data[pos: nxt if nxt is not None else len(data)]
            yield row, end, self._parse_window(win, row, end)
            if nxt is None:
                return
            pos = nxt
            row = end + 1

    def scan(self, r1: int, r2: int) -> dict:
        """一次拿全（几何 + 单元格）。老接口，给小表和图省事用。"""
        out = dict(self.geometry(r1, r2))
        out["cells"] = self.cells(r1, r2)
        return out

    @staticmethod
    def _dimension_tag(head: bytes) -> tuple[int, int] | None:
        """只认 `<dimension ref="...">` 标签，**不做退路**。

        必须和 `_dimension` 分开：退路只在已读出的窗口里找，窗口之外的
        行号是看不见的。盘点时如果拿退路结果当准，5 万行的表会被报成
        前 512KB 里能看到的那个行号（实测 1113 行）。
        """
        m = re.search(rb'<dimension\b[^>]*ref="([^"]+)"', head)
        if not m:
            return None
        ref = m.group(1).decode()
        try:
            if ":" in ref:
                a, b = ref.split(":")
                ra, ca = split_ref(a)
                rb_, cb = split_ref(b)
                return max(ra, rb_), max(ca, cb)
            return split_ref(ref)
        except ValueError:
            return None

    def extent(self) -> tuple[int, int]:
        """used range：`<dimension>` 与窗口内实际扫到的取大。

        比 `geometry(1,1)` 便宜：不扫行高、列宽、合并，也不建逐行元信息。
        只要"这张表多大"就问它，要画图才用 geometry。
        """
        if self._extent is not None:
            return self._extent
        data = self._data()
        self._extent = self._dimension(data[:HEAD_KEEP], data[-TAIL_KEEP:])
        return self._extent

    def content_extent(self) -> tuple[int, int]:
        """真实内容的最右列 / 最下行：只看真的出现过的 `<row>` 和 `<c>`。

        为什么不采信 `<dimension>`：导出工具和"整行刷底色"会把 used range
        撑到 XFD，而真实内容往往只有十几列。977×16366 这种数字是物理事实，
        但拿它去圈区域就是被格式垃圾牵着走——实测已经踩过两次：

        - `xl_read` 不给 region 时会读回 16366 列空值；
        - `xl_find` 因为 977×16366 超过单表上限，**把整张表跳过不扫**，
          回答"没找到"而其实没看。

        代价是一次完整解压（100MB XML 约 0.1s），所以只在可疑时调用：
        `xl_sheets` 仅在列数超过 CONTENT_CHECK_COLS 时才付这笔钱。
        """
        if self._content is not None:
            return self._content
        data = self._data()
        self._content = self._observed(data[:HEAD_KEEP], data[-TAIL_KEEP:])
        return self._content

    def content_rows(self) -> tuple[int, int]:
        """真正有值的最后一行 + 有值的行数（只看 <v>/<f>/<is> 落在哪个 <row>）。

        给被整列格式撑到 1,048,576 行的表用：`<row>` 标签有 100 万个，其中
        99.98% 是只有样式、没有值的空行（实测「占比核对」209 行数据被撑成
        1048576 行）。`content_extent()` 只按标签算，回答不了"实际到第几行"。

        不解析单元格：从每个值标签往回找最近的 `<row>`，同一行的只计一次。
        """
        if self._content_rows is not None:
            return self._content_rows
        data = self._data()
        rows: set[int] = set()
        last_start = -1
        for m in _VALUE_TOKEN.finditer(data):
            pos = m.start()
            start = data.rfind(b"<row", 0, pos)
            if start < 0 or start == last_start:
                continue
            last_start = start
            end = data.find(b">", start, min(len(data), start + 400))
            head = data[start: end if end >= 0 else start + 400]
            rm = re.search(rb'\br="(\d+)"', head)
            if rm:
                rows.add(int(rm.group(1)))
        self._content_rows = (max(rows) if rows else 0, len(rows))
        return self._content_rows

    @staticmethod
    def _observed(head: bytes, tail: bytes = b"") -> tuple[int, int]:
        """窗口内实际出现过的最大行号 / 最大列号（不掺 `<dimension>`）。"""
        max_r = 0
        for piece in (tail, head):
            for mm in _ROW_TAG_ONLY.finditer(piece):
                a = _attr_dict(mm.group(1))
                raw = a.get("r")
                if raw and raw.isdigit():
                    max_r = max(max_r, int(raw))
        max_c = 0
        for piece in (tail, head):
            for mm in _CELL_REF.finditer(piece):
                try:
                    max_c = max(max_c, col_index(mm.group(1).decode()))
                except (ValueError, KeyError):
                    continue
        return max_r, max_c

    @staticmethod
    def _dimension(head: bytes, tail: bytes = b"") -> tuple[int, int]:
        """整表 used range。

        `<dimension>` 是可选标签，openpyxl 在部分写入路径下不写它，
        不少业务系统的导出工具也不写。没有它时不能返回 (0,0)——
        那样 `xl_overview` 会以为整表只有 A1 一个格。退路是从 row 标签
        取最大行号、从单元格 ref 取最大列号（都在已读出的窗口里，不额外解压）。

        标签**存在时也不能全信**：第三方导出工具把 ref 写成 "A1" 是常见毛病，
        采信它等于告诉调用方"这张表只有一格里"——而 region 是可选参数，
        默认路径就会踩。所以标签只当下界：`max(标签, 窗口内实际扫到的)`。
        取 max 而不是直接对比，还有一个原因：5 万行的表在只读窗口里只能看到
        1113 行，若拿窗口值当准就会把大表报小（这个坑 v0.1 踩过）。
        """
        got = FastSheet._dimension_tag(head)
        max_r, max_c = FastSheet._observed(head, tail)

        if got:
            return max(got[0], max_r), max(got[1], max_c)
        return max_r, max_c

    @staticmethod
    def _defaults(head: bytes) -> tuple[float, float]:
        w, h = 8.43, 15.0
        m = re.search(rb"<sheetFormatPr\b([^>]*)/?>", head)
        if m:
            a = _attr_dict(m.group(1))
            w = float(a.get("baseColWidth") or a.get("defaultColWidth") or 8.43)
            if a.get("defaultColWidth"):
                w = float(a["defaultColWidth"])
            h = float(a.get("defaultRowHeight") or 15.0)
        return w, h

    @staticmethod
    def _cols(head: bytes) -> dict[int, tuple[float, bool]]:
        """{列号: (宽度, 是否隐藏)}；只覆盖显式声明过 <col> 的列。"""
        out: dict[int, tuple[float, bool]] = {}
        for m in re.finditer(rb"<col\b([^>]*)/?>", head):
            a = _attr_dict(m.group(1))
            try:
                lo = int(a.get("min", "0"))
                hi = int(a.get("max", str(lo)))
            except ValueError:
                continue
            w = float(a.get("width") or 8.43)
            hidden = a.get("hidden") in ("1", "true")
            for c in range(lo, min(hi, lo + 2000) + 1):
                out[c] = (w, hidden)
        return out

    @staticmethod
    def _merges(tail: bytes) -> list[tuple[int, int, int, int]]:
        out = []
        for m in re.finditer(rb'<mergeCell\b[^>]*ref="([A-Z]+\d+):([A-Z]+\d+)"', tail):
            try:
                r1, c1 = split_ref(m.group(1).decode())
                r2, c2 = split_ref(m.group(2).decode())
            except ValueError:
                continue
            out.append((r1, c1, r2, c2))
        return out

    def _row_meta(self, data: bytes, r1: int, r2: int) -> dict:
        """只扫 <row> 标签，拿到行高/隐藏/行级样式。到 r2 就停。"""
        rows: dict[int, dict] = {}
        auto_r = 1
        for m in _ROW_TAG_ONLY.finditer(data):
            a = _attr_dict(m.group(1))
            try:
                r = int(a["r"]) if "r" in a else auto_r
            except ValueError:
                r = auto_r
            auto_r = r + 1
            if r > r2:
                break
            if r < r1:
                continue
            rows[r] = {
                "height": float(a["ht"]) if "ht" in a else None,
                "hidden": a.get("hidden") in ("1", "true"),
                "style": int(a["s"]) if a.get("s", "").isdigit() else 0,
            }
        return rows

    def _parse_cells(self, data: bytes, r1: int, r2: int) -> dict[tuple[int, int], Cell]:
        """切出 r1..r2 的字节窗口，只解析这一段的 <c>。"""
        s = self._row_offset(data, r1)
        if s is None:
            return {}
        e = self._row_offset(data, r2 + 1, start=s)
        return self._parse_window(data[s: e if e is not None else len(data)], r1, r2)

    def _parse_window(self, win: bytes, r1: int, r2: int) -> dict[tuple[int, int], Cell]:
        """解析一段已经切好的字节窗口。

        两处刻意的取舍，都是为了别把时间花在"本来就已经知道"的东西上：

        1. **行号取自 <row r="N">，不再从每格的 r="J23456" 里再解析一遍。**
           OOXML 里格子的行号必须落在它所在的 <row> 内，重复解析等于
           对 50 万格各做一次 strip+upper+正则+int，实测占全表解析的四成。
        2. **列号只数前导字母，不碰行号。** `J23456` -> 10 只需要看前两个字节。
        """
        cells: dict[tuple[int, int], Cell] = {}
        shared = self.book.shared_strings() if b't="s"' in win else []
        auto_r = r1
        find_cells = _CELL.finditer
        take_attrs = _cell_attrs

        for m in _ROW.finditer(win):
            a = _attr_dict(m.group(1))
            try:
                r = int(a["r"]) if "r" in a else auto_r
            except ValueError:
                r = auto_r
            auto_r = r + 1
            if r > r2:
                break
            body = m.group(2)
            if not body or r < r1:
                continue
            prev_c = 0
            for cm in find_cells(body):
                ref, t, style = take_attrs(cm.group(1))
                c = _col_of(ref) if ref is not None else prev_c + 1
                if c <= 0:
                    continue
                prev_c = c
                cells[(r, c)] = self._cell(r, c, t, style, cm.group(2) or b"", shared)
        return cells

    @staticmethod
    def _row_offset(data: bytes, target: int, start: int = 0) -> int | None:
        """按 <row r="N"> 定位字节偏移；r 属性缺失时按顺序计数。"""
        pos = start
        seq = 1
        while True:
            i = data.find(b"<row", pos)
            if i < 0:
                return None
            m = _TAG_ATTR.search(data, i, i + 400)
            r = None
            if m and m.group(1) == b"r":
                try:
                    r = int(m.group(2))
                except ValueError:
                    r = None
            if r is None:
                r = seq
            if r >= target:
                return i
            seq = r + 1
            pos = i + 4

    def _cell(self, r: int, c: int, t: str, style: int, body: bytes,
              shared: list[str]) -> Cell:
        vm = _V.search(body)
        if vm is None:
            raw = None
        else:
            vb = vm.group(1)
            # 中文常被写成数字字符引用（&#215; 这种），不 unescape 会原样显示。
            # 但绝大多数格子没有 &，先判一次能省掉 50 万次 unescape 调用。
            text = vb.decode("utf-8", "replace")
            raw = html.unescape(text) if "&" in text else text
        is_formula = b"<f" in body

        if t == "s":
            try:
                idx = int(raw) if raw is not None else -1
            except ValueError:
                idx = -1
            val = shared[idx] if 0 <= idx < len(shared) else ""
            return Cell(r, c, val, "str", is_formula, style)
        if t == "inlineStr":
            text = "".join(p.decode("utf-8", "replace") for p in _INNER.findall(body))
            return Cell(r, c, html.unescape(text) if "&" in text else text,
                        "str", is_formula, style)
        if t == "str":
            return Cell(r, c, raw or "", "str", is_formula, style)
        if t == "b":
            return Cell(r, c, raw, "bool", is_formula, style)
        if t == "e":
            return Cell(r, c, raw, "err", is_formula, style)
        return Cell(r, c, raw, "num" if raw is not None else "empty", is_formula, style)

    # ------------------------------------------------------------ API
    def xf(self, style_idx: int) -> Xf:
        xfs = self.book.styles().xfs
        return xfs[style_idx] if 0 <= style_idx < len(xfs) else Xf()
