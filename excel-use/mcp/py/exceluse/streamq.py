# -*- coding: utf-8 -*-
"""超大工作表的 xl_sql 回退：小 Rust 工具流式读表，Python 建磁盘 SQLite。

只在单张 sheet XML 解压后超过 `MAX_SHEET_XML` 时由 `sqlq.query` 调用。
普通表继续走 FastSheet；这里不碰那条路。

职责边界：
  - Rust (`bin/<platform>/xl_stream[.exe]`) 只把工作表变成按行、带类型的原始值流，
    不决定表头、不推断类型、不认识 SQL / 业务。
  - Python 仍用 `sqlq` 的 `_clean_name/_to_number/_answer`、同一份建表 DDL、同一套
    `_row` / `_col_<字母>` / 重名规则；先把中间行流写成 SQLite 临时文件，完整后
    原子发布到 `sqlcache`。没有整张 XML、整表 Cell 或整库进内存。

中间行流是私有协议（`native/xl_stream/src/main.rs` 与这里同步改）：
  48 字节头：magic(8) version(u32) max_row(u32) max_col(u32) reserved(u32)
             cells_seen(u64) missing_formula(u64) rows_emitted(u64)
  重复行：row(u32, 1-based) payload_bytes(u32) entry_count(u16) entries...
  条目：  col0(u16) tag(u8)
          tag 0 = f64 little-endian；tag 1 = u32 字节数 + UTF-8；tag 2 = 公式无缓存值
  结尾：row=0(u32)。tag 2 让 Python 能沿用 formula_no_cache 提醒，不会把空格当0。
"""
from __future__ import annotations

import json
import math
import os
import pathlib
import platform
import sqlite3
import struct
import subprocess
import sys
import tempfile
import uuid

from . import profile as _pf
from . import sheetfast as _sf
from . import sqlcache as _cache

FORMAT_MAGIC = b"XLSTRM01"
FORMAT_VERSION = 1
HEADER = struct.Struct("<8sIIIIQQQ")
U32 = struct.Struct("<I")
U16 = struct.Struct("<H")
ENTRY = struct.Struct("<HB")
F64 = struct.Struct("<d")

TAG_NUMBER = 0
TAG_STRING = 1
TAG_NO_CACHE = 2

STREAM_BATCH_ROWS = 4096
SQLITE_CACHE_KIB = 32 * 1024


class StageMeta:
    __slots__ = ("max_row", "max_col", "cells_seen", "missing_formula", "rows_emitted")

    def __init__(self, max_row: int, max_col: int, cells_seen: int,
                 missing_formula: int, rows_emitted: int):
        self.max_row = max_row
        self.max_col = max_col
        self.cells_seen = cells_seen
        self.missing_formula = missing_formula
        self.rows_emitted = rows_emitted


def helper_path() -> pathlib.Path | None:
    """随包小工具的位置。`EXCELUSE_STREAM_BIN` 可覆盖（测试/自编译）。"""
    override = os.environ.get("EXCELUSE_STREAM_BIN")
    if override is not None:
        p = pathlib.Path(override)
        return p if override.strip() and p.is_file() else None
    if os.name == "nt":
        arch = platform.machine().lower()
        if arch not in ("amd64", "x86_64"):
            return None
        p = pathlib.Path(__file__).resolve().parent / "bin" / "win-x64" / "xl_stream.exe"
    elif sys.platform.startswith("linux"):
        arch = platform.machine().lower()
        tag = {"x86_64": "linux-x64", "amd64": "linux-x64", "aarch64": "linux-arm64"}.get(arch)
        if not tag:
            return None
        p = pathlib.Path(__file__).resolve().parent / "bin" / tag / "xl_stream"
    elif sys.platform == "darwin":
        arch = platform.machine().lower()
        tag = {"x86_64": "macos-x64", "arm64": "macos-arm64"}.get(arch)
        if not tag:
            return None
        p = pathlib.Path(__file__).resolve().parent / "bin" / tag / "xl_stream"
    else:
        return None
    return p if p.is_file() else None


def _missing_helper_message(size: int) -> str:
    return (
        f"工作表 XML 解压后 {size / 1e6:.0f} MB，超过快速读取上限"
        f"（{_sf.MAX_SHEET_XML // 1024 // 1024} MB），需要流式回退，但当前环境找不到"
        "随包的 xl_stream 小程序（仅随包提供 Windows x64；其它平台可从 native/xl_stream "
        "自行编译并用 EXCELUSE_STREAM_BIN 指定）。流式回退尚未开始，原文件没有被修改；"
        "可先用 xl_read 取小区域，或把整表计算交给本地只读流式脚本。"
    )


def _run_helper(fpath: pathlib.Path, sheet: str, stage: pathlib.Path, size: int) -> None:
    exe = helper_path()
    if exe is None:
        raise ValueError(_missing_helper_message(size))
    cmd = [str(exe), "--file", str(fpath), "--sheet", sheet, "--out", str(stage)]
    flags = getattr(subprocess, "CREATE_NO_WINDOW", 0) if os.name == "nt" else 0
    try:
        proc = subprocess.run(cmd, stdout=subprocess.DEVNULL, stderr=subprocess.PIPE,
                              creationflags=flags)
    except OSError as exc:
        raise ValueError(f"流式读取工具启动失败：{exc}。未改动原文件；请检查安装是否完整") from None
    if proc.returncode != 0:
        detail = (proc.stderr or b"").decode("utf-8", "replace").strip()
        if len(detail) > 500:
            detail = detail[:500] + "…"
        raise ValueError(
            f"流式读取失败（xl_stream 退出码 {proc.returncode}）：{detail or '无错误详情'}。"
            "原文件没有被修改；可先用 xl_read 取小区域，或检查文件/工作表名后重试")
    if not stage.is_file() or stage.stat().st_size < HEADER.size:
        raise ValueError("流式读取没有产出完整中间文件；原文件没有被修改，未写入查询缓存")


def _read_exact(f, n: int) -> bytes:
    b = f.read(n)
    if len(b) != n:
        raise ValueError("流式中间文件提前结束（不完整或已损坏）；原文件未被修改，可重试")
    return b


def read_meta(stage: pathlib.Path) -> StageMeta:
    with open(stage, "rb", buffering=1 << 20) as f:
        raw = _read_exact(f, HEADER.size)
    magic, version, max_row, max_col, reserved, cells, missing, rows = HEADER.unpack(raw)
    if magic != FORMAT_MAGIC or version != FORMAT_VERSION or reserved != 0:
        raise ValueError("xl_stream 中间文件版本不符：请重新安装匹配的插件包及随包小程序")
    return StageMeta(max_row, max_col, cells, missing, rows)


def _number_text(v: float) -> str:
    """f64 → 规范十进制串，再交给既有 `_to_number`/TEXT 规则，保持原路径语义。"""
    if not math.isfinite(v):
        return repr(v)
    if v == 0.0:
        return "0"
    if v.is_integer():
        # WPS/Excel 对很大的数值会用大写科学计数法保存原始缓存（例：
        # 5.3162023016283098E+17）。TEXT 列的旧路径保留这个原始串；若一律
        # str(int(v)) 会变成 531620230162830976，作为编号/文本比较时不再相等。
        if abs(v) >= 1e16:
            mantissa, exponent = format(v, ".16E").split("E")
            mantissa = mantissa.rstrip("0").rstrip(".")
            return f"{mantissa}E{exponent}"
        return str(int(v))
    return repr(v)


class StageReader:
    """顺序读行流；只保留当前行的目标区域值，内存与行数无关。"""

    def __init__(self, stage: pathlib.Path, meta: StageMeta,
                 r1: int, c1: int, r2: int, c2: int):
        self.f = open(stage, "rb", buffering=1 << 20)
        raw = _read_exact(self.f, HEADER.size)
        magic, version, max_row, max_col, reserved, cells, missing, rows = HEADER.unpack(raw)
        if magic != FORMAT_MAGIC or version != FORMAT_VERSION or reserved != 0:
            self.f.close()
            raise ValueError("xl_stream 中间文件版本不符：请重新安装匹配的插件包及随包小程序")
        self.meta = StageMeta(max_row, max_col, cells, missing, rows)
        self.r1, self.c1, self.r2, self.c2 = r1, c1, r2, c2
        self.ncols = c2 - c1 + 1
        self.seen_rows = 0

    def close(self) -> None:
        try:
            self.f.close()
        except OSError:
            pass

    def __enter__(self):
        return self

    def __exit__(self, *exc):
        self.close()
        return False

    def rows(self):
        f = self.f
        r1, c1, r2, c2, ncols = self.r1, self.c1, self.r2, self.c2, self.ncols
        read = f.read
        unpack_u32 = U32.unpack
        while True:
            row = unpack_u32(_read_exact(f, 4))[0]
            if row == 0:
                if self.seen_rows != self.meta.rows_emitted:
                    raise ValueError("流式中间文件行数与头部不一致；未写入查询缓存，可重试")
                return
            self.seen_rows += 1
            payload_len, count = struct.unpack("<IH", _read_exact(f, 6))
            payload = _read_exact(f, payload_len)
            vals = [None] * ncols if r1 <= row <= r2 else None
            missing = 0
            pos = 0
            unpack_entry_from = ENTRY.unpack_from
            unpack_f64_from = F64.unpack_from
            unpack_u32_from = U32.unpack_from
            for _ in range(count):
                col0, tag = unpack_entry_from(payload, pos)
                pos += 3
                col = col0 + 1
                if tag == TAG_NUMBER:
                    if vals is not None and c1 <= col <= c2:
                        # 先保留 f64：数值列直接给 _to_number（避免对千万个数字再做一次
                        # 字符串解析），只有最终判定为 TEXT 的列才转回十进制原样串。
                        vals[col - c1] = unpack_f64_from(payload, pos)[0]
                    pos += 8
                elif tag == TAG_STRING:
                    n = unpack_u32_from(payload, pos)[0]
                    pos += 4
                    if vals is not None and c1 <= col <= c2:
                        text = payload[pos:pos + n].decode("utf-8")
                        if text != "":
                            vals[col - c1] = text
                    pos += n
                elif tag == TAG_NO_CACHE:
                    if vals is not None and c1 <= col <= c2:
                        missing += 1
                else:
                    raise ValueError(f"xl_stream 中间文件含未知值类型 {tag}；版本不匹配或文件损坏")
            if pos != payload_len:
                raise ValueError("xl_stream 中间文件行长度不符；版本不匹配或文件损坏，未写入查询缓存")
            yield row, vals, missing


def _convert_row(rr: int, vals: list, numeric: list[bool], names: list[str],
                 cols_meta: list[dict], stats: dict) -> tuple | None:
    """与 sqlq 快路径逐条同规则；只是来源从 Cell.raw 换成解码后的原样字符串。"""
    from .sqlq import _to_number

    out = [rr]
    has = False
    for i, v in enumerate(vals):
        if v is not None and v != "":
            has = True
        if not numeric[i]:
            if isinstance(v, float):
                v = _number_text(v)
            out.append(v if v not in (None, "") else None)
            continue
        n = _to_number(v)
        if n is not None:
            out.append(n)
        elif v is None or (isinstance(v, str) and v.strip() in ("", "-", "—", "/", "N/A", "n/a", "NA")):
            out.append(None)
        else:
            # 数值列后段混入真文字：原样留成 TEXT 并计数，与快路径一致。
            out.append(v)
            stats["coerce_count"] += 1
            col = names[i]
            stats["coerce_by_col"][col] = stats["coerce_by_col"].get(col, 0) + 1
            stats["coerce_first"].setdefault(col, v)
    if not has:
        return None
    stats["kept_rows"] += 1
    for i, v in enumerate(out[1:]):
        if v is not None:
            cols_meta[i + 1]["non_empty"] += 1
    return tuple(out)


def _build_schema(con: sqlite3.Connection, names: list[str], numeric: list[bool], c1: int) -> str:
    ncols = len(names)
    letters = [_sf.col_letter(c1 + i) for i in range(ncols)]
    raw = [f'"_col_{L}"' for L in letters]
    decl = ", ".join(["_row INTEGER"] + [
        f"{raw[i]} {'' if numeric[i] else 'TEXT'}" for i in range(ncols)])
    con.execute(f"CREATE TABLE _raw ({decl})")
    sel = ["_row"]
    for i, nm in enumerate(names):
        sel.append(f'{raw[i]} AS "{str(nm).replace(chr(34), chr(34) * 2)}"')
        sel.append(f'{raw[i]} AS "_col_{letters[i]}"')
    con.execute(f"CREATE VIEW t AS SELECT {', '.join(sel)} FROM _raw")
    return f"INSERT INTO _raw VALUES ({','.join('?' * (ncols + 1))})"


def _prune_big_cache(d: pathlib.Path, keep: pathlib.Path) -> None:
    """大库自身就可能接近预算，不能沿用“少于40个文件就不查”的省扫描捷径。"""
    try:
        entries = list(d.glob("*.db"))
    except OSError:
        return
    sized = []
    for p in entries:
        try:
            st = p.stat()
            sized.append((st.st_mtime_ns, st.st_size, p))
        except OSError:
            continue
    total = sum(x[1] for x in sized)
    if total <= _cache.MAX_BYTES:
        return
    for _mt, sz, p in sorted(sized):
        if total <= _cache.MAX_BYTES:
            break
        if p == keep:
            continue
        try:
            p.unlink()
            total -= sz
        except OSError:
            continue


def _publish(tmp: pathlib.Path, key: str) -> str:
    """无 meta 的临时库已完成；提交 meta 后原子发布，失败绝不影响本次答案。"""
    d = tmp.parent
    dst = d / f"{key}.db"
    try:
        os.replace(tmp, dst)
    except OSError:
        # Windows 上另一个进程可能已发布同名完整库。缓存是可选加速，不因替换失败丢掉答案。
        try:
            tmp.unlink()
        except OSError:
            pass
        return "not_published"
    _cache.prune(d)
    _prune_big_cache(d, dst)
    return "published"


def query(file: pathlib.Path, sheet: str, stmt: str, header_row: int | None,
          region: str | None, limit: int, key: str | None,
          chunk_rows: int = 20000, xml_size: int | None = None) -> dict:
    """超限工作表的 xl_sql 实现入口；参数、返回与缓存语义同 sqlq.query。"""
    from . import sqlq as q

    if xml_size is None:
        with _sf.FastBook(file) as book:
            book.sheet(sheet)  # 保持“工作表不存在”的错误与快路径一致
            xml_size = book.zf.getinfo(book.sheet(sheet).member).file_size
    with tempfile.TemporaryDirectory(prefix="exceluse-stream-") as td:
        work = pathlib.Path(td)
        stage = work / "rows.bin"
        _run_helper(file, sheet, stage, xml_size)
        meta_src = read_meta(stage)
        raw_rows = max(meta_src.max_row, 1)
        raw_cols = max(meta_src.max_col, 1)
        if region:
            a, _, b = region.partition(":")
            r1, c1 = _sf.split_ref(a) if a else (1, 1)
            r2, c2 = _sf.split_ref(b) if b else (raw_rows, raw_cols)
        else:
            r1, c1, r2, c2 = 1, 1, raw_rows, raw_cols
        r1, c1 = max(r1, 1), max(c1, 1)
        r2, c2 = min(r2, raw_rows), min(c2, raw_cols)
        if r2 < r1 or c2 < c1:
            raise ValueError(f"region={region!r} 在流的实际范围 "
                             f"A1:{_sf.col_letter(raw_cols)}{raw_rows} 内为空；请检查区域")
        ncols = c2 - c1 + 1

        cache_dir = _cache.cache_dir()
        if key:
            try:
                cache_dir.mkdir(parents=True, exist_ok=True)
            except OSError:
                key = None
        build_path = (cache_dir / f"{key}.{os.getpid()}.{uuid.uuid4().hex[:10]}.tmp"
                      if key else work / "stream.db")
        con = sqlite3.connect(str(build_path))
        complete = False
        result = None
        try:
            con.execute("PRAGMA page_size=4096")
            con.execute("PRAGMA journal_mode=OFF")
            con.execute("PRAGMA synchronous=OFF")
            con.execute("PRAGMA locking_mode=EXCLUSIVE")
            con.execute(f"PRAGMA cache_size=-{SQLITE_CACHE_KIB}")
            con.execute("PRAGMA temp_store=FILE")
            stats = {"kept_rows": 0, "coerce_count": 0, "coerce_by_col": {}, "coerce_first": {}}
            no_cache = 0
            batch_rows = max(1, min(int(chunk_rows), STREAM_BATCH_ROWS))
            band_end = min(r2, r1 + _pf._HEADER_SCAN_LIMIT)
            if header_row:
                # 显式表头可能远在区域起点之后（审计表常从第1000行开始取）。
                # 这时只需预读表头及其后300行样本；不能拿自动探测的12行窗口
                # 当上界，否则表头在窗口外会全部变成「未命名」且整表误判成TEXT。
                if not (r1 <= header_row <= r2):
                    raise ValueError(f"header_row={header_row} 不在区域 {_sf.col_letter(c1)}{r1}:"
                                     f"{_sf.col_letter(c2)}{r2} 里")
                keep_from = header_row
                preload_end = min(r2, header_row + q.SAMPLE_ROWS)
            else:
                keep_from = r1
                preload_end = min(r2, band_end + q.SAMPLE_ROWS)
            buffered: dict[int, tuple] = {}
            insert = None
            batch: list[tuple] = []
            with StageReader(stage, meta_src, r1, c1, r2, c2) as reader:
                it = reader.rows()
                pending = None
                for item in it:
                    rr, vals, missing = item
                    if rr > preload_end:
                        pending = item
                        break
                    if rr >= keep_from:
                        buffered[rr] = (vals, missing)

                def at(rr: int, cc: int):
                    got = buffered.get(rr)
                    if got is None:
                        return None
                    x = got[0][cc - c1]
                    return None if x is None or x == "" else x

                if header_row:
                    hrow = header_row
                else:
                    det, _why = _pf._detect_header_rows(at, r1, band_end, c1, c2)
                    hrow = (r1 + det - 1) if det > 0 else r1
                if not (r1 <= hrow <= r2):
                    raise ValueError(f"header_row={hrow} 不在区域 {_sf.col_letter(c1)}{r1}:"
                                     f"{_sf.col_letter(c2)}{r2} 里")
                head = buffered.get(hrow)
                head_vals = head[0] if head else [None] * ncols
                used = {"_row"}
                names = [q._clean_name(
                    (_number_text(head_vals[c - c1]) if isinstance(head_vals[c - c1], float)
                     else head_vals[c - c1]), c - c1 + 1, used)
                         for c in range(c1, c2 + 1)]
                letters = [_sf.col_letter(c1 + i) for i in range(ncols)]

                data_r1 = hrow + 1
                sample_end = min(data_r1 + q.SAMPLE_ROWS - 1, r2)
                numeric: list[bool] = []
                for i in range(ncols):
                    vals = []
                    for rr in range(data_r1, sample_end + 1):
                        got = buffered.get(rr)
                        if got is not None and got[0][i] is not None:
                            vals.append(got[0][i])
                    hits = sum(1 for v in vals if q._to_number(v) is not None)
                    numeric.append(bool(vals) and hits >= max(1, int(len(vals) * 0.8)))

                cols_meta = [{"name": "_row", "type": "INTEGER", "non_empty": 0}]
                for i, name in enumerate(names):
                    cols_meta.append({"name": name, "col": letters[i],
                                      "type": "REAL" if numeric[i] else "TEXT", "non_empty": 0})
                insert = _build_schema(con, names, numeric, c1)
                def consume(item):
                    nonlocal no_cache
                    rr, vals, missing = item
                    if vals is None or rr < data_r1 or rr > r2:
                        return
                    no_cache += missing
                    row = _convert_row(rr, vals, numeric, names, cols_meta, stats)
                    if row is not None:
                        batch.append(row)
                        if len(batch) >= batch_rows:
                            con.executemany(insert, batch)
                            batch.clear()

                for rr in sorted(buffered):
                    if rr >= data_r1:
                        consume((rr, buffered[rr][0], buffered[rr][1]))
                if pending is not None:
                    consume(pending)
                for item in it:
                    if item[0] > r2:
                        break
                    consume(item)
            if batch:
                con.executemany(insert, batch)
                batch.clear()
            cols_meta[0]["non_empty"] = stats["kept_rows"]
            meta = {
                "cols_meta": cols_meta,
                "kept_rows": stats["kept_rows"],
                "no_cache": no_cache,
                "coerce_count": stats["coerce_count"],
                "coerce_by_column": stats["coerce_by_col"],
                "coerce_first": stats["coerce_first"],
                "hrow": hrow, "c1": c1, "c2": c2, "r2": r2,
                "cells": stats["kept_rows"] * ncols,
                "backend": "stream",
            }
            con.execute(f"CREATE TABLE {_cache.META_TABLE} (k TEXT PRIMARY KEY, v TEXT)")
            con.execute(f"INSERT INTO {_cache.META_TABLE} VALUES ('meta', ?)",
                        (json.dumps(meta, ensure_ascii=False),))
            con.commit()
            complete = True
            result = q._answer(con, meta, stmt, limit, file, sheet)
        finally:
            try:
                con.close()
            except sqlite3.Error:
                pass
            if key and complete:
                _publish(build_path, key)
            else:
                try:
                    build_path.unlink()
                except OSError:
                    pass
        return result
