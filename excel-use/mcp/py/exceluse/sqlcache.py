# -*- coding: utf-8 -*-
"""xl_sql 的跨调用缓存：同一张表只解析、建库一次。

为什么需要它：DSH 每次工具调用起一个**短命** Python 进程（见 dsh.py），
进程内缓存一律作废。同一本台账连查三次，就是三次 openpyxl/sheetfast
重新解析 100 万格——实测 113,962 行 × 12 列的一次调用 7~9 秒，其中
5.4 秒花在解析上。把建好的 sqlite 文件按内容指纹落盘，第二、三次直接
查文件，是这一层唯一有效的缓存位置。

指纹＝(绝对路径, mtime_ns, 字节数, sheet, header_row, region, 版本号)。
mtime 或大小一变就换一个文件，所以"改过表还读到旧数"不会发生——
旧指纹的文件没人再引用，由 LRU 清理。

三个刻意的选择：

1. **只缓存建好的表，不缓存查询结果。** SQL 是调用方每次给的，缓存结果
   等于要按 SQL 再分一层键，而真正的开销在建表，不在执行。
2. **小表不落盘。** 建一次比读写一个文件还快，落盘只是给临时目录添垃圾。
3. **只读打开。** `mode=ro` 让并发的第二个进程不可能写坏别人的缓存；
   发现文件损坏（写到一半断电）就删掉重建，不让缓存变成错误来源。
"""
from __future__ import annotations

import hashlib
import json
import os
import pathlib
import sqlite3
import tempfile
import time

VERSION = 3                       # 解析/类型推断规则一改就要 +1，让旧缓存自然失效；3=流式晚表头/科学计数法TEXT对齐
DIR_NAME = "exceluse-sql"
MAX_BYTES = 512 * 1024 * 1024     # 缓存目录上限：超了按 mtime 从旧到新删
MIN_CELLS = 2_000                 # 小于这个规模的表不值得落盘
_KEEP = 40                        # 目录里少于这么多个文件就不扫
_STALE_TMP = 3600                 # 半途死掉的临时文件，一小时前的可以清

META_TABLE = "_meta"


def cache_dir() -> pathlib.Path:
    base = os.environ.get("EXCELUSE_CACHE_DIR") or tempfile.gettempdir()
    return pathlib.Path(base) / DIR_NAME


def cache_key(fpath: pathlib.Path, sheet: str,
              header_row=None, region: str | None = None) -> str | None:
    """按"这份文件＋这个区域"算指纹；文件读不到就不缓存。"""
    try:
        st = fpath.stat()
    except OSError:
        return None
    raw = "|".join([
        str(fpath.resolve()), str(st.st_mtime_ns), str(st.st_size),
        sheet,
        "" if header_row in (None, "", 0) else str(int(header_row)),
        (region or "").strip().upper(),
        f"v{VERSION}",
    ])
    return hashlib.sha1(raw.encode("utf-8")).hexdigest()


def _uri(p: pathlib.Path) -> str:
    return p.resolve().as_uri() + "?mode=ro"


def load(key: str | None):
    """返回 (连接, meta) 或 None。坏缓存直接丢掉，不抛。"""
    if not key:
        return None
    p = cache_dir() / f"{key}.db"
    if not p.exists():
        return None
    try:
        con = sqlite3.connect(_uri(p), uri=True)
        row = con.execute(
            f"SELECT v FROM {META_TABLE} WHERE k='meta'").fetchone()
        if not row:
            con.close()
            drop(key)
            return None
        meta = json.loads(row[0])
        # 用得到就更新 mtime：LRU 按"最后被用过"淘汰，不是按"最后被生成"
        try:
            os.utime(p, None)
        except OSError:
            pass
        return con, meta
    except (sqlite3.DatabaseError, OSError, ValueError):
        drop(key)
        return None


def store(key: str | None, con: sqlite3.Connection, meta: dict) -> None:
    """把内存库备份成文件。失败就当没缓存——绝不让它影响这次调用。"""
    if not key:
        return
    d = cache_dir()
    tmp = d / f"{key}.{os.getpid()}.tmp"
    try:
        d.mkdir(parents=True, exist_ok=True)
        con.execute(f"CREATE TABLE IF NOT EXISTS {META_TABLE} "
                    "(k TEXT PRIMARY KEY, v TEXT)")
        con.execute(f"INSERT OR REPLACE INTO {META_TABLE} VALUES ('meta', ?)",
                    (json.dumps(meta, ensure_ascii=False),))
        con.commit()
        dst = sqlite3.connect(str(tmp))
        try:
            con.backup(dst)
        finally:
            dst.close()
        os.replace(tmp, d / f"{key}.db")
    except (OSError, sqlite3.Error):
        try:
            tmp.unlink()
        except OSError:
            pass
        return
    prune(d)


def drop(key: str | None) -> None:
    if not key:
        return
    try:
        (cache_dir() / f"{key}.db").unlink()
    except OSError:
        pass


def prune(d: pathlib.Path | None = None) -> None:
    """目录超上限就按 mtime 从旧到新删；顺手清半途死掉的临时文件。"""
    d = d or cache_dir()
    try:
        entries = list(d.glob("*.db"))
    except OSError:
        return
    now = time.time()
    for tmp in d.glob("*.tmp"):
        try:
            if now - tmp.stat().st_mtime > _STALE_TMP:
                tmp.unlink()
        except OSError:
            pass
    if len(entries) < _KEEP:
        return
    sized = []
    for p in entries:
        try:
            st = p.stat()
            sized.append((st.st_mtime, st.st_size, p))
        except OSError:
            continue
    total = sum(s[1] for s in sized)
    if total <= MAX_BYTES:
        return
    sized.sort()
    for _mt, size, p in sized:
        if total <= MAX_BYTES:
            break
        try:
            p.unlink()
            total -= size
        except OSError:
            continue
