# -*- coding: utf-8 -*-
"""bridge：短命进程与常驻 Excel 后端之间的那一层。

调用方每次工具调用都是一个新进程，所以状态必须放在进程外面：
  ~/.exceluse/daemon.json   守护进程的 pid / port
  ~/.exceluse/spawn.lock    防止并发调用各自拉起一个
  ~/.exceluse/daemon.failed 拉起失败的时间戳，5 分钟内不再重试（免得每次卡 8 秒）

拿不到守护进程一律返回 None，由调用方退回"一次性起 Excel"的老路——
常驻是加速手段，不是必需品，坏了不能把功能搞死。
"""
from __future__ import annotations

import json
import os
import pathlib
import socket
import subprocess
import sys
import time

CREATE_NO_WINDOW = 0x08000000
DETACHED_PROCESS = 0x00000008
CREATE_NEW_PROCESS_GROUP = 0x00000200
FAIL_BACKOFF = 60.0         # 拉起失败后冷却多久再试，别一坏就坏五分钟
SPAWN_WAIT = 15.0
LOCK_STALE = 20.0           # 锁超过这个岁数就当它是上一个进程被杀留下的


def _dir() -> pathlib.Path:
    d = pathlib.Path.home() / ".exceluse"
    d.mkdir(parents=True, exist_ok=True)
    return d


def _state_file() -> pathlib.Path:
    return _dir() / "daemon.json"


def state() -> dict | None:
    try:
        return json.loads(_state_file().read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return None


def _call(req: dict, timeout: float) -> dict | None:
    st = state()
    if not st:
        return None
    try:
        with socket.create_connection(("127.0.0.1", int(st["port"])), timeout=timeout) as s:
            s.sendall((json.dumps(req, ensure_ascii=False) + "\n").encode("utf-8"))
            buf = b""
            while not buf.endswith(b"\n"):
                chunk = s.recv(65536)
                if not chunk:
                    break
                buf += chunk
        return json.loads(buf.decode("utf-8")) if buf else None
    except (OSError, ValueError, KeyError):
        return None


def _recent_failure() -> bool:
    p = _dir() / "daemon.failed"
    try:
        return time.time() - p.stat().st_mtime < FAIL_BACKOFF
    except OSError:
        return False


def _mark_failure() -> None:
    try:
        (_dir() / "daemon.failed").write_text(str(time.time()), encoding="utf-8")
    except OSError:
        pass


def _spawn() -> None:
    """拉起守护进程。用 DETACHED_PROCESS 让它活过这次工具调用。"""
    py_root = str(pathlib.Path(__file__).resolve().parent.parent)
    log = open(_dir() / "daemon.log", "a", encoding="utf-8")
    env = dict(os.environ, PYTHONPATH=py_root, PYTHONIOENCODING="utf-8")
    subprocess.Popen(
        [sys.executable, "-m", "exceluse.exceld"],
        cwd=py_root, env=env,
        stdin=subprocess.DEVNULL, stdout=log, stderr=log,
        creationflags=DETACHED_PROCESS | CREATE_NEW_PROCESS_GROUP | CREATE_NO_WINDOW,
        close_fds=True,
    )


def _take_lock() -> bool:
    """抢建房锁。上一个抢锁的进程被杀掉会留下死锁，超过 LOCK_STALE 就接管。"""
    lock = _dir() / "spawn.lock"
    for attempt in (0, 1):
        try:
            fd = os.open(lock, os.O_CREAT | os.O_EXCL | os.O_WRONLY)
            os.close(fd)
            return True
        except FileExistsError:
            if attempt:
                return False
            try:
                if time.time() - lock.stat().st_mtime > LOCK_STALE:
                    lock.unlink(missing_ok=True)
            except OSError:
                return False
        except OSError:
            return False
    return False


def ping(timeout: float = 2.0) -> bool:
    """只问"现在有没有活着的后端"，不会顺手拉起一个。"""
    return bool(_call({"op": "ping"}, timeout))


def ensure() -> dict | None:
    """确保有活着的守护进程，返回其状态；不行就 None。"""
    if os.environ.get("DSH_EXCELUSE_DAEMON") == "0":
        # 逃生开关：某些环境里后台常驻进程会带来副作用（例如每次都拉起一个
        # 无窗口的 python，被安全软件拦或触发提示），设成 0 就全程走一次性启动。
        return None
    if _call({"op": "ping"}, 2.0):
        return state()
    # 连不上就是尸体：留着 json 只会让后面每次调用都白等一次连接超时
    _state_file().unlink(missing_ok=True)
    if _recent_failure():
        return None

    lock = _dir() / "spawn.lock"
    mine = _take_lock()

    try:
        if mine:
            _spawn()
        deadline = time.time() + SPAWN_WAIT
        while time.time() < deadline:
            time.sleep(0.15)
            if _call({"op": "ping"}, 2.0):
                # 探活成功就够了：Excel 还没热是第一次 recalc 自己的事
                (_dir() / "daemon.failed").unlink(missing_ok=True)
                return state()
        if mine:
            _mark_failure()
        return None
    finally:
        if mine:
            try:
                lock.unlink()
            except OSError:
                pass


def request(req: dict, timeout: float = 180.0) -> dict | None:
    """发给守护进程。第一次会多花 4s 左右让 Excel 在后台站起来。"""
    if ensure() is None:
        return None
    return _call(req, timeout)


def stop() -> bool:
    resp = _call({"op": "quit"}, 10)
    return bool(resp and resp.get("ok"))
