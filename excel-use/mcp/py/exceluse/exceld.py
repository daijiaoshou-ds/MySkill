# -*- coding: utf-8 -*-
"""exceld：常驻的 Excel 后端。

问题：每次工具调用都新起一个 Excel（实测 4~5s），而一连串调用里真正需要
Excel 的只有"重算"这一步。开门的时间远大于干活的时间。

做法：一个常驻进程 + 一个常驻脚本宿主进程，宿主里握着一个活的 Excel。
外面用 127.0.0.1 的 TCP + JSON 行走协议，因为调用方是短命进程，必须共享。

为什么宿主用脚本宿主（Windows Script Host）而不是 pywin32：插件跑在 DSH 自带
的 Python 运行时里，装不装 pywin32 不由我们决定；脚本宿主是系统自带的，
哪台 Windows 都有，插件不改一行配置就能跑。

生命周期：空闲 IDLE_MAX 秒后自行退出（连带关掉 Excel），避免长期占着进程。
"""
from __future__ import annotations

import json
import os
import pathlib
import socket
import subprocess
import sys
import tempfile
import threading
import time

HOST = "cscript"
CREATE_NO_WINDOW = 0x08000000

IDLE_MAX = 600.0            # 空闲多久自杀
READY_TIMEOUT = 12.0        # 首个请求等 Excel 就绪的上限

VBS = r'''
Option Explicit
Dim line, xl, wb, path, ok
Set xl = CreateObject("Excel.Application")
xl.Visible = False
xl.DisplayAlerts = False
xl.AskToUpdateLinks = False
xl.EnableEvents = False
Do
  line = WScript.StdIn.ReadLine
  If IsEmpty(line) Or IsNull(line) Then Exit Do
  If line = "QUIT" Then Exit Do
  If line = "PING" Then WScript.Echo "PONG"
  If Left(line, 7) = "RECALC " Then
    path = Mid(line, 8)
    ok = "OK"
    On Error Resume Next
    Set wb = xl.Workbooks.Open(path, 0, False)
    If Err.Number <> 0 Then
      ok = "ERR open: " & Err.Description
      Err.Clear
    End If
    If ok = "OK" Then
      xl.CalculateFull
      wb.Save
      If Err.Number <> 0 Then
        ok = "ERR save: " & Err.Description
        Err.Clear
      End If
    End If
    If Not wb Is Nothing Then
      wb.Close False
      Set wb = Nothing
    End If
    On Error GoTo 0
    WScript.Echo ok
  End If
Loop
xl.Quit
Set xl = Nothing
WScript.Echo "BYE"
'''


def state_dir() -> pathlib.Path:
    d = pathlib.Path.home() / ".exceluse"
    d.mkdir(parents=True, exist_ok=True)
    return d


class Worker:
    """握着一个活 Excel 的脚本宿主进程。所有命令串行化。"""

    def __init__(self) -> None:
        self.lock = threading.Lock()
        vbs = state_dir() / "worker.vbs"
        vbs.write_text(VBS, encoding="ascii")
        self.proc = subprocess.Popen(
            [HOST, "//nologo", str(vbs)],
            stdin=subprocess.PIPE, stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
            text=True, encoding="mbcs", errors="replace", bufsize=1,
            creationflags=CREATE_NO_WINDOW, cwd=str(state_dir()),
        )
        self.first = True

    def ask(self, cmd: str) -> str:
        with self.lock:
            if self.proc.poll() is not None:
                raise RuntimeError("脚本宿主已退出")
            # Excel 的真实启动发生在第一次 COM 调用上，那一次要等 4s 左右
            timeout = READY_TIMEOUT if self.first else 120.0
            self.proc.stdin.write(cmd + "\n")
            self.proc.stdin.flush()
            deadline = time.time() + timeout
            line = ""
            while time.time() < deadline:
                line = self.proc.stdout.readline()
                if line:
                    break
            self.first = False
            if not line:
                raise RuntimeError(f"宿主无响应（>{timeout:.0f}s）")
            return line.strip()

    def close(self) -> None:
        try:
            self.proc.stdin.write("QUIT\n")
            self.proc.stdin.flush()
            self.proc.wait(timeout=15)
        except Exception:
            try:
                self.proc.kill()
            except Exception:
                pass


def _handle(worker: Worker, req: dict) -> dict:
    op = req.get("op")
    if op == "ping":
        # 探活只回答"我这个进程还在"，不能碰 worker：worker 的第一次调用要等
        # Excel 起来（约 4s），而调用方的探活超时只有 1.5s —— 走 worker 的话，
        # 一个刚启动、Excel 还没热的守护进程会被误判成死的。
        return {"ok": True, "excel_warm": not worker.first}
    if op == "warm":
        return {"ok": worker.ask("PING") == "PONG", "excel_warm": not worker.first}
    if op == "recalc":
        path = req.get("path")
        if not path:
            return {"ok": False, "error": "缺少 path"}
        started = time.perf_counter()
        msg = worker.ask(f"RECALC {path}")
        took = round(time.perf_counter() - started, 3)
        if msg.startswith("OK"):
            return {"ok": True, "secs": took}
        return {"ok": False, "error": msg, "secs": took}
    if op == "quit":
        return {"ok": True, "bye": True}
    return {"ok": False, "error": f"unknown op {op!r}"}


def main() -> int:
    sd = state_dir()
    (sd / "daemon.failed").unlink(missing_ok=True)
    worker = Worker()
    srv = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
    srv.bind(("127.0.0.1", 0))
    srv.listen(16)
    srv.settimeout(1.0)
    port = srv.getsockname()[1]

    (sd / "daemon.json").write_text(json.dumps(
        {"pid": os.getpid(), "port": port, "started": time.time()}), encoding="utf-8")

    last = time.time()
    stop = False
    try:
        while not stop:
            try:
                conn, _ = srv.accept()
            except socket.timeout:
                if time.time() - last > IDLE_MAX:
                    break
                continue
            last = time.time()
            with conn:
                conn.settimeout(180)
                buf = b""
                while not buf.endswith(b"\n"):
                    chunk = conn.recv(65536)
                    if not chunk:
                        break
                    buf += chunk
                try:
                    req = json.loads(buf.decode("utf-8") or "{}")
                    resp = _handle(worker, req)
                except Exception as exc:          # 任何异常都要回话，别让调用方干等
                    resp = {"ok": False, "error": f"{type(exc).__name__}: {exc}"}
                if resp.pop("bye", False):
                    stop = True
                try:
                    conn.sendall((json.dumps(resp, ensure_ascii=False) + "\n").encode("utf-8"))
                except OSError:
                    pass
    finally:
        worker.close()
        srv.close()
        (sd / "daemon.json").unlink(missing_ok=True)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
