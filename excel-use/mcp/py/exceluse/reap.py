# -*- coding: utf-8 -*-
"""reap：收拾 COM 自动化留下的孤儿表格进程。

背景（这台机器实测）：`Excel.Application` 被注册到了 WPS 的 et.exe，
`LocalServer32` 里写的是 8.3 短路径 + `/Automation`。COM 每次自动化都会拉起
一个 et.exe，而 WPS 在 /Automation 模式下 `Quit` 之后进程并不退出——
一轮操作留一个，跑一下午能攒十几个，既占内存，屏幕上也会时不时冒窗口。

判据（试过两种，只有这条可靠）：
  ✅ 命令行含 `/automation`，且程序路径是注册表里那条 8.3 短路径（WPSOFF~1\\...）
  ❌ 靠父进程判断 —— 不可用。WPS 把这些进程挂到自己的常驻启动器下，
     原始父进程退出后 PID 会被系统复用，"父进程还活着"于是变成假阳性。

不带 /automation 的一律不动：那是用户自己双击打开的文档。
"""
from __future__ import annotations

import json
import subprocess

CREATE_NO_WINDOW = 0x08000000

_QUERY = (
    "Get-CimInstance Win32_Process | "
    "Select-Object ProcessId,ParentProcessId,Name,CommandLine | "
    "ConvertTo-Json -Compress"
)


def _cim() -> list[dict]:
    # 编码必须显式给：PowerShell 在管道下按系统代码页（本机是 GBK）输出，
    # 默认按 UTF-8 解会抛 UnicodeDecodeError，表现是"一个都没找到"。
    out = subprocess.run(["powershell", "-NoProfile", "-Command", _QUERY],
                         capture_output=True, text=True, encoding="mbcs",
                         errors="replace", timeout=90,
                         creationflags=CREATE_NO_WINDOW)
    rows = json.loads(out.stdout or "[]")
    return rows if isinstance(rows, list) else [rows]


def find_automation(rows: list[dict] | None = None) -> list[dict]:
    rows = _cim() if rows is None else rows
    hits = []
    for r in rows:
        name = (r.get("Name") or "").lower()
        cmd = (r.get("CommandLine") or "").lower()
        if name not in ("et.exe", "excel.exe"):
            continue
        if "/automation" not in cmd:
            continue
        hits.append(r)
    return hits


def reap_orphans(dry_run: bool = False, keep: set[int] | None = None) -> dict:
    """结束所有自动化表格进程。keep 里的 pid 不动（留给还活着的常驻后端）。"""
    keep = keep or set()
    try:
        targets = [r for r in find_automation() if r["ProcessId"] not in keep]
    except Exception as exc:
        return {"error": f"{type(exc).__name__}: {exc}", "killed": []}

    pids = [r["ProcessId"] for r in targets]
    if not dry_run:
        for pid in pids:
            subprocess.run(["taskkill", "/PID", str(pid), "/F"],
                           capture_output=True, creationflags=CREATE_NO_WINDOW)
    return {"killed": pids, "dry_run": dry_run, "kept": sorted(keep)}
