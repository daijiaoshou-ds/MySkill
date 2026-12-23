# -*- coding: utf-8 -*-
"""表格引擎的 COM 桥：因为不保证有 pywin32，用脚本宿主 + VBScript 驱动。

注意：这里说的"表格引擎"不一定是 Microsoft Excel。`Excel.Application` 这个
ProgID 会被 WPS 抢注（本机就是），所以 CreateObject 起来的是 et.exe。
两个后果写在 README「本机的一个坑」里：几何常数是在它身上量的；
它的 Quit 不结束进程，会留残留（见 reap.py）。

两个能力：
  render(items)  -> 把若干区域渲染成 PNG（含每块的自然尺寸，单位：point）
  recalc(path)   -> 全量重算并落盘（原地）

注意：VBS 脚本与工作簿一律走纯 ASCII 路径（%TEMP%\\exceluse）。
中文路径经脚本宿主传参会因 ANSI/UTF-8 错位而失败，这是实测踩过的坑。
"""
from __future__ import annotations

import json
import os
import pathlib
import shutil
import subprocess
import tempfile
import time

# 所有"从 Python 拉起控制台程序"的地方都要带这个标志，否则用户屏幕上会闪黑框
CREATE_NO_WINDOW = 0x08000000

VBS_RENDER = r'''
Option Explicit
' Render ranges of a workbook to PNG files, one chart object per range.
Dim fso, ts, s, parts, filePath, outDir, xl, wb, logTs, ws, rng, co, ok

Set fso = CreateObject("Scripting.FileSystemObject")
Set ts = fso.OpenTextFile(WScript.Arguments(0), 1)
Do Until ts.AtEndOfStream
  s = ts.ReadLine
  If Left(s, 5) = "FILE " Then filePath = Mid(s, 6)
  If Left(s, 7) = "OUTDIR " Then outDir = Mid(s, 8)
Loop
ts.Close

Set xl = CreateObject("Excel.Application")
xl.Visible = False
xl.DisplayAlerts = False
xl.ScreenUpdating = False
Set wb = xl.Workbooks.Open(filePath, 0, True)
Set logTs = fso.CreateTextFile(fso.BuildPath(outDir, "render.log"), True)

Set ts = fso.OpenTextFile(WScript.Arguments(0), 1)
Do Until ts.AtEndOfStream
  s = ts.ReadLine
  If Left(s, 5) = "ITEM " Then
    parts = Split(Mid(s, 6), vbTab)
    ok = "OK"
    On Error Resume Next
    Set ws = wb.Worksheets(CInt(parts(0)))
    If Err.Number <> 0 Then ok = "ERR_SHEET:" & Err.Description
    Err.Clear
    If ok = "OK" Then
      Set rng = ws.Range(parts(1))
      If Err.Number <> 0 Then ok = "ERR_RANGE:" & Err.Description
      Err.Clear
    End If
    If ok = "OK" Then
      rng.CopyPicture 1, 2
      If Err.Number <> 0 Then ok = "ERR_COPY:" & Err.Description
      Err.Clear
    End If
    If ok = "OK" Then
      Set co = ws.ChartObjects.Add(0, 0, rng.Width, rng.Height)
      If Err.Number <> 0 Then ok = "ERR_CHART:" & Err.Description
      Err.Clear
    End If
    If ok = "OK" Then
      co.Chart.Paste
      If Err.Number <> 0 Then ok = "ERR_PASTE:" & Err.Description
      Err.Clear
    End If
    If ok = "OK" Then
      co.Chart.Export fso.BuildPath(outDir, parts(2)), "PNG"
      If Err.Number <> 0 Then ok = "ERR_EXPORT:" & Err.Description
      Err.Clear
    End If
    On Error GoTo 0
    If ok = "OK" Then
      logTs.WriteLine "OK" & vbTab & parts(2) & vbTab & CStr(rng.Width) & vbTab & CStr(rng.Height)
    Else
      logTs.WriteLine "ERR" & vbTab & parts(2) & vbTab & ok
    End If
    If Not co Is Nothing Then
      On Error Resume Next
      co.Delete
      On Error GoTo 0
      Set co = Nothing
    End If
    Set rng = Nothing
    Set ws = Nothing
  End If
Loop
ts.Close
logTs.Close
wb.Close False
xl.Quit
WScript.Echo "DONE"
'''

VBS_RECALC = r'''
Option Explicit
Dim xl, wb
Set xl = CreateObject("Excel.Application")
On Error Resume Next
If Err.Number <> 0 Then
  WScript.Echo "ERR_CREATE: " & Err.Description
  WScript.Quit 2
End If
On Error GoTo 0

xl.Visible = False
xl.DisplayAlerts = False
xl.AskToUpdateLinks = False
xl.EnableEvents = False

On Error Resume Next
Set wb = xl.Workbooks.Open(WScript.Arguments(0), 0, False)
If Err.Number <> 0 Then
  WScript.Echo "ERR_OPEN: " & Err.Description
  xl.Quit
  WScript.Quit 3
End If
xl.CalculateFull
wb.Save
If Err.Number <> 0 Then
  WScript.Echo "ERR_SAVE: " & Err.Description
  wb.Close False
  xl.Quit
  WScript.Quit 4
End If
On Error GoTo 0
wb.Close True
xl.Quit
WScript.Echo "DONE"
'''


class ComError(RuntimeError):
    pass


def available() -> bool:
    return os.name == "nt" and shutil.which("cscript") is not None


def workdir() -> pathlib.Path:
    """每次调用一个独立目录。

    以前这里是全局固定的 %TEMP%\\exceluse：stage.xlsx / task.vbs / spec.txt / out/
    都是同一个名字，而 agent 会并行发工具调用——两个 xl_look 同时进来，后一个的
    rmtree(out) 会把前一个刚导出的 PNG 删掉，或者两者抢同一份 stage.xlsx。
    改成 run-<pid> 后每个 Python 进程各占一间房，互不可见。
    """
    root = pathlib.Path(tempfile.gettempdir()) / "exceluse"
    d = root / f"run-{os.getpid()}"
    d.mkdir(parents=True, exist_ok=True)
    _sweep(root, keep=d)
    return d


def _sweep(root: pathlib.Path, keep: pathlib.Path, max_age_h: int = 24) -> None:
    """清掉过期调用目录。当前这个不碰；删不掉（被 Excel 占着）就跳过。"""
    cutoff = time.time() - max_age_h * 3600
    try:
        children = list(root.iterdir())
    except OSError:
        return
    for child in children:
        if child == keep or not child.name.startswith("run-"):
            continue
        try:
            if child.is_dir() and child.stat().st_mtime < cutoff:
                shutil.rmtree(child, ignore_errors=True)
        except OSError:
            pass


def _stage(src: pathlib.Path, name: str = "stage.xlsx") -> pathlib.Path:
    """把目标工作簿复制到纯 ASCII 临时路径，规避 cscript 的中文参数问题。"""
    d = workdir()
    dst = d / name
    shutil.copyfile(src, dst)
    return dst


def _run_vbs(code: str, args: list[str], timeout: int = 180) -> str:
    d = workdir()
    script = d / "task.vbs"
    script.write_text(code, encoding="ascii")
    cmd = ["cscript", "//nologo", str(script)] + args
    try:
        # CREATE_NO_WINDOW：脚本宿主是控制台程序，父进程万一没有控制台
        # （被 DETACHED 起来、或宿主用无窗口方式拉起的），系统就会给它新开一个
        # 控制台窗口——用户屏幕上就是一闪而过的黑框。这个标志让它跑在无窗口环境里，
        # 标准输出照样能通过管道拿回来。
        proc = subprocess.run(cmd, capture_output=True, text=True,
                              encoding="mbcs", errors="replace", timeout=timeout,
                              creationflags=CREATE_NO_WINDOW)
    except subprocess.TimeoutExpired as exc:
        raise ComError(f"cscript timed out after {timeout}s") from exc
    out = (proc.stdout or "") + (proc.stderr or "")
    if "DONE" not in out:
        raise ComError(out.strip()[:800] or f"cscript exit {proc.returncode}")
    return out


def render(items: list[dict]) -> list[dict]:
    """items: [{"file": Path, "sheet_index": int, "region": "A1:F40", "png": "p1.png"}]

    用 sheet_index（1 基）而不是 sheet 名字：VBS 的 spec 必须能写成纯 ASCII，
    而中文工作簿的 sheet 名天然是非 ASCII，写不进去。索引没有这个问题。

    返回 [{"png","width_pt","height_pt"}]，顺序与输入一致。
    """
    if not items:
        return []
    if not available():
        raise ComError("Excel COM backend needs Windows + cscript")

    d = workdir()
    outdir = d / "out"
    if outdir.exists():
        shutil.rmtree(outdir)
    outdir.mkdir(parents=True)

    staged = _stage(pathlib.Path(items[0]["file"]))
    spec = d / "spec.txt"
    lines = [f"FILE {staged}", f"OUTDIR {outdir}"]
    for it in items:
        lines.append(f"ITEM {it['sheet_index']}\t{it['region']}\t{it['png']}")
    spec.write_text("\n".join(lines) + "\n", encoding="ascii")

    _run_vbs(VBS_RENDER, [str(spec)])

    log = (outdir / "render.log").read_text(encoding="mbcs", errors="replace")
    results = []
    for line in log.splitlines():
        parts = line.split("\t")
        if parts[0] == "OK" and len(parts) >= 4:
            results.append({"png": parts[1], "width_pt": float(parts[2]),
                            "height_pt": float(parts[3]), "path": str(outdir / parts[1])})
        elif parts[0] == "ERR":
            raise ComError(f"{parts[1]}: {parts[2] if len(parts) > 2 else '?'}")
    if len(results) != len(items):
        raise ComError(f"expected {len(items)} renders, got {len(results)}")
    return results


def recalc(path: pathlib.Path) -> dict:
    """用真 Excel 全量重算并原地写回（经由 ASCII 暂存副本往返）。

    优先走常驻后端（`exceld`）：Excel 只启动一次，之后再算就是 0.1s 级；
    拿不到常驻后端时退回一次性起 Excel（4~5s），功能不受影响。
    """
    if not available():
        raise ComError("Excel COM backend needs Windows + cscript")
    path = pathlib.Path(path)
    staged = _stage(path, name=f"recalc_{os.getpid()}.xlsx")
    started = time.perf_counter()

    engine = "com-oneshot"
    try:
        from . import bridge
        resp = bridge.request({"op": "recalc", "path": str(staged)})
        if resp and resp.get("ok"):
            engine = "exceld"
        elif resp:
            raise ComError(f"常驻后端报错：{resp.get('error')}")
    except ComError:
        raise
    except Exception:
        resp = None

    if engine != "exceld":
        _run_vbs(VBS_RECALC, [str(staged)])
    shutil.copyfile(staged, path)
    return {"engine": engine, "secs": round(time.perf_counter() - started, 2)}


def _main() -> int:
    """自检：python -m exceluse.com <file> <sheet> <region>"""
    import sys
    file, sheet, region = sys.argv[1], sys.argv[2], sys.argv[3]
    res = render([{"file": file, "sheet": sheet, "region": region, "png": "probe.png"}])
    print(json.dumps(res, ensure_ascii=False, indent=1))
    return 0


if __name__ == "__main__":
    raise SystemExit(_main())
