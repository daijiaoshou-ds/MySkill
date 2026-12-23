# -*- coding: utf-8 -*-
"""MCP 传输层：stdio JSON-RPC 2.0。工具层在 `toolset.py`。

为什么手写协议而不装 mcp SDK：
  测试环境要能零依赖跑起来——装不装得上 `mcp` 包不该成为「能不能测」的前提。
  stdio 传输就是「一行一条 JSON-RPC」，真正要实现的只有 initialize /
  tools/list / tools/call 三个方法，几十行，不值得为此引一个依赖树。

和 DSH 插件的关系：
  同一套 `toolset`，只换一层皮。这里把 image 块编码成 base64 内联返回
  （MCP 的 image content block），**图直接进模型上下文**；DSH 那边返回的是
  attachments.saveImage 的引用，由 harness 按模型路由降采样。这一条差异不小，
  所以图片的编码留在各自的前端，不进 toolset。

不再按需加载：
  MCP 这一版直接列出全部 11 个 `xl_*`，没有 `xl_load` 加载器，也不发
  `notifications/tools/list_changed`。WorkBuddy 里由 `excel-use` skill 的
  描述/正文承担「先看这里」的门面（客户端本来就把 MCP 工具藏在 ToolSearch
  后面，再加一层加载器只会多一次往返）；其它 MCP 客户端直接拿到 11 个工具。

stdout 是协议通道，任何 print 都会把 JSON 冲坏。所以工具执行期间把
sys.stdout 换成 stderr：万一底层有 print，只会变成噪音，不会截断协议。
"""
from __future__ import annotations

import base64
import json
import pathlib
import sys

from . import __version__
from .toolset import (SPECS, call as call_tool, friendly,
                      instructions_text)

PROTOCOL = "2024-11-05"
# 客户端握手时会带上自己支持的版本。只认自己那一版会被判「不兼容」，
# 而 tools/call 这个子集在所有已发布版本里是一样的，所以能对上就原样回。
KNOWN_PROTOCOLS = {"2024-11-05", "2025-03-26", "2025-06-18", "2025-11-25"}


def _text(s: str) -> dict:
    return {"type": "text", "text": str(s)}


def _inline(blocks: list[dict]) -> list[dict]:
    """image 块：path → 内联 base64（MCP 的表示法）。"""
    out = []
    for b in blocks:
        if b.get("type") == "image" and "path" in b:
            data = pathlib.Path(b["path"]).read_bytes()
            out.append({"type": "image", "mimeType": "image/png",
                        "data": base64.b64encode(data).decode("ascii")})
        else:
            out.append(b)
    return out


# ------------------------------------------------------------- JSON-RPC

class _StdoutGuard:
    """工具执行期间把 stdout 挪到 stderr。

    底层任何一句 print 都会把一条 JSON 切成两半，客户端只会看到「解析失败」，
    而且报错位置和真实原因隔得很远。宁可让那些输出变成 stderr 噪音。
    """

    def __enter__(self):
        self._saved = sys.stdout
        sys.stdout = sys.stderr
        return self

    def __exit__(self, *exc):
        sys.stdout = self._saved
        return False


def _write(obj: dict) -> None:
    sys.stdout.write(json.dumps(obj, ensure_ascii=False) + "\n")
    sys.stdout.flush()


def _result(mid, result: dict) -> None:
    _write({"jsonrpc": "2.0", "id": mid, "result": result})


def _error(mid, code: int, message: str) -> None:
    _write({"jsonrpc": "2.0", "id": mid, "error": {"code": code, "message": message}})


def _read_message(stream):
    """一行一条 JSON；也容忍 LSP 式的 Content-Length 头（老客户端会这么发）。"""
    while True:
        line = stream.readline()
        if not line:
            return None
        line = line.strip()
        if not line:
            continue
        if line.lower().startswith(b"content-length:"):
            n = int(line.split(b":", 1)[1])
            while True:
                h = stream.readline()
                if not h or h.strip() == b"":
                    break
            return json.loads(stream.read(n).decode("utf-8"))
        try:
            return json.loads(line.decode("utf-8"))
        except json.JSONDecodeError:
            continue                      # 坏行不该让整个服务退出


def _handle_call(mid, params: dict) -> None:
    name = params.get("name")
    args = params.get("arguments") or {}
    if not any(t["name"] == name for t in SPECS):
        _error(mid, -32602, f"未知工具：{name}")
        return
    try:
        with _StdoutGuard():
            content = _inline(call_tool(name, args))
        _result(mid, {"content": content, "isError": False})
    except Exception as exc:                     # 错误回给模型，别让它变成崩溃
        _result(mid, {"content": [_text(f"{name} 失败：{friendly(exc)}")], "isError": True})


def main() -> int:
    stream = sys.stdin.buffer
    while True:
        msg = _read_message(stream)
        if msg is None:
            return 0
        if not isinstance(msg, dict):
            continue
        method = msg.get("method")
        mid = msg.get("id")
        if mid is None:                          # 通知：不回应
            continue
        if method == "initialize":
            asked = (msg.get("params") or {}).get("protocolVersion")
            _result(mid, {
                "protocolVersion": asked if asked in KNOWN_PROTOCOLS else PROTOCOL,
                # 工具清单固定不随会话变化，不声明 listChanged。
                "capabilities": {"tools": {}},
                # 报真实包版本，不能写死。MCP 分发件由 build_dist.py 从当前源码生成，
                # 客户端/排障看到的版本必须与 package.json / __init__.py 一致。
                "serverInfo": {"name": "excel-use", "version": __version__},
                # 会读 instructions 的客户端直接拿到完整用法（含相对路径基准）。
                "instructions": instructions_text(),
            })
        elif method == "tools/list":
            _result(mid, {"tools": SPECS})
        elif method == "tools/call":
            _handle_call(mid, msg.get("params") or {})
        elif method == "ping":
            _result(mid, {})
        elif method in ("resources/list", "prompts/list"):
            # 本服务不提供资源/提示模板。有些客户端会无脑探一遍，
            # 回 -32601 会让它在 UI 上标「连接异常」，回空表才干净。
            _result(mid, {method.split("/")[0]: []})
        elif method == "resources/templates/list":
            # 键名是 resourceTemplates，不是 resources——规范里这两个列表的
            # result 结构不同。回错键客户端解出来是空对象，看着"没报错"，
            # 实际是它拿不到东西。
            _result(mid, {"resourceTemplates": []})
        else:
            _error(mid, -32601, f"不支持的方法：{method}")


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except KeyboardInterrupt:
        raise SystemExit(0)
