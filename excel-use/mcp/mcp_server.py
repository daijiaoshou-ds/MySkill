# -*- coding: utf-8 -*-
"""MCP 启动器：给客户端一个「填进配置就能用」的入口。

为什么要有这一层：
  MCP 配置里只能给 `command` + `args` + `env`。如果直接 `python -m exceluse.mcp`，
  就必须在 env 里手写 PYTHONPATH，换了机器/换了目录就失效，而且路径里的空格和
  中文很容易被写坏。启动器自己把 `py/` 塞进 sys.path，配置里只需要一个脚本路径。

  stdio 也必须在这里强制成 UTF-8：Windows 下 python 默认按 ACP(cp936) 编码
  stdout，中文 JSON 会被写成乱码字节，客户端只会报「响应不是 JSON」。

配置（Claude Desktop / WorkBuddy / 其它 MCP 客户端通用）：

  {
    "mcpServers": {
      "excel-use": {
        "command": "<你的 python.exe>",
        "args": ["<本文件绝对路径>"]
      }
    }
  }

相对路径默认按进程 cwd 解析；要固定工作目录就设环境变量 EXCELUSE_ROOT。
"""
import pathlib
import sys

HERE = pathlib.Path(__file__).resolve().parent
sys.path.insert(0, str(HERE / "py"))

for stream in (sys.stdin, sys.stdout):
    try:
        stream.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass

from exceluse.mcp import main  # noqa: E402  （必须先配好 sys.path 与编码）

if __name__ == "__main__":
    raise SystemExit(main())
