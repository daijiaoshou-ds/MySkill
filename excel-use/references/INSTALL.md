# 把随包 Excel Use MCP 服务接到当前 harness

本文件是 `excel-use` skill 的按需参考：只有当当前 harness 里搜不到 `excel-use` / `xl_*` 工具、需要接入 MCP 时才读。

## 0 包里有什么

```
<本技能目录>/
  SKILL.md
  references/INSTALL.md        ← 本文件
  mcp/
    mcp_server.py              ← 入口（会自行把 mcp/py 加入 sys.path 并强制 UTF-8 stdio）
    py/exceluse/               ← 工具实现（含随包流式小工具 py/exceluse/bin/win-x64/xl_stream.exe）
    native/xl_stream/          ← 超限大表流式工具的 Rust 源码（非 Windows 可自行构建）
```

只需要 Python + 两个库，不需要虚拟环境、不需要仓库：

```bash
<python> -c "import sys, openpyxl, PIL; print(sys.version); print(openpyxl.__version__)"
# 缺库时：
<python> -m pip install openpyxl pillow
```

要求 Python 3.10+。`xl_recalc` / `xl_convert` 额外需要本机 Windows 上装了 Microsoft Excel 或 WPS（COM）；没有它们时其余 9 个工具照常可用。

## 1 先本地自检服务本身

用**绝对路径**，从任意目录启动都应立刻吐一行 JSON：

```bash
echo '{"jsonrpc":"2.0","id":1,"method":"initialize","params":{"protocolVersion":"2024-11-05","capabilities":{},"clientInfo":{"name":"probe","version":"0"}}}' \
  | <python> "<技能目录>/mcp/mcp_server.py"
```

应当看到含 `serverInfo` 与 `instructions` 的 JSON 行。再确认 `tools/list` 有 11 个 `xl_*`（PowerShell 或 bash 均可；下面两行是 bash 写法）：

```bash
printf '%s\n' \
 '{"jsonrpc":"2.0","id":1,"method":"initialize","params":{"protocolVersion":"2024-11-05","capabilities":{},"clientInfo":{"name":"probe","version":"0"}}}' \
 '{"jsonrpc":"2.0","id":2,"method":"tools/list"}' \
 | <python> "<技能目录>/mcp/mcp_server.py"
```

## 2 通用注册三要素（所有支持 MCP 的 harness 都是这三样）

| 字段 | 值 |
|---|---|
| 传输 | stdio（本地子进程，非 HTTP/SSE） |
| command | Python 解释器的绝对路径（如 `C:/.../python.exe` 或 `/usr/bin/python3`） |
| args | `["<技能目录绝对路径>/mcp/mcp_server.py"]` |
| env（建议） | `{"PYTHONIOENCODING": "utf-8"}`；要固定相对路径基准加 `{"EXCELUSE_ROOT": "<工作目录>"}` |

- 路径含空格/中文时要正确转义引号；优先用正斜杠或 JSON 转义后的反斜杠。
- 不要用相对路径指 `mcp_server.py`；不同客户端的子进程 cwd 不同。
- 不要把 `munge`/`type` 等其它字段照抄：按当前 harness 文档的字段名写。

## 3 常见客户端的 MCP 配置样例

下面只核对过 **MCP 注册形状**；不等于每个客户端都会自动发现、调用本 skill，也不保证都支持 stdio 或内联图片。
目前入口触发只在 WorkBuddy 5.13.2 上做过验证。没有 skills 能力的客户端最多只能使用已手动接入的 MCP 工具，
不会看到 `SKILL.md` 里的工作规程。接入其它 harness 时，skill 放哪里、如何触发以它自己的文档为准。

### Claude Desktop

`claude_desktop_config.json`（`mcpServers` 键），加完重启：

```json
{
  "mcpServers": {
    "excel-use": {
      "command": "<python 绝对路径>",
      "args": ["<技能目录>/mcp/mcp_server.py"],
      "env": { "PYTHONIOENCODING": "utf-8" }
    }
  }
}
```

### WorkBuddy

`~/.workbuddy/mcp.json`：

```json
{
  "mcpServers": {
    "excel-use": {
      "command": "<python 绝对路径>",
      "args": ["<技能目录>/mcp/mcp_server.py"],
      "env": { "PYTHONIOENCODING": "utf-8" }
    }
  }
}
```

写完还需在连接器管理里找到 `excel-use` 点「信任 / Trust」，并**新开会话**。WorkBuddy 会把 MCP 工具放在延迟层：用 `ToolSearch` 搜 `excel-use` 或工具名，再用 `DeferExecuteTool` 调用（工具全名形如 `mcp__excel-use__xl_read`）。

### opencode

`opencode.json`（键是 `mcp`，`command` 是数组）：

```json
{
  "$schema": "https://opencode.ai/config.json",
  "mcp": {
    "excel-use": {
      "type": "local",
      "command": ["<python 绝对路径>", "<技能目录>/mcp/mcp_server.py"],
      "environment": { "PYTHONIOENCODING": "utf-8" },
      "enabled": true
    }
  }
}
```

### 其它 harness（Claude Code / Cursor / Codex / 自研客户端等）

**先查它自己的文档或 CLI 帮助**，不要背配置位置。常见做法：

- 有 MCP 管理命令：例如先跑 `<cli> mcp add --help`，再按其语法把 `command` 与 `mcp_server.py` 绝对路径加进去（名称 `excel-use`）。
- 用项目级或用户级 JSON/TOML 配置：按上面的通用三要素填；字段名可能是 `mcpServers` / `mcp` / `mcp_servers` 等，以它的文档为准。

**写配置前**：先展示要新增/修改的片段，问过用户再写；已有其它 server 时只追加 `excel-use`，不要覆盖整份配置；必要时先备份原文件。

## 4 接入后校验

1. 重启客户端 / 新开会话（旧会话的工具清单不会刷新）。
2. 确认 `excel-use` 服务已启动且无报错（看客户端的 MCP/连接器状态；需要时点信任/授权）。
3. 确认工具可见：应能看到或搜到 `xl_sheets`、`xl_look`、`xl_read`、`xl_sql`、`xl_write`、`xl_recalc`、`xl_check` 等 11 个（名字可能带 `mcp__excel-use__` 前缀；被延迟层隐藏时用工具搜索搜 `excel-use`）。
4. 通过一次初始化调用验证服务可用，例如对任意 .xlsx 调 `xl_sheets`。
5. 若工具没出现，先单独跑第 1 节的握手命令定位是服务/依赖问题还是客户端配置问题。

## 5 常见问题

- **响应不是 JSON / 中文乱码**：服务端已强制 UTF-8；若绕过了 `mcp_server.py` 启动，需要 env `PYTHONIOENCODING=utf-8`。
- **报「文件不存在」但文件在**：相对路径按服务进程 cwd 解析。要么传绝对路径，要么在 env 设 `EXCELUSE_ROOT`。报错会写出实际基准。
- **`xl_recalc` 卡住或失败**：首次拉起 COM 引擎约 5 秒；需要 Windows + Excel/WPS。`NOENGINE` 表示都没装，`OPENFAIL` 多为文件被占用或有密码。
- **看图看不到**：客户端需支持 MCP 的 image content block；不支持时文字部分仍含坐标和分页信息。
- **卸载**：从对应 harness 的配置里移除 `excel-use` 条目（以及 WorkBuddy 的信任记录），重启即可；本技能目录可整体删除。
