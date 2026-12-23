# Excel Use · MCP 版

把 xlsx 接成 MCP 工具，任何支持 MCP 的客户端都能用。**不做结构识别**——表格结构无法
穷举，识别交给模型的视觉，工具只提供观察手段和手脚。

## 依赖

Python 3.10+，两个库：

```
pip install openpyxl pillow
```

不需要虚拟环境。`python mcp_server.py` 能起就说明依赖齐了。

`xl_sql` 遇到 sheet XML 解压后超过512MiB的超大表时，会自动使用随包的 Windows x64
小工具 `py/exceluse/bin/win-x64/xl_stream.exe` 做流式读表（已随包，不需要安装 Rust）；
普通表不启动它。其它平台可用随包的 `native/xl_stream/` 源码自行构建（见其中 README），
或用 `EXCELUSE_STREAM_BIN` 指定；缺失时会明确报错。

## 配置

### WorkBuddy

`~/.workbuddy/mcp.json`：

```json
{
  "mcpServers": {
    "excel-use": {
      "command": "<python 绝对路径>",
      "args": ["<本目录>/mcp_server.py"],
      "env": { "PYTHONIOENCODING": "utf-8" }
    }
  }
}
```

写完不会自动生效：要在连接器管理里找到 `excel-use` 点「信任」，然后**新开会话**。
同目录下的 `mcp.json.example` 可直接改路径用。

### Claude Desktop

同一段 JSON 放进 `claude_desktop_config.json` 的 `mcpServers`，重启客户端。

### opencode

键名是 `mcp` 不是 `mcpServers`，`command` 是数组：

```json
{
  "$schema": "https://opencode.ai/config.json",
  "mcp": {
    "excel-use": {
      "type": "local",
      "command": ["<python>", "<本目录>/mcp_server.py"],
      "environment": { "PYTHONIOENCODING": "utf-8" },
      "enabled": true
    }
  }
}
```

## 十一个工具

`tools/list` 直接列出 11 个工具（没有加载器、不依赖 `notifications/tools/list_changed`）：

`xl_sheets`（盘点）/ `xl_align`（多容器对齐诊断）/ `xl_look`（看，`whole=true` 出缩略图）/
`xl_read` / `xl_sql` / `xl_formulas`（取）/ `xl_write`（写）/ `xl_recalc`（算）/
`xl_check`（验）/ `xl_convert`（`.xls` → xlsx）/ `xl_find`（找值）。

`xl_look` / `xl_read` / `xl_sql` / `xl_formulas` / `xl_recalc` 都接受 `targets` 数组：
一次给多个目标，返回按序编号，某项失败不影响其余。N 次往返压成 1 次。

`initialize.instructions` 直接给完整用法（含相对路径基准）。WorkBuddy 里这些工具藏在
`ToolSearch` → `DeferExecuteTool` 后面，入口说明由可移植的 `excel-use` skill 承担
（`skill/excel-use/` → `dist/skill/excel-use/`）：skill 包自带一份本目录的 `mcp/` 服务端，
别的 harness 只拿 skill 目录也能按 `references/INSTALL.md` 接入；本机安装见
`python build_dist.py --install-skill`（装到 `~/.workbuddy/skills/excel-use/`）。

## 三条使用约定

- **文件一律给绝对路径。** 相对路径按服务进程的 cwd 解析，而 cwd 由客户端决定，
  通常不是你会话所在的目录。要固定基准就设环境变量 `EXCELUSE_ROOT`。
- **`.xls` / `.xlsb` 先 `xl_convert`。** 读取链路只认 OOXML。
- **重算才有值。** openpyxl 写完公式，文件里没有结果，`xl_recalc` 之后 `xl_check`
  才读得到数。

## 自检

```bash
echo '{"jsonrpc":"2.0","id":1,"method":"initialize","params":{"protocolVersion":"2024-11-05","capabilities":{},"clientInfo":{"name":"t","version":"0"}}}' \
  | python mcp_server.py
```

应当立刻吐出一行 JSON，含 `serverInfo` 与 `instructions`。没吐就是 Python 路径错或依赖缺。
