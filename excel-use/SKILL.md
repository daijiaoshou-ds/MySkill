---
name: excel-use
display_name: Excel Use｜Excel 工作簿工具包
version: 1.1.0
description: 用 Excel Use MCP 工具（11 个 xl_*）处理本地 Excel 工作簿（.xlsx/.xlsm/.xls/.xlsb）：盘点表结构、带坐标看图、精确读值/公式/样式、SQL 汇总、按操作写入、真 Excel 重算、回读校验、格式转换与跨表找值。附带可直接安装的 stdio MCP 服务；如果当前 harness 里还没有 excel-use 工具，先按本技能把它接入，再调用工具。Use for local Excel workbook tasks; includes a bundled stdio MCP server and wiring guide.
---

# Excel Use

把本地 Excel 工作簿当成真实底稿处理：11 个 `xl_*` 工具由随包的 stdio MCP 服务 `excel-use` 提供。
工具只提供可核对的物理事实（带坐标的图、精确值/公式、样式批注、结构诊断、回读断言），布局与业务判断交给模型。

## 它能帮什么

下面只是能力地图，**不规定任务里的调用顺序或固定流程**；用不用、用哪个、怎么组合，由模型根据具体工作簿与任务自行决定。
各工具的参数、返回和报错以随包 MCP 服务提供的 schema / 描述为准。

| 工具 | 能做什么 |
|---|---|
| `xl_sheets` | 盘点工作簿：表名、行列、隐藏表、真实内容范围 |
| `xl_align` | 多表列路径对齐诊断、发现同名异义与目标缺口 |
| `xl_look` | 把区域渲染成带行列标尺的图片（PNG，MCP 内联 image block）观察布局；`whole=true` 出缩略图 |
| `xl_read` | 读值 / 公式 / 两者 / `profile` 列形态 / `headers` 表头摊平 / `styles` 样式批注；支持 `targets` 批量 |
| `xl_formulas` | 列公式原文与公式模式体检 |
| `xl_sql` | 一条 SQL 扫全表：汇总、分组、筛选；超大表自动流式并建缓存 |
| `xl_write` | 按 `ops` 写入：值、公式、插删行/列、`add_sheet`、样式；可选 `recalc` 顺手重算 |
| `xl_recalc` | 用本机真 Excel/WPS 全量重算并把缓存值落盘（openpyxl 写完公式本身没有结果） |
| `xl_check` | 回读缓存值做断言、错误值扫描、列宽溢出检查 |
| `xl_convert` | 把 `.xls` / `.xlsb` / `.xlsm` 等另存为 `.xlsx` |
| `xl_find` | 跨文件找某个值/文字落在哪些格（只列候选，不下结论） |

一些工具事实，供自行取舍：

- `xl_read`（值读法）、`xl_sql`、`xl_check` 读的是文件里的缓存值；公式未被表格引擎算过时可能没有结果。`xl_recalc` 负责调真引擎重算。
- `xl_look` 返回内联 PNG；客户端不支持 image block 时仍会收到含完整行列坐标与分页信息的文字部分，也可改用 `xl_read`。
- `xl_recalc`、`xl_convert` 需要 Windows 上装了 Microsoft Excel 或 WPS；其余 9 个工具不依赖 COM。
- `xl_sql` 每次只查当前 sheet，只允许只读 SELECT/WITH；单表 XML 解压后超过 512MiB 会自动走流式回退，普通表仍走快路径。
- `.xls` / `.xlsb` 不能直接进入读取链路，需要先转 `.xlsx`；带宏工作簿可读，但保存为 `.xlsx` 会失去宏。

## 先确认工具在当前 harness 是否可用

- 看当前 harness 的工具列表或搜索工具：名字可能是 `xl_sheets`，也可能带前缀（如 `mcp__excel-use__xl_sheets`）。
  若 harness 把 MCP 工具放在延迟/搜索层后面（如 WorkBuddy 的 `ToolSearch` → `DeferExecuteTool`），
  搜 `excel-use` 或具体工具名；搜到工具名就说明可用。
- 已有工具时直接按当前任务取用，不必执行任何固定开场步骤。
- 搜不到工具，才说明当前 harness 还没接上 `excel-use`，按下文接入；不要因此断定 Excel 只能靠手写脚本。

## 当前 harness 还没有工具时

本技能自带完整服务端：`<本技能目录>/mcp/mcp_server.py`（连同 `py/exceluse/` 实现、超限大表的流式小工具与 Rust 源码）。
**不需要克隆仓库或 pip 安装 `exceluse` 本身；仍需要 Python 3.10+ 及第三方库 `openpyxl`、`Pillow`。**

1. **检查依赖**：`python -c "import openpyxl, PIL"`；缺了安装：`python -m pip install openpyxl pillow`（可先问用户用哪个 Python）。
2. **以 stdio MCP 服务注册**，名字 `excel-use`：`command` 给 Python 绝对路径；
   `args` 给 `["<技能目录绝对路径>/mcp/mcp_server.py"]`；`env` 建议 `{"PYTHONIOENCODING": "utf-8"}`，需固定相对路径基准再加 `EXCELUSE_ROOT`。
3. **按当前 harness 自己的方式写配置**：先查它的 MCP 文档或帮助命令，不凭记忆照搬别的客户端。
   依赖检查、握手自检、常见客户端样例、接入后校验与排障见 `references/INSTALL.md`；需要接入时先读它。
4. **权限与生效**：改用户级/全局配置前，先展示新增内容并征得用户同意，保留已有 server 不覆盖。
   写入后由用户重启客户端或新开会话（WorkBuddy 还需在连接器管理里信任 `excel-use`），再确认能搜到/调用 11 个 `xl_*`。
5. harness 完全不支持 stdio MCP 时如实告知，不要假称工具已可用；可改用支持 MCP 的客户端，或按参考文档手工起服务。

## 说明

- 文件路径给**绝对路径**最稳；相对路径按 MCP 服务进程 cwd 解析，不确定时可用 `EXCELUSE_ROOT` 固定基准。
- 工具只给事实不替模型做业务判断：表头、小计、列义、颜色含义等由模型结合具体任务决定。
