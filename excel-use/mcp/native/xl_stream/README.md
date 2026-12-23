# xl_stream

`xl_sql` 超大工作表回退专用的只读小工具，**不是第二套 SQL 引擎**。

- Rust / `calamine 0.39` 只做：按工作表名流式扫描单张 sheet，把带类型值按行写成私有二进制流。
- Python / [`streamq.py`](../../py/exceluse/streamq.py) 做：范围、表头、类型推断、清洗、SQLite 落盘缓存与 SQL。
- 仅当 sheet XML 解压后大于 `sheetfast.MAX_SHEET_XML`（512 MiB）才启动；普通表不依赖本目录或二进制。
- 不访问网络、不改原工作簿；输出写到调用方给的临时路径。目标机不需要安装 Rust 或 Cargo。

## 源码与产物

- `Cargo.toml` / `Cargo.lock`：锁定依赖，`calamine = "=0.39.0"`。
- `src/main.rs`：命令行和与业务无关的私有行流格式（见文件头注释，Python 端同步）。
- 随包二进制：`py/exceluse/bin/win-x64/xl_stream.exe`（Windows x64，release、LTO、strip，约 700 KiB）。

重新构建（需要 Rust ≥1.89；维护者/发版时做，普通使用者不需要）：

```powershell
cargo build --release --locked --offline --manifest-path native/xl_stream/Cargo.toml
Copy-Item native/xl_stream/target/release/xl_stream.exe py/exceluse/bin/win-x64/xl_stream.exe -Force
```

首次构建需要 Cargo 缓存或允许联网取 crates；本仓库开发机上已验证离线构建。
其它平台用同一份源码构建为 `py/exceluse/bin/<tag>/xl_stream`，或临时用
`EXCELUSE_STREAM_BIN=<绝对路径>` 指定。当前随包只提供 Windows x64；缺工具时 `xl_sql` 会明确报
“需要流式回退但找不到 xl_stream”，不会假装成功或回退成整表读入内存。

## 语义边界

`calamine` 是流式、低内存地给出类型化值（数字/日期序列/共享串/内联串/布尔/错误/公式缓存）。
日期用 `ExcelDateTime::as_f64()` 还原成原 Excel 序列值；数字在 Python 侧按规范十进制转回文本再
交给既有 `_to_number`。已用同一批 xlsx 验证：普通小表快路径与流式回退建出的 SQLite 全列逐格相同
（含金额文本、前导零/超长编号、日期、布尔、富文本内联串、错误值、公式缓存/无缓存、混型计数）。
WPS/Excel 对大数使用的大写科学计数法（如 TEXT 列里的 `5.3162023016283098E+17`），Rust 给
f64，Python 按 17 位有效数字还原为同形大写 E 记法，不展成失真的十进制整数。非规范尾零等其它
词法（例如 `<v>1.2300</v>` 且该列最终判为 TEXT）仍可能按数值规范成 `1.23`；这是类型化流与
原始字符串的已知剩余边界，不改变数值列的计算。显式 `header_row` 可以远晚于自动探测窗口，
Python 从该表头起预读样本，不拿自动探测的12行上界截断。

## 依赖

直接依赖 `calamine`（MIT）；其传递依赖及许可证标识可用 `cargo tree` 查看。主要传递依赖：
`zip`、`quick-xml`、`flate2`、`zlib-rs`、`encoding_rs`、`atoi_simd`、`byteorder`、`cfb`、`uuid`、
`indexmap`、`typed-path`、`windows-sys`、`serde`、`log` 等，均为 MIT / Apache-2.0 / BSD / Zlib
等宽松许可（详见各自 crate 元数据与许可证文件）。本项目自身 MIT，见仓库根 `LICENSE`。
