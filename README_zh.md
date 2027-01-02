# elixcee

[![CI](https://github.com/kent-tokyo/elixcee/actions/workflows/ci.yml/badge.svg)](https://github.com/kent-tokyo/elixcee/actions/workflows/ci.yml)
[![Docs](https://docs.rs/elixcee/badge.svg)](https://docs.rs/elixcee/1.11.0/elixcee/)
[![Version](https://img.shields.io/badge/version-1.11.0-blue.svg)](https://github.com/kent-tokyo/elixcee/releases/tag/v1.11.0)
[![codecov](https://codecov.io/gh/kent-tokyo/elixcee/graph/badge.svg)](https://codecov.io/gh/kent-tokyo/elixcee)
[![Ask DeepWiki](https://img.shields.io/badge/Ask-DeepWiki-blue)](https://deepwiki.com/kent-tokyo/elixcee)
[![Pure Rust](https://img.shields.io/badge/pure-Rust-orange?logo=rust)](docs/xlsx-architecture.md#pure-rust)

elixcee 是使用 Rust/Python 编写的无头 Excel 运行时。无需安装 Microsoft Excel，
即可编辑 `.xlsx`／`.xlsm`、重新计算受支持的公式，并运行或诊断数据处理 VBA。
项目也提供 CLI 和实验性的 JavaScript/WASM 包。

**引擎为纯 Rust。** Rust crate、CLI、MCP 服务器、Python 扩展和 WASM 模块
不编译也不捆绑任何 C/C++ 库，CI 会拒绝此类依赖。Python API 层由 Python 编写，
npm 包的读取、写入和数字格式化也使用同一套 Rust 代码，只有 API 层是 JavaScript。[详情与例外](docs/xlsx-architecture.md#pure-rust)

当前版本为 `1.11.0`。浏览器 playground 可体验区域选择、单元格编辑、格式、筛选、
表格、Chart 预览、透视汇总、工作表操作、公式重算以及受限的 VBA 执行与诊断。浏览器中的 VBA 仅支持受限的
数据处理子集，不保证任意 VBA 或原生 PivotTable 的编辑。

[English](README.md) | [日本語](README_ja.md) | **中文**

文档网站：<https://kent-tokyo.github.io/elixcee/>。[如何在没有 Excel 的环境中运行 VBA](docs/site/guides/run-vba-without-excel-zh.md)


Python 支持在 XLSX 与 Parquet、JSON Lines 之间转换表格。支持的类型和公式处理方式见[转换指南](docs/tabular-interchange.md)。Parquet 需要安装 `pip install "elixcee[parquet]"`。

## 从这里开始

1. [快速开始](docs/quickstart-zh.md) — 完成第一次工作簿操作。
2. [初学者教程](docs/tutorial-beginners-zh.md) — 学习编辑、公式和 VBA。
3. [浏览器 playground](https://kent-tokyo.github.io/elixcee/playground/) — 无需安装即可试用。

playground支持英语、日本語和简体中文切换。
本地开发说明见[playground文档](playground/README-zh.md)。

## 安装

```bash
pip install elixcee
```

CLI二进制文件可从[GitHub Releases](https://github.com/kent-tokyo/elixcee/releases)获取。

可复用的 Rust crate 包括 `elixcee`（原生/Python runtime）和
`elixcee-wasm`（浏览器/Node.js runtime bridge）。playground是独立的静态
Web应用：它把 WASM runtime 和 Excel风格界面组合在一起。
[elixcee-wasm API文档](https://docs.rs/elixcee-wasm)可单独查看。
浏览器／Node.js 的 JavaScript 包使用独立版本号，可通过
`npm install @elixcee/xlsx` 安装。
详见[crate/API边界](docs/crate-api-boundary.md)。

## Python

```python
import elixcee

vm = elixcee.load_workbook("input.xlsx")
vm.set_cell(1, 1, 10)              # 与 Excel 一样从 1 开始
vm.set_cell_formula(1, 2, "=A1*2")
vm.recalculate()
vm.run("""Sub Macro()
    Cells(1, 3).Value = Cells(1, 2).Value + 1
End Sub""", "Macro")
vm.save_workbook("output.xlsx")
```

要按日语版 Excel 的规则计算 `TEXT` 和 `DOLLAR`，请先调用
`vm.set_formula_locale("ja-JP")`，再执行 `vm.recalculate()`。
此设置仅应用于当前 VM，不会写入文件。也可以在载入时指定
`elixcee.load_workbook("input.xlsx", formula_locale="ja-JP")`，CLI 使用
`--formula-locale ja-JP`。默认值为 `en-US`。

对于 VBA 默认行为与 Excel 不同之处，可用 `vm.set_excel_compat(True)`（CLI 为 `--excel-compat`）
改为与 Excel 一致：赋给单元格的文本 `"10"` 会变成数字，字符串比较采用 Binary，
`TypeName(1)` 为 `Integer`。1.x 默认关闭，计划在 2.0 中默认启用。

Python API还支持范围、样式、表格、验证、撤销/重做、事件和流式读写。
从 openpyxl 迁移时，可使用 `import elixcee.openpyxl as openpyxl`，在同一引擎上使用 `wb["Sheet"]["A1"].value` 风格的 API（[迁移指南](docs/openpyxl-migration.md)）。pandas 用户可用 `elixcee.pandas.read_excel`/`to_excel` 替代 `pd.read_excel`/`df.to_excel`，无需 openpyxl（[指南](docs/pandas.md)）。
接口详情见[elixcee.pyi](elixcee.pyi)。

## 基准测试

ElixCee 1.11.0 在 Apple M4 上测试了一张包含数字和短文本的 XLSX 工作表，测试数据为 10 万行、10 列。

| API | 读取值（中位数） | 流式写入（中位数） |
|---|---:|---:|
| Rust | 0.025 秒 | 0.044 秒 |
| Python | 0.042 秒 | 0.182 秒 |

同一文件下，Rust 的 calamine 读取用时 0.166 秒，rust_xlsxwriter 写入用时 0.357 秒；Python 的 python-calamine 读取用时 0.376 秒，XlsxWriter 写入用时 2.119 秒。
重新计算 44,000 个公式用时 29 毫秒，1.10.0 为 573 毫秒。

[1.11.0 测试报告](docs/benchmarks/release-1.11.0-2027-01-02.md)包含与 Python、Rust、.NET、JavaScript、Java 各库及 LibreOffice 的对比、各项 VBA 操作的用时和内存占用，也列出了 elixcee 不占优势的方面，例如输出文件大小。
早期结果见[基准测试索引](docs/benchmarks/README.md)。

## CLI

```text
elixcee <file.bas>... <MacroName> --file input.xlsx --output result.xlsx
elixcee check <file.bas>... [--entry MacroName] [--json]
elixcee snapshot <workbook.xlsx|ods> [--json]
elixcee validate <workbook.xlsx> [--json]
elixcee repair <workbook.xlsx> [-o fixed.xlsx] [--json]
elixcee audit <workbook.xlsx> [--json]
elixcee diff <before.xlsx> <after.xlsx> [--json]
elixcee report <workbook.xlsm> [--verify] [--macro Name]... [--sequence] [--expect after.xlsm]
               [--excel-compat] [--html out.html] [--json]
elixcee report --directory <folder> [--verify] [--html out.html] [--json]
elixcee convert <input> <output>
elixcee diagnose <file.bas>... <MacroName> --file input.xlsx [--json]
elixcee test-workbook fixture.toml [--json]
```

`report` 判断工作簿能否脱离 Excel 运行，并列出阻碍因素（无法解析的宏、对话框、UserForm、不支持的函数等）。加上 `--verify` 会重新计算所有公式，并与 Excel 保存的值比较；`--macro` 在内存中运行宏，`--expect after.xlsm` 将结果与 Excel 的运行结果核对。原文件不会被修改。`--html` 输出便于非开发人员阅读的页面。

`audit` 查找与周围公式不一致的公式，以及混入公式列的手工数值；`diff` 列出两个工作簿在值、公式、格式和结构上的差异（见 [docs/audit.md](docs/audit.md)）。

`validate` 查找会导致 Excel 提示修复文件的结构问题（见 [docs/validate.md](docs/validate.md)）。`repair` 可修复损坏的文件（下载中断、ZIP 或 XML 损坏、引用丢失等），保存为新文件并列出所有改动（见 [docs/repair.md](docs/repair.md)）。自动化场景请使用 `--json`。输出契约见 [docs/agent-contract.md](docs/agent-contract.md)。

## MCP 服务器

`elixcee-mcp` 让 Claude 等 AI 助手通过 [Model Context Protocol](https://modelcontextprotocol.io) 打开工作簿、读写单元格和公式、重新计算、运行或检查 VBA 并保存。文件只能位于你允许的文件夹内，VBA 在 elixcee 的沙箱 VM 中运行。

```bash
claude mcp add elixcee -- uvx elixcee-mcp --root ~/Documents/Spreadsheets
```

`uvx` 由 [uv](https://docs.astral.sh/uv/) 提供。在 Claude Desktop 中，请打开最新 [`mcp-v…` 版本](https://github.com/kent-tokyo/elixcee/releases?q=mcp-v)里的 `elixcee-mcp.mcpb`。有 Rust 时也可以运行 `cargo install elixcee-mcp`。

它还能撤销编辑、列出改动并查找可能的公式错误。工具列表及其他客户端的配置见 [crates/elixcee-mcp](crates/elixcee-mcp/README.md)，与其他服务器的比较见 [excel-mcp-server 对比](docs/mcp-comparison.md)。

## 支持范围

支持常见数据处理 VBA（`If`、`For`、`Do`、数组、多工作表、`Range`／`Cells`等），
以及算术、查找、文本、逻辑、日期、统计、财务和动态数组公式。

这不是 Excel 桌面应用的完整替代品。UI 操作会被简化建模或跳过，每条被跳过的语句都会在运行结果中报告（`--fail-on-unsupported` 可将其改为错误）。
Chart／Drawing／Pivot 和公式兼容性属于有限支持；未建模的 OOXML 可能被保留、拒绝或丢失。
浏览器 playground 会在无法保证无损保留时拒绝外部链接、PivotTable／PivotCache、嵌入媒体、threaded comments、slicer 和 custom XML。

`Range("A" & n)`、`Cells(Rows.Count, "A").End(xlUp).Row`、`Offset`/`Resize`、`Range.Find`、`WorksheetFunction.VLookup`、工作表代码名、`Font`/`Interior` 格式以及 `Selection`/`ActiveCell` 等常用写法均可运行。

移植宏之前，请先阅读 [VBA at a glance](FUNCTIONS.md#vba-at-a-glance)：其中列出了目前可运行的写法、尚不支持的写法及替代写法，以及出于安全考虑而禁止的操作（文件、`Shell`、`CreateObject`、未由宿主通过 `--workbook` 传入的文件的 `Workbooks.Open`）。`elixcee check Module1.bas` 可在运行前按行号报告不支持的代码。

`.xls`、`.xlsb`、`.ods`、CSV、JSON 和 Apple Numbers 等格式也可以读取。完整的格式列表以及带密码工作簿的处理方法见[英文 README](README.md#supported-scope)。

采用前请先阅读 [v1支持契约](docs/v1-support-contract.md)、[函数列表](FUNCTIONS.md)、[限制](docs/limits.md)，以及汇总了与 Excel 一致率等数据的[兼容性测量结果](docs/compat-metrics.md)。

## 中文、日文与韩文

中文、日文和韩文工作簿可以完整地读取、计算和保存。

- 定义名称、工作表名称和 LET 变量名可以使用中文：`=SUM(金额)`、`=销售!A1`。
- `TEXT` 和 VBA `Format` 支持 `[$-804]`／`[$-zh-CN]`、`[$-404]`／`[$-zh-TW]` 的月份和星期名称（三月、星期三、周三）、`上午/下午`、`G/通用格式`，以及 `[DBNum1]`〜`[DBNum3]` 数字格式。
- `LENB` 按双字节计算，`VALUE("１２３")` 等全角数字可以作为数值使用。
- 日文假名注音（furigana）不会混入单元格的值，保存时也会保留。
- GBK、Big5 编码的 CSV／TSV 可以用 `elixcee convert --encoding gbk` 或 Python `read_csv(..., encoding="gbk")` 读写。

详情和尚未支持的功能见 [docs/cjk.md](docs/cjk.md)。

## 欧洲语言

- `[$-40E]`（`[$-hu-HU]`）、`[$-407]`、`[$-40C]` 等 23 种欧洲语言的区域标记，会显示与 Excel 相同的月份、星期和上午/下午名称（március、Mittwoch、du.），所有名称均已与 Excel 实测结果核对。
- 可读写以 `;` 分隔、小数点为逗号、使用 Windows-1250 等代码页的 CSV／TSV：`elixcee convert in.csv out.xlsx --encoding windows-1250 --decimal , --thousands space`，Python 中为 `read_csv(..., encoding="cp1250", decimal=",")`。

详情和尚未支持的功能见 [docs/european.md](docs/european.md)。

## 开发

当前优先事项和发布条件见[路线图](ROADMAP.md)。未发布变更见[CHANGELOG.md](CHANGELOG.md)。

License: [MIT](docs/licensing.md)。另请参阅 [third-party notices](THIRD_PARTY_NOTICES.md)。
