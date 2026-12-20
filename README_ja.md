# elixcee

[![CI](https://github.com/kent-tokyo/elixcee/actions/workflows/ci.yml/badge.svg)](https://github.com/kent-tokyo/elixcee/actions/workflows/ci.yml)
[![Docs](https://docs.rs/elixcee/badge.svg)](https://docs.rs/elixcee/1.2.2/elixcee/)
[![Version](https://img.shields.io/badge/version-1.2.2-blue.svg)](https://github.com/kent-tokyo/elixcee/releases/tag/v1.2.2)
[![codecov](https://codecov.io/gh/kent-tokyo/elixcee/graph/badge.svg)](https://codecov.io/gh/kent-tokyo/elixcee)
[![Ask DeepWiki](https://img.shields.io/badge/Ask-DeepWiki-blue)](https://deepwiki.com/kent-tokyo/elixcee)

Microsoft Excelなしで、`.xlsx`／`.xlsm`を編集し、対応する数式を再計算し、
データ処理向けVBAを実行・診断できるRust/Python製のヘッドレスExcelランタイムです。
CLIと実験的なJavaScript/WASMパッケージも提供します。

現行リリースは`1.2.2`です。ブラウザーplaygroundでは、範囲選択、セル編集、
書式、フィルター、テーブル、Chartプレビュー、Pivot集計、シート操作、数式再計算を
試せます。限定されたVBAの実行と診断も確認できます。ブラウザー版のVBAは限定された
データ処理サブセットであり、任意のVBAや
ネイティブPivotTableの編集を保証するものではありません。

[English](README.md) | **日本語** | [中文](README_zh.md)


PythonからParquetとJSON LinesをXLSXと相互変換できます。対応する型や数式の扱いは[変換ガイド](docs/tabular-interchange.md)を参照してください。Parquetには `pip install "elixcee[parquet]"` が必要です。

## まずここから

1. [クイックスタート](docs/quickstart-ja.md) — 最初の操作を実行します。
2. [初心者向けチュートリアル](docs/tutorial-beginners-ja.md) — 編集、数式、VBAを学びます。
3. [ブラウザーplayground](https://kent-tokyo.github.io/elixcee/playground/) — インストールなしで試せます。

playgroundは英語・日本語・簡体中文を切り替えられます。
ローカル開発は[playgroundの説明](playground/README-ja.md)を参照してください。

## インストール

```bash
pip install elixcee
```

CLIバイナリは[GitHub Releases](https://github.com/kent-tokyo/elixcee/releases)から取得できます。

再利用可能なRust crateは、ネイティブ／Python runtimeの`elixcee`と、
ブラウザー／Node.js runtime bridgeの`elixcee-wasm`です。playgroundは独立した
静的Webアプリで、WASM runtime・JavaScript XLSX writer・Excel風UIを組み合わせています。
[elixcee-wasmのAPI docs](https://docs.rs/elixcee-wasm)も公開しています。
ブラウザー／Node.js向けJavaScriptパッケージは独立した版番号で管理し、
`npm install @elixcee/xlsx`で導入できます。
crateとUIの責務は[crate/API境界](docs/crate-api-boundary.md)に記載しています。

## Python

```python
import elixcee

vm = elixcee.load_workbook("input.xlsx")
vm.set_cell(1, 1, 10)              # Excelと同じ1ベース
vm.set_cell_formula(1, 2, "=A1*2")
vm.recalculate()
vm.run("""Sub Macro()
    Cells(1, 3).Value = Cells(1, 2).Value + 1
End Sub""", "Macro")
vm.save_workbook("output.xlsx")
```

openpyxlから移行する場合は `import elixcee.openpyxl as openpyxl` で、`wb["Sheet"]["A1"].value` 形式のAPIを同じエンジン上で使えます（[移行ガイド](docs/openpyxl-migration.md)）。pandasでは `elixcee.pandas.read_excel`/`to_excel` が、openpyxlなしで `pd.read_excel`/`df.to_excel` の代わりになります（[ガイド](docs/pandas.md)）。100万セルのベンチマーク（[レポート](docs/benchmarks/fastest-2026-12-09.md)、共有の4 vCPUホスト1台）では、計測したRust・Python・Java・JavaScriptのライブラリの中で、値の読み込みとストリーミング書き出しはelixceeが最速でした。`elixcee.create_stream`は100万セルを0.26秒で書き出し（rustpy-xlsxwriter 0.67秒、XlsxWriter 3.5秒、openpyxl 6.0秒）、`elixcee.read_values("input.xlsx")`はシートを行のリストとして0.24秒で返します（python-calamine 0.60秒、openpyxl `read_only` 3.9秒）。polars／pandasのDataFrameにすると0.36〜0.40秒で、fastexcelは0.43〜0.45秒です。Rustでは`elixcee::reader::read_values`がcalamineの2.0倍、`elixcee::stream_writer::XlsxStreamWriter`がrust_xlsxwriterの5.5倍速く、JavaのFastExcelと比べてもそれぞれ2.1倍・2.6倍です。ブック全体を編集可能なまま読む`load_workbook` + `get_range`は0.57秒です。.NETのライブラリ、商用のAspose、Excel本体、書式・数式の多いブックは計測範囲外なので、「世界最速」とは書いていません。

範囲、スタイル、テーブル、検証、Undo/Redo、イベント、ストリーミング入出力にも対応します。
APIの詳細は[elixcee.pyi](elixcee.pyi)を参照してください。

## CLI

```text
elixcee <file.bas>... <MacroName> --file input.xlsx --output result.xlsx
elixcee check <file.bas>... [--entry MacroName] [--json]
elixcee snapshot <workbook.xlsx|ods> [--json]
elixcee validate <workbook.xlsx> [--json]
elixcee repair <workbook.xlsx> [-o fixed.xlsx] [--json]
elixcee diagnose <file.bas>... <MacroName> --file input.xlsx [--json]
elixcee test-workbook fixture.toml [--json]
```

`repair`は壊れたファイル（途中で切れたダウンロード、壊れたZIPやXML、参照切れなど）を修復して別ファイルに保存し、変更点をすべて一覧にします（[docs/repair.md](docs/repair.md)）。自動処理には`--json`を使います。仕様は[docs/agent-contract.md](docs/agent-contract.md)にあります。

## MCPサーバー

`elixcee-mcp` を使うと、ClaudeなどのAIアシスタントが[Model Context Protocol](https://modelcontextprotocol.io)経由でブックを開き、セルや数式の読み書き、再計算、VBAの実行・チェック、保存を行えます。ファイルは許可したフォルダの中だけ、VBAはelixceeのサンドボックスVMで動きます。

```bash
cargo install elixcee-mcp
claude mcp add elixcee -- elixcee-mcp --root ~/Documents/Spreadsheets
```

ツール一覧や他のクライアントの設定は[crates/elixcee-mcp](crates/elixcee-mcp/README.md)を参照してください。

## 対応範囲

一般的なデータ処理VBA（`If`、`For`、`Do`、配列、複数シート、`Range`／`Cells`など）と、
算術・検索・文字列・論理・日付・統計・財務・動的配列などの数式に対応します。

Excelデスクトップの完全な代替ではありません。UI操作は簡易モデル化またはスキップされ、スキップした文は必ず実行結果で報告されます（`--fail-on-unsupported` でエラーにもできます）。
Chart／Drawing／Pivotと数式互換性は限定対応で、未対応OOXMLは操作により保持・拒否・欠落する場合があります。
ブラウザーplaygroundでは、完全保持できない外部リンク、PivotTable／PivotCache、埋め込みmedia、threaded comments、slicer、custom XMLを入力時に拒否します。

`Range("A" & n)`、`Cells(Rows.Count, "A").End(xlUp).Row`、`Offset`/`Resize`、`Range.Find`、`WorksheetFunction.VLookup`、シートのコード名、`Font`/`Interior`の書式、`Selection`/`ActiveCell`など、よく使う書き方が動きます。

マクロを移植する前に[VBA at a glance](FUNCTIONS.md#vba-at-a-glance)を確認してください。いま動く書き方、まだ動かない書き方とその代替、意図的に禁止している操作（ファイル、`Shell`、`CreateObject`、ホストが `--workbook` で渡していないファイルの `Workbooks.Open`）を一覧にしています。`elixcee check Module1.bas`で、実行前に未対応のコードを行番号付きで確認できます。

[v1サポート契約](docs/v1-support-contract.md)、[関数一覧](FUNCTIONS.md)、[制限](docs/limits.md)を確認してください。

## 日本語・中国語・韓国語

日本語・中国語・韓国語のブックを、読み込みから保存まで扱えます。

- ふりがなはセルの値に混ざらず、保存しても消えません。
- 名前定義・シート名・LET の変数名に日本語が使えます：`=SUM(金額)`、`=売上!A1`、`=LET(税率,0.1,A1*税率)`。
- `ASC`／`JIS` は濁点・半濁点・小書きのカナに対応し、`LENB` は半角カナを1バイトと数えます。`VALUE("１２３")` のような全角数字も数値になります。
- `TEXT` と VBA の `Format` で和暦（令和元年）、`aaa`／`aaaa`（水／水曜日）、`[DBNum1]`〜`[DBNum3]`（千二百三十四／壱阡弐百参拾四／１２３４）、`G/標準`、`[$-411]` の月・曜日・午前午後が使えます。
- VBA の `StrConv` で `vbWide`／`vbNarrow`／`vbKatakana`／`vbHiragana` が使えます。
- Shift_JIS の CSV／TSV は、エンコーディングを指定しなくてもそのまま読めます。`elixcee convert --encoding shift_jis` や Python の `write_csv(..., encoding="cp932")` で Shift_JIS の書き出しもできます。

詳細と未対応の項目は [docs/cjk.md](docs/cjk.md) にあります。

## 欧州の言語

- `[$-40E]`（`[$-hu-HU]`）、`[$-407]`、`[$-40C]` など欧州23言語のロケール指定で、月名・曜日名・午前午後が Excel と同じ表記になります（március、Mittwoch、du.）。すべての表記を Excel の実測と照合しています。
- 区切りが `;`、小数点がカンマ、文字コードが Windows-1250 などの CSV／TSV を読み書きできます：`elixcee convert in.csv out.xlsx --encoding windows-1250 --decimal , --thousands space`、Python では `read_csv(..., encoding="cp1250", decimal=",")`。

詳細と未対応の項目は [docs/european.md](docs/european.md) にあります。

## 開発

現在の優先事項とリリース条件は[ロードマップ](ROADMAP.md)を参照してください。
未リリースの変更は[CHANGELOG.md](CHANGELOG.md)にあります。

License: [MIT](docs/licensing.md)。[third-party notices](THIRD_PARTY_NOTICES.md)も参照してください。
