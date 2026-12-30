---
title: ExcelなしでVBAマクロを実行する方法（Linux・macOS・Docker・CI）
description: Microsoft Excelを入れずに、PythonやコマンドラインからxlsmやxlsxにVBAを実行する方法。オープンソースのelixceeを使います。
lang: ja
---
# ExcelなしでVBAマクロを実行する方法

データ処理系のVBAは、オープンソースの [elixcee](../index.md) を使うと
Microsoft Excelなしで実行できます。Linux、macOS、Windowsで動き、
コンテナやCIでも使えます。

## Pythonから実行する

```bash
pip install elixcee
```

```python
import elixcee

vba = """
Sub 合計を入れる()
    Dim i As Long, last As Long
    last = Cells(Rows.Count, 1).End(xlUp).Row
    For i = 2 To last
        Cells(i, 3).Value = Cells(i, 1).Value * Cells(i, 2).Value
    Next i
    Cells(last + 1, 3).Formula = "=SUM(C2:C" & last & ")"
End Sub
"""

vm = elixcee.Vm()
vm.set_range("A1:B3", [["数量", "単価"], [2, 100], [3, 250]])
vm.run(vba, "合計を入れる")
vm.recalculate()
print(vm.get_cell(4, 3))   # 950
vm.save_workbook("totals.xlsx")
```

既存のファイルを使う場合は `vm = elixcee.load_workbook("input.xlsm")` です。
VBAのソースはテキストで別に渡します。VBエディターの
「ファイル」→「ファイルのエクスポート」で `.bas` に書き出してください。
ファイル内に保存されたマクロを取り出して実行することはしません。

## コマンドラインから実行する

[GitHub Releases](https://github.com/kent-tokyo/elixcee/releases) から
CLIを入手します。

```bash
elixcee Module1.bas 合計を入れる --file input.xlsx --output result.xlsx
```

`elixcee check Module1.bas` は未対応のコードを実行前に一覧にします。
`elixcee report book.xlsm` はブック全体がExcelなしで動くかを判定します。

## できることとできないこと

ループ、プロシージャ、配列、`Range`/`Cells`、複数シート、`Find`、並べ替え、
フィルター、`Dictionary`、クラスモジュール、`WorksheetFunction` は動きます。
UserForm、グラフやピボットの操作、他のOfficeアプリ、ファイル書き込み、
`Shell` は使えません。飛ばした文は必ず報告されます。詳しくは
[VBA対応一覧（英語）](../FUNCTIONS.md#vba-at-a-glance) を見てください。

## ほかの方法

- **Excel本体**（手動、またはxlwingsやCOMで操作）はすべて動きますが、
  WindowsかmacOSにExcelのライセンスが必要です。
- **LibreOffice** はヘッドレスモードのVBA互換機能で多くのマクロを実行できます。
  LibreOfficeのインストールが必要です。
- **elixcee** は小さな単体パッケージで、実行しなかった処理をきちんと
  知りたいデータ処理に向いています。

日本語対応（和暦、ふりがな、Shift_JISのCSVなど）は
[CJKの説明（英語）](../cjk.md) を見てください。
