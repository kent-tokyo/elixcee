---
title: 如何在没有 Excel 的环境中运行 VBA 宏（Linux、macOS、Docker、CI）
description: 无需安装 Microsoft Excel，使用开源库 elixcee 从 Python 或命令行对 xlsm/xlsx 文件运行 VBA 宏。
lang: zh
---
# 如何在没有 Excel 的环境中运行 VBA 宏

使用开源的 [elixcee](../index.md)，无需 Microsoft Excel 即可运行数据处理类
VBA。支持 Linux、macOS 和 Windows，也可用于容器和 CI。

## 在 Python 中运行

```bash
pip install elixcee
```

```python
import elixcee

vba = """
Sub AddTotals()
    Dim i As Long, last As Long
    last = Cells(Rows.Count, 1).End(xlUp).Row
    For i = 2 To last
        Cells(i, 3).Value = Cells(i, 1).Value * Cells(i, 2).Value
    Next i
    Cells(last + 1, 3).Formula = "=SUM(C2:C" & last & ")"
End Sub
"""

vm = elixcee.Vm()
vm.set_range("A1:B3", [["数量", "单价"], [2, 100], [3, 250]])
vm.run(vba, "AddTotals")
vm.recalculate()
print(vm.get_cell(4, 3))   # 950
vm.save_workbook("totals.xlsx")
```

处理现有文件时使用 `vm = elixcee.load_workbook("input.xlsm")`。VBA 源码需要
以文本形式单独传入（在 VBA 编辑器中导出为 `.bas` 文件）。elixcee 不会提取并
执行工作簿内保存的宏。

## 从命令行运行

从 [GitHub Releases](https://github.com/kent-tokyo/elixcee/releases) 下载命令行
工具：

```bash
elixcee Module1.bas AddTotals --file input.xlsx --output result.xlsx
```

`elixcee check Module1.bas` 会在运行前列出不支持的代码，
`elixcee report book.xlsm` 判断整个工作簿能否脱离 Excel 运行。

## 支持范围

循环、过程、数组、`Range`/`Cells`、多工作表、`Find`、排序、筛选、
`Dictionary`、类模块和 `WorksheetFunction` 可以运行。用户窗体、图表和透视表
对象、其他 Office 应用、写文件和 `Shell` 不支持。被跳过的语句一定会报告。
完整列表见 [VBA 支持一览（英文）](../FUNCTIONS.md#vba-at-a-glance)。
