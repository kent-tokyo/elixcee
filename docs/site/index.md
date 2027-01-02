---
title: elixcee - run Excel VBA and recalculate formulas without Excel
description: Open-source Rust and Python library, CLI and MCP server that edits xlsx/xlsm files, recalculates formulas and runs VBA macros without Microsoft Excel, on Linux, macOS and Windows.
lang: en
---
# Run Excel VBA and recalculate formulas without Excel

elixcee is an open-source (MIT) Rust and Python library, command-line tool and
MCP server for Excel workbooks. It opens `.xlsx`/`.xlsm` files, edits them,
recalculates supported formulas and runs data-processing VBA macros **without
Microsoft Excel**, on Linux, macOS and Windows.

```bash
pip install elixcee
```

```python
import elixcee

vm = elixcee.Vm()
vm.set_cell(1, 1, 10)                  # row 1, column 1 (A1)
vm.set_cell_formula(1, 2, "=A1*2")     # B1
vm.recalculate()
print(vm.get_cell(1, 2))               # 20
```

The engine is **pure Rust**: the crates, command-line tool, MCP server and
Python extension build and bundle no C or C++ libraries.
[What that covers](https://github.com/kent-tokyo/elixcee/blob/main/docs/xlsx-architecture.md#pure-rust).

## Guides

- [Run Excel VBA macros without Excel](guides/run-vba-without-excel.md) ([日本語](guides/run-vba-without-excel-ja.md), [中文](guides/run-vba-without-excel-zh.md))
- [Recalculate Excel formulas in Python](guides/recalculate-excel-formulas-python.md)
- [Choose a Python library for Excel files](guides/python-excel-libraries.md)
- [Let AI agents work with Excel files (MCP server)](guides/excel-mcp-server.md)
- [Test VBA macros in CI](guides/test-vba-in-ci.md)

## Reference

- [Quick start](quickstart.md) and [beginner tutorial](tutorial-beginners.md)
- [Supported VBA and formulas](FUNCTIONS.md)
- [Moving from openpyxl](openpyxl-migration.md) and [using pandas](pandas.md)
- [CLI contract for scripts and agents](agent-contract.md)
- [Browser playground](playground/) - try it without installing anything
- [Source on GitHub](https://github.com/kent-tokyo/elixcee), [PyPI](https://pypi.org/project/elixcee/), [crates.io](https://crates.io/crates/elixcee)

## What it is not

elixcee is not a full replacement for desktop Excel. It has no UserForms or
other user interface, does not drive other Office applications, and covers a
documented subset of VBA and worksheet functions. Check your own workbook with
`elixcee report book.xlsm` before relying on it.
