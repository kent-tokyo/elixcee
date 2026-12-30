---
title: Test Excel VBA macros in CI (GitHub Actions, no Excel)
description: Check and test exported VBA modules on a Linux CI runner with elixcee, without installing Microsoft Excel.
lang: en
---
# Test VBA macros in CI

Export your modules as `.bas` files, commit them, and check them on any Linux
runner. No Excel licence or Windows machine is needed.

## Check the code

`elixcee check` parses the modules and reports unsupported members without
running them. Download the CLI from
[GitHub Releases](https://github.com/kent-tokyo/elixcee/releases).

```bash
elixcee check src/Module1.bas --entry Main --json
```

## Test the results from Python

```python
import elixcee

SOURCE = """
Sub Double()
    Cells(1, 2).Value = Cells(1, 1).Value * 2
End Sub
"""

def test_double():
    vm = elixcee.Vm()
    vm.set_cell(1, 1, 21)
    vm.fail_on_unsupported = True   # a skipped statement fails the test
    vm.run(SOURCE, "Double")
    assert vm.get_cell(1, 2) == 42
```

In a real project, read `SOURCE` from the exported `.bas` file and run the test
with `pytest`. A pass means the macro behaves this way in elixcee; confirm
critical results in Excel as well.

## Fixture-based diagnosis

For generated inputs and machine-readable failures, see
[CI VBA diagnostics](../ci-vba-diagnostics.md).
