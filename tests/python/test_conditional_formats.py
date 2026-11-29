"""Conditional formatting created through the Python API.

When openpyxl is installed the output is read back with it, including rules
added to an openpyxl-authored workbook that already has some.
"""

from __future__ import annotations

import os
import tempfile
import zipfile

import elixcee

try:
    import openpyxl
    from openpyxl.formatting.rule import CellIsRule
    from openpyxl.styles import PatternFill
except ImportError:  # pragma: no cover - optional differential check
    openpyxl = None


def rules_of(path: str) -> list[tuple]:
    ws = openpyxl.load_workbook(path).active
    out = []
    for rng, rules in ws.conditional_formatting._cf_rules.items():
        for rule in rules:
            fill = rule.dxf.fill.bgColor.rgb if rule.dxf is not None and rule.dxf.fill else None
            out.append((str(rng.sqref), rule.type, rule.operator, list(rule.formula), rule.priority, fill))
    return sorted(out, key=lambda r: r[4])


def main() -> None:
    with tempfile.TemporaryDirectory() as tmp:
        vm = elixcee.Vm()
        for row in range(1, 11):
            vm.set_cell(row, 1, row * 10)
        vm.add_conditional_format("A1:A10", "cellIs", operator=">", formula="=50",
                                  fill_color="FFC7CE", font_color="9C0006")
        vm.add_conditional_format("A1:A10", "cellIs", operator="between", formula="10",
                                  formula2="30", bold=True)
        vm.add_conditional_format("B1:B10", "containsText", text="ok", fill_color="#FFEB9C")
        vm.add_conditional_format("A1:A10", "colorScale", colors=["F8696B", "FFEB84", "63BE7B"])
        vm.add_conditional_format("A1:A10", "dataBar")
        vm.add_conditional_format("A1:A10", "top10", rank=3, bottom=True, italic=True)
        path = os.path.join(tmp, "cf.xlsx")
        vm.save_workbook(path)
        with zipfile.ZipFile(path) as archive:
            sheet = archive.read("xl/worksheets/sheet1.xml").decode()
            styles = archive.read("xl/styles.xml").decode()
        assert sheet.count("<conditionalFormatting") == 6, sheet
        assert '<dxfs count="4">' in styles, styles

        for bad in (
            lambda: vm.add_conditional_format("A1", "nope"),
            lambda: vm.add_conditional_format("A1", "cellIs", operator="~", formula="1"),
            lambda: vm.add_conditional_format("A1", "cellIs", operator=">"),
            lambda: vm.add_conditional_format("A1", "cellIs", operator="between", formula="1"),
            lambda: vm.add_conditional_format("A1", "colorScale", colors=["FF0000"]),
            lambda: vm.add_conditional_format("A1", "dataBar", fill_color="FF0000"),
            lambda: vm.add_conditional_format("A1", "expression", formula="A1>1", fill_color="xyz"),
            lambda: vm.add_conditional_format("", "duplicateValues"),
        ):
            try:
                bad()
            except ValueError:
                pass
            else:
                raise AssertionError("expected ValueError")

        if openpyxl is not None:
            got = rules_of(path)
            assert [(r[1], r[4]) for r in got] == [
                ("cellIs", 1), ("cellIs", 2), ("containsText", 3),
                ("colorScale", 4), ("dataBar", 5), ("top10", 6),
            ], got
            assert got[0][2:4] == ("greaterThan", ["50"]) and got[0][5] == "FFFFC7CE", got[0]
            assert got[1][3] == ["10", "30"], got[1]

            src = os.path.join(tmp, "openpyxl_cf.xlsx")
            wb = openpyxl.Workbook()
            wb.active.conditional_formatting.add(
                "A1:A5", CellIsRule(operator="lessThan", formula=["3"],
                                    fill=PatternFill(bgColor="FF00FF00")))
            wb.save(src)
            loaded = elixcee.load_workbook(src)
            loaded.add_conditional_format("A1:A5", "cellIs", operator=">=", formula="4",
                                          fill_color="FF0000")
            merged = os.path.join(tmp, "merged.xlsx")
            loaded.save_workbook(merged)
            assert rules_of(merged) == [
                ("A1:A5", "cellIs", "lessThan", ["3"], 1, "FF00FF00"),
                ("A1:A5", "cellIs", "greaterThanOrEqual", ["4"], 2, "FFFF0000"),
            ], rules_of(merged)

            loaded.clear_conditional_formats()
            cleared = os.path.join(tmp, "cleared.xlsx")
            loaded.save_workbook(cleared)
            assert rules_of(cleared) == []
    print("conditional formatting API ok")


if __name__ == "__main__":
    main()
