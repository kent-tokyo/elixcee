#!/usr/bin/env python3
"""Check that the VBA language runtime stays apart from the spreadsheet model.

Every file in src/vm belongs to one side. A language file works on
`Engine<X: Backend>` and reaches the spreadsheet only through `Backend`
(src/vm/backend.rs).
"""

import re
import sys
from pathlib import Path

LANGUAGE = set(
    """arrays binding builtins calls class_members class_objects eval_expr exec
    exec_control exec_declare exec_object helpers host_io host_object mod model
    run trace vba_collections vba_values with_blocks""".split()
)
HOOKS = {"excel_eval", "excel_hooks", "excel_objects"}
EXCEL = HOOKS | set(
    """borders cell_edit chart_api doc_props events exec_range exec_sheet
    filters formatting history merge object_chain object_eval outline
    page_setup protection range_ops range_rules range_sort recalc rich_text
    sheet_api sheet_data sheet_management sheet_ops sheet_settings sheet_view
    spill structural_edit tables workbook_load workbooks
    worksheet_function""".split()
)
# Join the two sides, so neither owns them.
SHARED = {"state", "backend"}

# The language files are generic over `Backend`, so the compiler rejects a
# direct use of the spreadsheet. These are the ways around that.
CONCRETE = re.compile(
    r"\bExcelState\b|\bVm\b|\.xl\b|\.(?:active_sheet|calc_mode|named_ranges|max_cells)\b"
)
# `mod` builds a `Vm` and `model` holds the types both sides share.
NOT_GENERIC = {"mod", "model"}


def code(text):
    """The file without its inline test modules and comments."""
    text = re.split(r"\n#\[cfg\(test\)\]\nmod \w+ \{", text)[0]
    text = re.sub(r'"(?:\\.|[^"\\])*"', '""', text)
    return re.sub(r"//[^\n]*", "", text)


def check(sources):
    problems = []
    for name in sorted(sources):
        if name not in LANGUAGE | EXCEL | SHARED:
            problems.append(f"{name}.rs: list it under LANGUAGE or EXCEL in this script")
    for name in sorted((LANGUAGE - NOT_GENERIC) & set(sources)):
        text = sources[name]
        for match in CONCRETE.finditer(text):
            line = text.count("\n", 0, match.start()) + 1
            problems.append(f"{name}.rs: spreadsheet `{match[0]}` (code line {line})")
    return problems


def self_test():
    clean = {"run": "impl<X: Backend> Engine<X> {}", "excel_hooks": "fn hook() { self.xl.a; }"}
    assert check(clean) == []
    assert check({"run": "fn a() { self.xl.sheets; }"})
    assert check({"run": "fn a() { self.active_sheet; }"})
    assert check({"run": "impl Vm {}"})
    assert check({"brand_new": ""})


def main():
    self_test()
    root = Path(__file__).resolve().parent.parent / "src" / "vm"
    sources = {
        path.stem: code(path.read_text(encoding="utf-8"))
        for path in root.glob("*.rs")
        if not path.stem.endswith("tests")
    }
    problems = check(sources)
    for problem in problems:
        print(problem, file=sys.stderr)
    if problems:
        return 1
    print("VBA boundary: OK")
    return 0


if __name__ == "__main__":
    sys.exit(main())
