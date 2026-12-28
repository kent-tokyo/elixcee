#!/usr/bin/env python3
"""Check that the VBA language runtime stays apart from the spreadsheet model.

Every file in src/vm belongs to one side. A language file may not touch the
spreadsheet state (`self.xl`, or the spreadsheet fields that are public on
`Vm`), and may only call spreadsheet functions through the files in HOOKS.
ALLOWED lists the direct calls that remain; the list should only get shorter.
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
# Holds both halves of the state, so neither side owns it.
SHARED = {"state"}

EXCEL_STATE = re.compile(r"\.xl\b|\.(?:active_sheet|calc_mode|named_ranges|max_cells)\b")
FN = re.compile(r"^(?:    )?(?:pub(?:\([a-z]+\))? )?fn (\w+)", re.M)
CALL = re.compile(r"(?:\b(?:self|vm)\s*\.\s*|(?<![\w.:]))(\w+)\(")

ALLOWED = {
    "class_members": {"eval_object_expr"},
    "class_objects": {
        "active_workbook_ref",
        "expr_to_object",
        "selection_object",
        "sheet_key_for_code_name",
    },
    "eval_expr": {
        "eval_object_read",
        "expr_to_object",
        "object_member_value",
        "read_range_ref_value",
    },
    "exec": {
        "active_workbook_ref",
        "check_cell_budget",
        "eval_object_expr",
        "exec_object_method",
        "exec_object_property_set",
        "exec_range_stmt",
        "exec_sheet_stmt",
        "resolve_sheet_expr",
        "set_calc_mode",
        "set_cell_value",
        "workbook_method",
    },
    "exec_control": {"eval_object_expr", "get_cell", "resolve_range_addr"},
    "exec_declare": {"eval_object_expr", "write_range_ref_value"},
    "exec_object": {"active_workbook_ref", "eval_object_expr"},
    "helpers": {"spill_rect_overlaps_range"},
    "host_io": {"input_box_range_ref", "read_range_ref_value"},
    "host_object": {"eval_object_expr"},
    "with_blocks": {"eval_object_expr"},
}


def code(text):
    """The file without its inline test modules and comments."""
    text = re.split(r"\n#\[cfg\(test\)\]\nmod \w+ \{", text)[0]
    return re.sub(r"//[^\n]*", "", text)


def check(sources):
    problems = []
    for name in sorted(sources):
        if name not in LANGUAGE | EXCEL | SHARED:
            problems.append(f"{name}.rs: list it under LANGUAGE or EXCEL in this script")
    defined = {name: set(FN.findall(text)) for name, text in sources.items()}
    language_fns = set().union(*(defined.get(n, set()) for n in LANGUAGE | HOOKS))
    excel_fns = set().union(*(defined.get(n, set()) for n in EXCEL - HOOKS)) - language_fns
    for name in sorted(LANGUAGE & set(sources)):
        text = sources[name]
        for match in EXCEL_STATE.finditer(text):
            line = text.count("\n", 0, match.start()) + 1
            problems.append(f"{name}.rs: spreadsheet state `{match[0]}` (code line {line})")
        called = set(CALL.findall(text)) & excel_fns
        allowed = ALLOWED.get(name, set())
        for function in sorted(called - allowed):
            problems.append(f"{name}.rs: calls `{function}`; go through one of {sorted(HOOKS)}")
        for function in sorted(allowed - called):
            problems.append(f"{name}.rs: `{function}` is no longer called; drop it from ALLOWED")
    return problems


def self_test():
    clean = {"run": "fn a() { self.hook(); }", "excel_hooks": "fn hook() { self.xl.a; }"}
    assert check(clean) == []
    assert check({"run": "fn a() { self.xl.sheets; }"})
    assert check({"run": "fn a() { self.active_sheet; }"})
    assert check({"run": "fn a() { self.sort_it(); }", "range_sort": "    fn sort_it() {}"})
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
    remaining = sum(len(functions) for functions in ALLOWED.values())
    print(f"VBA boundary: OK ({remaining} direct calls left)")
    return 0


if __name__ == "__main__":
    sys.exit(main())
