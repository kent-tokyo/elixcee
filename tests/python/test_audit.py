import pytest

import elixcee


def workbook():
    vm = elixcee.Vm()
    for row in (2, 3, 4):
        vm.set_cell(row, 2, row)
    vm.set_cell_formula(10, 2, "=SUM(B2:B4)")
    return vm


def test_audit_and_edit_preview():
    vm = workbook()
    assert vm.audit()["findings"] == []
    report = vm.analyze_structural_edit("insert_rows", 5, 2)
    assert not report["safe"]
    assert report["warnings"][0]["code"] == "insert_at_range_edge"
    assert report["affected"] == []
    assert vm.get_cell(10, 2) is None or vm.get_cell(12, 2) is None
    assert vm.analyze_sort(2, 2, 4, 2)["safe"]
    with pytest.raises(ValueError):
        vm.analyze_structural_edit("sort", 1)


def test_diff_lists_formula_changes():
    vm = workbook()
    before = vm.fork()
    vm.set_cell_formula(10, 2, "=B2+B3+B4")
    report = before.diff(vm)
    assert report["counts"]["formula"] == 1
    assert before.diff(before.fork())["total"] == 0
