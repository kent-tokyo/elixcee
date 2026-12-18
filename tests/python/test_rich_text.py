"""Rich text (runs with their own fonts in one cell): Vm.set_rich_text /
get_rich_text, the elixcee.openpyxl CellRichText wrapper, and rich text
surviving structural edits and a load/save. When openpyxl is installed,
saved files are read back with it (load_workbook(rich_text=True))."""

from __future__ import annotations

import os
import tempfile

import elixcee
import elixcee.openpyxl as compat

try:
    import openpyxl
    from openpyxl.cell.rich_text import CellRichText as RealRich
    from openpyxl.cell.rich_text import TextBlock as RealBlock
    from openpyxl.cell.text import InlineFont as RealFont
except ImportError:  # pragma: no cover - openpyxl is optional
    openpyxl = None


def expect_value_error(fn, *args, **kwargs) -> None:
    try:
        fn(*args, **kwargs)
    except ValueError:
        return
    raise AssertionError(f"{fn.__name__}{args}{kwargs} did not raise ValueError")


def real_runs(path: str, sheet: str, coord: str):
    """(text, bold, italic, colour rgb, size, underline, vertAlign, font) per run."""
    wb = openpyxl.load_workbook(path, rich_text=True)
    value = wb[sheet][coord].value
    assert isinstance(value, RealRich), (coord, value)
    out = []
    for item in value:
        if isinstance(item, str):
            out.append((item, None, None, None, None, None, None, None))
        else:
            f = item.font
            rgb = f.color.rgb if f.color is not None else None
            # openpyxl reads an unset b/i as False.
            out.append((item.text, f.b or None, f.i or None, rgb, f.sz, f.u, f.vertAlign, f.rFont))
    return out


def vm_api(tmp: str) -> None:
    vm = elixcee.Vm()
    vm.set_range("A1", [["plain"]])
    vm.set_rich_text("B2", [
        "Total: ",
        {"text": "1,200", "bold": True, "color": "FF0000", "size": 14},
        {"text": " yen", "italic": True, "underline": True},
        {"text": "2", "vert_align": "superscript", "font": "Arial"},
    ])
    assert vm.get_range("B2") == [["Total: 1,200 yen2"]]
    runs = vm.get_rich_text("B2")
    assert runs == [
        {"text": "Total: "},
        {"text": "1,200", "bold": True, "color": "FF0000", "size": 14.0},
        {"text": " yen", "italic": True, "underline": "single"},
        {"text": "2", "font": "Arial", "vert_align": "superscript"},
    ], runs
    assert vm.get_rich_text("A1") is None
    assert vm.get_rich_text("Z9") is None
    # The same text as a plain cell stays plain.
    vm.set_range("C3", [["Total: 1,200 yen2"]])
    vm.set_rich_text("D4", "just text")
    assert vm.get_rich_text("D4") == [{"text": "just text"}]
    expect_value_error(vm.set_rich_text, "E5", [{"text": "x", "underline": "wavy"}])
    expect_value_error(vm.set_rich_text, "E5", [{"text": "x", "colour": "FF0000"}])
    expect_value_error(vm.set_rich_text, "E5", [{"text": "x", "color": "red"}])
    expect_value_error(vm.set_rich_text, "E5", [{"bold": True}])
    expect_value_error(vm.set_rich_text, "A1:B2", "x")
    # Overwriting with a plain value drops the runs.
    vm.set_rich_text("F6", [{"text": "gone", "bold": True}])
    vm.set_range("F6", [["gone"]])
    assert vm.get_rich_text("F6") is None
    # Rows inserted above move the runs with the cell.
    vm.set_rich_text("A10", [{"text": "moved", "bold": True}])
    vm.insert_rows(5, 2)
    assert vm.get_rich_text("A12") == [{"text": "moved", "bold": True}]
    assert vm.get_rich_text("A10") is None

    path = os.path.join(tmp, "vm.xlsx")
    vm.save_workbook(path)
    loaded = elixcee.load_workbook(path)
    assert loaded.get_range("B2") == [["Total: 1,200 yen2"]]
    assert loaded.get_rich_text("B2")[1] == {
        "text": "1,200", "bold": True, "color": "FFFF0000", "size": 14.0}
    # (A loaded file's rich text is matched by its text, so the loaded C3,
    # which holds the same text as B2, is not checked here.)
    assert loaded.get_rich_text("B2", loaded=False) is None
    if openpyxl is not None:
        assert real_runs(path, "sheet1", "B2") == [
            ("Total: ", None, None, None, None, None, None, None),
            ("1,200", True, None, "FFFF0000", 14.0, None, None, None),
            (" yen", None, True, None, None, "single", None, None),
            ("2", None, None, None, None, None, "superscript", "Arial"),
        ]
        wb = openpyxl.load_workbook(path, rich_text=True)
        assert wb["sheet1"]["C3"].value == "Total: 1,200 yen2"
        assert wb["sheet1"]["A12"].value[0].font.b is True

    # A loaded file's rich text survives an edit and save.
    loaded.set_range("H1", [["new"]])
    path2 = os.path.join(tmp, "vm2.xlsx")
    loaded.save_workbook(path2)
    if openpyxl is not None:
        assert real_runs(path2, "sheet1", "B2")[1][:2] == ("1,200", True)


def wrapper(tmp: str) -> None:
    wb = compat.Workbook()
    ws = wb.active
    red = compat.InlineFont(rFont="Meiryo", color="FF0000", b=True, sz=12)
    rich = compat.CellRichText("売上: ", compat.TextBlock(red, "120"), " 万円")
    ws["A1"] = rich
    ws["A2"] = "plain"
    value = ws["A1"].value
    assert isinstance(value, compat.CellRichText), value
    assert str(value) == "売上: 120 万円"
    assert value.as_list() == ["売上: ", "120", " 万円"]
    assert value[1] == compat.TextBlock(red, "120")
    assert value[1].font.color == "FF0000"
    assert ws["A2"].value == "plain"
    # openpyxl module paths.
    assert compat.cell.rich_text.CellRichText is compat.CellRichText
    assert compat.cell.text.InlineFont is compat.InlineFont
    assert compat.cell.rich_text.TextBlock is compat.TextBlock
    try:
        compat.CellRichText(["ok", 3])
    except TypeError:
        pass
    else:
        raise AssertionError("non-str item accepted")
    path = os.path.join(tmp, "wrapper.xlsx")
    wb.save(path)

    plain = compat.load_workbook(path)
    assert plain.active["A1"].value == "売上: 120 万円"
    rich_wb = compat.load_workbook(path, rich_text=True)
    back = rich_wb.active["A1"].value
    assert isinstance(back, compat.CellRichText)
    assert back[1].text == "120" and back[1].font.b is True and back[1].font.rFont == "Meiryo"
    assert rich_wb.active["A2"].value == "plain"

    if openpyxl is not None:
        assert real_runs(path, "Sheet", "A1") == [
            ("売上: ", None, None, None, None, None, None, None),
            ("120", True, None, "FFFF0000", 12.0, None, None, "Meiryo"),
            (" 万円", None, None, None, None, None, None, None),
        ]


def openpyxl_made_file(tmp: str) -> None:
    """Rich text written by openpyxl reads back through both APIs."""
    if openpyxl is None:
        return
    real = openpyxl.Workbook()
    real.active["A1"] = RealRich(
        "x = ", RealBlock(RealFont(i=True), "a"), RealBlock(RealFont(vertAlign="superscript"), "2"))
    path = os.path.join(tmp, "real.xlsx")
    real.save(path)
    vm = elixcee.load_workbook(path)
    assert vm.get_range("A1") == [["x = a2"]]
    assert vm.get_rich_text("A1") == [
        {"text": "x = "},
        {"text": "a", "italic": True},
        {"text": "2", "vert_align": "superscript"},
    ], vm.get_rich_text("A1")
    wb = compat.load_workbook(path, rich_text=True)
    value = wb.active["A1"].value
    assert value[2].font.vertAlign == "superscript"
    # Round trip through elixcee keeps openpyxl's view of it.
    out = os.path.join(tmp, "real-out.xlsx")
    wb.active["B1"] = 1
    wb.save(out)
    # openpyxl writes rich text as inline strings; their runs used to be
    # dropped on save.
    runs = real_runs(out, "Sheet", "A1")
    assert [r[0] for r in runs] == ["x = ", "a", "2"]
    assert runs[1][2] is True and runs[2][6] == "superscript", runs
    # Without rich_text=True the wrapper reads plain text, like openpyxl.
    assert compat.load_workbook(path).active["A1"].value == "x = a2"


def main() -> None:
    with tempfile.TemporaryDirectory() as tmp:
        vm_api(tmp)
        wrapper(tmp)
        openpyxl_made_file(tmp)
    print("rich text: ok" + ("" if openpyxl else " (openpyxl not installed)"))


if __name__ == "__main__":
    main()
