"""Page setup, print area/titles, tab colour, sheet visibility and defined
names: Vm methods and the elixcee.openpyxl wrapper. When openpyxl is
installed, the saved file is read back with it to check what Excel sees."""

from __future__ import annotations

import os
import tempfile
import zipfile

import elixcee
import elixcee.openpyxl as compat

try:
    import openpyxl
except ImportError:  # pragma: no cover - openpyxl is optional
    openpyxl = None


def expect_value_error(fn, *args, **kwargs) -> None:
    try:
        fn(*args, **kwargs)
    except ValueError:
        return
    raise AssertionError(f"{fn.__name__}{args}{kwargs} did not raise ValueError")


def vm_api(tmp: str) -> None:
    vm = elixcee.Vm()
    vm.set_sheet("Report")
    vm.set_range("A1:B2", [[1, 2], [3, 4]])
    vm.set_sheet("Data")
    vm.set_sheet("Report")

    defaults = vm.page_setup()
    assert defaults["orientation"] == "portrait" and defaults["scale"] == 100, defaults
    assert defaults["print_area"] is None and abs(defaults["margin_left"] - 0.7) < 1e-9

    vm.set_page_setup(orientation="landscape", paper_size=9, fit_to_width=1, fit_to_height=0)
    vm.set_page_margins(left=0.5, right=0.5, top=1.0, header=0.4)
    vm.set_print_options(grid_lines=True, horizontal_centered=True)
    vm.set_header_footer(center_header="Monthly report", right_footer="&P / &N")
    vm.set_print_area("A1:B20")
    vm.set_print_titles(rows="1:1", cols="A:A")
    vm.set_tab_color("1072BA")
    vm.set_tab_color("#ff0000", sheet="Data")
    vm.set_sheet_state("Data", "hidden")
    vm.set_defined_name("Rate", "Report!$B$1")
    vm.set_defined_name("Local", "Report!$A$1:$A$2", sheet="Report")
    vm.set_defined_name("Tmp", "1")
    assert vm.remove_defined_name("Tmp") is True
    assert vm.remove_defined_name("Tmp") is False

    setup = vm.page_setup()
    assert setup["orientation"] == "landscape" and setup["paper_size"] == 9, setup
    assert setup["fit_to_page"] and setup["scale"] is None and setup["fit_to_width"] == 1
    assert abs(setup["margin_top"] - 1.0) < 1e-9 and setup["grid_lines"]
    assert setup["center_header"] == "Monthly report" and setup["right_footer"] == "&P / &N"
    assert setup["print_area"] == "$A$1:$B$20", setup["print_area"]
    assert vm.tab_color() == "FF1072BA" and vm.tab_color(sheet="Data") == "FFFF0000"
    assert vm.sheet_state("Data") == "hidden"
    names = vm.defined_names()
    assert names.get("Rate") == "Report!$B$1" and "Tmp" not in names, names

    # Invalid input changes nothing.
    expect_value_error(vm.set_page_setup, orientation="sideways")
    expect_value_error(vm.set_page_setup, scale=50, fit_to_width=1)
    expect_value_error(vm.set_page_setup, scale=5)
    expect_value_error(vm.set_page_margins, left=-1.0)
    expect_value_error(vm.set_print_titles, rows="A:A")
    expect_value_error(vm.set_print_area, "not a range")
    expect_value_error(vm.set_tab_color, "blue")
    expect_value_error(vm.set_sheet_state, "Report", "hidden")  # active sheet
    expect_value_error(vm.set_sheet_state, "Data", "gone")
    expect_value_error(vm.set_defined_name, "_xlnm.Print_Area", "A1")
    expect_value_error(vm.set_page_setup, orientation="portrait", sheet="Nope")
    assert vm.page_setup()["orientation"] == "landscape"

    path = os.path.join(tmp, "vm.xlsx")
    vm.save_workbook(path)
    with zipfile.ZipFile(path) as z:
        workbook_xml = z.read("xl/workbook.xml").decode()
    assert "_xlnm.Print_Area" in workbook_xml and "_xlnm.Print_Titles" in workbook_xml
    assert 'name="Tmp"' not in workbook_xml

    # Reload: settings survive, and the removal of a loaded name is saved.
    again = elixcee.load_workbook(path)
    assert again.tab_color("Report") == "FF1072BA"
    assert again.sheet_state("Data") == "hidden"
    assert "Rate" in again.defined_names()
    assert again.remove_defined_name("Rate") is True
    assert "Rate" not in again.defined_names()
    path2 = os.path.join(tmp, "vm2.xlsx")
    again.save_workbook(path2)
    with zipfile.ZipFile(path2) as z:
        workbook_xml = z.read("xl/workbook.xml").decode()
    assert 'name="Rate"' not in workbook_xml and "_xlnm.Print_Area" in workbook_xml, workbook_xml

    if openpyxl is not None:
        wb = openpyxl.load_workbook(path)
        ws = wb["Report"]
        assert ws.page_setup.orientation == "landscape"
        assert str(ws.page_setup.paperSize) == "9"
        assert ws.sheet_properties.pageSetUpPr.fitToPage
        assert ws.page_setup.fitToWidth == 1 and ws.page_setup.fitToHeight == 0
        assert ws.page_margins.left == 0.5 and ws.page_margins.top == 1.0
        assert ws.print_options.gridLines and ws.print_options.horizontalCentered
        assert ws.oddHeader.center.text == "Monthly report"
        assert ws.oddFooter.right.text == "&P / &N"
        assert ws.print_area == "'Report'!$A$1:$B$20" or ws.print_area == "Report!$A$1:$B$20", ws.print_area
        assert ws.print_title_rows == "$1:$1" and ws.print_title_cols == "$A:$A"
        assert ws.sheet_properties.tabColor.rgb == "FF1072BA"
        assert wb["Data"].sheet_state == "hidden"
        assert wb.defined_names["Rate"].attr_text == "Report!$B$1"
        assert "Local" in ws.defined_names


def wrapper_api(tmp: str) -> None:
    wb = compat.Workbook()
    ws = wb.active
    ws.title = "Sales"
    ws.append(["Month", "Total"])
    ws.append(["Jan", 10])
    other = wb.create_sheet("Hidden")

    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = "9"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins.left = 0.25
    ws.page_margins = compat.PageMargins(left=0.4, right=0.4, top=0.5, bottom=0.5)
    ws.print_options.gridLines = True
    ws.oddHeader.center.text = "Sales"
    ws.header_footer.oddFooter.right.text = "Page &P"
    ws.print_area = "A1:B10"
    ws.print_title_rows = "1:1"
    ws.sheet_properties.tabColor = "00B050"
    other.sheet_state = "hidden"
    wb.defined_names["Total"] = compat.DefinedName("Total", attr_text="Sales!$B$2")
    wb.defined_names.add(compat.workbook.defined_name.DefinedName("Gone", attr_text="1"))
    del wb.defined_names["Gone"]
    ws.defined_names["Months"] = compat.DefinedName("Months", attr_text="Sales!$A$2:$A$13")

    assert ws.page_setup.orientation == "landscape" and ws.page_setup.paperSize == 9
    assert ws.sheet_properties.pageSetUpPr.fitToPage
    assert ws.page_margins.left == 0.4
    assert ws.print_area == "Sales!$A$1:$B$10", ws.print_area
    assert ws.print_title_rows == "1:1"
    assert ws.sheet_properties.tabColor == "FF00B050"
    assert other.sheet_state == "hidden"
    assert wb.defined_names["Total"] == "Sales!$B$2"
    assert "Gone" not in wb.defined_names
    try:
        ws.sheet_state = "hidden"
    except ValueError:
        pass
    else:
        raise AssertionError("hiding the active sheet should fail")

    path = os.path.join(tmp, "wrapper.xlsx")
    wb.save(path)
    if openpyxl is not None:
        real = openpyxl.load_workbook(path)
        rws = real["Sales"]
        assert rws.page_setup.orientation == "landscape"
        assert rws.sheet_properties.pageSetUpPr.fitToPage
        assert rws.page_margins.left == 0.4 and rws.page_margins.bottom == 0.5
        assert rws.oddHeader.center.text == "Sales" and rws.oddFooter.right.text == "Page &P"
        assert rws.print_title_rows == "$1:$1"
        assert rws.sheet_properties.tabColor.rgb == "FF00B050"
        assert real["Hidden"].sheet_state == "hidden"
        assert real.defined_names["Total"].attr_text == "Sales!$B$2"
        assert "Gone" not in real.defined_names
        assert "Months" in rws.defined_names


def main() -> None:
    with tempfile.TemporaryDirectory() as tmp:
        vm_api(tmp)
        wrapper_api(tmp)
    print("print settings: ok")


if __name__ == "__main__":
    main()
