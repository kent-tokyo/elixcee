//! Every kind of VBA-made formatting and sheet feature, saved, reopened,
//! edited again and saved over the loaded package.

use elixcee::vm::Vm;
use elixcee::{parser, save_workbook_verified};

const BUILD: &str = r#"Sub T()
Range("A1:C1").Value = Array("Name", "Qty", "Day")
Range("A2:C2").Value = Array("a & <b>", 5, DateSerial(2024, 1, 2))
Range("A3:C3").Value = Array("  spaced  ", True, CVErr(2007))
Range("D2").Formula = "=B2*2"
Range("A1:C1").Font.Bold = True
Range("A1").Font.Italic = True
Range("A1").Font.Name = "Arial"
Range("A1").Interior.Color = RGB(200, 10, 10)
Range("B2").NumberFormat = "0.000"
Range("B2").HorizontalAlignment = -4108
Range("B2").VerticalAlignment = -4160
Range("B2").WrapText = True
Range("B2").IndentLevel = 2
Range("B2").Locked = False
Range("B2").FormulaHidden = True
Range("A1:C3").Borders.LineStyle = 1
Range("A1:C3").BorderAround 1, -4138
Range("E1:F2").Merge
Range("A2").AddComment "note <x>"
ActiveSheet.Hyperlinks.Add Range("A3"), "http://example.com/?a=1&b=2", , "tip", "link"
ActiveSheet.Hyperlinks.Add Range("A4"), "", "Sheet2!A1"
Range("B1:B3").Validation.Add 1, 1, 1, "1", "10"
Range("C1:C3").Validation.Add 3, 1, 1, "x,y"
Range("B1:B3").FormatConditions.Add 1, 5, "3"
Range("B1:B3").FormatConditions(1).Interior.Color = 255
Range("B1:B3").FormatConditions.AddDatabar
Range("B1:B3").FormatConditions.AddColorScale 3
Range("B1:B3").FormatConditions.AddTop10
Range("B1:B3").FormatConditions.AddUniqueValues
Range("B1:B3").FormatConditions.AddAboveAverage
Columns("A").ColumnWidth = 25
Rows(1).RowHeight = 30
Rows(5).Hidden = True
Columns("G").Hidden = True
ActiveWindow.FreezePanes = True
ActiveSheet.Tab.Color = 255
With ActiveSheet.PageSetup
.Orientation = 2
.PaperSize = 9
.Zoom = False
.FitToPagesWide = 1
.FitToPagesTall = 2
.PrintArea = "$A$1:$D$5"
.PrintTitleRows = "$1:$1"
.CenterHeader = "h &P"
.LeftFooter = "f"
.LeftMargin = 36
.CenterHorizontally = True
.PrintGridlines = True
.BlackAndWhite = True
.Order = 2
.FirstPageNumber = 3
End With
ActiveSheet.HPageBreaks.Add Range("A10")
ActiveSheet.VPageBreaks.Add Range("H1")
Range("A1:B2").Name = "Block"
ActiveWorkbook.Names.Add "Total", "=Sheet1!$B$2"
Range("A1:D3").AutoFilter
ActiveSheet.Protect "pw"
Sheets.Add.Name = "Sheet2"
Sheets("Sheet2").Range("A1").Value = 1
Sheets("Sheet2").Range("A1:B1").Value = Array("H1", "H2")
Set lo = Sheets("Sheet2").ListObjects.Add(1, Sheets("Sheet2").Range("A1:B3"), , 1)
Sheets("Sheet1").Activate
Sheets("Sheet2").Visible = False
End Sub
"#;

const EDIT: &str = r#"Sub T()
Sheets("Sheet1").Unprotect "pw"
Sheets("Sheet1").Range("A2").Value = "changed"
Sheets("Sheet1").Range("A2").Font.Color = 255
Sheets("Sheet1").Range("A1:C3").Borders(9).LineStyle = -4119
Sheets("Sheet1").Range("E1:F2").UnMerge
Sheets("Sheet1").Range("G3:H4").Merge
Sheets("Sheet1").Rows(2).Insert
Sheets("Sheet1").Columns("B").Delete
Sheets("Sheet1").Range("A1").Validation.Delete
Sheets("Sheet1").Cells.FormatConditions.Delete
Sheets("Sheet1").Name = "Renamed"
Sheets("Renamed").Copy After:=Sheets(Sheets.Count)
Sheets.Add.Name = "Third"
Sheets("Third").Range("A1").Formula = "=Renamed!A2"
Sheets("Third").Move Before:=Sheets(1)
End Sub
"#;

fn run(vm: &mut Vm, source: &str) {
    vm.print_msgbox = false;
    let program = parser::parse(source).unwrap();
    vm.run_sub(&program, "T")
        .unwrap_or_else(|e| panic!("{e} at {:?}", vm.current_span()));
}

#[test]
fn features_survive_save_reload_and_edit() {
    let dir = std::env::temp_dir().join(format!("elixcee-roundtrip-{}", std::process::id()));
    std::fs::create_dir_all(&dir).unwrap();
    let path = |name: &str| dir.join(name).to_str().unwrap().to_string();

    let mut vm = Vm::new();
    run(&mut vm, BUILD);
    for name in ["one.xlsx", "one.ods"] {
        save_workbook_verified(&vm, &path(name)).unwrap_or_else(|e| panic!("{name}: {e}"));
        let mut again = Vm::new();
        again.load_workbook_file(&path(name)).unwrap();
    }

    let mut vm = Vm::new();
    vm.load_workbook_file(&path("one.xlsx")).unwrap();
    // Untouched save of a loaded package.
    save_workbook_verified(&vm, &path("same.xlsx")).unwrap();
    run(&mut vm, EDIT);
    save_workbook_verified(&vm, &path("two.xlsx")).unwrap();
    let mut again = Vm::new();
    again.load_workbook_file(&path("two.xlsx")).unwrap();
    run(
        &mut again,
        "Sub T()\nIf Sheets(\"Renamed\").Range(\"A3\").Value <> \"changed\" Then Err.Raise 5\nEnd Sub\n",
    );
    // And once more over the second generation.
    save_workbook_verified(&again, &path("three.xlsx")).unwrap();
    let _ = std::fs::remove_dir_all(dir);
}
