//! Regressions found by running elixcee over real-world workbooks
//! (compat/realworld). Each test reproduces one shape seen in the wild with a
//! small synthetic file, so no third-party workbook is needed.

use elixcee::{reader, save_workbook, vm::Vm};
use serde_json::Value;
use std::fs;
use std::io::{Read, Write};
use std::path::{Path, PathBuf};
use std::process::Command;

fn temp_dir(name: &str) -> PathBuf {
    let dir = std::env::temp_dir().join(format!("elixcee-realworld-{name}-{}", std::process::id()));
    fs::create_dir_all(&dir).unwrap();
    dir
}

fn write_zip(path: &Path, parts: &[(&str, String)]) {
    let file = fs::File::create(path).unwrap();
    let mut zip = zip::ZipWriter::new(file);
    let options = zip::write::SimpleFileOptions::default();
    for (name, body) in parts {
        zip.start_file(*name, options).unwrap();
        zip.write_all(body.as_bytes()).unwrap();
    }
    zip.finish().unwrap();
}

fn read_part(path: &Path, name: &str) -> String {
    let mut zip = zip::ZipArchive::new(fs::File::open(path).unwrap()).unwrap();
    let mut out = String::new();
    zip.by_name(name).unwrap().read_to_string(&mut out).unwrap();
    out
}

const CONTENT_TYPES: &str = concat!(
    "<?xml version=\"1.0\" encoding=\"UTF-8\"?>",
    "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">",
    "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>",
    "<Default Extension=\"xml\" ContentType=\"application/xml\"/>",
    "<Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/>",
    "<Override PartName=\"/xl/worksheets/sheet1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/>",
    "</Types>"
);

const ROOT_RELS: &str = concat!(
    "<?xml version=\"1.0\" encoding=\"UTF-8\"?>",
    "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">",
    "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"xl/workbook.xml\"/>",
    "</Relationships>"
);

const WORKBOOK_RELS: &str = concat!(
    "<?xml version=\"1.0\" encoding=\"UTF-8\"?>",
    "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">",
    "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet1.xml\"/>",
    "</Relationships>"
);

fn minimal_xlsx(path: &Path, workbook: &str, sheet: &str, bom: bool) {
    let b = if bom { "\u{feff}" } else { "" };
    write_zip(
        path,
        &[
            ("[Content_Types].xml", format!("{b}{CONTENT_TYPES}")),
            ("_rels/.rels", format!("{b}{ROOT_RELS}")),
            ("xl/workbook.xml", format!("{b}{workbook}")),
            ("xl/_rels/workbook.xml.rels", format!("{b}{WORKBOOK_RELS}")),
            ("xl/worksheets/sheet1.xml", format!("{b}{sheet}")),
        ],
    );
}

const WORKBOOK: &str = concat!(
    "<?xml version=\"1.0\" encoding=\"utf-8\"?>",
    "<workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" ",
    "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">",
    "<sheets><sheet name=\"Data\" sheetId=\"1\" r:id=\"rId1\"/></sheets></workbook>"
);

const SHEET: &str = concat!(
    "<?xml version=\"1.0\" encoding=\"utf-8\"?>",
    "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">",
    "<sheetData><row r=\"1\">",
    "<c r=\"A1\" t=\"inlineStr\"><is><t>ABC_x000D_DEF</t></is></c>",
    "<c r=\"B1\" t=\"str\"><f>\"x\"&amp;CHAR(9)</f><v>x_x0009_</v></c>",
    "<c r=\"C1\"><v>7</v></c>",
    "</row></sheetData></worksheet>"
);

/// ClosedXML, EPPlus and the Open XML SDK start every part with a UTF-8 byte
/// order mark; 196 of 2,911 corpus files failed to open before.
#[test]
fn parts_with_a_utf8_bom_are_read() {
    let dir = temp_dir("bom");
    let path = dir.join("bom.xlsx");
    minimal_xlsx(&path, WORKBOOK, SHEET, true);
    let sheets = reader::read_workbook(path.to_str().unwrap()).unwrap();
    assert_eq!(sheets[0].name, "Data");
    assert!(matches!(
        sheets[0].cells.get(&(1, 3)),
        Some(reader::SheetCell::Integer(7) | reader::SheetCell::Float(_))
    ));
    let _ = fs::remove_dir_all(dir);
}

/// `_xHHHH_` escapes are decoded on read and written back on save.
#[test]
fn ooxml_character_escapes_round_trip() {
    let dir = temp_dir("xstring");
    let path = dir.join("in.xlsx");
    let out = dir.join("out.xlsx");
    minimal_xlsx(&path, WORKBOOK, SHEET, false);
    let sheets = reader::read_workbook(path.to_str().unwrap()).unwrap();
    assert_eq!(
        sheets[0].cells.get(&(1, 1)),
        Some(&reader::SheetCell::Str("ABC\rDEF".into()))
    );
    assert_eq!(
        sheets[0].cells.get(&(1, 2)),
        Some(&reader::SheetCell::Str("x\t".into()))
    );

    // A control character XML cannot carry is written as an escape, so the
    // saved file stays well-formed and reads back the same.
    let mut vm = Vm::new();
    vm.load_workbook_file(path.to_str().unwrap()).unwrap();
    vm.set_active_sheet("Data").unwrap();
    vm.write_rect(
        "Data",
        (2, 1),
        &[vec![elixcee::types::Variant::Str("bell\u{7}".into())]],
    );
    save_workbook(&vm, out.to_str().unwrap()).unwrap();
    let back = reader::read_workbook(out.to_str().unwrap()).unwrap();
    assert_eq!(
        back[0].cells.get(&(2, 1)),
        Some(&reader::SheetCell::Str("bell\u{7}".into()))
    );
    assert_eq!(
        back[0].cells.get(&(1, 1)),
        Some(&reader::SheetCell::Str("ABC\rDEF".into()))
    );
    let _ = fs::remove_dir_all(dir);
}

/// Excel 2010+ icon sets and data bars live in `<extLst>` as
/// `<x14:conditionalFormatting>`. They were lifted to the top level of the
/// saved worksheet, outside any `x14` namespace declaration.
#[test]
fn extension_conditional_formatting_is_not_lifted_out_of_extlst() {
    let dir = temp_dir("x14cf");
    let path = dir.join("in.xlsx");
    let out = dir.join("out.xlsx");
    let sheet = concat!(
        "<?xml version=\"1.0\" encoding=\"UTF-8\"?>",
        "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">",
        "<sheetData><row r=\"1\"><c r=\"A1\"><v>1</v></c></row></sheetData>",
        "<conditionalFormatting sqref=\"A1\"><cfRule type=\"cellIs\" priority=\"1\" operator=\"greaterThan\"><formula>0</formula></cfRule></conditionalFormatting>",
        "<extLst><ext xmlns:x14=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main\" uri=\"{78C0D931-6437-407d-A8EE-F0AAD7539E65}\">",
        "<x14:conditionalFormattings><x14:conditionalFormatting xmlns:xm=\"http://schemas.microsoft.com/office/excel/2006/main\">",
        "<x14:cfRule type=\"iconSet\" priority=\"2\" id=\"{DA7ABA51-AAAA-BBBB-0001-000000000001}\"><x14:iconSet iconSet=\"3Triangles\"/></x14:cfRule>",
        "<xm:sqref>A1</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst>",
        "</worksheet>"
    );
    minimal_xlsx(&path, WORKBOOK, sheet, false);
    let mut vm = Vm::new();
    vm.load_workbook_file(path.to_str().unwrap()).unwrap();
    save_workbook(&vm, out.to_str().unwrap()).unwrap();
    let xml = read_part(&out, "xl/worksheets/sheet1.xml");
    assert!(
        xml.contains("<conditionalFormatting sqref=\"A1\">"),
        "{xml}"
    );
    assert!(!xml.contains("<x14:conditionalFormatting"), "{xml}");
    let _ = fs::remove_dir_all(dir);
}

/// A Strict OOXML workbook's `<workbookView xr2:uid=...>` is copied verbatim;
/// its root's `xmlns:xr2` declaration must come along.
#[test]
fn strict_workbook_keeps_namespace_declarations_used_by_copied_elements() {
    let dir = temp_dir("strict");
    let path = dir.join("in.xlsx");
    let out = dir.join("out.xlsx");
    let workbook = concat!(
        "<?xml version=\"1.0\" encoding=\"UTF-8\"?>",
        "<workbook xmlns=\"http://purl.oclc.org/ooxml/spreadsheetml/main\" ",
        "xmlns:r=\"http://purl.oclc.org/ooxml/officeDocument/relationships\" ",
        "xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\" mc:Ignorable=\"xr2\" ",
        "xmlns:xr2=\"http://schemas.microsoft.com/office/spreadsheetml/2015/revision2\" conformance=\"strict\">",
        "<bookViews><workbookView xWindow=\"0\" yWindow=\"0\" windowWidth=\"100\" windowHeight=\"100\" ",
        "xr2:uid=\"{00000000-000D-0000-FFFF-FFFF00000000}\"/></bookViews>",
        "<sheets><sheet name=\"Data\" sheetId=\"1\" r:id=\"rId1\"/></sheets></workbook>"
    );
    let sheet = concat!(
        "<?xml version=\"1.0\" encoding=\"UTF-8\"?>",
        "<worksheet xmlns=\"http://purl.oclc.org/ooxml/spreadsheetml/main\">",
        "<sheetData><row r=\"1\"><c r=\"A1\"><v>1</v></c></row></sheetData></worksheet>"
    );
    minimal_xlsx(&path, workbook, sheet, false);
    let mut vm = Vm::new();
    vm.load_workbook_file(path.to_str().unwrap()).unwrap();
    save_workbook(&vm, out.to_str().unwrap()).unwrap();
    let xml = read_part(&out, "xl/workbook.xml");
    assert!(xml.contains("xr2:uid="), "{xml}");
    assert!(
        xml.contains(
            "xmlns:xr2=\"http://schemas.microsoft.com/office/spreadsheetml/2015/revision2\""
        ),
        "{xml}"
    );
    assert!(!xml.contains("purl.oclc.org"), "{xml}");
    let _ = fs::remove_dir_all(dir);
}

fn run_vba(name: &str, source: &str, entry: &str) -> Value {
    let dir = temp_dir(name);
    let path = dir.join("Module1.bas");
    fs::write(&path, source).unwrap();
    let output = Command::new(env!("CARGO_BIN_EXE_elixcee"))
        .args([path.to_str().unwrap(), entry, "--json"])
        .output()
        .unwrap();
    let stdout = String::from_utf8(output.stdout).unwrap();
    let _ = fs::remove_dir_all(dir);
    serde_json::from_str(stdout.trim()).unwrap_or_else(|_| panic!("{stdout}"))
}

fn cell(json: &Value, address: &str) -> Value {
    json["cells"]
        .as_array()
        .unwrap()
        .iter()
        .find(|c| c["address"] == address)
        .map(|c| c["value"].clone())
        .unwrap_or(Value::Null)
}

/// Japanese procedure and variable names, `Global` declarations, the
/// `Attribute` lines inside recorded macros, and `Rnd`/`Randomize`.
#[test]
fn real_world_vba_module_shapes_run() {
    let source = "Attribute VB_Name = \"Module1\"\r\n\
Global gCount As Long\r\n\
Global Const MAXN = 3\r\n\
\r\n\
Sub 集計()\r\n\
Attribute 集計.VB_Description = \"recorded\"\r\n\
Attribute 集計.VB_ProcData.VB_Invoke_Func = \"q\\n14\"\r\n\
    Dim 合計 As Long, i As Long\r\n\
    Randomize 7\r\n\
    For i = 1 To MAXN\r\n\
        合計 = 合計 + i\r\n\
    Next\r\n\
    gCount = 合計\r\n\
    Range(\"A1\").Value = 合計\r\n\
    Range(\"A2\").Value = gCount\r\n\
    Dim r As Double: r = Rnd()\r\n\
    Range(\"A3\").Value = (r >= 0 And r < 1)\r\n\
    Range(\"A4\").Value = (Rnd(-1) = Rnd(-1))\r\n\
    Range(\"A5\").Value = (Rnd(0) = Rnd(0))\r\n\
    Range(\"A6\").Value = Int(Rnd() * 10) <= 9\r\n\
End Sub\r\n";
    let json = run_vba("vba-shapes", source, "集計");
    assert_eq!(json["ok"], true, "{json}");
    assert_eq!(json["skipped"], Value::Array(vec![]), "{json}");
    assert_eq!(cell(&json, "A1"), 6);
    assert_eq!(cell(&json, "A2"), 6);
    for address in ["A3", "A4", "A5", "A6"] {
        assert_eq!(cell(&json, address), true, "{address}: {json}");
    }

    let dir = temp_dir("vba-check");
    let path = dir.join("Module1.bas");
    fs::write(&path, source).unwrap();
    let check = Command::new(env!("CARGO_BIN_EXE_elixcee"))
        .args(["check", path.to_str().unwrap(), "--json"])
        .output()
        .unwrap();
    let verdict: Value = serde_json::from_slice(&check.stdout).unwrap();
    assert_eq!(verdict["ok"], true, "{verdict}");
    assert_eq!(verdict["diagnostics"], Value::Array(vec![]), "{verdict}");
    let _ = fs::remove_dir_all(dir);
}

/// Formula results that differed from the values Excel cached in
/// real-world workbooks.
#[test]
fn formulas_match_excel_cached_values() {
    let source = "Sub T()\n\
  Range(\"A1\").Value = 1: Range(\"A2\").Value = -2: Range(\"A3\").Value = 3\n\
  Range(\"B1\").Formula = \"=A9\"\n\
  Range(\"B2\").Formula = \"=SUMPRODUCT(--(A1:A3))\"\n\
  Range(\"B3\").Formula = \"=SUMPRODUCT(--(G1:G3))\"\n\
  Range(\"B4\").Formula = \"=SUM(COUNTIFS(A1:A3,{1,3}))\"\n\
  Range(\"B5\").Formula = \"=SUM(COUNTIF(A1:A3,{1,3,-2}))\"\n\
  Range(\"B6\").Formula = \"=_xlfn.FLOOR.MATH(-23.5,1,-1)\"\n\
  Range(\"B7\").Formula = \"=_xlfn.FLOOR.MATH(-23.5)\"\n\
  Range(\"B8\").Formula = \"=_xlfn.CEILING.MATH(-23.5,2,1)\"\n\
  Range(\"B9\").Formula = \"=_xlfn.CEILING.MATH(-23.5,2)\"\n\
  Range(\"B10\").Formula = \"=FLOOR(2.5,-1)\"\n\
  Range(\"B11\").Formula = \"=VALUE(#REF!)\"\n\
  Range(\"B12\").Formula = \"=VALUE(\"\"12\"\")\"\n\
End Sub\n";
    let json = run_vba("formulas", source, "T");
    assert_eq!(json["ok"], true, "{json}");
    assert_eq!(cell(&json, "B1"), 0);
    assert_eq!(cell(&json, "B2"), 2);
    assert_eq!(cell(&json, "B3"), 0);
    assert_eq!(cell(&json, "B4"), 2);
    assert_eq!(cell(&json, "B5"), 3);
    assert_eq!(cell(&json, "B6"), -23);
    assert_eq!(cell(&json, "B7"), -24);
    assert_eq!(cell(&json, "B8"), -24);
    assert_eq!(cell(&json, "B9"), -22);
    assert_eq!(cell(&json, "B10"), "#NUM!");
    assert_eq!(cell(&json, "B11"), "#REF!");
    assert_eq!(cell(&json, "B12"), 12);
}
