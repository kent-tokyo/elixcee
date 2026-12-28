//! Public `Vm` APIs that no macro, CLI command or binding test reaches.

use std::io::Read;

use elixcee::types::Variant;
use elixcee::vm::Vm;
use elixcee::vm::protection::{SheetProtectionSpec, WorkbookProtectionSpec, legacy_password_hash};
use elixcee::vm::rich_text::{RunFont, TextRun};
use elixcee::{parser, save_workbook_verified};

fn run(vm: &mut Vm, body: &str) {
    vm.print_msgbox = false;
    let program = parser::parse(&format!("Sub T()\n{body}\nEnd Sub\n")).unwrap();
    vm.run_sub(&program, "T").unwrap();
}

struct Dir(std::path::PathBuf);

impl Dir {
    fn new(name: &str) -> Self {
        let dir = std::env::temp_dir().join(format!("elixcee-api-{name}-{}", std::process::id()));
        std::fs::create_dir_all(&dir).unwrap();
        Dir(dir)
    }

    fn path(&self, name: &str) -> String {
        self.0.join(name).to_str().unwrap().to_string()
    }
}

impl Drop for Dir {
    fn drop(&mut self) {
        let _ = std::fs::remove_dir_all(&self.0);
    }
}

fn part(path: &str, name: &str) -> String {
    let mut zip = zip::ZipArchive::new(std::fs::File::open(path).unwrap()).unwrap();
    let mut text = String::new();
    zip.by_name(name)
        .unwrap()
        .read_to_string(&mut text)
        .unwrap();
    text
}

/// A workbook with two sheets, and the key of each.
fn two_sheets() -> (Vm, String, String) {
    let mut vm = Vm::new();
    run(
        &mut vm,
        "Range(\"A1:B2\").Value = 1\nSheets.Add.Name = \"Other\"\nSheets(\"Sheet1\").Activate",
    );
    (vm, "sheet1".to_string(), "other".to_string())
}

#[test]
fn page_setup_properties_and_snapshots() {
    let (mut vm, sheet, _) = two_sheets();
    let before = vm.page_setup_snapshot(&sheet);
    vm.set_page_setup_property(&sheet, "Orientation", &Variant::Integer(2))
        .unwrap();
    assert_eq!(
        vm.page_setup_property(&sheet, "orientation").unwrap(),
        Variant::Integer(2)
    );
    let landscape = vm.page_setup_snapshot(&sheet);
    vm.restore_page_setup_snapshot(&sheet, before.clone());
    assert_eq!(vm.page_setup_snapshot(&sheet), before);
    vm.restore_page_setup_snapshot(&sheet, landscape.clone());
    assert_eq!(vm.page_setup_snapshot(&sheet), landscape);
    assert!(
        vm.set_page_setup_property(&sheet, "nope", &Variant::Empty)
            .unwrap_err()
            .contains("unknown page setup property")
    );
    assert!(
        vm.set_page_setup_property("missing", "orientation", &Variant::Integer(1))
            .unwrap_err()
            .contains("no sheet named")
    );
}

#[test]
fn tab_colors_and_sheet_protection_survive_a_reload() {
    let dir = Dir::new("protect");
    let (mut vm, sheet, other) = two_sheets();
    assert_eq!(vm.tab_color_on_sheet(&sheet).unwrap(), None);
    let argb = vm
        .set_tab_color_on_sheet(&sheet, Some("#ff8800"))
        .unwrap()
        .unwrap();
    assert_eq!(argb, "FFFF8800");
    assert_eq!(vm.set_tab_color_on_sheet(&other, None).unwrap(), None);
    assert!(vm.set_tab_color_on_sheet(&sheet, Some("zz")).is_err());
    assert!(vm.set_tab_color_on_sheet("missing", None).is_err());

    let spec = SheetProtectionSpec::new(Some("pw"), None, &["sort"]).unwrap();
    assert_eq!(spec.password_hash, Some(legacy_password_hash("pw")));
    assert_eq!(vm.sheet_protection(&sheet).unwrap(), None);
    vm.set_sheet_protection(&sheet, Some(spec.clone())).unwrap();
    assert_eq!(vm.sheet_protection(&sheet).unwrap(), Some(spec.clone()));
    assert!(vm.set_sheet_protection("missing", None).is_err());
    assert!(SheetProtectionSpec::new(None, None, &["fly"]).is_err());
    assert!(SheetProtectionSpec::new(None, Some("nothex"), &[]).is_err());

    assert_eq!(vm.workbook_protection().unwrap(), None);
    let book = WorkbookProtectionSpec::new(Some("pw"), None, true, true).unwrap();
    vm.set_workbook_protection(Some(book.clone()));
    assert_eq!(vm.workbook_protection().unwrap(), Some(book.clone()));

    let path = dir.path("p.xlsx");
    save_workbook_verified(&vm, &path).unwrap();
    let mut again = Vm::new();
    again.load_workbook_file(&path).unwrap();
    assert_eq!(again.tab_color_on_sheet(&sheet).unwrap(), Some(argb));
    assert_eq!(again.tab_color_on_sheet(&other).unwrap(), None);
    assert_eq!(again.sheet_protection(&sheet).unwrap(), Some(spec));
    assert_eq!(again.sheet_protection(&other).unwrap(), None);
    assert_eq!(again.workbook_protection().unwrap(), Some(book));

    again.set_sheet_protection(&sheet, None).unwrap();
    again.set_workbook_protection(None);
    let path = dir.path("q.xlsx");
    save_workbook_verified(&again, &path).unwrap();
    let mut third = Vm::new();
    third.load_workbook_file(&path).unwrap();
    assert_eq!(third.sheet_protection(&sheet).unwrap(), None);
    assert_eq!(third.workbook_protection().unwrap(), None);
}

#[test]
fn defined_names_can_be_added_replaced_and_removed() {
    let dir = Dir::new("names");
    let (mut vm, sheet, _) = two_sheets();
    vm.set_defined_name("Total", None, "=Sheet1!$A$1:$B$2")
        .unwrap();
    vm.set_defined_name("Local", Some("Sheet1"), "Sheet1!$A$1")
        .unwrap();
    assert!(vm.set_defined_name("_xlnm.Print_Area", None, "A1").is_err());
    assert!(vm.set_defined_name("Empty", None, " = ").is_err());
    assert!(vm.set_defined_name("X", Some("nowhere"), "A1").is_err());
    assert!(vm.remove_defined_name("Local", Some(&sheet)).unwrap());
    assert!(!vm.remove_defined_name("Local", Some(&sheet)).unwrap());
    let path = dir.path("n.xlsx");
    save_workbook_verified(&vm, &path).unwrap();

    let mut again = Vm::new();
    again.load_workbook_file(&path).unwrap();
    assert!(
        again
            .defined_names()
            .unwrap()
            .keys()
            .any(|k| k.eq_ignore_ascii_case("total"))
    );
    assert!(again.remove_defined_name("Total", None).unwrap());
    assert!(!again.remove_defined_name("Never", None).unwrap());
    let path = dir.path("m.xlsx");
    save_workbook_verified(&again, &path).unwrap();
    assert!(!part(&path, "xl/workbook.xml").contains("Total"));
}

#[test]
fn document_properties_are_merged_into_the_source_part() {
    let dir = Dir::new("props");
    let (mut vm, _, _) = two_sheets();
    vm.set_document_property("title", Some("first")).unwrap();
    vm.set_document_property("creator", Some("a <b>")).unwrap();
    let path = dir.path("one.xlsx");
    save_workbook_verified(&vm, &path).unwrap();
    assert!(part(&path, "docProps/core.xml").contains("first"));

    let mut again = Vm::new();
    again.load_workbook_file(&path).unwrap();
    again
        .set_document_property("title", Some("second"))
        .unwrap();
    assert_eq!(again.document_properties().unwrap()["title"], "second");
    let path = dir.path("two.xlsx");
    save_workbook_verified(&again, &path).unwrap();
    let core = part(&path, "docProps/core.xml");
    assert!(core.contains("second") && !core.contains("first"));
    assert!(core.contains("a &lt;b&gt;"));
}

#[test]
fn rich_text_is_validated_and_survives_a_reload() {
    let dir = Dir::new("rich");
    let (mut vm, sheet, _) = two_sheets();
    let bold = RunFont {
        name: Some("Arial".into()),
        bold: Some(true),
        italic: Some(false),
        strike: Some(true),
        color: Some("FFFF0000".into()),
        size: Some(12.5),
        underline: Some("double".into()),
        vert_align: Some("superscript".into()),
        scheme: Some("minor".into()),
        charset: Some(1),
        family: Some(2),
        theme_color: None,
    };
    let runs = vec![
        TextRun {
            text: "bold ".into(),
            font: Some(bold),
        },
        TextRun {
            text: String::new(),
            font: None,
        },
        TextRun {
            text: "plain".into(),
            font: None,
        },
    ];
    vm.set_rich_text_on_sheet(&sheet, 4, 1, runs).unwrap();
    assert!(
        vm.set_rich_text_on_sheet("missing", 1, 1, Vec::new())
            .is_err()
    );
    for font in [
        RunFont {
            underline: Some("wavy".into()),
            ..Default::default()
        },
        RunFont {
            vert_align: Some("middle".into()),
            ..Default::default()
        },
        RunFont {
            scheme: Some("other".into()),
            ..Default::default()
        },
        RunFont {
            color: Some("red".into()),
            ..Default::default()
        },
        RunFont {
            size: Some(-1.0),
            ..Default::default()
        },
    ] {
        let runs = vec![TextRun {
            text: "x".into(),
            font: Some(font.clone()),
        }];
        assert!(
            vm.set_rich_text_on_sheet(&sheet, 5, 1, runs).is_err(),
            "{font:?}"
        );
    }
    let path = dir.path("r.xlsx");
    save_workbook_verified(&vm, &path).unwrap();
    let mut again = Vm::new();
    again.load_workbook_file(&path).unwrap();
    let runs = again
        .rich_text_on_sheet(&sheet, 4, 1, true)
        .unwrap()
        .unwrap();
    assert_eq!(runs.len(), 2);
    assert_eq!(runs[0].text, "bold ");
    assert_eq!(runs[0].font.as_ref().unwrap().bold, Some(true));
    assert_eq!(runs[1].text, "plain");
    // Writing no runs leaves an empty, undecorated cell.
    again
        .set_rich_text_on_sheet(&sheet, 4, 1, Vec::new())
        .unwrap();
    assert_eq!(again.rich_text_on_sheet(&sheet, 4, 1, true).unwrap(), None);
}

#[test]
fn before_save_handler_runs_only_with_events_on() {
    let source = "Sub Main()\nRange(\"A1\").Value = 1\nEnd Sub\n\
        Sub Workbook_BeforeSave(SaveAsUI As Boolean, Cancel As Boolean)\n\
        Range(\"A2\").Value = 2\nEnd Sub\n";
    let program = parser::parse(source).unwrap();
    for (events, expected) in [(true, Variant::Integer(2)), (false, Variant::Empty)] {
        let mut vm = Vm::new();
        vm.enable_events = events;
        vm.run_sub_for_save(&program, "Main").unwrap();
        run(&mut vm, "Range(\"B1\").Value = Range(\"A2\").Value");
        assert_eq!(vm.get_cell(1, 2), expected, "events: {events}");
    }
    let cancel = "Sub Main()\nEnd Sub\n\
        Sub Workbook_BeforeSave(SaveAsUI As Boolean, Cancel As Boolean)\n\
        Cancel = True\nEnd Sub\n";
    let mut vm = Vm::new();
    vm.enable_events = true;
    assert!(
        vm.run_sub_for_save(&parser::parse(cancel).unwrap(), "Main")
            .is_err()
    );
}

#[test]
fn number_formats_are_translated_into_ods_styles() {
    let dir = Dir::new("ods");
    let formats = [
        "#,##0.00;[Red]-#,##0.00",
        "0%",
        "0.00%",
        "\"total: \"0",
        "\\$0",
        "_(0_)",
        "*-0",
        "[$EUR-407] #,##0",
        "000-0000",
        "# ?/?",
        "0.00E+00",
        "@",
        "yyyy-mm-dd hh:mm:ss AM/PM",
        "[h]:mm:ss",
        "[mm]:ss",
        "mmmm d, dddd yy",
        "h:mm A/P",
        "General",
    ];
    let mut vm = Vm::new();
    for (row, format) in formats.iter().enumerate() {
        let quoted = format.replace('"', "\"\"");
        run(
            &mut vm,
            &format!(
                "Cells({0}, 1).Value = 45000.5\nCells({0}, 1).NumberFormat = \"{quoted}\"",
                row + 1
            ),
        );
    }
    let path = dir.path("f.ods");
    save_workbook_verified(&vm, &path).unwrap();
    let content = part(&path, "content.xml");
    assert!(content.contains("number:percentage-style"));
    assert!(content.contains("number:date-style"));
    assert!(content.contains("total: "));
    let mut again = Vm::new();
    again.load_workbook_file(&path).unwrap();
    for row in 1..=formats.len() as u32 {
        let value = again.get_cell(row, 1);
        assert!(value != Variant::Empty, "row {row}");
    }
}

#[test]
fn dynamic_array_formulas_spill_on_recalculation() {
    let mut vm = Vm::new();
    let formulas = [
        ("C", "=SEQUENCE(2,3)"),
        ("F", "=FILTER(A1:A2,A1:A2>5)"),
        ("G", "=SORT(A1:A2,1,-1)"),
        ("H", "=UNIQUE(A1:A2)"),
        ("I", "=TAKE(A1:A2,1)"),
        ("J", "=DROP(A1:A2,1)"),
        ("K", "=VSTACK(A1:A2,A1:A2)"),
        ("L", "=HSTACK(A1:A2,A1:A2)"),
        ("N", "=CHOOSECOLS(A1:B2,1)"),
        ("O", "=CHOOSEROWS(A1:B2,2)"),
        ("P", "=TOCOL(A1:B2)"),
        ("Q", "=TOROW(A1:B2)"),
        ("V", "=WRAPROWS(A1:A2,1)"),
        ("W", "=WRAPCOLS(A1:A2,1)"),
        ("Y", "=EXPAND(A1:A2,3,2,0)"),
        ("AB", "=SORTBY(A1:A2,A1:A2,-1)"),
        ("AC", "=RANDARRAY(2,2)"),
        ("AF", "=MMULT(A1:B2,A1:B2)"),
        ("AI", "=MAKEARRAY(2,2,LAMBDA(r,c,r*c))"),
        ("AL", "=BYCOL(A1:B2,LAMBDA(c,SUM(c)))"),
        ("AO", "=TEXTSPLIT(\"a,b\",\",\")"),
    ];
    run(
        &mut vm,
        "Range(\"A1\").Value = 5\nRange(\"A2\").Value = 6\nRange(\"B1:B2\").Value = 1",
    );
    // One formula every tenth row, so no spill runs into another.
    for (index, (_, formula)) in formulas.iter().enumerate() {
        let quoted = formula.replace('"', "\"\"");
        let row = 10 * (index + 1);
        run(
            &mut vm,
            &format!("Range(\"D{row}\").Formula = \"{quoted}\""),
        );
    }
    vm.recalculate_all_with_spills().unwrap();
    // (formula number, row offset, column offset, value)
    let expected = [
        (0, 1, 2, 6),  // SEQUENCE(2,3)
        (1, 0, 0, 6),  // FILTER
        (2, 0, 0, 6),  // SORT descending
        (4, 0, 0, 5),  // TAKE
        (5, 0, 0, 6),  // DROP
        (6, 3, 0, 6),  // VSTACK
        (14, 2, 1, 0), // EXPAND pads with 0
        (18, 1, 1, 4), // MAKEARRAY r*c
    ];
    for (formula, row, col, want) in expected {
        let row = 10 * (formula + 1) + row;
        assert_eq!(
            vm.get_cell(row, 4 + col),
            Variant::Integer(want),
            "{}",
            formulas[formula as usize].1
        );
    }
}

/// One cell of every value kind, plus formulas with each kind of result.
const EVERY_KIND: &str = "Range(\"A1:H1\").Value = Array(\"n\", \"f\", \"s\", \"b\", \"d\", \"e\", \"r\", \"x\")\n\
Range(\"A2\").Value = 7\n\
Range(\"B2\").Value = 1.5\n\
Range(\"C2\").Value = \"a;b \"\"q\"\" <&>\" & vbLf & \"line\"\n\
Range(\"D2\").Value = True\n\
Range(\"E2\").Value = DateSerial(2024, 3, 15)\n\
Range(\"F2\").Value = CVErr(2000)\n\
Range(\"F3\").Value = CVErr(2007)\n\
Range(\"F4\").Value = CVErr(2015)\n\
Range(\"F5\").Value = CVErr(2023)\n\
Range(\"F6\").Value = CVErr(2029)\n\
Range(\"F7\").Value = CVErr(2036)\n\
Range(\"F8\").Value = CVErr(2042)\n\
Range(\"E3\").Value = DateSerial(2024, 3, 15) + 0.5\n\
Range(\"E3\").NumberFormat = \"yyyy-mm-dd hh:mm\"\n\
Range(\"G2\").Formula = \"=A2*2\"\n\
Range(\"G3\").Formula = \"=A2>1\"\n\
Range(\"G4\").Formula = \"=1/0\"\n\
Range(\"G5\").Formula = \"=C2&\"\"!\"\"\"\n\
Range(\"G6\").Formula = \"=\"\"\"\"\"\n\
Range(\"H4:H5\").Merge\n\
Range(\"B4:C4\").Merge\n\
Range(\"B4\").Value = False";

#[test]
fn every_value_kind_is_written_to_every_format() {
    let dir = Dir::new("formats");
    let mut vm = Vm::new();
    run(&mut vm, EVERY_KIND);
    vm.recalculate_all().unwrap();
    for name in [
        "a.csv", "a.tsv", "a.html", "a.xml", "a.json", "a.jsonl", "a.md", "a.dbf", "a.slk",
        "a.dif", "a.xls", "a.xlsb", "a.ods", "a.xlsx",
    ] {
        let path = dir.path(name);
        save_workbook_verified(&vm, &path).unwrap_or_else(|e| panic!("{name}: {e}"));
        let mut again = Vm::new();
        again
            .load_workbook_file(&path)
            .unwrap_or_else(|e| panic!("{name}: {e}"));
        // JSON, JSON Lines and dBASE keep records, not a grid of the same shape.
        if ["a.json", "a.jsonl", "a.dbf"].contains(&name) {
            continue;
        }
        run(&mut again, "Range(\"Z100\").Value = Range(\"A2\").Value");
        assert_eq!(again.get_cell(100, 26), Variant::Integer(7), "{name}");
    }
    let html = std::fs::read_to_string(dir.path("a.html")).unwrap();
    assert!(html.contains("colspan=\"2\"") && html.contains("rowspan=\"2\""));
    assert!(html.contains("&lt;&amp;&gt;<br>line"));
    let xml = std::fs::read_to_string(dir.path("a.xml")).unwrap();
    assert!(xml.contains("ss:MergeAcross=\"1\"") && xml.contains("ss:MergeDown=\"1\""));
    assert!(xml.contains("ss:Type=\"DateTime\">2024-03-15T12:00:00.000"));
    let dif = std::fs::read_to_string(dir.path("a.dif")).unwrap();
    assert!(dif.contains("0,0\r\nNA\r\n") && dif.contains("0,0\r\nERROR\r\n"));
    // The same error comes back from each binary format.
    for name in ["a.xls", "a.xlsb"] {
        let mut again = Vm::new();
        again.load_workbook_file(&dir.path(name)).unwrap();
        for row in 2..=8 {
            let want = vm.get_cell(row, 6);
            assert!(matches!(want, Variant::Error(_)), "F{row}: {want:?}");
            assert_eq!(again.get_cell(row, 6), want, "{name} F{row}");
        }
    }
}

#[test]
fn text_formats_keep_dates_of_a_1904_workbook() {
    let dir = Dir::new("1904");
    let mut vm = Vm::new();
    run(
        &mut vm,
        "Range(\"A1\").Value = 100\nRange(\"A1\").NumberFormat = \"yyyy-mm-dd\"\n\
         Range(\"A2\").Value = 100.5\nRange(\"A2\").NumberFormat = \"yyyy-mm-dd hh:mm\"",
    );
    let path = dir.path("a.xlsx");
    save_workbook_verified(&vm, &path).unwrap();
    // Mark the saved package as using the 1904 date system.
    let marked = dir.path("b.xlsx");
    let mut source = zip::ZipArchive::new(std::fs::File::open(&path).unwrap()).unwrap();
    let mut out = zip::ZipWriter::new(std::fs::File::create(&marked).unwrap());
    for index in 0..source.len() {
        let mut entry = source.by_index(index).unwrap();
        let name = entry.name().unwrap().to_string();
        let mut bytes = Vec::new();
        entry.read_to_end(&mut bytes).unwrap();
        if name == "xl/workbook.xml" {
            let text = String::from_utf8(bytes).unwrap();
            let text = if text.contains("<workbookPr") {
                text.replacen("<workbookPr", "<workbookPr date1904=\"1\"", 1)
            } else {
                text.replacen("<sheets>", "<workbookPr date1904=\"1\"/><sheets>", 1)
            };
            bytes = text.into_bytes();
        }
        out.start_file(name, zip::write::SimpleFileOptions::default())
            .unwrap();
        std::io::Write::write_all(&mut out, &bytes).unwrap();
    }
    out.finish().unwrap();
    let mut again = Vm::new();
    again.load_workbook_file(&marked).unwrap();
    assert!(again.workbook_date1904());
    let csv = dir.path("c.csv");
    save_workbook_verified(&again, &csv).unwrap();
    let text = std::fs::read_to_string(&csv).unwrap();
    // Serial 100 counts from 1904-01-01 here.
    assert!(text.contains("1904-04-10"), "{text}");
}

/// A dBASE table with one record.
fn dbf(version: u8, language: u8, fields: &[(&str, u8, &[u8])]) -> Vec<u8> {
    let header = 32 + 32 * fields.len() + 1;
    let record = 1 + fields.iter().map(|f| f.2.len()).sum::<usize>();
    let mut out = vec![0u8; 32];
    out[0] = version;
    out[4] = 1;
    out[8..10].copy_from_slice(&(header as u16).to_le_bytes());
    out[10..12].copy_from_slice(&(record as u16).to_le_bytes());
    out[29] = language;
    for (name, kind, value) in fields {
        let mut field = [0u8; 32];
        field[..name.len()].copy_from_slice(name.as_bytes());
        field[11] = *kind;
        field[16] = value.len() as u8;
        out.extend_from_slice(&field);
    }
    out.push(0x0D);
    out.push(b' ');
    for (_, _, value) in fields {
        out.extend_from_slice(value);
    }
    out.push(0x1A);
    out
}

#[test]
fn visual_foxpro_binary_fields_are_read() {
    let dir = Dir::new("foxpro");
    let integer = 42i32.to_le_bytes();
    let double = 2.5f64.to_le_bytes();
    let money = 123_400i64.to_le_bytes();
    // Julian day 2460385 is 2024-03-15; half a day after midnight.
    let mut moment = 2_460_385i32.to_le_bytes().to_vec();
    moment.extend(43_200_000u32.to_le_bytes());
    let table = dbf(
        0x30,
        0x03,
        &[
            ("I", b'I', &integer),
            ("B", b'B', &double),
            ("Y", b'Y', &money),
            ("T", b'T', &moment),
            ("M", b'M', b"    "),
            ("L", b'L', b"?"),
            ("N", b'N', b"  no"),
        ],
    );
    let path = dir.path("v.dbf");
    std::fs::write(&path, table).unwrap();
    let mut vm = Vm::new();
    vm.load_workbook_file(&path).unwrap();
    assert_eq!(vm.get_cell(2, 1), Variant::Integer(42));
    assert_eq!(vm.get_cell(2, 2), Variant::Float(2.5));
    assert_eq!(vm.get_cell(2, 3), Variant::Float(12.34));
    for col in 5..=7 {
        assert_eq!(vm.get_cell(2, col), Variant::Empty, "column {col}");
    }
    run(
        &mut vm,
        "Range(\"Z100\").Value = Format(Range(\"D2\").Value, \"yyyy-mm-dd hh:nn\")",
    );
    assert_eq!(
        vm.get_cell(100, 26),
        Variant::Str("2024-03-15 12:00".into())
    );
}

#[cfg(feature = "legacy-formats")]
#[test]
fn every_dbase_language_byte_picks_its_code_page() {
    let dir = Dir::new("codepage");
    for (language, bytes, want) in [
        (0x13u8, &b"\x93\xfa"[..], "日"),
        (0x4D, b"\xc8\xd5", "日"),
        (0x4E, b"\xc0\xcf", "일"),
        (0x4F, b"\xa4\xe9", "日"),
        (0x57, b"\xe9", "é"),
        (0xC8, b"\xe8", "č"),
        (0xC9, b"\xc0", "А"),
        (0xCA, b"\xf0", "ğ"),
        (0xCB, b"\xe1", "α"),
    ] {
        let path = dir.path(&format!("{language:02x}.dbf"));
        std::fs::write(&path, dbf(0x03, language, &[("C", b'C', bytes)])).unwrap();
        let mut vm = Vm::new();
        vm.load_workbook_file(&path).unwrap();
        assert_eq!(
            vm.get_cell(2, 1),
            Variant::Str(want.into()),
            "{language:#x}"
        );
    }
}

#[test]
fn chart_requests_are_validated() {
    use elixcee::vm::{AxisStyle, ChartOptions, SeriesStyle, SheetChartSeries};
    let (mut vm, sheet, _) = two_sheets();
    let series = |style: SeriesStyle| SheetChartSeries {
        values: "Sheet1!$A$1:$A$2".into(),
        categories: "Sheet1!$B$1:$B$2".into(),
        style,
        ..Default::default()
    };
    let plain = || vec![series(SeriesStyle::default())];
    let mut refused = |kind: &str, series: Vec<SheetChartSeries>, at, title, options, why: &str| {
        let error = vm
            .add_chart_on_sheet(&sheet, kind, series, at, title, options)
            .unwrap_err();
        assert!(error.contains(why), "{kind}: {error} (wanted {why})");
    };
    let options = ChartOptions::default;
    refused(
        "cloud",
        plain(),
        (1, 4),
        None,
        options(),
        "chart_type must be",
    );
    refused(
        "stock",
        plain(),
        (1, 4),
        None,
        options(),
        "stock chart needs",
    );
    let styled = |change: fn(&mut SeriesStyle)| {
        let mut style = SeriesStyle::default();
        change(&mut style);
        vec![series(style)]
    };
    refused(
        "bar",
        styled(|s| s.fill = Some("red".into())),
        (1, 4),
        None,
        options(),
        "RRGGBB",
    );
    refused(
        "bar",
        styled(|s| s.marker = Some("heart".into())),
        (1, 4),
        None,
        options(),
        "marker",
    );
    refused(
        "bar",
        styled(|s| s.trendline = Some("wavy".into())),
        (1, 4),
        None,
        options(),
        "trendline",
    );
    refused(
        "pie",
        styled(|s| s.kind = Some("line".into())),
        (1, 4),
        None,
        options(),
        "combined",
    );
    refused(
        "pie",
        styled(|s| s.secondary = true),
        (1, 4),
        None,
        options(),
        "second axis",
    );
    let mut sizes = plain();
    sizes[0].sizes = "a\nb".into();
    refused("bubble", sizes, (1, 4), None, options(), "formulas must be");
    for (axis, why) in [
        (
            AxisStyle {
                min: Some(f64::NAN),
                ..Default::default()
            },
            "finite",
        ),
        (
            AxisStyle {
                number_format: Some("0".repeat(300)),
                ..Default::default()
            },
            "too long",
        ),
    ] {
        let options = ChartOptions {
            y_axis: axis,
            ..Default::default()
        };
        refused("bar", plain(), (1, 4), None, options, why);
    }
    refused("bar", plain(), (0, 4), None, options(), "anchor");
    let grouped = ChartOptions {
        grouping: Some("heap".into()),
        ..Default::default()
    };
    refused("bar", plain(), (1, 4), None, grouped, "grouping");
    let legend = ChartOptions {
        legend: Some("middle".into()),
        ..Default::default()
    };
    refused("bar", plain(), (1, 4), None, legend, "legend position");
    refused("bar", Vec::new(), (1, 4), None, options(), "1..=255 series");
    let mut empty = plain();
    empty[0].values.clear();
    refused("bar", empty, (1, 4), None, options(), "formulas must be");
    refused(
        "bar",
        plain(),
        (1, 4),
        Some("a\u{1}".into()),
        options(),
        "titles must be",
    );

    // Edits of a chart part need a loaded workbook.
    let part = "xl/charts/chart1.xml";
    let drawing = "xl/drawings/drawing1.xml";
    assert!(vm.set_chart_title(part, "t").is_err());
    assert!(vm.set_drawing_shape_name(drawing, 0, "n").is_err());

    let dir = Dir::new("chart");
    vm.add_chart_on_sheet(
        &sheet,
        "bar",
        plain(),
        (1, 4),
        Some("Sales".into()),
        options(),
    )
    .unwrap();
    let path = dir.path("c.xlsx");
    save_workbook_verified(&vm, &path).unwrap();
    let mut vm = Vm::new();
    vm.load_workbook_file(&path).unwrap();
    let long = "x".repeat(20_000);
    let bad = "a\u{1}";
    for text in [long.as_str(), bad] {
        assert!(vm.set_chart_title(part, text).is_err() || text == bad);
        assert!(vm.set_chart_axis_title(part, 0, text).is_err());
        assert!(vm.set_drawing_shape_name(drawing, 0, text).is_err());
        assert!(vm.set_drawing_shape_description(drawing, 0, text).is_err());
        assert!(vm.set_drawing_shape_title(drawing, 0, text).is_err());
        assert!(vm.set_drawing_shape_text(drawing, 0, text).is_err());
        assert!(vm.set_drawing_shape_text_run(drawing, 0, 0, text).is_err());
        assert!(vm.set_chart_data_labels_separator(part, text).is_err());
        assert!(vm.set_chart_series_name_formula(part, 0, text).is_err());
        assert!(
            vm.set_chart_series_formulas(part, 0, Some(text), None)
                .is_err()
        );
        assert!(vm.add_chart_series(part, text, text, None).is_err());
    }
    assert!(vm.set_chart_series_formulas(part, 0, None, None).is_err());
    assert!(
        vm.add_chart(drawing, "cloud", "A1", "A1", None, 1, 1, 5, 5)
            .is_err()
    );
    assert!(
        vm.add_chart(drawing, "bar", bad, "A1", None, 1, 1, 5, 5)
            .is_err()
    );
    assert!(
        vm.add_chart(drawing, "bar", "A1", "A1", None, 5, 5, 1, 1)
            .is_err()
    );
    assert!(
        vm.add_chart(drawing, "bar", "A1", "A1", None, 1, 1, 90_000, 5)
            .is_err()
    );
    assert!(
        vm.add_chart(drawing, "bar", "A1", "A1", Some(bad), 1, 1, 5, 5)
            .is_err()
    );
    assert!(vm.set_chart_series_line_color(part, 0, "red").is_err());
    assert!(vm.set_chart_series_fill_color(part, 0, "red").is_err());
    assert!(vm.set_drawing_shape_fill(drawing, 0, "red").is_err());
    assert!(vm.set_drawing_shape_line_color(drawing, 0, "red").is_err());
    assert!(vm.set_drawing_anchor(drawing, 0, 0, 1, 2, 2).is_err());
    assert!(vm.set_chart_legend_position(part, "middle").is_err());
    let cache = "xl/pivotCache/pivotCacheDefinition1.xml";
    assert!(
        vm.set_pivot_worksheet_source(cache, Some(""), None)
            .is_err()
    );
    assert!(
        vm.set_pivot_worksheet_source(cache, Some("a\u{1}"), None)
            .is_err()
    );
    assert!(
        vm.set_pivot_worksheet_source(cache, Some("nope"), None)
            .is_err()
    );
    assert!(
        vm.set_pivot_worksheet_source(cache, None, Some("zz"))
            .is_err()
    );
}
