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
