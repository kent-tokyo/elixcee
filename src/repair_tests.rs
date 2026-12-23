use super::*;
use std::io::Write;

fn package(parts: &[(&str, &str)]) -> Vec<u8> {
    let mut buffer = std::io::Cursor::new(Vec::new());
    {
        let mut zip = zip::ZipWriter::new(&mut buffer);
        let options = zip::write::SimpleFileOptions::default();
        for (name, body) in parts {
            zip.start_file(*name, options).unwrap();
            zip.write_all(body.as_bytes()).unwrap();
        }
        zip.finish().unwrap();
    }
    buffer.into_inner()
}

const CT: &str = r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/><Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/></Types>"#;
const ROOT_RELS: &str = r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>"#;
const WB_RELS: &str = r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/></Relationships>"#;
const WB: &str = r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>"#;
const STYLES: &str = r#"<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><cellXfs count="2"><xf/><xf/></cellXfs><dxfs count="1"><dxf/></dxfs></styleSheet>"#;
const SST: &str = r#"<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="2" uniqueCount="2"><si><t>alpha</t></si><si><t>beta</t></si></sst>"#;
const NS: &str = r#"xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships""#;
const SHEET: &str = r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1"><v>42</v></c></row></sheetData></worksheet>"#;

fn parts_with(
    overrides: &[(&'static str, Option<&'static str>)],
) -> Vec<(&'static str, &'static str)> {
    let mut parts = vec![
        ("[Content_Types].xml", CT),
        ("_rels/.rels", ROOT_RELS),
        ("xl/workbook.xml", WB),
        ("xl/_rels/workbook.xml.rels", WB_RELS),
        ("xl/styles.xml", STYLES),
        ("xl/sharedStrings.xml", SST),
        ("xl/worksheets/sheet1.xml", SHEET),
    ];
    for (name, body) in overrides {
        parts.retain(|(n, _)| n != name);
        if let Some(body) = body {
            parts.push((name, body));
        }
    }
    parts
}

fn errors(findings: &[Finding]) -> Vec<String> {
    findings
        .iter()
        .filter(|f| f.severity == Severity::Error)
        .map(|f| format!("{} {} {}", f.part, f.code, f.message))
        .collect()
}

fn codes(outcome: &RepairOutcome) -> Vec<&'static str> {
    outcome.actions.iter().map(|a| a.code).collect()
}

/// Repairs, checks the result validates clean and loads, and returns it.
fn repair_ok(bytes: &[u8]) -> RepairOutcome {
    let outcome = repair_bytes(bytes).unwrap();
    assert!(
        errors(&outcome.remaining).is_empty(),
        "still broken: {:?}\nactions: {:?}",
        errors(&outcome.remaining),
        outcome.actions
    );
    crate::reader::read_workbook_from_bytes(&outcome.bytes).expect("repaired file loads");
    outcome
}

fn cell_text(bytes: &[u8], sheet: usize, row: u32, col: u32) -> Option<String> {
    let book = crate::reader::read_workbook_from_bytes(bytes).unwrap();
    book.sheets[sheet]
        .sheet
        .cells
        .get(&(row, col))
        .map(|c| format!("{:?}", c))
}

#[test]
fn a_clean_package_is_left_alone() {
    let input = package(&parts_with(&[]));
    let outcome = repair_ok(&input);
    assert!(outcome.actions.is_empty(), "{:?}", outcome.actions);
    assert!(errors(outcome.before.as_ref().unwrap()).is_empty());
    // Untouched parts are copied byte for byte.
    let mut archive = zip::ZipArchive::new(std::io::Cursor::new(&outcome.bytes)).unwrap();
    let mut sheet = String::new();
    archive
        .by_name("xl/worksheets/sheet1.xml")
        .unwrap()
        .read_to_string(&mut sheet)
        .unwrap();
    assert_eq!(sheet, SHEET);
}

#[test]
fn a_truncated_zip_is_recovered_from_local_headers() {
    let mut parts = parts_with(&[]);
    // Put a big sheet last so truncation cuts into it.
    let mut big = String::from(
        r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>"#,
    );
    for r in 1..=2000 {
        big.push_str(&format!(
            r#"<row r="{r}"><c r="A{r}"><v>{r}</v></c><c r="B{r}" t="s"><v>1</v></c></row>"#
        ));
    }
    big.push_str("</sheetData></worksheet>");
    let big: &'static str = Box::leak(big.into_boxed_str());
    parts.retain(|(n, _)| *n != "xl/worksheets/sheet1.xml");
    parts.push(("xl/worksheets/sheet1.xml", big));
    let mut buffer = std::io::Cursor::new(Vec::new());
    {
        let mut zip = zip::ZipWriter::new(&mut buffer);
        let options = zip::write::SimpleFileOptions::default()
            .compression_method(zip::CompressionMethod::Deflated);
        for (name, body) in &parts {
            zip.start_file(*name, options).unwrap();
            zip.write_all(body.as_bytes()).unwrap();
        }
        zip.finish().unwrap();
    }
    let full = buffer.into_inner();
    let cut = &full[..full.len() * 3 / 4];
    assert!(validate::validate_bytes(cut).is_err());
    let outcome = repair_ok(cut);
    assert!(outcome.before.is_none());
    assert!(codes(&outcome).contains(&"zip-rebuilt"));
    let book = crate::reader::read_workbook_from_bytes(&outcome.bytes).unwrap();
    let cells = &book.sheets[0].sheet.cells;
    assert!(
        cells.contains_key(&(1, 1)),
        "the start of the sheet survives"
    );
    assert!(cells.len() > 100);
}

#[test]
fn missing_central_directory_keeps_every_part() {
    let full = package(&parts_with(&[]));
    let cd = memchr::memmem::find(&full, b"PK\x01\x02").unwrap();
    let outcome = repair_ok(&full[..cd]);
    assert!(codes(&outcome).contains(&"zip-rebuilt"));
    assert!(
        cell_text(&outcome.bytes, 0, 1, 1)
            .unwrap()
            .contains("alpha")
    );
}

#[test]
fn missing_content_types_and_package_rels_are_rebuilt() {
    let outcome = repair_ok(&package(&parts_with(&[
        ("[Content_Types].xml", None),
        ("_rels/.rels", None),
    ])));
    let c = codes(&outcome);
    assert!(c.contains(&"content-types-rebuilt"), "{c:?}");
    assert!(c.contains(&"relationship-added"), "{c:?}");
    assert!(cell_text(&outcome.bytes, 0, 1, 2).unwrap().contains("42"));
}

#[test]
fn a_missing_workbook_is_rebuilt_from_the_worksheets() {
    let outcome = repair_ok(&package(&parts_with(&[
        ("xl/workbook.xml", None),
        ("xl/_rels/workbook.xml.rels", None),
    ])));
    assert!(codes(&outcome).contains(&"workbook-rebuilt"));
    let book = crate::reader::read_workbook_from_bytes(&outcome.bytes).unwrap();
    assert_eq!(book.sheets[0].sheet.name, "Sheet1");
    assert!(
        cell_text(&outcome.bytes, 0, 1, 1)
            .unwrap()
            .contains("alpha")
    );
}

#[test]
fn rebuilt_workbook_relationships_keep_the_sheet_ids() {
    let wb = r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Data" sheetId="1" r:id="rId7"/></sheets></workbook>"#;
    let outcome = repair_ok(&package(&parts_with(&[
        ("xl/workbook.xml", Some(wb)),
        ("xl/_rels/workbook.xml.rels", None),
    ])));
    let book = crate::reader::read_workbook_from_bytes(&outcome.bytes).unwrap();
    assert_eq!(book.sheets[0].sheet.name, "Data");
    assert!(
        cell_text(&outcome.bytes, 0, 1, 1)
            .unwrap()
            .contains("alpha")
    );
}

#[test]
fn no_workbook_and_no_worksheets_is_an_error() {
    let err = repair_bytes(&package(&[("docProps/core.xml", "<x/>")])).unwrap_err();
    assert!(err.contains("no workbook"), "{err}");
    assert!(repair_bytes(b"not a zip at all").is_err());
}

#[test]
fn malformed_sheet_xml_is_repaired() {
    let sheet = "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><sheetData><row r=\"1\"><c r=\"A1\" t=\"inlineStr\"><is><t>R&D \u{1} <b>ok</t></is></c><c r=B1><v>7</v></c></row><row r=\"2\"><c r=\"A2\"><v>3";
    let outcome = repair_ok(&package(&parts_with(&[(
        "xl/worksheets/sheet1.xml",
        Some(sheet),
    )])));
    assert!(codes(&outcome).contains(&"xml-repaired"));
    assert!(cell_text(&outcome.bytes, 0, 1, 1).unwrap().contains("R&D"));
    assert!(cell_text(&outcome.bytes, 0, 1, 2).unwrap().contains('7'));
    assert!(cell_text(&outcome.bytes, 0, 2, 1).unwrap().contains('3'));
}

#[test]
fn worksheet_problems_are_fixed() {
    let sheet = format!(
        r#"<worksheet {NS}><mergeCells count="2"><mergeCell ref="A1:B2"/><mergeCell ref="B2:C3"/></mergeCells><sheetData>
<row r="3"><c r="B3"><v>2</v></c><c r="A3"><v>1</v></c></row>
<row r="1"><c r="A1" t="s"><v>9</v></c><c r="B1" s="5"><v>1</v></c><c r="C1" t="x"><v>1</v></c><c r="D1"><v>abc</v></c><c r="E1" t="b"><v>true</v></c></row>
<row r="3"><c r="C3"><v>3</v></c></row>
<row r="2"><c r="A5"><v>5</v></c></row>
</sheetData><conditionalFormatting sqref="A1"><cfRule type="expression" dxfId="4" priority="1"><formula>TRUE</formula></cfRule></conditionalFormatting><drawing r:id="rId9"/></worksheet>"#
    );
    let sheet: &'static str = Box::leak(sheet.into_boxed_str());
    let input = package(&parts_with(&[("xl/worksheets/sheet1.xml", Some(sheet))]));
    let before = validate::validate_bytes(&input).unwrap();
    assert!(errors(&before).len() >= 8, "{:?}", errors(&before));
    let outcome = repair_ok(&input);
    let c = codes(&outcome);
    for expected in [
        "elements-reordered",
        "rows-sorted",
        "rows-merged",
        "cells-sorted",
        "cell-moved",
        "value-cleared",
        "style-removed",
        "cell-type-fixed",
        "value-fixed",
        "merge-removed",
        "dxf-removed",
        "element-removed",
    ] {
        assert!(c.contains(&expected), "missing {expected}: {c:?}");
    }
    let bytes = &outcome.bytes;
    assert!(
        cell_text(bytes, 0, 1, 1).is_none(),
        "missing shared string → blank"
    );
    assert!(cell_text(bytes, 0, 1, 4).unwrap().contains("abc"));
    assert!(cell_text(bytes, 0, 3, 1).unwrap().contains('1'));
    assert!(cell_text(bytes, 0, 3, 3).unwrap().contains('3'));
    assert!(cell_text(bytes, 0, 2, 1).unwrap().contains('5'));
}

#[test]
fn workbook_sheet_list_problems_are_fixed() {
    let wb = r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><bookViews><workbookView activeTab="5"/></bookViews><sheets><sheet name="a/b" sheetId="1" r:id="rId1" state="hidden"/><sheet name="A_B" sheetId="1" r:id="rId4" state="hidden"/><sheet name="Gone" sheetId="3" r:id="rId8"/></sheets><definedNames><definedName name="x" localSheetId="2">1</definedName><definedName name="y">1</definedName><definedName name="Y">2</definedName><definedName name="">3</definedName></definedNames></workbook>"#;
    let rels = r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/><Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/missing.xml"/></Relationships>"#;
    let mut parts = parts_with(&[
        ("xl/workbook.xml", Some(wb)),
        ("xl/_rels/workbook.xml.rels", Some(rels)),
    ]);
    parts.push(("xl/worksheets/sheet2.xml", SHEET));
    let outcome = repair_ok(&package(&parts));
    let c = codes(&outcome);
    for expected in [
        "relationship-removed",
        "sheet-removed",
        "sheet-renamed",
        "sheet-id-renumbered",
        "sheet-unhidden",
        "defined-name-removed",
        "view-fixed",
    ] {
        assert!(c.contains(&expected), "missing {expected}: {c:?}");
    }
    let book = crate::reader::read_workbook_from_bytes(&outcome.bytes).unwrap();
    let names: Vec<&str> = book.sheets.iter().map(|s| s.sheet.name.as_str()).collect();
    assert_eq!(names, ["a_b", "A_B (2)"]);
}

#[test]
fn duplicate_and_overlapping_tables_are_fixed() {
    let sheet = format!(
        r#"<worksheet {NS}><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData><tableParts count="3"><tablePart r:id="rId1"/><tablePart r:id="rId2"/><tablePart r:id="rId3"/></tableParts></worksheet>"#
    );
    let sheet: &'static str = Box::leak(sheet.into_boxed_str());
    let rels = r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table2.xml"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table3.xml"/></Relationships>"#;
    let t1 = r#"<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="Sales" displayName="Sales" ref="A1:B3"><tableColumns count="2"><tableColumn id="1" name="a"/><tableColumn id="2" name="b"/></tableColumns></table>"#;
    let t2 = r#"<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="Sales" displayName="Sales" ref="D1:E3"><tableColumns count="2"><tableColumn id="1" name="a"/><tableColumn id="2" name="b"/></tableColumns></table>"#;
    let t3 = r#"<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="3" name="Other" displayName="Other" ref="B2:C4"><tableColumns count="2"><tableColumn id="1" name="a"/><tableColumn id="2" name="b"/></tableColumns></table>"#;
    let mut parts = parts_with(&[("xl/worksheets/sheet1.xml", Some(sheet))]);
    parts.extend([
        ("xl/worksheets/_rels/sheet1.xml.rels", rels),
        ("xl/tables/table1.xml", t1),
        ("xl/tables/table2.xml", t2),
        ("xl/tables/table3.xml", t3),
    ]);
    let outcome = repair_ok(&package(&parts));
    let c = codes(&outcome);
    for expected in ["table-renumbered", "table-renamed", "table-removed"] {
        assert!(c.contains(&expected), "missing {expected}: {c:?}");
    }
}

#[test]
fn content_types_cover_exactly_the_parts() {
    let ct = r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/xml"/><Override PartName="/xl/gone.xml" ContentType="application/xml"/></Types>"#;
    let mut parts = parts_with(&[("[Content_Types].xml", Some(ct))]);
    parts.push(("xl/media/image1.png", "png"));
    let outcome = repair_ok(&package(&parts));
    let c = codes(&outcome);
    for expected in [
        "content-type-removed",
        "content-type-fixed",
        "content-type-added",
    ] {
        assert!(c.contains(&expected), "missing {expected}: {c:?}");
    }
}

#[test]
fn lenient_parse_handles_common_damage() {
    let (root, fixes) =
        lenient_parse("<a x=1 y='2' y=\"3\"><b>one &amp; two & three</b><c></a>").unwrap();
    assert_eq!(root.attr("x"), Some("1"));
    assert_eq!(root.attr("y"), Some("2"));
    assert_eq!(root.child("b").unwrap().text(), "one & two & three");
    assert!(root.child("c").is_some());
    assert!(fixes.contains_key("bare '&' escaped"));
    assert!(fixes.contains_key("element left open closed"));
    let text = String::from_utf8(serialize(&root)).unwrap();
    validate::check_well_formed(&text).unwrap();

    let (root, _) = lenient_parse("<?xml version=\"1.0\"?><root><row r=\"1\"><c r=\"A").unwrap();
    assert_eq!(root.name, "root");
    assert!(lenient_parse("just text").is_none());
}

#[test]
fn repair_path_never_overwrites_its_input() {
    let dir = std::env::temp_dir().join(format!("elixcee-repair-{}", std::process::id()));
    std::fs::create_dir_all(&dir).unwrap();
    let input = dir.join("in.xlsx");
    std::fs::write(&input, package(&parts_with(&[]))).unwrap();
    let input = input.to_str().unwrap();
    assert!(repair_path(input, input, true).is_err());
    let output = default_output_path(input);
    assert!(output.ends_with("in.repaired.xlsx"));
    repair_path(input, &output, false).unwrap();
    let err = repair_path(input, &output, false).unwrap_err();
    assert!(err.contains("already exists"), "{err}");
    repair_path(input, &output, true).unwrap();
    std::fs::remove_dir_all(&dir).ok();
}

#[test]
fn deep_nesting_is_cut_off() {
    let depth = MAX_DEPTH * 3;
    let text = format!("{}{}", "<a>".repeat(depth), "</a>".repeat(depth));
    let (root, fixes) = lenient_parse(&text).unwrap();
    assert!(fixes.contains_key("elements nested too deeply dropped"));
    let out = String::from_utf8(serialize(&root)).unwrap();
    validate::check_well_formed(&out).unwrap();
}

#[test]
fn strict_ooxml_and_mixed_case_part_names_need_no_repair() {
    let wb = r#"<workbook xmlns="http://purl.oclc.org/ooxml/spreadsheetml/main" xmlns:r="http://purl.oclc.org/ooxml/officeDocument/relationships"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>"#;
    let rels = r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://purl.oclc.org/ooxml/officeDocument/relationships/worksheet" Target="worksheets/Sheet1.xml"/></Relationships>"#;
    let sheet = r#"<worksheet xmlns="http://purl.oclc.org/ooxml/spreadsheetml/main" xmlns:r="http://purl.oclc.org/ooxml/officeDocument/relationships"><sheetData/><drawing r:id="rId1"/></worksheet>"#;
    let sheet_rels = r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://purl.oclc.org/ooxml/officeDocument/relationships/drawing" Target="../drawings/drawing1.xml"/></Relationships>"#;
    let ct = r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/></Types>"#;
    let input = package(&[
        ("[Content_Types].xml", ct),
        ("_rels/.rels", ROOT_RELS),
        ("xl/workbook.xml", wb),
        ("xl/_rels/workbook.xml.rels", rels),
        ("xl/worksheets/Sheet1.xml", sheet),
        ("xl/worksheets/_rels/sheet1.xml.rels", sheet_rels),
        ("xl/drawings/drawing1.xml", "<wsDr/>"),
    ]);
    assert!(errors(&validate::validate_bytes(&input).unwrap()).is_empty());
    let outcome = repair_bytes(&input).unwrap();
    assert!(outcome.actions.is_empty(), "{:?}", outcome.actions);
}

#[test]
fn a_byte_order_mark_before_the_declaration_loads() {
    let sheet = "\u{feff}<?xml version=\"1.0\" encoding=\"UTF-8\"?><worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><sheetData><row r=\"1\"><c r=\"A1\"><v>5</v></c></row></sheetData></worksheet>";
    let input = package(&parts_with(&[("xl/worksheets/sheet1.xml", Some(sheet))]));
    assert!(cell_text(&input, 0, 1, 1).unwrap().contains('5'));
}

#[cfg(unix)]
#[test]
fn repair_does_not_write_through_a_symbolic_link() {
    let dir = std::env::temp_dir().join(format!("elixcee-repair-link-{}", std::process::id()));
    std::fs::create_dir_all(&dir).unwrap();
    let input = dir.join("in.xlsx");
    let victim = dir.join("victim.txt");
    let link = dir.join("out.xlsx");
    let mut vm = crate::vm::Vm::new();
    vm.set_cell_formula(1, 1, "=1+1").unwrap();
    crate::save_workbook(&vm, input.to_str().unwrap()).unwrap();
    std::fs::write(&victim, "keep me").unwrap();
    std::os::unix::fs::symlink(&victim, &link).unwrap();
    let result = repair_path(input.to_str().unwrap(), link.to_str().unwrap(), true);
    assert!(result.unwrap_err().contains("symbolic-link"));
    assert_eq!(std::fs::read_to_string(&victim).unwrap(), "keep me");
    std::fs::remove_dir_all(&dir).unwrap();
}
