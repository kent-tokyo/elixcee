//! Real-world workbook shapes the values reader must accept: furigana in
//! shared strings, cells without references, part names in another letter
//! case, typed dates (including Japanese era formats), and `.ods` dates.

use std::io::Write;

use elixcee::reader::{CellValueRef, TypedValueRef, read_typed_values, read_values};

const WORKBOOK: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>"#;

const WORKBOOK_RELS: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#;

fn write_zip(path: &std::path::Path, parts: &[(&str, &str)]) {
    let file = std::fs::File::create(path).unwrap();
    let mut zip = zip::ZipWriter::new(file);
    let options = zip::write::SimpleFileOptions::default()
        .compression_method(zip::CompressionMethod::Deflated);
    for (name, body) in parts {
        zip.start_file(*name, options).unwrap();
        zip.write_all(body.as_bytes()).unwrap();
    }
    zip.finish().unwrap();
}

fn temp_path(name: &str) -> std::path::PathBuf {
    let dir = std::env::temp_dir().join(format!("elixcee-reader-inputs-{}", std::process::id()));
    std::fs::create_dir_all(&dir).unwrap();
    dir.join(name)
}

fn worksheet(sheet_data: &str) -> String {
    format!(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>{sheet_data}</sheetData></worksheet>"#
    )
}

fn xlsx(name: &str, sheet_part: &str, sheet_data: &str, extra: &[(&str, &str)]) -> String {
    let path = temp_path(name);
    let sheet = worksheet(sheet_data);
    let mut parts = vec![
        ("xl/workbook.xml", WORKBOOK),
        ("xl/_rels/workbook.xml.rels", WORKBOOK_RELS),
        (sheet_part, sheet.as_str()),
    ];
    parts.extend_from_slice(extra);
    write_zip(&path, &parts);
    path.to_string_lossy().into_owned()
}

fn values(path: &str) -> Vec<(u32, u32, String)> {
    read_values(path, None)
        .unwrap()
        .iter()
        .map(|(row, col, value)| (row, col, format!("{value:?}")))
        .collect()
}

#[test]
fn shared_strings_leave_out_furigana() {
    let sst = r#"<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><si><t xml:space="preserve">得意先</t><rPh sb="0" eb="3"><t>トクイサキ</t></rPh><phoneticPr fontId="1"/></si><si><r><t>豊田</t></r><r><t>車会社</t></r><rPh sb="0" eb="2"><t>トヨタ</t></rPh><rPh sb="2" eb="5"><t>クルマカイシャ</t></rPh></si></sst>"#;
    let path = xlsx(
        "furigana.xlsx",
        "xl/worksheets/sheet1.xml",
        r#"<row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c></row>"#,
        &[("xl/sharedStrings.xml", sst)],
    );
    let values = read_values(&path, None).unwrap();
    let got: Vec<_> = values.iter().collect();
    assert_eq!(
        got,
        vec![
            (1, 1, CellValueRef::Str("得意先")),
            (1, 2, CellValueRef::Str("豊田車会社")),
        ]
    );
}

#[test]
fn cells_and_rows_without_references_are_placed_by_position() {
    let sst = r#"<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><si><t>Name</t></si><si><t>Date</t></si></sst>"#;
    let path = xlsx(
        "no_refs.xlsx",
        "xl/worksheets/sheet1.xml",
        r#"<row><c t="s"><v>0</v></c><c t="s"><v>1</v></c></row><row><c><v>46327</v></c><c t="inlineStr"><is><t>x</t></is></c></row>"#,
        &[("xl/sharedStrings.xml", sst)],
    );
    assert_eq!(
        values(&path),
        vec![
            (1, 1, "Str(\"Name\")".to_string()),
            (1, 2, "Str(\"Date\")".to_string()),
            (2, 1, "Int(46327)".to_string()),
            (2, 2, "Str(\"x\")".to_string()),
        ]
    );
}

#[test]
fn part_names_match_ignoring_letter_case() {
    let path = xlsx(
        "part_case.xlsx",
        "xl/worksheets/Sheet1.xml",
        r#"<row r="1"><c r="A1"><v>7</v></c></row>"#,
        &[],
    );
    assert_eq!(values(&path), vec![(1, 1, "Int(7)".to_string())]);
    let sheets = elixcee::reader::read_workbook(&path).unwrap();
    assert_eq!(sheets[0].cells.len(), 1);
}

const STYLES: &str = r#"<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><numFmts count="3"><numFmt numFmtId="164" formatCode="[$-ja-JP-x-gannen]ggge&quot;年&quot;m&quot;月&quot;d&quot;日&quot;;@"/><numFmt numFmtId="165" formatCode="0.00E+00"/><numFmt numFmtId="166" formatCode="[DBNum1][$-411]yyyy&quot;年&quot;m&quot;月&quot;d&quot;日&quot;"/></numFmts><cellXfs count="6"><xf numFmtId="0"/><xf numFmtId="14" applyNumberFormat="1"/><xf numFmtId="164" applyNumberFormat="1"/><xf numFmtId="165" applyNumberFormat="1"/><xf numFmtId="166" applyNumberFormat="1"/><xf numFmtId="21" applyNumberFormat="1"/></cellXfs></styleSheet>"#;

fn typed(path: &str) -> Vec<(u32, u32, TypedValueRef<'static>)> {
    let values = read_typed_values(path, None).unwrap();
    values
        .iter_typed()
        .map(|(row, col, value)| {
            let value = match value {
                TypedValueRef::Int(n) => TypedValueRef::Int(n),
                TypedValueRef::Float(f) => TypedValueRef::Float(f),
                TypedValueRef::DateTime(d) => TypedValueRef::DateTime(d),
                other => panic!("unexpected {other:?}"),
            };
            (row, col, value)
        })
        .collect()
}

#[test]
fn typed_reads_tell_dates_from_numbers() {
    let body = r#"<row r="1"><c r="A1" s="1"><v>46327</v></c><c r="B1" s="2"><v>43586</v></c><c r="C1" s="3"><v>43586</v></c><c r="D1" s="4"><v>43586</v></c><c r="E1" s="5"><v>0.75</v></c><c r="F1"><v>5</v></c></row>"#;
    for (name, data) in [
        ("typed.xlsx", body.to_string()),
        // Without cell references the full reader handles the sheet.
        (
            "typed_full.xlsx",
            body.replace(" r=\"A1\"", "").replace(" r=\"B1\"", ""),
        ),
    ] {
        let path = xlsx(
            name,
            "xl/worksheets/sheet1.xml",
            &data,
            &[("xl/styles.xml", STYLES)],
        );
        let cells = typed(&path);
        let dates: Vec<_> = cells
            .iter()
            .filter_map(|(_, col, value)| match value {
                TypedValueRef::DateTime(d) => Some((*col, d.serial())),
                _ => None,
            })
            .collect();
        assert_eq!(
            dates,
            vec![(1, 46327.0), (2, 43586.0), (4, 43586.0), (5, 0.75)],
            "{name}"
        );
        assert!(cells.contains(&(1, 3, TypedValueRef::Int(43586))), "{name}");
        assert!(cells.contains(&(1, 6, TypedValueRef::Int(5))), "{name}");
        // The untyped reader is unchanged.
        let plain = values(&path);
        assert!(plain.contains(&(1, 1, "Int(46327)".to_string())), "{name}");
    }
}

#[test]
fn typed_reads_apply_the_1904_date_system() {
    let path = temp_path("date1904.xlsx");
    let workbook = WORKBOOK.replace("<sheets>", r#"<workbookPr date1904="1"/><sheets>"#);
    let sheet = worksheet(r#"<row r="1"><c r="A1" s="1"><v>44865</v></c></row>"#);
    write_zip(
        &path,
        &[
            ("xl/workbook.xml", &workbook),
            ("xl/_rels/workbook.xml.rels", WORKBOOK_RELS),
            ("xl/worksheets/sheet1.xml", &sheet),
            ("xl/styles.xml", STYLES),
        ],
    );
    let values = read_typed_values(path.to_str().unwrap(), None).unwrap();
    assert!(values.date1904());
    let (_, _, value) = values.iter_typed().next().unwrap();
    let TypedValueRef::DateTime(when) = value else {
        panic!("expected a date, got {value:?}");
    };
    assert_eq!(when.serial(), 46327.0);
    assert_eq!(when.date(), Some((2026, 11, 1)));
    assert_eq!(when.time(), Some((0, 0, 0, 0)));
}

#[test]
fn ods_date_cells_are_read() {
    let path = temp_path("dates.ods");
    let content = r#"<?xml version="1.0" encoding="UTF-8"?>
<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:calcext="urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0"><office:body><office:spreadsheet><table:table table:name="Sheet1">
<table:table-row><table:table-cell office:value-type="string"><text:p>Date</text:p></table:table-cell><table:table-cell office:value-type="string"><text:p>Qty</text:p></table:table-cell></table:table-row>
<table:table-row><table:table-cell office:value-type="date" office:date-value="2026-11-01" calcext:value-type="date"><text:p>2026/11/01</text:p></table:table-cell><table:table-cell office:value-type="float" office:value="3"><text:p>3</text:p></table:table-cell></table:table-row>
<table:table-row><table:table-cell office:value-type="time" office:time-value="PT12H00M00S"><text:p>12:00</text:p></table:table-cell></table:table-row>
</table:table></office:spreadsheet></office:body></office:document-content>"#;
    write_zip(
        &path,
        &[
            ("mimetype", "application/vnd.oasis.opendocument.spreadsheet"),
            ("content.xml", content),
        ],
    );
    let path = path.to_string_lossy().into_owned();
    assert_eq!(
        values(&path),
        vec![
            (1, 1, "Str(\"Date\")".to_string()),
            (1, 2, "Str(\"Qty\")".to_string()),
            (2, 1, "Int(46327)".to_string()),
            (2, 2, "Int(3)".to_string()),
            (3, 1, "Float(0.5)".to_string()),
        ]
    );
    let typed_values = read_typed_values(&path, None).unwrap();
    let dates: Vec<_> = typed_values
        .iter_typed()
        .filter_map(|(row, col, value)| match value {
            TypedValueRef::DateTime(when) => Some((row, col, when.serial())),
            _ => None,
        })
        .collect();
    assert_eq!(dates, vec![(2, 1, 46327.0), (3, 1, 0.5)]);
}

#[test]
fn read_limits_are_configurable() {
    use elixcee::reader::{ReadLimits, ReadOptions, read_sheet_values};
    let body: String = (1..=200)
        .map(|r| {
            format!(r#"<row r="{r}"><c r="A{r}"><v>{r}</v></c><c r="B{r}"><v>{r}.5</v></c></row>"#)
        })
        .collect();
    let path = xlsx("limits.xlsx", "xl/worksheets/sheet1.xml", &body, &[]);
    let tight = ReadOptions {
        limits: ReadLimits {
            max_zip_entry_bytes: 4096,
            ..ReadLimits::default()
        },
        ..ReadOptions::default()
    };
    let error = read_sheet_values(&path, None, &tight).err().unwrap();
    assert!(error.contains("ZIP entry is too large"), "{error}");
    assert!(error.contains("max_zip_entry_bytes"), "{error}");
    let few_cells = ReadOptions {
        limits: ReadLimits {
            max_sheet_cells: 100,
            ..ReadLimits::default()
        },
        ..ReadOptions::default()
    };
    let error = read_sheet_values(&path, None, &few_cells).err().unwrap();
    assert!(error.contains("too many cells"), "{error}");
    let few_elements = ReadOptions {
        limits: ReadLimits {
            max_xml_elements: 300,
            ..ReadLimits::default()
        },
        ..ReadOptions::default()
    };
    let error = read_sheet_values(&path, None, &few_elements).err().unwrap();
    assert!(error.contains("too many elements"), "{error}");
    let roomy = ReadOptions {
        limits: ReadLimits {
            max_zip_entry_bytes: 1 << 20,
            ..ReadLimits::default()
        },
        ..ReadOptions::default()
    };
    assert_eq!(read_sheet_values(&path, None, &roomy).unwrap().len(), 400);
    let zero = ReadOptions {
        limits: ReadLimits {
            max_sheet_cells: 0,
            ..ReadLimits::default()
        },
        ..ReadOptions::default()
    };
    assert!(zero.validate().unwrap_err().contains("max_sheet_cells"));
}

#[test]
fn row_reader_streams_rows() {
    use elixcee::reader::SheetCell;
    use elixcee::reader::rows::{RowReader, RowReaderOptions};
    let sst = r#"<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><si><t>得意先</t><rPh sb="0" eb="3"><t>トクイサキ</t></rPh></si></sst>"#;
    let path = xlsx(
        "rows.xlsx",
        "xl/worksheets/Sheet1.xml",
        r#"<row r="1"><c r="A1" t="s"><v>0</v></c><c r="C1"><v>3</v></c></row><row><c><v>2</v></c></row><row r="5"/><row><c t="b"><v>1</v></c></row>"#,
        &[("xl/sharedStrings.xml", sst)],
    );
    let rows: Vec<_> = RowReader::open(&path, Some("sheet1"), RowReaderOptions::default())
        .unwrap()
        .map(Result::unwrap)
        .map(|row| (row.row, row.cells))
        .collect();
    assert_eq!(
        rows,
        vec![
            (
                1,
                vec![
                    Some(SheetCell::Str("得意先".to_string())),
                    None,
                    Some(SheetCell::Integer(3))
                ]
            ),
            (2, vec![Some(SheetCell::Integer(2))]),
            (5, vec![]),
            (6, vec![Some(SheetCell::Bool(true))]),
        ]
    );

    let mut limited = RowReader::open(
        &path,
        None,
        RowReaderOptions {
            max_rows: Some(2),
            ..RowReaderOptions::default()
        },
    )
    .unwrap();
    assert_eq!(limited.by_ref().count(), 2);
    assert!(limited.limit_reached());
    assert_eq!(limited.rows_read(), 2);

    let narrow = RowReader::open(
        &path,
        None,
        RowReaderOptions {
            max_columns: 2,
            ..RowReaderOptions::default()
        },
    )
    .unwrap();
    let results: Vec<_> = narrow.collect();
    assert_eq!(results.len(), 1);
    assert!(results[0].as_ref().unwrap_err().contains("2 columns"));

    assert!(
        RowReader::open(&path, Some("missing"), RowReaderOptions::default())
            .err()
            .unwrap()
            .contains("unknown sheet")
    );
}
