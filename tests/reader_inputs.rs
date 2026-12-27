//! Real-world workbook shapes the values reader must accept: furigana in
//! shared strings, cells without references, part names in another letter
//! case, typed dates (including Japanese era formats), and `.ods` dates.

use std::io::Write;

use elixcee::reader::{
    CellValueRef, SheetCell, TypedValueRef, read_typed_values, read_values, read_workbook,
};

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
                    Some(SheetCell::Str("得意先".into())),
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

#[test]
fn row_reader_streams_many_rows_in_batches() {
    use elixcee::reader::SheetCell;
    use elixcee::reader::rows::{RowReader, RowReaderOptions};
    let sst = r#"<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><si><t>a</t></si><si><t>b</t></si></sst>"#;
    let body: String = (1..=1000)
        .map(|r| {
            if r == 700 {
                // Shared-string index out of range: an error after 699 rows.
                format!(r#"<row r="{r}"><c r="A{r}" t="s"><v>9</v></c></row>"#)
            } else {
                format!(
                    r#"<row r="{r}" spans="1:3"><c r="A{r}"><v>{r}</v></c><c r="C{r}" t="s"><v>{}</v></c></row>"#,
                    r % 2
                )
            }
        })
        .collect();
    let path = xlsx(
        "many_rows.xlsx",
        "xl/worksheets/Sheet1.xml",
        &body,
        &[("xl/sharedStrings.xml", sst)],
    );
    let mut reader = RowReader::open(&path, None, RowReaderOptions::default()).unwrap();
    for r in 1..700u32 {
        let row = reader.next().unwrap().unwrap();
        assert_eq!(row.row, r);
        assert_eq!(
            row.cells,
            vec![
                Some(SheetCell::Integer(r as i64)),
                None,
                Some(SheetCell::Str(
                    (if r % 2 == 0 { "a" } else { "b" }.to_string()).into()
                )),
            ]
        );
    }
    assert!(
        reader
            .next()
            .unwrap()
            .unwrap_err()
            .contains("shared string")
    );
    assert!(reader.next().is_none());

    let mut limited = RowReader::open(
        &path,
        None,
        RowReaderOptions {
            max_rows: Some(300),
            ..RowReaderOptions::default()
        },
    )
    .unwrap();
    assert_eq!(limited.by_ref().map(Result::unwrap).count(), 300);
    assert!(limited.limit_reached());
}

fn write_bytes(name: &str, bytes: &[u8]) -> String {
    let path = temp_path(name);
    std::fs::write(&path, bytes).unwrap();
    path.to_string_lossy().into_owned()
}

#[test]
fn xls_files_holding_html_spreadsheetml_or_csv_are_read() {
    let html = write_bytes(
        "export_html.xls",
        "<html><head><meta charset=\"utf-8\"></head><body><table><tr><td>Name</td><td>Qty</td></tr><tr><td>りんご</td><td>3</td></tr></table></body></html>".as_bytes(),
    );
    assert_eq!(
        values(&html),
        vec![
            (1, 1, "Str(\"Name\")".to_string()),
            (1, 2, "Str(\"Qty\")".to_string()),
            (2, 1, "Str(\"りんご\")".to_string()),
            (2, 2, "Int(3)".to_string()),
        ]
    );
    let sheets = elixcee::reader::read_workbook(&html).unwrap();
    assert_eq!(sheets[0].name, "export_html");

    let xml = write_bytes(
        "export_xml.xls",
        br#"<?xml version="1.0"?>
<?mso-application progid="Excel.Sheet"?>
<Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet" xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet">
<Worksheet ss:Name="Orders"><Table><Row><Cell><Data ss:Type="String">Total</Data></Cell><Cell><Data ss:Type="Number">12.5</Data></Cell></Row></Table></Worksheet>
</Workbook>"#,
    );
    assert_eq!(
        values(&xml),
        vec![
            (1, 1, "Str(\"Total\")".to_string()),
            (1, 2, "Float(12.5)".to_string()),
        ]
    );
    assert_eq!(
        elixcee::reader::read_workbook(&xml).unwrap()[0].name,
        "Orders"
    );

    let csv = write_bytes(
        "export_csv.xls",
        b"\xEF\xBB\xBFcode,name,qty\r\n00123,\"a, b\",4\r\n,\"say \"\"hi\"\"\",\n",
    );
    assert_eq!(
        values(&csv),
        vec![
            (1, 1, "Str(\"code\")".to_string()),
            (1, 2, "Str(\"name\")".to_string()),
            (1, 3, "Str(\"qty\")".to_string()),
            (2, 1, "Str(\"00123\")".to_string()),
            (2, 2, "Str(\"a, b\")".to_string()),
            (2, 3, "Int(4)".to_string()),
            (3, 2, "Str(\"say \\\"hi\\\"\")".to_string()),
        ]
    );
}

#[test]
fn shift_jis_csv_needs_the_legacy_formats_feature() {
    let csv = write_bytes(
        "export_sjis.xls",
        b"\x96\xbc\x91O,\x90\x94\x97\xca\r\n\x83e\x83X\x83g,5\r\n",
    );
    let result = read_values(&csv, None);
    if cfg!(feature = "legacy-formats") {
        let got: Vec<_> = result
            .unwrap()
            .iter()
            .map(|(r, c, v)| (r, c, format!("{v:?}")))
            .collect();
        assert_eq!(
            got,
            vec![
                (1, 1, "Str(\"名前\")".to_string()),
                (1, 2, "Str(\"数量\")".to_string()),
                (2, 1, "Str(\"テスト\")".to_string()),
                (2, 2, "Int(5)".to_string()),
            ]
        );
    } else {
        let error = result.err().unwrap();
        assert!(error.contains("not UTF-8"), "{error}");
    }
}

/// A compound file whose directory holds `streams`.
fn ole_file(streams: &[&str]) -> Vec<u8> {
    let mut bytes = vec![0u8; 512 + 128 * (streams.len() + 1)];
    bytes[..8].copy_from_slice(&[0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1]);
    for (index, name) in std::iter::once(&"Root Entry").chain(streams).enumerate() {
        let offset = 512 + 128 * index;
        let units: Vec<u16> = name.encode_utf16().collect();
        for (i, unit) in units.iter().enumerate() {
            bytes[offset + i * 2..offset + i * 2 + 2].copy_from_slice(&unit.to_le_bytes());
        }
        let len = ((units.len() + 1) * 2) as u16;
        bytes[offset + 64..offset + 66].copy_from_slice(&len.to_le_bytes());
        bytes[offset + 66] = if index == 0 { 5 } else { 2 };
    }
    bytes
}

#[test]
fn unreadable_files_say_what_they_are() {
    let encrypted = write_bytes(
        "secret.xlsx",
        &ole_file(&["EncryptionInfo", "EncryptedPackage"]),
    );
    for result in [
        read_values(&encrypted, None).err(),
        elixcee::reader::read_workbook(&encrypted).err(),
        elixcee::reader::rows::RowReader::open(
            &encrypted,
            None,
            elixcee::reader::rows::RowReaderOptions::default(),
        )
        .err(),
    ] {
        let error = result.unwrap();
        assert!(error.contains("password-protected"), "{error}");
    }

    let word = write_bytes("letter.xls", &ole_file(&["WordDocument"]));
    let error = read_values(&word, None).err().unwrap();
    assert!(error.contains("without a Workbook stream"), "{error}");

    let biff4 = write_bytes(
        "old.xls",
        &[0x09, 0x04, 0x06, 0x00, 0x00, 0x00, 0x10, 0x00, 0x01, 0x02],
    );
    let error = read_values(&biff4, None).err().unwrap();
    assert!(error.contains("BIFF2-4"), "{error}");

    let empty = write_bytes("empty.xls", b"");
    assert!(read_values(&empty, None).err().unwrap().contains("empty"));

    // Text saved as .xlsx is read as what it is; the row streamer, which
    // only reads packages, names it.
    let not_a_book = write_bytes("notes.xlsx", b"just some text\n");
    assert_eq!(
        values(&not_a_book),
        vec![(1, 1, "Str(\"just some text\")".to_string())]
    );
    let error = elixcee::reader::rows::RowReader::open(
        &not_a_book,
        None,
        elixcee::reader::rows::RowReaderOptions::default(),
    )
    .err()
    .unwrap();
    assert!(error.contains("delimited text"), "{error}");
}

#[test]
fn a_shared_string_repeated_in_every_cell_is_bounded() {
    use elixcee::reader::{ReadLimits, ReadOptions, read_sheet_values, read_workbook_with_options};
    // One 1 KiB shared string referenced by 200 cells: 200 KiB once copied
    // into every cell, from a file of a few KiB.
    let big = "x".repeat(1024);
    let shared = format!(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="200" uniqueCount="1"><si><t>{big}</t></si></sst>"#
    );
    let rows: String = (1..=100)
        .map(|r| {
            format!(
                r#"<row r="{r}"><c r="A{r}" t="s"><v>0</v></c><c r="B{r}" t="s"><v>0</v></c></row>"#
            )
        })
        .collect();
    let extra = [("xl/sharedStrings.xml", shared.as_str())];
    // The byte scanner's path and (a comment sends the sheet there) the full reader's.
    let fast = xlsx(
        "shared-fast.xlsx",
        "xl/worksheets/sheet1.xml",
        &rows,
        &extra,
    );
    let full = xlsx(
        "shared-full.xlsx",
        "xl/worksheets/sheet1.xml",
        &format!("<!-- c -->{rows}"),
        &extra,
    );
    let tight = ReadOptions {
        limits: ReadLimits {
            max_sheet_text_bytes: 100 * 1024,
            ..ReadLimits::default()
        },
        ..ReadOptions::default()
    };
    for path in [&fast, &full] {
        let error = read_workbook_with_options(path, &tight).err().unwrap();
        assert!(error.contains("max_sheet_text_bytes"), "{error}");
        let mut vm = elixcee::vm::Vm::new();
        let error = vm
            .load_workbook_file_with_options(path, &tight)
            .unwrap_err();
        assert!(error.contains("max_sheet_text_bytes"), "{error}");
        let sheets = read_workbook_with_options(path, &ReadOptions::default()).unwrap();
        assert_eq!(sheets[0].cells.len(), 200);
    }
    // read_values keeps the string shared on its fast path.
    assert_eq!(read_sheet_values(&fast, None, &tight).unwrap().len(), 200);
    let zero = ReadOptions {
        limits: ReadLimits {
            max_sheet_text_bytes: 0,
            ..ReadLimits::default()
        },
        ..ReadOptions::default()
    };
    assert!(
        zero.validate()
            .unwrap_err()
            .contains("max_sheet_text_bytes")
    );
}

#[test]
fn row_reader_reports_styles_dates_and_sheet_names() {
    use elixcee::reader::SheetCell;
    use elixcee::reader::rows::{
        CellMeta, RowReader, RowReaderOptions, sheet_names, sheet_names_from_reader,
    };
    let workbook = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><workbookPr date1904="1"/><sheets><sheet name="一覧" sheetId="1" r:id="rId1"/><sheet name="Data" sheetId="2" r:id="rId2"/></sheets></workbook>"#;
    let rels = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/></Relationships>"#;
    let styles = r##"<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><numFmts count="2"><numFmt numFmtId="176" formatCode="[$-411]ggge&quot;年&quot;m&quot;月&quot;d&quot;日&quot;"/><numFmt numFmtId="177" formatCode="#,##0.00"/></numFmts><cellXfs count="4"><xf numFmtId="0"/><xf numFmtId="14"/><xf numFmtId="176"/><xf numFmtId="177"/></cellXfs></styleSheet>"##;
    let sheet1 = worksheet(r#"<row r="1"><c r="A1"><v>1</v></c></row>"#);
    // Row 2 takes the byte scanner; row 3 (a prefixed cell) the full reader.
    let sheet2 = worksheet(
        r#"<row r="2"><c r="A2" s="1"><v>45000</v></c><c r="B2" s="2"><v>45001.5</v></c><c r="C2" s="3"><v>2.5</v></c><c r="D2" t="d" s="1"><v>2026-12-17T09:30:00</v></c></row><row r="3"><c r="A3" s="2"><v>7</v></c><x:c r="B3" s="1" xmlns:x="urn:x"><x:v>8</x:v></x:c></row>"#,
    );
    let path = temp_path("row_meta.xlsx");
    write_zip(
        &path,
        &[
            ("xl/workbook.xml", workbook),
            ("xl/_rels/workbook.xml.rels", rels),
            ("xl/styles.xml", styles),
            ("xl/worksheets/sheet1.xml", sheet1.as_str()),
            ("xl/worksheets/sheet2.xml", sheet2.as_str()),
        ],
    );
    let path = path.to_string_lossy().into_owned();
    assert_eq!(sheet_names(&path).unwrap(), ["一覧", "Data"]);
    let bytes = std::fs::read(&path).unwrap();
    assert_eq!(
        sheet_names_from_reader(std::io::Cursor::new(&bytes)).unwrap(),
        ["一覧", "Data"]
    );

    let mut reader =
        RowReader::open_bytes(bytes, Some("data"), RowReaderOptions::default()).unwrap();
    assert!(reader.date1904());
    assert_eq!(reader.sheet_names(), ["一覧", "Data"]);
    assert!(reader.row_meta().is_empty());
    let row = reader.next().unwrap().unwrap();
    assert_eq!(row.row, 2);
    assert_eq!(
        row.cells[3],
        Some(SheetCell::Str("2026-12-17T09:30:00".into()))
    );
    let styles: Vec<_> = reader.row_meta().iter().map(|m| m.style).collect();
    assert_eq!(styles, [1, 2, 3, 1]);
    let iso: Vec<_> = reader.row_meta().iter().map(|m| m.iso_date).collect();
    assert_eq!(iso, [false, false, false, true]);
    assert!(reader.is_date_style(1) && reader.is_date_style(2));
    assert!(!reader.is_date_style(0) && !reader.is_date_style(3) && !reader.is_date_style(9));
    let builtin = reader.number_format(1).unwrap();
    assert_eq!((builtin.id, builtin.code), (14, None));
    let custom = reader.number_format(2).unwrap();
    assert_eq!(custom.id, 176);
    assert_eq!(custom.code, Some(r#"[$-411]ggge"年"m"月"d"日""#));
    assert!(reader.number_format(4).is_none());

    let row = reader.next().unwrap().unwrap();
    assert_eq!(row.row, 3);
    assert_eq!(
        row.cells,
        vec![Some(SheetCell::Integer(7)), Some(SheetCell::Integer(8))]
    );
    let styles: Vec<_> = reader.row_meta().iter().map(|m| m.style).collect();
    assert_eq!(styles, [2, 1]);
    assert!(reader.next().is_none());

    let first = RowReader::open_reader(
        std::fs::File::open(&path).unwrap(),
        None,
        RowReaderOptions::default(),
    )
    .unwrap()
    .next()
    .unwrap()
    .unwrap();
    assert_eq!(first.cells, vec![Some(SheetCell::Integer(1))]);
    assert_eq!(CellMeta::default().style, 0);
    assert!(
        RowReader::open_bytes(b"not a zip".to_vec(), None, RowReaderOptions::default())
            .err()
            .unwrap()
            .contains("not an Office Open XML package")
    );
}

#[test]
fn row_reader_keeps_text_formula_spaces_odd_numbers_and_flags_errors() {
    use elixcee::reader::SheetCell;
    use elixcee::reader::rows::{RowReader, RowReaderOptions};
    use elixcee_types::ExcelError;
    // Row 1 takes the byte scanner; row 2 (a prefixed element) the full reader.
    let path = xlsx(
        "row_edge_values.xlsx",
        "xl/worksheets/sheet1.xml",
        r#"<row r="1"><c r="A1" t="str"><f>1</f><v> padded </v></c><c r="B1"><v>abc</v></c><c r="C1" t="e"><v>#SPILL!</v></c><c r="D1" t="e"><v>#N/A</v></c><c r="E1"><v>12</v></c></row><row r="2"><c r="A2" t="str"><v> padded </v></c><c r="B2"><v>abc</v></c><x:c r="C2" xmlns:x="urn:x"><x:v>1</x:v></x:c></row>"#,
        &[],
    );
    let mut reader = RowReader::open(&path, None, RowReaderOptions::default()).unwrap();
    let row = reader.next().unwrap().unwrap();
    assert_eq!(
        row.cells,
        vec![
            Some(SheetCell::Str(" padded ".into())),
            Some(SheetCell::Str("abc".into())),
            Some(SheetCell::Str("#SPILL!".into())),
            Some(SheetCell::Error(ExcelError::NA)),
            Some(SheetCell::Integer(12)),
        ]
    );
    let errors: Vec<_> = reader.row_meta().iter().map(|m| m.error).collect();
    assert_eq!(errors, [false, false, true, true, false]);
    let row = reader.next().unwrap().unwrap();
    assert_eq!(
        row.cells,
        vec![
            Some(SheetCell::Str(" padded ".into())),
            Some(SheetCell::Str("abc".into())),
            Some(SheetCell::Integer(1)),
        ]
    );
    // The whole-sheet readers agree.
    let values: Vec<_> = read_values(&path, None)
        .unwrap()
        .iter()
        .map(|(row, col, value)| (row, col, format!("{value:?}")))
        .filter(|(_, col, _)| *col <= 2)
        .collect();
    assert_eq!(
        values,
        [
            (1, 1, r#"Str(" padded ")"#.to_string()),
            (1, 2, r#"Str("abc")"#.to_string()),
            (2, 1, r#"Str(" padded ")"#.to_string()),
            (2, 2, r#"Str("abc")"#.to_string()),
        ]
    );
}

#[test]
fn row_reader_opens_case_duplicate_sheets_and_non_utf8_paths() {
    use elixcee::reader::SheetCell;
    use elixcee::reader::rows::{RowReader, RowReaderOptions, sheet_names};
    let workbook = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/><sheet name="data" sheetId="2" r:id="rId2"/></sheets></workbook>"#;
    let rels = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/></Relationships>"#;
    let sheet1 = worksheet(r#"<row r="1"><c r="A1"><v>1</v></c></row>"#);
    let sheet2 = worksheet(r#"<row r="1"><c r="A1"><v>2</v></c></row>"#);
    let parts = [
        ("xl/workbook.xml", workbook),
        ("xl/_rels/workbook.xml.rels", rels),
        ("xl/worksheets/sheet1.xml", sheet1.as_str()),
        ("xl/worksheets/sheet2.xml", sheet2.as_str()),
    ];
    let path = temp_path("dupcase.xlsx");
    write_zip(&path, &parts);
    assert_eq!(sheet_names(&path).unwrap(), ["Data", "data"]);
    let first = |sheet: &str| {
        RowReader::open(&path, Some(sheet), RowReaderOptions::default())
            .unwrap()
            .next()
            .unwrap()
            .unwrap()
            .cells
    };
    assert_eq!(first("Data"), vec![Some(SheetCell::Integer(1))]);
    assert_eq!(first("data"), vec![Some(SheetCell::Integer(2))]);
    // No exact match: the first sheet equal ignoring case.
    assert_eq!(first("DATA"), vec![Some(SheetCell::Integer(1))]);
    // The editable workbook still rejects them (it keys sheets by folded name).
    assert!(
        elixcee::reader::read_values(path.to_str().unwrap(), None)
            .err()
            .unwrap()
            .contains("duplicate worksheet name")
    );

    #[cfg(unix)]
    {
        use std::os::unix::ffi::OsStrExt;
        // "売上.xlsx" in CP932, as unzip leaves a Windows file name.
        let name = std::ffi::OsStr::from_bytes(b"\x94\x84\x8f\xe3.xlsx");
        let odd = temp_path("odd").with_file_name(name);
        assert!(odd.to_str().is_none());
        if let Err(error) = std::fs::copy(&path, &odd) {
            // APFS can reject an invalid UTF-8 name before the reader can
            // open it. The case-sensitive sheet assertions above still run.
            assert_eq!(error.raw_os_error(), Some(libc::EILSEQ), "{error}");
            return;
        }
        assert_eq!(sheet_names(&odd).unwrap(), ["Data", "data"]);
        let rows: Vec<_> = RowReader::open(&odd, None, RowReaderOptions::default())
            .unwrap()
            .collect();
        assert_eq!(rows.len(), 1);
        let text =
            temp_path("odd-text").with_file_name(std::ffi::OsStr::from_bytes(b"\x94\x84.xlsx"));
        std::fs::write(&text, "a,b\n").unwrap();
        assert!(
            RowReader::open(&text, None, RowReaderOptions::default())
                .err()
                .unwrap()
                .contains("not an Office Open XML package")
        );
        let _ = std::fs::remove_file(&odd);
        let _ = std::fs::remove_file(&text);
    }
}

#[test]
fn text_and_flat_opendocument_files_open_under_their_own_names() {
    let csv = temp_path("plain.csv").to_str().unwrap().to_string();
    std::fs::write(&csv, "name,code,n\n\"a,b\",007,1.5\n").unwrap();
    let sheets = read_workbook(&csv).unwrap();
    assert_eq!(sheets[0].cells[&(2, 1)], SheetCell::Str("a,b".into()));
    assert_eq!(sheets[0].cells[&(2, 2)], SheetCell::Str("007".into()));
    assert_eq!(sheets[0].cells[&(2, 3)], SheetCell::Float(1.5));

    let tsv = temp_path("tabs.tsv").to_str().unwrap().to_string();
    std::fs::write(&tsv, "1,5\tx\n").unwrap();
    let sheets = read_workbook(&tsv).unwrap();
    assert_eq!(sheets[0].cells[&(1, 1)], SheetCell::Str("1,5".into()));
    assert_eq!(sheets[0].cells[&(1, 2)], SheetCell::Str("x".into()));

    let fods = temp_path("flat.fods").to_str().unwrap().to_string();
    std::fs::write(
        &fods,
        r#"<?xml version="1.0" encoding="UTF-8"?>
<office:document xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" office:mimetype="application/vnd.oasis.opendocument.spreadsheet">
<office:body><office:spreadsheet><table:table table:name="Flat"><table:table-row><table:table-cell office:value-type="float" office:value="2"/></table:table-row></table:table></office:spreadsheet></office:body></office:document>"#,
    )
    .unwrap();
    let sheets = read_workbook(&fods).unwrap();
    assert_eq!(sheets[0].name, "Flat");
    assert_eq!(sheets[0].cells[&(1, 1)], SheetCell::Integer(2));
    for path in [csv, tsv, fods] {
        let _ = std::fs::remove_file(path);
    }
}
