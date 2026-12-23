use super::*;
use std::io::Write;
use zip::write::SimpleFileOptions;

// The path-based and bytes-based entry points must read the exact same real .xlsx
// fixture into equal sheet data — read_workbook_from_bytes is meant to be a pure
// buffer-input alternative to read_workbook(path), not a second implementation with
// its own drift (see docs/xlsx-architecture.md's "reader.rs buffer-API resolution").
fn cell_map_eq(a: &HashMap<(u32, u32), SheetCell>, b: &HashMap<(u32, u32), SheetCell>) -> bool {
    if a.len() != b.len() {
        return false;
    }
    a.iter().all(|(k, v)| match (v, b.get(k)) {
        (SheetCell::Integer(x), Some(SheetCell::Integer(y))) => x == y,
        (SheetCell::Float(x), Some(SheetCell::Float(y))) => x == y,
        (SheetCell::Str(x), Some(SheetCell::Str(y))) => x == y,
        (SheetCell::Bool(x), Some(SheetCell::Bool(y))) => x == y,
        (SheetCell::Error(x), Some(SheetCell::Error(y))) => x == y,
        _ => false,
    })
}

#[test]
fn read_workbook_from_bytes_matches_read_workbook_on_a_real_xlsx_fixture() {
    let path = concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/tests/fixtures/e2e/source.xlsx"
    );
    let from_path = read_workbook(path).expect("read_workbook(path) should succeed");
    let bytes = std::fs::read(path).expect("fixture should be readable");
    let from_bytes =
        read_workbook_from_bytes(&bytes).expect("read_workbook_from_bytes should succeed");

    assert_eq!(from_path.len(), from_bytes.sheets.len());
    for (a, bs) in from_path.iter().zip(from_bytes.sheets.iter()) {
        let b = &bs.sheet;
        assert_eq!(a.name, b.name);
        assert_eq!(a.sheet_id, b.sheet_id);
        assert_eq!(a.merged_ranges, b.merged_ranges);
        assert_eq!(a.hidden_rows, b.hidden_rows);
        assert_eq!(a.hidden_columns, b.hidden_columns);
        assert!(cell_map_eq(&a.cells, &b.cells));
    }
}

#[test]
fn read_workbook_from_bytes_rejects_a_non_zip_buffer() {
    assert!(read_workbook_from_bytes(b"not a zip file").is_err());
}

#[test]
fn external_link_policy_detects_only_workbook_external_link_relationships() {
    let external = r#"<Relationships><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink" Target="externalLinks/externalLink1.xml"/></Relationships>"#;
    let worksheet = r#"<Relationships><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#;
    assert!(workbook_has_external_link_relationship(external));
    assert!(!workbook_has_external_link_relationship(worksheet));
}

#[test]
fn read_options_reject_a_work_budget_before_parsing() {
    let bytes = minimal_workbook_zip(None, br#"<worksheet/>"#);
    let options = ReadOptions {
        max_work_units: Some(1),
        ..ReadOptions::default()
    };
    let error = match read_workbook_from_bytes_with_options(&bytes, &options) {
        Ok(_) => panic!("work budget should reject before parsing"),
        Err(error) => error,
    };
    assert!(
        error.contains("READER_WORK_BUDGET"),
        "unexpected error: {error}"
    );
}

#[test]
fn read_options_honor_cancellation_before_parsing() {
    let bytes = minimal_workbook_zip(None, br#"<worksheet/>"#);
    let flag = Arc::new(AtomicBool::new(true));
    let options = ReadOptions {
        cancellation: Some(flag),
        ..ReadOptions::default()
    };
    let error = match read_workbook_from_bytes_with_options(&bytes, &options) {
        Ok(_) => panic!("cancellation should reject before parsing"),
        Err(error) => error,
    };
    assert!(
        error.contains("READER_CANCELED"),
        "unexpected error: {error}"
    );
}

#[test]
fn read_options_validate_timeout_and_budget_values() {
    let timeout = ReadOptions {
        timeout_ms: Some(0),
        ..ReadOptions::default()
    };
    assert!(timeout.validate().unwrap_err().contains("timeout_ms"));
    let budget = ReadOptions {
        max_work_units: Some(0),
        ..ReadOptions::default()
    };
    assert!(budget.validate().unwrap_err().contains("max_work_units"));
}

#[test]
fn read_budget_rejects_an_expired_deadline() {
    let budget = ReadBudget {
        max_work_units: None,
        deadline: Some(Instant::now()),
        cancellation: None,
        consumed: 0,
        limits: ReadLimits::default(),
    };
    let error = budget.check().unwrap_err();
    assert!(
        error.contains("READER_TIMEOUT"),
        "unexpected error: {error}"
    );
}

#[test]
fn budgeted_entry_read_honors_cancellation_between_chunks() {
    struct CancelAfterOneRead {
        reads: usize,
        cancellation: Arc<AtomicBool>,
    }

    impl Read for CancelAfterOneRead {
        fn read(&mut self, buffer: &mut [u8]) -> std::io::Result<usize> {
            if self.reads == 0 {
                self.reads += 1;
                buffer[0] = b'a';
                self.cancellation.store(true, Ordering::Relaxed);
                Ok(1)
            } else {
                Ok(0)
            }
        }
    }

    let cancellation = Arc::new(AtomicBool::new(false));
    let budget = ReadBudget {
        max_work_units: None,
        deadline: None,
        cancellation: Some(Arc::clone(&cancellation)),
        consumed: 0,
        limits: ReadLimits::default(),
    };
    let mut reader = BudgetedRead {
        inner: CancelAfterOneRead {
            reads: 0,
            cancellation,
        },
        budget: &budget,
    };
    let mut output = String::new();
    let error = reader.read_to_string(&mut output).unwrap_err();
    assert!(error.to_string().contains("READER_CANCELED"));
}

fn minimal_workbook_zip(styles: Option<&[u8]>, sheet: &[u8]) -> Vec<u8> {
    minimal_workbook_zip_with_target(styles, sheet, "worksheets/sheet1.xml")
}

fn minimal_workbook_zip_with_target(styles: Option<&[u8]>, sheet: &[u8], target: &str) -> Vec<u8> {
    let mut zip = zip::ZipWriter::new(Cursor::new(Vec::new()));
    let options = SimpleFileOptions::default();
    zip.start_file("xl/workbook.xml", options).unwrap();
    zip.write_all(
        br#"<workbook><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>"#,
    )
    .unwrap();
    zip.start_file("xl/_rels/workbook.xml.rels", options)
        .unwrap();
    zip.write_all(
            format!(
                "<Relationships><Relationship Id=\"rId1\" Type=\"/worksheet\" Target=\"{target}\"/></Relationships>"
            )
            .as_bytes(),
        )
        .unwrap();
    zip.start_file("xl/worksheets/sheet1.xml", options).unwrap();
    zip.write_all(sheet).unwrap();
    if let Some(styles) = styles {
        zip.start_file("xl/styles.xml", options).unwrap();
        zip.write_all(styles).unwrap();
    }
    zip.finish().unwrap().into_inner()
}

#[test]
fn read_workbook_from_bytes_rejects_invalid_utf8_in_present_styles() {
    let bytes = minimal_workbook_zip(Some(&[0xff]), br#"<worksheet/>"#);
    let error = match read_workbook_from_bytes(&bytes) {
        Ok(_) => panic!("invalid styles should be rejected"),
        Err(error) => error,
    };
    assert!(error.contains("valid UTF-8"), "unexpected error: {error}");
}

#[test]
fn read_workbook_from_bytes_rejects_invalid_utf8_in_present_worksheet() {
    let bytes = minimal_workbook_zip(None, &[0xff]);
    let error = match read_workbook_from_bytes(&bytes) {
        Ok(_) => panic!("invalid worksheet should be rejected"),
        Err(error) => error,
    };
    assert!(error.contains("valid UTF-8"), "unexpected error: {error}");
}

#[test]
fn fused_worksheet_validation_preserves_security_errors() {
    let cases: &[&[u8]] = &[
        br#"<worksheet ref="A1" ref="B1"/>"#,
        b"<worksheet><sheetData></worksheet>",
        b"<!DOCTYPE worksheet><worksheet/>",
        b"text<worksheet/>",
    ];
    for &sheet in cases {
        let xml = std::str::from_utf8(sheet).unwrap();
        let expected = validate_xml_budget("xl/worksheets/sheet1.xml", xml).unwrap_err();
        let bytes = minimal_workbook_zip(None, sheet);
        let actual = match read_workbook_from_bytes(&bytes) {
            Ok(_) => panic!("malformed worksheet should be rejected: {xml}"),
            Err(error) => error,
        };
        assert_eq!(actual, expected, "different error for {xml:?}");
    }
}

#[test]
fn fused_worksheet_validation_preserves_shared_string_errors() {
    let cases: &[(&[u8], &str)] = &[
            (
                br#"<worksheet><sheetData><row r="1"><c r="A1" t="s"><v/></c></row></sheetData></worksheet>"#,
                "shared string cell has an invalid index",
            ),
            (
                br#"<worksheet><sheetData><row r="1"><c r="A1" t="s"><v>0</v></c></row></sheetData></worksheet>"#,
                "shared string cell refers to an invalid index",
            ),
        ];
    for &(sheet, expected) in cases {
        let bytes = minimal_workbook_zip(None, sheet);
        let actual = match read_workbook_from_bytes(&bytes) {
            Ok(_) => panic!("invalid shared-string reference should be rejected"),
            Err(error) => error,
        };
        assert_eq!(actual, expected);
    }
}

#[test]
fn read_workbook_from_bytes_rejects_a_missing_worksheet_part() {
    let mut zip = zip::ZipWriter::new(Cursor::new(Vec::new()));
    let options = SimpleFileOptions::default();
    zip.start_file("xl/workbook.xml", options).unwrap();
    zip.write_all(
        br#"<workbook><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>"#,
    )
    .unwrap();
    zip.start_file("xl/_rels/workbook.xml.rels", options)
        .unwrap();
    zip.write_all(
            br#"<Relationships><Relationship Id="rId1" Type="/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#,
        )
        .unwrap();
    let bytes = zip.finish().unwrap().into_inner();
    let error = match read_workbook_from_bytes(&bytes) {
        Ok(_) => panic!("a missing worksheet part should be rejected"),
        Err(error) => error,
    };
    assert!(
        error.contains("worksheet part is missing"),
        "unexpected error: {error}"
    );
}

#[test]
fn read_workbook_from_bytes_rejects_a_missing_worksheet_relationship() {
    let mut zip = zip::ZipWriter::new(Cursor::new(Vec::new()));
    let options = SimpleFileOptions::default();
    zip.start_file("xl/workbook.xml", options).unwrap();
    zip.write_all(
        br#"<workbook><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>"#,
    )
    .unwrap();
    zip.start_file("xl/_rels/workbook.xml.rels", options)
        .unwrap();
    zip.write_all(br#"<Relationships/>"#).unwrap();
    let bytes = zip.finish().unwrap().into_inner();
    let error = match read_workbook_from_bytes(&bytes) {
        Ok(_) => panic!("a missing worksheet relationship should be rejected"),
        Err(error) => error,
    };
    assert!(
        error.contains("worksheet relationship is missing"),
        "unexpected error: {error}"
    );
}

#[test]
fn read_workbook_from_bytes_rejects_a_worksheet_target_that_escapes_the_package() {
    let bytes = minimal_workbook_zip_with_target(None, br#"<worksheet/>"#, "../../outside.xml");
    let error = match read_workbook_from_bytes(&bytes) {
        Ok(_) => panic!("a worksheet target escaping the package should be rejected"),
        Err(error) => error,
    };
    assert!(
        error.contains("escapes ZIP root"),
        "unexpected error: {error}"
    );
}

#[test]
fn worksheet_relationships_reject_external_targets() {
    let xml = br#"<Relationships><Relationship Id="rId1" Type="/worksheet" Target="https://example.test/sheet.xml" TargetMode="External"/></Relationships>"#;
    let error = xlsx_worksheet_rels(std::str::from_utf8(xml).unwrap()).unwrap_err();
    assert!(
        error.contains("external worksheet relationship target"),
        "unexpected error: {error}"
    );
}

#[test]
fn worksheet_relationships_reject_duplicate_ids() {
    let xml = br#"<Relationships><Relationship Id="rId1" Type="/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId1" Type="/worksheet" Target="worksheets/sheet2.xml"/></Relationships>"#;
    let error = xlsx_worksheet_rels(std::str::from_utf8(xml).unwrap()).unwrap_err();
    assert!(
        error.contains("duplicate worksheet relationship id"),
        "unexpected error: {error}"
    );
}

#[test]
fn zip_validation_rejects_path_traversal_entries() {
    let mut zip = zip::ZipWriter::new(Cursor::new(Vec::new()));
    zip.start_file("../outside.xml", SimpleFileOptions::default())
        .unwrap();
    zip.write_all(b"not valid workbook data").unwrap();
    let bytes = zip.finish().unwrap().into_inner();
    let mut archive = ZipArchive::new(Cursor::new(bytes)).unwrap();
    let error = validate_zip_archive(&mut archive).unwrap_err();
    assert!(error.contains("unsafe path"));
}

#[test]
fn zip_entry_metadata_rejects_each_resource_limit() {
    let error =
        validate_zip_entry_metadata("large.xml", ZIP_ENTRY_MAX_BYTES + 1, 1, 0).unwrap_err();
    assert!(error.contains("too large"));

    let error = validate_zip_entry_metadata("combined.xml", 1, 1, ZIP_MAX_TOTAL_BYTES).unwrap_err();
    assert!(error.contains("maximum size"));

    let error =
        validate_zip_entry_metadata("bomb.xml", ZIP_MAX_COMPRESSION_RATIO + 1, 1, 0).unwrap_err();
    assert!(error.contains("compression ratio"));

    let error = validate_zip_entry_metadata("/absolute.xml", 1, 1, 0).unwrap_err();
    assert!(error.contains("unsafe path"));
}

#[test]
fn zip_entry_metadata_accepts_limits_without_exceeding_them() {
    assert_eq!(
        validate_zip_entry_metadata(
            "ok.xml",
            ZIP_ENTRY_MAX_BYTES,
            ZIP_ENTRY_MAX_BYTES / ZIP_MAX_COMPRESSION_RATIO,
            0
        )
        .unwrap(),
        ZIP_ENTRY_MAX_BYTES
    );
    assert_eq!(
        validate_zip_entry_metadata("ok.xml", 1, 1, ZIP_MAX_TOTAL_BYTES - 1).unwrap(),
        ZIP_MAX_TOTAL_BYTES
    );
    assert_eq!(
        validate_zip_entry_metadata("ok.xml", ZIP_MAX_COMPRESSION_RATIO, 1, 0).unwrap(),
        ZIP_MAX_COMPRESSION_RATIO
    );
}

#[test]
fn xml_budget_rejects_external_entity_declarations() {
    let error = validate_xml_budget(
        "workbook.xml",
        "<!DOCTYPE workbook [<!ENTITY x SYSTEM 'file:///secret'>]><workbook/>",
    )
    .unwrap_err();
    assert!(error.contains("DTD or entity"));
}

#[test]
fn xml_budget_rejects_unclosed_documents() {
    let error = validate_xml_budget("sheet.xml", "<worksheet><sheetData/>").unwrap_err();
    assert!(error.contains("unclosed"));
}

#[test]
fn xml_budget_rejects_duplicate_attributes() {
    let error = validate_xml_budget("sheet.xml", r#"<worksheet ref="A1" ref="B1"/>"#).unwrap_err();
    assert!(error.contains("duplicate attribute"));
}

#[test]
fn xml_attribute_duplicate_checks_cover_both_sides_of_small_list_threshold() {
    for count in [0, 1, 7, 8, 9, 32] {
        let attrs: String = (0..count).map(|i| format!(" a{i}='日本語>{i}'")).collect();
        let valid = format!("<root><c{attrs}/><c a0='again'/><c{attrs}/></root>");
        validate_xml_budget("sheet.xml", &valid).unwrap();
        if count > 0 {
            for duplicate in [0, count - 1] {
                let invalid = format!("<root><c{attrs} a{duplicate}='duplicate'/></root>");
                assert!(
                    validate_xml_budget("sheet.xml", &invalid)
                        .unwrap_err()
                        .contains("duplicate attribute")
                );
            }
        }
    }
}

#[test]
fn byte_tag_close_scan_preserves_unicode_quotes_and_unterminated_errors() {
    for body in ["x 日本語='a>b'", "x a=\"日本語>🙂\" b='\"'", "x/", "x"] {
        let xml = format!("{body}>tail");
        assert_eq!(find_tag_close(&xml), Some(body.len()));
    }
    for body in ["x a='日本語>", "x a=\"🙂>", "x", ""] {
        assert_eq!(find_tag_close(body), None);
    }
}

#[test]
fn worksheet_attribute_storage_is_reused_without_leaking_values_or_names() {
    let xml = "<root first='&amp;' second='日本語'><c t='n' r='A1'><v>1</v></c><c r='B1'/></root>";
    let mut iter = XmlIter::new(xml);
    let root = iter.next_ev().unwrap();
    let Ev::Open(_, ref attrs) = root else {
        panic!("root event")
    };
    assert_eq!(attr_get(attrs, "first"), Some("&"));
    let pointer = attrs.as_ptr();
    iter.recycle_attributes(root);
    let cell = iter.next_ev().unwrap();
    let Ev::Open(_, ref attrs) = cell else {
        panic!("cell event")
    };
    assert_eq!(attrs.as_ptr(), pointer);
    assert_eq!(attrs.len(), 2);
    assert_eq!(attr_get(attrs, "first"), None);
    assert_eq!(attr_get(attrs, "t"), Some("n"));
    iter.recycle_attributes(cell);
    while let Some(event) = iter.next_ev() {
        if let Ev::SelfClose(_, ref attrs) = event {
            assert_eq!(attrs.as_ptr(), pointer);
            assert_eq!(attrs.len(), 1);
            assert_eq!(attr_get(attrs, "r"), Some("B1"));
            assert_eq!(attr_get(attrs, "t"), None);
        }
        iter.recycle_attributes(event);
    }
    assert!(!iter.malformed);
}

#[test]
fn declaration_prefilter_matches_the_previous_byte_window_policy() {
    for declaration in [
        "<!doctype",
        "<!ENTITY",
        "<!DoCtYpE",
        "<!eNtItY",
        "<!entityX",
        "<!enti",
        "<!",
        "🙂",
    ] {
        for (prefix, suffix) in [
            ("", ""),
            ("日本語<!-- ", " -->"),
            ("<![CDATA[", "]]>"),
            ("<root a='", "'/>"),
        ] {
            let xml = format!("{prefix}{declaration}{suffix}");
            let expected = [b"<!doctype".as_slice(), b"<!entity".as_slice()]
                .iter()
                .any(|needle| {
                    xml.as_bytes()
                        .windows(needle.len())
                        .any(|window| window.eq_ignore_ascii_case(needle))
                });
            assert_eq!(
                validate_xml_preamble("test.xml", &xml).is_err(),
                expected,
                "{xml}"
            );
        }
    }
}

#[test]
fn xml_budget_rejects_mismatched_closing_tags() {
    let error = validate_xml_budget("sheet.xml", "<worksheet><sheetData></worksheet>").unwrap_err();
    assert!(error.contains("mismatched closing tag"));
}

#[test]
fn xml_budget_rejects_multiple_roots_and_outside_text() {
    let error = validate_xml_budget("sheet.xml", "<worksheet/><worksheet/>").unwrap_err();
    assert!(error.contains("multiple root elements"));

    let error = validate_xml_budget("sheet.xml", "text<worksheet/>").unwrap_err();
    assert!(error.contains("outside the root element"));
}

#[test]
fn xml_budget_rejects_a_document_without_a_root() {
    let error = validate_xml_budget("sheet.xml", "   ").unwrap_err();
    assert!(error.contains("no root element"));
}

#[test]
fn xml_budget_rejects_unterminated_xml_constructs() {
    for xml in [
        "<worksheet><!-- unterminated",
        "<worksheet><![CDATA[unterminated</worksheet>",
        "<worksheet></worksheet",
        "<worksheet>",
        "<worksheet attr=\"unterminated>",
    ] {
        let error = validate_xml_budget("sheet.xml", xml).unwrap_err();
        assert!(
            error.contains("malformed") || error.contains("unclosed"),
            "unexpected error for {xml:?}: {error}"
        );
    }
}

#[test]
fn xml_budget_rejects_malformed_tag_names_and_attributes() {
    for xml in [
        "<>",
        "<worksheet missing_value>",
        "<worksheet value=unquoted/>",
        "<worksheet value=\"unterminated/>",
        "<worksheet value=\"bad<value\"/>",
    ] {
        let error = validate_xml_budget("sheet.xml", xml).unwrap_err();
        assert!(error.contains("malformed") || error.contains("unclosed"));
    }
}

#[test]
fn xml_budget_rejects_unknown_declarations_and_unterminated_processing_instructions() {
    for xml in [
        "<!unknown><worksheet/>",
        "<worksheet><?processing instruction></worksheet>",
    ] {
        let error = validate_xml_budget("sheet.xml", xml).unwrap_err();
        assert!(error.contains("malformed") || error.contains("multiple root"));
    }
    validate_xml_budget("sheet.xml", "<?xml version=\"1.0\"?><worksheet/>")
        .expect("well-formed processing instructions should remain accepted");
}

#[test]
fn xml_budget_rejects_forbidden_control_characters() {
    for control in ['\0', '\u{1}', '\u{b}', '\u{1f}'] {
        let xml = format!("<worksheet>value{control}</worksheet>");
        let error = validate_xml_budget("sheet.xml", &xml).unwrap_err();
        assert!(error.contains("control character"));
    }
    validate_xml_budget("sheet.xml", "<worksheet>\t\n\r</worksheet>")
        .expect("XML whitespace controls should remain accepted");
}

#[test]
fn xml_budget_accepts_a_normal_document_and_xsd_boolean_literals() {
    let xml = r#"<?xml version="1.0"?><worksheet><row hidden="true"><c r="A1"/></row></worksheet>"#;
    validate_xml_budget("sheet.xml", xml).expect("normal XML should stay within the budget");
}

#[test]
fn workbook_model_limits_reject_excessive_shape_counts() {
    let error = validate_workbook_model_count(WORKBOOK_MAX_SHEETS + 1).unwrap_err();
    assert!(error.contains("too many sheets"));

    let error = validate_sheet_model("Sheet1", SHEET_MAX_CELLS + 1, 0).unwrap_err();
    assert!(error.contains("too many cells"));

    let error = validate_sheet_model("Sheet1", 0, SHEET_MAX_MERGES + 1).unwrap_err();
    assert!(error.contains("too many merged ranges"));
}

#[test]
fn shared_string_limit_rejects_excessive_count() {
    let strings = vec![String::new(); SHARED_STRINGS_MAX_COUNT + 1];
    let error = validate_shared_strings(&strings).unwrap_err();
    assert!(error.contains("shared strings table is too large"));
}

#[test]
fn shared_string_refs_reject_missing_indices() {
    let valid = r#"<worksheet><sheetData><row r="1"><c r="A1" t="s"><v>0</v></c></row></sheetData></worksheet>"#;
    validate_shared_string_refs(valid, &["ok".into()]).unwrap();

    let invalid = r#"<worksheet><sheetData><row r="1"><c r="A1" t="s"><v>1</v></c></row></sheetData></worksheet>"#;
    let error = validate_shared_string_refs(invalid, &["ok".into()]).unwrap_err();
    assert!(error.contains("invalid index"));
}

#[test]
fn chart_projection_reads_basic_line_chart_source_and_title() {
    let xml = r#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart><c:title><c:tx><c:rich><a:t>Revenue</a:t></c:rich></c:tx></c:title><c:plotArea><c:lineChart><c:ser><c:cat><c:strRef><c:f>'Sheet 1'!$A$2:$A$3</c:f></c:strRef></c:cat><c:val><c:numRef><c:f>'Sheet 1'!$B$2:$B$3</c:f></c:numRef></c:val><c:spPr><a:solidFill><a:srgbClr val="12abEF"/></a:solidFill></c:spPr></c:ser></c:lineChart><c:catAx><c:title><c:tx><c:rich><a:t>Month</a:t></c:rich></c:tx></c:title></c:catAx><c:valAx><c:title><c:tx><c:rich><a:t>Amount</a:t></c:rich></c:tx></c:title></c:valAx></c:plotArea><c:legend/></c:chart></c:chartSpace>"#;
    let chart = parse_chart_xml(xml).expect("basic chart should be projected");
    assert_eq!(chart.ref_range, ((1, 1), (3, 2)));
    assert_eq!(chart.chart_type, "line");
    assert_eq!(chart.title, "Revenue");
    assert_eq!(chart.x_axis_title.as_deref(), Some("Month"));
    assert_eq!(chart.y_axis_title.as_deref(), Some("Amount"));
    assert_eq!(chart.series_colors, vec!["12ABEF"]);
    assert!(chart.legend);
}

#[test]
fn drawing_projection_reads_chart_relationship_and_anchor_size() {
    let xml = r#"<xdr:wsDr><xdr:twoCellAnchor><xdr:from><xdr:col>3</xdr:col><xdr:row>1</xdr:row></xdr:from><xdr:to><xdr:col>10</xdr:col><xdr:row>17</xdr:row></xdr:to><xdr:graphicFrame><xdr:graphic><a:graphicData><c:chart r:id="rId2"/></a:graphicData></xdr:graphic></xdr:graphicFrame></xdr:twoCellAnchor></xdr:wsDr>"#;
    assert_eq!(
        drawing_chart_anchors(xml),
        vec![("rId2".to_string(), 7, 16)]
    );
}

#[test]
fn drawing_projection_reads_excel_style_one_cell_chart_anchor() {
    let xml = r#"<xdr:wsDr><xdr:oneCellAnchor><xdr:from><xdr:col>3</xdr:col><xdr:row>1</xdr:row></xdr:from><xdr:ext cx="5400000" cy="2700000"/><xdr:graphicFrame><xdr:graphic><a:graphicData><c:chart r:id="rId3"/></a:graphicData></xdr:graphic></xdr:graphicFrame></xdr:oneCellAnchor></xdr:wsDr>"#;
    assert_eq!(
        drawing_chart_anchors(xml),
        vec![("rId3".to_string(), 7, 16)]
    );
}
