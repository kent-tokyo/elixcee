use super::*;

#[test]
fn parse_merge_ref_reads_top_left_and_bottom_right() {
    assert_eq!(parse_merge_ref("A1:C1"), Some(((1, 1), (1, 3))));
    assert_eq!(parse_merge_ref("B3:B4"), Some(((3, 2), (4, 2))));
}

#[test]
fn parse_merge_ref_rejects_a_single_cell_with_no_colon() {
    assert_eq!(parse_merge_ref("A1"), None);
}

#[test]
fn xlsx_sheet_cells_reads_merge_cells() {
    let xml = r#"<worksheet>
<sheetData>
<row r="1"><c r="A1"><v>1</v></c></row>
</sheetData>
<mergeCells count="2">
<mergeCell ref="A1:C1"/>
<mergeCell ref="B3:B4"/>
</mergeCells>
</worksheet>"#;
    let data = xlsx_sheet_cells(xml, &[], &[]);
    assert_eq!(data.cells.len(), 1);
    assert_eq!(data.merged_ranges, vec![((1, 1), (1, 3)), ((3, 2), (4, 2))]);
}

#[test]
fn xlsx_sheet_cells_with_no_merge_cells_element_has_empty_merged_ranges() {
    let xml =
        r#"<worksheet><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData></worksheet>"#;
    let data = xlsx_sheet_cells(xml, &[], &[]);
    assert!(data.merged_ranges.is_empty());
    assert!(data.hidden_rows.is_empty());
    assert!(data.hidden_columns.is_empty());
}

// ── Milestone B7b: hidden row/column parsing ────────────────────────────

#[test]
fn xlsx_sheet_cells_coalesces_consecutive_hidden_rows_into_intervals() {
    let xml = r#"<worksheet>
<cols>
<col min="2" max="2" hidden="1"/>
</cols>
<sheetData>
<row r="1"><c r="A1"><v>1</v></c></row>
<row r="11" hidden="1"/>
<row r="12" hidden="1"/>
<row r="13" hidden="1"/>
<row r="14" hidden="1"/>
<row r="20"><c r="A20"><v>2</v></c></row>
<row r="30" hidden="1"/>
<row r="31" hidden="1"/>
</sheetData>
</worksheet>"#;
    let data = xlsx_sheet_cells(xml, &[], &[]);
    assert_eq!(data.hidden_rows, vec![(11, 14), (30, 31)]);
    assert_eq!(data.hidden_columns, vec![(2, 2)]);
}

#[test]
fn xlsx_sheet_cells_starts_a_new_interval_across_a_row_number_gap() {
    // Row 6 is entirely absent from <sheetData> (no <row r="6"> element
    // at all) — row 5 and row 7 being hidden must NOT coalesce into a
    // single (5,7) interval just because no explicit non-hidden row
    // separates them.
    let xml = r#"<worksheet><sheetData>
<row r="5" hidden="1"/>
<row r="7" hidden="1"/>
</sheetData></worksheet>"#;
    let data = xlsx_sheet_cells(xml, &[], &[]);
    assert_eq!(data.hidden_rows, vec![(5, 5), (7, 7)]);
}

#[test]
fn xlsx_sheet_cells_reads_a_multi_column_hidden_col_span_without_coalescing() {
    let xml = r#"<worksheet><cols>
<col min="2" max="4" hidden="1"/>
<col min="6" max="6"/>
</cols><sheetData></sheetData></worksheet>"#;
    let data = xlsx_sheet_cells(xml, &[], &[]);
    assert_eq!(data.hidden_columns, vec![(2, 4)]);
}

#[test]
fn xlsx_sheet_cells_accepts_the_xsd_boolean_true_literal_for_hidden() {
    // Confirmed live: the oracle's own writer emits hidden="true" (not "1") for
    // <col>, while emitting hidden="1" (not "true") for <row> — both are valid
    // xsd:boolean lexical forms per the OOXML spec, so both must be recognized on
    // both elements rather than each hardcoding the one literal the writer happened
    // to use for it.
    let xml = r#"<worksheet><cols>
<col min="1" max="1" hidden="true"/>
</cols><sheetData>
<row r="1" hidden="true"><c r="A1"><v>1</v></c></row>
</sheetData></worksheet>"#;
    let data = xlsx_sheet_cells(xml, &[], &[]);
    assert_eq!(data.hidden_columns, vec![(1, 1)]);
    assert_eq!(data.hidden_rows, vec![(1, 1)]);
}

// ── P2: row height / column width parsing ───────────────────────────────

#[test]
fn xlsx_sheet_cells_reads_a_custom_row_height() {
    let xml = r#"<worksheet><sheetData>
<row r="5" ht="30.5" customHeight="1"><c r="A5"><v>1</v></c></row>
</sheetData></worksheet>"#;
    let data = xlsx_sheet_cells(xml, &[], &[]);
    assert_eq!(data.row_heights.get(&5), Some(&30.5));
}

#[test]
fn xlsx_sheet_cells_ignores_ht_without_custom_height() {
    // Real Excel ignores a bare `ht` without `customHeight="1"` -- some
    // producers emit `ht` alongside an auto-fit row without ever setting
    // the flag, and that must not be recorded as an explicit height.
    let xml = r#"<worksheet><sheetData>
<row r="5" ht="30.5"><c r="A5"><v>1</v></c></row>
</sheetData></worksheet>"#;
    let data = xlsx_sheet_cells(xml, &[], &[]);
    assert!(data.row_heights.is_empty());
}

#[test]
fn xlsx_sheet_cells_reads_a_custom_column_width_range() {
    let xml = r#"<worksheet><cols>
<col min="2" max="4" width="12.5" customWidth="1"/>
</cols><sheetData></sheetData></worksheet>"#;
    let data = xlsx_sheet_cells(xml, &[], &[]);
    assert_eq!(data.column_widths, vec![(2, 4, 12.5)]);
}

#[test]
fn xlsx_sheet_cells_ignores_width_without_custom_width() {
    let xml = r#"<worksheet><cols>
<col min="2" max="4" width="12.5"/>
</cols><sheetData></sheetData></worksheet>"#;
    let data = xlsx_sheet_cells(xml, &[], &[]);
    assert!(data.column_widths.is_empty());
}

#[test]
fn xlsx_sheet_cells_row_height_and_hidden_are_independent() {
    // A row can be both explicitly-heighted and hidden at once -- confirm
    // one attribute's parsing doesn't clobber the other's.
    let xml = r#"<worksheet><sheetData>
<row r="5" ht="20" customHeight="1" hidden="1"/>
</sheetData></worksheet>"#;
    let data = xlsx_sheet_cells(xml, &[], &[]);
    assert_eq!(data.row_heights.get(&5), Some(&20.0));
    assert_eq!(data.hidden_rows, vec![(5, 5)]);
}

#[test]
fn ods_parse_reads_date_and_time_cells_as_serials() {
    let xml = r#"<office:spreadsheet>
<table:table table:name="Sheet1">
<table:table-row>
<table:table-cell office:value-type="date" office:date-value="2026-11-01" calcext:value-type="date"><text:p>2026/11/01</text:p></table:table-cell>
<table:table-cell office:value-type="date" office:date-value="2026-11-01T18:00:00"><text:p>x</text:p></table:table-cell>
<table:table-cell office:value-type="time" office:time-value="PT12H30M00S"><text:p>12:30</text:p></table:table-cell>
<table:table-cell office:value-type="date" office:date-value="1900-01-01"/>
<table:table-cell office:value-type="date" office:date-value="1900-03-01"/>
<table:table-cell office:value-type="time" office:time-value="P1DT6H"/>
</table:table-row>
</table:table>
</office:spreadsheet>"#;
    let sheets = ods_parse(xml, 5_000_000).unwrap();
    let cells = &sheets[0].cells;
    assert_eq!(cells.get(&(1, 1)), Some(&SheetCell::Integer(46327)));
    assert_eq!(cells.get(&(1, 2)), Some(&SheetCell::Float(46327.75)));
    assert_eq!(cells.get(&(1, 3)), Some(&SheetCell::Float(12.5 / 24.0)));
    assert_eq!(cells.get(&(1, 4)), Some(&SheetCell::Integer(1)));
    assert_eq!(cells.get(&(1, 5)), Some(&SheetCell::Integer(61)));
    assert_eq!(cells.get(&(1, 6)), Some(&SheetCell::Float(1.25)));
    let formats = &sheets[0].cell_number_formats;
    assert_eq!(formats.get(&(1, 1)).map(String::as_str), Some("yyyy-mm-dd"));
    assert_eq!(
        formats.get(&(1, 2)).map(String::as_str),
        Some("yyyy-mm-dd hh:mm:ss")
    );
    assert_eq!(formats.get(&(1, 3)).map(String::as_str), Some("hh:mm:ss"));
    assert_eq!(formats.get(&(1, 6)).map(String::as_str), Some("[h]:mm:ss"));
}

#[test]
fn shared_strings_leave_out_phonetic_readings() {
    let xml = concat!(
        r#"<sst><si><t xml:space="preserve">得意先</t><rPh sb="0" eb="3"><t>トクイサキ</t></rPh><phoneticPr fontId="1"/></si>"#,
        r#"<si><r><t>豊田</t></r><r><t>車会社</t></r><rPh sb="0" eb="2"><t>トヨタ</t></rPh><rPh sb="2" eb="5"><t>クルマカイシャ</t></rPh></si>"#,
        r#"<si><t>plain</t></si></sst>"#
    );
    assert_eq!(
        xlsx_shared_strings(xml),
        vec![
            "得意先".to_string(),
            "豊田車会社".to_string(),
            "plain".to_string()
        ]
    );
}

#[test]
fn inline_strings_concatenate_runs_and_leave_out_phonetic_readings() {
    let xml = concat!(
        r#"<worksheet><sheetData><row r="1">"#,
        r#"<c r="A1" t="inlineStr"><is><t>得意先</t><rPh sb="0" eb="3"><t>トクイサキ</t></rPh></is></c>"#,
        r#"<c r="B1" t="inlineStr"><is><r><t>a</t></r><r><t>b</t></r></is></c>"#,
        r#"</row></sheetData></worksheet>"#
    );
    let cells = xlsx_sheet_cells(xml, &[], &[]).cells;
    assert_eq!(cells[&(1, 1)], SheetCell::Str("得意先".into()));
    assert_eq!(cells[&(1, 2)], SheetCell::Str("ab".into()));
}

#[test]
fn cells_and_rows_without_references_are_placed_by_position() {
    let shared: Vec<Text> = vec!["Name".into(), "Date".into()];
    let xml = concat!(
        r#"<worksheet><sheetData>"#,
        r#"<row><c t="s"><v>0</v></c><c t="s"><v>1</v></c></row>"#,
        r#"<row><c><v>46327</v></c><c t="str"><v>x</v></c></row>"#,
        r#"<row r="5"><c><v>5</v></c><c r="D5"><v>7</v></c><c><v>8</v></c></row>"#,
        r#"<row><c><v>6</v></c></row>"#,
        r#"</sheetData></worksheet>"#
    );
    let mut cells: Vec<_> = xlsx_sheet_cells(xml, &shared, &[])
        .cells
        .into_iter()
        .collect();
    cells.sort_by_key(|(pos, _)| *pos);
    assert_eq!(
        cells,
        vec![
            ((1, 1), SheetCell::Str("Name".into())),
            ((1, 2), SheetCell::Str("Date".into())),
            ((2, 1), SheetCell::Integer(46327)),
            ((2, 2), SheetCell::Str("x".into())),
            ((5, 1), SheetCell::Integer(5)),
            ((5, 4), SheetCell::Integer(7)),
            ((5, 5), SheetCell::Integer(8)),
            ((6, 1), SheetCell::Integer(6)),
        ]
    );
}

#[test]
fn ods_parse_reads_column_and_row_span_into_a_merged_range() {
    let xml = r#"<office:spreadsheet>
<table:table table:name="Sheet1">
<table:table-row>
<table:table-cell table:number-columns-spanned="3" office:value-type="float" office:value="1"/>
<table:covered-table-cell/>
<table:covered-table-cell/>
</table:table-row>
</table:table>
</office:spreadsheet>"#;
    let sheets = ods_parse(xml, 5_000_000).unwrap();
    assert_eq!(sheets[0].merged_ranges, vec![((1, 1), (1, 3))]);
}

#[test]
fn ods_parse_ordinary_cells_have_no_merged_ranges() {
    let xml = r#"<office:spreadsheet>
<table:table table:name="Sheet1">
<table:table-row>
<table:table-cell office:value-type="float" office:value="1"/>
</table:table-row>
</table:table>
</office:spreadsheet>"#;
    let sheets = ods_parse(xml, 5_000_000).unwrap();
    assert!(sheets[0].merged_ranges.is_empty());
}

#[test]
fn ods_parse_skips_column_position_past_a_repeated_empty_cell_run() {
    // LibreOffice represents a run of empty cells as ONE <table-cell
    // table:number-columns-repeated="N"/> rather than N elements — a
    // real value following that run must land at column 6, not 2.
    let xml = r#"<office:spreadsheet>
<table:table table:name="Sheet1">
<table:table-row>
<table:table-cell table:number-columns-repeated="5"/>
<table:table-cell office:value-type="float" office:value="42"/>
</table:table-row>
</table:table>
</office:spreadsheet>"#;
    let sheets = ods_parse(xml, 5_000_000).unwrap();
    assert!(!sheets[0].cells.contains_key(&(1, 2)));
    match sheets[0].cells.get(&(1, 6)) {
        Some(SheetCell::Integer(v)) => assert_eq!(*v, 42),
        other => panic!("expected Integer(42) at (1,6), got {:?}", other.is_some()),
    }
}

#[test]
fn ods_parse_fills_every_repeated_row_and_continues_after_them() {
    let xml = r#"<office:spreadsheet>
<table:table table:name="Sheet1">
<table:table-row table:number-rows-repeated="4">
<table:table-cell office:value-type="string"><text:p>skip</text:p></table:table-cell>
</table:table-row>
<table:table-row>
<table:table-cell office:value-type="float" office:value="7"/>
</table:table-row>
</table:table>
</office:spreadsheet>"#;
    let sheets = ods_parse(xml, 5_000_000).unwrap();
    // All four repeated rows hold the value, and the next row follows them.
    for row in 1..=4 {
        assert!(sheets[0].cells.contains_key(&(row, 1)), "row {row}");
    }
    match sheets[0].cells.get(&(5, 1)) {
        Some(SheetCell::Integer(v)) => assert_eq!(*v, 7),
        other => panic!("expected Integer(7) at (5,1), got {:?}", other.is_some()),
    }
}

#[test]
fn xml_unescape_decodes_numeric_character_references() {
    assert_eq!(xml_unescape("&#65;&#x42;&#X43;"), "ABC");
}

#[test]
fn xml_unescape_does_not_double_unescape_a_literal_escaped_entity() {
    // The text "&lt;" (a literal, already-escaped less-than sign)
    // written into an XML value must itself be escaped as "&amp;lt;".
    // Unescaping it once must yield "&lt;", not "<" — a chained
    // .replace("&amp;","&") then .replace("&lt;","<") would corrupt
    // this by unescaping twice.
    assert_eq!(xml_unescape("&amp;lt;"), "&lt;");
}

#[test]
fn xml_unescape_leaves_an_unterminated_ampersand_literal() {
    assert_eq!(xml_unescape("a & b"), "a & b");
    assert_eq!(
        xml_unescape("a &notarealentity forever"),
        "a &notarealentity forever"
    );
}

#[test]
fn xml_unescape_does_not_slice_through_multibyte_text() {
    for prefix_len in 0..=MAX_ENTITY_BODY_LEN {
        let input = format!("{}&amp;フフフ 商事", "x".repeat(prefix_len));
        let result = std::panic::catch_unwind(|| xml_unescape(&input));
        assert_eq!(
            result.unwrap(),
            format!("{}&フフフ 商事", "x".repeat(prefix_len))
        );
    }
}

// ── read() item 1: empty-string cell fix ────────────────────────────────

#[test]
fn xlsx_sheet_cells_records_a_zero_length_string_cell() {
    // <v></v> with zero characters between the tags — confirmed live this is exactly
    // what the oracle's own writer emits for an empty-string aoa cell (see
    // compat/differential/xlsx-read.test.mjs's dedicated case). Previously silently
    // absent (no Ev::Text event ever fires for an empty element).
    let xml = r#"<worksheet><sheetData>
<row r="1"><c r="A1" t="str"><v></v></c><c r="B1" t="str"><v>after</v></c></row>
</sheetData></worksheet>"#;
    let data = xlsx_sheet_cells(xml, &[], &[]);
    match data.cells.get(&(1, 1)) {
        Some(SheetCell::Str(s)) => assert_eq!(s, ""),
        other => panic!("expected Str(\"\") at A1, got {:?}", other.is_some()),
    }
    assert_eq!(data.cells.len(), 2);
}

#[test]
fn xlsx_sheet_cells_reads_a_t_e_cell_as_a_real_error_not_a_string() {
    // Real shape confirmed live from fixture5_chart_image_freeze_print.xlsm's D8 (see
    // ROADMAP.md Known gaps item 14): `t="e"` used to be treated identically to
    // `t="str"`, silently dropping the error type.
    let xml = r#"<worksheet><sheetData>
<row r="1"><c r="A1" t="e"><v>#VALUE!</v></c></row>
</sheetData></worksheet>"#;
    let data = xlsx_sheet_cells(xml, &[], &[]);
    match data.cells.get(&(1, 1)) {
        Some(SheetCell::Error(e)) => assert_eq!(e.as_str(), "#VALUE!"),
        other => panic!(
            "expected Error(\"#VALUE!\") at A1, got {:?}",
            other.is_some()
        ),
    }
}

#[test]
fn xlsx_sheet_cells_falls_back_to_a_plain_string_for_an_unrecognized_t_e_value() {
    // A newer dynamic-array error (#SPILL!) or malformed input -- reader.rs only
    // recognizes the 7 classic error strings (no fixture evidence of any other), so
    // this must not panic or silently invent a wrong error code.
    let xml = r#"<worksheet><sheetData>
<row r="1"><c r="A1" t="e"><v>#SPILL!</v></c></row>
</sheetData></worksheet>"#;
    let data = xlsx_sheet_cells(xml, &[], &[]);
    match data.cells.get(&(1, 1)) {
        Some(SheetCell::Str(s)) => assert_eq!(s, "#SPILL!"),
        other => panic!("expected Str(\"#SPILL!\") at A1, got {:?}", other.is_some()),
    }
}

#[test]
fn xlsx_sheet_cells_honors_xml_space_preserve_on_v() {
    // Real shape confirmed live from compat/corpus/workbooks/with_text.xlsx's own raw
    // sheet1.xml (cell A3) — see compat/differential/classify.mjs's now-removed
    // XML_SPACE_PRESERVE_DEFECT entry for the defect this fixes. B1 (no xml:space)
    // confirms v_preserve_space is read fresh per-<v> rather than sticky from A1: a
    // numeric <v> is still trimmed. A text formula's cached value (t="str") keeps its
    // spaces even without xml:space, as in Excel and SheetJS (issue #157).
    let xml = r#"<worksheet><sheetData>
<row r="1"><c r="A1" t="str"><v xml:space="preserve">  padded  </v></c><c r="B1"><v>  42  </v></c><c r="C1" t="str"><v>  not preserved  </v></c></row>
</sheetData></worksheet>"#;
    let data = xlsx_sheet_cells(xml, &[], &[]);
    match data.cells.get(&(1, 1)) {
        Some(SheetCell::Str(s)) => assert_eq!(s, "  padded  "),
        other => panic!(
            "expected Str(\"  padded  \") at A1, got {:?}",
            other.is_some()
        ),
    }
    assert_eq!(data.cells.get(&(1, 2)), Some(&SheetCell::Integer(42)));
    assert_eq!(
        data.cells.get(&(1, 3)),
        Some(&SheetCell::Str("  not preserved  ".into()))
    );
}

#[test]
fn xlsx_sheet_cells_xml_space_preserve_on_a_numeric_v_still_parses_when_untrimmed() {
    // Real Excel/SheetJS writers never emit this combination (xml:space="preserve" only
    // ever marks up literal string text) — this just confirms the fix doesn't newly
    // break a numeric cell that happens to carry the attribute without surrounding
    // whitespace, since Rust's f64::parse rejects leading/trailing whitespace.
    let xml = r#"<worksheet><sheetData>
<row r="1"><c r="A1"><v xml:space="preserve">42</v></c></row>
</sheetData></worksheet>"#;
    let data = xlsx_sheet_cells(xml, &[], &[]);
    match data.cells.get(&(1, 1)) {
        Some(SheetCell::Integer(n)) => assert_eq!(*n, 42),
        other => panic!("expected Integer(42) at A1, got {:?}", other.is_some()),
    }
}

#[test]
fn xlsx_sheet_cells_empty_v_on_a_numeric_cell_yields_no_cell() {
    // No t= attribute -> numeric parsing. "".parse::<f64>() fails, so (matching a
    // cell with no <v> content at all) no cell is inserted — the fix must not invent
    // a numeric value out of an empty string.
    let xml =
        r#"<worksheet><sheetData><row r="1"><c r="A1"><v></v></c></row></sheetData></worksheet>"#;
    let data = xlsx_sheet_cells(xml, &[], &[]);
    assert!(data.cells.is_empty());
}

// ── read() item 2: <dimension> parsing ──────────────────────────────────

#[test]
fn parse_dimension_ref_reads_a_colon_separated_range() {
    assert_eq!(parse_dimension_ref("A1:C3"), Some(((1, 1), (3, 3))));
    assert_eq!(parse_dimension_ref("A1:A1"), Some(((1, 1), (1, 1))));
}

#[test]
fn parse_dimension_ref_rejects_a_colon_less_single_cell_ref() {
    // Mirrors the oracle's own dimregex (/"(\w*:\w*)"/), which requires a literal
    // colon — a bare "A1" never matches on the oracle either, confirmed by reading
    // xlsx.js's parse_ws_xml_dim call site directly.
    assert_eq!(parse_dimension_ref("A1"), None);
}

#[test]
fn parse_dimension_ref_rejects_a_reversed_range() {
    assert_eq!(parse_dimension_ref("C3:A1"), None);
}

#[test]
fn xlsx_sheet_cells_reads_a_dimension_wider_than_the_populated_cells() {
    let xml = r#"<worksheet>
<dimension ref="A1:E10"/>
<sheetData>
<row r="1"><c r="A1" t="str"><v>a</v></c></row>
</sheetData>
</worksheet>"#;
    let data = xlsx_sheet_cells(xml, &[], &[]);
    assert_eq!(data.dimension, Some(((1, 1), (10, 5))));
}

#[test]
fn xlsx_sheet_cells_dimension_is_none_when_the_tag_is_absent() {
    let xml =
        r#"<worksheet><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData></worksheet>"#;
    let data = xlsx_sheet_cells(xml, &[], &[]);
    assert_eq!(data.dimension, None);
}

// ── read() item 4: formula (<f>) capture ────────────────────────────────

#[test]
fn xlsx_sheet_cells_captures_inline_formula_text() {
    let xml = r#"<worksheet><sheetData>
<row r="1"><c r="A1"><f>SUM(B1:B2)</f><v>3</v></c></row>
</sheetData></worksheet>"#;
    let data = xlsx_sheet_cells(xml, &[], &[]);
    assert_eq!(
        data.formulas.get(&(1, 1)).map(String::as_str),
        Some("SUM(B1:B2)")
    );
    match data.cells.get(&(1, 1)) {
        Some(SheetCell::Integer(v)) => assert_eq!(*v, 3),
        other => panic!("expected Integer(3) at A1, got {:?}", other.is_some()),
    }
}

#[test]
fn xlsx_sheet_cells_preserves_self_closed_empty_formula_cache() {
    let xml = r#"<worksheet><sheetData><row r="1"><c r="A1" t="str"><f>\"\"</f><v/></c></row></sheetData></worksheet>"#;
    let data = xlsx_sheet_cells(xml, &[], &[]);
    assert!(matches!(data.cells.get(&(1, 1)), Some(SheetCell::Str(text)) if text.is_empty()));
    assert!(data.formulas.contains_key(&(1, 1)));
}

#[test]
fn xlsx_sheet_cells_shared_formula_follower_with_no_inline_text_captures_nothing() {
    // <f t="shared" si="0"/> (self-closing, no formula text) — the master cell of a
    // shared-formula group carries the real text; a follower cell doesn't. reader.rs
    // doesn't resolve/shift shared-formula text, so this cell simply has no captured
    // formula (an honest gap, not a wrong value) — see BufferSheet::formulas's doc
    // comment.
    let xml = r#"<worksheet><sheetData>
<row r="1"><c r="A1"><f t="shared" ref="A1:A2" si="0">B1</f><v>1</v></c>
<c r="A2"><f t="shared" si="0"/><v>2</v></c></row>
</sheetData></worksheet>"#;
    let data = xlsx_sheet_cells(xml, &[], &[]);
    assert_eq!(data.formulas.get(&(1, 1)).map(String::as_str), Some("B1"));
    assert_eq!(data.formulas.get(&(1, 2)), None);
}

#[test]
fn xlsx_sheet_cells_formula_text_is_xml_unescaped() {
    let xml = r#"<worksheet><sheetData>
<row r="1"><c r="A1"><f>A1&amp;"x"</f><v>1</v></c></row>
</sheetData></worksheet>"#;
    let data = xlsx_sheet_cells(xml, &[], &[]);
    assert_eq!(
        data.formulas.get(&(1, 1)).map(String::as_str),
        Some(r#"A1&"x""#)
    );
}

// ── read() item 6: styles.xml (numFmts/cellXfs), date1904 ──────────────

#[test]
fn xlsx_styles_reads_custom_number_formats_and_cell_xfs_in_order() {
    let xml = r#"<styleSheet>
<numFmts count="1"><numFmt numFmtId="164" formatCode="0.00&quot;kg&quot;"/></numFmts>
<cellXfs count="3">
<xf numFmtId="0"/>
<xf numFmtId="2"/>
<xf numFmtId="164"/>
</cellXfs>
</styleSheet>"#;
    let styles = xlsx_styles(xml);
    assert_eq!(
        styles.number_formats.get(&164).map(String::as_str),
        Some(r#"0.00"kg""#)
    );
    assert_eq!(styles.cell_xfs, vec![Some(0), Some(2), Some(164)]);
}

#[test]
fn xlsx_styles_projects_cell_xf_visual_properties() {
    let xml = r#"<styleSheet>
<fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><color rgb="FF112233"/></font></fonts>
<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FFFFEEAA"/></patternFill></fill></fills>
<borders count="2"><border/><border><left style="thin"><color rgb="FF010203"/></left><right style="medium"/><top style="dashed"/><bottom style="thick"/></border></borders>
<cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/><xf numFmtId="0" fontId="1" fillId="1" borderId="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf></cellXfs>
</styleSheet>"#;
    let styles = xlsx_styles(xml);
    assert_eq!(
        styles.cell_styles[1],
        CellStyleDef {
            bold: true,
            italic: false,
            underline: false,
            font_color: Some("FF112233".to_string()),
            fill_color: Some("FFFFEEAA".to_string()),
            border_bottom: Some("thick".to_string()),
            border_bottom_color: None,
            border_left: Some("thin".to_string()),
            border_left_color: Some("FF010203".to_string()),
            border_right: Some("medium".to_string()),
            border_right_color: None,
            border_top: Some("dashed".to_string()),
            border_top_color: None,
            horizontal: Some("center".to_string()),
            vertical: Some("center".to_string()),
            wrap_text: Some(true),
        }
    );
}

#[test]
fn xlsx_styles_an_xf_with_no_numfmtid_attribute_resolves_to_none() {
    let xml = r#"<styleSheet><cellXfs count="1"><xf fontId="0"/></cellXfs></styleSheet>"#;
    let styles = xlsx_styles(xml);
    assert_eq!(styles.cell_xfs, vec![None]);
}

#[test]
fn xlsx_styles_ignores_xf_entries_outside_cell_xfs() {
    // <cellStyleXfs>'s <xf> entries must NOT leak into cell_xfs — only <cellXfs>'s
    // children are the ones a cell's s="N" attribute indexes into (matching the
    // oracle's own styles.CellXf, built from <cellXfs> alone).
    let xml = r#"<styleSheet>
<cellStyleXfs count="1"><xf numFmtId="9"/></cellStyleXfs>
<cellXfs count="1"><xf numFmtId="14"/></cellXfs>
</styleSheet>"#;
    let styles = xlsx_styles(xml);
    assert_eq!(styles.cell_xfs, vec![Some(14)]);
}

#[test]
fn xlsx_styles_handles_an_empty_self_closing_cell_xfs() {
    let xml = r#"<styleSheet><cellXfs count="0"/></styleSheet>"#;
    let styles = xlsx_styles(xml);
    assert!(styles.cell_xfs.is_empty());
}

#[test]
fn xlsx_styles_reads_differential_formats() {
    let xml = r#"<styleSheet><dxfs count="1"><dxf><font><b/><color rgb="FF9C0006"/></font><fill><patternFill patternType="solid"><fgColor rgb="FFFFF2CC"/></patternFill></fill></dxf></dxfs><cellXfs/></styleSheet>"#;
    let styles = xlsx_styles(xml);
    assert_eq!(styles.dxf_styles.len(), 1);
    assert!(styles.dxf_styles[0].bold);
    assert_eq!(styles.dxf_styles[0].font_color.as_deref(), Some("FF9C0006"));
    assert_eq!(styles.dxf_styles[0].fill_color.as_deref(), Some("FFFFF2CC"));
}

// ── GitHub #4: resolve_number_format ────────────────────────────────────

#[test]
fn resolve_number_format_finds_a_builtin_date_format() {
    assert_eq!(
        resolve_number_format(14, &HashMap::new()).as_deref(),
        Some("m/d/yyyy")
    );
}

#[test]
fn resolve_number_format_general_is_none() {
    assert_eq!(resolve_number_format(0, &HashMap::new()), None);
}

#[test]
fn resolve_number_format_an_unknown_id_with_no_custom_definition_is_none() {
    assert_eq!(resolve_number_format(9999, &HashMap::new()), None);
}

#[test]
fn resolve_number_format_prefers_a_custom_definition_over_the_builtin_table() {
    let mut custom = HashMap::new();
    custom.insert(14, "yyyy-mm-dd".to_string());
    assert_eq!(
        resolve_number_format(14, &custom).as_deref(),
        Some("yyyy-mm-dd")
    );
}

#[test]
fn resolve_number_format_finds_a_custom_format_above_id_163() {
    let mut custom = HashMap::new();
    custom.insert(164, "0.00\"kg\"".to_string());
    assert_eq!(
        resolve_number_format(164, &custom).as_deref(),
        Some("0.00\"kg\"")
    );
}

#[test]
fn xlsx_sheet_cells_resolves_a_cells_s_attribute_through_cell_xfs() {
    let cell_xfs = vec![Some(0u32), Some(14u32)];
    let xml = r#"<worksheet><sheetData>
<row r="1"><c r="A1" s="1"><v>45444</v></c><c r="B1" s="0"><v>1</v></c><c r="C1"><v>2</v></c></row>
</sheetData></worksheet>"#;
    let data = xlsx_sheet_cells(xml, &[], &cell_xfs);
    assert_eq!(data.style_ids.get(&(1, 1)), Some(&14));
    // s="0" (General) and no s= at all both resolve to "no entry" (0 == absent).
    assert_eq!(data.style_ids.get(&(1, 2)), None);
    assert_eq!(data.style_ids.get(&(1, 3)), None);
}

#[test]
fn xlsx_sheet_cells_an_out_of_range_s_index_resolves_to_no_style() {
    let cell_xfs = vec![Some(14u32)];
    let xml = r#"<worksheet><sheetData><row r="1"><c r="A1" s="99"><v>1</v></c></row></sheetData></worksheet>"#;
    let data = xlsx_sheet_cells(xml, &[], &cell_xfs);
    assert_eq!(data.style_ids.get(&(1, 1)), None);
}

#[test]
fn xlsx_workbook_date1904_defaults_to_false_when_absent() {
    let xml = r#"<workbook><sheets></sheets></workbook>"#;
    assert!(!xlsx_workbook_date1904(xml));
}

#[test]
fn xlsx_workbook_date1904_reads_the_declared_flag() {
    let xml = r#"<workbook><workbookPr date1904="1"/><sheets></sheets></workbook>"#;
    assert!(xlsx_workbook_date1904(xml));
    // The oracle's own writer/reader accepts "true" too (xsd:boolean), not just "1".
    let xml2 = r#"<workbook><workbookPr date1904="true"/></workbook>"#;
    assert!(xlsx_workbook_date1904(xml2));
    let xml3 = r#"<workbook><workbookPr date1904="0"/></workbook>"#;
    assert!(!xlsx_workbook_date1904(xml3));
}
