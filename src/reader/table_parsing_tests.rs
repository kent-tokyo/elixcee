use super::*;

const REAL_TABLE_XML: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1"
  name="Table1" displayName="Table1" ref="A1:C4" totalsRowShown="0">
  <autoFilter ref="A1:C4"/>
  <tableColumns count="3">
    <tableColumn id="1" name="Name"/>
    <tableColumn id="2" name="Qty"/>
    <tableColumn id="3" name="Status"/>
  </tableColumns>
  <tableStyleInfo name="TableStyleMedium2" showFirstColumn="0" showLastColumn="0"
    showRowStripes="1" showColumnStripes="0"/>
</table>"#;

// Mirrors a real fixture's shape more closely than REAL_TABLE_XML: the Microsoft
// xr:uid/xr3:uid extension GUIDs every real `<table>`/`<tableColumn>` carries
// (0.16.0-A2's whole reason for a surgical patch instead of reserialize-from-struct).
const TABLE_XML_WITH_GUIDS: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1"
  xr:uid="{00000000-0001-0000-0000-000000000001}" name="Table1" displayName="Table1"
  ref="A1:C4" totalsRowShown="0">
  <autoFilter ref="A1:C4"/>
  <tableColumns count="3">
    <tableColumn id="1" xr3:uid="{00000000-0001-0000-0000-000000000002}" name="Name"/>
    <tableColumn id="2" xr3:uid="{00000000-0001-0000-0000-000000000003}" name="Qty"/>
    <tableColumn id="3" xr3:uid="{00000000-0001-0000-0000-000000000004}" name="Status"/>
  </tableColumns>
  <tableStyleInfo name="TableStyleMedium2" showFirstColumn="0" showLastColumn="0"
    showRowStripes="1" showColumnStripes="0"/>
</table>"#;

#[test]
fn apply_table_edits_rename_preserves_id_and_guid_untouched() {
    let out = apply_table_edits(
        TABLE_XML_WITH_GUIDS,
        &[TableEditOp::SetDisplayName("Renamed".to_string())],
    );
    assert!(out.contains(r#"displayName="Renamed""#));
    assert!(out.contains(r#"id="1""#));
    assert!(out.contains(r#"xr:uid="{00000000-0001-0000-0000-000000000001}""#));
    // Untouched columns keep their own xr3:uid GUIDs verbatim.
    assert!(out.contains(r#"xr3:uid="{00000000-0001-0000-0000-000000000002}""#));
    assert!(out.contains(r#"xr3:uid="{00000000-0001-0000-0000-000000000003}""#));
    assert!(out.contains(r#"xr3:uid="{00000000-0001-0000-0000-000000000004}""#));
}

#[test]
fn apply_table_edits_resize_updates_only_ref() {
    let out = apply_table_edits(REAL_TABLE_XML, &[TableEditOp::Resize(((1, 1), (5, 3)))]);
    let t = parse_table_xml(&out).unwrap();
    assert_eq!(t.ref_range, ((1, 1), (5, 3)));
    // The nested autoFilter's own ref is a SEPARATE op -- resizing the table alone
    // must not accidentally touch it.
    assert_eq!(t.auto_filter_ref, Some(((1, 1), (4, 3))));
}

#[test]
fn apply_table_edits_resize_auto_filter_updates_only_the_nested_ref() {
    let out = apply_table_edits(
        REAL_TABLE_XML,
        &[TableEditOp::ResizeAutoFilter(((1, 1), (5, 3)))],
    );
    let t = parse_table_xml(&out).unwrap();
    assert_eq!(t.ref_range, ((1, 1), (4, 3)));
    assert_eq!(t.auto_filter_ref, Some(((1, 1), (5, 3))));
}

#[test]
fn apply_table_edits_set_filter_column_adds_a_fresh_filter_column() {
    let out = apply_table_edits(
        REAL_TABLE_XML,
        &[TableEditOp::SetFilterColumn(
            1,
            FilterCriteria::Values(vec!["Yes".to_string()]),
        )],
    );
    assert!(out.contains(r#"colId="1""#));
    assert!(out.contains(r#"<filter val="Yes"/>"#));
    // The table's own ref/other siblings are untouched.
    assert!(out.contains(r#"ref="A1:C4""#));
}

#[test]
fn apply_table_edits_set_filter_column_replaces_an_existing_entry_for_the_same_col_offset() {
    let with_one = apply_table_edits(
        REAL_TABLE_XML,
        &[TableEditOp::SetFilterColumn(1, FilterCriteria::Blank)],
    );
    let out = apply_table_edits(
        &with_one,
        &[TableEditOp::SetFilterColumn(
            1,
            FilterCriteria::Values(vec!["A".to_string()]),
        )],
    );
    assert_eq!(out.matches("filterColumn").count(), 2); // one open + one close tag
    assert!(!out.contains("blank"));
    assert!(out.contains(r#"<filter val="A"/>"#));
}

#[test]
fn apply_table_edits_set_filter_column_preserves_an_unrelated_columns_raw_bytes() {
    let with_two = apply_table_edits(
        REAL_TABLE_XML,
        &[
            TableEditOp::SetFilterColumn(0, FilterCriteria::Blank),
            TableEditOp::SetFilterColumn(1, FilterCriteria::Values(vec!["A".to_string()])),
        ],
    );
    let out = apply_table_edits(
        &with_two,
        &[TableEditOp::SetFilterColumn(
            1,
            FilterCriteria::Values(vec!["B".to_string()]),
        )],
    );
    // Column 0's own criteria (untouched by the second call) survives verbatim.
    assert!(out.contains(r#"colId="0""#));
    assert!(out.contains(r#"<filters blank="1"/>"#));
    assert!(out.contains(r#"<filter val="B"/>"#));
    assert!(!out.contains(r#"<filter val="A"/>"#));
}

#[test]
fn apply_table_edits_clear_filter_column_removes_only_the_targeted_entry() {
    let with_two = apply_table_edits(
        REAL_TABLE_XML,
        &[
            TableEditOp::SetFilterColumn(0, FilterCriteria::Blank),
            TableEditOp::SetFilterColumn(1, FilterCriteria::Values(vec!["A".to_string()])),
        ],
    );
    let out = apply_table_edits(&with_two, &[TableEditOp::ClearFilterColumn(0)]);
    assert!(!out.contains(r#"colId="0""#));
    assert!(out.contains(r#"colId="1""#));
    let t = parse_table_xml(&out).unwrap();
    assert_eq!(t.autofilter_columns.len(), 1);
    assert_eq!(t.autofilter_columns[0].col_offset, 1);
}

#[test]
fn apply_table_edits_clear_filter_column_leaves_a_bare_self_closing_autofilter_when_empty() {
    let with_one = apply_table_edits(
        REAL_TABLE_XML,
        &[TableEditOp::SetFilterColumn(0, FilterCriteria::Blank)],
    );
    let out = apply_table_edits(&with_one, &[TableEditOp::ClearFilterColumn(0)]);
    assert!(out.contains(r#"<autoFilter ref="A1:C4"/>"#));
    let t = parse_table_xml(&out).unwrap();
    assert!(t.autofilter_columns.is_empty());
}

#[test]
fn parse_table_xml_reads_a_real_nested_filter_column() {
    let xml = r#"<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
          id="1" name="Table1" displayName="Table1" ref="A1:C4">
          <autoFilter ref="A1:C4">
            <filterColumn colId="0"><filters><filter val="X"/></filters></filterColumn>
          </autoFilter>
          <tableColumns count="3">
            <tableColumn id="1" name="Name"/><tableColumn id="2" name="Qty"/>
            <tableColumn id="3" name="Status"/>
          </tableColumns>
        </table>"#;
    let t = parse_table_xml(xml).unwrap();
    assert_eq!(t.autofilter_columns.len(), 1);
    assert_eq!(t.autofilter_columns[0].col_offset, 0);
    assert_eq!(
        t.autofilter_columns[0].criteria,
        FilterCriteria::Values(vec!["X".to_string()])
    );
}

#[test]
fn apply_table_edits_set_style_replaces_the_whole_element() {
    let out = apply_table_edits(
        REAL_TABLE_XML,
        &[TableEditOp::SetStyle(Some("TableStyleLight1".to_string()))],
    );
    let t = parse_table_xml(&out).unwrap();
    assert_eq!(t.style_name.as_deref(), Some("TableStyleLight1"));
}

#[test]
fn apply_table_edits_set_totals_row_shown() {
    let out = apply_table_edits(REAL_TABLE_XML, &[TableEditOp::SetTotalsRowShown(true)]);
    let t = parse_table_xml(&out).unwrap();
    assert!(t.totals_row_shown);
}

#[test]
fn apply_table_edits_add_column_assigns_a_fresh_id_and_preserves_existing_guids() {
    let out = apply_table_edits(
        TABLE_XML_WITH_GUIDS,
        &[TableEditOp::AddColumn("Total".to_string())],
    );
    let t = parse_table_xml(&out).unwrap();
    assert_eq!(t.columns.len(), 4);
    assert_eq!(t.columns[3].name, "Total");
    assert_eq!(t.columns[3].id.as_deref(), Some("4")); // max existing id (3) + 1
    assert!(out.contains(r#"xr3:uid="{00000000-0001-0000-0000-000000000002}""#));
    assert!(out.contains(r#"count="4""#));
}

#[test]
fn apply_table_edits_remove_column_drops_only_the_named_one() {
    let out = apply_table_edits(
        TABLE_XML_WITH_GUIDS,
        &[TableEditOp::RemoveColumn("Qty".to_string())],
    );
    let t = parse_table_xml(&out).unwrap();
    assert_eq!(t.columns.len(), 2);
    assert_eq!(t.columns[0].name, "Name");
    assert_eq!(t.columns[1].name, "Status");
    // The surviving columns' own GUIDs are untouched -- Qty's own span is gone,
    // Name's and Status's are byte-identical, not renumbered.
    assert!(out.contains(r#"xr3:uid="{00000000-0001-0000-0000-000000000002}""#));
    assert!(out.contains(r#"xr3:uid="{00000000-0001-0000-0000-000000000004}""#));
    assert!(!out.contains(r#"xr3:uid="{00000000-0001-0000-0000-000000000003}""#));
    assert!(out.contains(r#"count="2""#));
}

#[test]
fn parse_table_xml_extracts_every_field_from_a_real_shape() {
    let t = parse_table_xml(REAL_TABLE_XML).unwrap();
    assert_eq!(t.name, "Table1");
    assert_eq!(t.display_name, "Table1");
    assert_eq!(t.ref_range, ((1, 1), (4, 3)));
    assert_eq!(t.header_row_count, 1); // absent -> spec default
    assert_eq!(t.totals_row_count, 0);
    assert!(!t.totals_row_shown); // explicit totalsRowShown="0"
    assert_eq!(t.style_name.as_deref(), Some("TableStyleMedium2"));
    assert_eq!(t.auto_filter_ref, Some(((1, 1), (4, 3))));
    assert_eq!(t.columns.len(), 3);
    assert_eq!(t.columns[0].name, "Name");
    assert_eq!(t.columns[1].name, "Qty");
    assert_eq!(t.columns[2].name, "Status");
    assert!(
        t.columns
            .iter()
            .all(|c| c.calculated_column_formula.is_none())
    );
}

#[test]
fn parse_table_xml_defaults_totals_row_shown_to_true_when_absent() {
    let xml = r#"<table name="T" displayName="T" ref="A1:B2">
          <tableColumns count="1"><tableColumn id="1" name="X"/></tableColumns>
        </table>"#;
    let t = parse_table_xml(xml).unwrap();
    assert!(t.totals_row_shown);
    assert!(t.auto_filter_ref.is_none());
    assert!(t.style_name.is_none());
}

#[test]
fn parse_table_xml_captures_a_calculated_column_formula_as_raw_text() {
    let xml = r#"<table name="T" displayName="T" ref="A1:B2">
          <tableColumns count="1">
            <tableColumn id="1" name="Total">
              <calculatedColumnFormula>[@Qty]*[@Price]</calculatedColumnFormula>
            </tableColumn>
          </tableColumns>
        </table>"#;
    let t = parse_table_xml(xml).unwrap();
    assert_eq!(
        t.columns[0].calculated_column_formula.as_deref(),
        Some("[@Qty]*[@Price]")
    );
}

#[test]
fn parse_table_xml_returns_none_when_ref_is_missing_or_unparseable() {
    assert!(parse_table_xml(r#"<table name="T" displayName="T"/>"#).is_none());
    assert!(parse_table_xml(r#"<table name="T" displayName="T" ref="A1"/>"#).is_none());
}

#[test]
fn xlsx_table_part_rids_extracts_every_id_in_document_order() {
    let sheet_xml = r#"<worksheet><tableParts count="2">
          <tablePart r:id="rId3"/><tablePart r:id="rId7"/>
        </tableParts></worksheet>"#;
    assert_eq!(xlsx_table_part_rids(sheet_xml), vec!["rId3", "rId7"]);
}

#[test]
fn xlsx_table_part_rids_is_empty_without_a_tableparts_element() {
    assert!(xlsx_table_part_rids("<worksheet></worksheet>").is_empty());
}

#[test]
fn relationship_ids_extracts_every_id_ignoring_type_and_target() {
    let xml = concat!(
        r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">"#,
        r#"<Relationship Id="rId1" Type="a" Target="b"/>"#,
        r#"<Relationship Id="rId2" Type="c" Target="d"/>"#,
        r#"</Relationships>"#,
    );
    assert_eq!(relationship_ids(xml), vec!["rId1", "rId2"]);
}

#[test]
fn relationship_ids_is_empty_for_a_relationships_document_with_no_entries() {
    let xml =
        r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>"#;
    assert!(relationship_ids(xml).is_empty());
}

#[test]
fn insert_before_close_inserts_a_relationship_into_an_existing_rels_document() {
    let xml = concat!(
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n",
        r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">"#,
        r#"<Relationship Id="rId1" Type="a" Target="b"/>"#,
        r#"</Relationships>"#,
    );
    let out = insert_before_close(xml, r#"<Relationship Id="rId2" Type="c" Target="d"/>"#);
    assert_eq!(relationship_ids(&out), vec!["rId1", "rId2"]);
    // The existing relationship's own bytes survive untouched.
    assert!(out.contains(r#"<Relationship Id="rId1" Type="a" Target="b"/>"#));
}

fn sample_table_def(ref_range: MergeRect) -> TableDef {
    TableDef {
        name: "Table1".to_string(),
        display_name: "Table1".to_string(),
        ref_range,
        header_row_count: 1,
        totals_row_count: 0,
        totals_row_shown: false,
        columns: vec![
            TableColumn {
                id: None,
                name: "Name".to_string(),
                totals_row_function: None,
                totals_row_label: None,
                calculated_column_formula: None,
            },
            TableColumn {
                id: None,
                name: "Qty".to_string(),
                totals_row_function: None,
                totals_row_label: None,
                calculated_column_formula: None,
            },
        ],
        style_name: None,
        auto_filter_ref: Some(ref_range),
        autofilter_columns: Vec::new(),
        source_part: String::new(),
        pending_edits: Vec::new(),
    }
}

#[test]
fn render_table_xml_produces_output_that_parse_table_xml_reads_back_correctly() {
    let table = sample_table_def(((1, 1), (3, 2)));
    let xml = render_table_xml(&table, 7);
    let parsed = parse_table_xml(&xml).expect("must parse back");
    assert_eq!(parsed.name, "Table1");
    assert_eq!(parsed.display_name, "Table1");
    assert_eq!(parsed.ref_range, ((1, 1), (3, 2)));
    assert_eq!(parsed.header_row_count, 1);
    assert!(!parsed.totals_row_shown);
    assert_eq!(
        parsed
            .columns
            .iter()
            .map(|c| c.name.as_str())
            .collect::<Vec<_>>(),
        vec!["Name", "Qty"]
    );
    assert_eq!(parsed.auto_filter_ref, Some(((1, 1), (3, 2))));
    assert!(parsed.style_name.is_none());
}

#[test]
fn render_table_xml_includes_a_style_when_one_is_set() {
    let mut table = sample_table_def(((1, 1), (1, 1)));
    table.style_name = Some("TableStyleMedium2".to_string());
    let xml = render_table_xml(&table, 1);
    assert!(xml.contains(r#"<tableStyleInfo name="TableStyleMedium2""#));
    let parsed = parse_table_xml(&xml).expect("must parse back");
    assert_eq!(parsed.style_name.as_deref(), Some("TableStyleMedium2"));
}

#[test]
fn render_table_xml_embeds_filter_criteria_already_set_before_the_first_save() {
    // Regression: a table created via create_table can already have set_table_*_filter
    // called on it before ANY save -- render_table_xml (the from-scratch write path,
    // distinct from apply_table_edits' patch-existing-bytes path) must embed
    // `autofilter_columns` too, or the criteria silently never reaches disk.
    let mut table = sample_table_def(((1, 1), (1, 1)));
    table.autofilter_columns = vec![FilterColumn {
        col_offset: 0,
        hidden_button: false,
        show_button: true,
        criteria: FilterCriteria::Blank,
        raw_span: None,
        dirty: false,
    }];
    let xml = render_table_xml(&table, 1);
    assert!(xml.contains(r#"colId="0""#));
    assert!(xml.contains(r#"<filters blank="1"/>"#));
    let parsed = parse_table_xml(&xml).expect("must parse back");
    assert_eq!(parsed.autofilter_columns.len(), 1);
    assert_eq!(parsed.autofilter_columns[0].criteria, FilterCriteria::Blank);
}

#[test]
fn render_table_xml_omits_xr_uid_extension_guids() {
    // Confirmed safe against a real openpyxl-authored table (0.16.0-A3 design doc's
    // A3 Addendum) -- real Excel-authored tables always carry xr:uid/xr3:uid, but
    // they're Excel's own added-on-first-touch metadata, not required for a valid,
    // openable file.
    let xml = render_table_xml(&sample_table_def(((1, 1), (1, 1))), 1);
    assert!(!xml.contains("xr:uid"));
    assert!(!xml.contains("xr3:uid"));
}
