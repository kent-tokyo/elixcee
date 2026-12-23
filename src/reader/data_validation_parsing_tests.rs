use super::*;

const REAL_LIST_DV: &str = r#"<dataValidations count="1"><dataValidation type="list" allowBlank="1" showInputMessage="1" showErrorMessage="1" sqref="E1" xr:uid="{BF4C2CDE-5B18-5247-880B-6E29EFBEE104}"><formula1>"Yes,No,Maybe"</formula1></dataValidation></dataValidations>"#;

#[test]
fn xlsx_data_validations_extracts_every_field_from_a_real_shape() {
    let sheet_xml = format!("<worksheet>{REAL_LIST_DV}</worksheet>");
    let rules = xlsx_data_validations(&sheet_xml);
    assert_eq!(rules.len(), 1);
    let r = &rules[0];
    assert_eq!(r.validation_type, "list");
    assert_eq!(r.operator, None);
    assert_eq!(r.formula1.as_deref(), Some(r#""Yes,No,Maybe""#));
    assert_eq!(r.formula2, None);
    assert!(r.allow_blank);
    assert!(r.show_input_message);
    assert!(r.show_error_message);
    assert_eq!(r.sqref, vec![((1, 5), (1, 5))]);
    assert!(!r.dirty);
    assert!(r.raw_span.contains("xr:uid"));
}

#[test]
fn xlsx_data_validations_is_empty_without_a_datavalidations_element() {
    assert!(xlsx_data_validations("<worksheet></worksheet>").is_empty());
}

#[test]
fn xlsx_data_validations_reads_an_operator_and_two_formulas() {
    let sheet_xml = r#"<worksheet><dataValidations count="1"><dataValidation type="whole" operator="between" allowBlank="0" sqref="A1:A5"><formula1>1</formula1><formula2>10</formula2></dataValidation></dataValidations></worksheet>"#;
    let rules = xlsx_data_validations(sheet_xml);
    assert_eq!(rules.len(), 1);
    assert_eq!(rules[0].operator.as_deref(), Some("between"));
    assert_eq!(rules[0].formula1.as_deref(), Some("1"));
    assert_eq!(rules[0].formula2.as_deref(), Some("10"));
    assert!(!rules[0].allow_blank);
    assert_eq!(rules[0].sqref, vec![((1, 1), (5, 1))]);
}

#[test]
fn xlsx_data_validations_reads_multiple_records_in_document_order() {
    let sheet_xml = r#"<worksheet><dataValidations count="2"><dataValidation type="list" sqref="A1"><formula1>"X,Y"</formula1></dataValidation><dataValidation type="custom" sqref="B1"><formula1>ISNUMBER(B1)</formula1></dataValidation></dataValidations></worksheet>"#;
    let rules = xlsx_data_validations(sheet_xml);
    assert_eq!(rules.len(), 2);
    assert_eq!(rules[0].validation_type, "list");
    assert_eq!(rules[1].validation_type, "custom");
}

#[test]
fn xlsx_conditional_format_ranges_preserves_block_and_multi_area_membership() {
    let xml = r#"<worksheet><conditionalFormatting sqref="A1:A3 C5"><cfRule type="expression"><formula>A1&gt;0</formula></cfRule></conditionalFormatting><conditionalFormatting sqref="D2:D4"><cfRule type="cellIs"/></conditionalFormatting></worksheet>"#;
    assert_eq!(
        xlsx_conditional_format_ranges(xml),
        vec![
            vec![((1, 1), (3, 1)), ((5, 3), (5, 3))],
            vec![((2, 4), (4, 4))],
        ]
    );
}

#[test]
fn xlsx_conditional_formats_reads_cell_is_rule_conditions() {
    let xml = r#"<worksheet><conditionalFormatting sqref="A1:A3"><cfRule type="cellIs" priority="1" stopIfTrue="1" operator="greaterThan"><formula>10</formula></cfRule></conditionalFormatting></worksheet>"#;
    let rules = xlsx_conditional_formats(xml);
    assert_eq!(rules.len(), 1);
    assert_eq!(rules[0].rule_type, "cellIs");
    assert_eq!(rules[0].operator.as_deref(), Some("greaterThan"));
    assert_eq!(rules[0].formula1, "10");
    assert_eq!(rules[0].formula2, None);
    assert_eq!(rules[0].priority, Some(1));
    assert!(rules[0].stop_if_true);
    assert_eq!(rules[0].sqref, vec![((1, 1), (3, 1))]);
}

#[test]
fn xlsx_freeze_pane_reads_row_column_splits() {
    let xml = r#"<worksheet><sheetViews><sheetView workbookViewId="0"><pane xSplit="1" ySplit="2" topLeftCell="B3" state="frozen"/></sheetView></sheetViews></worksheet>"#;
    assert_eq!(xlsx_freeze_pane(xml), Some(FreezePane { rows: 2, cols: 1 }));
    assert_eq!(
        xlsx_freeze_pane(r#"<worksheet><pane xSplit="1" state="split"/></worksheet>"#),
        None
    );
}

#[test]
fn xlsx_conditional_formats_reads_two_formulas_and_skips_unsupported_shape() {
    let xml = r#"<worksheet><conditionalFormatting sqref="B1:B3"><cfRule type="cellIs" operator="between"><formula>1</formula><formula>10</formula></cfRule></conditionalFormatting><conditionalFormatting sqref="C1"><cfRule type="colorScale"/></conditionalFormatting></worksheet>"#;
    let rules = xlsx_conditional_formats(xml);
    assert_eq!(rules.len(), 1);
    assert_eq!(rules[0].formula1, "1");
    assert_eq!(rules[0].formula2.as_deref(), Some("10"));
}

#[test]
fn xlsx_dxf_style_reads_common_font_and_solid_fill() {
    let xml = r#"<dxf><font><b/><color rgb="FF9C0006"/></font><fill><patternFill patternType="solid"><fgColor rgb="FFFFF2CC"/></patternFill></fill></dxf>"#;
    assert_eq!(
        xlsx_dxf_style(xml),
        ConditionalFormatStyle {
            bold: true,
            italic: false,
            underline: false,
            font_color: Some("FF9C0006".to_string()),
            fill_color: Some("FFFFF2CC".to_string()),
        }
    );
}

#[test]
fn xlsx_dxf_style_accepts_excel_background_fill_color() {
    let xml = r#"<dxf><fill><patternFill><bgColor rgb="FFFFC7CE"/></patternFill></fill></dxf>"#;
    assert_eq!(xlsx_dxf_style(xml).fill_color.as_deref(), Some("FFFFC7CE"));
}

#[test]
fn xlsx_comment_cells_reads_and_deduplicates_legacy_comment_anchors() {
    let xml = r#"<comments><authors><author>A</author></authors><commentList><comment ref="C3" authorId="0"><text><t>note</t></text></comment><comment ref="A1" authorId="0"/><comment ref="C3" authorId="0"/></commentList></comments>"#;
    assert_eq!(xlsx_comment_cells(xml), vec![(1, 1), (3, 3)]);
}

#[test]
fn xlsx_comment_notes_reads_author_and_rich_text_runs() {
    let xml = r#"<comments><authors><author>Alice</author><author>Bob</author></authors><commentList><comment ref="C3" authorId="1"><text><r><t>hello </t></r><r><t>world</t></r></text></comment></commentList></comments>"#;
    assert_eq!(
        xlsx_comment_notes(xml),
        vec![CommentNote {
            cell: (3, 3),
            author: "Bob".to_string(),
            text: "hello world".to_string()
        }]
    );
}

#[test]
fn xlsx_comment_notes_decode_excel_escapes() {
    let xml = r#"<comments><authors><author>A</author></authors><commentList><comment ref="A1" authorId="0"><text><t>a_x0001_b&#13;c_x005F_x0041_</t></text></comment></commentList></comments>"#;
    assert_eq!(xlsx_comment_notes(xml)[0].text, "a\u{1}b\rc_x0041_");
}

#[test]
fn real_fixture_threads_conditional_format_and_comment_membership_into_sheet_model() {
    let path = format!(
        "{}/compat/oracle-excel-com/fixtures/pristine/fixture4_hyperlink_comment_name.xlsm",
        env!("CARGO_MANIFEST_DIR")
    );
    let sheets = read_workbook(&path).expect("real fixture must load");
    assert_eq!(sheets.len(), 1);
    assert_eq!(
        sheets[0].conditional_format_ranges,
        vec![vec![((1, 2), (5, 2))]]
    );
    assert_eq!(sheets[0].comment_cells, vec![(4, 3)]);
}

#[test]
fn xlsx_autofilter_is_none_without_an_autofilter_element() {
    assert!(xlsx_autofilter("<worksheet></worksheet>").is_none());
}

#[test]
fn xlsx_autofilter_parses_a_bare_ref_with_no_columns() {
    let af = xlsx_autofilter(r#"<worksheet><autoFilter ref="A1:C21"/></worksheet>"#).unwrap();
    assert_eq!(af.ref_range, ((1, 1), (21, 3)));
    assert!(af.columns.is_empty());
}

#[test]
fn xlsx_autofilter_parses_a_values_filter_column() {
    let xml = r#"<worksheet><autoFilter ref="A1:E21"><filterColumn colId="0" hiddenButton="0" showButton="1"><filters><filter val="Item1"/><filter val="Item2"/></filters></filterColumn></autoFilter></worksheet>"#;
    let af = xlsx_autofilter(xml).unwrap();
    assert_eq!(af.columns.len(), 1);
    let col = &af.columns[0];
    assert_eq!(col.col_offset, 0);
    assert!(!col.hidden_button);
    assert!(col.show_button);
    assert_eq!(
        col.criteria,
        FilterCriteria::Values(vec!["Item1".to_string(), "Item2".to_string()])
    );
}

#[test]
fn xlsx_autofilter_parses_a_one_condition_custom_filter() {
    let xml = r#"<worksheet><autoFilter ref="A1:B5"><filterColumn colId="1" hiddenButton="0" showButton="1"><customFilters and="0"><customFilter val="5" operator="greaterThan"/></customFilters></filterColumn></autoFilter></worksheet>"#;
    let af = xlsx_autofilter(xml).unwrap();
    assert_eq!(
        af.columns[0].criteria,
        FilterCriteria::Custom {
            op1: "greaterThan".to_string(),
            val1: "5".to_string(),
            and: false,
            op2: None,
            val2: None,
        }
    );
}

#[test]
fn xlsx_autofilter_parses_a_two_condition_and_custom_filter() {
    let xml = r#"<worksheet><autoFilter ref="A1:B5"><filterColumn colId="0" hiddenButton="0" showButton="1"><customFilters and="1"><customFilter val="10" operator="greaterThanOrEqual"/><customFilter val="20" operator="lessThanOrEqual"/></customFilters></filterColumn></autoFilter></worksheet>"#;
    let af = xlsx_autofilter(xml).unwrap();
    assert_eq!(
        af.columns[0].criteria,
        FilterCriteria::Custom {
            op1: "greaterThanOrEqual".to_string(),
            val1: "10".to_string(),
            and: true,
            op2: Some("lessThanOrEqual".to_string()),
            val2: Some("20".to_string()),
        }
    );
}

#[test]
fn xlsx_autofilter_parses_a_blank_filter() {
    let xml = r#"<worksheet><autoFilter ref="A1:D5"><filterColumn colId="3" hiddenButton="0" showButton="1"><filters blank="1"/></filterColumn></autoFilter></worksheet>"#;
    let af = xlsx_autofilter(xml).unwrap();
    assert_eq!(af.columns[0].criteria, FilterCriteria::Blank);
}

#[test]
fn xlsx_autofilter_parses_a_top10_filter() {
    let xml = r#"<worksheet><autoFilter ref="A1:B21"><filterColumn colId="1" hiddenButton="0" showButton="1"><top10 top="1" percent="0" val="5"/></filterColumn></autoFilter></worksheet>"#;
    let af = xlsx_autofilter(xml).unwrap();
    assert_eq!(
        af.columns[0].criteria,
        FilterCriteria::Top10 {
            top: true,
            percent: false,
            val: 5.0
        }
    );
}

#[test]
fn xlsx_autofilter_parses_a_date_group_filter() {
    let xml = r#"<worksheet><autoFilter ref="A1:B5"><filterColumn colId="1" hiddenButton="0" showButton="1"><filters calendarType="gregorian"><dateGroupItem year="2024" month="1" dateTimeGrouping="month"/></filters></filterColumn></autoFilter></worksheet>"#;
    let af = xlsx_autofilter(xml).unwrap();
    assert_eq!(
        af.columns[0].criteria,
        FilterCriteria::DateGroup(vec![DateGroupItem {
            year: Some(2024),
            month: Some(1),
            day: None,
            hour: None,
            minute: None,
            second: None,
            date_time_grouping: "month".to_string(),
        }])
    );
}

#[test]
fn xlsx_autofilter_reads_multiple_filter_columns_in_document_order() {
    let xml = r#"<worksheet><autoFilter ref="A1:C21"><filterColumn colId="0" hiddenButton="0" showButton="1"><filters blank="1"/></filterColumn><filterColumn colId="2" hiddenButton="0" showButton="1"><filters blank="1"/></filterColumn></autoFilter></worksheet>"#;
    let af = xlsx_autofilter(xml).unwrap();
    assert_eq!(af.columns.len(), 2);
    assert_eq!(af.columns[0].col_offset, 0);
    assert_eq!(af.columns[1].col_offset, 2);
}

#[test]
fn parse_sqref_handles_single_cell_and_multi_area() {
    assert_eq!(parse_sqref("E1"), vec![((1, 5), (1, 5))]);
    assert_eq!(
        parse_sqref("A1:A5 C1:C5"),
        vec![((1, 1), (5, 1)), ((1, 3), (5, 3))]
    );
}

#[test]
fn parse_sqref_tolerates_an_unparseable_token() {
    // Real-world tolerance, matching this reader's convention elsewhere: a bad
    // token contributes nothing rather than failing the whole parse.
    assert_eq!(
        parse_sqref("A1 !!! C1"),
        vec![((1, 1), (1, 1)), ((1, 3), (1, 3))]
    );
}
