use super::*;

#[test]
fn validate_workbook_sheets_rejects_case_insensitive_duplicate_names() {
    let sheets = vec![
        ("Data".to_string(), "rId1".to_string(), None, None),
        ("data".to_string(), "rId2".to_string(), None, None),
    ];
    let error = validate_workbook_sheets(&sheets).unwrap_err();
    assert!(error.contains("duplicate worksheet name"));
}

#[test]
fn validate_workbook_sheets_rejects_duplicate_relationship_references() {
    let sheets = vec![
        ("Sheet1".to_string(), "rId1".to_string(), None, None),
        ("Sheet2".to_string(), "rId1".to_string(), None, None),
    ];
    let error = validate_workbook_sheets(&sheets).unwrap_err();
    assert!(error.contains("duplicate worksheet relationship reference"));
}

#[test]
fn validate_workbook_sheets_rejects_duplicate_sheet_ids() {
    let sheets = vec![
        (
            "Sheet1".to_string(),
            "rId1".to_string(),
            Some("7".to_string()),
            None,
        ),
        (
            "Sheet2".to_string(),
            "rId2".to_string(),
            Some("7".to_string()),
            None,
        ),
    ];
    let error = validate_workbook_sheets(&sheets).unwrap_err();
    assert!(error.contains("duplicate worksheet sheetId"));
}

#[test]
fn validate_workbook_sheets_rejects_unknown_states() {
    let sheets = vec![(
        "Sheet1".to_string(),
        "rId1".to_string(),
        None,
        Some("collapsed".to_string()),
    )];
    let error = validate_workbook_sheets(&sheets).unwrap_err();
    assert!(error.contains("invalid worksheet state"));
}

#[test]
fn validate_workbook_sheets_rejects_empty_identifiers() {
    let error = validate_workbook_sheets(&[("  ".to_string(), "rId1".to_string(), None, None)])
        .unwrap_err();
    assert!(error.contains("worksheet name must not be empty"));

    let error = validate_workbook_sheets(&[("Sheet1".to_string(), "".to_string(), None, None)])
        .unwrap_err();
    assert!(error.contains("relationship id must not be empty"));
}

#[test]
fn validate_workbook_sheets_rejects_invalid_name_shapes() {
    let too_long = "a".repeat(32);
    let error =
        validate_workbook_sheets(&[(too_long, "rId1".to_string(), None, None)]).unwrap_err();
    assert!(error.contains("31-character limit"));

    for name in ["bad:name", "bad\\name", "bad/name", "bad?name", "bad*name"] {
        let sheets = vec![(name.to_string(), "rId1".to_string(), None, None)];
        let error = validate_workbook_sheets(&sheets).unwrap_err();
        assert!(
            error.contains("forbidden character"),
            "unexpected error: {error}"
        );
    }
}

#[test]
fn validate_workbook_sheets_rejects_non_positive_or_non_numeric_sheet_ids() {
    for sheet_id in ["0", "-1", "not-a-number"] {
        let sheets = vec![(
            "Sheet1".to_string(),
            "rId1".to_string(),
            Some(sheet_id.to_string()),
            None,
        )];
        let error = validate_workbook_sheets(&sheets).unwrap_err();
        assert!(error.contains("invalid worksheet sheetId"));
    }
}

#[test]
fn validate_workbook_sheet_elements_rejects_missing_required_attributes() {
    let error = validate_workbook_sheet_elements(
        r#"<workbook><sheets><sheet sheetId="1" r:id="rId1"/></sheets></workbook>"#,
    )
    .unwrap_err();
    assert!(error.contains("missing its name attribute"));

    let error = validate_workbook_sheet_elements(
        r#"<workbook><sheets><sheet name="Sheet1" sheetId="1"/></sheets></workbook>"#,
    )
    .unwrap_err();
    assert!(error.contains("missing its relationship id"));
}

#[test]
fn validate_workbook_sheet_elements_rejects_non_self_closing_sheets() {
    let error = validate_workbook_sheet_elements(
        r#"<workbook><sheets><sheet name="Sheet1" r:id="rId1"></sheet></sheets></workbook>"#,
    )
    .unwrap_err();
    assert!(error.contains("must be self-closing"));
}

#[test]
fn xlsx_workbook_sheets_captures_non_contiguous_sheet_ids() {
    // sheetIds "1" and "5" (not "1"/"2") prove sheet_id is read from the
    // attribute itself, not inferred from document position.
    let xml = r#"<?xml version="1.0"?>
<workbook xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
<sheets>
<sheet name="Sheet1" sheetId="1" r:id="rId1"/>
<sheet name="Sheet2" sheetId="5" r:id="rId2"/>
</sheets>
</workbook>"#;
    let result = xlsx_workbook_sheets(xml);
    assert_eq!(
        result,
        vec![
            (
                "Sheet1".to_string(),
                "rId1".to_string(),
                Some("1".to_string()),
                None
            ),
            (
                "Sheet2".to_string(),
                "rId2".to_string(),
                Some("5".to_string()),
                None
            ),
        ]
    );
}

#[test]
fn xlsx_workbook_sheets_handles_a_missing_sheet_id() {
    let xml = r#"<sheets><sheet name="Sheet1" r:id="rId1"/></sheets>"#;
    let result = xlsx_workbook_sheets(xml);
    assert_eq!(
        result,
        vec![("Sheet1".to_string(), "rId1".to_string(), None, None)]
    );
}

#[test]
fn xlsx_workbook_sheets_captures_the_state_attribute() {
    let xml = r#"<sheets>
<sheet name="Sheet1" sheetId="1" r:id="rId1"/>
<sheet name="Sheet2" sheetId="2" r:id="rId2" state="hidden"/>
<sheet name="Sheet3" sheetId="3" r:id="rId3" state="veryHidden"/>
</sheets>"#;
    let result = xlsx_workbook_sheets(xml);
    let states: Vec<Option<String>> = result.into_iter().map(|(_, _, _, s)| s).collect();
    assert_eq!(
        states,
        vec![
            None,
            Some("hidden".to_string()),
            Some("veryHidden".to_string())
        ]
    );
}

#[test]
fn ods_sheets_always_have_no_sheet_id() {
    let xml = r#"<office:body><office:spreadsheet>
<table:table table:name="Sheet1"></table:table>
<table:table table:name="Sheet2"></table:table>
</office:spreadsheet></office:body>"#;
    let sheets = ods_parse(xml, 5_000_000).unwrap();
    assert_eq!(sheets.len(), 2);
    assert!(sheets.iter().all(|s| s.sheet_id.is_none()));
}
