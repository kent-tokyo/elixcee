use super::*;

#[test]
fn xlsx_defined_names_captures_name_and_raw_text() {
    let xml = r#"<workbook><definedNames>
<definedName name="MyRange">Sheet1!$A$1:$A$3</definedName>
<definedName name="Other" localSheetId="0">Sheet1!$B$1</definedName>
</definedNames></workbook>"#;
    assert_eq!(
        xlsx_defined_names(xml).unwrap(),
        vec![
            ("MyRange".to_string(), "Sheet1!$A$1:$A$3".to_string()),
            ("Other".to_string(), "Sheet1!$B$1".to_string()),
        ]
    );
}

#[test]
fn xlsx_defined_name_decls_preserve_local_sheet_scope() {
    let xml = r#"<workbook><definedNames>
<definedName name="Global">$A$1:$A$3</definedName>
<definedName name="Local" localSheetId="1">$B$2</definedName>
</definedNames></workbook>"#;
    assert_eq!(
        xlsx_defined_name_decls(xml).unwrap(),
        vec![
            XlsxDefinedName {
                name: "Global".to_string(),
                local_sheet_id: None,
                raw_text: "$A$1:$A$3".to_string(),
            },
            XlsxDefinedName {
                name: "Local".to_string(),
                local_sheet_id: Some(1),
                raw_text: "$B$2".to_string(),
            },
        ]
    );
}

#[test]
fn xlsx_defined_names_is_empty_when_absent() {
    let xml = r#"<workbook><sheets><sheet name="Sheet1" r:id="rId1"/></sheets></workbook>"#;
    assert_eq!(
        xlsx_defined_names(xml).unwrap(),
        Vec::<(String, String)>::new()
    );
}

#[test]
fn xlsx_defined_names_xml_unescapes_the_text_content() {
    let xml = r#"<definedNames><definedName name="X">Sheet1!$A$1 &amp; "text"</definedName></definedNames>"#;
    assert_eq!(
        xlsx_defined_names(xml).unwrap(),
        vec![("X".to_string(), "Sheet1!$A$1 & \"text\"".to_string())]
    );
}

#[test]
fn xlsx_defined_names_rejects_a_table_over_the_count_limit() {
    let mut xml = String::from("<workbook><definedNames>");
    for index in 0..=DEFINED_NAMES_MAX_COUNT {
        xml.push_str(&format!(
            "<definedName name=\"Name{index}\">Sheet1!$A$1</definedName>"
        ));
    }
    xml.push_str("</definedNames></workbook>");

    let error = xlsx_defined_names(&xml).unwrap_err();
    assert_eq!(
        error,
        "defined-name table is too large (more than 100000; maximum is 100000)"
    );
}

#[test]
fn xlsx_defined_names_rejects_an_oversized_formula_text() {
    let value = "A".repeat(DEFINED_NAME_MAX_TEXT_BYTES + 1);
    let xml = format!(
        "<workbook><definedNames><definedName name=\"Huge\">{value}</definedName></definedNames></workbook>"
    );

    let error = xlsx_defined_names(&xml).unwrap_err();
    assert_eq!(
        error,
        "defined-name formula is too large (more than 1048576; maximum is 1048576)"
    );
}
