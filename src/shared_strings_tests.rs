use super::{
    build_xlsx_shared_strings, shared_string_table_matches_index,
    write_xlsx_shared_strings_from_index,
};
use std::collections::HashMap;

#[test]
fn marks_leading_or_trailing_whitespace_as_xml_space_preserve() {
    let xml = build_xlsx_shared_strings(&[
        "plain".to_string(),
        " leading and trailing ".to_string(),
        "trailing ".to_string(),
    ]);
    assert!(xml.contains("<si><t>plain</t></si>"));
    assert!(xml.contains("<si><t xml:space=\"preserve\"> leading and trailing </t></si>"));
    assert!(xml.contains("<si><t xml:space=\"preserve\">trailing </t></si>"));
}

#[test]
fn index_writer_preserves_insertion_assigned_order() {
    let values = [
        "plain".to_string(),
        " leading ".to_string(),
        "escaped & value".to_string(),
    ];
    let index = values
        .iter()
        .enumerate()
        .map(|(position, value)| (value.as_str(), position))
        .collect::<HashMap<_, _>>();
    let expected = build_xlsx_shared_strings(&values);
    let mut actual = Vec::new();
    write_xlsx_shared_strings_from_index(&mut actual, &index).unwrap();
    assert_eq!(String::from_utf8(actual).unwrap(), expected);
}

#[test]
fn source_table_match_checks_order_and_contents_without_rebuilding_table() {
    let index = [("first", 0), ("second", 1)]
        .into_iter()
        .collect::<HashMap<_, _>>();
    assert!(shared_string_table_matches_index(
        &["first".to_string(), "second".to_string()],
        &index
    ));
    assert!(!shared_string_table_matches_index(
        &["second".to_string(), "first".to_string()],
        &index
    ));
    assert!(!shared_string_table_matches_index(
        &["first".to_string()],
        &index
    ));
    assert!(!shared_string_table_matches_index(
        &["first".to_string(), "changed".to_string()],
        &index
    ));
}
