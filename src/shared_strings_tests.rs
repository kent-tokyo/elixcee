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
    write_xlsx_shared_strings_from_index(&mut actual, &index, &Default::default()).unwrap();
    assert_eq!(String::from_utf8(actual).unwrap(), expected);
}

#[test]
fn rebuilt_table_keeps_furigana_from_the_source_table() {
    let source = concat!(
        "<sst><si><t>plain</t></si>",
        "<si><t>山田</t><rPh sb=\"0\" eb=\"2\"><t>ヤマダ</t></rPh><phoneticPr fontId=\"1\"/></si>",
        "</sst>"
    );
    let phonetic = crate::reader::xlsx_phonetic_shared_strings(source);
    assert_eq!(phonetic.len(), 1);
    let index = [("new", 0), ("山田", 1)]
        .into_iter()
        .collect::<HashMap<_, _>>();
    let mut out = Vec::new();
    write_xlsx_shared_strings_from_index(&mut out, &index, &phonetic).unwrap();
    let xml = String::from_utf8(out).unwrap();
    assert!(xml.contains("<si><t>new</t></si>"));
    assert!(xml.contains("<rPh sb=\"0\" eb=\"2\"><t>ヤマダ</t></rPh>"));
    assert_eq!(
        crate::reader::xlsx_shared_strings_for_stream(&xml),
        ["new", "山田"]
    );
}

#[test]
fn rebuilt_table_keeps_rich_text_runs_from_the_source_table() {
    // openpyxl #2243/#2298's shape: bold runs around a whitespace-only run.
    let rich = concat!(
        "<si><r><rPr><b/></rPr><t>A</t></r>",
        "<r><t xml:space=\"preserve\"> </t></r>",
        "<r><rPr><b/></rPr><t>B</t></r></si>"
    );
    let source = format!("<sst><si><t>plain</t></si>{rich}</sst>");
    let kept = crate::reader::xlsx_phonetic_shared_strings(&source);
    assert_eq!(kept.len(), 1);
    let index = [("new", 0), ("A B", 1)]
        .into_iter()
        .collect::<HashMap<_, _>>();
    let mut out = Vec::new();
    write_xlsx_shared_strings_from_index(&mut out, &index, &kept).unwrap();
    let xml = String::from_utf8(out).unwrap();
    assert!(xml.contains(rich), "{xml}");
    assert_eq!(
        crate::reader::xlsx_shared_strings_for_stream(&xml),
        ["new", "A B"]
    );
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
