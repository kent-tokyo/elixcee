//! Small crate-level helpers that only the Python bindings call, checked
//! directly so a Rust-only build still exercises them.

use super::*;

#[test]
fn sqref_areas_are_space_separated_and_bounded() {
    assert_eq!(
        parse_sqref_areas("A1:B2 D4").unwrap(),
        vec![((1, 1), (2, 2)), ((4, 4), (4, 4))]
    );
    assert!(
        parse_sqref_areas("")
            .unwrap_err()
            .contains("must not be empty")
    );
    assert!(parse_sqref_areas("A1 nope").is_err());
    assert!(parse_sqref_areas("A1:B2,C3").is_err());
}

#[test]
fn vml_idmap_blocks_reads_every_listed_block() {
    let xml = r#"<o:shapelayout><o:idmap v:ext="edit" data="1, 3"/></o:shapelayout>
<o:shapelayout><o:idmap data='7'/></o:shapelayout><o:idmap ext="edit">"#;
    assert_eq!(vml_idmap_blocks(xml), vec![1, 3, 7]);
    assert!(vml_idmap_blocks("<xml/>").is_empty());
}

#[test]
fn border_merge_takes_only_the_sides_that_were_set() {
    let side = |style: &str| reader::BorderSideEdit {
        style: Some(style.to_string()),
        color_argb: None,
    };
    let mut base = reader::BorderEdit {
        left: Some(side("thin")),
        ..Default::default()
    };
    base.merge_from(&reader::BorderEdit {
        right: Some(side("thick")),
        top: Some(side("dashed")),
        bottom: Some(side("double")),
        diagonal: Some(side("hair")),
        ..Default::default()
    });
    let styles: Vec<Option<String>> = [
        &base.left,
        &base.right,
        &base.top,
        &base.bottom,
        &base.diagonal,
    ]
    .iter()
    .map(|s| s.as_ref().and_then(|s| s.style.clone()))
    .collect();
    assert_eq!(
        styles,
        ["thin", "thick", "dashed", "double", "hair"].map(|s| Some(s.to_string()))
    );
}

#[test]
fn panic_payloads_become_messages() {
    let text: Box<dyn std::any::Any + Send> = Box::new("static");
    assert_eq!(panic_payload_message(text.as_ref()), "static");
    let owned: Box<dyn std::any::Any + Send> = Box::new(String::from("owned"));
    assert_eq!(panic_payload_message(owned.as_ref()), "owned");
    let other: Box<dyn std::any::Any + Send> = Box::new(5u8);
    assert_eq!(
        panic_payload_message(other.as_ref()),
        "unknown panic payload"
    );
}

#[test]
fn font_and_border_edits_write_every_field() {
    let font = reader::FontEdit {
        bold: Some(true),
        italic: Some(false),
        underline: Some(true),
        strike: Some(true),
        size: Some(12.5),
        color_argb: Some("FF112233".to_string()),
        name: Some("A&B".to_string()),
    };
    let out = reader::with_font_edit(
        "<font><sz val=\"11\"/><name val=\"Calibri\"/></font>",
        &font,
    );
    assert_eq!(
        out,
        "<font><sz val=\"12.5\"/><name val=\"A&amp;B\"/><b val=\"1\"/><i val=\"0\"/><u val=\"single\"/><strike val=\"1\"/><color rgb=\"FF112233\"/></font>"
    );
    let off = reader::FontEdit {
        underline: Some(false),
        strike: Some(false),
        ..Default::default()
    };
    assert_eq!(
        reader::with_font_edit("<font/>", &off),
        "<font><u val=\"none\"/><strike val=\"0\"/></font>"
    );
    let side = |style: Option<&str>, color: Option<&str>| reader::BorderSideEdit {
        style: style.map(str::to_string),
        color_argb: color.map(str::to_string),
    };
    let border = reader::BorderEdit {
        left: Some(side(Some("thin"), Some("FF000000"))),
        right: Some(side(Some("thick"), None)),
        top: Some(side(None, Some("FFFF0000"))),
        bottom: Some(side(None, None)),
        diagonal: Some(side(Some("hair"), None)),
    };
    assert_eq!(
        reader::with_border_edit(
            "<border><left/><right/><top/><bottom/><diagonal/></border>",
            &border
        ),
        "<border><left style=\"thin\"><color rgb=\"FF000000\"/></left><right style=\"thick\"/><top><color rgb=\"FFFF0000\"/></top><bottom/><diagonal style=\"hair\"/></border>"
    );
    let mut merged = reader::BorderEdit::default();
    merged.merge_from(&border);
    assert!(merged.left.is_some() && merged.diagonal.is_some());
}
