use super::*;

#[test]
fn extract_root_attrs_captures_namespaces_and_xr_uid_verbatim() {
    let xml = concat!(
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n",
        "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" ",
        "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" ",
        "mc:Ignorable=\"x14ac xr xr2 xr3\" xr:uid=\"{ACCE0F6A-5070-C341-A245-A04D433D82F2}\">\n",
        "<sheetData/></worksheet>",
    );
    let attrs = extract_root_attrs(xml, "worksheet").unwrap();
    assert!(
        attrs.starts_with("xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"")
    );
    assert!(attrs.contains("xr:uid=\"{ACCE0F6A-5070-C341-A245-A04D433D82F2}\""));
    assert!(
        !attrs.ends_with('/'),
        "self-closing slash must not leak in: {attrs:?}"
    );
}

#[test]
fn decode_xstring_reads_excel_escapes() {
    assert_eq!(decode_xstring("plain"), "plain");
    assert_eq!(decode_xstring("ABC_x000D_\nDEF"), "ABC\r\nDEF");
    assert_eq!(decode_xstring("_x005F_x0041_"), "_x0041_");
    assert_eq!(decode_xstring("_x00G1_ and _x12"), "_x00G1_ and _x12");
    assert_eq!(decode_xstring("日本_x0009_語"), "日本\t語");
}

#[test]
fn shared_style_records_are_parsed_once_and_long_values_dropped() {
    let long = "F".repeat(1000);
    let xml = format!(
        "<styleSheet><fonts count=\"2\"><font><b/><color rgb=\"FFFF0000\"/></font>\
             <font><color rgb=\"{long}\"/></font></fonts>\
             <fills count=\"1\"><fill><patternFill patternType=\"solid\"><fgColor rgb=\"FF00FF00\"/></patternFill></fill></fills>\
             <borders count=\"1\"><border><left style=\"thin\"><color rgb=\"FF0000FF\"/></left></border></borders>\
             <cellXfs count=\"3\"><xf fontId=\"0\" fillId=\"0\" borderId=\"0\"/>\
             <xf fontId=\"1\"/><xf fontId=\"0\"><alignment horizontal=\"center\"/></xf></cellXfs></styleSheet>"
    );
    let styles = xlsx_styles(&xml);
    let first = &styles.cell_styles[0];
    assert!(first.bold);
    assert_eq!(first.font_color.as_deref(), Some("FFFF0000"));
    assert_eq!(first.fill_color.as_deref(), Some("FF00FF00"));
    assert_eq!(first.border_left.as_deref(), Some("thin"));
    assert_eq!(first.border_left_color.as_deref(), Some("FF0000FF"));
    assert_eq!(styles.cell_styles[1].font_color, None);
    assert_eq!(styles.cell_styles[2].horizontal.as_deref(), Some("center"));
    assert!(styles.cell_styles[2].bold);
}

#[test]
fn xml_parts_in_utf16_are_decoded_and_relabelled() {
    let text = "<?xml version=\"1.0\" encoding=\"UTF-16\"?><a>日本</a>";
    let mut le = vec![0xFF, 0xFE];
    le.extend(text.encode_utf16().flat_map(u16::to_le_bytes));
    let mut be = vec![0xFE, 0xFF];
    be.extend(text.encode_utf16().flat_map(u16::to_be_bytes));
    let no_bom: Vec<u8> = text.encode_utf16().flat_map(u16::to_le_bytes).collect();
    for bytes in [le, be, no_bom] {
        assert_eq!(
            decode_xml_part(bytes).unwrap(),
            "<?xml version=\"1.0\" encoding=\"UTF-8\"?><a>日本</a>"
        );
    }
    assert_eq!(
        decode_xml_part(b"\xEF\xBB\xBF<a/>".to_vec()).unwrap(),
        "<a/>"
    );
    assert_eq!(
        xml_declared_encoding(b"<?xml version='1.0' encoding='EUC-KR'?><a/>"),
        Some("EUC-KR")
    );
    assert_eq!(xml_declared_encoding(b"<a/>"), None);
}

#[test]
fn transitional_root_attrs_keeps_other_namespace_declarations() {
    let attrs = concat!(
        "xmlns=\"http://purl.oclc.org/ooxml/spreadsheetml/main\" ",
        "xmlns:r=\"http://purl.oclc.org/ooxml/officeDocument/relationships\" ",
        "xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\" ",
        "mc:Ignorable=\"xr2\" ",
        "xmlns:xr2=\"http://schemas.microsoft.com/office/spreadsheetml/2015/revision2\" ",
        "conformance=\"strict\""
    );
    let out = transitional_root_attrs(attrs);
    assert!(out.starts_with(&format!(
        "xmlns=\"{SPREADSHEETML_MAIN_NS}\" xmlns:r=\"{OFFICE_REL_NS}\""
    )));
    assert!(out.contains(
        "xmlns:xr2=\"http://schemas.microsoft.com/office/spreadsheetml/2015/revision2\""
    ));
    assert!(out.contains("mc:Ignorable=\"xr2\""));
    assert!(!out.contains("purl.oclc.org"));
    assert!(!out.contains("conformance"));
}

#[test]
fn ensure_r_prefix_bound_leaves_a_correct_binding_untouched() {
    let attrs = concat!(
        "xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" ",
        "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"",
    );
    assert_eq!(ensure_r_prefix_bound(attrs), Some(attrs.to_string()));
}

#[test]
fn ensure_r_prefix_bound_appends_the_binding_when_absent() {
    // Real report against the released 0.10.0: a source that binds the
    // relationships namespace to a different prefix (`rel:`, `rel:id=".."`) is
    // fully valid OOXML on its own -- XML namespace binding is about the URI, not
    // the prefix spelling. This writer's own <sheet r:id="..."> always hardcodes
    // the literal `r:` prefix, so it must be added, not assumed present.
    let attrs = concat!(
        "xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" ",
        "xmlns:rel=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"",
    );
    let result = ensure_r_prefix_bound(attrs).unwrap();
    assert!(
        result.starts_with(attrs),
        "must not disturb the original attrs: {result}"
    );
    assert!(
        result.contains(
            "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\""
        ),
        "must append the r: binding: {result}"
    );
}

#[test]
fn ensure_r_prefix_bound_appends_when_the_relationships_namespace_is_absent_entirely() {
    let attrs = "xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"";
    let result = ensure_r_prefix_bound(attrs).unwrap();
    assert!(
        result.contains(
            "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\""
        ),
        "must append the r: binding even when no relationships namespace was declared \
             under any prefix: {result}"
    );
}

#[test]
fn ensure_r_prefix_bound_refuses_to_reuse_attrs_when_r_is_bound_to_a_different_uri() {
    let attrs = concat!(
        "xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" ",
        "xmlns:r=\"http://example.com/totally-unrelated\"",
    );
    assert_eq!(
        ensure_r_prefix_bound(attrs),
        None,
        "must not silently rebind an r: prefix a source is already using for \
             something else -- caller falls back to the writer's own safe default instead"
    );
}

#[test]
fn extract_root_attrs_returns_none_for_a_bare_no_attribute_root() {
    let xml = "<?xml version=\"1.0\"?><worksheet><sheetData/></worksheet>";
    assert_eq!(extract_root_attrs(xml, "worksheet"), None);
}

#[test]
fn extract_root_attrs_returns_none_on_local_name_mismatch() {
    let xml = "<?xml version=\"1.0\"?><workbook foo=\"bar\"><sheets/></workbook>";
    assert_eq!(extract_root_attrs(xml, "worksheet"), None);
}

#[test]
fn extract_raw_element_returns_the_full_subtree_verbatim() {
    let xml = concat!(
        "<?xml version=\"1.0\"?><worksheet>",
        "<sheetViews><sheetView tabSelected=\"1\" workbookViewId=\"0\">",
        "<pane xSplit=\"1\" ySplit=\"1\" topLeftCell=\"B2\" activePane=\"bottomRight\" state=\"frozen\"/>",
        "<selection pane=\"bottomRight\" activeCell=\"B2\" sqref=\"B2\"/>",
        "</sheetView></sheetViews>",
        "<sheetData/></worksheet>",
    );
    let frag = extract_raw_element(xml, "sheetViews").unwrap();
    assert_eq!(
        frag,
        concat!(
            "<sheetViews><sheetView tabSelected=\"1\" workbookViewId=\"0\">",
            "<pane xSplit=\"1\" ySplit=\"1\" topLeftCell=\"B2\" activePane=\"bottomRight\" state=\"frozen\"/>",
            "<selection pane=\"bottomRight\" activeCell=\"B2\" sqref=\"B2\"/>",
            "</sheetView></sheetViews>",
        )
    );
}

#[test]
fn extract_raw_element_handles_a_self_closing_form() {
    let xml = "<worksheet><sheetViews/><sheetData/></worksheet>";
    assert_eq!(
        extract_raw_element(xml, "sheetViews"),
        Some("<sheetViews/>".to_string())
    );
}

#[test]
fn extract_raw_element_returns_none_when_absent() {
    let xml = "<worksheet><sheetData/></worksheet>";
    assert_eq!(extract_raw_element(xml, "sheetViews"), None);
}

#[test]
fn opaque_tag_scanner_borrows_prefixed_unicode_name() {
    let xml = "<x:表示 flag='a>b'/>";
    let (start, close, name) = find_next_open_tag(xml, 0).unwrap();
    assert_eq!(start, 0);
    assert_eq!(name, "x:表示");
    assert_eq!(name.as_ptr(), xml[1..].as_ptr());
    assert_eq!(1 + name.len() + close, xml.len() - 1);
}

#[test]
fn opaque_name_prefilter_still_requires_exact_tag_boundaries() {
    let xml = concat!(
        "<worksheet note='sheetViews'><sheetData><row><c><v>",
        "sheetViews conditionalFormatting</v></c></row></sheetData>",
        "<sheetViewsExtra/><conditionalFormattingRule/></worksheet>"
    );
    assert_eq!(extract_raw_element(xml, "sheetViews"), None);
    assert!(extract_all_raw_elements(xml, "conditionalFormatting").is_empty());
}

#[test]
fn opaque_name_prefilter_preserves_prefixes_quotes_and_repeated_fragments() {
    let first = "<x:表示 note='a>b'>日本語 &amp; text</x:表示>";
    let second = "<y:表示 value=\"sheetViews\"/>";
    let xml = format!("<root xmlns:x='urn:x' xmlns:y='urn:y'>{first}{second}</root>");
    assert_eq!(extract_raw_element(&xml, "表示").as_deref(), Some(first));
    assert_eq!(extract_all_raw_elements(&xml, "表示"), vec![first, second]);
}

#[test]
fn extract_raw_element_does_not_match_a_differently_named_element() {
    // Regression guard for a naive substring search: "sheetView" (singular, the CHILD
    // element) must not be matched when asking for "sheetViews" (plural, the container).
    let xml = "<worksheet><sheetView tabSelected=\"1\"/><sheetData/></worksheet>";
    assert_eq!(extract_raw_element(xml, "sheetViews"), None);
}

#[test]
fn extract_raw_element_ignores_a_namespace_prefix_on_the_target_element() {
    let xml = "<worksheet><x:sheetViews><x:sheetView/></x:sheetViews></worksheet>";
    assert_eq!(
        extract_raw_element(xml, "sheetViews"),
        Some("<x:sheetViews><x:sheetView/></x:sheetViews>".to_string())
    );
}

#[test]
fn extract_all_raw_elements_returns_every_occurrence_in_document_order() {
    // fixture3's real shape has exactly one, but CT_Worksheet allows more than one --
    // a worksheet with two distinct conditional-formatting range/rule-sets.
    let xml = concat!(
        "<worksheet><sheetData/>",
        "<conditionalFormatting sqref=\"A1:A5\">",
        "<cfRule type=\"cellIs\" dxfId=\"0\" priority=\"1\" operator=\"greaterThan\">",
        "<formula>10</formula></cfRule></conditionalFormatting>",
        "<conditionalFormatting sqref=\"B1:B5\">",
        "<cfRule type=\"cellIs\" dxfId=\"1\" priority=\"2\" operator=\"lessThan\">",
        "<formula>0</formula></cfRule></conditionalFormatting>",
        "</worksheet>",
    );
    let all = extract_all_raw_elements(xml, "conditionalFormatting");
    assert_eq!(all.len(), 2);
    assert!(all[0].starts_with("<conditionalFormatting sqref=\"A1:A5\">"));
    assert!(all[0].ends_with("</conditionalFormatting>"));
    assert!(all[1].starts_with("<conditionalFormatting sqref=\"B1:B5\">"));
}

#[test]
fn extract_all_raw_elements_skips_extension_list_copies() {
    // Excel 2010+ icon sets live in <extLst> as <x14:conditionalFormatting>;
    // lifting them to the top level produced XML that no reader accepts.
    let xml = concat!(
        "<worksheet><sheetData/>",
        "<conditionalFormatting sqref=\"A1\"><cfRule type=\"top10\"/></conditionalFormatting>",
        "<extLst><ext uri=\"{78C0D931-6437-407d-A8EE-F0AAD7539E65}\" xmlns:x14=\"urn:x14\">",
        "<x14:conditionalFormattings><x14:conditionalFormatting>",
        "<x14:cfRule type=\"iconSet\"/></x14:conditionalFormatting></x14:conditionalFormattings>",
        "</ext></extLst></worksheet>",
    );
    let all = extract_all_raw_elements(xml, "conditionalFormatting");
    assert_eq!(all.len(), 1);
    assert!(all[0].starts_with("<conditionalFormatting sqref=\"A1\">"));
    assert!(extract_raw_element(xml, "extLst").is_some());
    let only_ext = "<worksheet><extLst><ext><x14:dataValidations/></ext></extLst></worksheet>";
    assert_eq!(extract_raw_element(only_ext, "dataValidations"), None);
}

#[test]
fn extract_all_raw_elements_returns_empty_when_absent() {
    let xml = "<worksheet><sheetData/></worksheet>";
    assert_eq!(
        extract_all_raw_elements(xml, "conditionalFormatting"),
        Vec::<String>::new()
    );
}

#[test]
fn extract_all_raw_elements_handles_a_single_self_closing_occurrence() {
    let xml = "<worksheet><conditionalFormatting sqref=\"A1\"/></worksheet>";
    assert_eq!(
        extract_all_raw_elements(xml, "conditionalFormatting"),
        vec!["<conditionalFormatting sqref=\"A1\"/>".to_string()]
    );
}

#[test]
fn extract_all_raw_elements_does_not_match_a_differently_named_element() {
    let xml = "<worksheet><conditionalFormattingRule/></worksheet>";
    assert_eq!(
        extract_all_raw_elements(xml, "conditionalFormatting"),
        Vec::<String>::new()
    );
}

#[test]
fn hyperlinks_returns_none_when_hyperlinks_absent() {
    let xml = "<worksheet><sheetData/></worksheet>";
    assert_eq!(extract_hyperlinks(xml, false), Vec::<String>::new());
    assert_eq!(extract_hyperlinks(xml, true), Vec::<String>::new());
}

#[test]
fn hyperlinks_all_location_form_all_kept_either_way() {
    // fixture6_internal_hyperlink.xlsm's real shape: a single location-only hyperlink.
    let xml = concat!(
        "<worksheet><sheetData/>",
        "<hyperlinks><hyperlink ref=\"A1\" location=\"Sheet2!B2\" display=\"Sheet2!B2\" ",
        "xr:uid=\"{7239724E-8623-EB4C-A548-F5CFD578FC11}\"/></hyperlinks>",
        "</worksheet>",
    );
    let expected = vec![
        "<hyperlink ref=\"A1\" location=\"Sheet2!B2\" display=\"Sheet2!B2\" \
             xr:uid=\"{7239724E-8623-EB4C-A548-F5CFD578FC11}\"/>"
            .to_string(),
    ];
    assert_eq!(extract_hyperlinks(xml, false), expected);
    assert_eq!(extract_hyperlinks(xml, true), expected);
}

#[test]
fn hyperlinks_all_rid_form_excluded_unless_relationship_backed_requested() {
    // fixture4_hyperlink_comment_name.xlsm's real shape: a single r:id (external URL)
    // hyperlink.
    let xml = concat!(
        "<worksheet xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">",
        "<sheetData/><hyperlinks><hyperlink ref=\"D6\" r:id=\"rId1\"/></hyperlinks>",
        "</worksheet>",
    );
    assert_eq!(extract_hyperlinks(xml, false), Vec::<String>::new());
    assert_eq!(
        extract_hyperlinks(xml, true),
        vec!["<hyperlink ref=\"D6\" r:id=\"rId1\"/>".to_string()]
    );
}

#[test]
fn hyperlinks_mixed_container_respects_the_flag_per_child() {
    // Synthetic -- no real fixture has a mixed <hyperlinks> container yet (see
    // docs/xlsx-worksheet-preservation-0.10.0-design.md's B4 entry). Two r:id-bearing
    // hyperlinks sandwich one location-only hyperlink to prove position doesn't matter.
    let xml = concat!(
        "<worksheet xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">",
        "<sheetData/><hyperlinks>",
        "<hyperlink ref=\"A1\" r:id=\"rId1\"/>",
        "<hyperlink ref=\"B1\" location=\"Sheet2!A1\"/>",
        "<hyperlink ref=\"C1\" r:id=\"rId2\"/>",
        "</hyperlinks></worksheet>",
    );
    assert_eq!(
        extract_hyperlinks(xml, false),
        vec!["<hyperlink ref=\"B1\" location=\"Sheet2!A1\"/>".to_string()]
    );
    assert_eq!(
        extract_hyperlinks(xml, true),
        vec![
            "<hyperlink ref=\"A1\" r:id=\"rId1\"/>".to_string(),
            "<hyperlink ref=\"B1\" location=\"Sheet2!A1\"/>".to_string(),
            "<hyperlink ref=\"C1\" r:id=\"rId2\"/>".to_string(),
        ]
    );
}

#[test]
fn hyperlinks_returns_multiple_in_document_order() {
    let xml = concat!(
        "<worksheet><sheetData/><hyperlinks>",
        "<hyperlink ref=\"A1\" location=\"Sheet2!A1\"/>",
        "<hyperlink ref=\"B1\" location=\"Sheet3!A1\"/>",
        "</hyperlinks></worksheet>",
    );
    let expected = vec![
        "<hyperlink ref=\"A1\" location=\"Sheet2!A1\"/>".to_string(),
        "<hyperlink ref=\"B1\" location=\"Sheet3!A1\"/>".to_string(),
    ];
    assert_eq!(extract_hyperlinks(xml, false), expected);
    assert_eq!(extract_hyperlinks(xml, true), expected);
}

#[test]
fn extract_defined_name_elements_returns_element_and_inner_text_span() {
    let xml = concat!(
        "<workbook><definedNames>",
        "<definedName name=\"MyRange\">Sheet1!$A$1:$A$3</definedName>",
        "<definedName name=\"Other\" localSheetId=\"0\">Sheet1!$B$1</definedName>",
        "</definedNames></workbook>",
    );
    let elements = extract_defined_name_elements(xml);
    assert_eq!(elements.len(), 2);
    let (el0, (s0, e0)) = &elements[0];
    assert_eq!(
        el0,
        "<definedName name=\"MyRange\">Sheet1!$A$1:$A$3</definedName>"
    );
    assert_eq!(&el0[*s0..*e0], "Sheet1!$A$1:$A$3");
    let (el1, (s1, e1)) = &elements[1];
    assert_eq!(
        el1,
        "<definedName name=\"Other\" localSheetId=\"0\">Sheet1!$B$1</definedName>"
    );
    assert_eq!(&el1[*s1..*e1], "Sheet1!$B$1");
}

#[test]
fn extract_defined_name_elements_empty_when_container_absent() {
    let xml = "<workbook><sheets/></workbook>";
    assert!(extract_defined_name_elements(xml).is_empty());
}

#[test]
fn extract_defined_name_elements_empty_when_no_children() {
    let xml = "<workbook><definedNames/></workbook>";
    assert!(extract_defined_name_elements(xml).is_empty());
}

#[test]
fn extract_cell_xfs_returns_self_closing_and_child_bearing_spans_verbatim() {
    let xml = concat!(
        "<styleSheet><cellXfs count=\"3\">",
        "<xf/>",
        "<xf numFmtId=\"4\" fontId=\"0\" fillId=\"0\" borderId=\"0\" applyNumberFormat=\"1\"/>",
        "<xf numFmtId=\"0\" fontId=\"1\"><alignment horizontal=\"center\"/></xf>",
        "</cellXfs></styleSheet>",
    );
    let xfs = extract_cell_xfs(xml);
    assert_eq!(
        xfs,
        vec![
            "<xf/>".to_string(),
            "<xf numFmtId=\"4\" fontId=\"0\" fillId=\"0\" borderId=\"0\" applyNumberFormat=\"1\"/>"
                .to_string(),
            "<xf numFmtId=\"0\" fontId=\"1\"><alignment horizontal=\"center\"/></xf>".to_string(),
        ]
    );
}

#[test]
fn extract_cell_xfs_empty_when_container_absent() {
    assert!(extract_cell_xfs("<styleSheet><fonts/></styleSheet>").is_empty());
}

#[test]
fn with_num_fmt_id_inserts_into_a_bare_self_closing_xf() {
    assert_eq!(with_num_fmt_id("<xf/>", 4), "<xf numFmtId=\"4\"/>");
}

#[test]
fn with_num_fmt_id_replaces_an_existing_numfmtid_preserving_other_attrs() {
    let xf = "<xf numFmtId=\"9\" fontId=\"2\" fillId=\"1\" applyNumberFormat=\"1\"/>";
    let out = with_num_fmt_id(xf, 4);
    // Order of the untouched attributes doesn't matter for correctness -- parse back
    // out and compare as a set, matching how this function's own dedup caller treats
    // equality (byte-identical strings from the same construction path).
    let attrs = parse_attrs(&out[3..out.len() - 2]);
    assert_eq!(attr_get(&attrs, "numFmtId"), Some("4"));
    assert_eq!(attr_get(&attrs, "fontId"), Some("2"));
    assert_eq!(attr_get(&attrs, "fillId"), Some("1"));
    assert_eq!(attr_get(&attrs, "applyNumberFormat"), Some("1"));
}

#[test]
fn with_num_fmt_id_preserves_child_elements_on_a_non_self_closing_xf() {
    let xf = "<xf numFmtId=\"0\" fontId=\"1\"><alignment horizontal=\"center\"/></xf>";
    let out = with_num_fmt_id(xf, 14);
    assert!(out.ends_with("<alignment horizontal=\"center\"/></xf>"));
    assert!(out.contains("numFmtId=\"14\""));
    assert!(!out.contains("numFmtId=\"0\""));
}

#[test]
fn with_num_fmt_id_is_idempotent_for_dedup_when_called_twice_on_the_same_input() {
    // The find-or-append caller relies on two independently constructed candidates
    // from the SAME source xf + same target id being byte-identical.
    let xf = "<xf fontId=\"3\" borderId=\"2\"/>";
    assert_eq!(with_num_fmt_id(xf, 7), with_num_fmt_id(xf, 7));
}

#[test]
fn resolve_number_format_id_reuses_a_builtin() {
    let custom = HashMap::new();
    match resolve_number_format_id("#,##0.00", &custom) {
        ResolvedNumFmt::Existing(id) => assert_eq!(id, 4),
        ResolvedNumFmt::New(_) => panic!("expected an existing builtin id"),
    }
}

#[test]
fn resolve_number_format_id_reuses_an_existing_custom_entry() {
    let mut custom = HashMap::new();
    custom.insert(164, "0.00\"kg\"".to_string());
    match resolve_number_format_id("0.00\"kg\"", &custom) {
        ResolvedNumFmt::Existing(id) => assert_eq!(id, 164),
        ResolvedNumFmt::New(_) => panic!("expected the existing custom id to be reused"),
    }
}

#[test]
fn resolve_number_format_id_mints_164_when_no_custom_entries_exist() {
    let custom = HashMap::new();
    match resolve_number_format_id("0.00\"kg\"", &custom) {
        ResolvedNumFmt::New(id) => assert_eq!(id, 164),
        ResolvedNumFmt::Existing(_) => panic!("a genuinely custom format has no builtin match"),
    }
}

#[test]
fn resolve_number_format_id_mints_one_past_the_highest_existing_custom_id() {
    let mut custom = HashMap::new();
    custom.insert(164, "0.00\"kg\"".to_string());
    custom.insert(170, "0.00\"lb\"".to_string());
    match resolve_number_format_id("[Red]0.00", &custom) {
        ResolvedNumFmt::New(id) => assert_eq!(id, 171),
        ResolvedNumFmt::Existing(_) => panic!("not a builtin or existing custom format"),
    }
}

// ── 0.15.0-B: extract_records / with_attr generalization ────────────────────

#[test]
fn extract_records_generalizes_to_fonts_and_fills() {
    let xml = concat!(
        "<styleSheet><fonts count=\"2\"><font/>",
        "<font><b val=\"1\"/><sz val=\"14\"/></font></fonts>",
        "<fills count=\"1\"><fill><patternFill patternType=\"none\"/></fill></fills>",
        "</styleSheet>",
    );
    assert_eq!(
        extract_records(xml, "fonts", "font"),
        vec![
            "<font/>".to_string(),
            "<font><b val=\"1\"/><sz val=\"14\"/></font>".to_string(),
        ]
    );
    assert_eq!(
        extract_records(xml, "fills", "fill"),
        vec!["<fill><patternFill patternType=\"none\"/></fill>".to_string()]
    );
}

#[test]
fn extract_records_matches_extract_cell_xfs_for_cellxfs() {
    let xml = "<styleSheet><cellXfs count=\"1\"><xf fontId=\"1\"/></cellXfs></styleSheet>";
    assert_eq!(extract_records(xml, "cellXfs", "xf"), extract_cell_xfs(xml));
}

#[test]
fn with_attr_matches_with_num_fmt_id_for_numfmtid() {
    let xf = "<xf numFmtId=\"9\" fontId=\"2\"/>";
    assert_eq!(with_attr(xf, "numFmtId", "4"), with_num_fmt_id(xf, 4));
}

#[test]
fn with_attr_sets_a_new_attribute_on_a_self_closing_span() {
    assert_eq!(
        with_attr("<xf fontId=\"0\"/>", "applyFont", "1"),
        "<xf fontId=\"0\" applyFont=\"1\"/>"
    );
}

#[test]
fn with_attr_preserves_children_on_a_non_self_closing_span() {
    let out = with_attr(
        "<xf fillId=\"0\"><alignment vertical=\"center\"/></xf>",
        "fillId",
        "3",
    );
    assert!(out.contains("fillId=\"3\""));
    assert!(out.ends_with("<alignment vertical=\"center\"/></xf>"));
}

// ── 0.15.0-C1: named-style lookup ────────────────────────────────────────────

#[test]
fn named_style_xf_id_finds_a_real_fixture_shaped_entry() {
    let xml = concat!(
        "<styleSheet><cellStyles count=\"2\">",
        "<cellStyle name=\"ハイパーリンク\" xfId=\"1\" builtinId=\"8\"/>",
        "<cellStyle name=\"標準\" xfId=\"0\" builtinId=\"0\"/>",
        "</cellStyles></styleSheet>",
    );
    assert_eq!(named_style_xf_id(xml, "ハイパーリンク"), Some(1));
    assert_eq!(named_style_xf_id(xml, "標準"), Some(0));
}

#[test]
fn named_style_xf_id_none_for_an_unknown_name() {
    let xml = "<styleSheet><cellStyles count=\"1\"><cellStyle name=\"標準\" xfId=\"0\"/></cellStyles></styleSheet>";
    assert_eq!(named_style_xf_id(xml, "Bad"), None);
}

#[test]
fn named_style_xf_id_none_with_no_cellstyles_element() {
    assert_eq!(
        named_style_xf_id("<styleSheet></styleSheet>", "Normal"),
        None
    );
}

#[test]
fn span_attr_u32_reads_an_existing_attribute() {
    assert_eq!(
        span_attr_u32("<xf fontId=\"7\" borderId=\"2\"/>", "fontId"),
        7
    );
}

#[test]
fn span_attr_u32_defaults_to_zero_when_absent() {
    assert_eq!(span_attr_u32("<xf/>", "fontId"), 0);
}

// ── 0.15.0-B: with_child / with_ordered_child ────────────────────────────────

#[test]
fn with_child_inserts_into_a_bare_self_closing_parent() {
    assert_eq!(
        with_child("<font/>", "b", Some("<b val=\"1\"/>")),
        "<font><b val=\"1\"/></font>"
    );
}

#[test]
fn with_child_appends_to_an_existing_non_self_closing_parent() {
    assert_eq!(
        with_child("<font><sz val=\"11\"/></font>", "b", Some("<b val=\"1\"/>")),
        "<font><sz val=\"11\"/><b val=\"1\"/></font>"
    );
}

#[test]
fn with_child_replaces_an_existing_child_in_place() {
    assert_eq!(
        with_child(
            "<font><b val=\"1\"/><sz val=\"11\"/></font>",
            "sz",
            Some("<sz val=\"14\"/>")
        ),
        "<font><b val=\"1\"/><sz val=\"14\"/></font>"
    );
}

#[test]
fn with_child_removes_an_existing_child_when_given_none() {
    assert_eq!(
        with_child("<font><b val=\"1\"/><sz val=\"11\"/></font>", "b", None),
        "<font><sz val=\"11\"/></font>"
    );
}

#[test]
fn with_child_remove_is_a_noop_when_child_absent() {
    assert_eq!(
        with_child("<font><sz val=\"11\"/></font>", "b", None),
        "<font><sz val=\"11\"/></font>"
    );
}

#[test]
fn with_ordered_child_inserts_at_correct_position_among_present_siblings() {
    // "top" (order index 2) inserted where only "left" (index 0) exists must land
    // AFTER left, matching real CT_Border sequence order, not appended blindly.
    let out = with_ordered_child(
        "<border><left style=\"thin\"/></border>",
        "top",
        &BORDER_SIDE_ORDER,
        Some("<top style=\"thick\"/>"),
    );
    assert_eq!(
        out,
        "<border><left style=\"thin\"/><top style=\"thick\"/></border>"
    );
}

#[test]
fn with_ordered_child_inserts_before_a_later_sibling_when_earlier_is_added() {
    // "left" (index 0) inserted where only "top" (index 2) exists must land BEFORE
    // top, not after it.
    let out = with_ordered_child(
        "<border><top style=\"thick\"/></border>",
        "left",
        &BORDER_SIDE_ORDER,
        Some("<left style=\"thin\"/>"),
    );
    assert_eq!(
        out,
        "<border><left style=\"thin\"/><top style=\"thick\"/></border>"
    );
}

#[test]
fn with_ordered_child_replaces_in_place_keeping_position() {
    let out = with_ordered_child(
        "<xf><alignment vertical=\"center\"/><protection locked=\"1\"/></xf>",
        "alignment",
        &XF_CHILD_ORDER,
        Some("<alignment horizontal=\"center\"/>"),
    );
    assert_eq!(
        out,
        "<xf><alignment horizontal=\"center\"/><protection locked=\"1\"/></xf>"
    );
}

// ── 0.15.0-B: font/border/alignment/protection merge primitives ─────────────

#[test]
fn with_font_edit_only_touches_requested_properties() {
    // fixture4/6's real, in-use hyperlink font shape: underlined, theme-colored, sized.
    let font = "<font><u/><sz val=\"12\"/><color theme=\"10\"/><name val=\"Calibri\"/></font>";
    let edit = FontEdit {
        bold: Some(true),
        ..Default::default()
    };
    let out = with_font_edit(font, &edit);
    assert!(out.contains("<b val=\"1\"/>"));
    assert!(out.contains("<u/>"));
    assert!(out.contains("<color theme=\"10\"/>"));
    assert!(out.contains("<sz val=\"12\"/>"));
    assert!(out.contains("<name val=\"Calibri\"/>"));
}

#[test]
fn with_font_edit_replaces_an_existing_property() {
    let font = "<font><sz val=\"11\"/></font>";
    let edit = FontEdit {
        size: Some(14.0),
        ..Default::default()
    };
    let out = with_font_edit(font, &edit);
    assert!(out.contains("<sz val=\"14\"/>"));
    assert!(!out.contains("val=\"11\""));
}

#[test]
fn with_font_edit_bold_false_writes_explicit_val_zero_not_a_removal() {
    let out = with_font_edit(
        "<font/>",
        &FontEdit {
            bold: Some(false),
            ..Default::default()
        },
    );
    assert_eq!(out, "<font><b val=\"0\"/></font>");
}

#[test]
fn build_solid_fill_uses_fgcolor_and_indexed_64_bgcolor_sentinel() {
    assert_eq!(
        build_solid_fill("FF4472C4"),
        "<fill><patternFill patternType=\"solid\"><fgColor rgb=\"FF4472C4\"/><bgColor indexed=\"64\"/></patternFill></fill>"
    );
}

#[test]
fn with_border_edit_touches_only_the_requested_side() {
    let border = "<border><left style=\"thin\"/><right/><top/><bottom/><diagonal/></border>";
    let edit = BorderEdit {
        top: Some(BorderSideEdit {
            style: Some("thick".to_string()),
            color_argb: Some("FF000000".to_string()),
        }),
        ..Default::default()
    };
    let out = with_border_edit(border, &edit);
    assert!(out.contains("<left style=\"thin\"/>"));
    assert!(out.contains("<top style=\"thick\"><color rgb=\"FF000000\"/></top>"));
    assert!(out.contains("<right/>"));
    assert!(out.contains("<bottom/>"));
    assert!(out.contains("<diagonal/>"));
}

#[test]
fn merged_alignment_span_preserves_existing_vertical_when_setting_horizontal() {
    // Every real fixture's <xf> already carries vertical="center" -- setting
    // horizontal must not silently drop it.
    let xf = "<xf><alignment vertical=\"center\"/></xf>";
    let edit = AlignmentEdit {
        horizontal: Some("center".to_string()),
        ..Default::default()
    };
    let out = merged_alignment_span(xf, &edit);
    assert!(out.contains("vertical=\"center\""));
    assert!(out.contains("horizontal=\"center\""));
}

#[test]
fn merged_alignment_span_creates_a_fresh_alignment_when_none_exists() {
    let out = merged_alignment_span(
        "<xf/>",
        &AlignmentEdit {
            wrap_text: Some(true),
            ..Default::default()
        },
    );
    assert_eq!(out, "<alignment wrapText=\"1\"/>");
}

#[test]
fn merged_protection_span_merges_onto_existing() {
    let xf = "<xf><protection locked=\"1\"/></xf>";
    let out = merged_protection_span(
        xf,
        &ProtectionEdit {
            hidden: Some(true),
            ..Default::default()
        },
    );
    assert!(out.contains("locked=\"1\""));
    assert!(out.contains("hidden=\"1\""));
}

#[test]
fn root_tag_has_rid_false_for_a_relationship_free_page_setup() {
    // fixture5_chart_image_freeze_print.xlsm's real shape.
    let xml =
        r#"<pageSetup paperSize="9" orientation="portrait" horizontalDpi="0" verticalDpi="0"/>"#;
    assert!(!root_tag_has_rid(xml));
}

#[test]
fn root_tag_has_rid_true_for_an_rid_bearing_page_setup() {
    let xml = r#"<pageSetup paperSize="9" r:id="rId1"/>"#;
    assert!(root_tag_has_rid(xml));
}

#[test]
fn prefixed_worksheet_extension_list_and_controls_are_found() {
    let xml = concat!(
        "<x:worksheet><x:sheetData/><x:controls><x:control r:id=\"rId1\"/></x:controls>",
        "<x:extLst><x:ext uri=\"a\"><x14:dataValidations></x14:dataValidations></x:ext>",
        "<x:ext uri=\"b\"><x14:sparklineGroups/></x:ext></x:extLst></x:worksheet>"
    );
    let ext = worksheet_ext_list(xml).unwrap();
    assert!(ext.starts_with("<x:extLst>") && ext.ends_with("</x:extLst>"));
    let kept = without_ext(&ext, "dataValidations");
    assert!(!kept.contains("dataValidations") && kept.contains("sparklineGroups"));
    assert!(has_extension(&kept));
    assert_eq!(
        worksheet_objects(xml, "controls").unwrap(),
        "<x:controls><x:control r:id=\"rId1\"/></x:controls>"
    );
}
