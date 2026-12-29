use super::*;
use calamine::{Reader, Xlsx, open_workbook};

#[test]
fn sorting_packed_cells_matches_a_plain_sort() {
    // Sizes on both sides of the bucketed and the threaded paths, with
    // rows shuffled the way a hash map hands them out.
    let mut seed = 0x9e37_79b9_7f4a_7c15u64;
    let mut next = move || {
        seed ^= seed << 13;
        seed ^= seed >> 7;
        seed ^= seed << 17;
        seed
    };
    for (len, rows) in [(100, 7), (5000, 400), (300_000, 30_000), (300_000, 3)] {
        let mut cells: Vec<(u64, u32)> = (0..len)
            .map(|i| {
                let row = next() % rows + 1;
                let col = next() % 20 + 1;
                ((row << 32) | col, i as u32)
            })
            .collect();
        let mut want = cells.clone();
        want.sort_unstable_by_key(|&(key, _)| key);
        super::sort_packed_cells(&mut cells);
        let keys = |v: &[(u64, u32)]| v.iter().map(|c| c.0).collect::<Vec<_>>();
        assert_eq!(keys(&cells), keys(&want), "len {len} rows {rows}");
        let mut payloads: Vec<u32> = cells.iter().map(|c| c.1).collect();
        payloads.sort_unstable();
        assert!(payloads.iter().copied().eq(0..len as u32));
    }
}

#[test]
fn workbook_emits_pivot_caches_after_calculation_properties() {
    let fragments = OpaqueWorkbookFragments {
        external_references: Some(
            r#"<externalReferences><externalReference r:id="rId4"/></externalReferences>"#,
        ),
        defined_names: Some(
            r#"<definedNames><definedName name="Cells">Sheet1!$A$1</definedName></definedNames>"#,
        ),
        calc_pr: Some(r#"<calcPr calcId="162913"/>"#),
        pivot_caches: Some(r#"<pivotCaches><pivotCache cacheId="0" r:id="rId5"/></pivotCaches>"#),
        ext_lst: Some("<extLst/>"),
        ..OpaqueWorkbookFragments::default()
    };
    let xml = build_xlsx_workbook(&[], &[], &fragments);
    let offsets = [
        "<externalReferences>",
        "<definedNames>",
        "<calcPr ",
        "<pivotCaches>",
        "<extLst/>",
    ]
    .map(|fragment| xml.find(fragment).unwrap());
    assert!(offsets.windows(2).all(|pair| pair[0] < pair[1]), "{xml}");
}

#[test]
fn structural_ooxml_reference_gate_detects_chart_and_pivot_packages() {
    let mut chart = std::collections::HashMap::new();
    chart.insert(
        "xl/worksheets/sheet1.xml".to_string(),
        b"<worksheet><drawing r:id=\"rId1\"/></worksheet>".to_vec(),
    );
    chart.insert(
        "xl/worksheets/_rels/sheet1.xml.rels".to_string(),
        b"<Relationship Type=\".../chart\"/>".to_vec(),
    );
    assert!(has_unrewritable_structural_ooxml_refs(&chart, false));

    let mut pivot = std::collections::HashMap::new();
    pivot.insert(
        "xl/workbook.xml".to_string(),
        b"<workbook><pivotCaches/></workbook>".to_vec(),
    );
    assert!(has_unrewritable_structural_ooxml_refs(&pivot, false));
    assert!(!has_unrewritable_structural_ooxml_refs(&pivot, true));

    let mut plain = std::collections::HashMap::new();
    plain.insert(
        "xl/worksheets/sheet1.xml".to_string(),
        b"<worksheet><sheetData/></worksheet>".to_vec(),
    );
    assert!(!has_unrewritable_structural_ooxml_refs(&plain, false));
}

#[test]
fn chart_formula_rewriter_changes_only_qualified_sheet_references() {
    let mut renames = std::collections::HashMap::new();
    renames.insert("sheet1".to_string(), "Data 2026".to_string());
    let source =
        r#"<c:chart><c:f>Sheet1!$A$1:$B$2</c:f><c:v>cached</c:v><c:f>Other!$C$1</c:f></c:chart>"#;
    let actual = rewrite_chart_sheet_refs(source, &renames).unwrap();
    assert_eq!(
        actual,
        r#"<c:chart><c:f>'Data 2026'!$A$1:$B$2</c:f><c:v>cached</c:v><c:f>Other!$C$1</c:f></c:chart>"#
    );
}

#[test]
fn chart_series_rewriter_changes_only_selected_series_references() {
    let mut edits = std::collections::HashMap::new();
    edits.insert(
        1,
        vm::ChartSeriesEdit {
            name: None,
            categories: Some("Data & 2026!$A$2:$A$4".to_string()),
            values: Some("Data & 2026!$B$2:$B$4".to_string()),
            marker_symbol: None,
            marker_size: None,
            smooth: None,
            invert_if_negative: None,
            deleted: None,
            category_cache: None,
            value_cache: None,
        },
    );
    let source = concat!(
        "<c:chart><c:plotArea>",
        "<c:ser><c:idx val=\"0\"/><c:cat><c:strRef><c:f>Old!$A$1:$A$2</c:f></c:strRef></c:cat>",
        "<c:val><c:numRef><c:f>Old!$B$1:$B$2</c:f></c:numRef></c:val></c:ser>",
        "<c:ser><c:idx val=\"1\"/><c:cat><c:strRef><c:f>Old!$C$1:$C$2</c:f></c:strRef></c:cat>",
        "<c:val><c:numRef><c:f>Old!$D$1:$D$2</c:f></c:numRef></c:val></c:ser>",
        "</c:plotArea></c:chart>"
    );
    let actual = rewrite_chart_series_formulas(source, &edits).unwrap();
    assert!(actual.contains("Data &amp; 2026!$A$2:$A$4"));
    assert!(actual.contains("Data &amp; 2026!$B$2:$B$4"));
    assert!(actual.contains("Old!$A$1:$A$2"));
    assert!(actual.contains("Old!$B$1:$B$2"));
    assert!(!actual.contains("Old!$D$1:$D$2"));
}

#[test]
fn chart_series_line_color_rewriter_changes_only_selected_series() {
    let mut edits = std::collections::HashMap::new();
    edits.insert(1usize, "aBc123".to_string());
    let source = concat!(
        r#"<c:chart><c:plotArea><c:ser><c:spPr><a:ln><a:solidFill><a:srgbClr val="112233"/></a:solidFill></a:ln></c:spPr></c:ser>"#,
        r#"<c:ser><c:spPr><a:ln><a:solidFill><a:srgbClr val="445566"/></a:solidFill></a:ln></c:spPr></c:ser></c:plotArea></c:chart>"#,
    );
    let actual = rewrite_chart_series_line_colors(source, &edits).unwrap();
    assert!(actual.contains(r#"<a:srgbClr val="112233"/>"#));
    assert!(actual.contains(r#"<a:srgbClr val="aBc123"/>"#));
    assert!(!actual.contains(r#"<a:srgbClr val="445566"/>"#));
}

#[test]
fn chart_series_line_color_rewriter_rejects_unsupported_style() {
    let mut edits = std::collections::HashMap::new();
    edits.insert(0usize, "ABCDEF".to_string());
    let source = r#"<c:chart><c:ser><c:spPr><a:ln><a:solidFill><a:schemeClr val="accent1"/></a:solidFill></a:ln></c:spPr></c:ser></c:chart>"#;
    let error = rewrite_chart_series_line_colors(source, &edits).unwrap_err();
    assert!(error.contains("missing <a:srgbClr>"));
}

#[test]
fn chart_series_fill_color_rewriter_changes_only_selected_series() {
    let mut edits = std::collections::HashMap::new();
    edits.insert(1usize, "ABC123".to_string());
    let source = concat!(
        r#"<c:chart><c:plotArea><c:ser><c:spPr><a:solidFill><a:srgbClr val="112233"/></a:solidFill></c:spPr></c:ser>"#,
        r#"<c:ser><c:spPr><a:solidFill><a:srgbClr val="445566"/></a:solidFill></c:spPr></c:ser></c:plotArea></c:chart>"#,
    );
    let actual = rewrite_chart_series_fill_colors(source, &edits).unwrap();
    assert!(actual.contains(r#"<a:srgbClr val="112233"/>"#));
    assert!(actual.contains(r#"<a:srgbClr val="ABC123"/>"#));
    assert!(!actual.contains(r#"<a:srgbClr val="445566"/>"#));
}

#[test]
fn chart_series_fill_color_rewriter_rejects_theme_style() {
    let mut edits = std::collections::HashMap::new();
    edits.insert(0usize, "ABCDEF".to_string());
    let source = r#"<c:chart><c:ser><c:spPr><a:solidFill><a:schemeClr val="accent1"/></a:solidFill></c:spPr></c:ser></c:chart>"#;
    let error = rewrite_chart_series_fill_colors(source, &edits).unwrap_err();
    assert!(error.contains("missing <a:srgbClr>"));
}

#[test]
fn chart_series_name_rewriter_changes_only_selected_name_formula() {
    let mut edits = std::collections::HashMap::new();
    edits.insert(
        0,
        vm::ChartSeriesEdit {
            name: Some("Data & 2026!$B$1".to_string()),
            categories: None,
            values: None,
            marker_symbol: None,
            marker_size: None,
            smooth: None,
            invert_if_negative: None,
            deleted: None,
            category_cache: None,
            value_cache: None,
        },
    );
    let source = concat!(
        "<c:chart><c:plotArea>",
        "<c:ser><c:tx><c:strRef><c:f>Old!$A$1</c:f></c:strRef></c:tx>",
        "<c:cat><c:strRef><c:f>Old!$A$2</c:f></c:strRef></c:cat>",
        "<c:val><c:numRef><c:f>Old!$B$2</c:f></c:numRef></c:val></c:ser>",
        "</c:plotArea></c:chart>"
    );
    let actual = rewrite_chart_series_formulas(source, &edits).unwrap();
    assert!(actual.contains("<c:tx><c:strRef><c:f>Data &amp; 2026!$B$1</c:f>"));
    assert!(actual.contains("<c:f>Old!$A$2</c:f>"));
    assert!(actual.contains("<c:f>Old!$B$2</c:f>"));
}

#[test]
fn chart_series_marker_smooth_and_visibility_rewriter_changes_only_selected_attributes() {
    let mut edits = std::collections::HashMap::new();
    edits.insert(
        0,
        vm::ChartSeriesEdit {
            name: None,
            categories: None,
            values: None,
            marker_symbol: Some("diamond".to_string()),
            marker_size: Some(12),
            smooth: Some(true),
            invert_if_negative: Some(true),
            deleted: Some(true),
            category_cache: None,
            value_cache: None,
        },
    );
    let source = concat!(
        "<c:chart><c:plotArea>",
        "<c:ser><c:marker><c:symbol val=\"circle\"/><c:size val=\"6\"/></c:marker>",
        "<c:smooth val=\"0\"/>",
        "<c:invertIfNegative val=\"0\"/>",
        "<c:delete val=\"0\"/>",
        "<c:val><c:numRef><c:f>Sheet1!$A$1:$A$2</c:f></c:numRef></c:val></c:ser>",
        "</c:plotArea></c:chart>"
    );
    let actual = rewrite_chart_series_formulas(source, &edits).unwrap();
    assert!(actual.contains("<c:symbol val=\"diamond\"/>"));
    assert!(actual.contains("<c:size val=\"12\"/>"));
    assert!(actual.contains("<c:smooth val=\"1\"/>"));
    assert!(actual.contains("<c:invertIfNegative val=\"1\"/>"));
    assert!(actual.contains("<c:delete val=\"1\"/>"));
}

#[test]
fn chart_series_marker_rewriter_rejects_missing_marker() {
    let mut edits = std::collections::HashMap::new();
    edits.insert(
        0,
        vm::ChartSeriesEdit {
            name: None,
            categories: None,
            values: None,
            marker_symbol: Some("diamond".to_string()),
            marker_size: None,
            smooth: None,
            invert_if_negative: None,
            deleted: None,
            category_cache: None,
            value_cache: None,
        },
    );
    assert!(rewrite_chart_series_formulas("<c:chart><c:ser/></c:chart>", &edits).is_err());
}

#[test]
fn chart_series_rewriter_rejects_missing_series_or_reference() {
    let mut edits = std::collections::HashMap::new();
    edits.insert(
        2,
        vm::ChartSeriesEdit {
            name: None,
            categories: Some("Sheet1!$A$1".to_string()),
            values: None,
            marker_symbol: None,
            marker_size: None,
            smooth: None,
            invert_if_negative: None,
            deleted: None,
            category_cache: None,
            value_cache: None,
        },
    );
    assert!(rewrite_chart_series_formulas("<c:chart><c:ser></c:ser></c:chart>", &edits).is_err());
}

#[test]
fn chart_title_rewriter_changes_only_first_title_text_run() {
    let source = concat!(
        "<c:chart><c:title><c:tx><c:rich><a:p>",
        "<a:r><a:rPr lang=\"en-US\"/><a:t>Old &amp; title</a:t></a:r>",
        "<a:r><a:t>second run</a:t></a:r>",
        "</a:p></c:rich></c:tx></c:title>",
        "<c:plotArea><c:layout/></c:plotArea></c:chart>"
    );
    let actual = rewrite_chart_title(source, "New & title").unwrap();
    assert!(actual.contains("<a:t>New &amp; title</a:t>"));
    assert!(actual.contains("<a:t>second run</a:t>"));
    assert!(actual.contains("<c:plotArea><c:layout/></c:plotArea>"));
}

#[test]
fn xml_escape_keeps_carriage_returns_and_noncharacters_readable() {
    // A raw CR would come back as LF from any XML parser; U+FFFE/U+FFFF
    // are not allowed in XML at all.
    assert_eq!(xml_escape("a\rb"), "a&#13;b");
    assert_eq!(xml_escape("a\u{FFFE}b\u{FFFF}"), "a_xFFFE_b_xFFFF_");
    assert_eq!(xml_escape("\u{1}_x0041_\t\n"), "_x0001__x005F_x0041_\t\n");
    assert_eq!(xml_escape("plain"), "plain");
    assert_eq!(
        reader::decode_xstring(&reader::xml_unescape(&xml_escape("x\ry\u{FFFF}_x0041_"))),
        "x\ry\u{FFFF}_x0041_"
    );
}

#[test]
fn attribute_text_keeps_line_breaks_and_tabs() {
    assert_eq!(
        xml_attr_text_escape("line1\nline2\tx\r\"q\""),
        "line1&#10;line2&#9;x&#13;&quot;q&quot;"
    );
    assert_eq!(xml_attr_text_escape("plain"), "plain");
}

#[test]
fn chart_title_rewriter_rejects_missing_text() {
    assert!(rewrite_chart_title("<c:chart><c:title/></c:chart>", "x").is_err());
}

#[test]
fn chart_title_rewriter_adds_title_before_plot_area_when_missing() {
    let source = "<c:chart><c:plotArea><c:layout/></c:plotArea></c:chart>";
    let actual = rewrite_chart_title(source, "New & title").unwrap();
    assert!(actual.contains(
            "<c:title><c:tx><c:rich><a:bodyPr/><a:p><a:pPr><a:defRPr/></a:pPr><a:r><a:t>New &amp; title</a:t>"
        ));
    assert!(actual.contains("</c:title><c:plotArea><c:layout/></c:plotArea>"));
    assert_eq!(actual.matches("<c:title>").count(), 1);
}

#[test]
fn chart_title_renderer_escapes_text_and_uses_compatible_rich_text_shape() {
    let actual = render_chart_title("A < B & C > D");
    assert_eq!(
        actual,
        "<c:title><c:tx><c:rich><a:bodyPr/><a:p><a:pPr><a:defRPr/></a:pPr><a:r><a:t>A &lt; B &amp; C &gt; D</a:t></a:r></a:p></c:rich></c:tx></c:title>"
    );
}

#[test]
fn chart_numeric_cache_coerces_boolean_and_date_without_text() {
    assert_eq!(chart_numeric_cache_value(&Variant::Boolean(true)), "1");
    assert_eq!(chart_numeric_cache_value(&Variant::Boolean(false)), "0");
    assert_eq!(chart_numeric_cache_value(&Variant::Date(45351)), "45351");
    assert_eq!(chart_numeric_cache_value(&Variant::Str("text".into())), "");
}

#[test]
fn chart_legend_position_rewriter_changes_only_val() {
    let source = concat!(
        "<c:chart><c:legend><c:legendPos val=\"r\"/>",
        "<c:layout/><c:overlay val=\"0\"/></c:legend>",
        "<c:plotArea/></c:chart>"
    );
    let actual = rewrite_chart_legend_position(source, "b").unwrap();
    assert!(actual.contains("<c:legendPos val=\"b\"/>"));
    assert!(actual.contains("<c:layout/><c:overlay val=\"0\"/>"));
    assert!(actual.contains("<c:plotArea/>"));
}

#[test]
fn chart_legend_position_rewriter_adds_legend_before_plot_area_when_missing() {
    let actual = rewrite_chart_legend_position(
        "<c:chart><c:plotArea><c:layout/></c:plotArea></c:chart>",
        "b",
    )
    .unwrap();
    assert!(
        actual.contains("<c:legend><c:legendPos val=\"b\"/><c:layout/></c:legend><c:plotArea>")
    );
}

#[test]
fn chart_style_rewriter_updates_or_adds_style_without_touching_chart() {
    let existing = r#"<c:chartSpace><c:style val="2"/><c:chart><c:plotArea/></c:chart><c:extLst><x:keep/></c:extLst></c:chartSpace>"#;
    let updated = rewrite_chart_style(existing, 47).unwrap();
    assert!(updated.contains("<c:style val=\"47\"/>"));
    assert!(
        updated.contains("<c:plotArea/>") && updated.contains("<c:extLst><x:keep/></c:extLst>")
    );

    let missing = r#"<c:chartSpace><c:chart><c:plotArea/></c:chart></c:chartSpace>"#;
    assert_eq!(
        rewrite_chart_style(missing, 1).unwrap(),
        r#"<c:chartSpace><c:style val="1"/><c:chart><c:plotArea/></c:chart></c:chartSpace>"#
    );
}

#[test]
fn chart_style_rewriter_rejects_out_of_range_style() {
    assert!(rewrite_chart_style("<c:chartSpace/>", 0).is_err());
    assert!(rewrite_chart_style("<c:chartSpace/>", 49).is_err());
}

#[test]
fn chart_axis_title_rewriter_changes_only_selected_axis_title() {
    let source = concat!(
        "<c:chart><c:plotArea>",
        "<c:catAx><c:axId val=\"1\"/><c:title><c:tx><c:rich><a:t>Category</a:t></c:rich></c:tx></c:title></c:catAx>",
        "<c:valAx><c:axId val=\"2\"/><c:title><c:tx><c:rich><a:t>Value</a:t></c:rich></c:tx></c:title></c:valAx>",
        "</c:plotArea><c:legend/></c:chart>"
    );
    let mut edits = std::collections::HashMap::new();
    edits.insert(1usize, "Amount & total".to_string());
    let actual = rewrite_chart_axis_titles(source, &edits).unwrap();
    assert!(actual.contains("<a:t>Category</a:t>"));
    assert!(actual.contains("<a:t>Amount &amp; total</a:t>"));
    assert!(actual.contains("<c:legend/>") && actual.contains("<c:axId val=\"2\"/>"));
}

#[test]
fn chart_axis_title_rewriter_adds_missing_title_before_axis_tail() {
    let mut edits = std::collections::HashMap::new();
    edits.insert(0usize, "Axis & title".to_string());
    let actual = rewrite_chart_axis_titles(
            "<c:chart><c:plotArea><c:valAx><c:axId val=\"1\"/><c:crossAx val=\"2\"/></c:valAx></c:plotArea></c:chart>",
            &edits,
        )
        .unwrap();
    assert!(actual.contains("<c:title><c:tx><c:rich>") && actual.contains("Axis &amp; title"));
    assert!(
        actual.contains("</c:title><c:crossAx val=\"2\"/>")
            && actual.contains("<c:axId val=\"1\"/>")
    );
}

#[test]
fn chart_legend_overlay_rewriter_updates_or_adds_flag() {
    let source =
        r#"<c:chart><c:legend><c:legendPos val="r"/><c:layout/></c:legend><c:plotArea/></c:chart>"#;
    let actual = rewrite_chart_legend_overlay(source, true).unwrap();
    assert!(actual.contains("<c:layout/><c:overlay val=\"1\"/></c:legend>"));
    let actual = rewrite_chart_legend_overlay(&actual, false).unwrap();
    assert!(
        actual.contains("<c:overlay val=\"0\"/>") && actual.contains("<c:legendPos val=\"r\"/>")
    );
}

fn dlbls_body(xml: &str) -> &str {
    let open = xml.find("<c:dLbls>").unwrap() + "<c:dLbls>".len();
    let close = xml.find("</c:dLbls>").unwrap();
    &xml[open..close]
}

#[test]
fn chart_data_labels_rewriter_replaces_existing_show_value_child() {
    let source = r#"<c:chart><c:plotArea><c:dLbls><c:showLegendKey val="1"/><c:showVal val="0"/></c:dLbls></c:plotArea></c:chart>"#;
    let actual = rewrite_chart_data_labels_show_value(source, true).unwrap();
    assert_eq!(
        dlbls_body(&actual),
        r#"<c:showLegendKey val="1"/><c:showVal val="1"/>"#
    );
    let actual = rewrite_chart_data_labels_show_value(&actual, false).unwrap();
    assert_eq!(
        dlbls_body(&actual),
        r#"<c:showLegendKey val="1"/><c:showVal val="0"/>"#
    );
    // CT_DLbls has no attributes; the flag must never be written as one.
    assert!(actual.contains("<c:dLbls>"));
}

#[test]
fn chart_data_labels_rewriter_inserts_missing_flags_in_schema_order() {
    let source = r#"<c:chart><c:dLbls><c:numFmt formatCode="0" sourceLinked="0"/><c:txPr/><c:showVal val="1"/><c:showLeaderLines val="0"/><c:extLst/></c:dLbls></c:chart>"#;
    let mut actual = source.to_string();
    for flag in [
        "showLegendKey",
        "showPercent",
        "showCatName",
        "showBubbleSize",
        "showSerName",
    ] {
        actual = rewrite_chart_data_labels_flag(&actual, flag, true).unwrap();
    }
    actual = rewrite_chart_data_labels_position(&actual, "outEnd").unwrap();
    actual = rewrite_chart_data_labels_separator(&actual, "; ").unwrap();
    assert_eq!(
        dlbls_body(&actual),
        concat!(
            r#"<c:numFmt formatCode="0" sourceLinked="0"/><c:txPr/>"#,
            r#"<c:dLblPos val="outEnd"/>"#,
            r#"<c:showLegendKey val="1"/><c:showVal val="1"/><c:showCatName val="1"/>"#,
            r#"<c:showSerName val="1"/><c:showPercent val="1"/><c:showBubbleSize val="1"/>"#,
            r#"<c:separator>; </c:separator><c:showLeaderLines val="0"/><c:extLst/>"#,
        )
    );
}

#[test]
fn chart_data_labels_rewriter_leaves_per_point_labels_untouched() {
    let point = r#"<c:dLbl><c:idx val="2"/><c:showVal val="0"/><c:showCatName val="0"/></c:dLbl>"#;
    let source = format!(r#"<c:chart><c:dLbls>{point}<c:showVal val="0"/></c:dLbls></c:chart>"#);
    let actual = rewrite_chart_data_labels_show_value(&source, true).unwrap();
    assert_eq!(
        dlbls_body(&actual),
        format!(r#"{point}<c:showVal val="1"/>"#)
    );
    let actual = rewrite_chart_data_labels_flag(&actual, "showCatName", true).unwrap();
    assert_eq!(
        dlbls_body(&actual),
        format!(r#"{point}<c:showVal val="1"/><c:showCatName val="1"/>"#)
    );
}

#[test]
fn chart_data_labels_rewriter_expands_self_closing_dlbls() {
    let actual =
        rewrite_chart_data_labels_show_value("<c:chart><c:dLbls/></c:chart>", true).unwrap();
    assert_eq!(
        actual,
        r#"<c:chart><c:dLbls><c:showVal val="1"/></c:dLbls></c:chart>"#
    );
}

#[test]
fn chart_data_labels_rewriter_updates_or_adds_position() {
    let source =
        r#"<c:chart><c:dLbls><c:dLblPos val="inEnd"/><c:showVal val="1"/></c:dLbls></c:chart>"#;
    let actual = rewrite_chart_data_labels_position(source, "outEnd").unwrap();
    assert_eq!(
        dlbls_body(&actual),
        r#"<c:dLblPos val="outEnd"/><c:showVal val="1"/>"#
    );
    assert!(rewrite_chart_data_labels_position(source, "middle").is_err());
}

#[test]
fn chart_data_labels_rewriter_rejects_missing_element() {
    assert!(
        rewrite_chart_data_labels_show_value("<c:chart><c:plotArea/></c:chart>", true).is_err()
    );
}

#[test]
fn chart_data_labels_rewriter_updates_or_adds_number_format() {
    let source = r#"<c:chart><c:dLbls><c:numFmt formatCode="0.0" sourceLinked="1"/><c:showVal val="1"/></c:dLbls></c:chart>"#;
    let actual = rewrite_chart_data_labels_number_format(source, "0.00\"kg\"").unwrap();
    assert_eq!(
        dlbls_body(&actual),
        r#"<c:numFmt formatCode="0.00&quot;kg&quot;" sourceLinked="0"/><c:showVal val="1"/>"#
    );

    let source = r#"<c:chart><c:dLbls><c:showPercent val="1"/></c:dLbls></c:chart>"#;
    let actual = rewrite_chart_data_labels_number_format(source, "0.0%").unwrap();
    assert_eq!(
        dlbls_body(&actual),
        r#"<c:numFmt formatCode="0.0%" sourceLinked="0"/><c:showPercent val="1"/>"#
    );
    assert!(rewrite_chart_data_labels_number_format(source, "").is_err());
    assert!(rewrite_chart_data_labels_number_format(source, "bad\nformat").is_err());
}

#[test]
fn chart_data_labels_rewriter_updates_or_adds_separator() {
    let source = r#"<c:chart><c:dLbls><c:showVal val="1"/><c:separator>, </c:separator><c:showLeaderLines val="1"/></c:dLbls></c:chart>"#;
    let actual = rewrite_chart_data_labels_separator(source, " | ").unwrap();
    assert_eq!(
        dlbls_body(&actual),
        r#"<c:showVal val="1"/><c:separator> | </c:separator><c:showLeaderLines val="1"/>"#
    );

    let source = r#"<c:chart><c:dLbls></c:dLbls></c:chart>"#;
    let actual = rewrite_chart_data_labels_separator(source, "&").unwrap();
    assert_eq!(dlbls_body(&actual), "<c:separator>&amp;</c:separator>");
    assert!(rewrite_chart_data_labels_separator(source, "").is_err());
}

#[test]
fn chart_legend_overlay_rewriter_rejects_missing_legend() {
    assert!(rewrite_chart_legend_overlay("<c:chart><c:plotArea/></c:chart>", true).is_err());
}

#[test]
fn drawing_anchor_rewriter_changes_only_selected_cell_markers() {
    let mut edits = std::collections::HashMap::new();
    edits.insert(
        0,
        vm::DrawingAnchorEdit {
            from_row: 2,
            from_col: 3,
            to_row: 10,
            to_col: 12,
        },
    );
    let source = concat!(
        "<xdr:wsDr>",
        "<xdr:twoCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:colOff>7</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>8</xdr:rowOff></xdr:from>",
        "<xdr:pic>first</xdr:pic><xdr:to><xdr:col>1</xdr:col><xdr:colOff>9</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>10</xdr:rowOff></xdr:to></xdr:twoCellAnchor>",
        "<xdr:twoCellAnchor editAs=\"oneCell\"><xdr:from><xdr:col>4</xdr:col><xdr:colOff>11</xdr:colOff><xdr:row>5</xdr:row><xdr:rowOff>12</xdr:rowOff></xdr:from>",
        "<xdr:pic>second</xdr:pic><xdr:to><xdr:col>6</xdr:col><xdr:colOff>13</xdr:colOff><xdr:row>7</xdr:row><xdr:rowOff>14</xdr:rowOff></xdr:to></xdr:twoCellAnchor>",
        "</xdr:wsDr>"
    );
    let actual = rewrite_drawing_anchors(source, &edits).unwrap();
    assert!(
        actual.contains(
            "<xdr:from><xdr:col>2</xdr:col><xdr:colOff>7</xdr:colOff><xdr:row>1</xdr:row>"
        )
    );
    assert!(
        actual.contains(
            "<xdr:to><xdr:col>11</xdr:col><xdr:colOff>9</xdr:colOff><xdr:row>9</xdr:row>"
        )
    );
    assert!(actual.contains("<xdr:pic>first</xdr:pic>"));
    assert!(actual.contains("<xdr:col>4</xdr:col><xdr:colOff>11</xdr:colOff>"));
}

#[test]
fn drawing_anchor_rewriter_rejects_one_cell_only_anchor() {
    let mut edits = std::collections::HashMap::new();
    edits.insert(
        0,
        vm::DrawingAnchorEdit {
            from_row: 1,
            from_col: 1,
            to_row: 2,
            to_col: 2,
        },
    );
    assert!(rewrite_drawing_anchors("<xdr:wsDr><xdr:oneCellAnchor/></xdr:wsDr>", &edits).is_err());
}

#[test]
fn drawing_shape_name_rewriter_escapes_name_and_preserves_shape() {
    let mut edits = std::collections::HashMap::new();
    edits.insert(0usize, "Chart & preview".to_string());
    let source = r#"<xdr:wsDr><xdr:twoCellAnchor><xdr:from/><xdr:to/><xdr:sp><xdr:nvSpPr><xdr:cNvPr id="2" name="Old"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr/></xdr:sp></xdr:twoCellAnchor></xdr:wsDr>"#;
    let actual = rewrite_drawing_shape_attribute(source, &edits, "name").unwrap();
    assert!(actual.contains("name=\"Chart &amp; preview\""));
    assert!(actual.contains("<xdr:spPr/></xdr:sp>"));
    assert!(actual.contains("<xdr:from/><xdr:to/>"));
}

#[test]
fn drawing_shape_name_rewriter_rejects_missing_cnvpr() {
    let mut edits = std::collections::HashMap::new();
    edits.insert(0usize, "Shape".to_string());
    assert!(
        rewrite_drawing_shape_attribute(
            "<xdr:wsDr><xdr:twoCellAnchor><xdr:sp/></xdr:twoCellAnchor></xdr:wsDr>",
            &edits,
            "name"
        )
        .is_err()
    );
}

#[test]
fn drawing_shape_hidden_rewriter_adds_and_updates_flag() {
    let mut edits = std::collections::HashMap::new();
    edits.insert(0usize, "1".to_string());
    let source = r#"<xdr:wsDr><xdr:twoCellAnchor><xdr:from/><xdr:to/><xdr:sp><xdr:nvSpPr><xdr:cNvPr id="2" name="Shape"/></xdr:nvSpPr></xdr:sp></xdr:twoCellAnchor></xdr:wsDr>"#;
    let actual = rewrite_drawing_shape_attribute(source, &edits, "hidden").unwrap();
    assert!(actual.contains("name=\"Shape\" hidden=\"1\""));

    edits.insert(0, "0".to_string());
    let actual = rewrite_drawing_shape_attribute(&actual, &edits, "hidden").unwrap();
    assert!(actual.contains("hidden=\"0\""));
    assert!(actual.contains("<xdr:from/><xdr:to/>") && actual.contains("<xdr:sp>"));
}

#[test]
fn drawing_shape_rotation_rewriter_updates_only_selected_transform() {
    let mut edits = std::collections::HashMap::new();
    edits.insert(0usize, 45i32);
    let source = concat!(
        r#"<xdr:wsDr><xdr:twoCellAnchor><xdr:sp><xdr:spPr><a:xfrm rot="0"><a:off x="0" y="0"/></a:xfrm></xdr:spPr></xdr:sp></xdr:twoCellAnchor>"#,
        r#"<xdr:twoCellAnchor><xdr:sp><xdr:spPr><a:xfrm rot="1200000"><a:off x="1" y="1"/></a:xfrm></xdr:spPr></xdr:sp></xdr:twoCellAnchor></xdr:wsDr>"#,
    );
    let actual = rewrite_drawing_shape_rotation(source, &edits).unwrap();
    assert!(actual.contains(r#"<a:xfrm rot="2700000">"#));
    assert!(actual.contains(r#"<a:xfrm rot="1200000">"#));
    assert!(actual.contains(r#"<a:off x="0" y="0"/>"#));
}

#[test]
fn drawing_shape_rotation_rewriter_rejects_a_missing_transform() {
    let mut edits = std::collections::HashMap::new();
    edits.insert(0usize, 90i32);
    assert!(
        rewrite_drawing_shape_rotation(
            "<xdr:wsDr><xdr:twoCellAnchor><xdr:sp/></xdr:twoCellAnchor></xdr:wsDr>",
            &edits
        )
        .is_err()
    );
}

#[test]
fn drawing_shape_flip_rewriter_updates_only_selected_transform() {
    let mut edits = std::collections::HashMap::new();
    edits.insert(0usize, (Some(true), Some(false)));
    let source = concat!(
        r#"<xdr:wsDr><xdr:twoCellAnchor><xdr:sp><xdr:spPr><a:xfrm rot="0" flipH="0"><a:off x="0" y="0"/></a:xfrm></xdr:spPr></xdr:sp></xdr:twoCellAnchor>"#,
        r#"<xdr:twoCellAnchor><xdr:sp><xdr:spPr><a:xfrm rot="1200000" flipV="1"><a:off x="1" y="1"/></a:xfrm></xdr:spPr></xdr:sp></xdr:twoCellAnchor></xdr:wsDr>"#,
    );
    let actual = rewrite_drawing_shape_flip(source, &edits).unwrap();
    assert!(actual.contains(r#"<a:xfrm rot="0" flipH="1" flipV="0">"#));
    assert!(actual.contains(r#"<a:xfrm rot="1200000" flipV="1">"#));
    assert!(actual.contains(r#"<a:off x="0" y="0"/>"#));
}

#[test]
fn drawing_shape_flip_rewriter_adds_missing_attributes() {
    let mut edits = std::collections::HashMap::new();
    edits.insert(0usize, (None, Some(true)));
    let source = r#"<xdr:wsDr><xdr:oneCellAnchor><xdr:sp><xdr:spPr><a:xfrm><a:off x="0" y="0"/></a:xfrm></xdr:spPr></xdr:sp></xdr:oneCellAnchor></xdr:wsDr>"#;
    let actual = rewrite_drawing_shape_flip(source, &edits).unwrap();
    assert!(actual.contains(r#"<a:xfrm flipV="1">"#));
    assert!(!actual.contains("flipH="));
}

#[test]
fn drawing_shape_flip_rewriter_rejects_a_missing_transform() {
    let mut edits = std::collections::HashMap::new();
    edits.insert(0usize, (Some(false), None));
    assert!(
        rewrite_drawing_shape_flip(
            "<xdr:wsDr><xdr:absoluteAnchor><xdr:sp/></xdr:absoluteAnchor></xdr:wsDr>",
            &edits
        )
        .is_err()
    );
}

#[test]
fn drawing_shape_geometry_rewriter_updates_only_selected_anchor() {
    let mut edits = std::collections::HashMap::new();
    edits.insert(1usize, "roundRect".to_string());
    let source = concat!(
        r#"<xdr:wsDr><xdr:twoCellAnchor><xdr:sp><xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:sp></xdr:twoCellAnchor>"#,
        r#"<xdr:oneCellAnchor><xdr:sp><xdr:spPr><a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom></xdr:spPr></xdr:sp></xdr:oneCellAnchor></xdr:wsDr>"#,
    );
    let actual = rewrite_drawing_shape_geometry(source, &edits).unwrap();
    assert!(actual.contains(r#"<a:prstGeom prst="rect">"#));
    assert!(actual.contains(r#"<a:prstGeom prst="roundRect">"#));
    assert!(!actual.contains(r#"<a:prstGeom prst="ellipse">"#));
}

#[test]
fn drawing_shape_geometry_rewriter_rejects_missing_geometry() {
    let mut edits = std::collections::HashMap::new();
    edits.insert(0usize, "rect".to_string());
    assert!(
        rewrite_drawing_shape_geometry(
            "<xdr:wsDr><xdr:twoCellAnchor><xdr:sp/></xdr:twoCellAnchor></xdr:wsDr>",
            &edits
        )
        .is_err()
    );
}

#[test]
fn drawing_shape_fill_rewriter_updates_rgb_and_preserves_shape_content() {
    let mut edits = std::collections::HashMap::new();
    edits.insert(0usize, "FF112233".to_string());
    let source = r#"<xdr:wsDr><xdr:twoCellAnchor><xdr:sp><xdr:spPr><a:solidFill><a:srgbClr val="000000"/></a:solidFill><a:ln/></xdr:spPr><xdr:txBody>text</xdr:txBody></xdr:sp></xdr:twoCellAnchor></xdr:wsDr>"#;
    let actual = rewrite_drawing_shape_fill(source, &edits).unwrap();
    assert!(actual.contains(r#"<a:srgbClr val="112233"/>"#));
    assert!(actual.contains("<a:ln/>") && actual.contains("<xdr:txBody>text</xdr:txBody>"));
}

#[test]
fn drawing_shape_fill_rewriter_adds_a_solid_fill_when_missing() {
    let mut edits = std::collections::HashMap::new();
    edits.insert(0usize, "80112233".to_string());
    let source = r#"<xdr:wsDr><xdr:oneCellAnchor><xdr:sp><xdr:spPr><a:ln/></xdr:spPr></xdr:sp></xdr:oneCellAnchor></xdr:wsDr>"#;
    let actual = rewrite_drawing_shape_fill(source, &edits).unwrap();
    assert!(actual.contains(r#"<a:solidFill><a:srgbClr val="112233"/></a:solidFill>"#));
    assert!(actual.contains("<a:ln/>") && actual.contains("<xdr:spPr>"));
}

#[test]
fn drawing_shape_line_rewriter_updates_only_existing_line_color() {
    let mut edits = std::collections::HashMap::new();
    edits.insert(0usize, "FF445566".to_string());
    let source = concat!(
        r#"<xdr:wsDr><xdr:twoCellAnchor><xdr:sp><xdr:spPr><a:ln w="12700"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln></xdr:spPr></xdr:sp></xdr:twoCellAnchor>"#,
        r#"<xdr:twoCellAnchor><xdr:sp><xdr:spPr><a:ln><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:ln></xdr:spPr></xdr:sp></xdr:twoCellAnchor></xdr:wsDr>"#,
    );
    let actual = rewrite_drawing_shape_line_color(source, &edits).unwrap();
    assert!(actual.contains(r#"<a:ln w="12700"><a:solidFill><a:srgbClr val="445566"/>"#));
    assert!(actual.contains(r#"<a:srgbClr val="FFFFFF"/>"#));
}

#[test]
fn drawing_shape_line_width_rewriter_updates_only_selected_line() {
    let mut edits = std::collections::HashMap::new();
    edits.insert(0usize, 25400u32);
    let source = concat!(
        r#"<xdr:wsDr><xdr:twoCellAnchor><xdr:sp><xdr:spPr><a:ln w="12700"><a:solidFill/></a:ln></xdr:spPr></xdr:sp></xdr:twoCellAnchor>"#,
        r#"<xdr:twoCellAnchor><xdr:sp><xdr:spPr><a:ln w="38100"/></xdr:spPr></xdr:sp></xdr:twoCellAnchor></xdr:wsDr>"#,
    );
    let actual = rewrite_drawing_shape_line_width(source, &edits).unwrap();
    assert!(actual.contains(r#"<a:ln w="25400"><a:solidFill/>"#));
    assert!(actual.contains(r#"<a:ln w="38100"/>"#));
}

#[test]
fn drawing_shape_line_dash_rewriter_updates_only_selected_line() {
    let mut edits = std::collections::HashMap::new();
    edits.insert(0usize, "lgDashDot".to_string());
    let source = concat!(
        r#"<xdr:wsDr><xdr:twoCellAnchor><xdr:sp><xdr:spPr><a:ln><a:prstDash val="solid"/></a:ln></xdr:spPr></xdr:sp></xdr:twoCellAnchor>"#,
        r#"<xdr:twoCellAnchor><xdr:sp><xdr:spPr><a:ln><a:prstDash val="dot"/></a:ln></xdr:spPr></xdr:sp></xdr:twoCellAnchor></xdr:wsDr>"#,
    );
    let actual = rewrite_drawing_shape_line_dash(source, &edits).unwrap();
    assert!(actual.contains(r#"<a:prstDash val="lgDashDot"/>"#));
    assert!(actual.contains(r#"<a:prstDash val="dot"/>"#));
}

#[test]
fn drawing_shape_line_dash_edit_survives_xlsx_save() {
    use std::io::{Cursor, Read, Write};
    use zip::write::ZipWriter;

    let mut zip = ZipWriter::new(Cursor::new(Vec::<u8>::new()));
    let add = |zip: &mut ZipWriter<Cursor<Vec<u8>>>, name: &str, body: &str| {
        zip.start_file(name, zip::write::SimpleFileOptions::default())
            .unwrap();
        zip.write_all(body.as_bytes()).unwrap();
    };
    add(
        &mut zip,
        "[Content_Types].xml",
        r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/></Types>"#,
    );
    add(
        &mut zip,
        "_rels/.rels",
        r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>"#,
    );
    add(
        &mut zip,
        "xl/workbook.xml",
        r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>"#,
    );
    add(
        &mut zip,
        "xl/_rels/workbook.xml.rels",
        r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#,
    );
    add(
        &mut zip,
        "xl/worksheets/sheet1.xml",
        r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheetData/><drawing r:id="rId1"/></worksheet>"#,
    );
    add(
        &mut zip,
        "xl/worksheets/_rels/sheet1.xml.rels",
        r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/></Relationships>"#,
    );
    add(
        &mut zip,
        "xl/drawings/drawing1.xml",
        r#"<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><xdr:twoCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:row>0</xdr:row></xdr:from><xdr:sp><xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:ln><a:prstDash val="solid"/></a:ln></xdr:spPr><xdr:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>Old</a:t></a:r><a:r><a:rPr lang="en-US"/><a:t>Keep</a:t></a:r></a:p></xdr:txBody></xdr:sp><xdr:to><xdr:col>1</xdr:col><xdr:row>1</xdr:row></xdr:to></xdr:twoCellAnchor></xdr:wsDr>"#,
    );
    let directory = std::env::temp_dir().join(format!(
        "elixcee-line-dash-save-test-{}",
        std::process::id()
    ));
    std::fs::create_dir_all(&directory).unwrap();
    let source = directory.join("source.xlsx");
    let output = directory.join("output.xlsx");
    std::fs::write(&source, zip.finish().unwrap().into_inner()).unwrap();

    let mut vm = Vm::new();
    vm.load_workbook_file(source.to_str().unwrap()).unwrap();
    vm.set_drawing_shape_line_dash("xl/drawings/drawing1.xml", 0, "lgDashDot")
        .unwrap();
    vm.set_drawing_shape_geometry("xl/drawings/drawing1.xml", 0, "roundRect")
        .unwrap();
    vm.set_drawing_shape_text("xl/drawings/drawing1.xml", 0, "Updated & text")
        .unwrap();
    vm.set_drawing_shape_text_run("xl/drawings/drawing1.xml", 0, 1, "Second & text")
        .unwrap();
    save_workbook(&vm, output.to_str().unwrap()).unwrap();

    let file = std::fs::File::open(output).unwrap();
    let mut archive = zip::ZipArchive::new(file).unwrap();
    let mut drawing = String::new();
    archive
        .by_name("xl/drawings/drawing1.xml")
        .unwrap()
        .read_to_string(&mut drawing)
        .unwrap();
    assert!(drawing.contains(r#"<a:prstDash val="lgDashDot"/>"#));
    assert!(drawing.contains(r#"<a:prstGeom prst="roundRect">"#));
    assert!(drawing.contains("<a:t>Updated &amp; text</a:t>"));
    assert!(drawing.contains("<a:t>Second &amp; text</a:t>"));
    let _ = std::fs::remove_dir_all(directory);
}

#[test]
fn drawing_shape_text_rewriter_escapes_first_run_and_preserves_other_runs() {
    let mut edits = std::collections::HashMap::new();
    edits.insert(0, "Updated & text".to_string());
    let source = concat!(
        "<xdr:wsDr><xdr:twoCellAnchor><xdr:sp><xdr:txBody>",
        "<a:p><a:r><a:t>Old</a:t></a:r><a:r><a:t>Keep</a:t></a:r></a:p>",
        "</xdr:txBody></xdr:sp></xdr:twoCellAnchor></xdr:wsDr>"
    );
    let actual = rewrite_drawing_shape_text(source, &edits).unwrap();
    assert!(actual.contains("<a:t>Updated &amp; text</a:t>"));
    assert!(actual.contains("<a:t>Keep</a:t>"));
}

#[test]
fn drawing_shape_text_run_rewriter_updates_selected_run_only() {
    let mut edits = std::collections::HashMap::new();
    edits.insert((0, 1), "Second & text".to_string());
    let source = concat!(
        "<xdr:wsDr><xdr:twoCellAnchor><xdr:sp><xdr:txBody>",
        "<a:p><a:r><a:t>First</a:t></a:r><a:r><a:t>Second</a:t></a:r>",
        "</xdr:txBody></xdr:sp></xdr:twoCellAnchor></xdr:wsDr>"
    );
    let actual = rewrite_drawing_shape_text_runs(source, &edits).unwrap();
    assert!(actual.contains("<a:t>First</a:t>"));
    assert!(actual.contains("<a:t>Second &amp; text</a:t>"));
}

#[test]
fn chart_series_cache_rewriter_preserves_formula_and_replaces_points() {
    let mut edits = std::collections::HashMap::new();
    edits.insert(
        0,
        vm::ChartSeriesEdit {
            name: None,
            categories: None,
            values: None,
            marker_symbol: None,
            marker_size: None,
            smooth: None,
            invert_if_negative: None,
            deleted: None,
            category_cache: Some(vec!["Jan & Feb".to_string(), "Mar".to_string()]),
            value_cache: Some(vec!["10".to_string(), "20.5".to_string()]),
        },
    );
    let source = concat!(
        "<c:chart><c:ser><c:cat><c:strRef><c:f>Sheet1!$A$1:$A$2</c:f>",
        "<c:strCache><c:pt idx=\"0\"><c:v>old</c:v></c:pt></c:strCache>",
        "</c:strRef></c:cat><c:val><c:numRef><c:f>Sheet1!$B$1:$B$2</c:f>",
        "<c:numCache><c:formatCode>General</c:formatCode><c:ptCount val=\"1\"/>",
        "<c:pt idx=\"0\"><c:v>1</c:v></c:pt></c:numCache></c:numRef>",
        "</c:val></c:ser></c:chart>"
    );
    let actual = rewrite_chart_series_caches(source, &edits).unwrap();
    assert!(actual.contains("<c:f>Sheet1!$A$1:$A$2</c:f>"));
    assert!(actual.contains("<c:ptCount val=\"2\"/>"));
    assert!(actual.contains("<c:v>Jan &amp; Feb</c:v>"));
    assert!(actual.contains("<c:v>20.5</c:v>"));
    assert!(actual.contains("<c:formatCode>General</c:formatCode>"));
}

#[test]
fn chart_series_cache_rewriter_creates_missing_numeric_cache() {
    let mut edits = std::collections::HashMap::new();
    edits.insert(
        0,
        vm::ChartSeriesEdit {
            name: None,
            categories: None,
            values: None,
            marker_symbol: None,
            marker_size: None,
            smooth: None,
            invert_if_negative: None,
            deleted: None,
            category_cache: None,
            value_cache: Some(vec!["1".to_string()]),
        },
    );
    let actual = rewrite_chart_series_caches(
        "<c:chart><c:ser><c:val><c:numRef><c:f>A1</c:f></c:numRef></c:val></c:ser></c:chart>",
        &edits,
    )
    .unwrap();
    assert!(actual.contains(
        "<c:numCache><c:ptCount val=\"1\"/><c:pt idx=\"0\"><c:v>1</c:v></c:pt></c:numCache>"
    ));
    assert!(actual.contains("<c:f>A1</c:f>"));
}

#[test]
fn chart_series_cache_rewriter_expands_empty_self_closing_cache() {
    let mut edits = std::collections::HashMap::new();
    edits.insert(
        0,
        vm::ChartSeriesEdit {
            name: None,
            categories: None,
            values: None,
            marker_symbol: None,
            marker_size: None,
            smooth: None,
            invert_if_negative: None,
            deleted: None,
            category_cache: None,
            value_cache: Some(vec!["3.5".to_string()]),
        },
    );
    let source = concat!(
        "<c:chart><c:ser><c:val><c:numRef><c:f>A1</c:f>",
        "<c:numCache formatCode=\"0.0\"/></c:numRef></c:val></c:ser></c:chart>"
    );
    let actual = rewrite_chart_series_caches(source, &edits).unwrap();
    assert!(actual.contains(
            "<c:numCache formatCode=\"0.0\"><c:ptCount val=\"1\"/><c:pt idx=\"0\"><c:v>3.5</c:v></c:pt></c:numCache>"
        ));
}

#[test]
fn drawing_shape_name_rewriter_supports_all_anchor_kinds() {
    let mut edits = std::collections::HashMap::new();
    edits.insert(1usize, "Absolute & shape".to_string());
    let source = concat!(
        "<xdr:wsDr>",
        "<xdr:oneCellAnchor><xdr:pic><xdr:nvPicPr><xdr:cNvPr id=\"1\" name=\"One\"/></xdr:nvPicPr></xdr:pic></xdr:oneCellAnchor>",
        "<xdr:absoluteAnchor><xdr:sp><xdr:nvSpPr><xdr:cNvPr id=\"2\" name=\"Old\"/></xdr:nvSpPr></xdr:sp></xdr:absoluteAnchor>",
        "</xdr:wsDr>"
    );
    let actual = rewrite_drawing_shape_attribute(source, &edits, "name").unwrap();
    assert!(actual.contains("name=\"One\""));
    assert!(actual.contains("name=\"Absolute &amp; shape\""));
}

#[test]
fn drawing_shape_description_rewriter_adds_optional_attribute() {
    let mut edits = std::collections::HashMap::new();
    edits.insert(0usize, "Accessible & clear".to_string());
    let source = r#"<xdr:wsDr><xdr:oneCellAnchor><xdr:sp><xdr:nvSpPr><xdr:cNvPr id="1" name="Shape"/></xdr:nvSpPr></xdr:sp></xdr:oneCellAnchor></xdr:wsDr>"#;
    let actual = rewrite_drawing_shape_attribute(source, &edits, "descr").unwrap();
    assert!(actual.contains("name=\"Shape\" descr=\"Accessible &amp; clear\""));
}

#[test]
fn drawing_shape_title_rewriter_adds_optional_attribute() {
    let mut edits = std::collections::HashMap::new();
    edits.insert(0usize, "Preview & title".to_string());
    let source = r#"<xdr:wsDr><xdr:absoluteAnchor><xdr:sp><xdr:nvSpPr><xdr:cNvPr id="1" name="Shape"/></xdr:nvSpPr></xdr:sp></xdr:absoluteAnchor></xdr:wsDr>"#;
    let actual = rewrite_drawing_shape_attribute(source, &edits, "title").unwrap();
    assert!(actual.contains("title=\"Preview &amp; title\""));
    assert!(actual.contains("name=\"Shape\""));
}

#[test]
fn pivot_cache_rewriter_changes_only_worksheet_source_sheet() {
    let mut renames = std::collections::HashMap::new();
    renames.insert("sheet1".to_string(), "Data & 2026".to_string());
    let source = r#"<pivotCacheDefinition><cacheSource><worksheetSource ref="A1:B2" sheet="Sheet1"/></cacheSource><extLst><x:note sheet="Sheet1"/></extLst></pivotCacheDefinition>"#;
    let actual = rewrite_pivot_cache_sheet_refs(source, &renames).unwrap();
    assert_eq!(
        actual,
        r#"<pivotCacheDefinition><cacheSource><worksheetSource ref="A1:B2" sheet="Data &amp; 2026"/></cacheSource><extLst><x:note sheet="Sheet1"/></extLst></pivotCacheDefinition>"#
    );
}

#[test]
fn pivot_source_rewriter_changes_only_selected_source_attributes() {
    let edit = vm::PivotWorksheetSourceEdit {
        sheet: Some("Data & 2026".to_string()),
        reference: Some("A1:C3".to_string()),
        refresh_on_load: None,
        field_captions: std::collections::HashMap::new(),
    };
    let source = r#"<pivotCacheDefinition><cacheSource><worksheetSource ref="A1:B2" sheet="Sheet1"/></cacheSource><extLst><x:note sheet="Sheet1"/></extLst></pivotCacheDefinition>"#;
    let actual = rewrite_pivot_worksheet_source(source, &edit).unwrap();
    assert_eq!(
        actual,
        r#"<pivotCacheDefinition><cacheSource><worksheetSource ref="A1:C3" sheet="Data &amp; 2026"/></cacheSource><extLst><x:note sheet="Sheet1"/></extLst></pivotCacheDefinition>"#
    );
}

#[test]
fn pivot_source_rewriter_rejects_missing_worksheet_source() {
    let edit = vm::PivotWorksheetSourceEdit {
        sheet: Some("Sheet1".to_string()),
        reference: None,
        refresh_on_load: None,
        field_captions: std::collections::HashMap::new(),
    };
    assert!(rewrite_pivot_worksheet_source("<cacheSource/>", &edit).is_err());
}

#[test]
fn pivot_refresh_on_load_rewriter_updates_or_adds_root_attribute() {
    let source = r#"<pivotCacheDefinition cacheId="7"><cacheSource/></pivotCacheDefinition>"#;
    assert_eq!(
        rewrite_pivot_cache_refresh_on_load(source, true).unwrap(),
        r#"<pivotCacheDefinition cacheId="7" refreshOnLoad="1"><cacheSource/></pivotCacheDefinition>"#
    );
    let existing =
        r#"<pivotCacheDefinition refreshOnLoad="1"><cacheSource/></pivotCacheDefinition>"#;
    assert_eq!(
        rewrite_pivot_cache_refresh_on_load(existing, false).unwrap(),
        r#"<pivotCacheDefinition refreshOnLoad="0"><cacheSource/></pivotCacheDefinition>"#
    );
}

#[test]
fn pivot_refresh_on_load_rewriter_rejects_missing_root() {
    assert!(rewrite_pivot_cache_refresh_on_load("<cacheSource/>", true).is_err());
}

#[test]
fn pivot_cache_field_caption_rewriter_preserves_children() {
    let mut edits = std::collections::HashMap::new();
    edits.insert(1usize, "Amount & total".to_string());
    let source = r#"<pivotCacheDefinition><cacheFields count="2"><cacheField name="Region"><sharedItems/></cacheField><cacheField name="Amount"><sharedItems count="2"/></cacheField></cacheFields><extLst><x:keep/></extLst></pivotCacheDefinition>"#;
    let actual = rewrite_pivot_cache_field_captions(source, &edits).unwrap();
    assert!(actual.contains(
        "<cacheField name=\"Amount &amp; total\"><sharedItems count=\"2\"/></cacheField>"
    ));
    assert!(actual.contains("name=\"Region\""));
    assert!(actual.contains("<extLst><x:keep/></extLst>"));
}

#[test]
fn pivot_cache_field_caption_rewriter_rejects_missing_field() {
    let mut edits = std::collections::HashMap::new();
    edits.insert(0usize, "Region".to_string());
    assert!(
        rewrite_pivot_cache_field_captions(
            "<pivotCacheDefinition><cacheFields/></pivotCacheDefinition>",
            &edits
        )
        .is_err()
    );
}

#[cfg(feature = "python")]
#[test]
fn pyvm_reuses_the_parsed_program_only_for_identical_source() {
    let source = "Sub Main()\n    Cells(1, 1).Value = 1\nEnd Sub\n";
    let replacement = "Sub Main()\n    Cells(1, 1).Value = 2\nEnd Sub\n";
    let mut vm = PyVm::new("skip", None, "en-US").unwrap();

    vm.run(source, "Main", None).unwrap();
    assert_eq!(vm.program_parse_count, 1);

    vm.run(source, "Main", None).unwrap();
    assert_eq!(vm.program_parse_count, 1);

    vm.run(replacement, "Main", None).unwrap();
    assert_eq!(vm.program_parse_count, 2);
    assert_eq!(vm.inner.get_cell(1, 1), Variant::Integer(2));
}

#[cfg(feature = "python")]
#[test]
fn pyvm_exposes_a_stable_termination_class_without_changing_python_errors() {
    let mut vm = PyVm::new("skip", None, "en-US").unwrap();
    assert_eq!(vm.last_termination_class(), None);

    vm.run(
        "Sub Main()\n    Cells(1, 1).Value = 7\nEnd Sub\n",
        "Main",
        None,
    )
    .unwrap();
    assert_eq!(vm.last_termination_class(), Some("success".to_owned()));

    let error = vm.run(
        "Sub Main()\n    Cells(1, 1).Value = missing\nEnd Sub\n",
        "Main",
        None,
    );
    assert!(error.is_err());
    assert_eq!(
        vm.last_termination_class(),
        Some("runtime_error".to_owned())
    );

    let syntax_error = vm.run("Sub Main(\n", "Main", None);
    assert!(syntax_error.is_err());
    assert_eq!(vm.last_termination_class(), Some("parse_error".to_owned()));
}

#[cfg(feature = "python")]
#[test]
fn pyvm_fork_isolates_workbook_state() {
    let mut original = PyVm::new("skip", None, "en-US").unwrap();
    original.inner.cells_mut().insert(
        (1, 1),
        CellContent {
            formula: None,
            value: Variant::Integer(10),
        },
    );

    let mut fork = original.fork();
    fork.inner.cells_mut().insert(
        (1, 1),
        CellContent {
            formula: None,
            value: Variant::Integer(20),
        },
    );

    assert_eq!(original.inner.get_cell(1, 1), Variant::Integer(10));
    assert_eq!(fork.inner.get_cell(1, 1), Variant::Integer(20));
}

#[cfg(feature = "python")]
#[test]
fn pyvm_run_and_save_is_transactional_on_macro_failure() {
    let directory =
        std::env::temp_dir().join(format!("elixcee-pyvm-run-and-save-{}", std::process::id()));
    std::fs::create_dir_all(&directory).unwrap();
    let output = directory.join("output.xlsx");
    std::fs::write(&output, b"sentinel").unwrap();

    let mut vm = PyVm::new("skip", None, "en-US").unwrap();
    let result = vm.run_and_save(
        "Sub Main()\n    Cells(1,1).Value = 99\n    Err.Raise 5\nEnd Sub\n",
        "Main",
        output.to_str().unwrap(),
        None,
        false,
    );

    assert!(result.is_err());
    assert_eq!(std::fs::read(&output).unwrap(), b"sentinel");
    assert_eq!(vm.inner.get_cell(1, 1), Variant::Empty);
    let _ = std::fs::remove_dir_all(directory);
}

#[cfg(feature = "python")]
#[test]
fn pyvm_run_and_save_cancellation_keeps_caller_and_destination_clean() {
    const CASES: usize = 100;
    let directory = std::env::temp_dir().join(format!(
        "elixcee-pyvm-run-and-save-cancel-{}",
        std::process::id()
    ));
    std::fs::create_dir_all(&directory).unwrap();
    let cancellation = std::sync::Arc::new(std::sync::atomic::AtomicBool::new(true));
    let mut vm = PyVm::new("skip", None, "en-US").unwrap();
    vm.inner.set_cancellation(Some(cancellation));

    for case in 0..CASES {
        let output = directory.join(format!("output-{case}.xlsx"));
        let sentinel = format!("sentinel {case}");
        std::fs::write(&output, sentinel.as_bytes()).unwrap();
        let result = vm.run_and_save(
            "Sub Main()\n    Cells(1,1).Value = 99\nEnd Sub\n",
            "Main",
            output.to_str().unwrap(),
            None,
            false,
        );
        assert!(result.is_err(), "case={case} should be canceled");
        assert_eq!(
            std::fs::read(&output).unwrap(),
            sentinel.as_bytes(),
            "case={case}"
        );
        assert_eq!(vm.inner.get_cell(1, 1), Variant::Empty, "case={case}");
    }

    let mut independent = PyVm::new("skip", None, "en-US").unwrap();
    independent
        .run(
            "Sub Main()\n    Cells(1,1).Value = 7\nEnd Sub\n",
            "Main",
            None,
        )
        .unwrap();
    assert_eq!(independent.inner.get_cell(1, 1), Variant::Integer(7));
    let _ = std::fs::remove_dir_all(directory);
}

#[test]
// 3.14 is an arbitrary decimal test value for the save/load round trip, not π.
#[allow(clippy::approx_constant)]
fn test_save_workbook_roundtrip() {
    let mut vm = Vm::new();
    vm.cells_mut().insert(
        (1, 1),
        CellContent {
            formula: None,
            value: Variant::Integer(42),
        },
    );
    vm.cells_mut().insert(
        (2, 1),
        CellContent {
            formula: None,
            value: Variant::Str("hello".into()),
        },
    );
    vm.cells_mut().insert(
        (3, 1),
        CellContent {
            formula: None,
            value: Variant::Float(3.14),
        },
    );
    vm.cells_mut().insert(
        (4, 1),
        CellContent {
            formula: None,
            value: Variant::Boolean(true),
        },
    );

    let path = "/tmp/elixcee_test_roundtrip.xlsx";
    save_workbook_impl(&vm, path).expect("save should succeed");

    // Reload with calamine and verify
    let mut wb: Xlsx<_> = open_workbook(path).expect("open should succeed");
    let range = wb.worksheet_range("sheet1").expect("sheet1 should exist");
    let cells: Vec<_> = range.cells().collect();
    assert!(!cells.is_empty(), "saved file should have cells");
}

#[test]
fn verified_save_requires_a_reader_roundtrip_before_publish() {
    let suffix = std::process::id();
    let path = std::env::temp_dir().join(format!("elixcee-verified-save-{suffix}.xlsx"));
    let mut vm = Vm::new();
    vm.cells_mut().insert(
        (1, 1),
        CellContent {
            formula: None,
            value: Variant::Str("verified".into()),
        },
    );

    save_workbook_verified_impl(&vm, path.to_str().unwrap()).unwrap();
    let mut verifier = Vm::new();
    verifier.load_workbook_file(path.to_str().unwrap()).unwrap();
    assert_eq!(verifier.get_cell(1, 1), Variant::Str("verified".into()));
    let _ = std::fs::remove_file(path);
}

#[test]
fn canceled_save_does_not_publish_or_leave_a_temporary_output() {
    let suffix = std::process::id();
    let path = std::env::temp_dir().join(format!("elixcee-canceled-save-{suffix}.xlsx"));
    std::fs::write(&path, b"sentinel").unwrap();
    let cancellation = std::sync::Arc::new(std::sync::atomic::AtomicBool::new(true));
    let mut vm = Vm::new();
    vm.set_cancellation(Some(cancellation));

    let result = save_workbook_impl(&vm, path.to_str().unwrap());

    assert_eq!(
        result,
        Err("CANCELED: workbook save was canceled".to_string())
    );
    assert_eq!(std::fs::read(&path).unwrap(), b"sentinel");
    let temporary_prefix = format!(
        ".elixcee-canceled-save-{suffix}.xlsx.elixcee-tmp-{}-",
        std::process::id()
    );
    assert!(
        !std::fs::read_dir(std::env::temp_dir())
            .unwrap()
            .flatten()
            .any(|entry| entry
                .file_name()
                .to_string_lossy()
                .starts_with(&temporary_prefix))
    );
    let _ = std::fs::remove_file(path);
}

#[test]
fn cancellable_writer_stops_when_cancellation_arrives_during_a_write() {
    use std::io::Write;
    use std::sync::Arc;
    use std::sync::atomic::{AtomicBool, Ordering};

    struct FlipWriter {
        cancellation: Arc<AtomicBool>,
        bytes: Vec<u8>,
    }

    impl Write for FlipWriter {
        fn write(&mut self, bytes: &[u8]) -> std::io::Result<usize> {
            self.bytes.extend_from_slice(bytes);
            self.cancellation.store(true, Ordering::Relaxed);
            Ok(bytes.len())
        }

        fn flush(&mut self) -> std::io::Result<()> {
            Ok(())
        }
    }

    let cancellation = Arc::new(AtomicBool::new(false));
    let mut vm = Vm::new();
    vm.set_cancellation(Some(Arc::clone(&cancellation)));
    let mut writer = CancellableWriter {
        cancellation: vm.cancellation_flag(),
        inner: FlipWriter {
            cancellation,
            bytes: Vec::new(),
        },
    };

    let error = writer.write_all(b"worksheet fragment").unwrap_err();
    assert!(error.to_string().starts_with("CANCELED:"));
    assert_eq!(writer.inner.bytes, b"worksheet fragment");
}

#[cfg(unix)]
#[test]
fn save_workbook_rejects_symbolic_link_output_without_touching_target() {
    use std::os::unix::fs::symlink;

    let suffix = std::process::id();
    let target = std::env::temp_dir().join(format!("elixcee_symlink_target_{suffix}.xlsx"));
    let link = std::env::temp_dir().join(format!("elixcee_symlink_output_{suffix}.xlsx"));
    let _ = std::fs::remove_file(&link);
    std::fs::write(&target, b"sentinel").expect("write sentinel target");
    symlink(&target, &link).expect("create output symlink");

    let result = save_workbook_impl(&Vm::new(), link.to_str().unwrap());

    assert_eq!(
        result,
        Err("refusing to overwrite a symbolic-link output path".to_string())
    );
    assert_eq!(
        std::fs::read(&target).expect("read sentinel target"),
        b"sentinel"
    );
    let _ = std::fs::remove_file(&link);
    let _ = std::fs::remove_file(&target);
}

#[cfg(unix)]
#[test]
fn save_workbook_rejects_symbolic_link_parent_without_touching_target() {
    use std::os::unix::fs::symlink;

    let suffix = std::process::id();
    let real_dir = std::env::temp_dir().join(format!("elixcee_real_output_dir_{suffix}"));
    let linked_dir = std::env::temp_dir().join(format!("elixcee_linked_output_dir_{suffix}"));
    let target = real_dir.join("output.xlsx");
    let link = linked_dir.join("output.xlsx");
    let _ = std::fs::remove_file(&link);
    let _ = std::fs::remove_file(&target);
    let _ = std::fs::remove_dir(&linked_dir);
    let _ = std::fs::remove_dir(&real_dir);
    std::fs::create_dir(&real_dir).expect("create real output directory");
    std::fs::write(&target, b"sentinel").expect("write sentinel target");
    symlink(&real_dir, &linked_dir).expect("create output directory symlink");

    let result = save_workbook_impl(&Vm::new(), link.to_str().unwrap());

    assert_eq!(
        result,
        Err("refusing to overwrite a symbolic-link output path".to_string())
    );
    assert_eq!(
        std::fs::read(&target).expect("read sentinel target"),
        b"sentinel"
    );
    let _ = std::fs::remove_file(&link);
    let _ = std::fs::remove_file(&target);
    let _ = std::fs::remove_dir(&linked_dir);
    let _ = std::fs::remove_dir(&real_dir);
}

#[test]
fn atomic_output_replaces_existing_file_without_leaving_temp_artifact() {
    let path =
        std::env::temp_dir().join(format!("elixcee_atomic_output_{}.xlsx", std::process::id()));
    std::fs::write(&path, b"old").expect("write old output");

    write_output_atomically(path.to_str().unwrap(), b"new").expect("publish output");

    assert_eq!(std::fs::read(&path).expect("read new output"), b"new");
    let prefix = format!(
        ".elixcee_atomic_output_{}.xlsx.elixcee-tmp-",
        std::process::id()
    );
    let leftovers = std::fs::read_dir(path.parent().unwrap())
        .expect("read temp directory")
        .filter_map(Result::ok)
        .filter(|entry| entry.file_name().to_string_lossy().starts_with(&prefix))
        .count();
    assert_eq!(
        leftovers, 0,
        "atomic publish must clean temporary artifacts"
    );
    let _ = std::fs::remove_file(&path);
}

#[cfg(unix)]
#[test]
fn atomic_output_preserves_permissions_and_rejects_read_only_files() {
    use std::os::unix::fs::PermissionsExt;

    let path = std::env::temp_dir().join(format!(
        "elixcee_atomic_permissions_{}.xlsx",
        std::process::id()
    ));
    std::fs::write(&path, b"old").expect("write old output");
    let mut permissions = std::fs::metadata(&path)
        .expect("read output metadata")
        .permissions();
    permissions.set_mode(0o640);
    std::fs::set_permissions(&path, permissions).expect("set output permissions");

    write_output_atomically(path.to_str().unwrap(), b"new").expect("publish output");

    let mode = std::fs::metadata(&path)
        .expect("read published metadata")
        .permissions()
        .mode()
        & 0o777;
    assert_eq!(
        mode, 0o640,
        "atomic publish must preserve output permissions"
    );
    assert_eq!(std::fs::read(&path).expect("read published output"), b"new");

    let mut readonly = std::fs::metadata(&path)
        .expect("read published metadata")
        .permissions();
    readonly.set_readonly(true);
    std::fs::set_permissions(&path, readonly).expect("make output read-only");
    let result = write_output_atomically(path.to_str().unwrap(), b"blocked");
    assert_eq!(
        result,
        Err("refusing to overwrite a read-only output path".to_string())
    );
    assert_eq!(std::fs::read(&path).expect("read protected output"), b"new");
    let _ = std::fs::remove_file(&path);
}

#[test]
fn save_workbook_rejects_unsupported_output_extension() {
    let path = std::env::temp_dir().join(format!(
        "elixcee_unsupported_output_{}.bin",
        std::process::id()
    ));
    let _ = std::fs::remove_file(&path);

    let result = save_workbook_impl(&Vm::new(), path.to_str().unwrap());

    assert_eq!(
        result,
        Err(
            "unsupported output extension; use .xlsx, .xlsm, .xltx, .xltm, .xlsb, .xls, .xlt, .ods, .ots, .fods, .csv, .tsv, .tab, .txt, .html, .htm, .xml, .json, .jsonl, .ndjson, .md, .markdown, .dbf, .slk, or .dif"
                .to_string()
        )
    );
    assert!(!path.exists(), "unsupported output must not create a file");
}

#[test]
fn rewrite_defined_names_xml_rewrites_only_the_renamed_qualifier() {
    let xml = concat!(
        "<definedNames>",
        "<definedName name=\"MyRange\">Sheet1!$A$1:$A$3</definedName>",
        "<definedName name=\"Other\">Sheet2!$B$1</definedName>",
        "</definedNames>",
    );
    let renames: std::collections::HashMap<String, String> =
        [("sheet1".to_string(), "Renamed".to_string())]
            .into_iter()
            .collect();
    let out = rewrite_defined_names_xml(xml, &renames).unwrap();
    assert!(out.contains("<definedName name=\"MyRange\">Renamed!$A$1:$A$3</definedName>"));
    assert!(out.contains("<definedName name=\"Other\">Sheet2!$B$1</definedName>"));
}

#[test]
fn rewrite_defined_names_xml_preserves_print_titles_full_row_and_column() {
    let xml = concat!(
        "<definedNames>",
        "<definedName name=\"_xlnm.Print_Titles\" localSheetId=\"0\">",
        "Sheet1!$1:$3,Sheet1!$A:$A</definedName>",
        "</definedNames>",
    );
    let renames: std::collections::HashMap<String, String> =
        [("sheet1".to_string(), "Data".to_string())]
            .into_iter()
            .collect();
    let out = rewrite_defined_names_xml(xml, &renames).unwrap();
    assert!(out.contains("Data!$1:$3,Data!$A:$A"));
}

#[test]
fn rewrite_defined_names_xml_unescapes_and_reescapes_a_formula_value() {
    // Raw wire form of a value containing `&` -- must be unescaped before
    // `formula::rewrite_defined_name_for_renames` sees it (a literal "&amp;" isn't
    // valid formula syntax) and re-escaped in the rewritten result.
    let xml = concat!(
        "<definedNames>",
        "<definedName name=\"X\">Sheet1!$A$1 &amp; \"text\"</definedName>",
        "</definedNames>",
    );
    let renames: std::collections::HashMap<String, String> =
        [("sheet1".to_string(), "Renamed".to_string())]
            .into_iter()
            .collect();
    let out = rewrite_defined_names_xml(xml, &renames).unwrap();
    assert!(out.contains("Renamed!$A$1 &amp; &quot;text&quot;"));
}

#[test]
fn rewrite_defined_names_xml_drops_only_the_unconfirmable_name() {
    let xml = concat!(
        "<definedNames>",
        "<definedName name=\"Dynamic\">SUM([1]Sheet1!$A$1)</definedName>",
        "<definedName name=\"Plain\">Sheet1!$B$1</definedName>",
        "</definedNames>",
    );
    let renames: std::collections::HashMap<String, String> =
        [("sheet1".to_string(), "Renamed".to_string())]
            .into_iter()
            .collect();
    let out = rewrite_defined_names_xml(xml, &renames).unwrap();
    assert!(!out.contains("Dynamic"));
    assert!(out.contains("<definedName name=\"Plain\">Renamed!$B$1</definedName>"));
}

#[test]
fn remap_defined_names_follows_sheet_moves_deletes_and_row_inserts() {
    let xml = concat!(
        "<definedNames>",
        r#"<definedName name="Total">Data!$A$1:$A$2</definedName>"#,
        r#"<definedName name="_xlnm.Print_Area" localSheetId="1">Data!$A$1:$B$2</definedName>"#,
        r#"<definedName name="_xlnm.Print_Titles" localSheetId="1">Data!$1:$1</definedName>"#,
        r#"<definedName name="Local" localSheetId="0">Gone!$A$1</definedName>"#,
        r#"<definedName name="ToGone">Gone!$B$2</definedName>"#,
        "</definedNames>"
    );
    // Source tabs: Gone, Data. Now: New, Data (Gone deleted, New inserted first).
    let source_keys = vec!["gone".to_string(), "data".to_string()];
    let positions: std::collections::HashMap<&str, usize> =
        [("new", 0), ("data", 1)].into_iter().collect();
    let edits = vec![(
        "data".to_string(),
        formula::RefAxis::Row,
        formula::StructuralEdit::insert(formula::RefAxis::Row, 1, 2),
    )];
    let out = remap_defined_names_xml(xml, &source_keys, &positions, &["gone"], &edits).unwrap();
    assert_eq!(
        out,
        concat!(
            "<definedNames>",
            r#"<definedName name="Total">Data!$A$3:$A$4</definedName>"#,
            r#"<definedName name="_xlnm.Print_Area" localSheetId="1">Data!$A$3:$B$4</definedName>"#,
            r#"<definedName name="_xlnm.Print_Titles" localSheetId="1">Data!$3:$3</definedName>"#,
            r#"<definedName name="ToGone">#REF!</definedName>"#,
            "</definedNames>"
        )
    );
    // Deleting the only print-title row removes the name instead of
    // writing a `#REF!` print title.
    let edits = vec![(
        "data".to_string(),
        formula::RefAxis::Row,
        formula::StructuralEdit::Delete { at: 1, count: 1 },
    )];
    let out = remap_defined_names_xml(xml, &source_keys, &positions, &[], &edits).unwrap();
    assert!(!out.contains("Print_Titles"));
    assert!(out.contains(r#"localSheetId="1">Data!$A$1:$B$1<"#));
}

#[test]
fn rewrite_defined_names_xml_returns_none_when_every_name_is_dropped() {
    let xml = concat!(
        "<definedNames>",
        "<definedName name=\"Dynamic\">SUM([1]Sheet1!$A$1)</definedName>",
        "</definedNames>",
    );
    let renames: std::collections::HashMap<String, String> =
        [("sheet1".to_string(), "Renamed".to_string())]
            .into_iter()
            .collect();
    assert_eq!(rewrite_defined_names_xml(xml, &renames), None);
}

#[test]
fn freeze_panes_widths_and_heights_set_through_the_api_survive_a_save_and_reload() {
    let mut vm = Vm::new();
    vm.cells_mut().insert(
        (1, 1),
        CellContent {
            formula: None,
            value: Variant::Str("header".into()),
        },
    );
    vm.set_freeze_panes_on_sheet("sheet1", Some((2, 2)));
    vm.set_column_width_on_sheet("sheet1", 1, 3, Some(20.0));
    vm.set_column_width_on_sheet("sheet1", 2, 2, Some(8.0));
    vm.set_row_height_on_sheet("sheet1", 1, Some(30.0));
    // A hidden column inside the width range must not create overlapping
    // <col> elements.
    vm.set_column_hidden_on_sheet("sheet1", 3, true);

    let path = "/tmp/elixcee_test_freeze_width_height_api.xlsx";
    save_workbook_impl(&vm, path).expect("save should succeed");
    let sheet_xml = String::from_utf8(
        reader::read_raw_zip_entry_if_present(path, "xl/worksheets/sheet1.xml")
            .unwrap()
            .unwrap(),
    )
    .unwrap();
    assert!(sheet_xml.contains(
            "<pane xSplit=\"1\" ySplit=\"1\" topLeftCell=\"B2\" activePane=\"bottomRight\" state=\"frozen\"/>"
        ));
    assert!(sheet_xml.contains("<col min=\"1\" max=\"1\" customWidth=\"1\" width=\"20\"/>"));
    assert!(sheet_xml.contains("<col min=\"2\" max=\"2\" customWidth=\"1\" width=\"8\"/>"));
    assert!(
        sheet_xml
            .contains("<col min=\"3\" max=\"3\" customWidth=\"1\" width=\"20\" hidden=\"1\"/>")
    );

    let mut reloaded = Vm::new();
    reloaded.load_workbook_file(path).expect("reload");
    let key = reloaded.resolve_sheet_key(None).unwrap();
    assert_eq!(reloaded.freeze_panes_on_sheet(&key).unwrap(), Some((2, 2)));
    assert_eq!(reloaded.column_width_on_sheet(&key, 1), Some(20.0));
    assert_eq!(reloaded.column_width_on_sheet(&key, 2), Some(8.0));
    assert_eq!(reloaded.column_width_on_sheet(&key, 3), Some(20.0));
    assert_eq!(reloaded.row_height_on_sheet(&key, 1), Some(30.0));

    // Unfreezing a loaded frozen sheet removes the pane on the next save.
    reloaded.set_freeze_panes_on_sheet(&key, None);
    reloaded.set_column_width_on_sheet(&key, 1, 3, None);
    let path2 = "/tmp/elixcee_test_freeze_width_height_api_2.xlsx";
    save_workbook_impl(&reloaded, path2).expect("second save");
    let sheet_xml = String::from_utf8(
        reader::read_raw_zip_entry_if_present(path2, "xl/worksheets/sheet1.xml")
            .unwrap()
            .unwrap(),
    )
    .unwrap();
    assert!(!sheet_xml.contains("<pane"));
    assert!(!sheet_xml.contains("customWidth"));
    let mut again = Vm::new();
    again.load_workbook_file(path2).expect("reload 2");
    assert_eq!(again.freeze_panes_on_sheet(&key).unwrap(), None);
    let _ = std::fs::remove_file(path);
    let _ = std::fs::remove_file(path2);
}

#[test]
fn notes_set_through_the_api_create_parts_and_merge_into_existing_ones() {
    let read_part = |path: &str, part: &str| {
        String::from_utf8(
            reader::read_raw_zip_entry_if_present(path, part)
                .unwrap()
                .unwrap(),
        )
        .unwrap()
    };
    let note = |text: &str, author: &str| {
        Some(vm::CommentSpec {
            text: text.to_string(),
            author: author.to_string(),
        })
    };
    let mut vm = Vm::new();
    vm.set_comment_on_sheet("sheet1", 2, 2, note("a < b & c", "kent"));
    vm.set_comment_on_sheet("sheet1", 3, 3, note("second", "bob"));
    let path = "/tmp/elixcee_test_notes_api.xlsx";
    save_workbook_impl(&vm, path).expect("save");
    let sheet = read_part(path, "xl/worksheets/sheet1.xml");
    let rels = read_part(path, "xl/worksheets/_rels/sheet1.xml.rels");
    let comments = read_part(path, "xl/comments1.xml");
    let vml = read_part(path, "xl/drawings/vmlDrawing1.vml");
    let types = read_part(path, "[Content_Types].xml");
    assert!(sheet.contains("<legacyDrawing"), "{sheet}");
    assert!(rels.contains("relationships/comments\" Target=\"../comments1.xml\""));
    assert!(rels.contains("Target=\"../drawings/vmlDrawing1.vml\""));
    assert!(comments.contains("<author>kent</author><author>bob</author>"));
    assert!(comments.contains("a &lt; b &amp; c"));
    assert_eq!(vml.matches("ObjectType=\"Note\"").count(), 2);
    assert!(types.contains("/xl/comments1.xml"));
    assert!(types.contains("vmlDrawing"));

    let mut reloaded = Vm::new();
    reloaded.load_workbook_file(path).expect("reload");
    let key = reloaded.resolve_sheet_key(None).unwrap();
    assert_eq!(
        reloaded.comment_on_sheet(&key, 2, 2).unwrap().text,
        "a < b & c"
    );
    reloaded.set_comment_on_sheet(&key, 3, 3, None);
    reloaded.set_comment_on_sheet(&key, 5, 1, note("added", "carol"));
    let path2 = "/tmp/elixcee_test_notes_api_2.xlsx";
    save_workbook_impl(&reloaded, path2).expect("second save");
    let comments = read_part(path2, "xl/comments1.xml");
    let vml = read_part(path2, "xl/drawings/vmlDrawing1.vml");
    assert!(!comments.contains("second"), "{comments}");
    assert!(comments.contains("ref=\"B2\""), "{comments}");
    assert!(comments.contains("<author>carol</author>"), "{comments}");
    assert!(
        vml.contains("<x:Row>4</x:Row><x:Column>0</x:Column>"),
        "{vml}"
    );
    assert!(!vml.contains("<x:Row>2</x:Row>"), "{vml}");
    let mut third = Vm::new();
    third.load_workbook_file(path2).expect("third load");
    let key = third.resolve_sheet_key(None).unwrap();
    let cells: Vec<_> = third
        .comments_on_sheet(&key)
        .into_iter()
        .map(|(pos, n)| (pos, n.author))
        .collect();
    assert_eq!(
        cells,
        vec![((2, 2), "kent".to_string()), ((5, 1), "carol".to_string())]
    );
}

#[test]
fn conditional_formats_added_through_the_api_get_dxfs_and_priorities() {
    let read_part = |path: &str, part: &str| {
        String::from_utf8(
            reader::read_raw_zip_entry_if_present(path, part)
                .unwrap()
                .unwrap(),
        )
        .unwrap()
    };
    let mut vm = Vm::new();
    let style = reader::ConditionalFormatStyle {
        bold: true,
        italic: false,
        underline: false,
        font_color: None,
        fill_color: Some("FFFFC7CE".into()),
    };
    vm.add_conditional_format_on_sheet(
        "sheet1",
        vm::ConditionalFormatRule {
            sqref: vec![((1, 1), (10, 1))],
            kind: vm::ConditionalFormatKind::CellIs {
                operator: "greaterThan".into(),
                formula1: "5".into(),
                formula2: None,
            },
            style: Some(style.clone()),
            stop_if_true: false,
        },
    );
    vm.add_conditional_format_on_sheet(
        "sheet1",
        vm::ConditionalFormatRule {
            sqref: vec![((2, 2), (4, 2))],
            kind: vm::ConditionalFormatKind::ColorScale {
                colors: vec!["FFFF0000".into(), "FF00FF00".into()],
            },
            style: None,
            stop_if_true: false,
        },
    );
    let path = "/tmp/elixcee_test_cf_api.xlsx";
    save_workbook_impl(&vm, path).expect("save");
    let sheet = read_part(path, "xl/worksheets/sheet1.xml");
    let styles = read_part(path, "xl/styles.xml");
    assert!(sheet.contains("<conditionalFormatting sqref=\"A1:A10\"><cfRule type=\"cellIs\" dxfId=\"0\" priority=\"1\" operator=\"greaterThan\"><formula>5</formula></cfRule>"), "{sheet}");
    assert!(
        sheet.contains(
            "<conditionalFormatting sqref=\"B2:B4\"><cfRule type=\"colorScale\" priority=\"2\">"
        ),
        "{sheet}"
    );
    assert!(styles.contains("<dxfs count=\"1\"><dxf><font><b/></font><fill><patternFill><bgColor rgb=\"FFFFC7CE\"/></patternFill></fill></dxf></dxfs>"), "{styles}");

    // Reload and add one more: the first rule is kept verbatim, the new
    // one gets the next dxfId and priority.
    let mut reloaded = Vm::new();
    reloaded.load_workbook_file(path).expect("reload");
    let key = reloaded.resolve_sheet_key(None).unwrap();
    reloaded.add_conditional_format_on_sheet(
        &key,
        vm::ConditionalFormatRule {
            sqref: vec![((1, 3), (1, 3))],
            kind: vm::ConditionalFormatKind::Text {
                rule_type: "beginsWith".into(),
                text: "ab".into(),
            },
            style: Some(style),
            stop_if_true: true,
        },
    );
    let path2 = "/tmp/elixcee_test_cf_api_2.xlsx";
    save_workbook_impl(&reloaded, path2).expect("second save");
    let sheet = read_part(path2, "xl/worksheets/sheet1.xml");
    let styles = read_part(path2, "xl/styles.xml");
    assert!(sheet.contains("dxfId=\"0\" priority=\"1\""), "{sheet}");
    assert!(sheet.contains("<cfRule type=\"beginsWith\" dxfId=\"1\" priority=\"3\" stopIfTrue=\"1\" operator=\"beginsWith\" text=\"ab\"><formula>LEFT(C1,LEN(&quot;ab&quot;))=&quot;ab&quot;</formula>"), "{sheet}");
    assert!(styles.contains("<dxfs count=\"2\">"), "{styles}");

    reloaded.clear_conditional_formats_on_sheet(&key);
    let path3 = "/tmp/elixcee_test_cf_api_3.xlsx";
    save_workbook_impl(&reloaded, path3).expect("third save");
    assert!(!read_part(path3, "xl/worksheets/sheet1.xml").contains("conditionalFormatting"));
}

#[test]
fn append_dxfs_handles_existing_self_closed_and_missing_blocks() {
    let (xml, base) = append_dxfs(
        "<styleSheet><cellXfs/><dxfs count=\"1\"><dxf/></dxfs></styleSheet>",
        &["<dxf><font><b/></font></dxf>".to_string()],
    )
    .unwrap();
    assert_eq!(base, 1);
    assert!(
        xml.contains("<dxfs count=\"2\"><dxf/><dxf><font><b/></font></dxf></dxfs>"),
        "{xml}"
    );
    let (xml, base) = append_dxfs(
        "<styleSheet><dxfs count=\"0\"/></styleSheet>",
        &["<dxf/>".into()],
    )
    .unwrap();
    assert_eq!(base, 0);
    assert!(xml.contains("<dxfs count=\"1\"><dxf/></dxfs>"), "{xml}");
    let (xml, _) = append_dxfs(
        "<styleSheet><cellXfs><xf/></cellXfs><tableStyles/></styleSheet>",
        &["<dxf/>".into()],
    )
    .unwrap();
    assert!(
        xml.contains("</cellXfs><dxfs count=\"1\"><dxf/></dxfs><tableStyles/>"),
        "{xml}"
    );
}

#[test]
fn merge_vml_drawing_reuses_the_source_prefixes_and_ids() {
    let source = concat!(
        "<xml xmlns:ns0=\"urn:schemas-microsoft-com:office:office\" ",
        "xmlns:ns1=\"urn:schemas-microsoft-com:vml\" ",
        "xmlns:ns2=\"urn:schemas-microsoft-com:office:excel\">",
        "<ns1:shapetype id=\"_x0000_t202\"/>",
        "<ns1:shape id=\"_x0000_s1030\"><ns2:ClientData ObjectType=\"Note\">",
        "<ns2:Row>0</ns2:Row><ns2:Column>0</ns2:Column></ns2:ClientData></ns1:shape>",
        "<ns1:shape id=\"_x0000_s1031\"><ns2:ClientData ObjectType=\"Button\">",
        "<ns2:Row>1</ns2:Row><ns2:Column>1</ns2:Column></ns2:ClientData></ns1:shape></xml>"
    );
    let note = vm::CommentSpec {
        text: "x".into(),
        author: String::new(),
    };
    // Replace A1's note; the form-control button at B2 must survive even if
    // B2 is edited, since it isn't a note.
    let merged = merge_vml_drawing(source, &[((1, 1), Some(&note)), ((2, 2), None)]);
    assert!(!merged.contains("_x0000_s1030"), "{merged}");
    assert!(merged.contains("ObjectType=\"Button\""), "{merged}");
    assert!(
        merged.contains("<ns1:shape id=\"_x0000_s1032\""),
        "{merged}"
    );
    assert!(merged.contains("<ns2:Row>0</ns2:Row>"), "{merged}");
    assert!(!merged.contains("<v:"), "{merged}");
    assert_eq!(merged.matches("id=\"_x0000_t202\"").count(), 1, "{merged}");
}

#[test]
fn merge_comments_xml_keeps_untouched_notes_verbatim() {
    let source = concat!(
        "<comments xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">",
        "<authors><author>a&amp;b</author></authors><commentList>",
        "<comment ref=\"A1\" authorId=\"0\"><text><r><rPr><b/></rPr><t>bold</t></r></text></comment>",
        "<comment ref=\"B1\" authorId=\"0\"><text><t>old</t></text></comment>",
        "</commentList></comments>"
    );
    let note = vm::CommentSpec {
        text: "new".into(),
        author: "a&b".into(),
    };
    let merged = merge_comments_xml(source, &[((1, 2), Some(&note))]).unwrap();
    assert!(
        merged.contains("<r><rPr><b/></rPr><t>bold</t></r>"),
        "{merged}"
    );
    assert!(!merged.contains("<t>old</t>"), "{merged}");
    assert!(merged.contains("ref=\"B1\" authorId=\"0\""), "{merged}");
    assert_eq!(merged.matches("<author>").count(), 1, "{merged}");
    let empty = "<comments><authors/><commentList/></comments>";
    let merged = merge_comments_xml(empty, &[((1, 1), Some(&note))]).unwrap();
    assert!(
        merged.contains("<authors><author>a&amp;b</author></authors>"),
        "{merged}"
    );
    assert!(
        merged.contains("<commentList><comment ref=\"A1\""),
        "{merged}"
    );
}

#[test]
fn hyperlinks_set_through_the_api_are_written_with_relationships_and_survive_edits() {
    let read_part = |path: &str, part: &str| {
        String::from_utf8(
            reader::read_raw_zip_entry_if_present(path, part)
                .unwrap()
                .unwrap(),
        )
        .unwrap()
    };
    let mut vm = Vm::new();
    for col in 1..=3 {
        vm.cells_mut().insert(
            (1, col),
            CellContent {
                formula: None,
                value: Variant::Str(format!("link{col}").into()),
            },
        );
    }
    let url = |u: &str| vm::HyperlinkSpec {
        target: vm::HyperlinkTarget::Url(u.to_string()),
        tooltip: None,
        display: None,
    };
    vm.set_hyperlink_on_sheet("sheet1", 1, 1, Some(url("https://example.com/?a=1&b=2")));
    vm.set_hyperlink_on_sheet(
        "sheet1",
        1,
        2,
        Some(vm::HyperlinkSpec {
            target: vm::HyperlinkTarget::Location("Sheet1!C3".to_string()),
            tooltip: Some("Go".to_string()),
            display: None,
        }),
    );
    let path = "/tmp/elixcee_test_hyperlink_api.xlsx";
    save_workbook_impl(&vm, path).expect("save");
    let sheet = read_part(path, "xl/worksheets/sheet1.xml");
    let rels = read_part(path, "xl/worksheets/_rels/sheet1.xml.rels");
    assert!(sheet.contains("<hyperlinks>"), "{sheet}");
    assert!(sheet.contains("ref=\"A1\""));
    assert!(sheet.contains("r:id=\"rId1\""));
    assert!(sheet.contains("<hyperlink ref=\"B1\" location=\"Sheet1!C3\" tooltip=\"Go\"/>"));
    assert!(rels.contains("Target=\"https://example.com/?a=1&amp;b=2\" TargetMode=\"External\""));

    // Reload, keep A1, add C1, replace B1 with a URL: rIds stay unique.
    let mut reloaded = Vm::new();
    reloaded.load_workbook_file(path).expect("reload");
    let key = reloaded.resolve_sheet_key(None).unwrap();
    reloaded.set_hyperlink_on_sheet(&key, 1, 3, Some(url("https://example.org/")));
    reloaded.set_hyperlink_on_sheet(&key, 1, 2, None);
    let path2 = "/tmp/elixcee_test_hyperlink_api_2.xlsx";
    save_workbook_impl(&reloaded, path2).expect("second save");
    let sheet = read_part(path2, "xl/worksheets/sheet1.xml");
    let rels = read_part(path2, "xl/worksheets/_rels/sheet1.xml.rels");
    assert!(sheet.contains("ref=\"A1\""), "{sheet}");
    assert!(!sheet.contains("ref=\"B1\""), "{sheet}");
    assert!(sheet.contains("ref=\"C1\""), "{sheet}");
    assert!(sheet.contains("r:id=\"rId2\""), "{sheet}");
    assert!(
        rels.contains("Id=\"rId1\"") && rels.contains("Id=\"rId2\""),
        "{rels}"
    );
    assert!(rels.contains("https://example.org/"));
    let _ = std::fs::remove_file(path);
    let _ = std::fs::remove_file(path2);
}

#[test]
fn sheet_views_with_freeze_rewrites_only_pane_and_selection() {
    let source = "<sheetViews><sheetView tabSelected=\"1\" zoomScale=\"85\" workbookViewId=\"0\"><pane ySplit=\"3\" topLeftCell=\"A4\" activePane=\"bottomLeft\" state=\"frozen\"/><selection pane=\"bottomLeft\" activeCell=\"C9\" sqref=\"C9\"/><extLst/></sheetView></sheetViews>";
    let rewritten = sheet_views_with_freeze(Some(source), Some((1, 3))).unwrap();
    assert_eq!(
        rewritten,
        "<sheetViews><sheetView tabSelected=\"1\" zoomScale=\"85\" workbookViewId=\"0\"><pane xSplit=\"2\" topLeftCell=\"C1\" activePane=\"topRight\" state=\"frozen\"/><selection pane=\"topRight\" activeCell=\"C1\" sqref=\"C1\"/><extLst/></sheetView></sheetViews>"
    );
    let cleared = sheet_views_with_freeze(Some(source), None).unwrap();
    assert_eq!(
        cleared,
        "<sheetViews><sheetView tabSelected=\"1\" zoomScale=\"85\" workbookViewId=\"0\"><extLst/></sheetView></sheetViews>"
    );
    let self_closing = "<sheetViews><sheetView workbookViewId=\"0\"/></sheetViews>";
    assert_eq!(
        sheet_views_with_freeze(Some(self_closing), Some((2, 1))).unwrap(),
        "<sheetViews><sheetView workbookViewId=\"0\"><pane ySplit=\"1\" topLeftCell=\"A2\" activePane=\"bottomLeft\" state=\"frozen\"/><selection pane=\"bottomLeft\" activeCell=\"A2\" sqref=\"A2\"/></sheetView></sheetViews>"
    );
    assert_eq!(sheet_views_with_freeze(None, None), None);
}

#[test]
fn disjoint_col_attrs_splits_overlapping_ranges() {
    let mut map: ColAttrsMap = std::collections::BTreeMap::new();
    map.insert((1, 5), (false, Some(10.0), None, None));
    map.insert((3, 3), (true, None, None, None));
    assert_eq!(
        disjoint_col_attrs(map),
        vec![
            ((1, 2), (false, Some(10.0), None, None)),
            ((3, 3), (true, Some(10.0), None, None)),
            ((4, 5), (false, Some(10.0), None, None)),
        ]
    );
    let mut plain: ColAttrsMap = std::collections::BTreeMap::new();
    plain.insert((1, 1), (false, Some(5.0), None, None));
    plain.insert((2, 2), (false, Some(5.0), None, None));
    assert_eq!(disjoint_col_attrs(plain).len(), 2);
}

#[test]
fn row_height_and_column_width_survive_a_save_and_reload() {
    // Was previously dropped on EVERY save -- xlsx_worksheet_xml's
    // <row>/<cols> emission was fully regenerated from Vm.sheet_visibility
    // alone, not passthrough (see ROADMAP.md's known gaps, item 26, and
    // internal_docs/openpyxl-gap-audit.md's "Implementation notes for P2:
    // row height / column width"). No real fixture in this repo has a
    // genuine custom row height/column width to build this test from (the
    // same reason write support -- set_row_height/set_column_width -- is
    // still deferred), so this constructs the Vm state directly rather
    // than loading a file, matching this project's other pub(crate)-field
    // unit tests. A row/column with BOTH a custom size AND hidden state
    // (matching how a real <col>/<row> source element commonly carries
    // both attributes together -- see reader.rs's "col" => arm) is
    // included so the merged-attribute emission path is exercised too,
    // not just the size-only path.
    let mut vm = Vm::new();
    vm.cells_mut().insert(
        (5, 1),
        CellContent {
            formula: None,
            value: Variant::Integer(1),
        },
    );
    vm.xl
        .row_heights
        .entry("sheet1".to_string())
        .or_default()
        .insert(5, 30.5);
    vm.xl
        .row_heights
        .entry("sheet1".to_string())
        .or_default()
        .insert(10, 20.0);
    vm.xl
        .sheet_visibility
        .entry("sheet1".to_string())
        .or_default()
        .hidden_rows
        .push(vm::Interval { start: 10, end: 10 });
    vm.xl
        .column_widths
        .entry("sheet1".to_string())
        .or_default()
        .push((2, 2, 12.5));

    let path = "/tmp/elixcee_test_row_height_column_width_roundtrip.xlsx";
    save_workbook_impl(&vm, path).expect("save should succeed");

    let mut reloaded = Vm::new();
    reloaded
        .load_workbook_file(path)
        .expect("reload should succeed");
    let key = reloaded.resolve_sheet_key(None).unwrap();
    assert_eq!(reloaded.row_height_on_sheet(&key, 5), Some(30.5));
    assert_eq!(reloaded.column_width_on_sheet(&key, 2), Some(12.5));
    // The row that's BOTH hidden and explicitly sized: both attributes
    // must survive on the same <row> element, not just one of them.
    assert_eq!(reloaded.row_height_on_sheet(&key, 10), Some(20.0));
    assert_eq!(reloaded.hidden_rows_on_sheet(&key), vec![10]);
    // A row/column with neither is still None, not a stray zero/default.
    assert_eq!(reloaded.row_height_on_sheet(&key, 1), None);
    assert_eq!(reloaded.column_width_on_sheet(&key, 1), None);

    let _ = std::fs::remove_file(path);
}

#[test]
fn temporary_xlsx_validation_rejects_a_truncated_zip() {
    let path = std::env::temp_dir().join(format!(
        "elixcee-invalid-package-{}.xlsx",
        std::process::id()
    ));
    std::fs::write(&path, b"truncated package").unwrap();
    let result = validate_xlsx_archive_before_publish(&path);
    assert!(
        result.is_err(),
        "invalid ZIP must not pass pre-publish validation"
    );
    let _ = std::fs::remove_file(path);
}

#[test]
fn parse_table_part_number_extracts_n_and_rejects_a_non_matching_name() {
    assert_eq!(parse_table_part_number("xl/tables/table3.xml"), Some(3));
    assert_eq!(parse_table_part_number("xl/tables/table1.xml"), Some(1));
    assert_eq!(parse_table_part_number("xl/worksheets/sheet1.xml"), None);
    assert_eq!(parse_table_part_number("xl/tables/table.xml"), None);
}

fn zip_text(zip: &mut zip::ZipArchive<std::fs::File>, name: &str) -> String {
    let mut s = String::new();
    std::io::Read::read_to_string(&mut zip.by_name(name).unwrap(), &mut s).unwrap();
    s
}

#[test]
fn page_setup_tab_color_and_names_are_written_and_survive_a_second_save() {
    let prog = crate::parser::parse(
        "Sub M()\n\
             Range(\"A1\").Value = 1\n\
             With ActiveSheet.PageSetup\n\
             .Orientation = xlLandscape\n\
             .Zoom = False\n\
             .FitToPagesWide = 1\n\
             .FitToPagesTall = False\n\
             .CenterHeader = \"月次 & 集計\"\n\
             .PrintGridlines = True\n\
             .PrintArea = \"A1:C9\"\n\
             .PrintTitleRows = \"$1:$1\"\n\
             End With\n\
             ActiveSheet.Tab.Color = RGB(0, 0, 255)\n\
             ThisWorkbook.Names.Add Name:=\"Total\", RefersTo:=\"=sheet1!$A$1\"\n\
             End Sub\n",
    )
    .unwrap();
    let mut vm = Vm::new();
    vm.run_sub(&prog, "M").unwrap();
    let path = "/tmp/elixcee_test_page_setup_save.xlsx";
    save_workbook_impl(&vm, path).unwrap();
    let check = |path: &str| {
        let mut zip = zip::ZipArchive::new(std::fs::File::open(path).unwrap()).unwrap();
        let sheet = zip_text(&mut zip, "xl/worksheets/sheet1.xml");
        let workbook = zip_text(&mut zip, "xl/workbook.xml");
        assert!(
            sheet.contains(
                "<sheetPr><tabColor rgb=\"FF0000FF\"/><pageSetUpPr fitToPage=\"1\"/></sheetPr>"
            ),
            "{sheet}"
        );
        let options = sheet
            .find("<printOptions gridLines=\"1\"/>")
            .expect("printOptions");
        let setup = sheet
            .find("<pageSetup orientation=\"landscape\" fitToWidth=\"1\" fitToHeight=\"0\"/>")
            .expect("pageSetup");
        let header = sheet
            .find("<headerFooter><oddHeader>&amp;C月次 &amp; 集計</oddHeader></headerFooter>")
            .unwrap_or_else(|| panic!("{sheet}"));
        assert!(options < setup && setup < header);
        for name in [
            "<definedName name=\"Total\">sheet1!$A$1</definedName>",
            "<definedName name=\"_xlnm.Print_Area\" localSheetId=\"0\">sheet1!$A$1:$C$9</definedName>",
            "<definedName name=\"_xlnm.Print_Titles\" localSheetId=\"0\">sheet1!$1:$1</definedName>",
        ] {
            assert!(workbook.contains(name), "{workbook}");
        }
    };
    check(path);
    // Loaded again and saved untouched, every fragment passes through.
    let mut reloaded = Vm::new();
    reloaded.load_workbook_file(path).unwrap();
    let again = "/tmp/elixcee_test_page_setup_save_again.xlsx";
    save_workbook_impl(&reloaded, again).unwrap();
    check(again);
    // A second macro run replaces the print area instead of adding one.
    let prog =
        crate::parser::parse("Sub M()\nActiveSheet.PageSetup.PrintArea = \"B2:D4\"\nEnd Sub\n")
            .unwrap();
    reloaded.run_sub(&prog, "M").unwrap();
    save_workbook_impl(&reloaded, again).unwrap();
    let mut zip = zip::ZipArchive::new(std::fs::File::open(again).unwrap()).unwrap();
    let workbook = zip_text(&mut zip, "xl/workbook.xml");
    assert_eq!(
        workbook.matches("_xlnm.Print_Area").count(),
        1,
        "{workbook}"
    );
    assert!(workbook.contains("sheet1!$B$2:$D$4"), "{workbook}");
    let _ = std::fs::remove_file(path);
    let _ = std::fs::remove_file(again);
}

/// 0.16.0-A3: a from-scratch `Vm()` (no loaded source at all) creating a table needs
/// its OWN worksheet `.rels` synthesized from nothing -- the case that never existed
/// in this codebase before this phase (only an already-loaded sheet's `.rels` was
/// ever passed through; nothing wrote one fresh). Checks all four linkage artifacts
/// directly in the raw output bytes, not just the read-back `Vm.tables` state.
#[test]
fn create_table_from_scratch_writes_all_four_linkage_artifacts_and_round_trips() {
    let mut vm = Vm::new();
    vm.write_rect(
        "sheet1",
        (1, 1),
        &[
            vec![Variant::Str("Name".into()), Variant::Str("Qty".into())],
            vec![Variant::Str("Widget".into()), Variant::Integer(5)],
        ],
    );
    vm.create_table_on_sheet("sheet1", ((1, 1), (2, 2)), Some("Table1"), None, None)
        .unwrap();

    let path = "/tmp/elixcee_test_create_table_from_scratch.xlsx";
    save_workbook_impl(&vm, path).expect("save should succeed");

    let file = std::fs::File::open(path).unwrap();
    let mut zip = zip::ZipArchive::new(file).unwrap();
    let sheet_part = zip
        .file_names()
        .map(|n| n.unwrap().into_owned())
        .find(|n| n.starts_with("xl/worksheets/sheet") && n.ends_with(".xml"))
        .unwrap()
        .to_string();

    let table_xml = zip_text(&mut zip, "xl/tables/table1.xml");
    assert!(table_xml.contains(r#"ref="A1:B2""#));
    assert!(table_xml.contains(r#"name="Name""#));
    assert!(table_xml.contains(r#"name="Qty""#));
    assert!(table_xml.contains("<autoFilter"));

    let rels_xml = zip_text(&mut zip, "xl/worksheets/_rels/sheet1.xml.rels");
    assert!(rels_xml.contains(r#"Target="../tables/table1.xml""#));
    assert!(rels_xml.contains(
        "Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/table\""
    ));

    let sheet_xml = zip_text(&mut zip, &sheet_part);
    assert!(sheet_xml.contains("<tableParts"));
    assert!(sheet_xml.contains("<tablePart"));

    let content_types = zip_text(&mut zip, "[Content_Types].xml");
    assert!(content_types.contains(
        "PartName=\"/xl/tables/table1.xml\" \
             ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml\""
    ));

    let mut reloaded = Vm::new();
    reloaded
        .load_workbook_file(path)
        .expect("reload should succeed");
    let key = reloaded.resolve_sheet_key(None).unwrap();
    let tables = reloaded
        .xl
        .tables
        .get(&key)
        .expect("table must survive reload");
    assert_eq!(tables.len(), 1);
    assert_eq!(tables[0].display_name, "Table1");
    assert_eq!(tables[0].ref_range, ((1, 1), (2, 2)));

    // Second save-reload cycle: the now-loaded table (source_part non-empty) must
    // round-trip unchanged via the ordinary passthrough path, not be re-synthesized.
    let path2 = "/tmp/elixcee_test_create_table_from_scratch_2.xlsx";
    save_workbook_impl(&reloaded, path2).expect("second save should succeed");
    let mut reloaded2 = Vm::new();
    reloaded2
        .load_workbook_file(path2)
        .expect("second reload should succeed");
    let key2 = reloaded2.resolve_sheet_key(None).unwrap();
    assert_eq!(reloaded2.xl.tables.get(&key2).unwrap().len(), 1);

    let _ = std::fs::remove_file(path);
    let _ = std::fs::remove_file(path2);
}

/// 0.16.0-A3: creating a table on a sheet that ALREADY has a table (and therefore
/// already has its own worksheet `.rels`/`<tableParts>`) exercises the MERGE path,
/// not the from-scratch-synthesis path above -- both must be handled correctly.
#[test]
fn create_table_alongside_an_existing_table_merges_rather_than_replaces() {
    let mut vm = Vm::new();
    vm.write_rect("sheet1", (1, 1), &[vec![Variant::Str("A".into())]]);
    vm.create_table_on_sheet("sheet1", ((1, 1), (1, 1)), Some("First"), None, None)
        .unwrap();
    let path = "/tmp/elixcee_test_create_table_first.xlsx";
    save_workbook_impl(&vm, path).expect("first save should succeed");

    let mut loaded = Vm::new();
    loaded
        .load_workbook_file(path)
        .expect("reload should succeed");
    let key = loaded.resolve_sheet_key(None).unwrap();
    loaded.write_rect(&key, (1, 3), &[vec![Variant::Str("B".into())]]);
    loaded
        .create_table_on_sheet(&key, ((1, 3), (1, 3)), Some("Second"), None, None)
        .unwrap();

    let path2 = "/tmp/elixcee_test_create_table_second.xlsx";
    save_workbook_impl(&loaded, path2).expect("second save should succeed");

    let file = std::fs::File::open(path2).unwrap();
    let mut zip = zip::ZipArchive::new(file).unwrap();
    // Both tables must have their own distinct part -- the second must not have
    // overwritten or reused the first's number.
    assert!(zip.by_name("xl/tables/table1.xml").is_ok());
    assert!(zip.by_name("xl/tables/table2.xml").is_ok());
    let rels_xml = zip_text(&mut zip, "xl/worksheets/_rels/sheet1.xml.rels");
    // Both relationships must coexist in the SAME .rels file with distinct ids.
    assert!(rels_xml.contains("table1.xml"));
    assert!(rels_xml.contains("table2.xml"));
    assert_eq!(reader::relationship_ids(&rels_xml).len(), 2);
    drop(zip);

    let mut reloaded = Vm::new();
    reloaded
        .load_workbook_file(path2)
        .expect("final reload should succeed");
    let key2 = reloaded.resolve_sheet_key(None).unwrap();
    let tables = reloaded.xl.tables.get(&key2).unwrap();
    assert_eq!(tables.len(), 2);
    let names: Vec<&str> = tables.iter().map(|t| t.display_name.as_str()).collect();
    assert!(names.contains(&"First"));
    assert!(names.contains(&"Second"));

    let _ = std::fs::remove_file(path);
    let _ = std::fs::remove_file(path2);
}

#[test]
fn create_table_on_a_sheet_with_no_prior_relationships_does_not_falsely_revive_drawing_restoration()
{
    // Regression test for a real risk found during implementation: synthesizing a
    // worksheet's FIRST-EVER `.rels` for a new table must not flip `rels_survived`
    // to true for that sheet's OTHER relationship-backed fragments (drawing,
    // legacyDrawing, a pre-existing tableParts) when the ORIGINAL source never had
    // a `.rels` for those to safely reference in the first place. Not reachable via
    // this project's own writer (which never emits a dangling r:id-bearing element
    // without a `.rels`), so this only re-confirms the snapshot-based `rels_survived`
    // computation itself stays correct: a from-scratch Vm() has no source at all,
    // so `plan.is_existing` is false regardless, and `rels_survived` must stay false.
    let mut vm = Vm::new();
    vm.write_rect("sheet1", (1, 1), &[vec![Variant::Str("A".into())]]);
    vm.create_table_on_sheet("sheet1", ((1, 1), (1, 1)), Some("T"), None, None)
        .unwrap();
    let path = "/tmp/elixcee_test_create_table_no_prior_rels.xlsx";
    save_workbook_impl(&vm, path).expect("save should succeed");
    let file = std::fs::File::open(path).unwrap();
    let mut zip = zip::ZipArchive::new(file).unwrap();
    // No drawing/legacyDrawing was ever requested, so none should appear regardless.
    let sheet_name = zip
        .file_names()
        .map(|n| n.unwrap().into_owned())
        .find(|n| n.starts_with("xl/worksheets/sheet") && n.ends_with(".xml"))
        .unwrap()
        .to_string();
    let sheet_xml = zip_text(&mut zip, &sheet_name);
    assert!(!sheet_xml.contains("<drawing"));
    assert!(!sheet_xml.contains("<legacyDrawing"));
    let _ = std::fs::remove_file(path);
}

#[test]
fn resolve_pending_number_formats_returns_none_with_no_pending_edits() {
    let vm = Vm::new();
    assert!(resolve_pending_number_formats(&vm, XLSX_STYLES.as_bytes()).is_none());
}

#[test]
fn resolve_pending_number_formats_reuses_a_builtin_id_against_a_from_scratch_stylesheet() {
    let mut vm = Vm::new();
    vm.set_number_format_on_sheet("sheet1", 1, 1, 1, 1, "#,##0.00");
    let (new_xml, effective) =
        resolve_pending_number_formats(&vm, XLSX_STYLES.as_bytes()).expect("pending edit");
    // id 4 is BUILTIN_NUMBER_FORMATS' own "#,##0.00" -- no <numFmts> should be minted.
    assert!(!new_xml.contains("<numFmts"));
    assert!(new_xml.contains("numFmtId=\"4\""));
    let idx = effective["sheet1"][&(1, 1)];
    assert_ne!(idx, 0); // index 0 is the untouched bare <xf/>, General.
}

#[test]
fn resolve_pending_number_formats_mints_a_new_custom_numfmt_when_no_source_has_none() {
    let mut vm = Vm::new();
    vm.set_number_format_on_sheet("sheet1", 1, 1, 1, 1, "0.00\"kg\"");
    let (new_xml, _) =
        resolve_pending_number_formats(&vm, XLSX_STYLES.as_bytes()).expect("pending edit");
    assert!(new_xml.contains("<numFmts count=\"1\">"));
    assert!(new_xml.contains("numFmtId=\"164\" formatCode=\"0.00&quot;kg&quot;\""));
    assert!(new_xml.contains("numFmtId=\"164\"")); // used on the minted <xf> too.
    // Schema order: <numFmts> must precede <fonts>.
    assert!(new_xml.find("<numFmts").unwrap() < new_xml.find("<fonts").unwrap());
}

#[test]
fn resolve_pending_number_formats_appends_to_an_existing_numfmts_block_without_disturbing_it() {
    let source = concat!(
        "<styleSheet>",
        "<numFmts count=\"1\"><numFmt numFmtId=\"164\" formatCode=\"0.00&quot;kg&quot;\"/></numFmts>",
        "<fonts><font/></fonts><fills><fill/></fills><borders><border/></borders>",
        "<cellStyleXfs><xf/></cellStyleXfs>",
        "<cellXfs count=\"1\"><xf/></cellXfs>",
        "</styleSheet>",
    );
    let mut vm = Vm::new();
    vm.set_number_format_on_sheet("sheet1", 1, 1, 1, 1, "0.00\"lb\"");
    let (new_xml, _) =
        resolve_pending_number_formats(&vm, source.as_bytes()).expect("pending edit");
    // The pre-existing 164/"kg" entry must survive untouched, and the new one gets 165.
    assert!(new_xml.contains("numFmtId=\"164\" formatCode=\"0.00&quot;kg&quot;\""));
    assert!(new_xml.contains("numFmtId=\"165\" formatCode=\"0.00&quot;lb&quot;\""));
    assert!(new_xml.contains("<numFmts count=\"2\">"));
}

#[test]
fn resolve_pending_number_formats_reuses_an_existing_xf_dedup_not_a_duplicate() {
    let mut vm = Vm::new();
    vm.set_number_format_on_sheet("sheet1", 1, 1, 1, 1, "#,##0.00");
    vm.set_number_format_on_sheet("sheet1", 5, 5, 5, 5, "#,##0.00");
    let (_, effective) =
        resolve_pending_number_formats(&vm, XLSX_STYLES.as_bytes()).expect("pending edit");
    // Two DIFFERENT cells asking for the SAME format must land on the SAME new index,
    // not two separate ones -- both requests clone from the same source (bare <xf/>,
    // index 0) with the same target numFmtId, so they're byte-identical candidates.
    assert_eq!(effective["sheet1"][&(1, 1)], effective["sheet1"][&(5, 5)]);
}

#[test]
fn resolve_pending_number_formats_never_mutates_the_index_of_an_untouched_cell() {
    // Two cells sharing style index 0 (both bare/General) on a from-scratch stylesheet
    // -- only one is touched. The untouched one's effective index must stay 0 (its
    // <xf> record, shared by both, is never mutated in place).
    let mut vm = Vm::new();
    vm.set_number_format_on_sheet("sheet1", 1, 1, 1, 1, "0%");
    let (_, effective) =
        resolve_pending_number_formats(&vm, XLSX_STYLES.as_bytes()).expect("pending edit");
    assert_ne!(effective["sheet1"][&(1, 1)], 0);
    // (2,2) was never touched -- absent from the effective override map entirely,
    // meaning callers fall back to `cell_style_indices` (still empty/0 for it).
    assert!(!effective.get("sheet1").unwrap().contains_key(&(2, 2)));
}

#[test]
fn set_number_format_on_a_from_scratch_vm_survives_a_save_and_reload() {
    let mut vm = Vm::new();
    vm.cells_mut().insert(
        (1, 1),
        CellContent {
            formula: None,
            value: Variant::Float(1234.5),
        },
    );
    vm.set_number_format_on_sheet("sheet1", 1, 1, 1, 1, "#,##0.00");

    let path = "/tmp/elixcee_test_set_number_format_from_scratch.xlsx";
    save_workbook_impl(&vm, path).expect("save should succeed");

    let mut reloaded = Vm::new();
    reloaded
        .load_workbook_file(path)
        .expect("reload should succeed");
    assert_eq!(reloaded.get_cell_number_format(1, 1), Some("#,##0.00"));

    let _ = std::fs::remove_file(path);
}

#[test]
fn set_number_format_mints_a_custom_numfmt_that_survives_a_save_and_reload() {
    let mut vm = Vm::new();
    vm.cells_mut().insert(
        (1, 1),
        CellContent {
            formula: None,
            value: Variant::Float(2.5),
        },
    );
    vm.set_number_format_on_sheet("sheet1", 1, 1, 1, 1, "0.00\"kg\"");

    let path = "/tmp/elixcee_test_set_number_format_custom.xlsx";
    save_workbook_impl(&vm, path).expect("save should succeed");

    let mut reloaded = Vm::new();
    reloaded
        .load_workbook_file(path)
        .expect("reload should succeed");
    assert_eq!(reloaded.get_cell_number_format(1, 1), Some("0.00\"kg\""));

    let _ = std::fs::remove_file(path);
}

#[test]
fn set_number_format_leaves_an_untouched_sibling_cell_unaffected_after_a_reload() {
    // The concrete "no shared-style mutation" regression: two cells start sharing
    // style index 0 (both General, from-scratch default). Only one gets a format.
    let mut vm = Vm::new();
    vm.cells_mut().insert(
        (1, 1),
        CellContent {
            formula: None,
            value: Variant::Float(1.0),
        },
    );
    vm.cells_mut().insert(
        (2, 1),
        CellContent {
            formula: None,
            value: Variant::Float(2.0),
        },
    );
    vm.set_number_format_on_sheet("sheet1", 1, 1, 1, 1, "0%");

    let path = "/tmp/elixcee_test_set_number_format_sibling_unaffected.xlsx";
    save_workbook_impl(&vm, path).expect("save should succeed");

    let mut reloaded = Vm::new();
    reloaded
        .load_workbook_file(path)
        .expect("reload should succeed");
    assert_eq!(reloaded.get_cell_number_format(1, 1), Some("0%"));
    // General has no format string to report at all -- must stay None, not "0%".
    assert_eq!(reloaded.get_cell_number_format(2, 1), None);

    let _ = std::fs::remove_file(path);
}

#[test]
fn set_number_format_get_cell_number_format_reflects_the_edit_before_any_save() {
    let mut vm = Vm::new();
    assert_eq!(vm.get_cell_number_format(1, 1), None);
    vm.set_number_format_on_sheet("sheet1", 1, 1, 1, 1, "0.00%");
    assert_eq!(vm.get_cell_number_format(1, 1), Some("0.00%"));
}

// ── 0.15.0-B: resolve_pending_style_attrs ────────────────────────────────────

fn style_attr_edit(edit: StyleAttrEdit) -> StyleAttrEdit {
    edit
}

#[test]
fn resolve_pending_style_attrs_returns_none_with_no_pending_edits() {
    let vm = Vm::new();
    let indices = vm.xl.cell_style_indices.clone();
    assert!(
        resolve_pending_style_attrs(&vm, XLSX_STYLES.as_bytes(), &indices)
            .unwrap()
            .is_none()
    );
}

#[test]
fn resolve_pending_style_attrs_mints_a_new_font_preserving_other_properties() {
    let source = concat!(
        "<styleSheet>",
        "<fonts count=\"1\"><font><sz val=\"11\"/><color rgb=\"FF112233\"/><name val=\"Calibri\"/></font></fonts>",
        "<fills count=\"1\"><fill><patternFill patternType=\"none\"/></fill></fills>",
        "<borders count=\"1\"><border><left/><right/><top/><bottom/><diagonal/></border></borders>",
        "<cellStyleXfs count=\"1\"><xf/></cellStyleXfs>",
        "<cellXfs count=\"1\"><xf/></cellXfs>",
        "</styleSheet>",
    );
    let mut vm = Vm::new();
    vm.set_style_on_sheet(
        "sheet1",
        1,
        1,
        1,
        1,
        &style_attr_edit(StyleAttrEdit {
            font: Some(reader::FontEdit {
                bold: Some(true),
                ..Default::default()
            }),
            ..Default::default()
        }),
    );
    let indices = vm.xl.cell_style_indices.clone();
    let (new_xml, effective) = resolve_pending_style_attrs(&vm, source.as_bytes(), &indices)
        .unwrap()
        .expect("pending edit");
    assert!(new_xml.contains("<b val=\"1\"/>"));
    // Original font's other properties survive on the NEW cloned font record.
    assert!(new_xml.contains("<color rgb=\"FF112233\"/>"));
    assert!(new_xml.contains("<name val=\"Calibri\"/>"));
    assert_ne!(effective["sheet1"][&(1, 1)], 0);
}

#[test]
fn resolve_pending_style_attrs_mints_a_solid_fill() {
    let mut vm = Vm::new();
    vm.set_style_on_sheet(
        "sheet1",
        1,
        1,
        1,
        1,
        &style_attr_edit(StyleAttrEdit {
            fill: Some(FillEdit {
                color_argb: "FF4472C4".to_string(),
            }),
            ..Default::default()
        }),
    );
    let indices = vm.xl.cell_style_indices.clone();
    let (new_xml, _) = resolve_pending_style_attrs(&vm, XLSX_STYLES.as_bytes(), &indices)
        .unwrap()
        .expect("pending edit");
    assert!(new_xml.contains("<fgColor rgb=\"FF4472C4\"/>"));
    assert!(new_xml.contains("<bgColor indexed=\"64\"/>"));
}

#[test]
fn resolve_pending_style_attrs_reuses_a_font_dedup_not_a_duplicate() {
    let mut vm = Vm::new();
    vm.set_style_on_sheet(
        "sheet1",
        1,
        1,
        1,
        1,
        &style_attr_edit(StyleAttrEdit {
            font: Some(reader::FontEdit {
                bold: Some(true),
                ..Default::default()
            }),
            ..Default::default()
        }),
    );
    vm.set_style_on_sheet(
        "sheet1",
        5,
        5,
        5,
        5,
        &style_attr_edit(StyleAttrEdit {
            font: Some(reader::FontEdit {
                bold: Some(true),
                ..Default::default()
            }),
            ..Default::default()
        }),
    );
    let indices = vm.xl.cell_style_indices.clone();
    let (_, effective) = resolve_pending_style_attrs(&vm, XLSX_STYLES.as_bytes(), &indices)
        .unwrap()
        .expect("pending edit");
    assert_eq!(effective["sheet1"][&(1, 1)], effective["sheet1"][&(5, 5)]);
}

#[test]
fn resolve_pending_style_attrs_never_mutates_the_index_of_an_untouched_cell() {
    let mut vm = Vm::new();
    vm.set_style_on_sheet(
        "sheet1",
        1,
        1,
        1,
        1,
        &style_attr_edit(StyleAttrEdit {
            font: Some(reader::FontEdit {
                bold: Some(true),
                ..Default::default()
            }),
            ..Default::default()
        }),
    );
    let indices = vm.xl.cell_style_indices.clone();
    let (_, effective) = resolve_pending_style_attrs(&vm, XLSX_STYLES.as_bytes(), &indices)
        .unwrap()
        .expect("pending edit");
    assert_ne!(effective["sheet1"][&(1, 1)], 0);
    assert!(!effective.get("sheet1").unwrap().contains_key(&(2, 2)));
}

#[test]
fn resolve_pending_style_attrs_chains_onto_the_number_format_passs_own_output() {
    // The mandatory chaining fix: a cell edited by BOTH set_number_format and
    // set_style before one save must end up with both changes, not just
    // whichever pass ran last starting fresh from the original bytes.
    let mut vm = Vm::new();
    vm.set_number_format_on_sheet("sheet1", 1, 1, 1, 1, "#,##0.00");
    vm.set_style_on_sheet(
        "sheet1",
        1,
        1,
        1,
        1,
        &style_attr_edit(StyleAttrEdit {
            font: Some(reader::FontEdit {
                bold: Some(true),
                ..Default::default()
            }),
            ..Default::default()
        }),
    );
    let (numfmt_xml, numfmt_indices) =
        resolve_pending_number_formats(&vm, XLSX_STYLES.as_bytes()).expect("pending edit");
    let (final_xml, final_indices) =
        resolve_pending_style_attrs(&vm, numfmt_xml.as_bytes(), &numfmt_indices)
            .unwrap()
            .expect("pending edit");
    let idx = final_indices["sheet1"][&(1, 1)] as usize;
    let xfs = reader::extract_cell_xfs(&final_xml);
    let xf = &xfs[idx];
    assert!(xf.contains("numFmtId=\"4\""), "numFmtId lost: {xf}");
    let font_id = reader::span_attr_u32(xf, "fontId") as usize;
    let fonts = reader::extract_records(&final_xml, "fonts", "font");
    assert!(
        fonts[font_id].contains("<b val=\"1\"/>"),
        "font edit lost: {}",
        fonts[font_id]
    );
}

#[test]
fn resolve_pending_style_attrs_alignment_merges_onto_a_real_fixture_shaped_xf() {
    let source = concat!(
        "<styleSheet>",
        "<fonts count=\"1\"><font/></fonts>",
        "<fills count=\"1\"><fill><patternFill patternType=\"none\"/></fill></fills>",
        "<borders count=\"1\"><border><left/><right/><top/><bottom/><diagonal/></border></borders>",
        "<cellStyleXfs count=\"1\"><xf/></cellStyleXfs>",
        "<cellXfs count=\"1\"><xf><alignment vertical=\"center\"/></xf></cellXfs>",
        "</styleSheet>",
    );
    let mut vm = Vm::new();
    vm.set_style_on_sheet(
        "sheet1",
        1,
        1,
        1,
        1,
        &style_attr_edit(StyleAttrEdit {
            alignment: Some(reader::AlignmentEdit {
                horizontal: Some("center".to_string()),
                ..Default::default()
            }),
            ..Default::default()
        }),
    );
    let indices = vm.xl.cell_style_indices.clone();
    let (new_xml, _) = resolve_pending_style_attrs(&vm, source.as_bytes(), &indices)
        .unwrap()
        .expect("pending edit");
    assert!(new_xml.contains("vertical=\"center\""));
    assert!(new_xml.contains("horizontal=\"center\""));
}

// ── 0.15.0-C1: named-style apply, copy_style ─────────────────────────────────

/// `fixture4_hyperlink_comment_name.xlsm`'s real `xl/styles.xml` shape (font
/// index/xfId/cellStyle name verified directly against that fixture).
const FIXTURE4_SHAPED_STYLES: &str = concat!(
    "<styleSheet>",
    "<fonts count=\"3\">",
    "<font><sz val=\"12\"/><color theme=\"1\"/><name val=\"游ゴシック\"/></font>",
    "<font><sz val=\"6\"/><name val=\"游ゴシック\"/></font>",
    "<font><u/><sz val=\"12\"/><color theme=\"10\"/><name val=\"游ゴシック\"/></font>",
    "</fonts>",
    "<fills count=\"1\"><fill><patternFill patternType=\"none\"/></fill></fills>",
    "<borders count=\"1\"><border><left/><right/><top/><bottom/><diagonal/></border></borders>",
    "<cellStyleXfs count=\"2\">",
    "<xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"><alignment vertical=\"center\"/></xf>",
    "<xf numFmtId=\"0\" fontId=\"2\" fillId=\"0\" borderId=\"0\" applyNumberFormat=\"0\" \
           applyFill=\"0\" applyBorder=\"0\" applyAlignment=\"0\" applyProtection=\"0\">\
           <alignment vertical=\"center\"/></xf>",
    "</cellStyleXfs>",
    "<cellXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\">\
           <alignment vertical=\"center\"/></xf></cellXfs>",
    "<cellStyles count=\"2\">",
    "<cellStyle name=\"ハイパーリンク\" xfId=\"1\" builtinId=\"8\"/>",
    "<cellStyle name=\"標準\" xfId=\"0\" builtinId=\"0\"/>",
    "</cellStyles>",
    "</styleSheet>",
);

#[test]
fn resolve_pending_style_attrs_applies_a_real_fixture_shaped_named_style() {
    let mut vm = Vm::new();
    vm.set_style_on_sheet(
        "sheet1",
        1,
        1,
        1,
        1,
        &style_attr_edit(StyleAttrEdit {
            named_style: Some("ハイパーリンク".to_string()),
            ..Default::default()
        }),
    );
    let indices = vm.xl.cell_style_indices.clone();
    let (new_xml, effective) =
        resolve_pending_style_attrs(&vm, FIXTURE4_SHAPED_STYLES.as_bytes(), &indices)
            .unwrap()
            .expect("pending edit");
    let idx = effective["sheet1"][&(1, 1)] as usize;
    let xfs = reader::extract_cell_xfs(&new_xml);
    let xf = &xfs[idx];
    // Matches real Excel's own behavior: the named style's fontId is baked directly
    // onto the cell's cellXfs entry, not left to xfId-based inheritance alone.
    assert!(xf.contains("xfId=\"1\""), "xfId not set: {xf}");
    assert_eq!(
        reader::span_attr_u32(xf, "fontId"),
        2,
        "fontId not baked in: {xf}"
    );
}

#[test]
fn resolve_pending_style_attrs_errors_on_an_unknown_named_style() {
    let mut vm = Vm::new();
    vm.set_style_on_sheet(
        "sheet1",
        1,
        1,
        1,
        1,
        &style_attr_edit(StyleAttrEdit {
            named_style: Some("Bad".to_string()),
            ..Default::default()
        }),
    );
    let indices = vm.xl.cell_style_indices.clone();
    let err =
        resolve_pending_style_attrs(&vm, FIXTURE4_SHAPED_STYLES.as_bytes(), &indices).unwrap_err();
    assert!(
        err.contains("Bad"),
        "error should name the missing style: {err}"
    );
}

#[test]
fn resolve_pending_style_attrs_applies_named_style_before_other_fields_on_the_same_edit() {
    // font=bold on the SAME edit as named_style must apply ON TOP of the named
    // style's own baked-in font, not be discarded by it.
    let mut vm = Vm::new();
    vm.set_style_on_sheet(
        "sheet1",
        1,
        1,
        1,
        1,
        &style_attr_edit(StyleAttrEdit {
            named_style: Some("ハイパーリンク".to_string()),
            font: Some(reader::FontEdit {
                bold: Some(true),
                ..Default::default()
            }),
            ..Default::default()
        }),
    );
    let indices = vm.xl.cell_style_indices.clone();
    let (new_xml, effective) =
        resolve_pending_style_attrs(&vm, FIXTURE4_SHAPED_STYLES.as_bytes(), &indices)
            .unwrap()
            .expect("pending edit");
    let idx = effective["sheet1"][&(1, 1)] as usize;
    let xfs = reader::extract_cell_xfs(&new_xml);
    let xf = &xfs[idx];
    assert!(xf.contains("xfId=\"1\""), "named style lost: {xf}");
    let font_id = reader::span_attr_u32(xf, "fontId") as usize;
    let fonts = reader::extract_records(&new_xml, "fonts", "font");
    // Cloned from font index 2 (the hyperlink font: underlined, theme-colored) with
    // bold ADDED, not replaced by a from-scratch font.
    assert!(fonts[font_id].contains("<b/>") || fonts[font_id].contains("<b val=\"1\"/>"));
    assert!(
        fonts[font_id].contains("<u/>"),
        "underline lost: {}",
        fonts[font_id]
    );
    assert!(
        fonts[font_id].contains("theme=\"10\""),
        "theme color lost: {}",
        fonts[font_id]
    );
}

#[test]
fn resolve_pending_style_copies_returns_none_with_no_pending_edits() {
    let vm = Vm::new();
    let indices = vm.xl.cell_style_indices.clone();
    assert!(resolve_pending_style_copies(&vm, &indices).is_none());
}

#[test]
fn resolve_pending_style_copies_points_dest_at_the_resolved_source_index() {
    let mut vm = Vm::new();
    vm.xl.cell_style_indices.insert(
        "sheet1".to_string(),
        std::collections::HashMap::from([((1, 1), 7u32)]),
    );
    vm.copy_style_on_sheet("sheet1", (1, 1), 2, 2, 2, 2);
    let indices = vm.xl.cell_style_indices.clone();
    let effective = resolve_pending_style_copies(&vm, &indices).expect("pending copy");
    assert_eq!(effective["sheet1"][&(2, 2)], 7);
    // Source cell itself is untouched.
    assert_eq!(effective["sheet1"][&(1, 1)], 7);
}

#[test]
fn resolve_pending_style_copies_picks_up_a_pending_edit_on_the_source_not_just_its_resolved_index()
{
    // The critical Finding-1-shaped case: set_style on the source, then copy_style
    // from it, before any save -- the copy must see the NEW style, not the stale
    // pre-edit one. Simulated here by chaining resolve_pending_style_attrs's own
    // output into resolve_pending_style_copies, exactly like save_xlsx_impl does.
    let mut vm = Vm::new();
    vm.set_style_on_sheet(
        "sheet1",
        1,
        1,
        1,
        1,
        &style_attr_edit(StyleAttrEdit {
            font: Some(reader::FontEdit {
                bold: Some(true),
                ..Default::default()
            }),
            ..Default::default()
        }),
    );
    vm.copy_style_on_sheet("sheet1", (1, 1), 2, 2, 2, 2);

    let starting_indices = vm.xl.cell_style_indices.clone();
    let (_, style_attrs_effective) =
        resolve_pending_style_attrs(&vm, XLSX_STYLES.as_bytes(), &starting_indices)
            .unwrap()
            .expect("pending style edit");
    let final_effective =
        resolve_pending_style_copies(&vm, &style_attrs_effective).expect("pending copy");
    assert_eq!(
        final_effective["sheet1"][&(2, 2)],
        style_attrs_effective["sheet1"][&(1, 1)],
        "copy_style should point at the source's NEWLY resolved (bold) index, not a stale one"
    );
    assert_ne!(final_effective["sheet1"][&(2, 2)], 0);
}

#[test]
fn resolve_pending_style_copies_never_mutates_an_untouched_cell() {
    let mut vm = Vm::new();
    vm.xl.cell_style_indices.insert(
        "sheet1".to_string(),
        std::collections::HashMap::from([((1, 1), 7u32), ((3, 3), 9u32)]),
    );
    vm.copy_style_on_sheet("sheet1", (1, 1), 2, 2, 2, 2);
    let indices = vm.xl.cell_style_indices.clone();
    let effective = resolve_pending_style_copies(&vm, &indices).expect("pending copy");
    assert_eq!(effective["sheet1"][&(3, 3)], 9);
}

// ── 0.15.0-C2: resolve_pending_row_column_styles ─────────────────────────────

#[test]
fn resolve_pending_row_column_styles_returns_none_with_no_pending_edits() {
    let vm = Vm::new();
    assert!(
        resolve_pending_row_column_styles(
            &vm,
            XLSX_STYLES.as_bytes(),
            &vm.xl.row_styles,
            &vm.xl.column_styles
        )
        .unwrap()
        .is_none()
    );
}

#[test]
fn resolve_pending_row_column_styles_resolves_a_row_style() {
    let mut vm = Vm::new();
    vm.set_row_style_on_sheet(
        "sheet1",
        3,
        &style_attr_edit(StyleAttrEdit {
            font: Some(reader::FontEdit {
                bold: Some(true),
                ..Default::default()
            }),
            ..Default::default()
        }),
    );
    let (new_xml, rows, cols) = resolve_pending_row_column_styles(
        &vm,
        XLSX_STYLES.as_bytes(),
        &vm.xl.row_styles,
        &vm.xl.column_styles,
    )
    .unwrap()
    .expect("pending row edit");
    assert!(new_xml.contains("<b val=\"1\"/>"));
    assert_ne!(rows["sheet1"][&3], 0);
    assert!(cols.is_empty() || cols["sheet1"].is_empty());
}

#[test]
fn resolve_pending_row_column_styles_resolves_a_column_style() {
    let mut vm = Vm::new();
    vm.set_column_style_on_sheet(
        "sheet1",
        2,
        &style_attr_edit(StyleAttrEdit {
            fill: Some(FillEdit {
                color_argb: "FF4472C4".to_string(),
            }),
            ..Default::default()
        }),
    );
    let (new_xml, _, cols) = resolve_pending_row_column_styles(
        &vm,
        XLSX_STYLES.as_bytes(),
        &vm.xl.row_styles,
        &vm.xl.column_styles,
    )
    .unwrap()
    .expect("pending column edit");
    assert!(new_xml.contains("<fgColor rgb=\"FF4472C4\"/>"));
    assert_eq!(cols["sheet1"], vec![(2, 2, 1)]);
}

#[test]
fn resolve_pending_row_column_styles_splits_an_existing_column_range_when_setting_one_column() {
    let mut vm = Vm::new();
    vm.xl
        .column_styles
        .insert("sheet1".to_string(), vec![(1, 10, 3u32)]);
    vm.set_column_style_on_sheet(
        "sheet1",
        5,
        &style_attr_edit(StyleAttrEdit {
            font: Some(reader::FontEdit {
                bold: Some(true),
                ..Default::default()
            }),
            ..Default::default()
        }),
    );
    let (_, _, cols) = resolve_pending_row_column_styles(
        &vm,
        XLSX_STYLES.as_bytes(),
        &vm.xl.row_styles,
        &vm.xl.column_styles,
    )
    .unwrap()
    .expect("pending column edit");
    let mut ranges = cols["sheet1"].clone();
    ranges.sort();
    // The (1,10,3) range splits into (1,4,3) and (6,10,3), plus a fresh (5,5,new)
    // singleton for the touched column -- columns 1-4 and 6-10 keep the ORIGINAL
    // style index 3 unchanged, only column 5 gets the new one.
    assert_eq!(ranges.len(), 3);
    assert!(ranges.contains(&(1, 4, 3)));
    assert!(ranges.contains(&(6, 10, 3)));
    let touched = ranges
        .iter()
        .find(|&&(min, max, _)| min == 5 && max == 5)
        .expect("a (5,5,_) singleton for the touched column");
    assert_ne!(touched.2, 3);
}

#[test]
fn resolve_pending_row_column_styles_chains_onto_the_style_attrs_passs_own_output() {
    // The mandatory chaining fix (0.15.0-B's own Finding 1, extended here): a cell
    // touched by set_style AND a row touched by set_row_style before one save must
    // resolve into the SAME cellXfs/fonts/fills/borders tables, not two independent
    // ones that could mint near-duplicate records or collide on index.
    let mut vm = Vm::new();
    vm.set_style_on_sheet(
        "sheet1",
        1,
        1,
        1,
        1,
        &style_attr_edit(StyleAttrEdit {
            font: Some(reader::FontEdit {
                bold: Some(true),
                ..Default::default()
            }),
            ..Default::default()
        }),
    );
    vm.set_row_style_on_sheet(
        "sheet1",
        9,
        &style_attr_edit(StyleAttrEdit {
            font: Some(reader::FontEdit {
                bold: Some(true),
                ..Default::default()
            }),
            ..Default::default()
        }),
    );
    let starting_indices = vm.xl.cell_style_indices.clone();
    let (style_attrs_xml, style_attrs_effective) =
        resolve_pending_style_attrs(&vm, XLSX_STYLES.as_bytes(), &starting_indices)
            .unwrap()
            .expect("pending style edit");
    let (_, rows, _) = resolve_pending_row_column_styles(
        &vm,
        style_attrs_xml.as_bytes(),
        &vm.xl.row_styles,
        &vm.xl.column_styles,
    )
    .unwrap()
    .expect("pending row edit");
    // Both edits request the identical bold-only change, so they must dedup onto
    // the SAME cellXf index the cell-level pass already minted -- not a second,
    // near-duplicate record.
    assert_eq!(rows["sheet1"][&9], style_attrs_effective["sheet1"][&(1, 1)]);
}

#[test]
fn copy_style_on_a_from_scratch_vm_survives_a_save_and_reload() {
    let mut vm = Vm::new();
    vm.cells_mut().insert(
        (1, 1),
        CellContent {
            formula: None,
            value: Variant::Str("styled".into()),
        },
    );
    vm.cells_mut().insert(
        (2, 2),
        CellContent {
            formula: None,
            value: Variant::Str("plain".into()),
        },
    );
    vm.set_style_on_sheet(
        "sheet1",
        1,
        1,
        1,
        1,
        &style_attr_edit(StyleAttrEdit {
            font: Some(reader::FontEdit {
                bold: Some(true),
                ..Default::default()
            }),
            ..Default::default()
        }),
    );
    vm.copy_style_on_sheet("sheet1", (1, 1), 2, 2, 2, 2);

    let path = "/tmp/elixcee_test_copy_style_from_scratch.xlsx";
    save_workbook_impl(&vm, path).expect("save should succeed");

    let bytes = std::fs::read(path).expect("read output");
    let mut zip = zip::ZipArchive::new(std::io::Cursor::new(bytes)).expect("open zip");
    let mut styles_xml = String::new();
    std::io::Read::read_to_string(
        &mut zip.by_name("xl/styles.xml").expect("styles.xml"),
        &mut styles_xml,
    )
    .expect("read styles.xml");
    assert!(styles_xml.contains("<b val=\"1\"/>"));

    let mut sheet_xml = String::new();
    std::io::Read::read_to_string(
        &mut zip.by_name("xl/worksheets/sheet1.xml").expect("sheet1.xml"),
        &mut sheet_xml,
    )
    .expect("read sheet1.xml");
    // Both cells must share the SAME non-default style index.
    let a1_style = sheet_xml
        .split("r=\"A1\"")
        .nth(1)
        .and_then(|s| s.split('>').next())
        .and_then(|s| s.split("s=\"").nth(1))
        .and_then(|s| s.split('"').next())
        .expect("A1 has an s= attribute");
    let b2_style = sheet_xml
        .split("r=\"B2\"")
        .nth(1)
        .and_then(|s| s.split('>').next())
        .and_then(|s| s.split("s=\"").nth(1))
        .and_then(|s| s.split('"').next())
        .expect("B2 has an s= attribute");
    assert_eq!(a1_style, b2_style);
    assert_ne!(a1_style, "0");

    let _ = std::fs::remove_file(path);
}

#[test]
fn set_style_on_a_from_scratch_vm_survives_a_save_and_reload() {
    let mut vm = Vm::new();
    vm.cells_mut().insert(
        (1, 1),
        CellContent {
            formula: None,
            value: Variant::Str("hi".into()),
        },
    );
    vm.set_style_on_sheet(
        "sheet1",
        1,
        1,
        1,
        1,
        &style_attr_edit(StyleAttrEdit {
            font: Some(reader::FontEdit {
                bold: Some(true),
                ..Default::default()
            }),
            ..Default::default()
        }),
    );

    let path = "/tmp/elixcee_test_set_style_from_scratch.xlsx";
    save_workbook_impl(&vm, path).expect("save should succeed");

    let bytes = std::fs::read(path).expect("read output");
    let mut zip = zip::ZipArchive::new(std::io::Cursor::new(bytes)).expect("open zip");
    let mut styles_xml = String::new();
    std::io::Read::read_to_string(
        &mut zip.by_name("xl/styles.xml").expect("styles.xml"),
        &mut styles_xml,
    )
    .expect("read styles.xml");
    assert!(styles_xml.contains("<b val=\"1\"/>"));

    let _ = std::fs::remove_file(path);
}

#[test]
fn set_row_style_and_set_column_style_survive_a_save_and_reload() {
    let mut vm = Vm::new();
    vm.set_row_style_on_sheet(
        "sheet1",
        3,
        &style_attr_edit(StyleAttrEdit {
            font: Some(reader::FontEdit {
                bold: Some(true),
                ..Default::default()
            }),
            ..Default::default()
        }),
    );
    vm.set_column_style_on_sheet(
        "sheet1",
        2,
        &style_attr_edit(StyleAttrEdit {
            fill: Some(FillEdit {
                color_argb: "FF4472C4".to_string(),
            }),
            ..Default::default()
        }),
    );

    let path = "/tmp/elixcee_test_row_column_style_from_scratch.xlsx";
    save_workbook_impl(&vm, path).expect("save should succeed");

    let bytes = std::fs::read(path).expect("read output");
    let mut zip = zip::ZipArchive::new(std::io::Cursor::new(bytes)).expect("open zip");
    let mut styles_xml = String::new();
    std::io::Read::read_to_string(
        &mut zip.by_name("xl/styles.xml").expect("styles.xml"),
        &mut styles_xml,
    )
    .expect("read styles.xml");
    assert!(styles_xml.contains("<b val=\"1\"/>"));
    assert!(styles_xml.contains("<fgColor rgb=\"FF4472C4\"/>"));

    let mut sheet_xml = String::new();
    std::io::Read::read_to_string(
        &mut zip.by_name("xl/worksheets/sheet1.xml").expect("sheet1.xml"),
        &mut sheet_xml,
    )
    .expect("read sheet1.xml");
    assert!(sheet_xml.contains("customFormat=\"1\""));
    assert!(sheet_xml.contains("<row r=\"3\""));
    assert!(sheet_xml.contains("<col min=\"2\" max=\"2\""));

    let _ = std::fs::remove_file(path);
}

#[test]
fn a_cells_own_set_style_wins_over_its_rows_default_style_on_reload() {
    // Real Excel precedence: a cell's own explicit s= always overrides its row's
    // customFormat default -- this project's job is only to persist both facts
    // independently (row_styles vs. cell_style_indices are separate fields), never
    // to resolve precedence itself.
    let mut vm = Vm::new();
    vm.cells_mut().insert(
        (3, 1),
        CellContent {
            formula: None,
            value: Variant::Str("own style".into()),
        },
    );
    vm.set_style_on_sheet(
        "sheet1",
        3,
        1,
        3,
        1,
        &style_attr_edit(StyleAttrEdit {
            font: Some(reader::FontEdit {
                italic: Some(true),
                ..Default::default()
            }),
            ..Default::default()
        }),
    );
    vm.set_row_style_on_sheet(
        "sheet1",
        3,
        &style_attr_edit(StyleAttrEdit {
            font: Some(reader::FontEdit {
                bold: Some(true),
                ..Default::default()
            }),
            ..Default::default()
        }),
    );

    let path = "/tmp/elixcee_test_row_style_vs_cell_style_precedence.xlsx";
    save_workbook_impl(&vm, path).expect("save should succeed");

    let bytes = std::fs::read(path).expect("read output");
    let mut zip = zip::ZipArchive::new(std::io::Cursor::new(bytes)).expect("open zip");
    let mut sheet_xml = String::new();
    std::io::Read::read_to_string(
        &mut zip.by_name("xl/worksheets/sheet1.xml").expect("sheet1.xml"),
        &mut sheet_xml,
    )
    .expect("read sheet1.xml");
    // The <row> element carries the row's own default style index...
    let row_style = sheet_xml
        .split("<row r=\"3\"")
        .nth(1)
        .and_then(|s| s.split('>').next())
        .and_then(|s| s.split("s=\"").nth(1))
        .and_then(|s| s.split('"').next())
        .expect("row 3 has an s= attribute")
        .to_string();
    // ...and the cell keeps its OWN, different style index, not the row's.
    let cell_style = sheet_xml
        .split("r=\"A3\"")
        .nth(1)
        .and_then(|s| s.split('>').next())
        .and_then(|s| s.split("s=\"").nth(1))
        .and_then(|s| s.split('"').next())
        .expect("A3 has an s= attribute");
    assert_ne!(row_style, cell_style);

    let _ = std::fs::remove_file(path);
}

#[test]
fn insert_rows_on_sheet_shifts_row_styles() {
    let mut vm = Vm::new();
    vm.xl.row_styles.insert(
        "sheet1".to_string(),
        std::collections::HashMap::from([(5u32, 3u32)]),
    );
    vm.insert_rows_on_sheet("sheet1", 1, 2).unwrap();
    assert_eq!(vm.xl.row_styles.get("sheet1").unwrap().get(&7), Some(&3));
    assert!(!vm.xl.row_styles.get("sheet1").unwrap().contains_key(&5));
}

#[test]
fn delete_rows_on_sheet_drops_a_row_style_inside_the_deleted_band() {
    let mut vm = Vm::new();
    vm.xl.row_styles.insert(
        "sheet1".to_string(),
        std::collections::HashMap::from([(5u32, 3u32)]),
    );
    vm.delete_rows_on_sheet("sheet1", 4, 3).unwrap();
    assert!(vm.xl.row_styles.get("sheet1").unwrap().is_empty());
}

#[test]
fn insert_cols_on_sheet_shifts_column_styles() {
    let mut vm = Vm::new();
    vm.xl
        .column_styles
        .insert("sheet1".to_string(), vec![(3, 5, 3u32)]);
    vm.insert_cols_on_sheet("sheet1", 1, 2).unwrap();
    assert_eq!(vm.xl.column_styles.get("sheet1").unwrap(), &vec![(5, 7, 3)]);
}

#[test]
fn rename_sheet_re_keys_row_styles_and_column_styles() {
    let mut vm = Vm::new();
    vm.xl.row_styles.insert(
        "sheet1".to_string(),
        std::collections::HashMap::from([(3u32, 5u32)]),
    );
    vm.xl
        .column_styles
        .insert("sheet1".to_string(), vec![(1, 2, 7)]);
    vm.xl.pending_row_styles.insert(
        "sheet1".to_string(),
        std::collections::HashMap::from([(9u32, StyleAttrEdit::default())]),
    );
    vm.rename_sheet("Sheet1", "Renamed").unwrap();
    assert!(!vm.xl.row_styles.contains_key("sheet1"));
    assert_eq!(vm.xl.row_styles.get("renamed").unwrap().get(&3), Some(&5));
    assert_eq!(
        vm.xl.column_styles.get("renamed").unwrap(),
        &vec![(1, 2, 7)]
    );
    assert!(
        vm.xl
            .pending_row_styles
            .get("renamed")
            .unwrap()
            .contains_key(&9)
    );
}

#[test]
fn remove_sheet_clears_row_styles_and_column_styles() {
    // delete_sheet no-ops on the ACTIVE sheet (matches every other remove_sheet
    // test in this codebase) -- "Sheet1" stays active by construction, so create
    // and delete a second, non-active sheet instead.
    let mut vm = Vm::new();
    vm.ensure_sheet("Sheet2");
    vm.xl.row_styles.insert(
        "sheet2".to_string(),
        std::collections::HashMap::from([(3u32, 5u32)]),
    );
    vm.xl
        .column_styles
        .insert("sheet2".to_string(), vec![(1, 2, 7)]);
    vm.delete_sheet("Sheet2").unwrap();
    assert!(!vm.xl.row_styles.contains_key("sheet2"));
    assert!(!vm.xl.column_styles.contains_key("sheet2"));
}

#[test]
fn test_save_ods_roundtrip() {
    use calamine::{Reader, open_workbook_auto};

    let mut vm = Vm::new();
    vm.cells_mut().insert(
        (1, 1),
        CellContent {
            formula: None,
            value: Variant::Integer(42),
        },
    );
    vm.cells_mut().insert(
        (1, 2),
        CellContent {
            formula: None,
            value: Variant::Str("hello".into()),
        },
    );
    vm.cells_mut().insert(
        (2, 1),
        CellContent {
            formula: None,
            value: Variant::Boolean(true),
        },
    );

    let path = "/tmp/elixcee_test_ods.ods";
    save_workbook_impl(&vm, path).expect("ODS save should succeed");

    // Reload with calamine
    let mut wb = open_workbook_auto(path).expect("ODS open should succeed");
    let range = wb.worksheet_range("sheet1").expect("sheet1 should exist");
    let cells: Vec<_> = range.cells().collect();
    assert!(!cells.is_empty(), "ODS file should have cells");
}

#[test]
fn test_save_workbook_multi_sheet() {
    let mut vm = Vm::new();
    vm.cells_mut().insert(
        (1, 1),
        CellContent {
            formula: None,
            value: Variant::Integer(1),
        },
    );
    vm.ensure_sheet("sheet2");
    let prev = vm.active_sheet.clone();
    vm.active_sheet = "sheet2".into();
    vm.cells_mut().insert(
        (1, 1),
        CellContent {
            formula: None,
            value: Variant::Integer(2),
        },
    );
    vm.active_sheet = prev;

    let path = "/tmp/elixcee_test_multisheet.xlsx";
    save_workbook_impl(&vm, path).expect("save should succeed");

    let mut wb: Xlsx<_> = open_workbook(path).expect("open should succeed");
    assert!(wb.worksheet_range("sheet1").is_ok(), "sheet1 should exist");
    assert!(wb.worksheet_range("sheet2").is_ok(), "sheet2 should exist");
}

// 0.10.0-A: build_xlsx_workbook must preserve a surviving sheet's original sheetId
// (see WorksheetOrigin's own doc comment for why -- this is the one identifier
// snapshot.rs's stable_id already treats as cross-save-stable) instead of always
// renumbering positionally, while a sheet with no known origin still gets a fresh,
// non-colliding id.
#[test]
fn build_xlsx_workbook_preserves_original_sheet_ids_and_assigns_fresh_ones_for_new_sheets() {
    let mut origins = std::collections::HashMap::new();
    origins.insert(
        "sheet1".to_string(),
        WorksheetOrigin {
            original_sheet_id: Some("7".to_string()),
            original_workbook_rel_id: Some("rId3".to_string()),
            original_part_name: Some("xl/worksheets/sheet2.xml".to_string()),
            original_display_name: Some("Sheet1".to_string()),
        },
    );
    origins.insert(
        "sheet2".to_string(),
        WorksheetOrigin {
            original_sheet_id: Some("2".to_string()),
            original_workbook_rel_id: None,
            original_part_name: None,
            original_display_name: None,
        },
    );
    // "newsheet" is deliberately absent from `origins` -- a sheet created purely
    // in-VBA, or one populate_from_sheets never saw.
    let plans = plan_worksheet_output(
        &[
            "sheet1".to_string(),
            "sheet2".to_string(),
            "newsheet".to_string(),
        ],
        &origins,
        &[],
    );
    let xml = build_xlsx_workbook(&plans, &[], &OpaqueWorkbookFragments::default());

    assert!(
        xml.contains("<sheet name=\"Sheet1\" sheetId=\"7\" r:id=\"rId1\"/>"),
        "expected sheet1 to keep its original sheetId 7 and original-case display name: {xml}"
    );
    assert!(
        xml.contains("<sheet name=\"sheet2\" sheetId=\"2\" r:id=\"rId2\"/>"),
        "expected sheet2 (no display name recorded) to fall back to its lookup key: {xml}"
    );
    // Fresh id must not collide with any preserved original id (max is 7) --
    // asserting it's strictly greater than 7 rather than a specific number, since
    // the exact fresh value is an implementation detail this test shouldn't pin down.
    let newsheet_id: u32 = xml
        .lines()
        .find(|l| l.contains("name=\"newsheet\""))
        .and_then(|l| l.split("sheetId=\"").nth(1))
        .and_then(|rest| rest.split('"').next())
        .and_then(|id| id.parse().ok())
        .expect("newsheet should have a numeric sheetId");
    assert!(
        newsheet_id > 7,
        "fresh sheetId {newsheet_id} must not collide with the highest preserved original id (7)"
    );
    assert!(
        xml.contains("r:id=\"rId3\""),
        "newsheet's r:id must still be positional: {xml}"
    );

    // 0.10.0-D, D1: sheet1's output part name is its ORIGIN's part name
    // (sheet2.xml), not a position-derived sheet1.xml.
    assert_eq!(plans[0].output_part_name, "xl/worksheets/sheet2.xml");
    assert!(plans[0].is_existing);
    // sheet2 has a sheetId but no original_part_name (e.g. an .ods-sourced origin) --
    // treated as needing a fresh part name, same as a brand-new sheet.
    assert!(!plans[1].is_existing);
    // newsheet's fresh part name must not collide with sheet1's real original
    // (sheet2.xml) -- it starts counting from that number, not from 0.
    assert_ne!(plans[2].output_part_name, "xl/worksheets/sheet2.xml");
    assert_ne!(plans[1].output_part_name, plans[2].output_part_name);
}

#[test]
fn build_xlsx_workbook_assigns_sequential_ids_when_no_sheet_has_a_known_origin() {
    let origins = std::collections::HashMap::new();
    let plans = plan_worksheet_output(&["a".to_string(), "b".to_string()], &origins, &[]);
    let xml = build_xlsx_workbook(&plans, &[], &OpaqueWorkbookFragments::default());
    assert!(
        xml.contains("<sheet name=\"a\" sheetId=\"1\" r:id=\"rId1\"/>"),
        "{xml}"
    );
    assert!(
        xml.contains("<sheet name=\"b\" sheetId=\"2\" r:id=\"rId2\"/>"),
        "{xml}"
    );
}

#[test]
fn external_references_rewrite_to_fresh_carried_relationship_ids() {
    let owner = r#"<externalReferences xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><externalReference r:id="rId9"/></externalReferences>"#;
    let rels = r#"<Relationships><Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink" Target="externalLinks/externalLink1.xml"/></Relationships>"#;
    let carried = vec![(
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink"
            .to_string(),
        "externalLinks/externalLink1.xml".to_string(),
    )];
    let rewritten =
        rewrite_external_references_xml(owner, rels, &carried, 8).expect("owner should map");
    assert!(rewritten.contains(r#"r:id="rId8""#), "{rewritten}");
    assert!(!rewritten.contains(r#"r:id="rId9""#), "{rewritten}");
}

#[test]
fn external_references_are_dropped_when_their_relationship_is_not_carried() {
    let owner = r#"<externalReferences xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><externalReference r:id="rId9"/></externalReferences>"#;
    let rels = r#"<Relationships><Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink" Target="https://example.invalid/book.xlsx"/></Relationships>"#;
    assert!(rewrite_external_references_xml(owner, rels, &[], 8).is_none());
}

#[test]
fn relationship_owner_requires_a_surviving_internal_target() {
    let owner = r#"<drawing xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId4"/>"#;
    let rels = r#"<Relationships><Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/></Relationships>"#;
    let mut surviving = std::collections::HashSet::new();
    surviving.insert("xl/drawings/drawing1.xml".to_string());
    let mut relationship_parts = std::collections::HashMap::new();
    relationship_parts.insert(
        "xl/drawings/_rels/drawing1.xml.rels".to_string(),
        "<Relationships/>".to_string(),
    );
    assert!(relationship_owner_graph_is_connected(
        owner,
        rels,
        "xl/worksheets/_rels/sheet1.xml.rels",
        &relationship_parts,
        &surviving
    ));
    surviving.clear();
    assert!(!relationship_owner_graph_is_connected(
        owner,
        rels,
        "xl/worksheets/_rels/sheet1.xml.rels",
        &relationship_parts,
        &surviving
    ));
}

#[test]
fn merge_rect_to_a1_formats_a_multi_cell_range() {
    assert_eq!(merge_rect_to_a1(&((1, 2), (1, 4))), "B1:D1");
}

#[test]
fn merge_rect_to_a1_formats_a_single_cell_range() {
    assert_eq!(merge_rect_to_a1(&((3, 3), (3, 3))), "C3:C3");
}

/// The case formal/tla/SafeSave.tla rules out: writing into an existing
/// destination leaves it damaged if the write fails part way. A hard link to
/// the old file keeps its content only when the destination is replaced.
#[cfg(unix)]
#[test]
fn delimited_export_and_repair_replace_an_existing_output() {
    let dir = std::env::temp_dir().join(format!("elixcee-replace-{}", std::process::id()));
    std::fs::create_dir_all(&dir).unwrap();
    let path = |name: &str| dir.join(name).to_str().unwrap().to_string();
    let source = path("in.xlsx");
    let mut vm = Vm::new();
    vm.set_cell_value(1, 1, Variant::Integer(1)).unwrap();
    save_xlsx_impl(&vm, &source, true, true, false).unwrap();

    let check = |output: &str, write: &dyn Fn()| {
        let kept = format!("{output}.old");
        std::fs::write(output, b"old content").unwrap();
        std::fs::hard_link(output, &kept).unwrap();
        write();
        assert_ne!(std::fs::read(output).unwrap(), b"old content");
        assert_eq!(std::fs::read(&kept).unwrap(), b"old content", "{output}");
    };
    let csv = path("out.csv");
    check(&csv, &|| {
        delimited::xlsx_to_delimited(&source, &csv, None, &Default::default()).unwrap();
    });
    let repaired = path("out.xlsx");
    check(&repaired, &|| {
        repair::repair_path(&source, &repaired, true).unwrap();
    });

    // A new file gets the same permissions as any other new file.
    use std::os::unix::fs::PermissionsExt;
    let mode = |p: &str| std::fs::metadata(p).unwrap().permissions().mode();
    let plain = path("plain");
    std::fs::write(&plain, b"x").unwrap();
    let fresh = path("fresh.csv");
    delimited::xlsx_to_delimited(&source, &fresh, None, &Default::default()).unwrap();
    assert_eq!(mode(&fresh), mode(&plain));
    std::fs::remove_dir_all(&dir).unwrap();
}
