//! Damage a hand-built package in many ways, then run `repair` and
//! `validate` on each: neither may panic, and whatever repair returns must
//! be a package that validate can open.

use std::io::{Cursor, Write};

use elixcee::{repair, validate};

const X: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#;
const MAIN: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const R: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const PR: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
const CT: &str = "http://schemas.openxmlformats.org/package/2006/content-types";

fn base() -> Vec<(String, String)> {
    let rel = |id: &str, ty: &str, target: &str| {
        format!(r#"<Relationship Id="{id}" Type="{R}/{ty}" Target="{target}"/>"#)
    };
    let rels = |items: String| format!(r#"{X}<Relationships xmlns="{PR}">{items}</Relationships>"#);
    let part = |name: &str, content: String| (name.to_string(), content);
    let sml = "application/vnd.openxmlformats-officedocument.spreadsheetml";
    let over =
        |p: &str, t: &str| format!(r#"<Override PartName="/{p}" ContentType="{sml}.{t}+xml"/>"#);
    vec![
        part(
            "[Content_Types].xml",
            format!(
                r#"{X}<Types xmlns="{CT}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>{}{}{}{}{}{}</Types>"#,
                over("xl/workbook.xml", "sheet.main"),
                over("xl/worksheets/sheet1.xml", "worksheet"),
                over("xl/worksheets/sheet2.xml", "worksheet"),
                over("xl/styles.xml", "styles"),
                over("xl/sharedStrings.xml", "sharedStrings"),
                over("xl/tables/table1.xml", "table"),
            ),
        ),
        part(
            "_rels/.rels",
            rels(rel("rId1", "officeDocument", "xl/workbook.xml")),
        ),
        part(
            "xl/workbook.xml",
            format!(
                r#"{X}<workbook xmlns="{MAIN}" xmlns:r="{R}"><bookViews><workbookView activeTab="1" firstSheet="0"/></bookViews><sheets><sheet name="One" sheetId="1" r:id="rId1"/><sheet name="Two" sheetId="2" r:id="rId2" state="hidden"/></sheets><definedNames><definedName name="Area">One!$A$1:$B$2</definedName><definedName name="_xlnm.Print_Area" localSheetId="0">One!$A$1:$C$3</definedName></definedNames><calcPr calcId="1"/></workbook>"#
            ),
        ),
        part(
            "xl/_rels/workbook.xml.rels",
            rels(format!(
                "{}{}{}{}",
                rel("rId1", "worksheet", "worksheets/sheet1.xml"),
                rel("rId2", "worksheet", "worksheets/sheet2.xml"),
                rel("rId3", "styles", "styles.xml"),
                rel("rId4", "sharedStrings", "sharedStrings.xml"),
            )),
        ),
        part(
            "xl/styles.xml",
            format!(
                r#"{X}<styleSheet xmlns="{MAIN}"><fonts count="1"><font/></fonts><fills count="1"><fill/></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="2"><xf/><xf numFmtId="14"/></cellXfs><dxfs count="1"><dxf/></dxfs></styleSheet>"#
            ),
        ),
        part(
            "xl/sharedStrings.xml",
            format!(
                r#"{X}<sst xmlns="{MAIN}" count="3" uniqueCount="3"><si><t>Name</t></si><si><t>Qty</t></si><si><r><t>a</t></r></si></sst>"#
            ),
        ),
        part(
            "xl/worksheets/sheet1.xml",
            format!(
                r#"{X}<worksheet xmlns="{MAIN}" xmlns:r="{R}"><dimension ref="A1:C3"/><sheetViews><sheetView workbookViewId="0"/></sheetViews><cols><col min="1" max="2" width="10" style="1"/></cols><sheetData><row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c></row><row r="2"><c r="A2" t="s"><v>2</v></c><c r="B2" s="1"><v>5</v></c><c r="C2" t="b"><v>1</v></c></row><row r="3"><c r="A3" t="inlineStr"><is><t>x</t></is></c><c r="B3"><f t="shared" ref="B3:B4" si="0">B2*2</f><v>10</v></c><c r="C3" t="e"><v>#N/A</v></c></row></sheetData><mergeCells count="1"><mergeCell ref="D1:E2"/></mergeCells><conditionalFormatting sqref="B2:B3"><cfRule type="expression" dxfId="0" priority="1"><formula>B2&gt;1</formula></cfRule></conditionalFormatting><dataValidations count="1"><dataValidation type="list" sqref="C1"><formula1>"a,b"</formula1></dataValidation></dataValidations><hyperlinks><hyperlink ref="A1" r:id="rId2"/></hyperlinks><tableParts count="1"><tablePart r:id="rId1"/></tableParts></worksheet>"#
            ),
        ),
        part(
            "xl/worksheets/_rels/sheet1.xml.rels",
            rels(format!(
                r#"{}<Relationship Id="rId2" Type="{R}/hyperlink" Target="http://example.com" TargetMode="External"/>"#,
                rel("rId1", "table", "../tables/table1.xml"),
            )),
        ),
        part(
            "xl/worksheets/sheet2.xml",
            format!(r#"{X}<worksheet xmlns="{MAIN}"><sheetData/></worksheet>"#),
        ),
        part(
            "xl/tables/table1.xml",
            format!(
                r#"{X}<table xmlns="{MAIN}" id="1" name="T" displayName="T" ref="A1:B2"><autoFilter ref="A1:B2"/><tableColumns count="2"><tableColumn id="1" name="Name"/><tableColumn id="2" name="Qty"/></tableColumns></table>"#
            ),
        ),
    ]
}

fn zip(parts: &[(String, String)]) -> Vec<u8> {
    let mut writer = zip::ZipWriter::new(Cursor::new(Vec::new()));
    let options = zip::write::SimpleFileOptions::default();
    for (name, content) in parts {
        writer.start_file(name.as_str(), options).unwrap();
        writer.write_all(content.as_bytes()).unwrap();
    }
    writer.finish().unwrap().into_inner()
}

fn check(bytes: &[u8], what: &str) {
    let _ = validate::validate_bytes(bytes);
    if let Ok(outcome) = repair::repair_bytes(bytes) {
        let _ = outcome.remaining_errors();
        validate::validate_bytes(&outcome.bytes)
            .unwrap_or_else(|e| panic!("{what}: repair wrote an unreadable package: {e}"));
    }
}

#[test]
fn the_base_package_is_clean() {
    let outcome = repair::repair_bytes(&zip(&base())).unwrap();
    assert_eq!(outcome.remaining_errors(), 0, "{:?}", outcome.remaining);
}

#[test]
fn damaged_archives() {
    let good = zip(&base());
    for cut in (0..good.len()).step_by(37) {
        check(&good[..cut], &format!("cut at {cut}"));
        check(&good[cut..], &format!("head lost at {cut}"));
    }
    for at in (0..good.len()).step_by(53) {
        let mut bytes = good.clone();
        bytes[at] ^= 0xff;
        check(&bytes, &format!("flipped {at}"));
    }
}

#[test]
fn missing_duplicated_and_renamed_parts() {
    let parts = base();
    for i in 0..parts.len() {
        let name = parts[i].0.clone();
        let mut missing = parts.clone();
        missing.remove(i);
        check(&zip(&missing), &format!("no {name}"));
        for new in [
            name.to_uppercase(),
            name.replace('/', "\\"),
            format!("/{name}"),
            format!("../{name}"),
        ] {
            let mut renamed = parts.clone();
            renamed[i].0 = new.clone();
            check(&zip(&renamed), &new);
        }
        for content in ["", "<", "not xml at all", "<a/>", "<a><b></a></b>"] {
            let mut replaced = parts.clone();
            replaced[i].1 = content.to_string();
            check(&zip(&replaced), &format!("{name} = {content}"));
        }
    }
}

/// Replace every attribute value and element text, one at a time, with values
/// of the wrong kind.
#[test]
fn bad_values_everywhere() {
    let parts = base();
    let bad = [
        "",
        "-1",
        "999999999",
        "x y!",
        "A0",
        "XFE1:A1",
        "&bogus;",
        "\u{1}",
    ];
    for (i, (name, content)) in parts.iter().enumerate() {
        let quotes: Vec<usize> = content.match_indices('"').map(|(at, _)| at).collect();
        for pair in quotes.chunks(2) {
            let [a, b] = pair else { continue };
            for value in bad {
                let mut damaged = parts.clone();
                damaged[i].1 = format!("{}{value}{}", &content[..a + 1], &content[*b..]);
                check(&zip(&damaged), &format!("{name} attr at {a} = {value:?}"));
            }
        }
        for (at, _) in content.match_indices('>') {
            let rest = &content[at + 1..];
            let Some(end) = rest.find('<') else { continue };
            for value in bad {
                let mut damaged = parts.clone();
                damaged[i].1 = format!("{}{value}{}", &content[..at + 1], &rest[end..]);
                check(&zip(&damaged), &format!("{name} text at {at} = {value:?}"));
            }
        }
    }
}

/// Delete, duplicate or wrap each tag, one at a time.
#[test]
fn bad_structure_everywhere() {
    let parts = base();
    for (i, (name, content)) in parts.iter().enumerate() {
        let tags: Vec<(usize, usize)> = content
            .match_indices('<')
            .filter_map(|(start, _)| content[start..].find('>').map(|n| (start, start + n + 1)))
            .collect();
        for &(a, b) in &tags {
            let tag = &content[a..b];
            for with in [
                String::new(),
                format!("{tag}{tag}"),
                format!("<junk>{tag}</junk>"),
                format!("<!-- {tag}"),
                tag.replace(' ', "  q:z=1 "),
                tag.replace('"', "'"),
                tag.replace('<', "&lt;"),
                format!("<![CDATA[{tag}]]>"),
            ] {
                let mut damaged = parts.clone();
                damaged[i].1 = format!("{}{with}{}", &content[..a], &content[b..]);
                check(&zip(&damaged), &format!("{name} tag at {a} -> {with}"));
            }
        }
    }
}

/// `base()` with `from` replaced by `to` in part `name`.
fn edited(name: &str, from: &str, to: &str) -> Vec<(String, String)> {
    let mut parts = base();
    let part = parts.iter_mut().find(|p| p.0 == name).unwrap();
    assert!(part.1.contains(from), "{name} has no {from}");
    part.1 = part.1.replacen(from, to, 1);
    parts
}

/// Repairs `parts`, requiring a package with no errors left, and returns the
/// codes of the changes made.
fn codes(parts: &[(String, String)], what: &str) -> Vec<&'static str> {
    let outcome = repair::repair_bytes(&zip(parts)).unwrap_or_else(|e| panic!("{what}: {e}"));
    assert_eq!(
        outcome.remaining_errors(),
        0,
        "{what}: {:?}",
        outcome.remaining
    );
    outcome.actions.iter().map(|a| a.code).collect()
}

#[test]
fn broken_xml_is_cleaned() {
    let sheet = "xl/worksheets/sheet1.xml";
    for (what, from, to) in [
        (
            "comment with --",
            "<sheetData>",
            "<!-- a -- b --><sheetData>",
        ),
        ("unterminated comment", "</worksheet>", "</worksheet><!-- x"),
        ("control in CDATA", "<t>x</t>", "<t><![CDATA[a\u{1}b]]></t>"),
        ("unterminated CDATA", "<t>x</t></is></c>", "<t><![CDATA[abc"),
        ("doctype", "<worksheet ", "<!DOCTYPE worksheet><worksheet "),
        (
            "processing instruction",
            "</worksheet>",
            "</worksheet><?pi x",
        ),
        (
            "bad entity",
            "<t>x</t>",
            "<t>a &nope; &#x41; &#65; &quot; &apos; &</t>",
        ),
        ("control character", "<t>x</t>", "<t>a\u{2}b</t>"),
    ] {
        codes(&edited(sheet, from, to), what);
    }
}

#[test]
fn content_types_are_made_to_match_the_package() {
    let types = "[Content_Types].xml";
    for (what, from, to) in [
        (
            "default without type",
            "</Types>",
            "<Default Extension=\"q\"/></Types>",
        ),
        (
            "second default",
            "</Types>",
            "<Default Extension=\"XML\" ContentType=\"application/xml\"/></Types>",
        ),
        (
            "override without name",
            "</Types>",
            "<Override ContentType=\"a\"/></Types>",
        ),
        (
            "override of nothing",
            "</Types>",
            "<Override PartName=\"/xl/nope.xml\" ContentType=\"a\"/></Types>",
        ),
        (
            "relative part name",
            "PartName=\"/xl/styles.xml\"",
            "PartName=\"xl/styles.xml\"",
        ),
        (
            "wrong type",
            "spreadsheetml.styles+xml",
            "spreadsheetml.worksheet+xml",
        ),
    ] {
        let found = codes(&edited(types, from, to), what);
        assert!(
            found.iter().any(|c| c.starts_with("content-type")),
            "{what}: {found:?}"
        );
    }
}

#[test]
fn undeclared_parts_get_their_content_types() {
    let mut parts = base();
    let extensions = [
        "png", "jpg", "jpeg", "gif", "bmp", "tif", "tiff", "emf", "wmf", "svg", "vml", "bin", "dat",
    ];
    for (i, extension) in extensions.iter().enumerate() {
        parts.push((format!("xl/media/image{i}.{extension}"), "x".to_string()));
    }
    for name in [
        "xl/chartsheets/sheet1.xml",
        "xl/dialogsheets/sheet1.xml",
        "xl/macrosheets/sheet1.xml",
        "xl/calcChain.xml",
        "xl/theme/theme1.xml",
        "xl/drawings/drawing1.xml",
        "xl/charts/chart1.xml",
        "xl/comments1.xml",
        "xl/pivotTables/pivotTable1.xml",
        "xl/pivotCache/pivotCacheDefinition1.xml",
        "xl/pivotCache/pivotCacheRecords1.xml",
        "xl/externalLinks/externalLink1.xml",
        "docProps/core.xml",
        "docProps/app.xml",
        "docProps/custom.xml",
        "xl/vbaProject.bin",
    ] {
        parts.push((name.to_string(), format!("{X}<a/>")));
    }
    let outcome = repair::repair_bytes(&zip(&parts)).unwrap();
    validate::validate_bytes(&outcome.bytes).unwrap();
    assert!(!outcome.actions.is_empty());
}

#[test]
fn bad_cells_styles_and_tables_are_repaired() {
    let sheet = "xl/worksheets/sheet1.xml";
    for (what, from, to) in [
        (
            "row format",
            "<row r=\"2\">",
            "<row r=\"2\" s=\"99\" customFormat=\"1\">",
        ),
        (
            "cell format",
            "<c r=\"B2\" s=\"1\">",
            "<c r=\"B2\" s=\"99\">",
        ),
        ("column format", "style=\"1\"", "style=\"99\""),
        (
            "past the last column",
            "</row></sheetData>",
            "<c r=\"XFE3\"><v>1</v></c></row></sheetData>",
        ),
        ("bad shared string", "<v>0</v>", "<v>99</v>"),
        ("leading space", "<t>x</t>", "<t> x </t>"),
        ("bad boolean", "t=\"b\"><v>1</v>", "t=\"b\"><v>maybe</v>"),
        ("bad error", "#N/A", "#WHAT"),
        ("bad number", "<v>5</v>", "<v>five</v>"),
    ] {
        codes(&edited(sheet, from, to), what);
    }
    let mut parts = base();
    let table = parts
        .iter()
        .find(|p| p.0 == "xl/tables/table1.xml")
        .unwrap()
        .1
        .clone();
    parts.push(("xl/tables/table2.xml".to_string(), table));
    let outcome = repair::repair_bytes(&zip(&parts)).unwrap();
    validate::validate_bytes(&outcome.bytes).unwrap();
}
