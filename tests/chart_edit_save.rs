//! End-to-end chart edits through `Vm` + `save_workbook`: every queued chart
//! edit kind must reach the saved chart part, and edits that target a part
//! the source workbook does not contain must fail the save instead of
//! silently producing a workbook without the requested change.

use elixcee::{save_workbook, vm::Vm};
use std::io::{Read, Write};
use std::path::{Path, PathBuf};
use zip::write::{SimpleFileOptions, ZipWriter};

const CHART: &str = concat!(
    r#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" "#,
    r#"xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">"#,
    r#"<c:style val="2"/><c:chart>"#,
    r#"<c:title><c:tx><c:rich><a:bodyPr/><a:p><a:r><a:t>Old title</a:t></a:r></a:p></c:rich></c:tx></c:title>"#,
    r#"<c:plotArea><c:barChart><c:barDir val="col"/>"#,
    r#"<c:ser><c:idx val="0"/><c:order val="0"/><c:spPr><a:solidFill><a:srgbClr val="000000"/></a:solidFill><a:ln><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln></c:spPr>"#,
    r#"<c:cat><c:strRef><c:f>Sheet1!$A$1:$A$2</c:f></c:strRef></c:cat><c:val><c:numRef><c:f>Sheet1!$B$1:$B$2</c:f></c:numRef></c:val></c:ser>"#,
    r#"<c:dLbls><c:showLegendKey val="0"/><c:showVal val="0"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/></c:dLbls>"#,
    r#"<c:axId val="1"/><c:axId val="2"/></c:barChart>"#,
    r#"<c:catAx><c:axId val="1"/><c:title><c:tx><c:rich><a:bodyPr/><a:p><a:r><a:t>Old cat</a:t></a:r></a:p></c:rich></c:tx></c:title></c:catAx>"#,
    r#"<c:valAx><c:axId val="2"/><c:title><c:tx><c:rich><a:bodyPr/><a:p><a:r><a:t>Old val</a:t></a:r></a:p></c:rich></c:tx></c:title></c:valAx>"#,
    r#"</c:plotArea><c:legend><c:legendPos val="r"/><c:overlay val="0"/></c:legend></c:chart></c:chartSpace>"#,
);

fn add(zip: &mut ZipWriter<std::io::Cursor<Vec<u8>>>, name: &str, body: &str) {
    zip.start_file(name, SimpleFileOptions::default()).unwrap();
    zip.write_all(body.as_bytes()).unwrap();
}

fn workbook_with_chart(dir: &Path) -> PathBuf {
    let mut zip = ZipWriter::new(std::io::Cursor::new(Vec::new()));
    add(
        &mut zip,
        "[Content_Types].xml",
        concat!(
            r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">"#,
            r#"<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>"#,
            r#"<Default Extension="xml" ContentType="application/xml"/>"#,
            r#"<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>"#,
            r#"<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>"#,
            r#"<Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>"#,
            r#"<Override PartName="/xl/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>"#,
            r#"</Types>"#,
        ),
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
        r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>x</t></is></c><c r="B1"><v>1</v></c></row><row r="2"><c r="A2" t="inlineStr"><is><t>y</t></is></c><c r="B2"><v>2</v></c></row></sheetData><drawing r:id="rId1"/></worksheet>"#,
    );
    add(
        &mut zip,
        "xl/worksheets/_rels/sheet1.xml.rels",
        r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/></Relationships>"#,
    );
    add(
        &mut zip,
        "xl/drawings/drawing1.xml",
        r#"<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><xdr:twoCellAnchor><xdr:from><xdr:col>3</xdr:col><xdr:row>0</xdr:row></xdr:from><xdr:to><xdr:col>8</xdr:col><xdr:row>10</xdr:row></xdr:to><xdr:graphicFrame><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart r:id="rId1"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>"#,
    );
    add(
        &mut zip,
        "xl/drawings/_rels/drawing1.xml.rels",
        r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart1.xml"/></Relationships>"#,
    );
    add(&mut zip, "xl/charts/chart1.xml", CHART);
    std::fs::create_dir_all(dir).unwrap();
    let path = dir.join("source.xlsx");
    std::fs::write(&path, zip.finish().unwrap().into_inner()).unwrap();
    path
}

fn temp_dir(tag: &str) -> PathBuf {
    std::env::temp_dir().join(format!("elixcee-chart-edit-{tag}-{}", std::process::id()))
}

fn read_part(path: &Path, part: &str) -> String {
    let mut archive = zip::ZipArchive::new(std::fs::File::open(path).unwrap()).unwrap();
    let mut out = String::new();
    archive
        .by_name(part)
        .unwrap()
        .read_to_string(&mut out)
        .unwrap();
    out
}

fn loaded(source: &Path) -> Vm {
    let mut vm = Vm::new();
    vm.load_workbook_file(source.to_str().unwrap()).unwrap();
    vm
}

#[test]
fn every_chart_edit_kind_reaches_the_saved_chart_part() {
    let dir = temp_dir("all");
    let source = workbook_with_chart(&dir);
    let output = dir.join("out.xlsx");
    let part = "xl/charts/chart1.xml";

    let mut vm = loaded(&source);
    vm.set_chart_title(part, "Sales & Costs").unwrap();
    vm.set_chart_legend_position(part, "b").unwrap();
    vm.set_chart_legend_overlay(part, true).unwrap();
    vm.set_chart_style(part, 42).unwrap();
    vm.set_chart_axis_title(part, 0, "Month").unwrap();
    vm.set_chart_axis_title(part, 1, "Yen").unwrap();
    vm.set_chart_series_line_color(part, 0, "ff0000").unwrap();
    vm.set_chart_series_fill_color(part, 0, "00ff00").unwrap();
    vm.set_chart_data_labels_show_value(part, true).unwrap();
    vm.set_chart_data_labels_show_category(part, true).unwrap();
    vm.set_chart_data_labels_show_series_name(part, true)
        .unwrap();
    vm.set_chart_data_labels_show_percent(part, true).unwrap();
    vm.set_chart_data_labels_show_leader_lines(part, true)
        .unwrap();
    vm.set_chart_data_labels_show_bubble_size(part, true)
        .unwrap();
    vm.set_chart_data_labels_show_legend_key(part, true)
        .unwrap();
    vm.set_chart_data_labels_position(part, "outEnd").unwrap();
    vm.set_chart_data_labels_number_format(part, "0.0%")
        .unwrap();
    vm.set_chart_data_labels_separator(part, "; ").unwrap();
    save_workbook(&vm, output.to_str().unwrap()).unwrap();

    let chart = read_part(&output, part);
    for needle in [
        "<a:t>Sales &amp; Costs</a:t>",
        r#"<c:legendPos val="b"/>"#,
        r#"<c:overlay val="1"/>"#,
        r#"<c:style val="42"/>"#,
        "<a:t>Month</a:t>",
        "<a:t>Yen</a:t>",
        "FF0000",
        "00FF00",
        r#"<c:showVal val="1"/>"#,
        r#"<c:showCatName val="1"/>"#,
        r#"<c:showSerName val="1"/>"#,
        r#"<c:showPercent val="1"/>"#,
        r#"<c:showLeaderLines val="1"/>"#,
        r#"<c:showBubbleSize val="1"/>"#,
        r#"<c:showLegendKey val="1"/>"#,
        r#"<c:dLblPos val="outEnd"/>"#,
        r#"formatCode="0.0%""#,
        "<c:separator>; </c:separator>",
    ] {
        assert!(chart.contains(needle), "missing {needle:?} in\n{chart}");
    }
    // CT_DLbls children are order-sensitive; Excel repairs out-of-order parts.
    let dlbls = &chart[chart.find("<c:dLbls>").unwrap()..chart.find("</c:dLbls>").unwrap()];
    assert_eq!(
        dlbls,
        concat!(
            r#"<c:dLbls><c:numFmt formatCode="0.0%" sourceLinked="0"/><c:dLblPos val="outEnd"/>"#,
            r#"<c:showLegendKey val="1"/><c:showVal val="1"/><c:showCatName val="1"/>"#,
            r#"<c:showSerName val="1"/><c:showPercent val="1"/><c:showBubbleSize val="1"/>"#,
            r#"<c:separator>; </c:separator><c:showLeaderLines val="1"/>"#,
        )
    );
    for stale in [
        "Old title",
        "Old cat",
        "Old val",
        r#"<c:legendPos val="r"/>"#,
    ] {
        assert!(
            !chart.contains(stale),
            "stale {stale:?} survived in\n{chart}"
        );
    }
    // Untouched structure must be preserved byte-for-byte.
    assert!(chart.contains("<c:f>Sheet1!$B$1:$B$2</c:f>"));
    assert_eq!(
        read_part(&output, "xl/drawings/drawing1.xml"),
        read_part(&source, "xl/drawings/drawing1.xml")
    );
    let _ = std::fs::remove_dir_all(dir);
}

#[test]
fn chart_edits_for_a_part_missing_from_the_source_fail_the_save() {
    let dir = temp_dir("missing");
    let source = workbook_with_chart(&dir);
    let missing = "xl/charts/chart9.xml";
    type Edit = fn(&mut Vm, &str) -> Result<(), String>;
    let edits: [(&str, Edit); 8] = [
        ("title", |vm, p| vm.set_chart_title(p, "t")),
        ("legend position", |vm, p| {
            vm.set_chart_legend_position(p, "t")
        }),
        ("legend overlay", |vm, p| {
            vm.set_chart_legend_overlay(p, true)
        }),
        ("style", |vm, p| vm.set_chart_style(p, 3)),
        ("axis title", |vm, p| vm.set_chart_axis_title(p, 0, "x")),
        ("line color", |vm, p| {
            vm.set_chart_series_line_color(p, 0, "112233")
        }),
        ("fill color", |vm, p| {
            vm.set_chart_series_fill_color(p, 0, "112233")
        }),
        ("data labels", |vm, p| {
            vm.set_chart_data_labels_show_value(p, true)
        }),
    ];
    for (index, (label, edit)) in edits.into_iter().enumerate() {
        let mut vm = loaded(&source);
        edit(&mut vm, missing).unwrap();
        let output = dir.join(format!("out-{index}.xlsx"));
        let err = save_workbook(&vm, output.to_str().unwrap())
            .expect_err(&format!("{label} edit on a missing part must fail"));
        assert!(err.contains("chart9.xml"), "{label}: {err}");
        assert!(!output.exists(), "{label}: a failed save left {output:?}");
    }
    let _ = std::fs::remove_dir_all(dir);
}

#[test]
fn chart_edits_require_a_loaded_workbook_and_a_chart_part_path() {
    let mut fresh = Vm::new();
    assert!(fresh.set_chart_title("xl/charts/chart1.xml", "t").is_err());

    let dir = temp_dir("validate");
    let source = workbook_with_chart(&dir);
    let mut vm = loaded(&source);
    assert!(vm.set_chart_title("xl/drawings/drawing1.xml", "t").is_err());
    assert!(
        vm.set_chart_title("xl/charts/chart1.xml", "bad\u{7}")
            .is_err()
    );
    assert!(
        vm.set_chart_legend_position("xl/charts/chart1.xml", "middle")
            .is_err()
    );
    assert!(vm.set_chart_style("xl/charts/chart1.xml", 0).is_err());
    assert!(vm.set_chart_style("xl/charts/chart1.xml", 49).is_err());
    let _ = std::fs::remove_dir_all(dir);
}
