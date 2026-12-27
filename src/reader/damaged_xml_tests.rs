//! Every XML part parser fed its part cut short at each character, and with
//! each quote, `>` or `/` removed: a damaged file must be refused or read
//! partially, never panic.

use super::*;
use crate::chart_rewrite_sweep_tests::damaged;
use std::hint::black_box;

const SHEET: &str = r#"<worksheet><sheetData><row r="1"><c r="A1" t="s"><v>0</v></c></row></sheetData><autoFilter ref="A1:C9"><filterColumn colId="0" hiddenButton="1"><filters blank="1"><filter val="a"/><dateGroupItem year="2020" month="1" dateTimeGrouping="month"/></filters></filterColumn><filterColumn colId="1"><customFilters and="1"><customFilter operator="greaterThan" val="5"/><customFilter val="9"/></customFilters></filterColumn><filterColumn colId="2"><top10 top="0" percent="1" val="5"/></filterColumn></autoFilter><conditionalFormatting sqref="A1:A5 C1"><cfRule type="cellIs" dxfId="0" priority="1" operator="between"><formula>1</formula><formula>5</formula></cfRule><cfRule type="expression" priority="2"><formula>A1&gt;0</formula></cfRule></conditionalFormatting><dataValidations count="2"><dataValidation type="list" allowBlank="1" showErrorMessage="1" errorTitle="t" error="e" promptTitle="p" prompt="q" sqref="B1:B5"><formula1>"x,y"</formula1></dataValidation><dataValidation type="whole" operator="between" sqref="C1"><formula1>1</formula1><formula2>9</formula2></dataValidation></dataValidations><hyperlinks><hyperlink ref="A1" r:id="rId1"/><hyperlink ref="B1" location="Sheet2!A1" display="go"/></hyperlinks></worksheet>"#;

const WORKBOOK: &str = r#"<workbook><workbookPr date1904="1"/><sheets><sheet name="One" sheetId="1" state="hidden" r:id="rId1"/><sheet name="Two &amp; 2" sheetId="2" r:id="rId2"/></sheets><definedNames><definedName name="Rate">One!$A$1</definedName><definedName name="_xlnm.Print_Area" localSheetId="0" hidden="1">One!$A$1:$B$2</definedName><definedName name="Bad">#REF!</definedName></definedNames></workbook>"#;

const RELS: &str = r#"<Relationships><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://x/externalLink" Target="https://e.example/x.xlsx" TargetMode="External"/></Relationships>"#;

const CONTENT_TYPES: &str = r#"<Types><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.ms-excel.sheet.macroEnabled.main+xml"/></Types>"#;

const STYLES: &str = r#"<styleSheet><numFmts count="1"><numFmt numFmtId="164" formatCode="0.0&quot;x&quot;"/></numFmts><fonts count="1"><font><b/><i/><u/><strike/><sz val="11"/><color rgb="FF00FF00"/><name val="Calibri"/></font></fonts><fills count="1"><fill><patternFill patternType="solid"><fgColor rgb="FFFF0000"/></patternFill></fill></fills><borders count="1"><border><left style="thin"><color rgb="FF000000"/></left></border></borders><cellXfs count="2"><xf numFmtId="0" fontId="0"/><xf numFmtId="164" fontId="0" fillId="0" applyNumberFormat="1"><alignment horizontal="center" wrapText="1"/></xf></cellXfs><dxfs count="1"><dxf><font><b/><color rgb="FFFF0000"/></font><fill><patternFill><bgColor rgb="FFFFFF00"/></patternFill></fill><numFmt numFmtId="2" formatCode="0.00"/></dxf></dxfs></styleSheet>"#;

const SHARED: &str = r#"<sst count="2"><si><t>plain</t></si><si><r><rPr><b/></rPr><t xml:space="preserve"> rich</t></r><rPh sb="0" eb="1"><t>ふり</t></rPh></si></sst>"#;

const CHART: &str = r#"<c:chartSpace><c:chart><c:title><c:tx><c:rich><a:p><a:r><a:t>T</a:t></a:r></a:p></c:rich></c:tx></c:title><c:plotArea><c:lineChart><c:ser><c:idx val="0"/><c:tx><c:v>S</c:v></c:tx><c:spPr><a:ln><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:ln></c:spPr><c:cat><c:strRef><c:f>A1:A2</c:f></c:strRef></c:cat><c:val><c:numRef><c:f>B1:B2</c:f></c:numRef></c:val></c:ser></c:lineChart><c:catAx><c:axId val="1"/><c:title><c:tx><c:rich><a:p><a:r><a:t>X</a:t></a:r></a:p></c:rich></c:tx></c:title></c:catAx><c:valAx><c:axId val="2"/></c:valAx></c:plotArea><c:legend><c:legendPos val="b"/></c:legend></c:chart></c:chartSpace>"#;

const DRAWING: &str = r#"<xdr:wsDr><xdr:twoCellAnchor><xdr:from><xdr:col>1</xdr:col><xdr:row>2</xdr:row></xdr:from><xdr:to><xdr:col>5</xdr:col><xdr:row>9</xdr:row></xdr:to><xdr:graphicFrame><a:graphic><a:graphicData><c:chart r:id="rId1"/></a:graphicData></a:graphic></xdr:graphicFrame></xdr:twoCellAnchor><xdr:oneCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:row>0</xdr:row></xdr:from><xdr:graphicFrame><c:chart r:id="rId2"/></xdr:graphicFrame></xdr:oneCellAnchor></xdr:wsDr>"#;

const TABLE: &str = r#"<table id="1" name="Table1" displayName="Table1" ref="A1:C4" totalsRowShown="0"><autoFilter ref="A1:C4"><filterColumn colId="0"><filters><filter val="x"/></filters></filterColumn></autoFilter><tableColumns count="3"><tableColumn id="1" name="Name"/><tableColumn id="2" name="Qty" totalsRowFunction="sum"/><tableColumn id="3" name="S"><calculatedColumnFormula>B2*2</calculatedColumnFormula></tableColumn></tableColumns><tableStyleInfo name="TableStyleMedium2" showRowStripes="1"/></table>"#;

const ODS: &str = r#"<office:document-content><office:body><office:spreadsheet><table:table table:name="S1"><table:table-row table:number-rows-repeated="2"><table:table-cell office:value-type="float" office:value="1.5" table:number-columns-repeated="2"/><table:table-cell office:value-type="string"><text:p>hi <text:s text:c="2"/>there</text:p></table:table-cell><table:table-cell office:value-type="time" office:time-value="-PT1H30M15S"/><table:table-cell office:value-type="date" office:date-value="2020-01-02T03:04:05"/><table:table-cell office:value-type="boolean" office:boolean-value="true" table:formula="of:=1=1"/></table:table-row></table:table></office:spreadsheet></office:body></office:document-content>"#;

#[test]
fn part_parsers_never_panic_on_damaged_xml() {
    let table_edits = vec![
        TableEditOp::SetDisplayName("T2".to_string()),
        TableEditOp::Resize(((1, 1), (5, 4))),
        TableEditOp::ResizeAutoFilter(((1, 1), (5, 4))),
        TableEditOp::SetStyle(Some("TableStyleLight1".to_string())),
        TableEditOp::SetStyle(None),
        TableEditOp::SetTotalsRowShown(true),
        TableEditOp::AddColumn("New".to_string()),
        TableEditOp::RemoveColumn("Qty".to_string()),
        TableEditOp::SetFilterColumn(1, FilterCriteria::Values(vec!["v".to_string()])),
        TableEditOp::ClearFilterColumn(0),
    ];
    let mut runs = 0usize;
    for broken in damaged(SHEET) {
        black_box(xlsx_autofilter(&broken));
        black_box(xlsx_data_validations(&broken));
        black_box(xlsx_conditional_format_ranges(&broken));
        black_box(xlsx_conditional_formats(&broken));
        black_box(extract_hyperlinks(&broken, true));
        black_box(validate_shared_string_refs(&broken, &["a".into()]).is_ok());
        black_box(validate_xml_budget("sheet", &broken).is_ok());
        runs += 1;
    }
    for broken in damaged(WORKBOOK) {
        black_box(xlsx_workbook_date1904(&broken));
        black_box(xlsx_workbook_sheets(&broken));
        black_box(validate_workbook_sheet_elements(&broken).is_ok());
        black_box(xlsx_defined_name_decls(&broken).is_ok());
        black_box(xlsx_defined_names(&broken).is_ok());
        black_box(extract_defined_name_elements(&broken));
        black_box(extract_root_attrs(&broken, "workbook"));
        runs += 1;
    }
    for broken in damaged(RELS) {
        black_box(workbook_has_external_link_relationship(&broken));
        black_box(relationship_ids(&broken));
        black_box(workbook_rels_decls(&broken));
        black_box(workbook_rels_decls_with_ids(&broken));
        black_box(xlsx_rels(&broken, "/worksheet"));
        black_box(xlsx_worksheet_rels(&broken).is_ok());
        runs += 1;
    }
    for broken in damaged(CONTENT_TYPES) {
        black_box(content_type_decls(&broken));
        runs += 1;
    }
    for broken in damaged(STYLES) {
        black_box(xlsx_styles(&broken));
        black_box(custom_number_formats(&broken));
        black_box(extract_cell_xfs(&broken));
        black_box(extract_records(&broken, "dxfs", "dxf"));
        for dxf in extract_all_raw_elements(&broken, "dxf") {
            black_box(xlsx_dxf_style(&dxf));
        }
        runs += 1;
    }
    for broken in damaged(SHARED) {
        black_box(xlsx_shared_strings(&broken));
        black_box(xlsx_shared_strings_for_stream(&broken));
        black_box(super::workbook::rich_shared_strings(&broken));
        runs += 1;
    }
    for broken in damaged(CHART) {
        black_box(parse_chart_xml(&broken).is_some());
        black_box(chart_series_colors(&broken));
        black_box(axis_title(&broken, "catAx"));
        black_box(chart_text(&broken));
        runs += 1;
    }
    for broken in damaged(DRAWING) {
        black_box(drawing_chart_anchors(&broken));
        runs += 1;
    }
    for broken in damaged(TABLE) {
        black_box(parse_table_xml(&broken).is_some());
        black_box(apply_table_edits(&broken, &table_edits));
        runs += 1;
    }
    for broken in damaged(ODS) {
        black_box(ods_parse(&broken, 5_000_000).map(|s| s.len()).ok());
        runs += 1;
    }
    for duration in [
        "PT1H",
        "-P1DT2H3M4.5S",
        "P",
        "PT",
        "PTxH",
        "P1Y",
        "PT1H2",
        "",
    ] {
        black_box(ods_duration_days(duration));
    }
    assert!(runs > 1000);
}
