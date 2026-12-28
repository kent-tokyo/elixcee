//! Month-end report macros: page setup, names, sheet copy/move/tab colour,
//! AutoFit, Replace, RemoveDuplicates, comments and hyperlinks.

use super::*;

fn run(code: &str) -> Vm {
    let prog = parser::parse(code).unwrap();
    let mut vm = Vm::new();
    vm.run_sub(&prog, "mysub").unwrap();
    vm
}

#[test]
fn page_setup_properties_are_kept_and_read_back() {
    let vm = run("Sub MySub()\n\
            Dim ws As Worksheet\n\
            Set ws = ActiveSheet\n\
            With ws.PageSetup\n\
                .Orientation = xlLandscape\n\
                .PaperSize = xlPaperA4\n\
                .Zoom = False\n\
                .FitToPagesWide = 1\n\
                .FitToPagesTall = False\n\
                .LeftMargin = Application.InchesToPoints(0.5)\n\
                .TopMargin = Application.CentimetersToPoints(2.54)\n\
                .CenterFooter = \"&P / &N\"\n\
                .PrintArea = \"A1:F50\"\n\
                .PrintTitleRows = \"$1:$2\"\n\
            End With\n\
            ws.PageSetup.CenterHorizontally = True\n\
            o = ws.PageSetup.Orientation\n\
            z = ws.PageSetup.Zoom\n\
            m = ws.PageSetup.LeftMargin\n\
            t = ActiveSheet.PageSetup.TopMargin\n\
            pa = ws.PageSetup.PrintArea\n\
            f = ws.PageSetup.CenterFooter\n\
            r = ws.PageSetup.RightMargin\n\
        End Sub\n");
    assert_eq!(vm.variables["o"], Variant::Integer(2));
    assert_eq!(vm.variables["z"], Variant::Boolean(false));
    assert_eq!(vm.variables["m"], Variant::Float(36.0));
    assert_eq!(vm.variables["t"], Variant::Float(72.0));
    assert_eq!(vm.variables["pa"], Variant::Str("$A$1:$F$50".into()));
    assert_eq!(vm.variables["f"], Variant::Str("&P / &N".into()));
    assert_eq!(vm.variables["r"], Variant::Float(0.7 * 72.0));
    let xml = vm.page_setup_xml("sheet1", None, None, None, None).unwrap();
    assert_eq!(xml.fit_to_page, Some(true));
    assert_eq!(
        xml.page_setup.as_deref(),
        Some(
            "<pageSetup orientation=\"landscape\" paperSize=\"9\" fitToWidth=\"1\" fitToHeight=\"0\"/>"
        )
    );
    assert_eq!(
        xml.page_margins.as_deref(),
        Some(
            "<pageMargins left=\"0.5\" right=\"0.7\" top=\"1\" bottom=\"0.75\" header=\"0.3\" footer=\"0.3\"/>"
        )
    );
    assert_eq!(
        xml.print_options.as_deref(),
        Some("<printOptions horizontalCentered=\"1\"/>")
    );
    assert_eq!(
        xml.header_footer.as_deref(),
        Some("<headerFooter><oddFooter>&amp;C&amp;P / &amp;N</oddFooter></headerFooter>")
    );
    let names = vm.print_defined_names();
    assert_eq!(
        names,
        vec![
            (
                "sheet1".to_string(),
                "_xlnm.Print_Area".to_string(),
                Some("sheet1!$A$1:$F$50".to_string())
            ),
            (
                "sheet1".to_string(),
                "_xlnm.Print_Titles".to_string(),
                Some("sheet1!$1:$2".to_string())
            ),
        ]
    );
}

#[test]
fn page_setup_merges_over_the_source_fragments() {
    let mut vm = run("Sub MySub()\n\
            ActiveSheet.PageSetup.RightHeader = \"&D\"\n\
            ActiveSheet.PageSetup.PrintArea = False\n\
        End Sub\n");
    let xml = vm
        .page_setup_xml(
            "sheet1",
            Some("<pageMargins left=\"1\" right=\"1\" top=\"1\" bottom=\"1\" header=\"0.5\" footer=\"0.5\"/>"),
            Some("<pageSetup paperSize=\"9\"/>"),
            None,
            Some("<headerFooter differentFirst=\"1\"><oddHeader>&amp;L社名&amp;C月次</oddHeader><firstHeader>&amp;C表紙</firstHeader></headerFooter>"),
        )
        .unwrap();
    assert_eq!(xml.fit_to_page, None);
    assert_eq!(
        xml.page_setup.as_deref(),
        Some("<pageSetup paperSize=\"9\"/>")
    );
    assert_eq!(
        xml.header_footer.as_deref(),
        Some(
            "<headerFooter differentFirst=\"1\"><oddHeader>&amp;L社名&amp;C月次&amp;R&amp;D</oddHeader><firstHeader>&amp;C表紙</firstHeader></headerFooter>"
        )
    );
    // PrintArea = False removes the name.
    assert_eq!(
        vm.print_defined_names(),
        vec![("sheet1".to_string(), "_xlnm.Print_Area".to_string(), None)]
    );
    let prog = parser::parse("Sub MySub()\nActiveSheet.PageSetup.Zoom = 5\nEnd Sub\n").unwrap();
    assert!(vm.run_sub(&prog, "mysub").is_err());
}

#[test]
fn names_add_registers_a_name_ranges_can_use() {
    let vm = run("Sub MySub()\n\
            Range(\"A1:A3\").Value = 4\n\
            ThisWorkbook.Names.Add Name:=\"Sales\", RefersTo:=\"=Sheet1!$A$1:$A$3\"\n\
            ActiveWorkbook.Names.Add \"Rate\", \"=0.1\"\n\
            ActiveSheet.Names.Add Name:=\"Local\", RefersTo:=\"=Sheet1!$B$1\"\n\
            total = WorksheetFunction.Sum(Range(\"Sales\"))\n\
        End Sub\n");
    assert_eq!(vm.variables["total"], Variant::Integer(12));
    assert_eq!(vm.xl.added_names.len(), 3);
    assert_eq!(vm.xl.added_names[2].local_sheet.as_deref(), Some("sheet1"));
    assert_eq!(vm.xl.added_names[1].refers_to, "0.1");
}

#[test]
fn worksheets_copy_move_and_tab_color() {
    let vm = run("Sub MySub()\n\
            Range(\"A1\").Value = \"x\"\n\
            Worksheets.Add After:=Worksheets(1)\n\
            ActiveSheet.Name = \"Last\"\n\
            Worksheets(\"Sheet1\").Copy After:=Worksheets(Worksheets.Count)\n\
            copyName = ActiveSheet.Name\n\
            copyValue = ActiveSheet.Range(\"A1\").Value\n\
            Dim ws As Worksheet\n\
            Set ws = Worksheets(\"Last\")\n\
            ws.Move Before:=Worksheets(1)\n\
            ws.Tab.Color = RGB(255, 0, 0)\n\
            Worksheets(\"Sheet1\").Tab.ColorIndex = 5\n\
            c = ws.Tab.Color\n\
            ci = Worksheets(\"Sheet1\").Tab.ColorIndex\n\
            none = Worksheets(\"Sheet1 (2)\").Tab.Color\n\
            Worksheets(\"Sheet1\").Calculate\n\
        End Sub\n");
    assert_eq!(vm.variables["copyname"], Variant::Str("sheet1 (2)".into()));
    assert_eq!(vm.variables["copyvalue"], Variant::Str("x".into()));
    assert_eq!(vm.xl.sheet_order, vec!["last", "sheet1", "sheet1 (2)"]);
    assert_eq!(vm.variables["c"], Variant::Integer(255));
    assert_eq!(vm.variables["ci"], Variant::Integer(5));
    assert_eq!(vm.variables["none"], Variant::Boolean(false));
    assert_eq!(vm.xl.tab_colors["last"].as_deref(), Some("FFFF0000"));
}

#[test]
fn worksheet_copy_without_a_position_and_printout_are_reported() {
    let vm = run("Sub MySub()\n\
            ActiveSheet.Copy\n\
            ActiveSheet.PrintOut\n\
        End Sub\n");
    assert_eq!(vm.xl.sheet_order.len(), 1);
    assert_eq!(vm.skipped_statements().len(), 2);
}

#[test]
fn autofit_replace_and_remove_duplicates() {
    let vm = run("Sub MySub()\n\
            Range(\"A1:C1\").Value = Array(\"科目\", \"部門\", \"金額\")\n\
            Range(\"A2:C2\").Value = Array(\"売上高\", \"営業\", 100)\n\
            Range(\"A3:C3\").Value = Array(\"売上高\", \"営業\", 200)\n\
            Range(\"A4:C4\").Value = Array(\"仕入高\", \"営業\", 300)\n\
            Range(\"A5:C5\").Value = Array(\"売上高\", \"管理\", 100)\n\
            Range(\"D2\").Formula = \"=\"\"売上高\"\"&C2\"\n\
            Range(\"A1:C5\").RemoveDuplicates Columns:=Array(1, 2), Header:=xlYes\n\
            Columns(\"A:D\").Replace What:=\"売上高\", Replacement:=\"売上\", LookAt:=xlPart\n\
            Columns(\"A:C\").AutoFit\n\
            Rows(1).RowHeight = 30\n\
            Rows(\"1:2\").AutoFit\n\
        End Sub\n");
    let text = |r, c| vba_to_str(&vm.get_cell(r, c));
    assert_eq!(text(2, 1), "売上");
    assert_eq!(text(3, 1), "仕入高");
    assert_eq!(text(4, 1), "売上");
    assert_eq!(text(4, 2), "管理");
    assert_eq!(vm.get_cell(5, 1), Variant::Empty);
    assert_eq!(vm.get_cell(3, 3), Variant::Integer(300));
    // The formula's text was replaced, so it now reads 売上100.
    assert_eq!(text(2, 4), "売上100");
    let widths = &vm.xl.column_widths["sheet1"];
    // 科目/売上/仕入高: 6 columns wide at most.
    assert!(
        widths
            .iter()
            .any(|&(min, _, w)| min == 1 && (w - 7.6).abs() < 1e-9)
    );
    assert!(
        vm.xl
            .row_heights
            .get("sheet1")
            .is_none_or(|h| h.get(&1).is_none())
    );
}

#[test]
fn comments_and_hyperlinks() {
    let vm = run("Sub MySub()\n\
            Range(\"A2\").AddComment \"確認済\"\n\
            Range(\"A3\").AddComment Text:=\"要確認\"\n\
            Range(\"A3\").ClearComments\n\
            ActiveSheet.Hyperlinks.Add Anchor:=Range(\"B2\"), Address:=\"\", SubAddress:=\"Sheet1!A1\", TextToDisplay:=\"先頭へ\"\n\
            ActiveSheet.Hyperlinks.Add Range(\"B3\"), \"https://example.com\"\n\
        End Sub\n");
    assert_eq!(
        vm.comment_on_sheet("sheet1", 2, 1).map(|c| c.text),
        Some("確認済".to_string())
    );
    assert!(vm.comment_on_sheet("sheet1", 3, 1).is_none());
    assert_eq!(vm.get_cell(2, 2), Variant::Str("先頭へ".into()));
    assert_eq!(
        vm.get_cell(3, 2),
        Variant::Str("https://example.com".into())
    );
    let links = &vm.xl.hyperlink_edits["sheet1"];
    assert_eq!(
        links[&(2, 2)].as_ref().map(|l| l.target.clone()),
        Some(HyperlinkTarget::Location("Sheet1!A1".into()))
    );
    let prog = parser::parse("Sub MySub()\nRange(\"A2\").AddComment \"again\"\nEnd Sub\n").unwrap();
    let mut vm = vm;
    assert!(vm.run_sub(&prog, "mysub").is_err());
}
