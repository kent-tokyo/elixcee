use super::read_xml_without_sheet_data;
use std::io::Read;

/// Hands out at most `step` bytes per read, to cross every boundary.
struct Trickle<'a>(&'a [u8], usize);
impl Read for Trickle<'_> {
    fn read(&mut self, buf: &mut [u8]) -> std::io::Result<usize> {
        let n = self.0.len().min(self.1).min(buf.len());
        buf[..n].copy_from_slice(&self.0[..n]);
        self.0 = &self.0[n..];
        Ok(n)
    }
}

fn strip(xml: &str) -> String {
    let whole = read_xml_without_sheet_data(&mut xml.as_bytes()).unwrap();
    for step in [1, 2, 3, 7, 11, 64 * 1024] {
        let trickled = read_xml_without_sheet_data(&mut Trickle(xml.as_bytes(), step)).unwrap();
        assert_eq!(trickled, whole, "step {step}");
    }
    String::from_utf8(whole).unwrap()
}

#[test]
fn drops_only_the_cells() {
    let xml = concat!(
        r#"<worksheet><sheetPr/><sheetData attr="1"><row r="1"><c r="A1"><v>1</v></c></row>"#,
        r#"</sheetData><pageMargins left="0.7"/></worksheet>"#
    );
    assert_eq!(
        strip(xml),
        r#"<worksheet><sheetPr/><sheetData/><pageMargins left="0.7"/></worksheet>"#
    );
}

#[test]
fn keeps_xml_without_sheet_data_cells_whole() {
    for xml in [
        "<worksheet><sheetData/><pageMargins/></worksheet>",
        "<worksheet><sheetData /></worksheet>",
        "<x:worksheet><x:sheetData><x:row/></x:sheetData></x:worksheet>",
        "<worksheet><sheetDataX/></worksheet>",
        "",
    ] {
        assert_eq!(strip(xml), xml);
    }
    // An element whose name merely starts with `sheetData` is not it.
    assert_eq!(
        strip("<a><sheetDataX/><sheetData><row/></sheetData></a>"),
        "<a><sheetDataX/><sheetData/></a>"
    );
}

#[test]
fn an_unterminated_sheet_data_keeps_what_precedes_it() {
    assert_eq!(strip("<w><sheetData><row>"), "<w><sheetData/>");
}
