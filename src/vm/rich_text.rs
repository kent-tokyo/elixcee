//! Rich text: one cell string made of runs with their own fonts (bold
//! words, a red part, a superscript), what openpyxl calls `CellRichText`.
//!
//! The cell itself keeps its plain string value, so formulas, search and
//! every reader see the text as before. The runs are kept beside it and
//! written as the cell's own shared-string entry on save, as long as the
//! cell still holds that same text.

use super::*;

/// The font of one run. Every field is optional: an unset one follows the
/// cell's own font.
#[derive(Debug, Clone, Default, PartialEq)]
pub struct RunFont {
    /// Font name (`<rFont>`), e.g. `"Calibri"`.
    pub name: Option<String>,
    pub charset: Option<u32>,
    pub family: Option<u32>,
    pub bold: Option<bool>,
    pub italic: Option<bool>,
    pub strike: Option<bool>,
    /// `AARRGGBB` colour.
    pub color: Option<String>,
    /// Theme colour index, when the colour comes from the theme.
    pub theme_color: Option<u32>,
    /// Size in points.
    pub size: Option<f64>,
    /// `"single"`, `"double"`, `"singleAccounting"` or `"doubleAccounting"`.
    pub underline: Option<String>,
    /// `"superscript"`, `"subscript"` or `"baseline"`.
    pub vert_align: Option<String>,
    /// `"major"` or `"minor"`.
    pub scheme: Option<String>,
}

/// One run: its text, and its font (`None` = the cell's own font).
#[derive(Debug, Clone, Default, PartialEq)]
pub struct TextRun {
    pub text: String,
    pub font: Option<RunFont>,
}

/// Rich text set on a cell through the API.
#[derive(Debug, Clone, PartialEq)]
pub(crate) struct RichTextCell {
    pub(crate) runs: Vec<TextRun>,
    /// The runs joined: the cell value they belong to.
    pub(crate) text: String,
    /// The shared-string key the writer uses: a NUL (which no XML text can
    /// hold, so it never collides with a plain string) followed by the
    /// `<si>` element.
    pub(crate) sst_key: String,
    /// Read from the loaded file's inline string, not set through the API.
    pub(crate) loaded: bool,
}

/// Cache of a loaded file's rich shared strings, shared by clones of a Vm.
#[derive(Clone, Default)]
pub(crate) struct LoadedRichStrings(Arc<Mutex<Option<LoadedRichCache>>>);

type LoadedRichCache = (
    String,
    Option<std::time::SystemTime>,
    Arc<HashMap<String, String>>,
);

impl LoadedRichStrings {
    fn get(&self, path: &str) -> Result<Arc<HashMap<String, String>>, String> {
        let modified = std::fs::metadata(path).and_then(|m| m.modified()).ok();
        let mut slot = self.0.lock().unwrap_or_else(|e| e.into_inner());
        if let Some((p, m, map)) = slot.as_ref()
            && p == path
            && *m == modified
        {
            return Ok(Arc::clone(map));
        }
        let map = match crate::reader::read_raw_zip_entry_if_present(path, "xl/sharedStrings.xml")?
        {
            Some(bytes) => {
                crate::reader::xlsx_phonetic_shared_strings(&String::from_utf8_lossy(&bytes))
            }
            None => HashMap::new(),
        };
        let map = Arc::new(map);
        *slot = Some((path.to_string(), modified, Arc::clone(&map)));
        Ok(map)
    }
}

pub(crate) const UNDERLINE_STYLES: &[&str] =
    &["single", "double", "singleAccounting", "doubleAccounting"];
pub(crate) const VERT_ALIGNS: &[&str] = &["superscript", "subscript", "baseline"];
pub(crate) const FONT_SCHEMES: &[&str] = &["major", "minor"];

impl Vm {
    /// Writes `runs` into 1-based `(row, col)` of sheet `key`: the cell's
    /// value becomes the joined text, and the runs' fonts are saved with it.
    pub fn set_rich_text_on_sheet(
        &mut self,
        key: &str,
        row: u32,
        col: u32,
        runs: Vec<TextRun>,
    ) -> Result<(), String> {
        if !self.sheets.contains_key(key) {
            return Err(format!("no sheet named '{key}'"));
        }
        let runs: Vec<TextRun> = runs.into_iter().filter(|r| !r.text.is_empty()).collect();
        for run in &runs {
            if let Some(font) = &run.font {
                validate_font(font)?;
            }
        }
        let text: String = runs.iter().map(|r| r.text.as_str()).collect();
        self.set_cell_value_on_sheet(key, row, col, Variant::Str(text.clone().into()))?;
        let cells = self.rich_text_cells.entry(key.to_string()).or_default();
        if runs.is_empty() {
            cells.remove(&(row, col));
            return Ok(());
        }
        let sst_key = format!("\0{}", rich_text_si(&runs));
        cells.insert(
            (row, col),
            RichTextCell {
                runs,
                text,
                sst_key,
                loaded: false,
            },
        );
        Ok(())
    }

    /// The runs of 1-based `(row, col)` on sheet `key`: those set through
    /// the API while the cell still holds their text, else the runs of the
    /// loaded file's shared string for the cell's text (when
    /// `include_loaded`). `None` when the
    /// cell holds no rich text.
    pub fn rich_text_on_sheet(
        &self,
        key: &str,
        row: u32,
        col: u32,
        include_loaded: bool,
    ) -> Result<Option<Vec<TextRun>>, String> {
        let value = self
            .sheets
            .get(key)
            .ok_or_else(|| format!("no sheet named '{key}'"))?
            .get(&(row, col))
            .map(|c| c.value.clone());
        let Some(Variant::Str(text)) = value else {
            return Ok(None);
        };
        if let Some(cell) = self.session_rich_text(key, row, col, &text) {
            return Ok((include_loaded || !cell.loaded).then(|| cell.runs.clone()));
        }
        let Some(path) = self
            .loaded_workbook_path
            .as_deref()
            .filter(|_| include_loaded)
        else {
            return Ok(None);
        };
        let rich = self.loaded_rich_strings.get(path)?;
        Ok(rich
            .get(&*text)
            .map(|si| parse_rich_text_si(si))
            .filter(|runs| runs.iter().any(|r| r.font.is_some())))
    }

    /// The API-set rich text of a cell, when the cell still holds its text.
    pub(crate) fn session_rich_text(
        &self,
        key: &str,
        row: u32,
        col: u32,
        text: &str,
    ) -> Option<&RichTextCell> {
        self.rich_text_cells
            .get(key)?
            .get(&(row, col))
            .filter(|cell| cell.text == text)
    }

    /// Keeps the loaded file's rich inline strings (openpyxl writes rich
    /// text that way) so a save writes them back.
    pub(crate) fn set_loaded_inline_rich_text(
        &mut self,
        sheets: Vec<(String, crate::reader::InlineRichStrings)>,
    ) {
        self.rich_text_cells.clear();
        for (name, cells) in sheets {
            let map = cells
                .into_iter()
                .map(|(pos, si)| {
                    let runs = parse_rich_text_si(&si);
                    let text = runs.iter().map(|r| r.text.as_str()).collect();
                    let cell = RichTextCell {
                        runs,
                        text,
                        sst_key: format!("\0{si}"),
                        loaded: true,
                    };
                    (pos, cell)
                })
                .collect();
            self.rich_text_cells.insert(name.to_lowercase(), map);
        }
    }

    /// Forgets the rich text of the cells in `top_left..=bottom_right` on
    /// `key`: a plain write replaces it.
    pub(super) fn drop_rich_text_in(
        &mut self,
        key: &str,
        top_left: (u32, u32),
        bottom_right: (u32, u32),
    ) {
        if let Some(cells) = self.rich_text_cells.get_mut(key) {
            cells.retain(|&(r, c), _| {
                !(top_left.0 <= r && r <= bottom_right.0 && top_left.1 <= c && c <= bottom_right.1)
            });
        }
    }

    pub(super) fn shift_rich_text_for_structural_edit(
        &mut self,
        key: &str,
        axis: formula::RefAxis,
        edit: formula::StructuralEdit,
    ) {
        if let Some(cells) = self.rich_text_cells.get(key) {
            let shifted = shift_keyed_cell_map(cells, axis, edit);
            self.rich_text_cells.insert(key.to_string(), shifted);
        }
    }
}

fn validate_font(font: &RunFont) -> Result<(), String> {
    if let Some(u) = &font.underline
        && !UNDERLINE_STYLES.contains(&u.as_str())
    {
        return Err(format!(
            "invalid underline '{u}': use one of {}",
            UNDERLINE_STYLES.join(", ")
        ));
    }
    if let Some(v) = &font.vert_align
        && !VERT_ALIGNS.contains(&v.as_str())
    {
        return Err(format!(
            "invalid vert_align '{v}': use one of {}",
            VERT_ALIGNS.join(", ")
        ));
    }
    if let Some(s) = &font.scheme
        && !FONT_SCHEMES.contains(&s.as_str())
    {
        return Err(format!("invalid scheme '{s}': use major or minor"));
    }
    if let Some(size) = font.size
        && !(size.is_finite() && size > 0.0 && size <= 409.0)
    {
        return Err(format!("invalid font size {size}: use 1 to 409 points"));
    }
    if let Some(color) = &font.color {
        let hex = color.trim_start_matches('#');
        if !((hex.len() == 6 || hex.len() == 8) && hex.chars().all(|c| c.is_ascii_hexdigit())) {
            return Err(format!(
                "invalid colour '{color}': use RRGGBB or AARRGGBB hex, e.g. 'FF0000'"
            ));
        }
    }
    Ok(())
}

fn argb(color: &str) -> String {
    let hex = color.trim_start_matches('#').to_ascii_uppercase();
    if hex.len() == 6 {
        format!("FF{hex}")
    } else {
        hex
    }
}

/// The `<si>` element for `runs`, `<rPr>` children in schema order.
pub(crate) fn rich_text_si(runs: &[TextRun]) -> String {
    use std::fmt::Write as _;
    let mut out = String::from("<si>");
    for run in runs {
        out.push_str("<r>");
        if let Some(font) = &run.font {
            out.push_str("<rPr>");
            if let Some(name) = &font.name {
                let _ = write!(out, "<rFont val=\"{}\"/>", crate::xml_escape(name));
            }
            if let Some(v) = font.charset {
                let _ = write!(out, "<charset val=\"{v}\"/>");
            }
            if let Some(v) = font.family {
                let _ = write!(out, "<family val=\"{v}\"/>");
            }
            for (tag, flag) in [
                ("b", font.bold),
                ("i", font.italic),
                ("strike", font.strike),
            ] {
                match flag {
                    Some(true) => {
                        let _ = write!(out, "<{tag}/>");
                    }
                    Some(false) => {
                        let _ = write!(out, "<{tag} val=\"0\"/>");
                    }
                    None => {}
                }
            }
            if let Some(color) = &font.color {
                let _ = write!(out, "<color rgb=\"{}\"/>", argb(color));
            } else if let Some(theme) = font.theme_color {
                let _ = write!(out, "<color theme=\"{theme}\"/>");
            }
            if let Some(size) = font.size {
                let _ = write!(out, "<sz val=\"{size}\"/>");
            }
            match font.underline.as_deref() {
                Some("single") => out.push_str("<u/>"),
                Some(style) => {
                    let _ = write!(out, "<u val=\"{style}\"/>");
                }
                None => {}
            }
            if let Some(v) = &font.vert_align {
                let _ = write!(out, "<vertAlign val=\"{v}\"/>");
            }
            if let Some(v) = &font.scheme {
                let _ = write!(out, "<scheme val=\"{v}\"/>");
            }
            out.push_str("</rPr>");
        }
        let _ = write!(
            out,
            "<t xml:space=\"preserve\">{}</t></r>",
            crate::xml_escape(&run.text)
        );
    }
    out.push_str("</si>");
    out
}

/// The runs of a shared-string `<si>` element. Furigana (`<rPh>`) is
/// skipped; an `<si>` with a single `<t>` gives one run without a font.
pub(crate) fn parse_rich_text_si(si: &str) -> Vec<TextRun> {
    let si = strip_elements(si, "rPh");
    let mut runs = Vec::new();
    let mut rest = si.as_str();
    let mut saw_run = false;
    while let Some(start) = find_start_tag(rest, "r") {
        saw_run = true;
        let tail = &rest[start..];
        let Some(end) = tail.find("</r>") else { break };
        let body = &tail[..end];
        rest = &tail[end + "</r>".len()..];
        let font = element_body(body, "rPr").map(parse_run_font);
        runs.push(TextRun {
            text: text_of(body),
            font,
        });
    }
    if !saw_run {
        let text = text_of(&si);
        if !text.is_empty() {
            runs.push(TextRun { text, font: None });
        }
    }
    runs
}

fn parse_run_font(rpr: &str) -> RunFont {
    let flag = |tag: &str| {
        empty_element_attrs(rpr, tag)
            .map(|attrs| !matches!(attr(attrs, "val").as_deref(), Some("0" | "false")))
    };
    let val = |tag: &str| empty_element_attrs(rpr, tag).and_then(|a| attr(a, "val"));
    let color = empty_element_attrs(rpr, "color");
    RunFont {
        name: val("rFont"),
        charset: val("charset").and_then(|v| v.parse().ok()),
        family: val("family").and_then(|v| v.parse().ok()),
        bold: flag("b"),
        italic: flag("i"),
        strike: flag("strike"),
        color: color.and_then(|a| attr(a, "rgb")),
        theme_color: color
            .and_then(|a| attr(a, "theme"))
            .and_then(|v| v.parse().ok()),
        size: val("sz").and_then(|v| v.parse().ok()),
        underline: empty_element_attrs(rpr, "u")
            .map(|a| attr(a, "val").unwrap_or_else(|| "single".to_string()))
            .filter(|u| u != "none"),
        vert_align: val("vertAlign"),
        scheme: val("scheme"),
    }
}

/// Byte offset of the next `<tag>` or `<tag ...>` start tag (not `<tagX`).
fn find_start_tag(xml: &str, tag: &str) -> Option<usize> {
    let open = format!("<{tag}");
    let mut from = 0;
    while let Some(i) = xml[from..].find(&open) {
        let at = from + i;
        if matches!(
            xml.as_bytes().get(at + open.len()),
            Some(b'>' | b' ' | b'\t' | b'\n' | b'\r' | b'/')
        ) {
            return Some(at);
        }
        from = at + open.len();
    }
    None
}

/// The content of the first `<tag ...>...</tag>` in `xml`.
fn element_body<'x>(xml: &'x str, tag: &str) -> Option<&'x str> {
    let start = find_start_tag(xml, tag)?;
    let tail = &xml[start..];
    let open_end = tail.find('>')?;
    if tail[..open_end].ends_with('/') {
        return Some("");
    }
    let close = format!("</{tag}>");
    let body = &tail[open_end + 1..];
    Some(&body[..body.find(&close)?])
}

/// The attribute text of the first `<tag .../>` (or `<tag ...>`) in `xml`.
fn empty_element_attrs<'x>(xml: &'x str, tag: &str) -> Option<&'x str> {
    let start = find_start_tag(xml, tag)?;
    let tail = &xml[start + tag.len() + 1..];
    let end = tail.find('>')?;
    Some(tail[..end].trim_end_matches('/'))
}

fn attr(attrs: &str, name: &str) -> Option<String> {
    let mut from = 0;
    let pat = format!("{name}=");
    while let Some(i) = attrs[from..].find(&pat) {
        let at = from + i;
        let boundary = at == 0 || attrs.as_bytes()[at - 1].is_ascii_whitespace();
        let quote = attrs.as_bytes().get(at + pat.len()).copied();
        if boundary && matches!(quote, Some(b'"' | b'\'')) {
            let q = quote.unwrap() as char;
            let value = &attrs[at + pat.len() + 1..];
            let end = value.find(q)?;
            return Some(crate::reader::xml_unescape(&value[..end]));
        }
        from = at + pat.len();
    }
    None
}

/// The joined, unescaped text of every `<t>` in `xml`.
fn text_of(xml: &str) -> String {
    let mut out = String::new();
    let mut rest = xml;
    while let Some(start) = find_start_tag(rest, "t") {
        let tail = &rest[start..];
        let Some(open_end) = tail.find('>') else {
            break;
        };
        if tail[..open_end].ends_with('/') {
            rest = &tail[open_end + 1..];
            continue;
        }
        let body = &tail[open_end + 1..];
        let Some(end) = body.find("</t>") else { break };
        out.push_str(&crate::reader::decode_xstring(
            &crate::reader::xml_text_cow(&body[..end]),
        ));
        rest = &body[end + "</t>".len()..];
    }
    out
}

/// `xml` without any `<tag>...</tag>` element.
fn strip_elements(xml: &str, tag: &str) -> String {
    let close = format!("</{tag}>");
    let mut out = String::with_capacity(xml.len());
    let mut rest = xml;
    while let Some(start) = find_start_tag(rest, tag) {
        out.push_str(&rest[..start]);
        let tail = &rest[start..];
        match tail.find(&close) {
            Some(end) => rest = &tail[end + close.len()..],
            None => {
                rest = "";
                break;
            }
        }
    }
    out.push_str(rest);
    out
}

#[cfg(test)]
mod tests {
    use super::*;

    fn bold(text: &str) -> TextRun {
        TextRun {
            text: text.into(),
            font: Some(RunFont {
                bold: Some(true),
                ..Default::default()
            }),
        }
    }

    #[test]
    fn si_round_trips_through_the_parser() {
        let runs = vec![
            TextRun {
                text: "plain ".into(),
                font: None,
            },
            bold("bold"),
            TextRun {
                text: " red & <big>".into(),
                font: Some(RunFont {
                    name: Some("Arial".into()),
                    color: Some("ff0000".into()),
                    size: Some(14.0),
                    underline: Some("double".into()),
                    vert_align: Some("superscript".into()),
                    italic: Some(false),
                    ..Default::default()
                }),
            },
        ];
        let si = rich_text_si(&runs);
        assert!(si.contains("<rPr><b/></rPr>"), "{si}");
        assert!(si.contains(
            "<rPr><rFont val=\"Arial\"/><i val=\"0\"/><color rgb=\"FFFF0000\"/><sz val=\"14\"/><u val=\"double\"/><vertAlign val=\"superscript\"/></rPr>"
        ), "{si}");
        assert!(si.contains("red &amp; &lt;big&gt;"));
        let parsed = parse_rich_text_si(&si);
        assert_eq!(parsed.len(), 3);
        assert_eq!(parsed[0], runs[0]);
        assert_eq!(parsed[1], runs[1]);
        assert_eq!(parsed[2].text, " red & <big>");
        let font = parsed[2].font.as_ref().unwrap();
        assert_eq!(font.color.as_deref(), Some("FFFF0000"));
        assert_eq!(font.size, Some(14.0));
        assert_eq!(font.italic, Some(false));
        assert_eq!(font.underline.as_deref(), Some("double"));
    }

    #[test]
    fn parser_reads_excel_shaped_runs_and_skips_furigana() {
        let si = concat!(
            "<si><r><rPr><b/><sz val=\"11\"/><color theme=\"1\"/><rFont val=\"Calibri\"/>",
            "<family val=\"2\"/><scheme val=\"minor\"/></rPr><t>山田</t></r>",
            "<r><rPr><u/></rPr><t xml:space=\"preserve\"> 様</t></r>",
            "<rPh sb=\"0\" eb=\"2\"><t>ヤマダ</t></rPh></si>"
        );
        let runs = parse_rich_text_si(si);
        assert_eq!(runs.len(), 2);
        assert_eq!(runs[0].text, "山田");
        let f = runs[0].font.as_ref().unwrap();
        assert_eq!(f.bold, Some(true));
        assert_eq!(f.theme_color, Some(1));
        assert_eq!(f.name.as_deref(), Some("Calibri"));
        assert_eq!(f.family, Some(2));
        assert_eq!(f.scheme.as_deref(), Some("minor"));
        assert_eq!(runs[1].text, " 様");
        assert_eq!(
            runs[1].font.as_ref().unwrap().underline.as_deref(),
            Some("single")
        );
        assert_eq!(
            parse_rich_text_si("<si><t>only</t><rPh><t>x</t></rPh></si>"),
            vec![TextRun {
                text: "only".into(),
                font: None
            }]
        );
    }

    #[test]
    fn setting_rich_text_writes_the_joined_value_and_keeps_runs() {
        let mut vm = Vm::new();
        vm.ensure_sheet_at("Sheet1", None);
        let key = "sheet1";
        vm.set_rich_text_on_sheet(key, 2, 3, vec![bold("Hello"), bold(" world")])
            .unwrap();
        assert_eq!(
            vm.sheets[key].get(&(2, 3)).unwrap().value,
            Variant::Str("Hello world".into())
        );
        let runs = vm.rich_text_on_sheet(key, 2, 3, true).unwrap().unwrap();
        assert_eq!(runs.len(), 2);
        // A plain overwrite drops the runs.
        vm.set_cell_value_on_sheet(key, 2, 3, Variant::Str("other".into()))
            .unwrap();
        assert_eq!(vm.rich_text_on_sheet(key, 2, 3, true).unwrap(), None);
        assert!(
            vm.set_rich_text_on_sheet(
                key,
                1,
                1,
                vec![TextRun {
                    text: "x".into(),
                    font: Some(RunFont {
                        underline: Some("wavy".into()),
                        ..Default::default()
                    })
                }]
            )
            .is_err()
        );
    }
}
