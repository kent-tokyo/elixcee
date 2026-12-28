//! `Worksheet.PageSetup`: orientation, paper size, zoom / fit to pages,
//! margins, centring, gridlines, headers and footers, print area and print
//! titles. The VM keeps what the macro set; the `.xlsx` writer merges it into
//! the sheet's `<pageSetup>`, `<pageMargins>`, `<printOptions>`,
//! `<headerFooter>` and `<sheetPr><pageSetUpPr fitToPage>`, and writes the
//! print area and titles as `_xlnm.Print_Area` / `_xlnm.Print_Titles`.

use super::*;

/// The `PageSetup` properties a macro can set and read back.
pub(crate) const PAGE_SETUP_PROPERTIES: &[&str] = &[
    "orientation",
    "papersize",
    "zoom",
    "fittopageswide",
    "fittopagestall",
    "leftmargin",
    "rightmargin",
    "topmargin",
    "bottommargin",
    "headermargin",
    "footermargin",
    "centerhorizontally",
    "centervertically",
    "printgridlines",
    "printheadings",
    "blackandwhite",
    "draft",
    "order",
    "firstpagenumber",
    "leftheader",
    "centerheader",
    "rightheader",
    "leftfooter",
    "centerfooter",
    "rightfooter",
    "printarea",
    "printtitlerows",
    "printtitlecolumns",
];

/// `xlAutomatic`, the default `FirstPageNumber`.
const XL_AUTOMATIC: i64 = -4105;

/// A defined name a macro added (`Names.Add`, `Range.Name = ...`), written
/// to `workbook.xml` on save.
#[derive(Clone, Debug, PartialEq)]
pub(crate) struct AddedName {
    pub name: String,
    /// Sheet key for a sheet-local name, `None` for a workbook name.
    pub local_sheet: Option<String>,
    /// The formula text without its leading `=` (`Sheet1!$A$1:$B$5`).
    pub refers_to: String,
}

/// What the writer puts in place of the source's page fragments.
#[derive(Default, Debug)]
pub(crate) struct PageSetupXml {
    pub fit_to_page: Option<bool>,
    pub print_options: Option<String>,
    pub page_margins: Option<String>,
    pub page_setup: Option<String>,
    pub header_footer: Option<String>,
}

fn default_value(property: &str) -> Variant {
    match property {
        "orientation" | "papersize" | "fittopageswide" | "fittopagestall" | "order" => {
            Variant::Integer(1)
        }
        "zoom" => Variant::Integer(100),
        "leftmargin" | "rightmargin" => Variant::Float(0.7 * 72.0),
        "topmargin" | "bottommargin" => Variant::Float(0.75 * 72.0),
        "headermargin" | "footermargin" => Variant::Float(0.3 * 72.0),
        "centerhorizontally" | "centervertically" | "printgridlines" | "printheadings"
        | "blackandwhite" | "draft" => Variant::Boolean(false),
        "firstpagenumber" => Variant::Integer(XL_AUTOMATIC),
        _ => Variant::Str(String::new().into()),
    }
}

/// `'My Sheet'` / `Sheet1`, as a sheet qualifier in a formula.
pub(crate) fn quote_sheet_name(name: &str) -> String {
    // `Q1` or `R1C1` would read as a cell reference.
    let letters = name.chars().take_while(|c| c.is_ascii_alphabetic()).count();
    let looks_like_cell = (1..=3).contains(&letters)
        && letters < name.len()
        && name[letters..].chars().all(|c| c.is_ascii_digit());
    let r1c1 = name.len() > 1
        && name.starts_with(['R', 'r'])
        && name[1..]
            .chars()
            .all(|c| c.is_ascii_digit() || c == 'C' || c == 'c');
    let plain = name.chars().all(|c| c.is_alphanumeric() || c == '_')
        && !name.chars().next().is_some_and(|c| c.is_ascii_digit())
        && !looks_like_cell
        && !r1c1;
    if plain {
        name.to_string()
    } else {
        format!("'{}'", name.replace('\'', "''"))
    }
}

/// `$A$1:$F$50` / `A1:F50,H1:H9` / `Sheet1!$1:$3` → `'Sheet'!$A$1:$F$50,...`.
fn qualified_areas(sheet_name: &str, text: &str) -> Result<String, String> {
    let quoted = quote_sheet_name(sheet_name);
    let mut out = Vec::new();
    for area in text.trim_start_matches('=').split(',') {
        let area = area.trim();
        let area = area.rsplit_once('!').map_or(area, |(_, a)| a);
        let plain = area.replace('$', "");
        let absolute = match plain.split_once(':') {
            Some((a, b)) => format!("{}:{}", absolute_ref(a)?, absolute_ref(b)?),
            None => absolute_ref(&plain)?,
        };
        out.push(format!("{quoted}!{absolute}"));
    }
    Ok(out.join(","))
}

/// `A1` → `$A$1`, `A` → `$A`, `3` → `$3`.
fn absolute_ref(part: &str) -> Result<String, String> {
    let letters: String = part
        .chars()
        .take_while(|c| c.is_ascii_alphabetic())
        .collect();
    let digits = &part[letters.len()..];
    if (letters.is_empty() && digits.is_empty())
        || !digits.chars().all(|c| c.is_ascii_digit())
        || letters.len() > 3
    {
        return Err(format!("PageSetup: invalid range '{part}'"));
    }
    let mut out = String::new();
    if !letters.is_empty() {
        out.push('$');
        out.push_str(&letters.to_ascii_uppercase());
    }
    if !digits.is_empty() {
        out.push('$');
        out.push_str(digits);
    }
    Ok(out)
}

/// Sets `attr="value"` on the first tag of `xml` (replacing an existing value).
pub(crate) fn set_attr(xml: &str, attr: &str, value: &str) -> String {
    let tag_end = xml.find('>').unwrap_or(xml.len());
    let head = &xml[..tag_end];
    let needle = format!(" {attr}=\"");
    if let Some(at) = head.find(&needle) {
        let start = at + needle.len();
        if let Some(len) = head[start..].find('"') {
            return format!("{}{}{}", &xml[..start], value, &xml[start + len..]);
        }
    }
    let insert = if head.ends_with('/') {
        tag_end - 1
    } else {
        tag_end
    };
    format!(
        "{} {attr}=\"{value}\"{}",
        xml[..insert].trim_end(),
        &xml[insert..]
    )
}

/// `&LLeft&CCenter&RRight` → `[left, center, right]` (`&&` is a literal `&`).
fn header_sections(text: &str) -> [String; 3] {
    let mut sections: [String; 3] = Default::default();
    let mut current = 1;
    let mut chars = text.chars().peekable();
    while let Some(c) = chars.next() {
        if c == '&' {
            match chars.peek() {
                Some('&') => {
                    chars.next();
                    sections[current].push_str("&&");
                    continue;
                }
                Some(&n @ ('L' | 'C' | 'R')) => {
                    chars.next();
                    current = match n {
                        'L' => 0,
                        'C' => 1,
                        _ => 2,
                    };
                    continue;
                }
                _ => {}
            }
        }
        sections[current].push(c);
    }
    sections
}

fn join_sections(sections: &[String; 3]) -> String {
    let mut out = String::new();
    for (code, text) in ["&L", "&C", "&R"].iter().zip(sections) {
        if !text.is_empty() {
            out.push_str(code);
            out.push_str(text);
        }
    }
    out
}

/// The text of `<tag>...</tag>` inside `xml`, unescaped.
fn child_text(xml: &str, tag: &str) -> Option<String> {
    let open = format!("<{tag}");
    let start = xml.find(&open)?;
    let after = &xml[start..];
    let gt = after.find('>')?;
    if after[..gt].ends_with('/') {
        return Some(String::new());
    }
    let body = &after[gt + 1..];
    let end = body.find(&format!("</{tag}>"))?;
    Some(crate::reader::xml_unescape(&body[..end]))
}

fn xml_text(text: &str) -> String {
    text.replace('&', "&amp;")
        .replace('<', "&lt;")
        .replace('>', "&gt;")
}

fn inches(points: &Variant) -> Result<String, String> {
    let inches = to_f64(points)? / 72.0;
    Ok(format!("{}", (inches * 1e6).round() / 1e6))
}

fn bool_attr(v: &Variant) -> &'static str {
    if is_truthy(v) { "1" } else { "0" }
}

impl Vm {
    /// `ws.PageSetup.<property> = value`.
    pub(super) fn page_setup_set(
        &mut self,
        sheet: &str,
        property: &str,
        value: &Variant,
    ) -> Result<(), String> {
        if !PAGE_SETUP_PROPERTIES.contains(&property) {
            return self.skip_unsupported(&format!(
                "PageSetup property '{property}' is not implemented"
            ));
        }
        let value = match property {
            "printarea" | "printtitlerows" | "printtitlecolumns" => {
                let text = match value {
                    Variant::Boolean(false) | Variant::Empty | Variant::Null => String::new(),
                    other => vba_to_str(other),
                };
                if !text.is_empty() {
                    qualified_areas("x", &text)?;
                }
                Variant::Str(text.into())
            }
            "orientation" => {
                let n = to_i64_rounded(value)?;
                if n != 1 && n != 2 {
                    return Err(format!("PageSetup.Orientation: invalid value {n}"));
                }
                Variant::Integer(n)
            }
            "zoom" => match value {
                Variant::Boolean(false) => Variant::Boolean(false),
                other => {
                    let n = to_i64_rounded(other)?;
                    if !(10..=400).contains(&n) {
                        return Err(format!("PageSetup.Zoom must be 10 to 400, got {n}"));
                    }
                    Variant::Integer(n)
                }
            },
            "fittopageswide" | "fittopagestall" => match value {
                Variant::Boolean(false) => Variant::Boolean(false),
                other => Variant::Integer(to_i64_rounded(other)?),
            },
            "papersize" | "order" | "firstpagenumber" => Variant::Integer(to_i64_rounded(value)?),
            p if p.ends_with("margin") => Variant::Float(to_f64(value)?),
            p if p.ends_with("header") || p.ends_with("footer") => {
                Variant::Str(vba_to_str(value).into())
            }
            _ => Variant::Boolean(is_truthy(value)),
        };
        self.xl
            .page_setups
            .entry(sheet.to_string())
            .or_default()
            .insert(property.to_string(), value);
        Ok(())
    }

    /// `ws.PageSetup.<property>`: what the macro set, else Excel's default.
    pub(super) fn page_setup_read(&self, sheet: &str, property: &str) -> Result<Variant, String> {
        if !PAGE_SETUP_PROPERTIES.contains(&property) {
            return Err(format!(
                "PageSetup property '{property}' is not implemented"
            ));
        }
        let set = self.xl.page_setups.get(sheet).and_then(|p| p.get(property));
        Ok(match (property, set) {
            ("printarea" | "printtitlerows" | "printtitlecolumns", Some(Variant::Str(text))) => {
                if text.is_empty() {
                    Variant::Str(String::new().into())
                } else {
                    // Excel answers with an absolute address on the sheet.
                    let qualified = qualified_areas("x", text)?;
                    Variant::Str(qualified.replace("x!", "").into())
                }
            }
            (_, Some(v)) => v.clone(),
            (_, None) => default_value(property),
        })
    }

    /// `Names.Add Name:=..., RefersTo:=...` / `Range.Name = ...`.
    pub(super) fn add_defined_name(
        &mut self,
        name: &str,
        local_sheet: Option<String>,
        refers_to: &str,
    ) -> Result<(), String> {
        let name = name.trim();
        if name.is_empty()
            || name.contains(' ')
            || name.chars().next().is_some_and(|c| c.is_ascii_digit())
        {
            return Err(format!("Names.Add: invalid name '{name}'"));
        }
        let refers_to = refers_to.trim().trim_start_matches('=').to_string();
        let local_address = refers_to
            .rsplit_once('!')
            .map_or(refers_to.as_str(), |(_, a)| a)
            .replace('$', "");
        if parse_range_addr(&local_address).is_some() {
            self.named_ranges.insert(name.to_lowercase(), local_address);
        }
        self.xl
            .added_names
            .retain(|n| !(n.name.eq_ignore_ascii_case(name) && n.local_sheet == local_sheet));
        self.xl.added_names.push(AddedName {
            name: name.to_string(),
            local_sheet,
            refers_to,
        });
        Ok(())
    }

    /// The `_xlnm.Print_Area` / `_xlnm.Print_Titles` names to write, per
    /// sheet key: `(name, Some(text))` sets it, `(name, None)` removes it.
    pub(crate) fn print_defined_names(&self) -> Vec<(String, String, Option<String>)> {
        let mut out = Vec::new();
        let mut keys: Vec<&String> = self.xl.page_setups.keys().collect();
        keys.sort();
        for key in keys {
            let props = &self.xl.page_setups[key];
            let sheet_name = self.sheet_display_name(key);
            let qualify = |p: &str| -> Option<Option<String>> {
                match props.get(p)? {
                    Variant::Str(text) if !text.is_empty() => {
                        Some(qualified_areas(&sheet_name, text).ok())
                    }
                    _ => Some(None),
                }
            };
            if let Some(area) = qualify("printarea") {
                out.push((key.clone(), "_xlnm.Print_Area".to_string(), area));
            }
            let cols = qualify("printtitlecolumns");
            let rows = qualify("printtitlerows");
            if cols.is_some() || rows.is_some() {
                let parts: Vec<String> = [cols.flatten(), rows.flatten()]
                    .into_iter()
                    .flatten()
                    .collect();
                let text = (!parts.is_empty()).then(|| parts.join(","));
                out.push((key.clone(), "_xlnm.Print_Titles".to_string(), text));
            }
        }
        out
    }

    /// The page fragments to write for `sheet`, merged over the source's own.
    /// `None` when the macro changed nothing on this sheet's page setup.
    pub(crate) fn page_setup_xml(
        &self,
        sheet: &str,
        page_margins: Option<&str>,
        page_setup: Option<&str>,
        print_options: Option<&str>,
        header_footer: Option<&str>,
    ) -> Option<PageSetupXml> {
        let props = self.xl.page_setups.get(sheet)?;
        let get = |p: &str| props.get(p);
        let mut out = PageSetupXml::default();

        // <pageMargins>: every attribute is required.
        if props.keys().any(|k| k.ends_with("margin")) {
            let mut xml = page_margins.map(str::to_string).unwrap_or_else(|| {
                "<pageMargins left=\"0.7\" right=\"0.7\" top=\"0.75\" bottom=\"0.75\" \
                 header=\"0.3\" footer=\"0.3\"/>"
                    .to_string()
            });
            for (prop, attr) in [
                ("leftmargin", "left"),
                ("rightmargin", "right"),
                ("topmargin", "top"),
                ("bottommargin", "bottom"),
                ("headermargin", "header"),
                ("footermargin", "footer"),
            ] {
                if let Some(v) = get(prop).and_then(|v| inches(v).ok()) {
                    xml = set_attr(&xml, attr, &v);
                }
            }
            out.page_margins = Some(xml);
        } else {
            out.page_margins = page_margins.map(str::to_string);
        }

        // <printOptions>
        let print_attrs = [
            ("centerhorizontally", "horizontalCentered"),
            ("centervertically", "verticalCentered"),
            ("printheadings", "headings"),
            ("printgridlines", "gridLines"),
        ];
        if print_attrs.iter().any(|(p, _)| get(p).is_some()) {
            let mut xml = print_options
                .map(str::to_string)
                .unwrap_or_else(|| "<printOptions/>".to_string());
            for (prop, attr) in print_attrs {
                if let Some(v) = get(prop) {
                    xml = set_attr(&xml, attr, bool_attr(v));
                }
            }
            out.print_options = Some(xml);
        } else {
            out.print_options = print_options.map(str::to_string);
        }

        // <pageSetup>
        let zoom_off = matches!(get("zoom"), Some(Variant::Boolean(false)));
        let setup_props = [
            "orientation",
            "papersize",
            "zoom",
            "fittopageswide",
            "fittopagestall",
            "order",
            "firstpagenumber",
            "blackandwhite",
            "draft",
        ];
        if setup_props.iter().any(|p| get(p).is_some()) {
            let mut xml = page_setup
                .map(str::to_string)
                .unwrap_or_else(|| "<pageSetup/>".to_string());
            for prop in setup_props {
                let Some(v) = get(prop) else { continue };
                xml = match prop {
                    "orientation" => set_attr(
                        &xml,
                        "orientation",
                        if to_i64_rounded(v).ok() == Some(2) {
                            "landscape"
                        } else {
                            "portrait"
                        },
                    ),
                    "papersize" => set_attr(&xml, "paperSize", &vba_to_str(v)),
                    "zoom" if !zoom_off => set_attr(&xml, "scale", &vba_to_str(v)),
                    "fittopageswide" | "fittopagestall" => {
                        let n = match v {
                            Variant::Boolean(false) => 0,
                            other => to_i64_rounded(other).unwrap_or(1),
                        };
                        let attr = if prop == "fittopageswide" {
                            "fitToWidth"
                        } else {
                            "fitToHeight"
                        };
                        set_attr(&xml, attr, &n.to_string())
                    }
                    "order" => set_attr(
                        &xml,
                        "pageOrder",
                        if to_i64_rounded(v).ok() == Some(2) {
                            "overThenDown"
                        } else {
                            "downThenOver"
                        },
                    ),
                    "firstpagenumber" => match to_i64_rounded(v) {
                        Ok(n) if n != XL_AUTOMATIC => {
                            let xml = set_attr(&xml, "firstPageNumber", &n.to_string());
                            set_attr(&xml, "useFirstPageNumber", "1")
                        }
                        _ => set_attr(&xml, "useFirstPageNumber", "0"),
                    },
                    "blackandwhite" => set_attr(&xml, "blackAndWhite", bool_attr(v)),
                    "draft" => set_attr(&xml, "draft", bool_attr(v)),
                    _ => xml,
                };
            }
            out.page_setup = Some(xml);
        } else {
            out.page_setup = page_setup.map(str::to_string);
        }
        if let Some(zoom) = get("zoom") {
            out.fit_to_page = Some(matches!(zoom, Variant::Boolean(false)));
        }

        // <headerFooter>
        let header_props = [
            ["leftheader", "centerheader", "rightheader"],
            ["leftfooter", "centerfooter", "rightfooter"],
        ];
        if header_props.iter().flatten().any(|p| get(p).is_some()) {
            let mut parts = Vec::new();
            for (tag, names) in ["oddHeader", "oddFooter"].iter().zip(header_props) {
                let mut sections = header_sections(
                    &header_footer
                        .and_then(|x| child_text(x, tag))
                        .unwrap_or_default(),
                );
                for (i, prop) in names.iter().enumerate() {
                    if let Some(v) = get(prop) {
                        sections[i] = vba_to_str(v);
                    }
                }
                let text = join_sections(&sections);
                if !text.is_empty() {
                    parts.push(format!("<{tag}>{}</{tag}>", xml_text(&text)));
                }
            }
            // Keep the source's even/first-page headers as they were.
            if let Some(source) = header_footer {
                for tag in ["evenHeader", "evenFooter", "firstHeader", "firstFooter"] {
                    if let Some(text) = child_text(source, tag) {
                        parts.push(format!("<{tag}>{}</{tag}>", xml_text(&text)));
                    }
                }
            }
            let open = header_footer
                .and_then(|x| {
                    x.find('>')
                        .map(|gt| x[..gt].trim_end_matches('/').to_string())
                })
                .unwrap_or_else(|| "<headerFooter".to_string());
            out.header_footer = Some(format!("{open}>{}</headerFooter>", parts.concat()));
        } else {
            out.header_footer = header_footer.map(str::to_string);
        }
        Some(out)
    }
}

/// `<sheetPr>` with `<pageSetUpPr fitToPage>` and `<tabColor>` changed.
/// `tab_color`: `Some(None)` removes the tab colour, `Some(Some(argb))` sets it.
pub(crate) fn sheet_pr_with(
    source: Option<&str>,
    fit_to_page: Option<bool>,
    tab_color: Option<Option<&str>>,
) -> Option<String> {
    if fit_to_page.is_none() && tab_color.is_none() {
        return source.map(str::to_string);
    }
    let source = source.unwrap_or("<sheetPr/>");
    let gt = source.find('>')?;
    let self_closing = source[..gt].ends_with('/');
    let open = source[..gt].trim_end_matches('/').to_string() + ">";
    let body = if self_closing {
        ""
    } else {
        let end = source.rfind("</sheetPr>")?;
        &source[gt + 1..end]
    };
    let mut tab = crate::reader::extract_raw_element(body, "tabColor").map(|s| s.to_string());
    let outline = crate::reader::extract_raw_element(body, "outlinePr").map(|s| s.to_string());
    let mut setup = crate::reader::extract_raw_element(body, "pageSetUpPr").map(|s| s.to_string());
    if let Some(color) = tab_color {
        tab = color.map(|argb| format!("<tabColor rgb=\"{argb}\"/>"));
    }
    if let Some(fit) = fit_to_page {
        let xml = setup.unwrap_or_else(|| "<pageSetUpPr/>".to_string());
        setup = Some(set_attr(&xml, "fitToPage", if fit { "1" } else { "0" }));
    }
    let children: String = [tab, outline, setup].into_iter().flatten().collect();
    Some(format!("{open}{children}</sheetPr>"))
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn set_attr_replaces_or_inserts() {
        assert_eq!(set_attr("<a x=\"1\"/>", "x", "2"), "<a x=\"2\"/>");
        assert_eq!(set_attr("<a/>", "y", "3"), "<a y=\"3\"/>");
        assert_eq!(
            set_attr("<a z=\"1\">t</a>", "y", "3"),
            "<a z=\"1\" y=\"3\">t</a>"
        );
    }

    #[test]
    fn header_sections_split_on_section_codes() {
        let s = header_sections("&L左&C&P / &N&R&&R");
        assert_eq!(
            s,
            ["左".to_string(), "&P / &N".to_string(), "&&R".to_string()]
        );
        assert_eq!(join_sections(&s), "&L左&C&P / &N&R&&R");
        assert_eq!(header_sections("plain")[1], "plain");
    }

    #[test]
    fn areas_are_qualified_and_absolute() {
        assert_eq!(
            qualified_areas("月次 集計", "A1:F50").unwrap(),
            "'月次 集計'!$A$1:$F$50"
        );
        assert_eq!(qualified_areas("Sheet1", "$1:$3").unwrap(), "Sheet1!$1:$3");
        assert_eq!(
            qualified_areas("S", "a1:b2,D1").unwrap(),
            "S!$A$1:$B$2,S!$D$1"
        );
        assert!(qualified_areas("S", "A1:").is_err());
        assert_eq!(quote_sheet_name("予算_報告"), "予算_報告");
        assert_eq!(quote_sheet_name("Q1"), "'Q1'");
        assert_eq!(quote_sheet_name("R2C3"), "'R2C3'");
        assert_eq!(quote_sheet_name("Report"), "Report");
        assert_eq!(quote_sheet_name("It's"), "'It''s'");
    }

    #[test]
    fn sheet_pr_keeps_children_in_schema_order() {
        let src = "<sheetPr codeName=\"Sheet1\"><outlinePr summaryBelow=\"0\"/></sheetPr>";
        assert_eq!(
            sheet_pr_with(Some(src), Some(true), Some(Some("FFFF0000"))).unwrap(),
            "<sheetPr codeName=\"Sheet1\"><tabColor rgb=\"FFFF0000\"/>\
             <outlinePr summaryBelow=\"0\"/><pageSetUpPr fitToPage=\"1\"/></sheetPr>"
        );
        assert_eq!(
            sheet_pr_with(None, Some(true), None).unwrap(),
            "<sheetPr><pageSetUpPr fitToPage=\"1\"/></sheetPr>"
        );
        assert_eq!(
            sheet_pr_with(Some("<sheetPr/>"), None, None).unwrap(),
            "<sheetPr/>"
        );
    }
}
