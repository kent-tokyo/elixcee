//! Document properties (`docProps/core.xml`): title, author, keywords,
//! dates and the rest of the OPC core properties (openpyxl's
//! `wb.properties`). The writer regenerates `core.xml` only when one was set
//! through the API; otherwise the source's part passes through untouched.

use super::*;

/// `(API name, element as written, local name)` for every core property.
pub const CORE_PROPERTIES: &[(&str, &str, &str)] = &[
    ("title", "dc:title", "title"),
    ("subject", "dc:subject", "subject"),
    ("creator", "dc:creator", "creator"),
    ("keywords", "cp:keywords", "keywords"),
    ("description", "dc:description", "description"),
    ("last_modified_by", "cp:lastModifiedBy", "lastModifiedBy"),
    ("revision", "cp:revision", "revision"),
    ("category", "cp:category", "category"),
    ("content_status", "cp:contentStatus", "contentStatus"),
    ("identifier", "dc:identifier", "identifier"),
    ("language", "dc:language", "language"),
    ("version", "cp:version", "version"),
    ("created", "dcterms:created", "created"),
    ("modified", "dcterms:modified", "modified"),
    ("last_printed", "cp:lastPrinted", "lastPrinted"),
];

const DATE_PROPERTIES: &[&str] = &["created", "modified", "last_printed"];

pub(crate) const CORE_PROPERTIES_REL_TYPE: &str =
    "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties";
pub(crate) const CORE_PROPERTIES_CONTENT_TYPE: &str =
    "application/vnd.openxmlformats-package.core-properties+xml";

/// `2024-03-15`, `2024-03-15T09:30:00Z`, `2024-03-15T09:30:00.5+09:00`.
fn is_w3cdtf(text: &str) -> bool {
    let b = text.as_bytes();
    let digits =
        |r: std::ops::Range<usize>| b.get(r).is_some_and(|s| s.iter().all(u8::is_ascii_digit));
    if !(digits(0..4)
        && b.get(4) == Some(&b'-')
        && digits(5..7)
        && b.get(7) == Some(&b'-')
        && digits(8..10))
    {
        return false;
    }
    if b.len() == 10 {
        return true;
    }
    if b.get(10) != Some(&b'T') || !(digits(11..13) && b.get(13) == Some(&b':') && digits(14..16)) {
        return false;
    }
    let mut i = 16;
    if b.get(i) == Some(&b':') {
        if !digits(i + 1..i + 3) {
            return false;
        }
        i += 3;
        if b.get(i) == Some(&b'.') {
            i += 1;
            let start = i;
            while b.get(i).is_some_and(u8::is_ascii_digit) {
                i += 1;
            }
            if i == start {
                return false;
            }
        }
    }
    match &text[i..] {
        "" | "Z" => true,
        zone => {
            let z = zone.as_bytes();
            z.len() == 6
                && (z[0] == b'+' || z[0] == b'-')
                && z[1..3].iter().all(u8::is_ascii_digit)
                && z[3] == b':'
                && z[4..6].iter().all(u8::is_ascii_digit)
        }
    }
}

/// The text of the first element named `local` (any prefix) in `xml`.
fn element_text(xml: &str, local: &str) -> Option<String> {
    let mut from = 0;
    while let Some(lt) = xml[from..].find('<').map(|i| i + from) {
        from = lt + 1;
        let rest = &xml[lt + 1..];
        let name_end = rest.find(|c: char| c == '>' || c == '/' || c.is_whitespace())?;
        let name = &rest[..name_end];
        let bare = name.rsplit(':').next().unwrap_or(name);
        if bare != local || name.starts_with('/') {
            continue;
        }
        let gt = rest.find('>')?;
        if rest[..gt].ends_with('/') {
            return Some(String::new());
        }
        let body = &rest[gt + 1..];
        let close = format!("</{name}>");
        let end = body.find(&close)?;
        return Some(reader::xml_unescape(&body[..end]));
    }
    None
}

/// The core properties in `core_xml`, by API name.
pub(crate) fn parse_core_properties(core_xml: &str) -> BTreeMap<String, String> {
    CORE_PROPERTIES
        .iter()
        .filter_map(|(api, _, local)| element_text(core_xml, local).map(|t| (api.to_string(), t)))
        .collect()
}

/// A `docProps/core.xml` holding `props` (by API name).
pub(crate) fn core_properties_xml(props: &BTreeMap<String, String>) -> String {
    let mut out = String::from(concat!(
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n",
        "<cp:coreProperties xmlns:cp=\"http://schemas.openxmlformats.org/package/2006/metadata/core-properties\" ",
        "xmlns:dc=\"http://purl.org/dc/elements/1.1/\" xmlns:dcterms=\"http://purl.org/dc/terms/\" ",
        "xmlns:dcmitype=\"http://purl.org/dc/dcmitype/\" xmlns:xsi=\"http://www.w3.org/2001/XMLSchema-instance\">",
    ));
    for (api, element, _) in CORE_PROPERTIES {
        let Some(text) = props.get(*api) else {
            continue;
        };
        let typed = if element.starts_with("dcterms:") {
            " xsi:type=\"dcterms:W3CDTF\""
        } else {
            ""
        };
        out.push_str(&format!(
            "<{element}{typed}>{}</{element}>",
            crate::xml_escape(text)
        ));
    }
    out.push_str("</cp:coreProperties>");
    out
}

impl Vm {
    /// Sets (`Some`) or removes (`None`) the core property `name` (an API
    /// name from `CORE_PROPERTIES`). Dates take W3CDTF text
    /// (`2024-03-15T09:30:00Z`).
    pub fn set_document_property(&mut self, name: &str, value: Option<&str>) -> Result<(), String> {
        if !CORE_PROPERTIES.iter().any(|(api, ..)| *api == name) {
            let known: Vec<&str> = CORE_PROPERTIES.iter().map(|(api, ..)| *api).collect();
            return Err(format!(
                "unknown document property '{name}'; use one of {}",
                known.join(", ")
            ));
        }
        if let Some(text) = value
            && DATE_PROPERTIES.contains(&name)
            && !is_w3cdtf(text)
        {
            return Err(format!(
                "{name} must be a date such as '2024-03-15T09:30:00Z', got {text:?}"
            ));
        }
        self.0
            .xl
            .document_property_edits
            .insert(name.to_string(), value.map(str::to_string));
        Ok(())
    }

    /// The core properties the saved file will have: the loaded file's,
    /// with this session's edits applied.
    pub fn document_properties(&self) -> Result<BTreeMap<String, String>, String> {
        let mut props = match self.0.xl.loaded_workbook_path.as_deref() {
            Some(path) => match reader::read_raw_zip_entry_if_present(path, "docProps/core.xml")? {
                Some(bytes) => parse_core_properties(&String::from_utf8_lossy(&bytes)),
                None => BTreeMap::new(),
            },
            None => BTreeMap::new(),
        };
        apply_edits(&mut props, &self.0.xl.document_property_edits);
        Ok(props)
    }
}

pub(crate) fn apply_edits(
    props: &mut BTreeMap<String, String>,
    edits: &BTreeMap<String, Option<String>>,
) {
    for (name, value) in edits {
        match value {
            Some(text) => {
                props.insert(name.clone(), text.clone());
            }
            None => {
                props.remove(name);
            }
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn dates_must_be_w3cdtf() {
        for ok in [
            "2024-03-15",
            "2024-03-15T09:30",
            "2024-03-15T09:30:00Z",
            "2024-03-15T09:30:00.123+09:00",
        ] {
            assert!(is_w3cdtf(ok), "{ok}");
        }
        for bad in [
            "2024/03/15",
            "15-03-2024",
            "2024-03-15 09:30",
            "2024-03-15T09:30:00X",
            "",
        ] {
            assert!(!is_w3cdtf(bad), "{bad}");
        }
    }

    #[test]
    fn core_xml_round_trips_and_reads_other_prefixes() {
        let mut props = BTreeMap::new();
        props.insert("title".to_string(), "Q1 <report> & more".to_string());
        props.insert("creator".to_string(), "経理部".to_string());
        props.insert("created".to_string(), "2024-03-15T09:30:00Z".to_string());
        let xml = core_properties_xml(&props);
        assert!(xml.contains(
            "<dcterms:created xsi:type=\"dcterms:W3CDTF\">2024-03-15T09:30:00Z</dcterms:created>"
        ));
        assert_eq!(parse_core_properties(&xml), props);
        let other = "<a:coreProperties xmlns:a=\"x\" xmlns:d=\"y\"><d:title>T</d:title><a:keywords/></a:coreProperties>";
        let parsed = parse_core_properties(other);
        assert_eq!(parsed.get("title").map(String::as_str), Some("T"));
        assert_eq!(parsed.get("keywords").map(String::as_str), Some(""));
    }

    #[test]
    fn edits_validate_names_and_dates() {
        let mut vm = Vm::new();
        vm.set_document_property("title", Some("Budget")).unwrap();
        vm.set_document_property("created", Some("2024-01-02T03:04:05Z"))
            .unwrap();
        assert!(vm.set_document_property("author", Some("x")).is_err());
        assert!(
            vm.set_document_property("modified", Some("yesterday"))
                .is_err()
        );
        let props = vm.document_properties().unwrap();
        assert_eq!(props["title"], "Budget");
        vm.set_document_property("title", None).unwrap();
        assert!(!vm.document_properties().unwrap().contains_key("title"));
    }
}
