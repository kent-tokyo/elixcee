//! `elixcee validate`: structural checks on an `.xlsx`/`.xlsm` package that find
//! the usual causes of Excel's "We found a problem with some content ... Do you
//! want us to try to recover as much as we can?" prompt, without Excel.
//!
//! The checks cover the package (content types, relationships, well-formed
//! XML), the workbook (sheet names and ids, defined names), each worksheet
//! (element order, row and cell order, shared-string and style indexes,
//! overlapping merges, dangling `r:id`s) and tables (ids, names, overlaps).
//! A clean result does not prove Excel will open a file without a prompt; it
//! rules out the failures listed here.

use std::borrow::Cow;
use std::collections::{HashMap, HashSet};
use std::io::{Read, Seek};

/// How bad a finding is. Errors are the kind Excel repairs or refuses;
/// warnings are suspicious but tolerated by Excel.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Severity {
    Error,
    Warning,
}

impl Severity {
    pub fn as_str(self) -> &'static str {
        match self {
            Severity::Error => "error",
            Severity::Warning => "warning",
        }
    }
}

/// One problem found in the package.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Finding {
    pub severity: Severity,
    /// The package part the problem is in, e.g. `xl/worksheets/sheet1.xml`.
    pub part: String,
    /// A stable kebab-case identifier for the kind of problem.
    pub code: &'static str,
    pub message: String,
}

/// At most this many findings of one code in one part are reported; the rest
/// are summarised in one extra finding.
const MAX_PER_CODE_AND_PART: usize = 20;
/// Parts larger than this (uncompressed) are not read.
const MAX_PART_BYTES: u64 = 512 * 1024 * 1024;
pub(crate) const MAX_ROWS: u32 = 1_048_576;
pub(crate) const MAX_COLS: u32 = 16_384;
const REL_NS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
/// The relationships namespace in Strict OOXML.
const STRICT_REL_NS: &str = "http://purl.oclc.org/ooxml/officeDocument/relationships";
const REL_TYPE_PREFIXES: [&str; 2] = [
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/",
    "http://purl.oclc.org/ooxml/officeDocument/relationships/",
];

/// Validates the package at `path`. `Err` only when the file cannot be read
/// as a ZIP archive at all.
pub fn validate_path(path: &str) -> Result<Vec<Finding>, String> {
    let file = std::fs::File::open(path).map_err(|e| format!("{path}: {e}"))?;
    validate_reader(std::io::BufReader::new(file))
}

/// Validates a package held in memory.
pub fn validate_bytes(bytes: &[u8]) -> Result<Vec<Finding>, String> {
    validate_reader(std::io::Cursor::new(bytes))
}

fn validate_reader<R: Read + Seek>(reader: R) -> Result<Vec<Finding>, String> {
    let mut archive =
        zip::ZipArchive::new(reader).map_err(|e| format!("not a ZIP archive: {e}"))?;
    let mut out = Findings::default();
    let mut parts: Vec<String> = Vec::new();
    let mut texts: HashMap<String, String> = HashMap::new();
    let mut seen_lower: HashSet<String> = HashSet::new();
    for index in 0..archive.len() {
        let mut entry = match archive.by_index(index) {
            Ok(entry) => entry,
            Err(e) => {
                out.push(
                    Severity::Error,
                    "",
                    "zip-entry-unreadable",
                    format!("entry {index}: {e}"),
                );
                continue;
            }
        };
        if entry.is_dir() {
            continue;
        }
        let name = match entry.name() {
            Ok(name) => name.into_owned(),
            Err(e) => {
                out.push(
                    Severity::Error,
                    "",
                    "zip-entry-unreadable",
                    format!("entry {index}: {e}"),
                );
                continue;
            }
        };
        if !seen_lower.insert(name.to_ascii_lowercase()) {
            out.push(
                Severity::Error,
                &name,
                "zip-duplicate-part",
                "the package has two parts with this name (names are case-insensitive)".into(),
            );
            continue;
        }
        parts.push(name.clone());
        if !is_xml_part(&name) {
            continue;
        }
        if entry.size() > MAX_PART_BYTES {
            out.push(
                Severity::Warning,
                &name,
                "part-too-large-to-check",
                format!("{} bytes uncompressed; not checked", entry.size()),
            );
            continue;
        }
        let mut bytes = Vec::with_capacity(entry.size() as usize);
        if let Err(e) = (&mut entry).take(MAX_PART_BYTES).read_to_end(&mut bytes) {
            out.push(
                Severity::Error,
                &name,
                "zip-entry-unreadable",
                e.to_string(),
            );
            continue;
        }
        match decode_xml_bytes(&bytes) {
            Ok(text) => {
                texts.insert(name, text);
            }
            Err(message) => out.push(Severity::Error, &name, "xml-encoding", message),
        }
    }

    let mut docs: HashMap<String, Doc> = HashMap::new();
    for (name, text) in &texts {
        match parse(text) {
            Ok(doc) => {
                docs.insert(name.clone(), doc);
            }
            Err(message) => out.push(Severity::Error, name, "xml-malformed", message),
        }
    }

    let part_set: HashSet<String> = parts.iter().map(|p| p.to_ascii_lowercase()).collect();
    let package = Package {
        parts: &parts,
        part_set: &part_set,
        docs: &docs,
    };
    check_content_types(&package, &mut out);
    let rels = check_relationships(&package, &mut out);
    check_workbook(&package, &rels, &mut out);
    Ok(out.finish())
}

pub(crate) fn is_xml_part(name: &str) -> bool {
    let lower = name.to_ascii_lowercase();
    lower.ends_with(".xml") || lower.ends_with(".rels")
}

pub(crate) fn decode_xml_bytes(bytes: &[u8]) -> Result<String, String> {
    let body = bytes.strip_prefix(&[0xEF, 0xBB, 0xBF]).unwrap_or(bytes);
    if body.starts_with(&[0xFF, 0xFE]) || body.starts_with(&[0xFE, 0xFF]) {
        let little = body[0] == 0xFF;
        let units: Vec<u16> = body[2..]
            .as_chunks::<2>()
            .0
            .iter()
            .map(|c| {
                if little {
                    u16::from_le_bytes(*c)
                } else {
                    u16::from_be_bytes(*c)
                }
            })
            .collect();
        return String::from_utf16(&units).map_err(|_| "invalid UTF-16".to_string());
    }
    String::from_utf8(body.to_vec())
        .map_err(|e| format!("not valid UTF-8 at byte {}", e.utf8_error().valid_up_to()))
}

#[derive(Default)]
struct Findings {
    list: Vec<Finding>,
    counts: HashMap<(String, &'static str), usize>,
}

impl Findings {
    fn push(&mut self, severity: Severity, part: &str, code: &'static str, message: String) {
        let count = self.counts.entry((part.to_string(), code)).or_default();
        *count += 1;
        if *count <= MAX_PER_CODE_AND_PART {
            self.list.push(Finding {
                severity,
                part: part.to_string(),
                code,
                message,
            });
        }
    }

    fn finish(mut self) -> Vec<Finding> {
        let mut extra: Vec<Finding> = Vec::new();
        for ((part, code), count) in &self.counts {
            if *count > MAX_PER_CODE_AND_PART {
                let severity = self
                    .list
                    .iter()
                    .find(|f| f.part == *part && f.code == *code)
                    .map(|f| f.severity)
                    .unwrap_or(Severity::Warning);
                extra.push(Finding {
                    severity,
                    part: part.clone(),
                    code,
                    message: format!("{} more like this not shown", count - MAX_PER_CODE_AND_PART),
                });
            }
        }
        self.list.extend(extra);
        let order = |s: Severity| if s == Severity::Error { 0 } else { 1 };
        self.list
            .sort_by(|a, b| (order(a.severity), &a.part).cmp(&(order(b.severity), &b.part)));
        self.list
    }
}

struct Package<'a> {
    parts: &'a [String],
    part_set: &'a HashSet<String>,
    docs: &'a HashMap<String, Doc<'a>>,
}

impl Package<'_> {
    fn has(&self, part: &str) -> bool {
        self.part_set.contains(&part.to_ascii_lowercase())
    }

    fn doc(&self, part: &str) -> Option<&'_ Doc<'_>> {
        self.docs.get(part).or_else(|| {
            self.docs
                .iter()
                .find(|(name, _)| name.eq_ignore_ascii_case(part))
                .map(|(_, doc)| doc)
        })
    }
}

// ── a small XML parser: well-formedness plus an element tree ─────────────────

#[derive(Debug)]
struct Element<'a> {
    name: &'a str,
    attrs: Vec<(&'a str, Cow<'a, str>)>,
    first_child: u32,
    last_child: u32,
    next_sibling: u32,
    /// Concatenated character data directly inside this element.
    text: Cow<'a, str>,
}

/// No child or sibling. The root is element 0, which is neither.
const NONE: u32 = 0;

impl<'a> Element<'a> {
    fn local(&self) -> &'a str {
        local_name(self.name)
    }

    fn attr(&self, name: &str) -> Option<&str> {
        self.attrs
            .iter()
            .find(|(n, _)| *n == name)
            .map(|(_, v)| v.as_ref())
    }
}

#[derive(Debug)]
struct Doc<'a> {
    nodes: Vec<Element<'a>>,
}

impl<'a> Doc<'a> {
    fn root(&self) -> &Element<'a> {
        &self.nodes[0]
    }

    fn children<'s>(&'s self, el: &Element<'a>) -> impl Iterator<Item = &'s Element<'a>> + 's {
        let mut next = el.first_child;
        std::iter::from_fn(move || {
            (next != NONE).then(|| {
                let child = &self.nodes[next as usize];
                next = child.next_sibling;
                child
            })
        })
    }

    fn child<'s>(&'s self, el: &Element<'a>, local: &'s str) -> Option<&'s Element<'a>> {
        self.children(el).find(|c| c.local() == local)
    }

    fn all(&self) -> impl Iterator<Item = &Element<'a>> {
        self.nodes.iter()
    }

    /// Prefixes bound to the relationships namespace anywhere in the document.
    fn rel_prefixes(&self) -> HashSet<String> {
        let mut out = HashSet::new();
        for el in &self.nodes {
            for (name, value) in &el.attrs {
                if (value == REL_NS || value == STRICT_REL_NS)
                    && let Some(prefix) = name.strip_prefix("xmlns:")
                {
                    out.insert(prefix.to_string());
                }
            }
        }
        out
    }
}

pub(crate) fn local_name(name: &str) -> &str {
    name.rsplit(':').next().unwrap_or(name)
}

/// Whether `text` is a well-formed XML document by this module's checks.
pub(crate) fn check_well_formed(text: &str) -> Result<(), String> {
    parse(text).map(|_| ())
}

fn parse(text: &str) -> Result<Doc<'_>, String> {
    let bytes = text.as_bytes();
    let mut nodes: Vec<Element> = Vec::new();
    let mut stack: Vec<usize> = Vec::new();
    let mut root_closed = false;
    let mut i = 0;
    let line_of = |pos: usize| text[..pos].bytes().filter(|&b| b == b'\n').count() + 1;
    while i < bytes.len() {
        if bytes[i] != b'<' {
            let end = memchr(b'<', bytes, i).unwrap_or(bytes.len());
            let chunk = &text[i..end];
            match stack.last() {
                Some(&top) => {
                    check_text(chunk).map_err(|m| format!("line {}: {m}", line_of(i)))?;
                    append(&mut nodes[top].text, chunk);
                }
                None => {
                    if !chunk.trim().is_empty() {
                        return Err(format!(
                            "line {}: text outside the root element",
                            line_of(i)
                        ));
                    }
                }
            }
            i = end;
            continue;
        }
        let rest = &text[i..];
        if rest.starts_with("<?") {
            let end = rest
                .find("?>")
                .ok_or_else(|| format!("line {}: unterminated <?", line_of(i)))?;
            i += end + 2;
        } else if let Some(comment) = rest.strip_prefix("<!--") {
            let end = comment
                .find("-->")
                .ok_or_else(|| format!("line {}: unterminated comment", line_of(i)))?;
            i += 4 + end + 3;
        } else if rest.starts_with("<![CDATA[") {
            if stack.is_empty() {
                return Err(format!(
                    "line {}: CDATA outside the root element",
                    line_of(i)
                ));
            }
            let end = rest
                .find("]]>")
                .ok_or_else(|| format!("line {}: unterminated CDATA", line_of(i)))?;
            let top = *stack.last().unwrap();
            append(&mut nodes[top].text, &rest[9..end]);
            i += end + 3;
        } else if rest.starts_with("<!") {
            if !nodes.is_empty() {
                return Err(format!(
                    "line {}: <! declaration inside the document",
                    line_of(i)
                ));
            }
            let end = rest
                .find('>')
                .ok_or_else(|| format!("line {}: unterminated <!", line_of(i)))?;
            i += end + 1;
        } else if let Some(stripped) = rest.strip_prefix("</") {
            let end = stripped
                .find('>')
                .ok_or_else(|| format!("line {}: unterminated end tag", line_of(i)))?;
            let name = stripped[..end].trim_end();
            let open = stack
                .pop()
                .ok_or_else(|| format!("line {}: </{name}> with no open element", line_of(i)))?;
            if nodes[open].name != name {
                return Err(format!(
                    "line {}: </{name}> closes <{}>",
                    line_of(i),
                    nodes[open].name
                ));
            }
            if stack.is_empty() {
                root_closed = true;
            }
            i += 2 + end + 1;
        } else {
            if root_closed || (stack.is_empty() && !nodes.is_empty()) {
                return Err(format!("line {}: more than one root element", line_of(i)));
            }
            let (name, attrs, self_closing, len) =
                parse_start_tag(rest).map_err(|m| format!("line {}: {m}", line_of(i)))?;
            let index = nodes.len();
            nodes.push(Element {
                name,
                attrs,
                first_child: NONE,
                last_child: NONE,
                next_sibling: NONE,
                text: Cow::Borrowed(""),
            });
            if let Some(&parent) = stack.last() {
                let index = index as u32;
                match std::mem::replace(&mut nodes[parent].last_child, index) {
                    NONE => nodes[parent].first_child = index,
                    previous => nodes[previous as usize].next_sibling = index,
                }
            }
            if self_closing {
                if stack.is_empty() {
                    root_closed = true;
                }
            } else {
                stack.push(index);
            }
            i += len;
        }
    }
    if let Some(&open) = stack.last() {
        return Err(format!("<{}> is never closed", nodes[open].name));
    }
    if nodes.is_empty() {
        return Err("no root element".into());
    }
    Ok(Doc { nodes })
}

fn memchr(needle: u8, haystack: &[u8], from: usize) -> Option<usize> {
    haystack[from..]
        .iter()
        .position(|&b| b == needle)
        .map(|p| p + from)
}

pub(crate) fn is_name_char(c: char) -> bool {
    c.is_alphanumeric() || matches!(c, '_' | '-' | '.' | ':') || (c as u32) >= 0xB7
}

fn append<'a>(text: &mut Cow<'a, str>, more: &'a str) {
    if text.is_empty() {
        *text = Cow::Borrowed(more);
    } else {
        text.to_mut().push_str(more);
    }
}

/// A start tag: name, attributes, whether it is self-closing, and its length.
type StartTag<'a> = (&'a str, Vec<(&'a str, Cow<'a, str>)>, bool, usize);

fn parse_start_tag(s: &str) -> Result<StartTag<'_>, String> {
    let bytes = s.as_bytes();
    let mut i = 1;
    let name_start = i;
    while i < s.len() && is_name_char(s[i..].chars().next().unwrap()) {
        i += s[i..].chars().next().unwrap().len_utf8();
    }
    if i == name_start {
        return Err("'<' not followed by an element name".into());
    }
    let name = &s[name_start..i];
    let mut attrs: Vec<(&str, Cow<'_, str>)> = Vec::new();
    loop {
        let ws_start = i;
        while i < bytes.len() && bytes[i].is_ascii_whitespace() {
            i += 1;
        }
        match bytes.get(i) {
            None => return Err(format!("unterminated start tag <{name}")),
            Some(b'>') => return Ok((name, attrs, false, i + 1)),
            Some(b'/') => {
                if bytes.get(i + 1) == Some(&b'>') {
                    return Ok((name, attrs, true, i + 2));
                }
                return Err(format!("stray '/' in <{name}>"));
            }
            _ => {}
        }
        if i == ws_start {
            return Err(format!("missing space between attributes in <{name}>"));
        }
        let attr_start = i;
        while i < s.len() && is_name_char(s[i..].chars().next().unwrap()) {
            i += s[i..].chars().next().unwrap().len_utf8();
        }
        if i == attr_start {
            return Err(format!("bad attribute in <{name}>"));
        }
        let attr = &s[attr_start..i];
        while i < bytes.len() && bytes[i].is_ascii_whitespace() {
            i += 1;
        }
        if bytes.get(i) != Some(&b'=') {
            return Err(format!("attribute {attr} in <{name}> has no value"));
        }
        i += 1;
        while i < bytes.len() && bytes[i].is_ascii_whitespace() {
            i += 1;
        }
        let quote = match bytes.get(i) {
            Some(&q @ (b'"' | b'\'')) => q,
            _ => return Err(format!("attribute {attr} in <{name}> is not quoted")),
        };
        let value_start = i + 1;
        let value_end = memchr(quote, bytes, value_start)
            .ok_or_else(|| format!("unterminated value of {attr} in <{name}>"))?;
        let raw = &s[value_start..value_end];
        if raw.contains('<') {
            return Err(format!("'<' in the value of {attr} in <{name}>"));
        }
        check_text(raw).map_err(|m| format!("{attr} in <{name}>: {m}"))?;
        if attrs.iter().any(|(n, _)| *n == attr) {
            return Err(format!("duplicate attribute {attr} in <{name}>"));
        }
        attrs.push((attr, unescape(raw)));
        i = value_end + 1;
    }
}

/// Checks entity references and characters that XML 1.0 forbids.
fn check_text(s: &str) -> Result<(), String> {
    // Only a control byte or a U+FFxx lead byte can start a forbidden
    // character, so most text is passed without decoding it.
    let suspicious = s
        .bytes()
        .any(|b| (b < 0x20 && !matches!(b, b'\t' | b'\n' | b'\r')) || b == 0xEF);
    for c in s.chars().take(if suspicious { usize::MAX } else { 0 }) {
        let code = c as u32;
        if code < 0x20 && !matches!(c, '\t' | '\n' | '\r') {
            return Err(format!(
                "control character U+{code:04X} (not allowed in XML 1.0)"
            ));
        }
        if matches!(code, 0xFFFE | 0xFFFF) {
            return Err(format!("character U+{code:04X} is not allowed in XML"));
        }
    }
    let mut rest = s;
    while let Some(amp) = rest.find('&') {
        let after = &rest[amp + 1..];
        let end = after
            .find(';')
            .ok_or("'&' not starting an entity reference")?;
        let entity = &after[..end];
        let ok = matches!(entity, "lt" | "gt" | "amp" | "quot" | "apos")
            || entity
                .strip_prefix("#x")
                .is_some_and(|h| !h.is_empty() && h.chars().all(|c| c.is_ascii_hexdigit()))
            || entity
                .strip_prefix('#')
                .is_some_and(|d| !d.is_empty() && d.chars().all(|c| c.is_ascii_digit()));
        if !ok {
            return Err(format!("unknown entity &{entity};"));
        }
        rest = &after[end + 1..];
    }
    Ok(())
}

fn unescape(s: &str) -> Cow<'_, str> {
    if !s.contains('&') {
        return Cow::Borrowed(s);
    }
    Cow::Owned(crate::reader::xml_unescape(s))
}

// ── package: content types and relationships ─────────────────────────────────

fn check_content_types(package: &Package, out: &mut Findings) {
    const PART: &str = "[Content_Types].xml";
    if !package.has(PART) {
        out.push(
            Severity::Error,
            PART,
            "content-types-missing",
            "the package has no [Content_Types].xml".into(),
        );
        return;
    }
    let Some(doc) = package.doc(PART) else { return };
    let mut defaults: HashMap<String, String> = HashMap::new();
    let mut overrides: HashMap<String, String> = HashMap::new();
    for el in doc.children(doc.root()) {
        match el.local() {
            "Default" => {
                if let Some(ext) = el.attr("Extension") {
                    let ct = el.attr("ContentType").unwrap_or("").to_string();
                    if defaults.insert(ext.to_ascii_lowercase(), ct).is_some() {
                        out.push(
                            Severity::Error,
                            PART,
                            "content-type-duplicate",
                            format!("two Default entries for extension {ext}"),
                        );
                    }
                }
            }
            "Override" => {
                if let Some(name) = el.attr("PartName") {
                    let ct = el.attr("ContentType").unwrap_or("").to_string();
                    let key = name.trim_start_matches('/').to_ascii_lowercase();
                    if overrides.insert(key.clone(), ct).is_some() {
                        out.push(
                            Severity::Error,
                            PART,
                            "content-type-duplicate",
                            format!("two Override entries for {name}"),
                        );
                    }
                    if !name.starts_with('/') {
                        out.push(
                            Severity::Error,
                            PART,
                            "content-type-bad-part-name",
                            format!("PartName {name} must start with '/'"),
                        );
                    } else if !package.has(&key) {
                        out.push(
                            Severity::Error,
                            PART,
                            "content-type-orphan",
                            format!("Override for {name}, which is not in the package"),
                        );
                    }
                }
            }
            _ => {}
        }
    }
    for part in package.parts {
        if part.eq_ignore_ascii_case(PART) {
            continue;
        }
        let lower = part.to_ascii_lowercase();
        if overrides.contains_key(&lower) {
            continue;
        }
        let ext = lower.rsplit_once('.').map(|(_, e)| e).unwrap_or("");
        if !defaults.contains_key(ext) {
            out.push(
                Severity::Error,
                part,
                "content-type-missing",
                "no Override or Default content type covers this part".into(),
            );
        }
    }
    for (part, ct) in &overrides {
        if part.ends_with("workbook.xml")
            && !ct.contains("sheet.main")
            && !ct.contains("template.main")
        {
            continue;
        }
        let expected = expected_content_type(part);
        if let Some(expected) = expected
            && !ct.contains(expected)
            && package.has(part)
        {
            out.push(
                Severity::Error,
                PART,
                "content-type-wrong",
                format!("/{part} is declared as {ct}, expected …{expected}"),
            );
        }
    }
}

pub(crate) fn expected_content_type(part: &str) -> Option<&'static str> {
    let file = part.rsplit('/').next().unwrap_or(part);
    let dir = part.rsplit_once('/').map(|(d, _)| d).unwrap_or("");
    match dir {
        "xl/worksheets" if file.starts_with("sheet") => Some("worksheet+xml"),
        "xl/tables" => Some("table+xml"),
        "xl/drawings" if file.ends_with(".xml") => Some("drawing+xml"),
        "xl/charts" if file.starts_with("chart") => Some("drawingml.chart+xml"),
        _ if part == "xl/styles.xml" => Some("styles+xml"),
        _ if part == "xl/sharedstrings.xml" => Some("sharedStrings+xml"),
        _ => None,
    }
}

/// Relationships keyed by source part: id → (type suffix, resolved target;
/// empty for an external target).
type Rels = HashMap<String, HashMap<String, (String, String)>>;

pub(crate) fn rels_source(rels_part: &str) -> Option<String> {
    let (dir, file) = rels_part.rsplit_once('/').unwrap_or(("", rels_part));
    let source_file = file.strip_suffix(".rels")?;
    let base = dir.strip_suffix("_rels")?.trim_end_matches('/');
    Some(if base.is_empty() {
        source_file.to_string()
    } else {
        format!("{base}/{source_file}")
    })
}

pub(crate) fn rel_type_suffix(ty: &str) -> String {
    for prefix in REL_TYPE_PREFIXES {
        if let Some(rest) = ty.strip_prefix(prefix) {
            return rest.to_string();
        }
    }
    ty.rsplit('/').next().unwrap_or(ty).to_string()
}

fn check_relationships(package: &Package, out: &mut Findings) -> Rels {
    let mut rels: Rels = HashMap::new();
    for part in package.parts {
        if !part.to_ascii_lowercase().ends_with(".rels") {
            continue;
        }
        let Some(source) = rels_source(part) else {
            out.push(
                Severity::Warning,
                part,
                "relationships-misplaced",
                "a .rels part outside a _rels folder".into(),
            );
            continue;
        };
        if !source.is_empty() && !package.has(&source) {
            out.push(
                Severity::Warning,
                part,
                "relationships-orphan",
                format!("relationships for {source}, which is not in the package"),
            );
        }
        let Some(doc) = package.doc(part) else {
            continue;
        };
        let base = source
            .rsplit_once('/')
            .map(|(d, _)| format!("{d}/"))
            .unwrap_or_default();
        let mut ids: HashSet<String> = HashSet::new();
        // Part names are case-insensitive, so relationships are keyed in
        // lower case.
        let entry = rels.entry(source.to_ascii_lowercase()).or_default();
        for el in doc.children(doc.root()) {
            if el.local() != "Relationship" {
                continue;
            }
            let (Some(id), Some(ty), Some(target)) =
                (el.attr("Id"), el.attr("Type"), el.attr("Target"))
            else {
                out.push(
                    Severity::Error,
                    part,
                    "relationship-incomplete",
                    "a Relationship without Id, Type or Target".into(),
                );
                continue;
            };
            if !ids.insert(id.to_string()) {
                out.push(
                    Severity::Error,
                    part,
                    "relationship-duplicate-id",
                    format!("Id {id} is used twice"),
                );
            }
            let suffix = rel_type_suffix(ty);
            // A hyperlink whose target is only a fragment (`#Sheet2!A1`) points
            // inside this workbook; Excel writes shape hyperlinks that way.
            if el.attr("TargetMode") == Some("External")
                || (suffix == "hyperlink" && target.starts_with('#'))
            {
                entry.insert(id.to_string(), (suffix, String::new()));
                continue;
            }
            let path = target.split('#').next().unwrap_or("");
            let resolved = crate::reader::resolve_part_target(&base, &percent_decode(path));
            if !package.has(&resolved) {
                out.push(
                    Severity::Error,
                    part,
                    "relationship-target-missing",
                    format!("{id} ({suffix}) points to {target}, which is not in the package"),
                );
            }
            entry.insert(id.to_string(), (suffix, resolved));
        }
    }
    let root = rels.get("").cloned().unwrap_or_default();
    if !package.has("_rels/.rels") {
        out.push(
            Severity::Error,
            "_rels/.rels",
            "relationships-missing",
            "the package has no _rels/.rels".into(),
        );
    } else if !root.values().any(|(ty, _)| ty == "officeDocument") {
        out.push(
            Severity::Error,
            "_rels/.rels",
            "office-document-missing",
            "no officeDocument relationship, so no workbook part".into(),
        );
    }
    rels
}

pub(crate) fn percent_decode(s: &str) -> String {
    if !s.contains('%') {
        return s.to_string();
    }
    let bytes = s.as_bytes();
    let mut out = Vec::with_capacity(bytes.len());
    let mut i = 0;
    while i < bytes.len() {
        if bytes[i] == b'%'
            && i + 2 < bytes.len()
            && let Some(hex) = s.get(i + 1..i + 3)
            && let Ok(v) = u8::from_str_radix(hex, 16)
        {
            out.push(v);
            i += 3;
        } else {
            out.push(bytes[i]);
            i += 1;
        }
    }
    String::from_utf8_lossy(&out).into_owned()
}

// ── workbook, sheets and tables ──────────────────────────────────────────────

fn check_workbook(package: &Package, rels: &Rels, out: &mut Findings) {
    let Some(workbook_part) = rels
        .get("")
        .and_then(|r| r.values().find(|(ty, _)| ty == "officeDocument"))
        .map(|(_, target)| target.clone())
    else {
        return;
    };
    let Some(doc) = package.doc(&workbook_part) else {
        return;
    };
    let empty = HashMap::new();
    let workbook_rels = rels
        .get(&workbook_part.to_ascii_lowercase())
        .unwrap_or(&empty);
    let rel_prefixes = doc.rel_prefixes();
    let root = doc.root();

    // Shared strings and cell formats, for the per-cell checks.
    let shared_count = workbook_rels
        .values()
        .find(|(ty, _)| ty == "sharedStrings")
        .and_then(|(_, target)| package.doc(target))
        .map(|sst| {
            sst.children(sst.root())
                .filter(|c| c.local() == "si")
                .count()
        });
    let xf_count = workbook_rels
        .values()
        .find(|(ty, _)| ty == "styles")
        .and_then(|(_, target)| package.doc(target))
        .and_then(|styles| {
            styles
                .child(styles.root(), "cellXfs")
                .map(|xfs| styles.children(xfs).filter(|c| c.local() == "xf").count())
        });
    let dxf_count = workbook_rels
        .values()
        .find(|(ty, _)| ty == "styles")
        .and_then(|(_, target)| package.doc(target))
        .map(|styles| {
            styles.child(styles.root(), "dxfs").map_or(0, |dxfs| {
                styles.children(dxfs).filter(|c| c.local() == "dxf").count()
            })
        })
        .unwrap_or(0);

    let mut sheet_names: HashSet<String> = HashSet::new();
    let mut sheet_ids: HashSet<String> = HashSet::new();
    let mut sheets: Vec<(String, String)> = Vec::new();
    let mut visible = 0;
    if let Some(list) = doc.child(root, "sheets") {
        for sheet in doc.children(list).filter(|c| c.local() == "sheet") {
            let name = sheet.attr("name").unwrap_or("");
            if let Some(problem) = sheet_name_problem(name) {
                out.push(
                    Severity::Error,
                    &workbook_part,
                    "sheet-name-invalid",
                    format!("sheet name {name:?}: {problem}"),
                );
            }
            if !sheet_names.insert(name.to_lowercase()) {
                out.push(
                    Severity::Error,
                    &workbook_part,
                    "sheet-name-duplicate",
                    format!("two sheets are named {name:?} (names are case-insensitive)"),
                );
            }
            match sheet.attr("sheetId") {
                Some(id) if id.parse::<u32>().is_ok_and(|v| v > 0) => {
                    if !sheet_ids.insert(id.to_string()) {
                        out.push(
                            Severity::Error,
                            &workbook_part,
                            "sheet-id-duplicate",
                            format!("sheetId {id} is used twice"),
                        );
                    }
                }
                other => out.push(
                    Severity::Error,
                    &workbook_part,
                    "sheet-id-invalid",
                    format!(
                        "sheet {name:?} has sheetId {:?}; it must be a positive integer",
                        other.unwrap_or("")
                    ),
                ),
            }
            if !matches!(sheet.attr("state"), Some("hidden" | "veryHidden")) {
                visible += 1;
            }
            let rid = rel_attr(sheet, &rel_prefixes, "id");
            match rid.and_then(|id| workbook_rels.get(id).map(|rel| (id, rel))) {
                Some((_, (_, target))) => sheets.push((name.to_string(), target.clone())),
                None => out.push(
                    Severity::Error,
                    &workbook_part,
                    "sheet-relationship-missing",
                    format!("sheet {name:?} refers to {:?}, which xl/_rels/workbook.xml.rels does not define", rid.unwrap_or("")),
                ),
            }
        }
    }
    if sheet_names.is_empty() {
        out.push(
            Severity::Error,
            &workbook_part,
            "no-sheets",
            "the workbook has no sheets".into(),
        );
    } else if visible == 0 {
        out.push(
            Severity::Error,
            &workbook_part,
            "no-visible-sheet",
            "every sheet is hidden; Excel needs at least one visible sheet".into(),
        );
    }

    if let Some(names) = doc.child(root, "definedNames") {
        let mut seen: HashSet<(String, String)> = HashSet::new();
        for dn in doc.children(names).filter(|c| c.local() == "definedName") {
            let name = dn.attr("name").unwrap_or("");
            let scope = dn.attr("localSheetId").unwrap_or("").to_string();
            if name.is_empty() {
                out.push(
                    Severity::Error,
                    &workbook_part,
                    "defined-name-invalid",
                    "a defined name with no name".into(),
                );
            }
            if !seen.insert((name.to_lowercase(), scope.clone())) {
                out.push(
                    Severity::Error,
                    &workbook_part,
                    "defined-name-duplicate",
                    format!("{name:?} is defined twice in the same scope"),
                );
            }
            if !scope.is_empty()
                && scope
                    .parse::<usize>()
                    .map_or(true, |s| s >= sheets.len().max(sheet_names.len()))
            {
                out.push(
                    Severity::Error,
                    &workbook_part,
                    "defined-name-scope",
                    format!("{name:?} has localSheetId {scope}, but there is no such sheet"),
                );
            }
        }
    }

    let mut table_ids: HashMap<String, String> = HashMap::new();
    let mut table_names: HashMap<String, String> = HashMap::new();
    for (name, part) in &sheets {
        let Some(sheet_doc) = package.doc(part) else {
            continue;
        };
        if sheet_doc.root().local() != "worksheet" {
            continue; // chartsheets and dialog sheets
        }
        let sheet_rels = rels.get(&part.to_ascii_lowercase()).unwrap_or(&empty);
        check_worksheet(
            name,
            part,
            sheet_doc,
            sheet_rels,
            shared_count,
            xf_count,
            dxf_count,
            out,
        );
        let mut table_rects: Vec<(String, Rect)> = Vec::new();
        // rId order (rId2 before rId10), so the same table is reported every
        // run when two of them clash.
        let mut table_rels: Vec<(&String, &String)> = sheet_rels
            .iter()
            .filter(|(_, (ty, _))| ty == "table")
            .map(|(id, (_, target))| (id, target))
            .collect();
        table_rels.sort_by(|a, b| (a.0.len(), a.0).cmp(&(b.0.len(), b.0)));
        for (_, target) in table_rels {
            let Some(table) = package.doc(target) else {
                continue;
            };
            let el = table.root();
            if let Some(id) = el.attr("id")
                && let Some(other) = table_ids.insert(id.to_string(), target.clone())
            {
                out.push(
                    Severity::Error,
                    target,
                    "table-id-duplicate",
                    format!("table id {id} is also used by {other}"),
                );
            }
            let display = el
                .attr("displayName")
                .or_else(|| el.attr("name"))
                .unwrap_or("");
            if let Some(other) = table_names.insert(display.to_lowercase(), target.clone()) {
                out.push(
                    Severity::Error,
                    target,
                    "table-name-duplicate",
                    format!("table name {display:?} is also used by {other}"),
                );
            }
            if let Some(problem) = table_name_problem(display) {
                out.push(
                    Severity::Error,
                    target,
                    "table-name-invalid",
                    format!("table name {display:?}: {problem}"),
                );
            }
            if sheet_names.contains(&display.to_lowercase()) {
                out.push(
                    Severity::Warning,
                    target,
                    "table-name-clash",
                    format!("table name {display:?} is also a sheet name"),
                );
            }
            match el.attr("ref").and_then(parse_rect) {
                Some(rect) => {
                    for (other, prior) in &table_rects {
                        if rect.overlaps(prior) {
                            out.push(
                                Severity::Error,
                                target,
                                "table-overlap",
                                format!("{display:?} overlaps table {other:?} on sheet {name:?}"),
                            );
                        }
                    }
                    table_rects.push((display.to_string(), rect));
                }
                None => out.push(
                    Severity::Error,
                    target,
                    "table-ref-invalid",
                    format!("{display:?} has ref {:?}", el.attr("ref").unwrap_or("")),
                ),
            }
        }
    }
}

/// Excel's rules for table (and defined) names.
pub(crate) fn table_name_problem(name: &str) -> Option<&'static str> {
    let mut chars = name.chars();
    let Some(first) = chars.next() else {
        return Some("empty");
    };
    if name.chars().count() > 255 {
        return Some("longer than 255 characters");
    }
    if !(first.is_alphabetic() || first == '_' || first == '\\') {
        return Some("must start with a letter, '_' or '\\'");
    }
    if !name
        .chars()
        .all(|c| c.is_alphanumeric() || matches!(c, '_' | '.' | '\\'))
    {
        return Some("may only contain letters, digits, '_', '.' and '\\'");
    }
    if matches!(name.to_ascii_uppercase().as_str(), "C" | "R") {
        return Some("\"C\" and \"R\" are reserved");
    }
    if parse_cell(name).is_some_and(|(row, col)| (1..=MAX_ROWS).contains(&row) && col <= MAX_COLS) {
        return Some("looks like a cell reference");
    }
    let upper = name.to_ascii_uppercase();
    if let Some(rest) = upper.strip_prefix('R') {
        let digits: String = rest.chars().take_while(|c| c.is_ascii_digit()).collect();
        let after = &rest[digits.len()..];
        if after.is_empty() && !digits.is_empty()
            || after
                .strip_prefix('C')
                .is_some_and(|c| c.chars().all(|d| d.is_ascii_digit()))
        {
            return Some("looks like an R1C1 reference");
        }
    }
    if let Some(rest) = upper.strip_prefix('C')
        && !rest.is_empty()
        && rest.chars().all(|d| d.is_ascii_digit())
    {
        return Some("looks like an R1C1 reference");
    }
    None
}

pub(crate) fn sheet_name_problem(name: &str) -> Option<&'static str> {
    if name.is_empty() {
        return Some("empty");
    }
    if name.chars().count() > 31 {
        return Some("longer than 31 characters");
    }
    if name.contains(['[', ']', ':', '*', '?', '/', '\\']) {
        return Some("contains one of [ ] : * ? / \\");
    }
    if name.starts_with('\'') || name.ends_with('\'') {
        return Some("starts or ends with an apostrophe");
    }
    if name.eq_ignore_ascii_case("history") {
        return Some("\"History\" is reserved by Excel");
    }
    None
}

/// The value of a relationship-namespace attribute (`r:id`, `r:embed`, ...).
fn rel_attr<'a>(el: &'a Element, prefixes: &HashSet<String>, local: &str) -> Option<&'a str> {
    el.attrs
        .iter()
        .find(|(name, _)| {
            name.split_once(':')
                .is_some_and(|(prefix, l)| l == local && prefixes.contains(prefix))
        })
        .map(|(_, v)| v.as_ref())
}

#[derive(Clone, Copy)]
pub(crate) struct Rect {
    pub(crate) r1: u32,
    pub(crate) c1: u32,
    pub(crate) r2: u32,
    pub(crate) c2: u32,
}

impl Rect {
    pub(crate) fn overlaps(&self, other: &Rect) -> bool {
        self.r1 <= other.r2 && other.r1 <= self.r2 && self.c1 <= other.c2 && other.c1 <= self.c2
    }
}

pub(crate) fn parse_cell(s: &str) -> Option<(u32, u32)> {
    let s = s.trim().trim_start_matches('$');
    let split = s.find(|c: char| !c.is_ascii_alphabetic())?;
    let (letters, digits) = s.split_at(split);
    let digits = digits.trim_start_matches('$');
    if letters.is_empty()
        || letters.len() > 3
        || digits.is_empty()
        || !digits.bytes().all(|b| b.is_ascii_digit())
    {
        return None;
    }
    let col = letters.bytes().fold(0u32, |acc, b| {
        acc * 26 + (b.to_ascii_uppercase() - b'A' + 1) as u32
    });
    let row: u32 = digits.parse().ok()?;
    Some((row, col))
}

pub(crate) fn parse_rect(s: &str) -> Option<Rect> {
    let (a, b) = s.split_once(':').unwrap_or((s, s));
    let (r1, c1) = parse_cell(a)?;
    let (r2, c2) = parse_cell(b)?;
    Some(Rect {
        r1: r1.min(r2),
        c1: c1.min(c2),
        r2: r1.max(r2),
        c2: c1.max(c2),
    })
}

/// `CT_Worksheet`'s child order (ECMA-376 Part 1, 18.3.1.99). Excel repairs a
/// worksheet whose children are out of this order.
pub(crate) const WORKSHEET_ORDER: [&str; 39] = [
    "sheetPr",
    "dimension",
    "sheetViews",
    "sheetFormatPr",
    "cols",
    "sheetData",
    "sheetCalcPr",
    "sheetProtection",
    "protectedRanges",
    "scenarios",
    "autoFilter",
    "sortState",
    "dataConsolidate",
    "customSheetViews",
    "mergeCells",
    "phoneticPr",
    "conditionalFormatting",
    "dataValidations",
    "hyperlinks",
    "printOptions",
    "pageMargins",
    "pageSetup",
    "headerFooter",
    "rowBreaks",
    "colBreaks",
    "customProperties",
    "cellWatches",
    "ignoredErrors",
    "smartTags",
    "drawing",
    "legacyDrawing",
    "legacyDrawingHF",
    "drawingHF",
    "picture",
    "oleObjects",
    "controls",
    "webPublishItems",
    "tableParts",
    "extLst",
];

#[allow(clippy::too_many_arguments)]
fn check_worksheet(
    sheet: &str,
    part: &str,
    doc: &Doc,
    sheet_rels: &HashMap<String, (String, String)>,
    shared_count: Option<usize>,
    xf_count: Option<usize>,
    dxf_count: usize,
    out: &mut Findings,
) {
    let root = doc.root();
    let rel_prefixes = doc.rel_prefixes();

    // Element order and singletons.
    let mut last: Option<(usize, &str)> = None;
    let mut seen: HashSet<&str> = HashSet::new();
    for child in doc.children(root) {
        let local = child.local();
        let Some(position) = WORKSHEET_ORDER.iter().position(|n| *n == local) else {
            continue;
        };
        if local != "conditionalFormatting" && !seen.insert(WORKSHEET_ORDER[position]) {
            out.push(
                Severity::Error,
                part,
                "worksheet-element-repeated",
                format!("<{local}> appears more than once"),
            );
        }
        if let Some((prior, prior_name)) = last
            && position < prior
        {
            out.push(
                Severity::Error,
                part,
                "worksheet-element-order",
                format!("<{local}> comes after <{prior_name}>; the schema puts it before"),
            );
        }
        last = Some((position, WORKSHEET_ORDER[position]));
    }
    if doc.child(root, "sheetData").is_none() {
        out.push(
            Severity::Error,
            part,
            "sheet-data-missing",
            format!("sheet {sheet:?} has no <sheetData>"),
        );
    }

    // Rows and cells.
    if let Some(data) = doc.child(root, "sheetData") {
        let mut last_row = 0u32;
        for row in doc.children(data).filter(|c| c.local() == "row") {
            let row_number = match row.attr("r") {
                Some(r) => match r.parse::<u32>() {
                    Ok(n) if (1..=MAX_ROWS).contains(&n) => n,
                    _ => {
                        out.push(
                            Severity::Error,
                            part,
                            "row-invalid",
                            format!("row r={r:?} is not 1..{MAX_ROWS}"),
                        );
                        continue;
                    }
                },
                None => last_row + 1,
            };
            if row_number <= last_row {
                out.push(
                    Severity::Error,
                    part,
                    "row-order",
                    format!("row {row_number} comes after row {last_row}; rows must be in ascending order"),
                );
            }
            last_row = row_number;
            if let Some(s) = row.attr("s")
                && row
                    .attr("customFormat")
                    .is_some_and(|v| v == "1" || v == "true")
            {
                check_style_index(part, &format!("row {row_number}"), s, xf_count, out);
            }
            let mut last_col = 0u32;
            for cell in doc.children(row).filter(|c| c.local() == "c") {
                let col = match cell.attr("r") {
                    Some(r) => match parse_cell(r) {
                        Some((cr, cc)) if cr == row_number && cc <= MAX_COLS => cc,
                        Some((cr, cc)) if cc <= MAX_COLS => {
                            out.push(
                                Severity::Error,
                                part,
                                "cell-row-mismatch",
                                format!("cell {r} is inside row {row_number} (row {cr})"),
                            );
                            cc
                        }
                        _ => {
                            out.push(
                                Severity::Error,
                                part,
                                "cell-ref-invalid",
                                format!("cell reference {r:?} in row {row_number}"),
                            );
                            continue;
                        }
                    },
                    None => last_col + 1,
                };
                let label = cell
                    .attr("r")
                    .map(str::to_string)
                    .unwrap_or_else(|| format!("row {row_number} col {col}"));
                if col <= last_col {
                    out.push(
                        Severity::Error,
                        part,
                        "cell-order",
                        format!(
                            "{label} comes after a cell to its right; cells must be in column order"
                        ),
                    );
                }
                last_col = col;
                if let Some(s) = cell.attr("s") {
                    check_style_index(part, &label, s, xf_count, out);
                }
                let value = doc.child(cell, "v").map(|v| v.text.trim());
                match cell.attr("t").unwrap_or("n") {
                    "s" => {
                        if let Some(v) = value {
                            match v.parse::<usize>() {
                                Ok(index) => {
                                    if let Some(count) = shared_count
                                        && index >= count
                                    {
                                        out.push(Severity::Error, part, "shared-string-index", format!("{label} uses shared string {index}, but there are only {count}"));
                                    } else if shared_count.is_none() {
                                        out.push(Severity::Error, part, "shared-strings-missing", format!("{label} is a shared string, but the workbook has no shared-strings part"));
                                    }
                                }
                                Err(_) => out.push(
                                    Severity::Error,
                                    part,
                                    "cell-value-invalid",
                                    format!("{label} has t=\"s\" and value {v:?}"),
                                ),
                            }
                        }
                    }
                    "n" => {
                        if let Some(v) = value
                            && !v.is_empty()
                            && v.parse::<f64>().map_or(true, |f| !f.is_finite())
                        {
                            out.push(
                                Severity::Error,
                                part,
                                "cell-value-invalid",
                                format!("{label} is a number with value {v:?}"),
                            );
                        }
                    }
                    "b" => {
                        if let Some(v) = value
                            && !matches!(v, "0" | "1")
                        {
                            out.push(
                                Severity::Error,
                                part,
                                "cell-value-invalid",
                                format!("{label} is a boolean with value {v:?}"),
                            );
                        }
                    }
                    "e" | "str" | "inlineStr" | "d" => {}
                    other => out.push(
                        Severity::Error,
                        part,
                        "cell-type-invalid",
                        format!("{label} has unknown type t={other:?}"),
                    ),
                }
            }
        }
    }

    // Conditional-format rules point into styles.xml's <dxfs>.
    for cf in doc
        .children(root)
        .filter(|c| c.local() == "conditionalFormatting")
    {
        for rule in doc.children(cf).filter(|c| c.local() == "cfRule") {
            if let Some(id) = rule.attr("dxfId")
                && id.parse::<usize>().map_or(true, |i| i >= dxf_count)
            {
                out.push(
                    Severity::Error,
                    part,
                    "dxf-index",
                    format!(
                        "a conditional format uses differential format {id}, but styles.xml has only {dxf_count}"
                    ),
                );
            }
        }
    }

    // Merged cells.
    if let Some(merges) = doc.child(root, "mergeCells") {
        let mut rects: Vec<(String, Rect)> = Vec::new();
        for merge in doc.children(merges).filter(|c| c.local() == "mergeCell") {
            let reference = merge.attr("ref").unwrap_or("");
            match parse_rect(reference) {
                Some(rect) => {
                    if let Some((other, _)) = rects.iter().find(|(_, prior)| rect.overlaps(prior)) {
                        out.push(
                            Severity::Error,
                            part,
                            "merge-overlap",
                            format!("merged range {reference} overlaps {other}"),
                        );
                    }
                    rects.push((reference.to_string(), rect));
                }
                None => out.push(
                    Severity::Error,
                    part,
                    "merge-ref-invalid",
                    format!("merged range {reference:?}"),
                ),
            }
        }
    }

    // Relationship ids used by the sheet.
    for el in doc.all() {
        for local in ["id", "embed", "link", "pict"] {
            if let Some(rid) = rel_attr(el, &rel_prefixes, local)
                && !rid.is_empty()
                && !sheet_rels.contains_key(rid)
            {
                out.push(
                    Severity::Error,
                    part,
                    "sheet-relationship-missing",
                    format!(
                        "<{}> refers to {rid}, which the sheet's relationships do not define",
                        el.local()
                    ),
                );
            }
        }
    }
}

fn check_style_index(
    part: &str,
    label: &str,
    s: &str,
    xf_count: Option<usize>,
    out: &mut Findings,
) {
    match (s.parse::<usize>(), xf_count) {
        (Ok(index), Some(count)) if index >= count => out.push(
            Severity::Error,
            part,
            "style-index",
            format!("{label} uses cell format {index}, but styles.xml has only {count}"),
        ),
        (Ok(index), None) if index > 0 => out.push(
            Severity::Error,
            part,
            "style-index",
            format!("{label} uses cell format {index}, but the workbook has no cell formats"),
        ),
        (Err(_), _) => out.push(
            Severity::Error,
            part,
            "style-index",
            format!("{label} has s={s:?}"),
        ),
        _ => {}
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use std::io::Write;

    fn package(parts: &[(&str, &str)]) -> Vec<u8> {
        let mut buffer = std::io::Cursor::new(Vec::new());
        {
            let mut zip = zip::ZipWriter::new(&mut buffer);
            let options = zip::write::SimpleFileOptions::default();
            for (name, body) in parts {
                zip.start_file(*name, options).unwrap();
                zip.write_all(body.as_bytes()).unwrap();
            }
            zip.finish().unwrap();
        }
        buffer.into_inner()
    }

    const CT: &str = r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>"#;
    const ROOT_RELS: &str = r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>"#;
    const WB_RELS: &str = r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#;
    const WB: &str = r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>"#;

    fn with_sheet(sheet: &str) -> Vec<Finding> {
        validate_bytes(&package(&[
            ("[Content_Types].xml", CT),
            ("_rels/.rels", ROOT_RELS),
            ("xl/workbook.xml", WB),
            ("xl/_rels/workbook.xml.rels", WB_RELS),
            ("xl/worksheets/sheet1.xml", sheet),
        ]))
        .unwrap()
    }

    fn codes(findings: &[Finding]) -> Vec<&'static str> {
        findings.iter().map(|f| f.code).collect()
    }

    const NS: &str = r#"xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships""#;

    #[test]
    fn a_minimal_package_is_clean() {
        let findings = with_sheet(&format!(
            r#"<worksheet {NS}><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData></worksheet>"#
        ));
        assert!(findings.is_empty(), "{findings:?}");
    }

    #[test]
    fn finds_sheet_level_problems() {
        let findings = with_sheet(&format!(
            r#"<worksheet {NS}><sheetData><row r="2"><c r="B2"><v>1</v></c><c r="A2"><v>x</v></c></row><row r="1"><c r="A1" t="s"><v>0</v></c></row></sheetData><cols/><mergeCells><mergeCell ref="A1:B2"/><mergeCell ref="B2:C3"/></mergeCells><drawing r:id="rId9"/></worksheet>"#
        ));
        let codes = codes(&findings);
        for expected in [
            "cell-order",
            "cell-value-invalid",
            "row-order",
            "shared-strings-missing",
            "worksheet-element-order",
            "merge-overlap",
            "sheet-relationship-missing",
        ] {
            assert!(
                codes.contains(&expected),
                "{expected} missing from {findings:#?}"
            );
        }
    }

    #[test]
    fn finds_package_problems() {
        let findings = validate_bytes(&package(&[
            ("[Content_Types].xml", &CT.replace("<Default Extension=\"xml\" ContentType=\"application/xml\"/>", "")),
            ("_rels/.rels", ROOT_RELS),
            ("xl/workbook.xml", &WB.replace("name=\"Data\"", "name=\"a/b\"")),
            ("xl/_rels/workbook.xml.rels", &WB_RELS.replace("</Relationships>", r#"<Relationship Id="rId1" Type="x/styles" Target="styles.xml"/></Relationships>"#)),
            ("xl/worksheets/sheet1.xml", "<worksheet><sheetData></worksheet>"),
            ("docProps/core.xml", "<x/>"),
        ]))
        .unwrap();
        let codes = codes(&findings);
        for expected in [
            "content-type-missing",
            "relationship-duplicate-id",
            "relationship-target-missing",
            "sheet-name-invalid",
            "xml-malformed",
        ] {
            assert!(
                codes.contains(&expected),
                "{expected} missing from {findings:#?}"
            );
        }
    }

    #[test]
    fn table_names_follow_excel_rules() {
        for good in ["Table1", "Sales_2024", "_x", "TBL", "\\q", "Données"] {
            assert_eq!(table_name_problem(good), None, "{good}");
        }
        for bad in [
            "T2", "ab12", "R", "c", "R1C1", "R12", "C3", "1st", "my table", "a-b", "",
        ] {
            assert!(table_name_problem(bad).is_some(), "{bad}");
        }
    }

    #[test]
    fn xml_parser_accepts_and_rejects() {
        assert!(parse(r#"<?xml version="1.0"?><!-- c --><a x='1' y="&amp;&#x41;"><![CDATA[<b>]]><b/>t</a>"#).is_ok());
        for bad in [
            "<a><b></a></b>",
            "<a x=1/>",
            "<a>&nbsp;</a>",
            "<a/><b/>",
            "<a x=\"1\" x=\"2\"/>",
            "<a>\u{1}</a>",
            "<a>",
        ] {
            assert!(parse(bad).is_err(), "{bad} should be rejected");
        }
    }

    #[test]
    fn findings_are_capped_per_code() {
        let mut rows = String::new();
        for r in (1..=30).rev() {
            rows.push_str(&format!(r#"<row r="{r}"/>"#));
        }
        let findings = with_sheet(&format!(
            r#"<worksheet {NS}><sheetData>{rows}</sheetData></worksheet>"#
        ));
        let row_order: Vec<_> = findings.iter().filter(|f| f.code == "row-order").collect();
        assert_eq!(row_order.len(), MAX_PER_CODE_AND_PART + 1, "{row_order:#?}");
        assert!(row_order.last().unwrap().message.contains("more like this"));
    }

    const SST_CT: &str = r#"<Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/><Override PartName="/xl/tables/table1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/><Override PartName="/xl/tables/table2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/></Types>"#;

    /// A two-sheet package with shared strings, styles and two tables, which each
    /// test then breaks in its own way through `edit`.
    fn rich_package(edit: impl Fn(&str, String) -> String) -> Vec<Finding> {
        let ct = CT.replace("</Types>", SST_CT);
        let wb_rels = r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="/xl/worksheets/sheet2.xml"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/><Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>"#;
        let wb = r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/><sheet name="More" sheetId="2" r:id="rId2"/></sheets><definedNames><definedName name="X">Data!$A$1</definedName></definedNames></workbook>"#;
        let sheet = format!(
            r#"<worksheet {NS}><sheetData><row r="1" s="0" customFormat="1"><c r="A1" t="s" s="0"><v>0</v></c><c r="B1" t="b"><v>1</v></c><c r="C1" t="str"><v>x</v></c></row></sheetData><tableParts count="2"><tablePart r:id="rId1"/><tablePart r:id="rId2"/></tableParts></worksheet>"#
        );
        let sheet_rels = r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table2.xml"/></Relationships>"#;
        let sst = r#"<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><si><t>a</t></si></sst>"#;
        let styles = r#"<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><cellXfs count="1"><xf/></cellXfs></styleSheet>"#;
        let t1 = r#"<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="T1x" displayName="Sales" ref="A1:B3"/>"#;
        let t2 = r#"<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="2" name="Other" displayName="Costs" ref="D1:E3"/>"#;
        let parts: Vec<(&str, String)> = vec![
            ("[Content_Types].xml", ct),
            ("_rels/.rels", ROOT_RELS.to_string()),
            ("xl/workbook.xml", wb.to_string()),
            ("xl/_rels/workbook.xml.rels", wb_rels.to_string()),
            ("xl/worksheets/sheet1.xml", sheet),
            (
                "xl/worksheets/_rels/sheet1.xml.rels",
                sheet_rels.to_string(),
            ),
            (
                "xl/worksheets/sheet2.xml",
                format!("<worksheet {NS}><sheetData/></worksheet>"),
            ),
            ("xl/sharedStrings.xml", sst.to_string()),
            ("xl/styles.xml", styles.to_string()),
            ("xl/tables/table1.xml", t1.to_string()),
            ("xl/tables/table2.xml", t2.to_string()),
        ];
        let parts: Vec<(&str, String)> = parts
            .into_iter()
            .map(|(name, body)| (name, edit(name, body)))
            .collect();
        let borrowed: Vec<(&str, &str)> = parts.iter().map(|(n, b)| (*n, b.as_str())).collect();
        validate_bytes(&package(&borrowed)).unwrap()
    }

    fn assert_codes(findings: &[Finding], expected: &[&str]) {
        let codes = codes(findings);
        for code in expected {
            assert!(codes.contains(code), "{code} missing from {findings:#?}");
        }
    }

    #[test]
    fn the_rich_package_is_clean() {
        let findings = rich_package(|_, body| body);
        assert!(findings.is_empty(), "{findings:#?}");
    }

    #[test]
    fn finds_cell_style_and_shared_string_problems() {
        let findings = rich_package(|name, body| {
            match name {
            "xl/worksheets/sheet1.xml" => body
                .replace(r#"<v>0</v>"#, "<v>5</v>")
                .replace(r#"t="b"><v>1</v>"#, r#"t="b" s="9"><v>2</v>"#)
                .replace(r#"t="str""#, r#"t="zz" s="q""#)
                .replace(r#"row r="1" s="0""#, r#"row r="1" s="7""#)
                .replace(
                    "</row></sheetData>",
                    r#"<c r="Q9"><v>1</v></c><c r="!!"><v>1</v></c><c t="s"><v>nope</v></c></row><row r="0"/><row r="2000000"/><row><c r="A3"/></row></sheetData><sheetData/><mergeCells><mergeCell ref="bogus"/></mergeCells>"#,
                ),
            _ => body,
        }
        });
        assert_codes(
            &findings,
            &[
                "shared-string-index",
                "cell-value-invalid",
                "cell-type-invalid",
                "style-index",
                "cell-ref-invalid",
                "cell-row-mismatch",
                "row-invalid",
                "worksheet-element-repeated",
                "merge-ref-invalid",
            ],
        );
    }

    #[test]
    fn finds_workbook_level_problems() {
        let findings = rich_package(|name, body| {
            match name {
            "xl/workbook.xml" => body
                .replace(r#"name="More" sheetId="2""#, r#"name="data" sheetId="1" state="hidden""#)
                .replace(r#"name="Data" sheetId="1" r:id="rId1""#, r#"name="Data" sheetId="1" state="hidden" r:id="rId1""#)
                .replace(
                    "</definedNames>",
                    r#"<definedName name="X">Data!$B$1</definedName><definedName name="">1</definedName><definedName name="Y" localSheetId="7">1</definedName><definedName name="Z" localSheetId="q">1</definedName></definedNames>"#,
                ),
            "xl/tables/table2.xml" => body
                .replace(r#"id="2""#, r#"id="1""#)
                .replace(r#"displayName="Costs""#, r#"displayName="sales""#)
                .replace(r#"ref="D1:E3""#, r#"ref="B2:C4""#),
            "xl/tables/table1.xml" => body.replace(r#"displayName="Sales""#, r#"displayName="Data""#),
            _ => body,
        }
        });
        assert_codes(
            &findings,
            &[
                "sheet-name-duplicate",
                "sheet-id-duplicate",
                "no-visible-sheet",
                "defined-name-duplicate",
                "defined-name-invalid",
                "defined-name-scope",
                "table-id-duplicate",
                "table-name-clash",
            ],
        );
    }

    #[test]
    fn finds_table_overlap_and_bad_refs() {
        let findings = rich_package(|name, body| match name {
            "xl/tables/table2.xml" => body
                .replace(r#"displayName="Costs""#, r#"displayName="sales""#)
                .replace(r#"ref="D1:E3""#, r#"ref="B2:C4""#),
            _ => body,
        });
        assert_codes(&findings, &["table-name-duplicate", "table-overlap"]);
        let findings = rich_package(|name, body| match name {
            "xl/workbook.xml" => body.replace(r#"sheetId="2""#, r#"sheetId="x""#),
            "xl/tables/table2.xml" => body
                .replace(r#"displayName="Costs""#, r#"displayName="R1C1""#)
                .replace(r#"ref="D1:E3""#, r#"ref="nope""#),
            _ => body,
        });
        assert_codes(
            &findings,
            &[
                "table-name-invalid",
                "table-ref-invalid",
                "sheet-id-invalid",
            ],
        );
    }

    #[test]
    fn finds_missing_workbook_parts_and_relationship_problems() {
        let findings = validate_bytes(&package(&[
            ("[Content_Types].xml", CT),
            ("_rels/.rels", r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="x/other" Target="nowhere.xml"/><Relationship Type="x/y"/></Relationships>"#),
            ("xl/workbook.xml", r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"/>"#),
            ("stray.rels", ROOT_RELS),
            ("xl/_rels/ghost.xml.rels", WB_RELS),
        ]))
        .unwrap();
        assert_codes(
            &findings,
            &[
                "office-document-missing",
                "relationship-incomplete",
                "relationships-misplaced",
                "relationships-orphan",
                "content-type-orphan",
            ],
        );

        let findings = validate_bytes(&package(&[("xl/workbook.xml", WB)])).unwrap();
        assert_codes(
            &findings,
            &["content-types-missing", "relationships-missing"],
        );
    }

    #[test]
    fn finds_content_type_problems() {
        let ct = CT
            .replace(
                "</Types>",
                r#"<Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="text/plain"/><Override PartName="xl/x.xml" ContentType="a/b"/></Types>"#,
            )
            .replace(
                r#"<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>"#,
                r#"<Override PartName="/xl/worksheets/sheet1.xml" ContentType="text/plain"/>"#,
            );
        let findings = validate_bytes(&package(&[
            ("[Content_Types].xml", &ct),
            ("_rels/.rels", ROOT_RELS),
            ("xl/workbook.xml", WB),
            ("xl/_rels/workbook.xml.rels", WB_RELS),
            (
                "xl/worksheets/sheet1.xml",
                &format!("<worksheet {NS}><sheetData/></worksheet>"),
            ),
        ]))
        .unwrap();
        assert_codes(
            &findings,
            &[
                "content-type-duplicate",
                "content-type-bad-part-name",
                "content-type-wrong",
            ],
        );
    }

    #[test]
    fn duplicate_part_names_and_xml_encodings() {
        let mut utf16 = vec![0xFF, 0xFE];
        for unit in "<a/>".encode_utf16() {
            utf16.extend_from_slice(&unit.to_le_bytes());
        }
        assert_eq!(decode_xml_bytes(&utf16).unwrap(), "<a/>");
        let mut utf16be = vec![0xFE, 0xFF];
        for unit in "<b/>".encode_utf16() {
            utf16be.extend_from_slice(&unit.to_be_bytes());
        }
        assert_eq!(decode_xml_bytes(&utf16be).unwrap(), "<b/>");
        assert!(decode_xml_bytes(&[0xFF, 0xFE, 0x00, 0xD8]).is_err());

        let findings = validate_bytes(&package(&[
            ("[Content_Types].xml", CT),
            ("_rels/.rels", ROOT_RELS),
            ("xl/workbook.xml", WB),
            ("XL/Workbook.xml", WB),
            ("xl/_rels/workbook.xml.rels", WB_RELS),
            (
                "xl/worksheets/sheet1.xml",
                &format!("<worksheet {NS}><sheetData/></worksheet>"),
            ),
        ]))
        .unwrap();
        assert_codes(&findings, &["zip-duplicate-part"]);
    }

    #[test]
    fn xml_parser_reports_specific_errors() {
        for (bad, needle) in [
            ("<a/>text", "text outside"),
            ("<![CDATA[x]]><a/>", "CDATA outside"),
            ("<a><!DOCTYPE x></a>", "declaration inside"),
            ("<!DOCTYPE x", "unterminated <!"),
            ("<!-- only -->", "no root element"),
            ("< a/>", "not followed by an element name"),
            ("<a x=\"1\"", "unterminated start tag"),
            ("<a / >", "stray '/'"),
            ("<a x=\"1\"y=\"2\"/>", "missing space"),
            ("<a =\"1\"/>", "bad attribute"),
            ("<a x />", "has no value"),
            ("<a x=\"<\"/>", "'<' in the value"),
            ("<a>\u{FFFE}</a>", "not allowed in XML"),
        ] {
            let err = parse(bad).expect_err(bad);
            assert!(err.contains(needle), "{bad}: {err}");
        }
        assert!(parse("<a x = \"1\" />").is_ok());
    }

    #[test]
    fn helpers_cover_edge_inputs() {
        assert_eq!(Severity::Error.as_str(), "error");
        assert_eq!(Severity::Warning.as_str(), "warning");
        assert_eq!(percent_decode("a%20b%zz%4"), "a b%zz%4");
        assert_eq!(percent_decode("%表.xml"), "%表.xml");
        assert!(sheet_name_problem("History").is_some());
        assert!(sheet_name_problem("'quoted").is_some());
        assert!(sheet_name_problem(&"x".repeat(32)).is_some());
        assert_eq!(sheet_name_problem("Fine"), None);
        assert!(validate_path("/definitely/not/here.xlsx").is_err());
        assert!(validate_bytes(b"not a zip").is_err());
    }
}
