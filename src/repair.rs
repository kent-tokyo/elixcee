//! `elixcee repair`: rebuilds a damaged `.xlsx`/`.xlsm` package into one that
//! opens cleanly, and reports every change it made.
//!
//! The repair works on the package, not on the loaded workbook model, so it
//! can recover files that do not load at all and it keeps every part it does
//! not need to touch byte for byte. In order:
//!
//! 1. **ZIP**: entries are read through the central directory; when that is
//!    missing or an entry is unreadable, entries are recovered from their
//!    local headers, and a truncated deflate stream keeps what decompresses.
//! 2. **XML**: a part that is not well-formed is re-read leniently (bad
//!    characters dropped, bare `&` escaped, mismatched or unclosed tags closed,
//!    a truncated tail cut) and written back out.
//! 3. **Package**: relationships to missing parts are dropped, a missing
//!    `_rels/.rels`, workbook relationships or workbook part is rebuilt, and
//!    `[Content_Types].xml` is made to cover exactly the parts present.
//! 4. **Workbook**: sheet names, ids and visibility, defined names and the
//!    active tab are made valid.
//! 5. **Worksheets and tables**: whatever `validate` still reports (element
//!    order, row and cell order, bad indexes, overlapping merges, dangling
//!    `r:id`s, duplicate table ids and names, overlapping tables) is fixed,
//!    and the result is validated again, up to a few rounds.
//!
//! Data that cannot be kept is dropped and reported, never invented: a cell
//! whose shared string is missing becomes blank, a table that overlaps another
//! is removed, and so on.

use crate::a1::column_letters;
use std::collections::{BTreeMap, HashMap, HashSet};
use std::io::{Read, Write};

use crate::validate::{self, Finding, Severity};

/// One change the repair made.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct RepairAction {
    /// The package part changed, e.g. `xl/worksheets/sheet1.xml`; empty for the
    /// package as a whole.
    pub part: String,
    /// A stable kebab-case identifier for the kind of change.
    pub code: &'static str,
    pub message: String,
}

/// The repaired package and what happened to it.
#[derive(Debug, Clone)]
pub struct RepairOutcome {
    /// The repaired package.
    pub bytes: Vec<u8>,
    /// What was changed, dropped or rebuilt, in the order it was done.
    pub actions: Vec<RepairAction>,
    /// `validate` findings on the input; `None` when the input could not be
    /// opened as a ZIP archive at all.
    pub before: Option<Vec<Finding>>,
    /// `validate` findings on the repaired package. No errors means every
    /// problem `validate` knows about is gone.
    pub remaining: Vec<Finding>,
}

impl RepairOutcome {
    /// Errors still present after the repair.
    pub fn remaining_errors(&self) -> usize {
        self.remaining
            .iter()
            .filter(|f| f.severity == Severity::Error)
            .count()
    }
}

const MAX_PART_BYTES: u64 = 512 * 1024 * 1024;
const MAX_ACTIONS_PER_KIND: usize = 10;
const MAX_ROUNDS: usize = 5;
/// Elements nested deeper than this are dropped, which keeps the recursive
/// tree walks safe on hostile input. Real parts nest a few dozen levels.
const MAX_DEPTH: usize = 1000;
const CONTENT_TYPES: &str = "[Content_Types].xml";
const REL_NS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const PKG_REL_NS: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
const CT_NS: &str = "http://schemas.openxmlformats.org/package/2006/content-types";
const MAIN_NS: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const REL_TYPE: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";

/// Repairs the package at `input` and writes the result to `output`.
/// `output` must not be `input`; an existing `output` is replaced only with
/// `overwrite`.
pub fn repair_path(input: &str, output: &str, overwrite: bool) -> Result<RepairOutcome, String> {
    if same_file(input, output) {
        return Err("the output must be a different file from the input".into());
    }
    if !overwrite && std::path::Path::new(output).exists() {
        return Err(format!(
            "{output} already exists (pass --force to replace it)"
        ));
    }
    let bytes = std::fs::read(input).map_err(|e| format!("{input}: {e}"))?;
    let outcome = repair_bytes(&bytes)?;
    crate::save::replace_output(output, &outcome.bytes).map_err(|e| format!("{output}: {e}"))?;
    Ok(outcome)
}

fn same_file(a: &str, b: &str) -> bool {
    let canon = |p: &str| -> Option<std::path::PathBuf> {
        let path = std::path::Path::new(p);
        if let Ok(c) = path.canonicalize() {
            return Some(c);
        }
        let parent = path.parent().filter(|p| !p.as_os_str().is_empty());
        let dir = match parent {
            Some(dir) => dir.canonicalize().ok()?,
            None => std::env::current_dir().ok()?,
        };
        Some(dir.join(path.file_name()?))
    };
    match (canon(a), canon(b)) {
        (Some(x), Some(y)) => x == y,
        _ => a == b,
    }
}

/// The default output path for `input`: `book.xlsx` → `book.repaired.xlsx`.
pub fn default_output_path(input: &str) -> String {
    let path = std::path::Path::new(input);
    let stem = path
        .file_stem()
        .map(|s| s.to_string_lossy().into_owned())
        .unwrap_or_else(|| "workbook".into());
    let ext = path
        .extension()
        .map(|e| e.to_string_lossy().into_owned())
        .unwrap_or_else(|| "xlsx".into());
    path.with_file_name(format!("{stem}.repaired.{ext}"))
        .to_string_lossy()
        .into_owned()
}

/// Repairs a package held in memory.
pub fn repair_bytes(input: &[u8]) -> Result<RepairOutcome, String> {
    // The findings on the input are only reported, so they can be worked out
    // while the repair runs. WebAssembly and one-core machines do it first.
    if std::thread::available_parallelism().map_or(1, |n| n.get()) == 1 {
        let before = validate::validate_bytes(input).ok();
        return repair_package(input).map(|outcome| RepairOutcome { before, ..outcome });
    }
    std::thread::scope(|scope| {
        let before = scope.spawn(|| validate::validate_bytes(input).ok());
        let outcome = repair_package(input);
        let before = before
            .join()
            .unwrap_or_else(|panic| std::panic::resume_unwind(panic));
        outcome.map(|outcome| RepairOutcome { before, ..outcome })
    })
}

/// The repair itself; `before` is left empty.
fn repair_package(input: &[u8]) -> Result<RepairOutcome, String> {
    let mut log = Log::default();
    let mut pkg = read_package(input, &mut log)?;
    let mut round = 0;
    loop {
        fix_structure(&mut pkg, &mut log)?;
        let bytes = pkg.write()?;
        let remaining = validate::validate_bytes(&bytes)?;
        round += 1;
        if round >= MAX_ROUNDS || !fix_from_findings(&mut pkg, &remaining, &mut log) {
            return Ok(RepairOutcome {
                bytes,
                actions: log.finish(),
                before: None,
                remaining,
            });
        }
    }
}

// ── the action log ───────────────────────────────────────────────────────────

#[derive(Default)]
struct Log {
    list: Vec<RepairAction>,
    counts: BTreeMap<(String, &'static str), usize>,
}

impl Log {
    fn push(&mut self, part: &str, code: &'static str, message: impl Into<String>) {
        let count = self.counts.entry((part.to_string(), code)).or_default();
        *count += 1;
        if *count <= MAX_ACTIONS_PER_KIND {
            self.list.push(RepairAction {
                part: part.to_string(),
                code,
                message: message.into(),
            });
        }
    }

    fn finish(mut self) -> Vec<RepairAction> {
        for ((part, code), count) in &self.counts {
            if *count > MAX_ACTIONS_PER_KIND {
                self.list.push(RepairAction {
                    part: part.clone(),
                    code,
                    message: format!("{} more like this not shown", count - MAX_ACTIONS_PER_KIND),
                });
            }
        }
        self.list
    }
}

// ── a small mutable XML tree ─────────────────────────────────────────────────

#[derive(Debug, Clone)]
enum Node {
    El(El),
    /// Character data, unescaped.
    Text(String),
    /// A comment, CDATA section or processing instruction, verbatim.
    Raw(String),
}

#[derive(Debug, Clone, Default)]
struct El {
    name: String,
    /// Attribute values, unescaped.
    attrs: Vec<(String, String)>,
    children: Vec<Node>,
}

impl El {
    fn new(name: &str) -> El {
        El {
            name: name.to_string(),
            ..El::default()
        }
    }

    fn with_attrs(name: &str, attrs: &[(&str, &str)]) -> El {
        El {
            name: name.to_string(),
            attrs: attrs
                .iter()
                .map(|(n, v)| (n.to_string(), v.to_string()))
                .collect(),
            children: Vec::new(),
        }
    }

    fn local(&self) -> &str {
        validate::local_name(&self.name)
    }

    fn attr(&self, name: &str) -> Option<&str> {
        self.attrs
            .iter()
            .find(|(n, _)| n == name)
            .map(|(_, v)| v.as_str())
    }

    fn set_attr(&mut self, name: &str, value: &str) {
        match self.attrs.iter_mut().find(|(n, _)| n == name) {
            Some(slot) => slot.1 = value.to_string(),
            None => self.attrs.push((name.to_string(), value.to_string())),
        }
    }

    fn remove_attr(&mut self, name: &str) -> bool {
        let before = self.attrs.len();
        self.attrs.retain(|(n, _)| n != name);
        self.attrs.len() != before
    }

    fn elements(&self) -> impl Iterator<Item = &El> {
        self.children.iter().filter_map(|n| match n {
            Node::El(e) => Some(e),
            _ => None,
        })
    }

    fn elements_mut(&mut self) -> impl Iterator<Item = &mut El> {
        self.children.iter_mut().filter_map(|n| match n {
            Node::El(e) => Some(e),
            _ => None,
        })
    }

    fn child(&self, local: &str) -> Option<&El> {
        self.elements().find(|e| e.local() == local)
    }

    fn child_mut(&mut self, local: &str) -> Option<&mut El> {
        self.elements_mut().find(|e| e.local() == local)
    }

    fn has_element_children(&self) -> bool {
        self.elements().next().is_some()
    }

    /// Concatenated character data directly inside this element.
    fn text(&self) -> String {
        let mut out = String::new();
        for node in &self.children {
            match node {
                Node::Text(t) => out.push_str(t),
                Node::Raw(r) => {
                    if let Some(inner) = r
                        .strip_prefix("<![CDATA[")
                        .and_then(|r| r.strip_suffix("]]>"))
                    {
                        out.push_str(inner);
                    }
                }
                Node::El(_) => {}
            }
        }
        out
    }

    /// A child element name in the same namespace prefix as this element.
    fn sibling_name(&self, local: &str) -> String {
        match self.name.split_once(':') {
            Some((prefix, _)) => format!("{prefix}:{local}"),
            None => local.to_string(),
        }
    }
}

fn collect_rel_prefixes(el: &El, out: &mut HashSet<String>) {
    for (name, value) in &el.attrs {
        if (value == REL_NS || value == "http://purl.oclc.org/ooxml/officeDocument/relationships")
            && let Some(prefix) = name.strip_prefix("xmlns:")
        {
            out.insert(prefix.to_string());
        }
    }
    for child in el.elements() {
        collect_rel_prefixes(child, out);
    }
}

fn rel_attr_name(el: &El, prefixes: &HashSet<String>, local: &str) -> Option<String> {
    el.attrs.iter().find_map(|(name, _)| {
        let (prefix, l) = name.split_once(':')?;
        (l == local && prefixes.contains(prefix)).then(|| name.clone())
    })
}

fn serialize(root: &El) -> Vec<u8> {
    let mut out = String::with_capacity(4096);
    out.push_str("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n");
    write_el(root, &mut out);
    out.into_bytes()
}

fn write_el(el: &El, out: &mut String) {
    out.push('<');
    out.push_str(&el.name);
    for (name, value) in &el.attrs {
        out.push(' ');
        out.push_str(name);
        out.push_str("=\"");
        escape_into(value, true, out);
        out.push('"');
    }
    if el.children.is_empty() {
        out.push_str("/>");
        return;
    }
    out.push('>');
    for child in &el.children {
        match child {
            Node::El(e) => write_el(e, out),
            Node::Text(t) => escape_into(t, false, out),
            Node::Raw(r) => out.push_str(r),
        }
    }
    out.push_str("</");
    out.push_str(&el.name);
    out.push('>');
}

fn escape_into(s: &str, attr: bool, out: &mut String) {
    for c in s.chars() {
        match c {
            '&' => out.push_str("&amp;"),
            '<' => out.push_str("&lt;"),
            '>' => out.push_str("&gt;"),
            '"' if attr => out.push_str("&quot;"),
            '\t' if attr => out.push_str("&#9;"),
            '\n' if attr => out.push_str("&#10;"),
            '\r' => out.push_str("&#13;"),
            c => out.push(c),
        }
    }
}

fn is_xml_char(c: char) -> bool {
    matches!(c, '\t' | '\n' | '\r') || (c >= ' ' && !matches!(c as u32, 0xFFFE | 0xFFFF))
}

fn is_name_start(c: char) -> bool {
    c.is_alphabetic() || c == '_' || c == ':' || (c as u32) >= 0x80
}

type Fixes = BTreeMap<&'static str, usize>;

fn fix(fixes: &mut Fixes, what: &'static str) {
    *fixes.entry(what).or_default() += 1;
}

/// Unescapes character data or an attribute value, keeping a bare `&` or an
/// unknown entity as text and dropping characters XML 1.0 forbids.
fn lenient_unescape(s: &str, fixes: &mut Fixes) -> String {
    let mut out = String::with_capacity(s.len());
    let mut rest = s;
    loop {
        let (chunk, after) = match rest.find('&') {
            Some(i) => (&rest[..i], Some(&rest[i + 1..])),
            None => (rest, None),
        };
        for c in chunk.chars() {
            if is_xml_char(c) {
                out.push(c);
            } else {
                fix(fixes, "characters XML does not allow removed");
            }
        }
        let Some(after) = after else { break };
        let entity_end = after
            .char_indices()
            .take(12)
            .find(|(_, c)| *c == ';')
            .map(|(i, _)| i);
        let decoded = entity_end.and_then(|end| {
            let entity = &after[..end];
            let c = match entity {
                "lt" => Some('<'),
                "gt" => Some('>'),
                "amp" => Some('&'),
                "quot" => Some('"'),
                "apos" => Some('\''),
                _ => {
                    let code = if let Some(hex) = entity
                        .strip_prefix("#x")
                        .or_else(|| entity.strip_prefix("#X"))
                    {
                        u32::from_str_radix(hex, 16).ok()
                    } else if let Some(dec) = entity.strip_prefix('#') {
                        dec.parse::<u32>().ok()
                    } else {
                        None
                    };
                    return code.map(|code| (char::from_u32(code), end));
                }
            };
            c.map(|c| (Some(c), end))
        });
        match decoded {
            Some((Some(c), end)) if is_xml_char(c) => {
                out.push(c);
                rest = &after[end + 1..];
            }
            Some((_, end)) => {
                fix(fixes, "characters XML does not allow removed");
                rest = &after[end + 1..];
            }
            None => {
                fix(fixes, "bare '&' escaped");
                out.push('&');
                rest = after;
            }
        }
    }
    out
}

/// Parses `text` as leniently as needed to get an element tree. `None` when
/// there is no root element at all.
fn lenient_parse(text: &str) -> Option<(El, Fixes)> {
    let mut fixes = Fixes::new();
    let bytes = text.as_bytes();
    let mut stack: Vec<El> = Vec::new();
    let mut root: Option<El> = None;
    let mut i = 0;
    // Attach a closed element to its parent, or make it the root.
    fn close(stack: &mut [El], root: &mut Option<El>, el: El) {
        match stack.last_mut() {
            Some(parent) => parent.children.push(Node::El(el)),
            None => *root = Some(el),
        }
    }
    while i < bytes.len() {
        if bytes[i] != b'<' {
            let end = memchr::memchr(b'<', &bytes[i..]).map_or(bytes.len(), |p| i + p);
            let chunk = &text[i..end];
            match stack.last_mut() {
                Some(top) => {
                    let value = lenient_unescape(chunk, &mut fixes);
                    top.children.push(Node::Text(value));
                }
                None => {
                    if !chunk.trim().is_empty() {
                        fix(&mut fixes, "text outside the root element dropped");
                    }
                }
            }
            i = end;
            continue;
        }
        let rest = &text[i..];
        if rest.starts_with("<?") {
            match rest.find("?>") {
                Some(end) => {
                    if !stack.is_empty() {
                        stack
                            .last_mut()
                            .unwrap()
                            .children
                            .push(Node::Raw(rest[..end + 2].to_string()));
                    }
                    i += end + 2;
                }
                None => {
                    fix(&mut fixes, "unterminated processing instruction dropped");
                    break;
                }
            }
        } else if let Some(comment) = rest.strip_prefix("<!--") {
            match comment.find("-->") {
                Some(end) => {
                    if let Some(top) = stack.last_mut() {
                        let body = &comment[..end];
                        if body.contains("--") || body.chars().any(|c| !is_xml_char(c)) {
                            fix(&mut fixes, "malformed comment dropped");
                        } else {
                            top.children
                                .push(Node::Raw(rest[..4 + end + 3].to_string()));
                        }
                    }
                    i += 4 + end + 3;
                }
                None => {
                    fix(&mut fixes, "unterminated comment dropped");
                    break;
                }
            }
        } else if let Some(cdata) = rest.strip_prefix("<![CDATA[") {
            match rest.find("]]>") {
                Some(end) => {
                    if let Some(top) = stack.last_mut() {
                        let inner = &rest[9..end];
                        if inner.chars().all(is_xml_char) {
                            top.children.push(Node::Raw(rest[..end + 3].to_string()));
                        } else {
                            let clean: String = inner.chars().filter(|c| is_xml_char(*c)).collect();
                            fix(&mut fixes, "characters XML does not allow removed");
                            top.children.push(Node::Text(clean));
                        }
                    }
                    i += end + 3;
                }
                None => {
                    fix(&mut fixes, "unterminated CDATA kept as text");
                    if let Some(top) = stack.last_mut() {
                        let clean: String = cdata.chars().filter(|c| is_xml_char(*c)).collect();
                        top.children.push(Node::Text(clean));
                    }
                    break;
                }
            }
        } else if rest.starts_with("<!") {
            fix(&mut fixes, "DOCTYPE or other declaration dropped");
            match rest.find('>') {
                Some(end) => i += end + 1,
                None => break,
            }
        } else if let Some(stripped) = rest.strip_prefix("</") {
            let close_at = stripped.find('>');
            let next_open = stripped.find('<');
            let end = match (close_at, next_open) {
                (Some(c), Some(o)) if o < c => None,
                (c, _) => c,
            };
            let Some(end) = end else {
                fix(&mut fixes, "truncated tag dropped");
                i += 2 + next_open.unwrap_or(stripped.len());
                continue;
            };
            let name = stripped[..end].trim();
            match stack.iter().rposition(|e| e.name == name) {
                Some(position) => {
                    while stack.len() > position + 1 {
                        let el = stack.pop().unwrap();
                        fix(&mut fixes, "element left open closed");
                        close(&mut stack, &mut root, el);
                    }
                    let el = stack.pop().unwrap();
                    close(&mut stack, &mut root, el);
                }
                None => fix(&mut fixes, "end tag with no open element dropped"),
            }
            i += 2 + end + 1;
        } else if rest[1..].chars().next().is_some_and(is_name_start) {
            if root.is_some() && stack.is_empty() {
                fix(&mut fixes, "content after the root element dropped");
                break;
            }
            match lenient_start_tag(rest, &mut fixes) {
                Ok((_, _, len)) if stack.len() >= MAX_DEPTH => {
                    fix(&mut fixes, "elements nested too deeply dropped");
                    i += len;
                }
                Ok((el, self_closing, len)) => {
                    if self_closing {
                        close(&mut stack, &mut root, el);
                    } else {
                        stack.push(el);
                    }
                    i += len;
                }
                Err(skip) => {
                    fix(&mut fixes, "truncated tag dropped");
                    i += skip;
                }
            }
        } else {
            // A '<' that starts nothing: it was meant as text.
            if let Some(top) = stack.last_mut() {
                fix(&mut fixes, "'<' in text escaped");
                top.children.push(Node::Text("<".into()));
            }
            i += 1;
        }
    }
    if !stack.is_empty() {
        fix(
            &mut fixes,
            "element never closed (the part looks truncated)",
        );
    }
    while let Some(el) = stack.pop() {
        close(&mut stack, &mut root, el);
    }
    root.map(|r| (r, fixes))
}

/// A start tag read leniently. `Err(n)`: the tag is cut off; skip `n` bytes.
fn lenient_start_tag(s: &str, fixes: &mut Fixes) -> Result<(El, bool, usize), usize> {
    let bytes = s.as_bytes();
    let next_open =
        |from: usize| memchr::memchr(b'<', &bytes[from..]).map_or(s.len(), |p| from + p);
    let mut i = 1;
    while i < s.len() {
        let c = s[i..].chars().next().unwrap();
        if !validate::is_name_char(c) {
            break;
        }
        i += c.len_utf8();
    }
    let mut el = El::new(&s[1..i]);
    loop {
        while i < bytes.len() && bytes[i].is_ascii_whitespace() {
            i += 1;
        }
        match bytes.get(i) {
            None | Some(b'<') => return Err(i),
            Some(b'>') => return Ok((el, false, i + 1)),
            Some(b'/') if bytes.get(i + 1) == Some(&b'>') => return Ok((el, true, i + 2)),
            _ => {}
        }
        let start = i;
        while i < s.len() {
            let c = s[i..].chars().next().unwrap();
            if !validate::is_name_char(c) {
                break;
            }
            i += c.len_utf8();
        }
        if i == start {
            fix(fixes, "junk inside a tag dropped");
            i += s[i..].chars().next().map_or(1, char::len_utf8);
            continue;
        }
        let name = s[start..i].to_string();
        let mut j = i;
        while j < bytes.len() && bytes[j].is_ascii_whitespace() {
            j += 1;
        }
        if bytes.get(j) != Some(&b'=') {
            fix(fixes, "attribute without a value dropped");
            continue;
        }
        j += 1;
        while j < bytes.len() && bytes[j].is_ascii_whitespace() {
            j += 1;
        }
        let raw = match bytes.get(j) {
            Some(&q @ (b'"' | b'\'')) => {
                let value_start = j + 1;
                let close = memchr::memchr(q, &bytes[value_start..]).map(|p| value_start + p);
                let open = next_open(value_start);
                match close {
                    Some(end) if end < open => {
                        i = end + 1;
                        &s[value_start..end]
                    }
                    _ => return Err(open),
                }
            }
            None => return Err(j),
            _ => {
                let value_start = j;
                let mut end = j;
                while end < bytes.len()
                    && !bytes[end].is_ascii_whitespace()
                    && bytes[end] != b'>'
                    && bytes[end] != b'<'
                    && !(bytes[end] == b'/' && bytes.get(end + 1) == Some(&b'>'))
                {
                    end += 1;
                }
                fix(fixes, "unquoted attribute value quoted");
                i = end;
                &s[value_start..end]
            }
        };
        let value = lenient_unescape(raw, fixes);
        if el.attrs.iter().any(|(n, _)| *n == name) {
            fix(fixes, "duplicate attribute dropped");
        } else {
            el.attrs.push((name, value));
        }
    }
}

fn describe_fixes(fixes: &Fixes) -> String {
    fixes
        .iter()
        .map(|(what, n)| {
            if *n == 1 {
                what.to_string()
            } else {
                format!("{what} ({n})")
            }
        })
        .collect::<Vec<_>>()
        .join("; ")
}

// ── the package ──────────────────────────────────────────────────────────────

struct Part {
    data: Vec<u8>,
    /// The parsed tree, once something needed it.
    doc: Option<El>,
    dirty: bool,
}

#[derive(Default)]
struct Pkg {
    order: Vec<String>,
    parts: HashMap<String, Part>,
}

impl Pkg {
    /// The part's actual name, matched case-insensitively.
    fn find(&self, name: &str) -> Option<String> {
        if self.parts.contains_key(name) {
            return Some(name.to_string());
        }
        self.order
            .iter()
            .find(|n| n.eq_ignore_ascii_case(name))
            .cloned()
    }

    fn has(&self, name: &str) -> bool {
        self.find(name).is_some()
    }

    fn names(&self) -> Vec<String> {
        self.order.clone()
    }

    fn remove(&mut self, name: &str) {
        if let Some(actual) = self.find(name) {
            self.parts.remove(&actual);
            self.order.retain(|n| *n != actual);
        }
    }

    fn rename(&mut self, from: &str, to: &str) {
        if let Some(part) = self.parts.remove(from) {
            self.parts.insert(to.to_string(), part);
            for name in &mut self.order {
                if name == from {
                    *name = to.to_string();
                }
            }
        }
    }

    fn put(&mut self, name: &str, root: El) {
        let actual = self.find(name).unwrap_or_else(|| {
            self.order.push(name.to_string());
            name.to_string()
        });
        self.parts.insert(
            actual,
            Part {
                data: Vec::new(),
                doc: Some(root),
                dirty: true,
            },
        );
    }

    fn put_raw(&mut self, name: &str, data: Vec<u8>) {
        self.order.push(name.to_string());
        self.parts.insert(
            name.to_string(),
            Part {
                data,
                doc: None,
                dirty: false,
            },
        );
    }

    fn ensure_parsed(&mut self, name: &str) -> Option<String> {
        let actual = self.find(name)?;
        let part = self.parts.get_mut(&actual)?;
        if part.doc.is_none() {
            if !validate::is_xml_part(&actual) {
                return None;
            }
            let text = decode_lossy(&part.data);
            part.doc = Some(lenient_parse(&text)?.0);
        }
        Some(actual)
    }

    fn doc(&mut self, name: &str) -> Option<&El> {
        let actual = self.ensure_parsed(name)?;
        self.parts[&actual].doc.as_ref()
    }

    fn doc_mut(&mut self, name: &str) -> Option<&mut El> {
        let actual = self.ensure_parsed(name)?;
        let part = self.parts.get_mut(&actual)?;
        part.dirty = true;
        part.doc.as_mut()
    }

    fn write(&self) -> Result<Vec<u8>, String> {
        let mut buffer = std::io::Cursor::new(Vec::new());
        {
            let mut zip = zip::ZipWriter::new(&mut buffer);
            let options = zip::write::SimpleFileOptions::default()
                .compression_method(zip::CompressionMethod::Deflated)
                .large_file(false);
            let mut names = self.order.clone();
            names.sort_by_key(|n| n != CONTENT_TYPES);
            for name in names {
                let part = &self.parts[&name];
                let serialized;
                let data = if part.dirty {
                    serialized = serialize(part.doc.as_ref().expect("dirty part has a tree"));
                    &serialized
                } else {
                    &part.data
                };
                let options = if data.len() as u64 >= u32::MAX as u64 {
                    options.large_file(true)
                } else {
                    options
                };
                zip.start_file(name.as_str(), options)
                    .map_err(|e| format!("writing {name}: {e}"))?;
                zip.write_all(data)
                    .map_err(|e| format!("writing {name}: {e}"))?;
            }
            zip.finish()
                .map_err(|e| format!("writing the package: {e}"))?;
        }
        Ok(buffer.into_inner())
    }
}

fn decode_lossy(bytes: &[u8]) -> String {
    match validate::decode_xml_bytes(bytes) {
        Ok(text) => text,
        Err(_) => {
            let body = bytes.strip_prefix(&[0xEF, 0xBB, 0xBF]).unwrap_or(bytes);
            String::from_utf8_lossy(body).into_owned()
        }
    }
}

// ── reading the ZIP ──────────────────────────────────────────────────────────

struct Entry {
    name: String,
    data: Vec<u8>,
    complete: bool,
}

fn read_entries(input: &[u8], log: &mut Log) -> Vec<Entry> {
    let mut entries: Vec<Entry> = Vec::new();
    let mut need_scan = false;
    match zip::ZipArchive::new(std::io::Cursor::new(input)) {
        Ok(mut archive) => {
            for index in 0..archive.len() {
                let Ok(mut entry) = archive.by_index(index) else {
                    need_scan = true;
                    continue;
                };
                if entry.is_dir() {
                    continue;
                }
                let Ok(name) = entry.name().map(|n| n.into_owned()) else {
                    need_scan = true;
                    continue;
                };
                let mut data = Vec::with_capacity(entry.size().min(MAX_PART_BYTES) as usize);
                match (&mut entry).take(MAX_PART_BYTES).read_to_end(&mut data) {
                    Ok(_) => entries.push(Entry {
                        name,
                        data,
                        complete: true,
                    }),
                    Err(_) => need_scan = true,
                }
            }
        }
        Err(e) => {
            log.push(
                "",
                "zip-rebuilt",
                format!("the ZIP directory is unreadable ({e}); parts were recovered from their local headers"),
            );
            need_scan = true;
        }
    }
    if need_scan {
        let known: HashSet<String> = entries
            .iter()
            .map(|e| e.name.to_ascii_lowercase())
            .collect();
        for entry in scan_local_headers(input) {
            if !known.contains(&entry.name.to_ascii_lowercase()) {
                if !entry.complete {
                    log.push(
                        &entry.name,
                        "zip-part-truncated",
                        format!("only {} bytes could be recovered", entry.data.len()),
                    );
                } else {
                    log.push(
                        &entry.name,
                        "zip-part-recovered",
                        "recovered from its local header",
                    );
                }
                entries.push(entry);
            }
        }
    }
    entries
}

/// Recovers entries by walking local file headers, for archives whose central
/// directory is gone or whose entries cannot be read through it.
fn scan_local_headers(b: &[u8]) -> Vec<Entry> {
    const LOCAL: &[u8] = b"PK\x03\x04";
    let mut out = Vec::new();
    let mut pos = 0;
    while let Some(offset) = memchr::memmem::find(&b[pos..], LOCAL) {
        let p = pos + offset;
        if p + 30 > b.len() {
            break;
        }
        let u16_at = |o: usize| u16::from_le_bytes([b[p + o], b[p + o + 1]]) as usize;
        let u32_at = |o: usize| {
            u32::from_le_bytes([b[p + o], b[p + o + 1], b[p + o + 2], b[p + o + 3]]) as usize
        };
        let flags = u16_at(6);
        let method = u16_at(8);
        let compressed = u32_at(18);
        let name_len = u16_at(26);
        let extra_len = u16_at(28);
        let name_start = p + 30;
        let data_start = name_start + name_len + extra_len;
        if data_start > b.len() {
            break;
        }
        let name = String::from_utf8_lossy(&b[name_start..name_start + name_len]).into_owned();
        if flags & 1 != 0 || name.ends_with('/') {
            pos = p + 4;
            continue;
        }
        let (data, complete, consumed) = match method {
            0 => {
                let end = if flags & 8 == 0 || compressed > 0 {
                    data_start + compressed
                } else {
                    next_signature(b, data_start)
                };
                let clamped = end.min(b.len());
                (
                    b[data_start..clamped].to_vec(),
                    end <= b.len(),
                    clamped - data_start,
                )
            }
            8 => inflate_raw(&b[data_start..]),
            _ => {
                pos = p + 4;
                continue;
            }
        };
        out.push(Entry {
            name,
            data,
            complete,
        });
        pos = (data_start + consumed).max(p + 4);
    }
    out
}

fn next_signature(b: &[u8], from: usize) -> usize {
    [&b"PK\x07\x08"[..], b"PK\x03\x04", b"PK\x01\x02"]
        .iter()
        .filter_map(|sig| memchr::memmem::find(&b[from..], sig).map(|p| from + p))
        .min()
        .unwrap_or(b.len())
}

/// Inflates a raw deflate stream as far as it goes. Returns the output,
/// whether the stream ended properly, and how many input bytes were used.
fn inflate_raw(input: &[u8]) -> (Vec<u8>, bool, usize) {
    let mut inflater = flate2::Decompress::new(false);
    let mut out: Vec<u8> = Vec::with_capacity((input.len() * 4).min(64 << 20));
    loop {
        if out.len() == out.capacity() {
            out.reserve(out.len().max(64 * 1024));
        }
        let (in_before, out_before) = (inflater.total_in(), inflater.total_out());
        let used = in_before as usize;
        match inflater.decompress_vec(&input[used..], &mut out, flate2::FlushDecompress::None) {
            Ok(flate2::Status::StreamEnd) => return (out, true, inflater.total_in() as usize),
            Ok(_) => {
                let progressed =
                    inflater.total_in() != in_before || inflater.total_out() != out_before;
                if !progressed && out.len() < out.capacity() {
                    break;
                }
            }
            Err(_) => break,
        }
        if out.len() as u64 > MAX_PART_BYTES {
            break;
        }
    }
    (out, false, inflater.total_in() as usize)
}

fn normalize_name(name: &str) -> String {
    let name = name.replace('\\', "/").trim_start_matches('/').to_string();
    // Some readers look this part up by its exact spelling.
    if name.eq_ignore_ascii_case(CONTENT_TYPES) {
        return CONTENT_TYPES.to_string();
    }
    name
}

/// Part names Excel and other readers refuse: control characters, `.`/`..`
/// or empty segments.
fn unsafe_name(name: &str) -> bool {
    name.chars().any(|c| c.is_control())
        || name
            .split('/')
            .any(|seg| seg.is_empty() || seg == "." || seg == "..")
}

fn read_package(input: &[u8], log: &mut Log) -> Result<Pkg, String> {
    let mut pkg = Pkg::default();
    let entries = read_entries(input, log);
    if entries.is_empty() {
        return Err("no package parts could be recovered; this is not an .xlsx/.xlsm file".into());
    }
    for entry in entries {
        let name = normalize_name(&entry.name);
        if name.is_empty() || name.ends_with('/') {
            continue;
        }
        if unsafe_name(&name) {
            log.push(
                "",
                "part-dropped",
                format!("part name {:?} is not a valid part name", entry.name),
            );
            continue;
        }
        if name != entry.name {
            log.push(
                &name,
                "part-renamed",
                format!("part name {:?} normalised", entry.name),
            );
        }
        if pkg.has(&name) {
            log.push(
                &name,
                "zip-duplicate-dropped",
                "a second part with this name was dropped",
            );
            continue;
        }
        if !validate::is_xml_part(&name) {
            if entry.complete {
                pkg.put_raw(&name, entry.data);
            } else {
                log.push(
                    &name,
                    "part-dropped",
                    "binary part is truncated and was dropped",
                );
            }
            continue;
        }
        let text = match validate::decode_xml_bytes(&entry.data) {
            Ok(text) => text,
            Err(message) => {
                log.push(
                    &name,
                    "encoding-fixed",
                    format!("{message}; invalid bytes replaced"),
                );
                decode_lossy(&entry.data)
            }
        };
        let decoded_cleanly = validate::decode_xml_bytes(&entry.data).is_ok();
        if entry.complete && decoded_cleanly && validate::check_well_formed(&text).is_ok() {
            pkg.put_raw(&name, entry.data);
            continue;
        }
        match lenient_parse(&text) {
            Some((root, fixes)) => {
                let mut message = describe_fixes(&fixes);
                if !entry.complete {
                    message = format!("part was truncated; {message}");
                }
                if message.is_empty() {
                    message = "re-encoded as UTF-8".into();
                }
                log.push(&name, "xml-repaired", message);
                pkg.put(&name, root);
            }
            None => log.push(&name, "part-dropped", "no XML content could be recovered"),
        }
    }
    Ok(pkg)
}

// ── package structure: relationships, workbook, content types ────────────────

struct Rel {
    id: String,
    ty: String,
    /// The resolved part name; empty for an external target.
    resolved: String,
}

fn rels_part_for(source: &str) -> String {
    match source.rsplit_once('/') {
        Some((dir, file)) => format!("{dir}/_rels/{file}.rels"),
        None if source.is_empty() => "_rels/.rels".into(),
        None => format!("_rels/{source}.rels"),
    }
}

fn base_dir(source: &str) -> String {
    source
        .rsplit_once('/')
        .map(|(d, _)| format!("{d}/"))
        .unwrap_or_default()
}

fn read_rels(pkg: &mut Pkg, source: &str) -> Vec<Rel> {
    let base = base_dir(source);
    let Some(doc) = pkg.doc(&rels_part_for(source)) else {
        return Vec::new();
    };
    doc.elements()
        .filter(|e| e.local() == "Relationship")
        .filter_map(|e| {
            let id = e.attr("Id")?.to_string();
            let ty = e.attr("Type")?.to_string();
            let target = e.attr("Target")?.to_string();
            let resolved = if e.attr("TargetMode") == Some("External") {
                String::new()
            } else {
                let path = target.split('#').next().unwrap_or("");
                crate::reader::resolve_part_target(&base, &validate::percent_decode(path))
            };
            Some(Rel { id, ty, resolved })
        })
        .collect()
}

fn rel_suffix(ty: &str) -> String {
    validate::rel_type_suffix(ty)
}

fn relative_target(source: &str, part: &str) -> String {
    let base = base_dir(source);
    match part.strip_prefix(&base) {
        Some(rest) if !base.is_empty() => rest.to_string(),
        _ if base.is_empty() => part.to_string(),
        _ => format!("/{part}"),
    }
}

/// Adds a relationship from `source` to `part` and returns its id.
fn add_rel(pkg: &mut Pkg, source: &str, suffix: &str, part: &str, log: &mut Log) -> String {
    add_rel_with_id(pkg, source, suffix, part, None, log)
}

/// Like [`add_rel`], using `preferred` as the id when it is free.
fn add_rel_with_id(
    pkg: &mut Pkg,
    source: &str,
    suffix: &str,
    part: &str,
    preferred: Option<&str>,
    log: &mut Log,
) -> String {
    let rels_part = rels_part_for(source);
    if !pkg.has(&rels_part) || pkg.doc(&rels_part).is_none() {
        pkg.put(
            &rels_part,
            El::with_attrs("Relationships", &[("xmlns", PKG_REL_NS)]),
        );
    }
    let target = relative_target(source, part);
    let doc = pkg.doc_mut(&rels_part).expect("just ensured");
    let used: HashSet<String> = doc
        .elements()
        .filter_map(|e| e.attr("Id").map(str::to_string))
        .collect();
    let id = match preferred {
        Some(p) if !p.is_empty() && !used.contains(p) => p.to_string(),
        _ => (1..)
            .map(|n| format!("rId{n}"))
            .find(|id| !used.contains(id))
            .unwrap(),
    };
    let name = doc.sibling_name("Relationship");
    doc.children.push(Node::El(El::with_attrs(
        &name,
        &[
            ("Id", &id),
            ("Type", &format!("{REL_TYPE}{suffix}")),
            ("Target", &target),
        ],
    )));
    log.push(
        &rels_part,
        "relationship-added",
        format!("{id} ({suffix}) → {part}"),
    );
    id
}

fn fix_structure(pkg: &mut Pkg, log: &mut Log) -> Result<(), String> {
    clean_relationship_parts(pkg, log);
    let workbook = ensure_workbook(pkg, log)?;
    ensure_workbook_rels(pkg, &workbook, log);
    fix_workbook(pkg, &workbook, log);
    fix_content_types(pkg, &workbook, log);
    Ok(())
}

/// Drops `.rels` parts with no source, and relationships that are incomplete,
/// repeat an id, or point to a part that is not in the package.
fn clean_relationship_parts(pkg: &mut Pkg, log: &mut Log) {
    for name in pkg.names() {
        if !name.to_ascii_lowercase().ends_with(".rels") {
            continue;
        }
        let Some(source) = validate::rels_source(&name) else {
            log.push(&name, "part-dropped", "a .rels part outside a _rels folder");
            pkg.remove(&name);
            continue;
        };
        if !source.is_empty() && !pkg.has(&source) {
            log.push(
                &name,
                "part-dropped",
                format!("relationships for {source}, which is not in the package"),
            );
            pkg.remove(&name);
            continue;
        }
        let base = base_dir(&source);
        let Some(doc) = pkg.doc(&name) else {
            pkg.remove(&name);
            continue;
        };
        if doc.local() != "Relationships" {
            log.push(
                &name,
                "part-dropped",
                format!("root element is <{}>", doc.name),
            );
            pkg.remove(&name);
            continue;
        }
        // Decide what to drop first, against the package as it is.
        let mut drop: Vec<(usize, String)> = Vec::new();
        let mut ids: HashSet<String> = HashSet::new();
        type RawRel = (usize, Option<String>, Option<String>, Option<String>, bool);
        let rels: Vec<RawRel> = doc
            .children
            .iter()
            .enumerate()
            .filter_map(|(i, n)| match n {
                Node::El(e) if e.local() == "Relationship" => Some((
                    i,
                    e.attr("Id").map(str::to_string),
                    e.attr("Type").map(str::to_string),
                    e.attr("Target").map(str::to_string),
                    e.attr("TargetMode") == Some("External"),
                )),
                _ => None,
            })
            .collect();
        for (i, id, ty, target, external) in rels {
            let (Some(id), Some(ty), Some(target)) = (id, ty, target) else {
                drop.push((i, "a Relationship without Id, Type or Target".into()));
                continue;
            };
            if !ids.insert(id.clone()) {
                drop.push((i, format!("{id}: the id is used twice")));
                continue;
            }
            if external {
                continue;
            }
            let path = target.split('#').next().unwrap_or("");
            let resolved =
                crate::reader::resolve_part_target(&base, &validate::percent_decode(path));
            // Part names are case-insensitive, but some readers look parts up
            // by the exact spelling of the relationship target.
            if let Some(actual) = pkg.find(&resolved)
                && actual != resolved
                && !resolved.is_empty()
            {
                log.push(
                    &resolved,
                    "part-renamed",
                    format!("{actual} renamed to match its relationship target"),
                );
                pkg.rename(&actual, &resolved);
            }
            if !pkg.has(&resolved) {
                drop.push((
                    i,
                    format!(
                        "{id} ({}) pointed to {target}, which is not in the package",
                        rel_suffix(&ty)
                    ),
                ));
            }
        }
        if drop.is_empty() {
            continue;
        }
        let doc = pkg.doc_mut(&name).unwrap();
        let indexes: HashSet<usize> = drop.iter().map(|(i, _)| *i).collect();
        let mut index = 0;
        doc.children.retain(|_| {
            let keep = !indexes.contains(&index);
            index += 1;
            keep
        });
        for (_, message) in drop {
            log.push(&name, "relationship-removed", message);
        }
    }
}

/// Finds the workbook part, rebuilding the package relationship to it (or the
/// workbook itself, from the worksheets) when it is missing.
fn ensure_workbook(pkg: &mut Pkg, log: &mut Log) -> Result<String, String> {
    if let Some(rel) = read_rels(pkg, "")
        .into_iter()
        .find(|r| rel_suffix(&r.ty) == "officeDocument" && !r.resolved.is_empty())
        && let Some(actual) = pkg.find(&rel.resolved)
        && pkg.doc(&actual).is_some_and(|d| d.local() == "workbook")
    {
        return Ok(actual);
    }
    let mut candidates: Vec<String> = pkg
        .names()
        .into_iter()
        .filter(|n| n.to_ascii_lowercase().ends_with("workbook.xml"))
        .collect();
    candidates.sort_by_key(|n| !n.eq_ignore_ascii_case("xl/workbook.xml"));
    let found = candidates
        .into_iter()
        .find(|n| pkg.doc(n).is_some_and(|d| d.local() == "workbook"));
    let workbook = match found {
        Some(name) => name,
        None => {
            let sheets = worksheet_parts(pkg);
            if sheets.is_empty() {
                return Err(
                    "the package has no workbook part and no worksheets to rebuild one from".into(),
                );
            }
            pkg.put(
                "xl/workbook.xml",
                El::with_attrs("workbook", &[("xmlns", MAIN_NS), ("xmlns:r", REL_NS)]),
            );
            log.push(
                "xl/workbook.xml",
                "workbook-rebuilt",
                format!(
                    "the workbook part was missing; rebuilt from {} worksheet(s)",
                    sheets.len()
                ),
            );
            "xl/workbook.xml".to_string()
        }
    };
    // Drop a stale officeDocument relationship before adding the right one.
    if let Some(doc) = pkg.doc("_rels/.rels")
        && doc
            .elements()
            .any(|e| e.attr("Type").map(rel_suffix).as_deref() == Some("officeDocument"))
    {
        let doc = pkg.doc_mut("_rels/.rels").unwrap();
        doc.children.retain(|n| match n {
            Node::El(e) => e.attr("Type").map(rel_suffix).as_deref() != Some("officeDocument"),
            _ => true,
        });
    }
    add_rel(pkg, "", "officeDocument", &workbook, log);
    Ok(workbook)
}

/// Worksheet parts in the conventional folder, in sheet-number order.
fn worksheet_parts(pkg: &Pkg) -> Vec<String> {
    let mut parts: Vec<String> = pkg
        .order
        .iter()
        .filter(|n| {
            let lower = n.to_ascii_lowercase();
            lower.starts_with("xl/worksheets/")
                && lower.ends_with(".xml")
                && !lower[14..].contains('/')
        })
        .cloned()
        .collect();
    let number = |n: &str| -> u64 {
        n.chars()
            .filter(|c| c.is_ascii_digit())
            .collect::<String>()
            .parse()
            .unwrap_or(u64::MAX)
    };
    parts.sort_by(|a, b| number(a).cmp(&number(b)).then(a.cmp(b)));
    parts
}

/// Makes sure the workbook has relationships to its worksheets (rebuilding the
/// whole part when it is missing) and to styles, shared strings and theme
/// parts that are present but unlinked.
fn ensure_workbook_rels(pkg: &mut Pkg, workbook: &str, log: &mut Log) {
    let rels_part = rels_part_for(workbook);
    if !pkg.has(&rels_part) {
        log.push(
            &rels_part,
            "relationships-rebuilt",
            "the workbook's relationships were missing; rebuilt from the parts present",
        );
        // Pair the n-th <sheet> with the n-th worksheet part and keep the id it
        // already uses, so the sheet names stay on the right sheets in the
        // usual case where sheetN.xml is the N-th sheet.
        let mut prefixes = HashSet::new();
        let sheet_ids: Vec<String> = match pkg.doc(workbook) {
            Some(doc) => {
                collect_rel_prefixes(doc, &mut prefixes);
                doc.child("sheets")
                    .map(|list| {
                        list.elements()
                            .filter(|e| e.local() == "sheet")
                            .map(|e| {
                                rel_attr_name(e, &prefixes, "id")
                                    .and_then(|a| e.attr(&a).map(str::to_string))
                                    .unwrap_or_default()
                            })
                            .collect()
                    })
                    .unwrap_or_default()
            }
            None => Vec::new(),
        };
        for (i, sheet) in worksheet_parts(pkg).into_iter().enumerate() {
            let preferred = sheet_ids.get(i).map(String::as_str);
            add_rel_with_id(pkg, workbook, "worksheet", &sheet, preferred, log);
        }
    }
    let rels = read_rels(pkg, workbook);
    let dir = base_dir(workbook);
    for (suffix, file) in [
        ("styles", "styles.xml"),
        ("sharedStrings", "sharedStrings.xml"),
        ("theme", "theme/theme1.xml"),
    ] {
        if rels.iter().any(|r| rel_suffix(&r.ty) == suffix) {
            continue;
        }
        if let Some(part) = pkg.find(&format!("{dir}{file}")) {
            add_rel(pkg, workbook, suffix, &part, log);
        }
    }
}

const SHEET_TYPES: [&str; 4] = ["worksheet", "chartsheet", "dialogsheet", "xlMacrosheet"];

/// Fixes the workbook part's sheet list, defined names and views.
fn fix_workbook(pkg: &mut Pkg, workbook: &str, log: &mut Log) {
    let rels = read_rels(pkg, workbook);
    let sheet_rels: Vec<&Rel> = rels
        .iter()
        .filter(|r| SHEET_TYPES.contains(&rel_suffix(&r.ty).as_str()) && !r.resolved.is_empty())
        .collect();
    let rel_ids: HashSet<&str> = sheet_rels.iter().map(|r| r.id.as_str()).collect();
    let Some(doc) = pkg.doc(workbook) else { return };
    let mut prefixes = HashSet::new();
    collect_rel_prefixes(doc, &mut prefixes);

    // Plan the sheet list without touching the tree.
    struct Planned {
        index: usize,
        name: String,
        id: Option<u32>,
        rid: Option<String>,
        rid_attr: Option<String>,
        hidden: bool,
    }
    let sheets_el = doc.child("sheets");
    let mut planned: Vec<Planned> = Vec::new();
    if let Some(list) = sheets_el {
        for (index, node) in list.children.iter().enumerate() {
            let Node::El(sheet) = node else { continue };
            if sheet.local() != "sheet" {
                continue;
            }
            let rid_attr = rel_attr_name(sheet, &prefixes, "id");
            planned.push(Planned {
                index,
                name: sheet.attr("name").unwrap_or("").to_string(),
                id: sheet
                    .attr("sheetId")
                    .and_then(|v| v.parse::<u32>().ok())
                    .filter(|v| *v > 0),
                rid: rid_attr
                    .as_ref()
                    .and_then(|a| sheet.attr(a))
                    .map(str::to_string),
                rid_attr,
                hidden: matches!(sheet.attr("state"), Some("hidden" | "veryHidden")),
            });
        }
    }
    let referenced: HashSet<String> = planned
        .iter()
        .filter_map(|p| p.rid.clone())
        .filter(|r| rel_ids.contains(r.as_str()))
        .collect();
    let mut spare: Vec<&str> = sheet_rels
        .iter()
        .map(|r| r.id.as_str())
        .filter(|id| !referenced.contains(*id))
        .collect();
    let mut changed = false;
    let mut keep: Vec<bool> = Vec::new();
    let mut seen_rids: HashSet<String> = HashSet::new();
    for p in &mut planned {
        let valid = p
            .rid
            .as_ref()
            .is_some_and(|r| rel_ids.contains(r.as_str()) && !seen_rids.contains(r));
        if valid {
            seen_rids.insert(p.rid.clone().unwrap());
            keep.push(true);
            continue;
        }
        if !spare.is_empty() {
            let id = spare.remove(0).to_string();
            log.push(
                workbook,
                "sheet-relinked",
                format!(
                    "sheet {:?} pointed to {:?}; relinked to {id}",
                    p.name,
                    p.rid.clone().unwrap_or_default()
                ),
            );
            seen_rids.insert(id.clone());
            p.rid = Some(id);
            changed = true;
            keep.push(true);
        } else {
            log.push(
                workbook,
                "sheet-removed",
                format!("sheet {:?} has no worksheet part", p.name),
            );
            changed = true;
            keep.push(false);
        }
    }
    // With no usable sheet list at all, every worksheet relationship becomes a
    // sheet again.
    let added: Vec<String> = if planned.is_empty() {
        spare.iter().map(|s| s.to_string()).collect()
    } else {
        Vec::new()
    };

    // Old sheet position → new position, for localSheetId.
    let mut position_map: HashMap<usize, usize> = HashMap::new();
    let mut next = 0;
    for (old, kept) in keep.iter().enumerate() {
        if *kept {
            position_map.insert(old, next);
            next += 1;
        }
    }

    // Names, ids and visibility over the kept sheets.
    let mut used_names: HashSet<String> = HashSet::new();
    let mut used_ids: HashSet<u32> = HashSet::new();
    let max_id = planned.iter().filter_map(|p| p.id).max().unwrap_or(0);
    let mut next_id = max_id + 1;
    struct Final {
        index: usize,
        name: String,
        id: u32,
        rid: String,
        rid_attr: Option<String>,
        show: bool,
    }
    let mut finals: Vec<Final> = Vec::new();
    for (p, kept) in planned.iter().zip(&keep) {
        if !kept {
            continue;
        }
        let name = unique_sheet_name(&p.name, finals.len() + 1, &mut used_names);
        if name != p.name {
            log.push(
                workbook,
                "sheet-renamed",
                format!("sheet {:?} renamed to {name:?}", p.name),
            );
            changed = true;
        }
        let id = match p.id {
            Some(id) if used_ids.insert(id) => id,
            other => {
                let id = next_id;
                next_id += 1;
                used_ids.insert(id);
                log.push(
                    workbook,
                    "sheet-id-renumbered",
                    format!(
                        "sheet {name:?}: sheetId {:?} → {id}",
                        other.map(|v| v.to_string()).unwrap_or_default()
                    ),
                );
                changed = true;
                id
            }
        };
        finals.push(Final {
            index: p.index,
            name,
            id,
            rid: p.rid.clone().unwrap_or_default(),
            rid_attr: p.rid_attr.clone(),
            show: false,
        });
    }
    for rid in &added {
        let name = unique_sheet_name("", finals.len() + 1, &mut used_names);
        let id = next_id;
        next_id += 1;
        log.push(
            workbook,
            "sheet-added",
            format!("worksheet {rid} added to the sheet list as {name:?}"),
        );
        changed = true;
        finals.push(Final {
            index: usize::MAX,
            name,
            id,
            rid: rid.clone(),
            rid_attr: None,
            show: false,
        });
    }
    let visible = planned
        .iter()
        .zip(&keep)
        .any(|(p, kept)| *kept && !p.hidden)
        || finals.iter().any(|f| f.index == usize::MAX);
    if !visible && let Some(first) = finals.first_mut() {
        first.show = true;
        log.push(
            workbook,
            "sheet-unhidden",
            format!("every sheet was hidden; {:?} is now visible", first.name),
        );
        changed = true;
    }
    let needs_blank = finals.is_empty();
    let sheets_missing = pkg
        .doc(workbook)
        .is_some_and(|d| d.child("sheets").is_none());
    if !changed && !needs_blank && !sheets_missing {
        let count = keep.iter().filter(|k| **k).count();
        fix_defined_names_and_views(pkg, workbook, &position_map, count, log);
        return;
    }

    let blank = if needs_blank {
        let part = (1..)
            .map(|n| format!("xl/worksheets/sheet{n}.xml"))
            .find(|p| !pkg.has(p))
            .unwrap();
        let mut sheet = El::with_attrs("worksheet", &[("xmlns", MAIN_NS)]);
        sheet.children.push(Node::El(El::new("sheetData")));
        pkg.put(&part, sheet);
        let rid = add_rel(pkg, workbook, "worksheet", &part, log);
        log.push(
            workbook,
            "sheet-added",
            "the workbook had no sheets; added an empty \"Sheet1\"",
        );
        Some(rid)
    } else {
        None
    };

    let doc = pkg.doc_mut(workbook).unwrap();
    let rel_prefix = match prefixes.iter().next() {
        Some(p) => p.clone(),
        None => {
            doc.set_attr("xmlns:r", REL_NS);
            "r".to_string()
        }
    };
    if doc.child("sheets").is_none() {
        log.push(workbook, "element-added", "<sheets> was missing");
        let before = [
            "fileVersion",
            "fileSharing",
            "workbookPr",
            "workbookProtection",
            "bookViews",
        ];
        let at = doc
            .children
            .iter()
            .rposition(|n| matches!(n, Node::El(e) if before.contains(&e.local())))
            .map_or(0, |i| i + 1);
        let name = doc.sibling_name("sheets");
        doc.children.insert(at, Node::El(El::new(&name)));
    }
    let sheet_name = doc.sibling_name("sheet");
    let list = doc.child_mut("sheets").unwrap();
    let old: Vec<Node> = std::mem::take(&mut list.children);
    let mut by_index: HashMap<usize, El> = HashMap::new();
    for (i, node) in old.into_iter().enumerate() {
        if let Node::El(e) = node {
            by_index.insert(i, e);
        }
    }
    let mut new_children: Vec<Node> = Vec::new();
    for f in finals {
        let mut el = by_index
            .remove(&f.index)
            .unwrap_or_else(|| El::new(&sheet_name));
        el.set_attr("name", &f.name);
        el.set_attr("sheetId", &f.id.to_string());
        let attr = f.rid_attr.unwrap_or_else(|| format!("{rel_prefix}:id"));
        el.set_attr(&attr, &f.rid);
        if f.show {
            el.remove_attr("state");
        }
        new_children.push(Node::El(el));
    }
    if let Some(rid) = blank {
        let mut el = El::new(&sheet_name);
        el.set_attr("name", "Sheet1");
        el.set_attr("sheetId", "1");
        el.set_attr(&format!("{rel_prefix}:id"), &rid);
        new_children.push(Node::El(el));
    }
    let count = new_children.len();
    list.children = new_children;
    fix_defined_names_and_views(pkg, workbook, &position_map, count, log);
}

fn unique_sheet_name(name: &str, position: usize, used: &mut HashSet<String>) -> String {
    let mut clean: String = name
        .chars()
        .map(|c| {
            if "[]:*?/\\".contains(c) || !is_xml_char(c) {
                '_'
            } else {
                c
            }
        })
        .collect();
    clean = clean.trim_matches('\'').to_string();
    if clean.eq_ignore_ascii_case("history") {
        clean.push('_');
    }
    if clean.is_empty() {
        clean = format!("Sheet{position}");
    }
    let truncate = |s: &str, n: usize| s.chars().take(n).collect::<String>();
    clean = truncate(&clean, 31).trim_end_matches('\'').to_string();
    let mut candidate = clean.clone();
    let mut n = 2;
    while used.contains(&candidate.to_lowercase()) {
        let suffix = format!(" ({n})");
        candidate = format!("{}{suffix}", truncate(&clean, 31 - suffix.chars().count()));
        n += 1;
    }
    used.insert(candidate.to_lowercase());
    candidate
}

fn fix_defined_names_and_views(
    pkg: &mut Pkg,
    workbook: &str,
    position_map: &HashMap<usize, usize>,
    sheet_count: usize,
    log: &mut Log,
) {
    let Some(doc) = pkg.doc(workbook) else { return };
    let identity = position_map.iter().all(|(a, b)| a == b);
    // Plan.
    let mut drop: HashSet<usize> = HashSet::new();
    let mut remap: Vec<(usize, String)> = Vec::new();
    let mut messages: Vec<(&'static str, String)> = Vec::new();
    if let Some(names) = doc.child("definedNames") {
        let mut seen: HashSet<(String, String)> = HashSet::new();
        for (i, node) in names.children.iter().enumerate() {
            let Node::El(dn) = node else { continue };
            if dn.local() != "definedName" {
                continue;
            }
            let name = dn.attr("name").unwrap_or("");
            if name.is_empty() {
                drop.insert(i);
                messages.push(("defined-name-removed", "a defined name with no name".into()));
                continue;
            }
            let mut scope = dn.attr("localSheetId").unwrap_or("").to_string();
            if !scope.is_empty() {
                match scope.parse::<usize>().ok().and_then(|s| {
                    if identity && s < sheet_count {
                        Some(s)
                    } else {
                        position_map.get(&s).copied().filter(|n| *n < sheet_count)
                    }
                }) {
                    Some(new) => {
                        if new.to_string() != scope {
                            remap.push((i, new.to_string()));
                            scope = new.to_string();
                        }
                    }
                    None => {
                        drop.insert(i);
                        messages.push((
                            "defined-name-removed",
                            format!("{name:?}: its sheet (localSheetId {scope}) does not exist"),
                        ));
                        continue;
                    }
                }
            }
            if !seen.insert((name.to_lowercase(), scope)) {
                drop.insert(i);
                messages.push((
                    "defined-name-removed",
                    format!("{name:?}: defined twice in the same scope"),
                ));
            }
        }
    }
    let view_fix: Vec<&'static str> = doc
        .child("bookViews")
        .map(|views| {
            views
                .elements()
                .flat_map(|v| {
                    ["activeTab", "firstSheet"].into_iter().filter(|a| {
                        v.attr(a)
                            .and_then(|x| x.parse::<usize>().ok())
                            .is_some_and(|x| x >= sheet_count.max(1))
                    })
                })
                .collect()
        })
        .unwrap_or_default();
    if drop.is_empty() && remap.is_empty() && view_fix.is_empty() {
        return;
    }
    let doc = pkg.doc_mut(workbook).unwrap();
    if let Some(names) = doc.child_mut("definedNames") {
        for (i, scope) in &remap {
            if let Node::El(dn) = &mut names.children[*i] {
                dn.set_attr("localSheetId", scope);
            }
        }
        let mut index = 0;
        names.children.retain(|_| {
            let keep = !drop.contains(&index);
            index += 1;
            keep
        });
    }
    if doc
        .child("definedNames")
        .is_some_and(|n| !n.has_element_children())
    {
        doc.children
            .retain(|n| !matches!(n, Node::El(e) if e.local() == "definedNames"));
    }
    if !remap.is_empty() {
        log.push(
            workbook,
            "defined-name-rescoped",
            format!(
                "{} sheet-scoped name(s) follow their sheet's new position",
                remap.len()
            ),
        );
    }
    if let Some(views) = doc.child_mut("bookViews") {
        for view in views.elements_mut() {
            for attr in ["activeTab", "firstSheet"] {
                if view
                    .attr(attr)
                    .and_then(|x| x.parse::<usize>().ok())
                    .is_some_and(|x| x >= sheet_count.max(1))
                {
                    view.set_attr(attr, "0");
                    log.push(
                        workbook,
                        "view-fixed",
                        format!("{attr} pointed past the last sheet; set to 0"),
                    );
                }
            }
        }
    }
    for (code, message) in messages {
        log.push(workbook, code, message);
    }
}

fn full_content_type(part: &str, workbook: &str, has_vba: bool) -> Option<&'static str> {
    let lower = part.to_ascii_lowercase();
    let file = lower.rsplit('/').next().unwrap_or(&lower);
    let dir = lower.rsplit_once('/').map(|(d, _)| d).unwrap_or("");
    if part.eq_ignore_ascii_case(workbook) {
        return Some(if has_vba {
            "application/vnd.ms-excel.sheet.macroEnabled.main+xml"
        } else {
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"
        });
    }
    if !lower.ends_with(".xml") {
        return match file {
            "vbaproject.bin" => Some("application/vnd.ms-office.vbaProject"),
            _ => None,
        };
    }
    Some(match (dir, file) {
        ("xl/worksheets", _) => {
            "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"
        }
        ("xl/chartsheets", _) => {
            "application/vnd.openxmlformats-officedocument.spreadsheetml.chartsheet+xml"
        }
        ("xl/dialogsheets", _) => {
            "application/vnd.openxmlformats-officedocument.spreadsheetml.dialogsheet+xml"
        }
        ("xl/macrosheets", _) => "application/vnd.ms-excel.macrosheet+xml",
        ("xl", "styles.xml") => {
            "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"
        }
        ("xl", "sharedstrings.xml") => {
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"
        }
        ("xl", "calcchain.xml") => {
            "application/vnd.openxmlformats-officedocument.spreadsheetml.calcChain+xml"
        }
        ("xl/theme", _) => "application/vnd.openxmlformats-officedocument.theme+xml",
        ("xl/tables", _) => "application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml",
        ("xl/drawings", _) => "application/vnd.openxmlformats-officedocument.drawing+xml",
        ("xl/charts", f) if f.starts_with("chart") => {
            "application/vnd.openxmlformats-officedocument.drawingml.chart+xml"
        }
        ("xl", f) if f.starts_with("comments") => {
            "application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml"
        }
        ("xl/pivottables", _) => {
            "application/vnd.openxmlformats-officedocument.spreadsheetml.pivotTable+xml"
        }
        ("xl/pivotcache", f) if f.starts_with("pivotcachedefinition") => {
            "application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml"
        }
        ("xl/pivotcache", f) if f.starts_with("pivotcacherecords") => {
            "application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheRecords+xml"
        }
        ("xl/externallinks", _) => {
            "application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml"
        }
        ("docprops", "core.xml") => "application/vnd.openxmlformats-package.core-properties+xml",
        ("docprops", "app.xml") => {
            "application/vnd.openxmlformats-officedocument.extended-properties+xml"
        }
        ("docprops", "custom.xml") => {
            "application/vnd.openxmlformats-officedocument.custom-properties+xml"
        }
        _ => return None,
    })
}

fn default_content_type(ext: &str) -> &'static str {
    match ext {
        "rels" => "application/vnd.openxmlformats-package.relationships+xml",
        "xml" => "application/xml",
        "png" => "image/png",
        "jpg" | "jpeg" => "image/jpeg",
        "gif" => "image/gif",
        "bmp" => "image/bmp",
        "tif" | "tiff" => "image/tiff",
        "emf" => "image/x-emf",
        "wmf" => "image/x-wmf",
        "svg" => "image/svg+xml",
        "vml" => "application/vnd.openxmlformats-officedocument.vmlDrawing",
        "bin" => "application/vnd.openxmlformats-officedocument.oleObject",
        _ => "application/octet-stream",
    }
}

/// Makes `[Content_Types].xml` cover exactly the parts in the package.
fn fix_content_types(pkg: &mut Pkg, workbook: &str, log: &mut Log) {
    let has_vba = pkg.has("xl/vbaProject.bin");
    let existing = pkg
        .doc(CONTENT_TYPES)
        .filter(|d| d.local() == "Types")
        .cloned();
    let mut changed = existing.is_none();
    if existing.is_none() {
        log.push(
            CONTENT_TYPES,
            "content-types-rebuilt",
            if pkg.has(CONTENT_TYPES) {
                "[Content_Types].xml was unusable; rebuilt"
            } else {
                "[Content_Types].xml was missing; rebuilt"
            },
        );
    }
    let mut defaults: Vec<(String, String)> = Vec::new();
    let mut overrides: Vec<(String, String)> = Vec::new();
    let mut seen_ext: HashSet<String> = HashSet::new();
    let mut seen_part: HashSet<String> = HashSet::new();
    if let Some(types) = &existing {
        for el in types.elements() {
            match el.local() {
                "Default" => {
                    let (Some(ext), Some(ct)) = (el.attr("Extension"), el.attr("ContentType"))
                    else {
                        changed = true;
                        log.push(
                            CONTENT_TYPES,
                            "content-type-removed",
                            "a Default without Extension or ContentType",
                        );
                        continue;
                    };
                    if !seen_ext.insert(ext.to_ascii_lowercase()) {
                        changed = true;
                        log.push(
                            CONTENT_TYPES,
                            "content-type-removed",
                            format!("second Default for extension {ext}"),
                        );
                        continue;
                    }
                    defaults.push((ext.to_string(), ct.to_string()));
                }
                "Override" => {
                    let (Some(name), Some(ct)) = (el.attr("PartName"), el.attr("ContentType"))
                    else {
                        changed = true;
                        log.push(
                            CONTENT_TYPES,
                            "content-type-removed",
                            "an Override without PartName or ContentType",
                        );
                        continue;
                    };
                    let bare = name.trim_start_matches('/');
                    let Some(actual) = pkg.find(&validate::percent_decode(bare)) else {
                        changed = true;
                        log.push(
                            CONTENT_TYPES,
                            "content-type-removed",
                            format!("Override for {name}, which is not in the package"),
                        );
                        continue;
                    };
                    if !seen_part.insert(actual.to_ascii_lowercase()) {
                        changed = true;
                        log.push(
                            CONTENT_TYPES,
                            "content-type-removed",
                            format!("second Override for {name}"),
                        );
                        continue;
                    }
                    let mut ct = ct.to_string();
                    if !name.starts_with('/') {
                        changed = true;
                        log.push(
                            CONTENT_TYPES,
                            "content-type-fixed",
                            format!("PartName {name} now starts with '/'"),
                        );
                    }
                    if let Some(suffix) =
                        validate::expected_content_type(&actual.to_ascii_lowercase())
                        && !ct.contains(suffix)
                        && let Some(full) = full_content_type(&actual, workbook, has_vba)
                    {
                        changed = true;
                        log.push(
                            CONTENT_TYPES,
                            "content-type-fixed",
                            format!("/{actual}: {ct} → {full}"),
                        );
                        ct = full.to_string();
                    }
                    if actual.eq_ignore_ascii_case(workbook)
                        && !ct.contains("sheet.main")
                        && !ct.contains("template.main")
                        && !ct.contains("macroEnabled.main")
                    {
                        let full = full_content_type(&actual, workbook, has_vba).unwrap();
                        changed = true;
                        log.push(
                            CONTENT_TYPES,
                            "content-type-fixed",
                            format!("/{actual}: {ct} → {full}"),
                        );
                        ct = full.to_string();
                    }
                    overrides.push((format!("/{actual}"), ct));
                }
                _ => {}
            }
        }
    }
    for ext in ["rels", "xml"] {
        if !seen_ext.contains(ext) {
            seen_ext.insert(ext.to_string());
            defaults.push((ext.to_string(), default_content_type(ext).to_string()));
            if existing.is_some() {
                changed = true;
                log.push(
                    CONTENT_TYPES,
                    "content-type-added",
                    format!("Default for .{ext}"),
                );
            }
        }
    }
    for part in pkg.names() {
        if part == CONTENT_TYPES || seen_part.contains(&part.to_ascii_lowercase()) {
            continue;
        }
        let ext = part
            .rsplit_once('.')
            .map(|(_, e)| e.to_ascii_lowercase())
            .unwrap_or_default();
        // Parts with a type of their own get an Override even when an
        // extension default would technically cover them (xml → application/xml
        // is wrong for a worksheet).
        if let Some(full) = full_content_type(&part, workbook, has_vba)
            && (ext == "xml" || ext == "bin" || !seen_ext.contains(&ext))
        {
            overrides.push((format!("/{part}"), full.to_string()));
            seen_part.insert(part.to_ascii_lowercase());
            changed = true;
            if existing.is_some() {
                log.push(
                    CONTENT_TYPES,
                    "content-type-added",
                    format!("/{part} as {full}"),
                );
            }
            continue;
        }
        if !seen_ext.contains(&ext) {
            let ct = default_content_type(&ext);
            seen_ext.insert(ext.clone());
            defaults.push((ext.clone(), ct.to_string()));
            changed = true;
            if existing.is_some() {
                log.push(
                    CONTENT_TYPES,
                    "content-type-added",
                    format!("Default for .{ext} as {ct}"),
                );
            }
        }
    }
    if !changed {
        return;
    }
    let mut types = El::with_attrs("Types", &[("xmlns", CT_NS)]);
    for (ext, ct) in defaults {
        types.children.push(Node::El(El::with_attrs(
            "Default",
            &[("Extension", &ext), ("ContentType", &ct)],
        )));
    }
    for (name, ct) in overrides {
        types.children.push(Node::El(El::with_attrs(
            "Override",
            &[("PartName", &name), ("ContentType", &ct)],
        )));
    }
    pkg.put(CONTENT_TYPES, types);
}

// ── worksheets and tables, driven by what validate still finds ───────────────

const SHEET_CODES: [&str; 18] = [
    "dxf-index",
    "worksheet-element-order",
    "worksheet-element-repeated",
    "sheet-data-missing",
    "row-order",
    "row-invalid",
    "cell-order",
    "cell-row-mismatch",
    "cell-ref-invalid",
    "cell-type-invalid",
    "cell-value-invalid",
    "shared-string-index",
    "shared-strings-missing",
    "style-index",
    "merge-overlap",
    "merge-ref-invalid",
    "sheet-relationship-missing",
    "xml-malformed",
];

fn fix_from_findings(pkg: &mut Pkg, findings: &[Finding], log: &mut Log) -> bool {
    let mut sheets: Vec<String> = Vec::new();
    let mut tables: BTreeMap<String, HashSet<&'static str>> = BTreeMap::new();
    for f in findings.iter().filter(|f| f.severity == Severity::Error) {
        if f.code.starts_with("table-") {
            tables.entry(f.part.clone()).or_default().insert(f.code);
        } else if SHEET_CODES.contains(&f.code)
            && pkg.doc(&f.part).is_some_and(|d| d.local() == "worksheet")
            && !sheets.contains(&f.part)
        {
            sheets.push(f.part.clone());
        }
    }
    let mut changed = false;
    if !tables.is_empty() {
        changed |= fix_tables(pkg, &tables, log);
    }
    if !sheets.is_empty() {
        let counts = shared_and_style_counts(pkg);
        for sheet in sheets {
            changed |= fix_worksheet(pkg, &sheet, &counts, log);
        }
    }
    changed
}

struct Counts {
    shared: Option<usize>,
    xfs: Option<usize>,
    dxfs: usize,
}

fn shared_and_style_counts(pkg: &mut Pkg) -> Counts {
    let Some(workbook) = read_rels(pkg, "")
        .into_iter()
        .find(|r| rel_suffix(&r.ty) == "officeDocument")
        .map(|r| r.resolved)
    else {
        return Counts {
            shared: None,
            xfs: None,
            dxfs: 0,
        };
    };
    let rels = read_rels(pkg, &workbook);
    let target = |suffix: &str| {
        rels.iter()
            .find(|r| rel_suffix(&r.ty) == suffix)
            .map(|r| r.resolved.clone())
    };
    let shared = target("sharedStrings").and_then(|t| {
        pkg.doc(&t)
            .map(|d| d.elements().filter(|e| e.local() == "si").count())
    });
    let xfs = target("styles").and_then(|t| {
        pkg.doc(&t).and_then(|d| {
            d.child("cellXfs")
                .map(|x| x.elements().filter(|e| e.local() == "xf").count())
        })
    });
    let dxfs = target("styles")
        .and_then(|t| {
            pkg.doc(&t).map(|d| {
                d.child("dxfs")
                    .map_or(0, |x| x.elements().filter(|e| e.local() == "dxf").count())
            })
        })
        .unwrap_or(0);
    Counts { shared, xfs, dxfs }
}

fn fix_tables(
    pkg: &mut Pkg,
    tables: &BTreeMap<String, HashSet<&'static str>>,
    log: &mut Log,
) -> bool {
    let mut changed = false;
    let all: Vec<String> = pkg
        .names()
        .into_iter()
        .filter(|n| n.to_ascii_lowercase().starts_with("xl/tables/"))
        .collect();
    let mut max_id = 0u32;
    let mut names: HashSet<String> = HashSet::new();
    for t in &all {
        if let Some(doc) = pkg.doc(t) {
            max_id = max_id.max(doc.attr("id").and_then(|v| v.parse().ok()).unwrap_or(0));
            if !tables.contains_key(t)
                && let Some(n) = doc.attr("displayName").or(doc.attr("name"))
            {
                names.insert(n.to_lowercase());
            }
        }
    }
    for (part, codes) in tables {
        if codes.contains("table-overlap") || codes.contains("table-ref-invalid") {
            let display = pkg
                .doc(part)
                .and_then(|d| d.attr("displayName").map(str::to_string))
                .unwrap_or_default();
            log.push(
                part,
                "table-removed",
                format!("table {display:?} overlaps another table or has no valid range; removed (its cells are kept)"),
            );
            pkg.remove(part);
            changed = true;
            continue;
        }
        let Some(doc) = pkg.doc_mut(part) else {
            continue;
        };
        if codes.contains("table-id-duplicate") {
            max_id += 1;
            let old = doc.attr("id").unwrap_or("").to_string();
            doc.set_attr("id", &max_id.to_string());
            log.push(
                part,
                "table-renumbered",
                format!("table id {old} → {max_id}"),
            );
            changed = true;
        }
        let current = doc
            .attr("displayName")
            .or(doc.attr("name"))
            .unwrap_or("")
            .to_string();
        let rename = codes.contains("table-name-duplicate")
            || codes.contains("table-name-invalid")
            || names.contains(&current.to_lowercase());
        if rename {
            let id = doc.attr("id").unwrap_or("1").to_string();
            let mut n = id.parse::<u32>().unwrap_or(1);
            let mut candidate = format!("Table{n}");
            while names.contains(&candidate.to_lowercase()) {
                n += 1;
                candidate = format!("Table{n}");
            }
            doc.set_attr("name", &candidate);
            doc.set_attr("displayName", &candidate);
            log.push(
                part,
                "table-renamed",
                format!("table {current:?} renamed to {candidate:?}; formulas that used the old name need updating"),
            );
            names.insert(candidate.to_lowercase());
            changed = true;
        } else {
            names.insert(current.to_lowercase());
        }
    }
    changed
}

/// Children whose repeats are merged into the first one rather than dropped.
const MERGEABLE: [&str; 6] = [
    "sheetData",
    "mergeCells",
    "hyperlinks",
    "dataValidations",
    "cols",
    "tableParts",
];

fn fix_worksheet(pkg: &mut Pkg, part: &str, counts: &Counts, log: &mut Log) -> bool {
    let (shared_count, xf_count) = (counts.shared, counts.xfs);
    let sheet_rel_ids: HashSet<String> = read_rels(pkg, part).into_iter().map(|r| r.id).collect();
    let Some(root) = pkg.doc_mut(part) else {
        return false;
    };
    let mut changed = false;
    let mut note = |code: &'static str, message: String| {
        log.push(part, code, message);
    };

    // Element order, repeats, sheetData.
    let children = std::mem::take(&mut root.children);
    let mut keyed: Vec<(usize, Node)> = Vec::new();
    let mut first_of: HashMap<usize, usize> = HashMap::new();
    let mut last_key = 0;
    let mut out_of_order = false;
    for node in children {
        match node {
            Node::Text(t) if t.trim().is_empty() => {}
            Node::El(el) => {
                let local = el.local().to_string();
                match validate::WORKSHEET_ORDER.iter().position(|n| *n == local) {
                    Some(position) => {
                        if local != "conditionalFormatting"
                            && let Some(&at) = first_of.get(&position)
                        {
                            if MERGEABLE.contains(&local.as_str()) {
                                if let Node::El(first) = &mut keyed[at].1 {
                                    first.children.extend(el.children);
                                }
                                note(
                                    "element-merged",
                                    format!("a second <{local}> was merged into the first"),
                                );
                            } else {
                                note("element-removed", format!("a second <{local}> was dropped"));
                            }
                            changed = true;
                            continue;
                        }
                        if position < last_key {
                            out_of_order = true;
                        }
                        last_key = position;
                        first_of.insert(position, keyed.len());
                        keyed.push((position, Node::El(el)));
                    }
                    None => keyed.push((last_key, Node::El(el))),
                }
            }
            other => keyed.push((last_key, other)),
        }
    }
    let data_position = validate::WORKSHEET_ORDER
        .iter()
        .position(|n| *n == "sheetData")
        .unwrap();
    if !first_of.contains_key(&data_position) {
        let name = root.sibling_name("sheetData");
        keyed.push((data_position, Node::El(El::new(&name))));
        note("element-added", "<sheetData> was missing".into());
        changed = true;
        out_of_order = true;
    }
    if out_of_order {
        keyed.sort_by_key(|(k, _)| *k);
        note(
            "elements-reordered",
            "worksheet elements put back in schema order".into(),
        );
        changed = true;
    }
    root.children = keyed.into_iter().map(|(_, n)| n).collect();

    // Rows and cells.
    let data = root.child_mut("sheetData").unwrap();
    let mut rows: Vec<(u32, El)> = Vec::new();
    let mut last_row = 0u32;
    let mut rows_unsorted = false;
    for node in std::mem::take(&mut data.children) {
        let Node::El(row) = node else { continue };
        if row.local() != "row" {
            note(
                "element-removed",
                format!("<{}> inside <sheetData> dropped", row.local()),
            );
            changed = true;
            continue;
        }
        let number = match row.attr("r") {
            Some(r) => match r.trim().parse::<u32>() {
                Ok(n) if (1..=validate::MAX_ROWS).contains(&n) => n,
                _ => {
                    note(
                        "row-removed",
                        format!("row r={r:?} is not a valid row number"),
                    );
                    changed = true;
                    continue;
                }
            },
            None => last_row + 1,
        };
        if number <= last_row {
            rows_unsorted = true;
        }
        last_row = number;
        rows.push((number, row));
    }
    if rows_unsorted {
        rows.sort_by_key(|(n, _)| *n);
        let mut merged: Vec<(u32, El)> = Vec::with_capacity(rows.len());
        for (n, row) in rows {
            match merged.last_mut() {
                Some((last, first)) if *last == n => {
                    first.children.extend(row.children);
                    note(
                        "rows-merged",
                        format!("two <row> elements for row {n} merged"),
                    );
                }
                _ => merged.push((n, row)),
            }
        }
        rows = merged;
        note("rows-sorted", "rows put in ascending order".into());
        changed = true;
    }
    for (number, row) in &mut rows {
        let number = *number;
        if row.attr("r") != Some(&number.to_string()) {
            row.set_attr("r", &number.to_string());
        }
        if let Some(s) = row.attr("s").map(str::to_string)
            && row
                .attr("customFormat")
                .is_some_and(|v| v == "1" || v == "true")
            && style_bad(&s, xf_count)
        {
            row.remove_attr("s");
            row.remove_attr("customFormat");
            note(
                "style-removed",
                format!("row {number}: cell format {s} does not exist"),
            );
            changed = true;
        }
        let mut cells: Vec<(u32, El)> = Vec::new();
        let mut others: Vec<Node> = Vec::new();
        let mut last_col = 0u32;
        let mut unsorted = false;
        for node in std::mem::take(&mut row.children) {
            let Node::El(mut cell) = node else { continue };
            if cell.local() != "c" {
                others.push(Node::El(cell));
                continue;
            }
            let col = match cell.attr("r").map(str::to_string) {
                Some(r) => match validate::parse_cell(&r) {
                    Some((cr, cc)) if (1..=validate::MAX_COLS).contains(&cc) => {
                        if cr != number {
                            let fixed = format!("{}{number}", column_letters(cc));
                            note(
                                "cell-moved",
                                format!("cell {r} was inside row {number}; now {fixed}"),
                            );
                            cell.set_attr("r", &fixed);
                            changed = true;
                        }
                        cc
                    }
                    _ => {
                        note(
                            "cell-removed",
                            format!("cell reference {r:?} in row {number} is not valid"),
                        );
                        changed = true;
                        continue;
                    }
                },
                None => last_col + 1,
            };
            if col > validate::MAX_COLS {
                note(
                    "cell-removed",
                    format!("a cell past the last column in row {number}"),
                );
                changed = true;
                continue;
            }
            if col <= last_col {
                unsorted = true;
            }
            last_col = col;
            if unsorted || cell.attr("r").is_none() {
                cell.set_attr("r", &format!("{}{number}", column_letters(col)));
            }
            changed |= fix_cell(&mut cell, shared_count, xf_count, &mut note);
            cells.push((col, cell));
        }
        if unsorted {
            cells.sort_by_key(|(c, _)| *c);
            let mut deduped: Vec<(u32, El)> = Vec::with_capacity(cells.len());
            for (c, cell) in cells {
                match deduped.last_mut() {
                    Some((last, slot)) if *last == c => {
                        note(
                            "cell-removed",
                            format!(
                                "two cells at {}{number}; the later one kept",
                                column_letters(c)
                            ),
                        );
                        *slot = cell;
                    }
                    _ => deduped.push((c, cell)),
                }
            }
            cells = deduped;
            note(
                "cells-sorted",
                format!("cells in row {number} put in column order"),
            );
            changed = true;
        }
        row.children = cells.into_iter().map(|(_, c)| Node::El(c)).collect();
        row.children.extend(others);
    }
    data.children = rows.into_iter().map(|(_, r)| Node::El(r)).collect();

    // Conditional-format rules whose differential format is missing keep
    // their condition but lose the formatting reference.
    for cf in root
        .elements_mut()
        .filter(|e| e.local() == "conditionalFormatting")
    {
        for rule in cf.elements_mut().filter(|e| e.local() == "cfRule") {
            if let Some(id) = rule.attr("dxfId").map(str::to_string)
                && id.parse::<usize>().map_or(true, |i| i >= counts.dxfs)
            {
                rule.remove_attr("dxfId");
                note(
                    "dxf-removed",
                    format!(
                        "a conditional format used differential format {id}, which does not exist"
                    ),
                );
                changed = true;
            }
        }
    }

    // Merged cells.
    if let Some(merges) = root.child_mut("mergeCells") {
        let mut rects: Vec<validate::Rect> = Vec::new();
        let before = merges.children.len();
        merges.children.retain(|node| {
            let Node::El(m) = node else { return false };
            if m.local() != "mergeCell" {
                return false;
            }
            let reference = m.attr("ref").unwrap_or("");
            match validate::parse_rect(reference) {
                Some(rect) if !rects.iter().any(|r| r.overlaps(&rect)) => {
                    rects.push(rect);
                    true
                }
                Some(_) => {
                    log.push(
                        part,
                        "merge-removed",
                        format!("merged range {reference} overlapped another"),
                    );
                    false
                }
                None => {
                    log.push(
                        part,
                        "merge-removed",
                        format!("merged range {reference:?} is not valid"),
                    );
                    false
                }
            }
        });
        if merges.children.len() != before || merges.attr("count") != Some(&rects.len().to_string())
        {
            changed = true;
            if merges.attr("count").is_some() {
                merges.set_attr("count", &rects.len().to_string());
            }
        }
    }
    let mut note = |code: &'static str, message: String| {
        log.push(part, code, message);
    };

    // Elements that refer to relationships the sheet does not have.
    let mut prefixes = HashSet::new();
    collect_rel_prefixes(root, &mut prefixes);
    let mut dropped: Vec<String> = Vec::new();
    drop_dangling(root, &prefixes, &sheet_rel_ids, &mut dropped);
    for what in &dropped {
        note(
            "element-removed",
            format!("{what} referred to a relationship the sheet does not have"),
        );
        changed = true;
    }
    for container in [
        "mergeCells",
        "tableParts",
        "hyperlinks",
        "oleObjects",
        "controls",
    ] {
        if let Some(el) = root.child_mut(container)
            && (container == "tableParts" || container == "mergeCells")
        {
            let count = el.elements().count().to_string();
            if el.attr("count").is_some_and(|c| c != count) {
                el.set_attr("count", &count);
                changed = true;
            }
        }
        if root
            .child(container)
            .is_some_and(|e| !e.has_element_children())
        {
            root.children
                .retain(|n| !matches!(n, Node::El(e) if e.local() == container));
            changed = true;
        }
    }
    changed
}

fn drop_dangling(
    el: &mut El,
    prefixes: &HashSet<String>,
    ids: &HashSet<String>,
    dropped: &mut Vec<String>,
) {
    el.children.retain(|node| {
        let Node::El(child) = node else { return true };
        for local in ["id", "embed", "link", "pict"] {
            if let Some(attr) = rel_attr_name(child, prefixes, local)
                && let Some(rid) = child.attr(&attr)
                && !rid.is_empty()
                && !ids.contains(rid)
            {
                dropped.push(format!("<{}> ({rid})", child.local()));
                return false;
            }
        }
        true
    });
    for child in el.elements_mut() {
        drop_dangling(child, prefixes, ids, dropped);
    }
}

fn style_bad(s: &str, xf_count: Option<usize>) -> bool {
    match (s.trim().parse::<usize>(), xf_count) {
        (Ok(index), Some(count)) => index >= count,
        (Ok(index), None) => index > 0,
        (Err(_), _) => true,
    }
}

fn set_inline_string(cell: &mut El, text: &str) {
    cell.set_attr("t", "inlineStr");
    cell.children
        .retain(|n| !matches!(n, Node::El(e) if matches!(e.local(), "v" | "is")));
    let mut is = El::new(&cell.sibling_name("is"));
    let mut t = El::new(&cell.sibling_name("t"));
    if text.starts_with(char::is_whitespace) || text.ends_with(char::is_whitespace) {
        t.set_attr("xml:space", "preserve");
    }
    t.children.push(Node::Text(text.to_string()));
    is.children.push(Node::El(t));
    cell.children.push(Node::El(is));
}

fn clear_value(cell: &mut El) {
    cell.remove_attr("t");
    cell.children
        .retain(|n| !matches!(n, Node::El(e) if e.local() == "v"));
}

fn fix_cell(
    cell: &mut El,
    shared_count: Option<usize>,
    xf_count: Option<usize>,
    note: &mut impl FnMut(&'static str, String),
) -> bool {
    let label = cell.attr("r").unwrap_or("?").to_string();
    let mut changed = false;
    if let Some(s) = cell.attr("s").map(str::to_string)
        && style_bad(&s, xf_count)
    {
        cell.remove_attr("s");
        note(
            "style-removed",
            format!("{label}: cell format {s} does not exist"),
        );
        changed = true;
    }
    let mut t = cell.attr("t").unwrap_or("n").to_string();
    if !matches!(
        t.as_str(),
        "n" | "s" | "b" | "e" | "str" | "inlineStr" | "d"
    ) {
        cell.remove_attr("t");
        note(
            "cell-type-fixed",
            format!("{label}: unknown type t={t:?} removed"),
        );
        t = "n".into();
        changed = true;
    }
    let value = cell.child("v").map(|v| v.text().trim().to_string());
    let has_formula = cell.child("f").is_some();
    let Some(v) = value else { return changed };
    match t.as_str() {
        "s" => match v.parse::<usize>() {
            Ok(index) => {
                let bad = match shared_count {
                    Some(count) => index >= count,
                    None => true,
                };
                if bad {
                    clear_value(cell);
                    note(
                        "value-cleared",
                        format!("{label}: shared string {index} does not exist; cell left blank"),
                    );
                    changed = true;
                }
            }
            Err(_) => {
                set_inline_string(cell, &v);
                note(
                    "value-fixed",
                    format!("{label}: t=\"s\" with text {v:?} kept as an inline string"),
                );
                changed = true;
            }
        },
        "n" => {
            if !v.is_empty() && v.parse::<f64>().map_or(true, |f| !f.is_finite()) {
                if has_formula {
                    clear_value(cell);
                    note(
                        "value-cleared",
                        format!(
                            "{label}: cached value {v:?} is not a number; Excel recalculates it"
                        ),
                    );
                } else {
                    set_inline_string(cell, &v);
                    note(
                        "value-fixed",
                        format!("{label}: non-numeric value {v:?} kept as text"),
                    );
                }
                changed = true;
            }
        }
        "b" if !matches!(v.as_str(), "0" | "1") => {
            let mapped = match v.to_ascii_lowercase().as_str() {
                "true" => Some("1"),
                "false" => Some("0"),
                _ => None,
            };
            match mapped {
                Some(m) => {
                    if let Some(el) = cell.child_mut("v") {
                        el.children = vec![Node::Text(m.into())];
                    }
                    note("value-fixed", format!("{label}: boolean {v:?} → {m}"));
                }
                None => {
                    clear_value(cell);
                    note(
                        "value-cleared",
                        format!("{label}: boolean value {v:?} is not 0 or 1"),
                    );
                }
            }
            changed = true;
        }
        _ => {}
    }
    changed
}

#[cfg(test)]
#[path = "repair_tests.rs"]
mod tests;
