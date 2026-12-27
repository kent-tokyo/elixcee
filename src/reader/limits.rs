//! Zip/XML safety limits and budgeted part reading.

use super::*;

/// Per-entry decompressed cap. Large worksheets need more room than the previous 64 MB
/// ceiling, but an explicit limit keeps malformed XML from turning one read into an
/// unbounded allocation.
pub(super) const ZIP_ENTRY_MAX_BYTES: u64 = 256 * 1024 * 1024;
pub(super) const ZIP_MAX_ENTRIES: usize = 10_000;
pub(super) const ZIP_MAX_TOTAL_BYTES: u64 = 1024 * 1024 * 1024;
pub(super) const ZIP_MAX_COMPRESSION_RATIO: u64 = 1_000;
pub(super) const XML_MAX_ELEMENTS: usize = 16_000_000;
pub(super) const XML_MAX_ATTRIBUTES: usize = 32_000_000;
pub(super) const XML_MAX_ATTRIBUTE_VALUE_BYTES: usize = 16 * 1024 * 1024;
pub(super) const XML_MAX_TEXT_NODE_BYTES: usize = 64 * 1024 * 1024;
pub(super) const XML_MAX_DEPTH: usize = 1_024;
pub(super) const WORKBOOK_MAX_SHEETS: usize = 4_096;
pub(super) const SHEET_MAX_CELLS: usize = 5_000_000;
pub(super) const SHEET_MAX_MERGES: usize = 1_000_000;
pub(super) const SHARED_STRINGS_MAX_COUNT: usize = 1_000_000;
pub(super) const SHARED_STRINGS_MAX_TOTAL_BYTES: usize = 256 * 1024 * 1024;
pub(super) const SHEET_MAX_TEXT_BYTES: usize = 1024 * 1024 * 1024;

/// Counts the shared-string text a sheet copies into its cells against
/// `ReadLimits::max_sheet_text_bytes`.
pub(crate) struct SheetTextBudget {
    pub(super) used: usize,
    pub(super) max: usize,
}

impl SheetTextBudget {
    pub(crate) fn new(limits: &ReadLimits) -> Self {
        Self {
            used: 0,
            max: limits.max_sheet_text_bytes,
        }
    }

    pub(crate) fn charge(&mut self, bytes: usize) -> Result<(), String> {
        self.used = self.used.saturating_add(bytes);
        if self.used > self.max {
            return Err(format!(
                "sheet text is too large: its cells repeat shared strings to more than {} bytes (max_sheet_text_bytes)",
                self.max
            ));
        }
        Ok(())
    }
}
pub(super) const DEFINED_NAMES_MAX_COUNT: usize = 100_000;
pub(super) const DEFINED_NAME_MAX_TEXT_BYTES: usize = 1024 * 1024;

pub(super) fn validate_workbook_model_count(sheet_count: usize) -> Result<(), String> {
    if sheet_count > WORKBOOK_MAX_SHEETS {
        return Err(format!(
            "workbook has too many sheets ({}; maximum is {})",
            sheet_count, WORKBOOK_MAX_SHEETS
        ));
    }
    Ok(())
}

#[cfg(test)]
pub(super) fn validate_shared_strings(strings: &[impl AsRef<str>]) -> Result<(), String> {
    validate_shared_strings_within(strings, &ReadLimits::default())
}

pub(super) fn validate_shared_strings_within(
    strings: &[impl AsRef<str>],
    limits: &ReadLimits,
) -> Result<(), String> {
    if strings.len() > limits.max_shared_strings {
        return Err(format!(
            "shared strings table is too large ({}; maximum is {})",
            strings.len(),
            limits.max_shared_strings
        ));
    }
    let total_bytes = strings.iter().try_fold(0usize, |total, value| {
        total.checked_add(value.as_ref().len())
    });
    let Some(total_bytes) = total_bytes else {
        return Err("shared strings size overflows usize".to_string());
    };
    if total_bytes > limits.max_shared_strings_bytes {
        return Err(format!(
            "shared strings table is too large ({} bytes; maximum is {} bytes)",
            total_bytes, limits.max_shared_strings_bytes
        ));
    }
    Ok(())
}

#[cfg(any(test, feature = "python", not(target_family = "wasm")))]
pub(super) fn validate_shared_string_refs(xml: &str, shared: &[Text]) -> Result<(), String> {
    let mut iter = XmlIter::new(xml);
    let mut cell_type: Option<String> = None;
    let mut in_value = false;
    let mut value = String::new();

    while let Some(ev) = iter.next_ev() {
        let is_self_close = matches!(&ev, Ev::SelfClose(_, _));
        match &ev {
            Ev::Open(tag, attrs) | Ev::SelfClose(tag, attrs) => {
                let local = tag.split(':').next_back().unwrap_or(tag);
                match local {
                    "c" => {
                        cell_type = attr_get(attrs, "t").map(str::to_string);
                    }
                    "v" => {
                        in_value = true;
                        value.clear();
                        if is_self_close && cell_type.as_deref() == Some("s") {
                            return Err("shared string cell has an invalid index".to_string());
                        }
                    }
                    _ => {}
                }
            }
            Ev::Close(tag) => {
                let local = tag.split(':').next_back().unwrap_or(tag);
                match local {
                    "v" => {
                        if in_value && cell_type.as_deref() == Some("s") {
                            let index = value
                                .trim()
                                .parse::<usize>()
                                .ok()
                                .filter(|&index| index < shared.len());
                            if index.is_none() {
                                return Err(
                                    "shared string cell refers to an invalid index".to_string()
                                );
                            }
                        }
                        in_value = false;
                    }
                    "c" => cell_type = None,
                    _ => {}
                }
            }
            Ev::Text(text) if in_value => value.push_str(text),
            Ev::Text(_) => {}
        }
    }
    Ok(())
}

#[cfg(test)]
pub(super) fn validate_sheet_model(
    sheet_name: &str,
    cell_count: usize,
    merged_range_count: usize,
) -> Result<(), String> {
    validate_sheet_model_within(
        sheet_name,
        cell_count,
        merged_range_count,
        &ReadLimits::default(),
    )
}

pub(super) fn validate_sheet_model_within(
    sheet_name: &str,
    cell_count: usize,
    merged_range_count: usize,
    limits: &ReadLimits,
) -> Result<(), String> {
    if cell_count > limits.max_sheet_cells {
        return Err(format!(
            "sheet has too many cells: {sheet_name} ({}; maximum is {})",
            cell_count, limits.max_sheet_cells
        ));
    }
    if merged_range_count > SHEET_MAX_MERGES {
        return Err(format!(
            "sheet has too many merged ranges: {sheet_name} ({}; maximum is {})",
            merged_range_count, SHEET_MAX_MERGES
        ));
    }
    Ok(())
}

#[cfg(test)]
pub(super) fn validate_zip_entry_metadata(
    name: &str,
    uncompressed: u64,
    compressed: u64,
    total_before: u64,
) -> Result<u64, String> {
    validate_zip_entry_metadata_within(
        name,
        uncompressed,
        compressed,
        total_before,
        &ReadLimits::default(),
    )
}

pub(super) fn validate_zip_entry_metadata_within(
    name: &str,
    uncompressed: u64,
    compressed: u64,
    total_before: u64,
    limits: &ReadLimits,
) -> Result<u64, String> {
    if name.starts_with('/')
        || name.starts_with('\\')
        || name.split('/').any(|part| part == "..")
        || name.contains('\0')
    {
        return Err(format!("ZIP entry has an unsafe path: {name}"));
    }
    if uncompressed > limits.max_zip_entry_bytes {
        return Err(format!(
            "ZIP entry is too large: {name} ({} bytes; maximum is {}; \
             raise ReadLimits::max_zip_entry_bytes to read it)",
            uncompressed, limits.max_zip_entry_bytes
        ));
    }
    let total_uncompressed = total_before
        .checked_add(uncompressed)
        .ok_or_else(|| "ZIP archive uncompressed size overflows u64".to_string())?;
    if total_uncompressed > limits.max_zip_total_bytes {
        return Err(format!(
            "ZIP archive expands beyond the maximum size ({} bytes; maximum is {})",
            total_uncompressed, limits.max_zip_total_bytes
        ));
    }
    if compressed > 0 && uncompressed / compressed > ZIP_MAX_COMPRESSION_RATIO {
        return Err(format!(
            "ZIP entry has an excessive compression ratio: {name} ({}:1; maximum is {}:1)",
            uncompressed / compressed,
            ZIP_MAX_COMPRESSION_RATIO
        ));
    }
    Ok(total_uncompressed)
}

pub(super) fn validate_zip_archive<R: Read + Seek>(
    archive: &mut ZipArchive<R>,
) -> Result<(), String> {
    let mut budget = ReadBudget::new(&ReadOptions::default())?;
    validate_zip_archive_with_budget(archive, &mut budget)
}

pub(super) fn validate_zip_archive_with_budget<R: Read + Seek>(
    archive: &mut ZipArchive<R>,
    budget: &mut ReadBudget,
) -> Result<(), String> {
    budget.check()?;
    if archive.len() > ZIP_MAX_ENTRIES {
        return Err(format!(
            "ZIP archive has too many entries ({}; maximum is {})",
            archive.len(),
            ZIP_MAX_ENTRIES
        ));
    }
    let mut total_uncompressed = 0u64;
    for i in 0..archive.len() {
        budget.check()?;
        let entry = archive.by_index(i).map_err(|e| e.to_string())?;
        let name = entry.name().map_err(|e| e.to_string())?;
        budget.charge(entry.size(), &name)?;
        total_uncompressed = validate_zip_entry_metadata_within(
            &name,
            entry.size(),
            entry.compressed_size(),
            total_uncompressed,
            &budget.limits,
        )?;
    }
    Ok(())
}

/// [`validate_zip_archive_with_budget`] for a caller that reads only `part`:
/// the entry count, paths and compression ratios of the whole archive are
/// checked, but only `part` is held to the size limits.
#[cfg(not(target_family = "wasm"))]
pub(super) fn validate_zip_listing<R: Read + Seek>(
    archive: &mut ZipArchive<R>,
    part: &str,
    budget: &ReadBudget,
) -> Result<(), String> {
    budget.check()?;
    if archive.len() > ZIP_MAX_ENTRIES {
        return Err(format!(
            "ZIP archive has too many entries ({}; maximum is {})",
            archive.len(),
            ZIP_MAX_ENTRIES
        ));
    }
    let unread = ReadLimits {
        max_zip_entry_bytes: u64::MAX,
        max_zip_total_bytes: u64::MAX,
        ..budget.limits
    };
    for i in 0..archive.len() {
        budget.check()?;
        let entry = archive.by_index(i).map_err(|e| e.to_string())?;
        let name = entry.name().map_err(|e| e.to_string())?;
        let limits = if name.eq_ignore_ascii_case(part) {
            &budget.limits
        } else {
            &unread
        };
        validate_zip_entry_metadata_within(
            &name,
            entry.size(),
            entry.compressed_size(),
            0,
            limits,
        )?;
    }
    Ok(())
}

pub(super) struct XmlBudgetValidator<'xml> {
    pub(super) name: String,
    pub(super) elements: usize,
    pub(super) attributes: usize,
    pub(super) max_elements: usize,
    pub(super) max_attributes: usize,
    pub(super) depth: usize,
    pub(super) open_tags: Vec<&'xml str>,
    pub(super) attribute_names: HashSet<&'xml str>,
    pub(super) root_seen: bool,
}

impl<'xml> XmlBudgetValidator<'xml> {
    pub(super) fn new(name: &str, xml: &str) -> Result<Self, String> {
        Self::within(name, xml, &ReadLimits::default())
    }

    pub(super) fn within(name: &str, xml: &str, limits: &ReadLimits) -> Result<Self, String> {
        validate_xml_preamble(name, xml)?;
        Ok(Self {
            name: name.to_string(),
            elements: 0,
            attributes: 0,
            max_elements: limits.max_xml_elements,
            max_attributes: limits.max_xml_attributes,
            depth: 0,
            open_tags: Vec::new(),
            attribute_names: HashSet::new(),
            root_seen: false,
        })
    }

    pub(super) fn observe(&mut self, event: &Ev<'xml>) -> Result<(), String> {
        match event {
            Ev::Open(tag, attrs) => self.observe_element(tag, attrs, true),
            Ev::SelfClose(tag, attrs) => self.observe_element(tag, attrs, false),
            Ev::Close(tag) => {
                self.depth = self.depth.checked_sub(1).ok_or_else(|| {
                    format!("XML document has an unmatched closing tag: {}", self.name)
                })?;
                let Some(open_tag) = self.open_tags.pop() else {
                    return Err(format!(
                        "XML document has an unmatched closing tag: {}",
                        self.name
                    ));
                };
                if open_tag != *tag {
                    return Err(format!(
                        "XML document has mismatched closing tag: {} (expected </{open_tag}>, got </{tag}>)",
                        self.name
                    ));
                }
                Ok(())
            }
            Ev::Text(text) => {
                if text.len() > XML_MAX_TEXT_NODE_BYTES {
                    return Err(format!(
                        "XML text node is too long: {} (maximum is {} bytes)",
                        self.name, XML_MAX_TEXT_NODE_BYTES
                    ));
                }
                // A UTF-8 byte-order mark before the declaration is not text.
                if self.depth == 0
                    && !text
                        .trim_matches(|c: char| c.is_whitespace() || c == '\u{feff}')
                        .is_empty()
                {
                    return Err(format!(
                        "XML document has non-whitespace text outside the root element: {}",
                        self.name
                    ));
                }
                Ok(())
            }
        }
    }

    pub(super) fn observe_element(
        &mut self,
        tag: &'xml str,
        attrs: &[Attr<'xml>],
        opens: bool,
    ) -> Result<(), String> {
        if self.depth == 0 && self.root_seen {
            return Err(format!(
                "XML document has multiple root elements: {}",
                self.name
            ));
        }
        if self.depth == 0 {
            self.root_seen = true;
        }
        self.elements = self
            .elements
            .checked_add(1)
            .ok_or_else(|| format!("XML document element count overflows: {}", self.name))?;
        if self.elements > self.max_elements {
            return Err(format!(
                "XML document has too many elements: {} (maximum is {})",
                self.name, self.max_elements
            ));
        }
        if opens {
            self.depth += 1;
            if self.depth > XML_MAX_DEPTH {
                return Err(format!(
                    "XML document is nested too deeply: {} (maximum is {})",
                    self.name, XML_MAX_DEPTH
                ));
            }
            self.open_tags.push(tag);
        }

        // Cell/row tags usually have at most a handful of attributes. Compare
        // those directly, keeping the hash set for larger lists so adversarial
        // input cannot turn duplicate detection into unbounded quadratic work.
        let small_attributes = attrs.len() <= 8;
        if !small_attributes {
            self.attribute_names.clear();
        }
        for (index, attr) in attrs.iter().enumerate() {
            let duplicate = if small_attributes {
                attrs[..index]
                    .iter()
                    .any(|previous| previous.name == attr.name)
            } else {
                !self.attribute_names.insert(attr.name)
            };
            if duplicate {
                return Err(format!(
                    "XML element has a duplicate attribute: {} ({tag})",
                    self.name
                ));
            }
            self.attributes = self
                .attributes
                .checked_add(1)
                .ok_or_else(|| format!("XML document attribute count overflows: {}", self.name))?;
            if self.attributes > self.max_attributes {
                return Err(format!(
                    "XML document has too many attributes: {} (maximum is {})",
                    self.name, self.max_attributes
                ));
            }
            if attr.value.len() > XML_MAX_ATTRIBUTE_VALUE_BYTES {
                return Err(format!(
                    "XML attribute value is too long: {} (maximum is {} bytes)",
                    self.name, XML_MAX_ATTRIBUTE_VALUE_BYTES
                ));
            }
        }
        Ok(())
    }

    pub(super) fn finish(self, malformed: bool) -> Result<(), String> {
        if malformed {
            return Err(format!("XML document has malformed syntax: {}", self.name));
        }
        if self.depth != 0 {
            return Err(format!("XML document has unclosed elements: {}", self.name));
        }
        if !self.root_seen {
            return Err(format!("XML document has no root element: {}", self.name));
        }
        Ok(())
    }
}

pub(super) fn validate_xml_preamble(name: &str, xml: &str) -> Result<(), String> {
    if xml
        .chars()
        .any(|c| c.is_control() && !matches!(c, '\t' | '\n' | '\r'))
    {
        return Err(format!(
            "XML document contains a forbidden control character: {name}"
        ));
    }
    // Both forbidden literals have the same case-independent ASCII prefix.
    // Search that prefix once instead of lowercasing windows at every byte in
    // two whole-document passes. Still inspect EVERY occurrence, even inside
    // comments/CDATA/attributes, preserving the conservative rejection policy.
    if xml.match_indices("<!").any(|(index, _)| {
        let tail = &xml.as_bytes()[index..];
        [b"<!doctype".as_slice(), b"<!entity".as_slice()]
            .iter()
            .any(|needle| {
                tail.get(..needle.len())
                    .is_some_and(|value| value.eq_ignore_ascii_case(needle))
            })
    }) {
        return Err(format!(
            "XML document uses a forbidden DTD or entity declaration: {name}"
        ));
    }
    Ok(())
}

#[cfg(test)]
pub(super) fn validate_xml_budget(name: &str, xml: &str) -> Result<(), String> {
    validate_xml_budget_within(name, xml, &ReadLimits::default())
}

pub(super) fn validate_xml_budget_within(
    name: &str,
    xml: &str,
    limits: &ReadLimits,
) -> Result<(), String> {
    let mut validator = XmlBudgetValidator::within(name, xml, limits)?;
    let mut iter = XmlIter::new(xml);
    while let Some(event) = iter.next_ev() {
        validator.observe(&event)?;
    }
    validator.finish(iter.malformed)
}

/// The archive's own name for the part `name`. OPC part names are
/// case-insensitive, and some Windows tools write `xl/worksheets/Sheet1.xml`
/// while the relationship says `worksheets/sheet1.xml`: an exact match wins,
/// otherwise the first entry equal to `name` ignoring ASCII case.
pub(crate) fn zip_part_name<R: Read + Seek>(archive: &ZipArchive<R>, name: &str) -> Option<String> {
    if archive.index_for_name(name).is_some() {
        return Some(name.to_string());
    }
    archive
        .file_names()
        .filter_map(Result::ok)
        .find(|candidate| candidate.eq_ignore_ascii_case(name))
        .map(|candidate| candidate.into_owned())
}

/// `archive.by_name(name)`, falling back to a case-insensitive match.
pub(super) fn zip_entry_by_part_name<'a, R: Read + Seek>(
    archive: &'a mut ZipArchive<R>,
    name: &str,
) -> Result<zip::read::ZipFile<'a, R>, String> {
    let actual = zip_part_name(archive, name).unwrap_or_else(|| name.to_string());
    archive
        .by_name(&actual)
        .map_err(|e| format!("{}: {}", name, e))
}

/// Read wrapper that makes a ZIP entry's decompression loop interruptible at
/// the underlying reader's byte/chunk boundary. ZIP itself cannot abort a
/// blocking filesystem read, but every subsequent read observes the shared
/// deadline and cancellation flag before and after decompression.
pub(super) struct BudgetedRead<'a, R> {
    pub(super) inner: R,
    pub(super) budget: &'a ReadBudget,
}

impl<R: Read> Read for BudgetedRead<'_, R> {
    fn read(&mut self, buffer: &mut [u8]) -> std::io::Result<usize> {
        self.budget.check().map_err(std::io::Error::other)?;
        let read = self.inner.read(buffer)?;
        self.budget.check().map_err(std::io::Error::other)?;
        Ok(read)
    }
}

pub(super) fn zip_read_text_with_budget<R: Read + Seek>(
    archive: &mut ZipArchive<R>,
    name: &str,
    budget: &ReadBudget,
) -> Result<String, String> {
    let s = zip_read_text_unvalidated_with_budget(archive, name, budget)?;
    validate_xml_budget_within(name, &s, &budget.limits)?;
    Ok(s)
}

/// Read UTF-8 XML with ZIP/deadline/cancellation limits but leave structural
/// validation to a parser that consumes the same event stream. Only worksheet
/// parsing uses this path; every other XML part keeps `zip_read_text_with_budget`.
pub(super) fn zip_read_text_unvalidated_with_budget<R: Read + Seek>(
    archive: &mut ZipArchive<R>,
    name: &str,
    budget: &ReadBudget,
) -> Result<String, String> {
    let entry = zip_entry_by_part_name(archive, name)?;
    // The declared size was already bounded by `validate_zip_archive*`
    // (per-entry cap and compression-ratio limit); reserving it up front
    // avoids repeatedly regrowing and copying a large worksheet buffer.
    let max_bytes = budget.limits.max_zip_entry_bytes;
    let mut bytes = Vec::with_capacity(entry.size().min(max_bytes) as usize);
    BudgetedRead {
        inner: entry.take(max_bytes),
        budget,
    }
    .read_to_end(&mut bytes)
    .map_err(|e| e.to_string())?;
    decode_xml_part(bytes)
}

/// Whether an XML part starts as UTF-16 (a byte order mark, or `<` stored as
/// two bytes). NUL bytes are valid UTF-8, so this is checked before UTF-8.
pub(crate) fn xml_looks_utf16(bytes: &[u8]) -> bool {
    bytes.starts_with(&[0xFF, 0xFE])
        || bytes.starts_with(&[0xFE, 0xFF])
        || bytes.starts_with(b"<\0")
        || bytes.starts_with(b"\0<")
}

/// The `encoding` named by the XML declaration at the start of `bytes`.
pub(crate) fn xml_declared_encoding(bytes: &[u8]) -> Option<&str> {
    let head = &bytes[..bytes.len().min(256)];
    let head = head.strip_prefix(b"\xEF\xBB\xBF").unwrap_or(head);
    if !head.starts_with(b"<?xml") {
        return None;
    }
    let end = head.windows(2).position(|w| w == b"?>")?;
    let decl = std::str::from_utf8(&head[..end]).ok()?;
    let at = decl.find("encoding")? + "encoding".len();
    let rest = decl[at..].trim_start().strip_prefix('=')?.trim_start();
    let quote = rest.chars().next().filter(|c| *c == '"' || *c == '\'')?;
    let rest = &rest[1..];
    Some(&rest[..rest.find(quote)?])
}

/// `xml` with the declaration's `encoding` changed to UTF-8, once the text
/// has been decoded from another encoding.
pub(super) fn relabel_xml_utf8(mut xml: String) -> String {
    if xml.starts_with("<?xml")
        && let Some(end) = xml.find("?>")
        && let Some(at) = xml[..end].find("encoding")
        && let Some(open) = xml[at..end].find(['"', '\''])
    {
        let open = at + open;
        let quote = xml.as_bytes()[open] as char;
        if let Some(close) = xml[open + 1..end].find(quote) {
            xml.replace_range(open + 1..open + 1 + close, "UTF-8");
        }
    }
    xml
}

/// Decode an XML part to text. Parts are UTF-8 in practice, which costs one
/// validation pass and no copy. XML 1.0 (and ECMA-376 Part 2) also allows
/// UTF-16, and a declaration may name a legacy encoding such as EUC-KR or
/// Shift_JIS (calamine #821); those are decoded here, and the declaration is
/// relabelled UTF-8 so the text can be written back as it is.
pub(crate) fn decode_xml_part(bytes: Vec<u8>) -> Result<String, String> {
    if xml_looks_utf16(&bytes) {
        let big_endian = bytes.starts_with(&[0xFE, 0xFF]) || bytes.starts_with(b"\0<");
        let body = match bytes.get(..2) {
            Some([0xFF, 0xFE] | [0xFE, 0xFF]) => &bytes[2..],
            _ => &bytes[..],
        };
        let units: Vec<u16> = body
            .as_chunks::<2>()
            .0
            .iter()
            .map(|b| {
                if big_endian {
                    u16::from_be_bytes(*b)
                } else {
                    u16::from_le_bytes(*b)
                }
            })
            .collect();
        let text = String::from_utf16(&units)
            .map_err(|_| "stream did not contain valid UTF-16".to_string())?;
        return Ok(relabel_xml_utf8(text));
    }
    match String::from_utf8(bytes) {
        Ok(mut text) => {
            strip_utf8_bom(&mut text);
            Ok(text)
        }
        Err(error) => decode_legacy_xml(error.into_bytes()),
    }
}

#[cfg(feature = "legacy-formats")]
pub(super) fn decode_legacy_xml(bytes: Vec<u8>) -> Result<String, String> {
    let Some(label) = xml_declared_encoding(&bytes) else {
        return Err("stream did not contain valid UTF-8".to_string());
    };
    let encoding = encoding_rs::Encoding::for_label(label.trim().as_bytes())
        .filter(|e| *e != encoding_rs::UTF_8)
        .ok_or_else(|| format!("stream did not contain valid UTF-8 (declared encoding {label})"))?;
    let (text, _, had_errors) = encoding.decode(&bytes);
    if had_errors {
        return Err(format!("stream is not valid {label}"));
    }
    Ok(relabel_xml_utf8(text.into_owned()))
}

#[cfg(not(feature = "legacy-formats"))]
pub(super) fn decode_legacy_xml(bytes: Vec<u8>) -> Result<String, String> {
    Err(match xml_declared_encoding(&bytes) {
        Some(label) => format!(
            "XML part is encoded as {label}; build elixcee with the `legacy-formats` feature to read it"
        ),
        None => "stream did not contain valid UTF-8".to_string(),
    })
}

/// Drop a leading UTF-8 byte order mark. Excel accepts XML parts that start
/// with one, and .NET writers (ClosedXML, EPPlus, the Open XML SDK) emit it.
pub(crate) fn strip_utf8_bom(s: &mut String) {
    if s.starts_with('\u{feff}') {
        s.drain(..'\u{feff}'.len_utf8());
    }
}

pub(crate) fn xlsx_shared_strings_for_stream(xml: &str) -> Vec<String> {
    xlsx_shared_strings(xml)
        .into_iter()
        .map(String::from)
        .collect()
}

/// Shared strings that carry more than their text -- furigana (`<rPh>`
/// readings) or rich-text runs (`<r>` with per-run fonts, bold, colors) --
/// keyed by their visible text, with the whole source `<si>` element as the
/// value. The writer reuses that element when it rebuilds the table, so
/// Japanese readings (used by `PHONETIC` and by Excel's sort) and run
/// formatting survive a save.
pub(crate) fn xlsx_phonetic_shared_strings(xml: &str) -> HashMap<String, String> {
    let mut out = HashMap::new();
    let mut rest = xml;
    while let Some(start) = find_si_start(rest) {
        let tail = &rest[start..];
        let Some(end) = tail.find("</si>") else {
            break;
        };
        let element = &tail[..end + "</si>".len()];
        rest = &tail[end + "</si>".len()..];
        if !element.contains("<rPh") && !element.contains("<r>") && !element.contains("<r ") {
            continue;
        }
        let text = xlsx_shared_strings(&format!("<sst>{element}</sst>"))
            .into_iter()
            .next()
            .unwrap_or_default();
        out.entry(text.into())
            .or_insert_with(|| element.to_string());
    }
    out
}

/// Byte offset of the next unprefixed `<si>` or `<si ...>` start tag.
pub(super) fn find_si_start(xml: &str) -> Option<usize> {
    let mut from = 0;
    while let Some(i) = xml[from..].find("<si") {
        let at = from + i;
        if matches!(
            xml.as_bytes().get(at + 3),
            Some(b'>' | b' ' | b'\t' | b'\n' | b'\r')
        ) {
            return Some(at);
        }
        from = at + 3;
    }
    None
}

// ── Raw ZIP passthrough (Milestone: safe round-trip) ───────────────────────────
