//! Minimal XML tokenizer and entity decoding.

use super::*;

#[derive(Debug)]
pub(super) struct Attr<'a> {
    pub(super) name: &'a str,
    pub(super) value: Cow<'a, str>,
}

#[derive(Debug)]
pub(super) enum Ev<'a> {
    Open(&'a str, Vec<Attr<'a>>),
    Close(&'a str),
    SelfClose(&'a str, Vec<Attr<'a>>),
    /// Raw, unescaped text preserved verbatim.
    Text(Cow<'a, str>),
}

pub(super) struct XmlIter<'a> {
    pub(super) s: &'a str,
    pub(super) malformed: bool,
    pub(super) recycled_attrs: Vec<Attr<'a>>,
}

impl<'a> XmlIter<'a> {
    pub(super) fn new(s: &'a str) -> Self {
        XmlIter {
            s,
            malformed: false,
            recycled_attrs: Vec::new(),
        }
    }

    pub(super) fn next_ev(&mut self) -> Option<Ev<'a>> {
        loop {
            if self.s.is_empty() {
                return None;
            }

            if !self.s.starts_with('<') {
                // Text node — preserve verbatim (trim happens at call site for leaf nodes)
                let end = self.s.find('<').unwrap_or(self.s.len());
                let raw = &self.s[..end];
                self.s = &self.s[end..];
                let text = xml_text_cow(raw);
                if text.is_empty() {
                    continue;
                }
                return Some(Ev::Text(text));
            }

            self.s = &self.s[1..]; // consume '<'

            // Closing tag
            if self.s.starts_with('/') {
                self.s = &self.s[1..];
                let Some(end) = self.s.find('>') else {
                    self.malformed = true;
                    self.s = "";
                    return None;
                };
                let name = self.s[..end].trim();
                self.s = &self.s[end + 1..];
                if name.is_empty() {
                    self.malformed = true;
                    return None;
                }
                return Some(Ev::Close(name));
            }

            // Comments and CDATA sections both start with `!`; only then are the
            // longer prefixes compared.
            if self.s.as_bytes().first() == Some(&b'!') {
                // Comment
                if self.s.starts_with("!--") {
                    let Some(end) = self.s.find("-->").map(|p| p + 3) else {
                        self.malformed = true;
                        self.s = "";
                        return None;
                    };
                    self.s = &self.s[end..];
                    continue;
                }

                // CDATA
                if self.s.starts_with("![CDATA[") {
                    self.s = &self.s[8..];
                    let Some(end) = self.s.find("]]>") else {
                        self.malformed = true;
                        self.s = "";
                        return None;
                    };
                    let text = xml_line_endings(&self.s[..end]);
                    self.s = &self.s[end + 3..];
                    if !text.is_empty() {
                        return Some(Ev::Text(text));
                    }
                    continue;
                }
            }

            // Processing instructions must use XML's `?>` terminator. Any other
            // declaration is rejected: DTD/entity declarations are forbidden,
            // and silently skipping an unknown `<!...>` construct would turn
            // malformed input into a partial document.
            if self.s.starts_with('?') {
                let Some(end) = self.s.find("?>").map(|p| p + 2) else {
                    self.malformed = true;
                    self.s = "";
                    return None;
                };
                self.s = &self.s[end..];
                continue;
            }
            if self.s.starts_with('!') {
                self.malformed = true;
                self.s = "";
                return None;
            }

            // Opening / self-closing tag
            let Some(tag_end) = find_tag_close(self.s) else {
                self.malformed = true;
                self.s = "";
                return None;
            };
            let tag_inner = self.s[..tag_end].trim_end();
            let self_close = tag_inner.ends_with('/');
            let tag_body = if self_close {
                tag_inner[..tag_inner.len() - 1].trim_end()
            } else {
                tag_inner
            };
            self.s = &self.s[(tag_end + 1).min(self.s.len())..];

            let name_end = tag_body
                .find(|c: char| c.is_ascii_whitespace())
                .unwrap_or(tag_body.len());
            let name = &tag_body[..name_end];
            let attrs = match parse_attrs_strict(
                &tag_body[name_end..],
                std::mem::take(&mut self.recycled_attrs),
            ) {
                Ok(attrs) if !name.is_empty() => attrs,
                _ => {
                    self.malformed = true;
                    return None;
                }
            };
            if self_close {
                return Some(Ev::SelfClose(name, attrs));
            }
            return Some(Ev::Open(name, attrs));
        }
    }

    /// Worksheet consumers return each fully processed event's storage. Names
    /// still borrow the immutable XML, while owned entity-expanded values are
    /// dropped on clear, exactly as when the event was previously dropped.
    pub(super) fn recycle_attributes(&mut self, event: Ev<'a>) {
        if let Ev::Open(_, mut attrs) | Ev::SelfClose(_, mut attrs) = event {
            attrs.clear();
            self.recycled_attrs = attrs;
        }
    }
}

/// Find the byte position of the unquoted `>` that closes the current tag body.
pub(super) fn find_tag_close(s: &str) -> Option<usize> {
    let mut in_quote = false;
    let mut qchar = b'"';
    // XML delimiters are ASCII; byte scanning preserves UTF-8 boundaries while
    // avoiding decoding every character in a quoted attribute value.
    for (i, &c) in s.as_bytes().iter().enumerate() {
        if in_quote {
            if c == qchar {
                in_quote = false;
            }
        } else {
            match c {
                b'"' | b'\'' => {
                    in_quote = true;
                    qchar = c;
                }
                b'>' => return Some(i),
                _ => {}
            }
        }
    }
    None
}

/// Parse ` name="value" ...` attribute string.
pub(super) fn parse_attrs(mut s: &str) -> Vec<Attr<'_>> {
    let mut attrs = vec![];
    loop {
        s = s.trim_start();
        if s.is_empty() {
            break;
        }
        let Some(eq) = s.find('=') else { break };
        let name = s[..eq].trim();
        if name.is_empty() {
            break;
        }
        s = s[eq + 1..].trim_start();
        let Some(quote) = s.chars().next() else { break };
        if quote != '"' && quote != '\'' {
            break;
        }
        s = &s[1..]; // skip opening quote
        let end = s.find(quote).unwrap_or(s.len());
        let value = xml_unescape_cow(&s[..end]);
        s = &s[(end + 1).min(s.len())..];
        attrs.push(Attr { name, value });
    }
    attrs
}

/// Parse and validate attributes in one pass. `XmlIter` uses this strict path so
/// malformed attributes cannot be silently truncated into a partial element.
/// Other targeted XML helpers intentionally retain the permissive `parse_attrs`.
pub(super) fn parse_attrs_strict<'a>(
    mut s: &'a str,
    mut attrs: Vec<Attr<'a>>,
) -> Result<Vec<Attr<'a>>, ()> {
    debug_assert!(attrs.is_empty());
    // Every delimiter is ASCII, and attributes are short: plain byte loops
    // beat the general `str` searchers here, and slicing at an ASCII byte
    // stays on a UTF-8 boundary.
    loop {
        s = trim_ascii_then_unicode_start(s);
        if s.is_empty() {
            return Ok(attrs);
        }
        let Some(eq) = s.bytes().position(|b| b == b'=') else {
            return Err(());
        };
        let name = s[..eq].trim_ascii_end();
        let name = if name.as_bytes().last().is_some_and(|b| !b.is_ascii()) {
            name.trim_end()
        } else {
            name
        };
        if name.is_empty()
            || name
                .bytes()
                .any(|b| b.is_ascii_whitespace() || b == b'<' || b == b'>')
        {
            return Err(());
        }
        s = trim_ascii_then_unicode_start(&s[eq + 1..]);
        let Some(&quote) = s.as_bytes().first() else {
            return Err(());
        };
        if quote != b'"' && quote != b'\'' {
            return Err(());
        }
        s = &s[1..];
        let mut end = None;
        for (index, b) in s.bytes().enumerate() {
            if b == quote {
                end = Some(index);
                break;
            }
            if b == b'<' {
                return Err(());
            }
        }
        let Some(end) = end else {
            return Err(());
        };
        attrs.push(Attr {
            name,
            value: xml_unescape_cow(&s[..end]),
        });
        s = &s[end + 1..];
    }
}

/// `str::trim_start` without decoding characters in the ordinary ASCII case.
fn trim_ascii_then_unicode_start(s: &str) -> &str {
    let s = s.trim_ascii_start();
    match s.as_bytes().first() {
        Some(&b) if !b.is_ascii() || b == 0x0B => s.trim_start(),
        _ => s,
    }
}

/// Whether `qualified` is `prefix:name` for the given `name`.
fn has_local_name(qualified: &str, name: &str) -> bool {
    qualified
        .strip_suffix(name)
        .is_some_and(|prefix| prefix.ends_with(':'))
}

pub(super) fn attr_get<'a>(attrs: &'a [Attr<'_>], name: &str) -> Option<&'a str> {
    attrs
        .iter()
        .find(|a| a.name == name || has_local_name(a.name, name))
        .map(|a| a.value.as_ref())
}

/// True when a named attribute is present and its value is a "true" xsd:boolean literal —
/// OOXML types attributes like `<row hidden="...">`/`<col hidden="...">` as xsd:boolean,
/// whose valid lexical space is BOTH "1"/"0" and "true"/"false" (not "1"/"0" only). A
/// hardcoded `== Some("1")` check missed real files: confirmed live that the oracle's own
/// writer emits `hidden="1"` for `<row>` but `hidden="true"` for `<col>` (an asymmetry in
/// the oracle's own writer, not a hypothetical) — so a "1"-only check silently never
/// recognized an oracle-written hidden column at all. Used for both `<row>` and `<col>`
/// so the two stay consistent rather than each hardcoding its own literal.
pub(super) fn attr_is_true(attrs: &[Attr<'_>], name: &str) -> bool {
    matches!(
        attr_get(attrs, name),
        Some("1") | Some("true") | Some("TRUE")
    )
}

// Longest real entity is a numeric ref like "&#x10FFFF;" (10 chars between
// '&' and ';') — bounding the ';' search to this window keeps a run of
// many unterminated '&' characters O(n) instead of O(n^2) (each `find`
// would otherwise rescan to the end of the string).
pub(super) const MAX_ENTITY_BODY_LEN: usize = 12;

/// XML 1.0 normalizes literal CR and CRLF before expanding character
/// references. An explicit `&#13;` still represents a carriage return.
pub(crate) fn xml_text_cow(s: &str) -> Cow<'_, str> {
    match xml_line_endings(s) {
        Cow::Borrowed(raw) => xml_unescape_cow(raw),
        Cow::Owned(normalized) => match xml_unescape_cow(&normalized) {
            Cow::Borrowed(_) => Cow::Owned(normalized),
            Cow::Owned(text) => Cow::Owned(text),
        },
    }
}

fn xml_line_endings(s: &str) -> Cow<'_, str> {
    let Some(first) = memchr::memchr(b'\r', s.as_bytes()) else {
        return Cow::Borrowed(s);
    };
    let mut normalized = String::with_capacity(s.len());
    normalized.push_str(&s[..first]);
    for tail in s[first + 1..].split('\r') {
        normalized.push('\n');
        normalized.push_str(tail.strip_prefix('\n').unwrap_or(tail));
    }
    Cow::Owned(normalized)
}

pub(super) fn xml_unescape_cow(s: &str) -> Cow<'_, str> {
    if memchr::memchr(b'&', s.as_bytes()).is_none() {
        return Cow::Borrowed(s);
    }
    // Single forward pass, each '&...;' consumed at most once — chained
    // .replace() calls (the previous implementation) double-unescape
    // input like the literal text "&amp;lt;", which must stay "&lt;", not
    // become "<": replacing "&amp;" first turns it into "&lt;", and the
    // very next replace pass then corrupts that into "<".
    let mut out = String::with_capacity(s.len());
    let mut rest = s;
    while let Some(amp) = rest.find('&') {
        out.push_str(&rest[..amp]);
        let after = &rest[amp + 1..];
        // MAX_ENTITY_BODY_LEN is a byte bound. Search the bounded window as
        // bytes so a multi-byte UTF-8 character cannot be split by a `&str`
        // slice. `;` is ASCII, so a position found here is always a valid
        // character boundary for the entity slice below.
        let window_end = after.len().min(MAX_ENTITY_BODY_LEN);
        let semi_pos = after.as_bytes()[..window_end]
            .iter()
            .position(|&byte| byte == b';');
        let decoded = semi_pos.and_then(|semi| {
            let entity = &after[..semi];
            let ch = match entity {
                "amp" => Some('&'),
                "lt" => Some('<'),
                "gt" => Some('>'),
                "quot" => Some('"'),
                "apos" => Some('\''),
                _ => entity.strip_prefix('#').and_then(|numeric| {
                    let code = if let Some(hex) = numeric
                        .strip_prefix('x')
                        .or_else(|| numeric.strip_prefix('X'))
                    {
                        u32::from_str_radix(hex, 16).ok()
                    } else {
                        numeric.parse::<u32>().ok()
                    };
                    code.and_then(char::from_u32)
                }),
            };
            ch.map(|c| (c, semi))
        });
        match decoded {
            Some((c, semi)) => {
                out.push(c);
                rest = &after[semi + 1..];
            }
            None => {
                // Not a recognized entity (or no ';' nearby) — keep the
                // '&' literal, matching the previous implementation's
                // tolerance for bare/unrecognized '&' in real-world input.
                out.push('&');
                rest = after;
            }
        }
    }
    out.push_str(rest);
    Cow::Owned(out)
}

pub(crate) fn xml_unescape(s: &str) -> String {
    xml_unescape_cow(s).into_owned()
}

// ── Helper: read a ZIP entry into a String ────────────────────────────────────
