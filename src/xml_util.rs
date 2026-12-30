//! XML escaping.

pub(crate) fn xml_escape(s: &str) -> String {
    let escaped = s
        .replace('&', "&amp;")
        .replace('<', "&lt;")
        .replace('>', "&gt;")
        .replace('"', "&quot;")
        .replace('\'', "&apos;");
    encode_xstring(&escaped)
}

/// `xml_escape` for a free-text attribute value (tooltips, data-validation
/// messages): also writes tab and line feed as character references, because
/// an XML parser turns a raw tab or line break inside an attribute into a
/// space (attribute-value normalization), and Excel would show one line.
pub(crate) fn xml_attr_text_escape(s: &str) -> String {
    let escaped = xml_escape(s);
    if !escaped.contains(['\n', '\t']) {
        return escaped;
    }
    escaped.replace('\n', "&#10;").replace('\t', "&#9;")
}

/// Whether `ch` has to be written as an `_xHHHH_` escape: control characters
/// other than tab, line feed and carriage return, and the two noncharacters
/// U+FFFE and U+FFFF, none of which XML 1.0 allows in a document.
pub(super) fn needs_xstring_escape(ch: char) -> bool {
    ((ch as u32) < 0x20 && !matches!(ch, '\t' | '\n' | '\r'))
        || matches!(ch, '\u{FFFE}' | '\u{FFFF}')
}

/// Writes characters XML 1.0 cannot carry (control characters other than
/// tab, line feed and carriage return, U+FFFE and U+FFFF) as OOXML `_xHHHH_`
/// escapes, as Excel does, and protects a literal `_xHHHH_` in the text as
/// `_x005F_xHHHH_` so a reader does not decode it. A carriage return is
/// written as `&#13;`: XML parsers turn a raw one into a line feed (line-end
/// normalization), so another reader would see `\n` instead of `\r`.
pub(super) fn encode_xstring(s: &str) -> String {
    let needs_escape = s.chars().any(|c| c == '\r' || needs_xstring_escape(c));
    if !needs_escape && !s.contains("_x") {
        return s.to_string();
    }
    let bytes = s.as_bytes();
    let mut out = String::with_capacity(s.len() + 8);
    for (i, ch) in s.char_indices() {
        if ch == '\r' {
            out.push_str("&#13;");
        } else if needs_xstring_escape(ch) {
            out.push_str(&format!("_x{:04X}_", ch as u32));
        } else if ch == '_'
            && i + 7 <= s.len()
            && bytes[i + 1] == b'x'
            && bytes[i + 2..i + 6].iter().all(u8::is_ascii_hexdigit)
            // The seventh character is written as `_` if it is one, or if it
            // is itself about to be escaped.
            && s[i + 6..]
                .chars()
                .next()
                .is_some_and(|next| next == '_' || needs_xstring_escape(next))
        {
            out.push_str("_x005F_");
        } else {
            out.push(ch);
        }
    }
    out
}

// ── Module ────────────────────────────────────────────────────────────────────

#[cfg(test)]
mod xstring_tests {
    use super::encode_xstring;
    use crate::reader::decode_xstring;

    /// `formal/lean/XString.lean` proves that its model reads every text back;
    /// this holds the writer to the model.
    #[test]
    fn escaping_matches_the_lean_model() {
        let text = |points: &str| {
            points
                .split_whitespace()
                .map(|p| char::from_u32(p.parse().unwrap()).unwrap())
                .collect::<String>()
        };
        let mut rows = 0;
        for line in include_str!("xstring_table.tsv").lines() {
            let (input, encoded) = line.split_once('\t').unwrap();
            let (input, encoded) = (text(input), text(encoded));
            let written = encode_xstring(&input).replace("&#13;", "\r");
            assert_eq!(written, encoded, "writing {input:?}");
            assert_eq!(decode_xstring(&encoded), input, "reading {encoded:?}");
            rows += 1;
        }
        assert_eq!(rows, 560);
    }
}
