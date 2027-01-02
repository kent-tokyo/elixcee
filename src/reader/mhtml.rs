//! MHTML (`.mht`/`.mhtml`), Excel's "Single File Web Page": a MIME
//! multipart message whose HTML parts hold one table per sheet.

use super::source::Source;
use super::*;

/// The header fields of a message or part, and where its body starts.
fn headers(text: &str) -> (HashMap<String, String>, &str) {
    let mut fields: HashMap<String, String> = HashMap::new();
    let mut last = String::new();
    let mut rest = text;
    while !rest.is_empty() {
        let (line, after) = rest.split_once('\n').unwrap_or((rest, ""));
        rest = after;
        let line = line.trim_end_matches('\r');
        if line.is_empty() {
            break;
        }
        if line.starts_with([' ', '\t']) {
            // A folded line continues the field above.
            if let Some(value) = fields.get_mut(&last) {
                value.push(' ');
                value.push_str(line.trim());
            }
        } else if let Some((name, value)) = line.split_once(':') {
            last = name.trim().to_ascii_lowercase();
            fields.insert(last.clone(), value.trim().to_string());
        }
    }
    (fields, rest)
}

/// A `name=value` or `name="value"` parameter of a header field.
fn parameter(field: &str, name: &str) -> Option<String> {
    field.split(';').skip(1).find_map(|part| {
        let (key, value) = part.split_once('=')?;
        key.trim()
            .eq_ignore_ascii_case(name)
            .then(|| value.trim().trim_matches('"').to_string())
    })
}

fn quoted_printable(body: &str) -> Vec<u8> {
    let bytes = body.as_bytes();
    let mut out = Vec::with_capacity(bytes.len());
    let mut at = 0;
    while at < bytes.len() {
        if bytes[at] != b'=' {
            out.push(bytes[at]);
            at += 1;
            continue;
        }
        let hex = |b: Option<&u8>| b.and_then(|&b| char::from(b).to_digit(16));
        if let (Some(high), Some(low)) = (hex(bytes.get(at + 1)), hex(bytes.get(at + 2))) {
            out.push((high * 16 + low) as u8);
            at += 3;
        } else if bytes.get(at + 1) == Some(&b'\n') {
            at += 2; // a soft line break
        } else if bytes.get(at + 1) == Some(&b'\r') && bytes.get(at + 2) == Some(&b'\n') {
            at += 3;
        } else {
            out.push(b'=');
            at += 1;
        }
    }
    out
}

fn base64(body: &str) -> Vec<u8> {
    let mut out = Vec::with_capacity(body.len() / 4 * 3);
    let (mut bits, mut count) = (0u32, 0);
    for byte in body.bytes() {
        let value = match byte {
            b'A'..=b'Z' => byte - b'A',
            b'a'..=b'z' => byte - b'a' + 26,
            b'0'..=b'9' => byte - b'0' + 52,
            b'+' => 62,
            b'/' => 63,
            _ => continue,
        };
        bits = bits << 6 | u32::from(value);
        count += 6;
        if count >= 8 {
            count -= 8;
            out.push((bits >> count) as u8);
        }
    }
    out
}

struct Part<'a> {
    fields: HashMap<String, String>,
    body: &'a str,
}

/// The parts between the lines `--boundary`.
fn parts<'a>(body: &'a str, boundary: &str) -> Vec<Part<'a>> {
    let marker = format!("--{boundary}");
    let mut found = Vec::new();
    for chunk in body.split(marker.as_str()).skip(1) {
        // `--boundary--` closes the message.
        if chunk.starts_with("--") {
            break;
        }
        let chunk = chunk
            .strip_prefix("\r\n")
            .or_else(|| chunk.strip_prefix('\n'))
            .unwrap_or(chunk);
        let (fields, body) = headers(chunk);
        found.push(Part { fields, body });
    }
    found
}

/// The sheet names Excel records in the page's `<x:ExcelWorksheet>` blocks.
fn worksheet_names(html: &str) -> Vec<String> {
    html.split("<x:ExcelWorksheet>")
        .skip(1)
        .filter_map(|block| {
            let name = block.split_once("<x:Name>")?.1.split_once("</x:Name>")?.0;
            Some(xml_unescape_cow(name.trim()).into_owned())
        })
        .collect()
}

pub(super) fn read_mhtml(
    source: &Source<'_>,
    options: &ReadOptions,
) -> Result<Vec<WorkbookSheet>, String> {
    let mut budget = ReadBudget::new(options)?;
    let path = &source.to_string();
    let bytes = source.read_all(&mut budget)?;
    // The message itself is ASCII; each part names its own encoding.
    let message = String::from_utf8_lossy(&bytes);
    let (fields, body) = headers(&message);
    let boundary = fields
        .get("content-type")
        .and_then(|value| parameter(value, "boundary"));
    let parts = match &boundary {
        Some(boundary) => parts(body, boundary),
        None => vec![Part { fields, body }],
    };

    let mut names = Vec::new();
    let mut tables = Vec::new();
    for part in parts {
        budget.check()?;
        let kind = part.fields.get("content-type").map(String::as_str);
        if !kind.is_some_and(|k| k.to_ascii_lowercase().starts_with("text/html")) {
            continue;
        }
        let encoding = part
            .fields
            .get("content-transfer-encoding")
            .map(|e| e.to_ascii_lowercase());
        let data = match encoding.as_deref() {
            Some("quoted-printable") => quoted_printable(part.body),
            Some("base64") => base64(part.body),
            _ => part.body.as_bytes().to_vec(),
        };
        let charset = kind
            .and_then(|k| parameter(k, "charset"))
            .or_else(|| foreign::html_charset(&String::from_utf8_lossy(&data)));
        let html = foreign::decode_text(path, &data, charset.as_deref())?;
        if names.is_empty() {
            names = worksheet_names(&html);
        }
        // Excel's row of sheet tabs is itself a table.
        let location = part.fields.get("content-location");
        if location.is_some_and(|l| l.to_ascii_lowercase().ends_with("tabstrip.htm")) {
            continue;
        }
        let (cells, merges) = foreign::parse_html_tables(&html, &budget)?;
        if !cells.is_empty() {
            tables.push((cells, merges));
        }
    }
    if tables.is_empty() {
        return Err(format!("{path}: the web archive holds no table"));
    }
    validate_workbook_model_count(tables.len())?;
    let single = tables.len() == 1;
    let mut sheets = Vec::with_capacity(tables.len());
    for (n, (cells, merges)) in tables.into_iter().enumerate() {
        let name = match names.get(n) {
            Some(name) if !name.is_empty() => name.clone(),
            _ if single => source.sheet_name(),
            _ => format!("Sheet{}", n + 1),
        };
        validate_sheet_model_within(&name, cells.len(), merges.len(), &budget.limits)?;
        sheets.push(foreign::plain_sheet(name, cells, merges, HashMap::new()));
    }
    Ok(sheets)
}
