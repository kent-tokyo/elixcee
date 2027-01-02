//! What a workbook package holds besides cells: conditional formats, data
//! validation, charts, images and the parts themselves, in a form two
//! workbooks can be compared by.

use std::collections::{BTreeMap, BTreeSet, HashMap};
use std::hash::{DefaultHasher, Hash, Hasher};
use std::io::Read;

use super::charts::resolve_part_target;
use super::workbook::workbook_rels_decls_with_ids;
use super::xml::{Ev, XmlIter, attr_get};
use crate::analysis::formula_shape;

/// Packages that unpack to more than this are not compared.
const MAX_BYTES: u64 = 256 * 1024 * 1024;

#[derive(Default)]
pub(crate) struct SheetFeatures {
    /// The sheet's name as written.
    pub name: String,
    /// Range list to the rules on it.
    pub conditional: BTreeMap<String, String>,
    pub validation: BTreeMap<String, String>,
    /// One digest per chart, without the data it caches.
    pub charts: Vec<u64>,
    pub images: Vec<u64>,
}

#[derive(Default)]
pub(crate) struct Features {
    /// By lower-case sheet name.
    pub sheets: BTreeMap<String, SheetFeatures>,
    pub parts: BTreeSet<String>,
}

fn digest(value: impl Hash) -> u64 {
    let mut hasher = DefaultHasher::new();
    value.hash(&mut hasher);
    hasher.finish()
}

/// Every `element` of `xml` written out the same way however the file spelled
/// it: attributes sorted, prefixes dropped. `rename` may replace an attribute.
/// Elements named in `omit` are left out with their content.
fn elements(
    xml: &str,
    element: &str,
    omit: &[&str],
    rename: &dyn Fn(&str, &str) -> Option<String>,
) -> Vec<String> {
    let local = |name: &str| name.rsplit(':').next().unwrap_or(name).to_string();
    let mut found = Vec::new();
    let mut out = String::new();
    let (mut depth, mut omitted) = (0usize, 0usize);
    let mut events = XmlIter::new(xml);
    while let Some(event) = events.next_ev() {
        match event {
            Ev::Open(tag, attrs) | Ev::SelfClose(tag, attrs)
                if depth == 0 && local(tag) != element =>
            {
                let _ = attrs;
            }
            Ev::Open(tag, ref attrs) | Ev::SelfClose(tag, ref attrs) => {
                let empty = matches!(event, Ev::SelfClose(..));
                let name = local(tag);
                if omitted > 0 || omit.contains(&name.as_str()) {
                    omitted += usize::from(!empty);
                    continue;
                }
                let mut sorted: Vec<String> = attrs
                    .iter()
                    .filter(|a| !a.name.starts_with("xmlns"))
                    .map(|a| {
                        let name = local(a.name);
                        let value = rename(&name, &a.value).unwrap_or_else(|| a.value.to_string());
                        format!(" {name}=\"{value}\"")
                    })
                    .collect();
                sorted.sort();
                out.push('<');
                out.push_str(&name);
                out.extend(sorted);
                if empty {
                    out.push_str("/>");
                    if depth == 0 {
                        found.push(std::mem::take(&mut out));
                    }
                } else {
                    out.push('>');
                    depth += 1;
                }
            }
            Ev::Close(_) if omitted > 0 => omitted -= 1,
            Ev::Close(tag) if depth > 0 => {
                out.push_str("</");
                out.push_str(&local(tag));
                out.push('>');
                depth -= 1;
                if depth == 0 {
                    found.push(std::mem::take(&mut out));
                }
            }
            Ev::Text(text) if depth > 0 && omitted == 0 && !text.trim().is_empty() => {
                out.push_str(&text);
            }
            _ => {}
        }
    }
    found
}

/// A rule with the references in its formulas blanked out.
pub(crate) fn without_references(rule: &str) -> String {
    let mut out = String::new();
    let mut rest = rule;
    // `<formula>` in the main rules, `<f>` in the `x14` ones.
    while let Some(start) = [rest.find("<formula"), rest.find("<f>")]
        .into_iter()
        .flatten()
        .min()
    {
        let Some(open) = rest[start..].find('>').map(|i| start + i + 1) else {
            break;
        };
        let closing = if rest[start..].starts_with("<f>") {
            "</f>"
        } else {
            "</formula"
        };
        let end = rest[open..].find(closing).map_or(open, |i| open + i);
        out.push_str(&rest[..open]);
        match formula_shape(&rest[open..end]) {
            Some(shape) => out.push_str(&shape),
            None => out.push_str(&rest[open..end]),
        }
        rest = &rest[end..];
    }
    out.push_str(rest);
    out
}

/// The value of `name` on the first tag of `element`.
fn first_attr(element: &str, name: &str) -> Option<String> {
    let mut events = XmlIter::new(element);
    match events.next_ev()? {
        Ev::Open(_, attrs) | Ev::SelfClose(_, attrs) => attr_get(&attrs, name).map(str::to_string),
        _ => None,
    }
}

/// The relationships of `part`: id to (type, target part).
fn relations(parts: &HashMap<String, Vec<u8>>, part: &str) -> Vec<(String, String, String)> {
    let (dir, file) = part.rsplit_once('/').unwrap_or(("", part));
    let rels = format!("{dir}/_rels/{file}.rels");
    let Some(xml) = parts.get(rels.trim_start_matches('/')) else {
        return Vec::new();
    };
    workbook_rels_decls_with_ids(&String::from_utf8_lossy(xml))
        .into_iter()
        .map(|(id, kind, target)| {
            let base = part.strip_suffix(file).unwrap_or_default();
            (id, kind, resolve_part_target(base, &target))
        })
        .collect()
}

/// `None` if `path` is not a readable OOXML package.
pub(crate) fn features(path: &str) -> Option<Features> {
    let file = std::fs::File::open(path).ok()?;
    let mut archive = zip::ZipArchive::new(std::io::BufReader::new(file)).ok()?;
    let mut parts: HashMap<String, Vec<u8>> = HashMap::new();
    let mut total = 0u64;
    for index in 0..archive.len() {
        let entry = archive.by_index(index).ok()?;
        if entry.is_dir() {
            continue;
        }
        let name = entry.name().ok()?.trim_start_matches('/').to_string();
        let mut bytes = Vec::new();
        entry
            .take(MAX_BYTES - total + 1)
            .read_to_end(&mut bytes)
            .ok()?;
        total += bytes.len() as u64;
        if total > MAX_BYTES {
            return None;
        }
        parts.insert(name, bytes);
    }
    let text = |name: &str| {
        parts
            .get(name)
            .map(|b| String::from_utf8_lossy(b).into_owned())
    };
    let workbook = text("xl/workbook.xml")?;
    let sheet_parts = relations(&parts, "xl/workbook.xml");
    let keep = |_: &str, _: &str| None;
    let formats: Vec<String> = text("xl/styles.xml")
        .and_then(|styles| elements(&styles, "dxfs", &[], &keep).pop())
        .map(|dxfs| {
            let inner = dxfs.strip_prefix("<dxfs").unwrap_or(&dxfs);
            let inner = inner.split_once('>').map_or("", |(_, rest)| rest);
            elements(inner, "dxf", &[], &keep)
        })
        .unwrap_or_default();
    // A rule names its format by position, which another file may not share.
    let format = |name: &str, value: &str| {
        (name == "dxfId")
            .then(|| formats.get(value.parse::<usize>().ok()?).cloned())
            .flatten()
    };
    let mut result = Features {
        parts: parts.keys().cloned().collect(),
        ..Features::default()
    };
    for sheet in elements(&workbook, "sheet", &[], &keep) {
        let (Some(name), Some(id)) = (first_attr(&sheet, "name"), first_attr(&sheet, "id")) else {
            continue;
        };
        let Some((_, _, part)) = sheet_parts.iter().find(|(i, _, _)| *i == id) else {
            continue;
        };
        let Some(xml) = text(part) else { continue };
        let mut features = SheetFeatures {
            name: name.clone(),
            ..SheetFeatures::default()
        };
        for block in elements(&xml, "conditionalFormatting", &["extLst"], &format) {
            let mut rules = block.split_once('>').map_or("", |(_, rest)| rest);
            rules = rules
                .strip_suffix("</conditionalFormatting>")
                .unwrap_or(rules);
            let mut rules = rules.to_string();
            let mut range = first_attr(&block, "sqref").unwrap_or_default();
            // The `x14` form in `extLst` names its range in a child element.
            if range.is_empty()
                && let Some(start) = rules.find("<sqref>")
                && let Some(end) = rules[start..].find("</sqref>")
            {
                range = rules[start + 7..start + end].to_string();
                rules.replace_range(start..start + end + 8, "");
            }
            features
                .conditional
                .entry(range)
                .or_default()
                .push_str(&rules);
        }
        for rule in elements(&xml, "dataValidation", &["extLst"], &keep) {
            let range = first_attr(&rule, "sqref").unwrap_or_default();
            let rule = rule.replacen(&format!(" sqref=\"{range}\""), "", 1);
            features.validation.insert(range, rule);
        }
        for (_, kind, drawing) in relations(&parts, part) {
            if !kind.ends_with("/drawing") {
                continue;
            }
            for (_, kind, target) in relations(&parts, &drawing) {
                if kind.ends_with("/image") {
                    features.images.extend(parts.get(&target).map(digest));
                } else if kind.ends_with("/chart") || kind.ends_with("/chartEx") {
                    features.charts.extend(text(&target).map(|chart| {
                        digest(elements(
                            &chart,
                            "chartSpace",
                            &["numCache", "strCache", "externalData", "printSettings"],
                            &keep,
                        ))
                    }));
                }
            }
        }
        features.charts.sort_unstable();
        features.images.sort_unstable();
        result.sheets.insert(name.to_lowercase(), features);
    }
    Some(result)
}
