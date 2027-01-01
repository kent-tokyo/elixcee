//! PivotTables and sparklines. The engine does not create these parts, so the
//! tools remember them and `save_workbook` adds them to the saved package.
//! A PivotTable's values are also written into its cells, and Excel rebuilds
//! it from the source range when the file is opened.

use std::io::{Read, Write};
use std::path::Path;

use elixcee::vm::{Variant, Vm};
use serde_json::{Map, Value, json};

use super::media::{attribute, relations, tags};
use super::{Server, ToolResult, prop, tool};
use crate::{ToolError, opt_str, parse_cell, parse_range, range_text, req_str, split_sheet};

const MAX_ITEMS: usize = 5_000;
const MAX_VALUES: usize = 16;
const MAX_SPARKLINES: u32 = 10_000;

const MAIN: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const RELS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const PACKAGE_RELS: &str = "http://schemas.openxmlformats.org/package/2006/relationships";

#[derive(Debug, Clone)]
pub(crate) struct Pivot {
    source_sheet: String,
    source_ref: String,
    headers: Vec<String>,
    row_field: usize,
    /// Items of the row field in display order.
    items: Vec<Item>,
    /// (column index, aggregate, caption)
    values: Vec<(usize, &'static str, String)>,
    target_sheet: String,
    location: String,
}

#[derive(Debug, Clone, PartialEq)]
enum Item {
    Number(f64),
    Text(String),
}

#[derive(Debug, Clone)]
pub(crate) struct Sparklines {
    sheet: String,
    kind: &'static str,
    color: String,
    /// (data range with sheet, cell)
    lines: Vec<(String, String)>,
}

/// What `save_workbook` still has to add to a saved package.
#[derive(Debug, Clone, Default)]
pub(crate) struct Extras {
    pivots: Vec<Pivot>,
    sparklines: Vec<Sparklines>,
}

impl Extras {
    pub(crate) fn is_empty(&self) -> bool {
        self.pivots.is_empty() && self.sparklines.is_empty()
    }
}

pub(super) fn definitions() -> Vec<Value> {
    vec![
        tool(
            "create_pivot_table",
            "Create a PivotTable",
            "Summarize a table by one column into a PivotTable. Its values are written to the \
             cells now; Excel refreshes it when the file is opened. It is added to .xlsx and \
             .xlsm files on save.",
            json!({
                "source": prop("string", "Data with a header row, e.g. \"Data!A1:D100\"."),
                "row_field": prop("string", "Header to group by."),
                "values": { "type": "array", "items": { "type": "object", "properties": { "column": { "type": "string" }, "agg": { "type": "string", "enum": ["sum", "count", "average", "min", "max"] } }, "required": ["column"] }, "description": "What to total (default agg sum)." },
                "target": prop("string", "Top-left cell, e.g. \"Summary!A1\". A missing sheet is added."),
            }),
            &["source", "row_field", "values", "target"],
            false,
        ),
        tool(
            "add_sparklines",
            "Add sparklines",
            "Draw a small chart in each cell of a column or row from the matching row or column \
             of a data range. Added to .xlsx and .xlsm files on save.",
            json!({
                "data": prop("string", "Data range, e.g. \"B2:M10\"."),
                "location": prop("string", "Cells for the sparklines: one column (one per data row) or one row (one per data column), e.g. \"N2:N10\"."),
                "type": { "type": "string", "enum": ["line", "column", "win_loss"] },
                "color": prop("string", "Like #376092."),
            }),
            &["data", "location"],
            false,
        ),
    ]
}

fn item_of(value: &Variant) -> Option<Item> {
    match value {
        Variant::Integer(i) => Some(Item::Number(*i as f64)),
        Variant::Float(f) => Some(Item::Number(*f)),
        Variant::Str(s) => Some(Item::Text(s.to_string())),
        Variant::Boolean(b) => Some(Item::Text(b.to_string().to_uppercase())),
        _ => None,
    }
}

fn cell_value(vm: &Vm, key: &str, pos: (u32, u32)) -> Variant {
    vm.get_sheet_cells(key)
        .and_then(|cells| cells.get(&pos))
        .map_or(Variant::Empty, |cell| cell.value.clone())
}

pub(super) fn create_pivot_table(server: &mut Server, args: &Map<String, Value>) -> ToolResult {
    let timeout = server.config.default_timeout_ms;
    let workbook = server.workbook_mut(args)?;
    let mut draft = workbook.vm.fork();
    draft.deadline = Some(std::time::Instant::now() + std::time::Duration::from_millis(timeout));
    let (key, range) = super::sheet_and_range(&draft, args, "source")?;
    let ((r1, c1), (r2, c2)) = parse_range(&range.ok_or("source is required")?)?;
    if r2 <= r1 {
        return Err("the source needs a header row and data".into());
    }
    let mut headers = Vec::new();
    for c in c1..=c2 {
        let name = match cell_value(&draft, &key, (r1, c)) {
            Variant::Str(s) if !s.trim().is_empty() => s.to_string(),
            _ => return Err("every source column needs a text header".into()),
        };
        if headers
            .iter()
            .any(|h: &String| h.eq_ignore_ascii_case(&name))
        {
            return Err(format!("the header '{name}' is used twice").into());
        }
        headers.push(name);
    }
    let column = |name: &str| -> Result<usize, ToolError> {
        headers
            .iter()
            .position(|h| h.eq_ignore_ascii_case(name))
            .ok_or_else(|| {
                format!("no column '{name}'; the headers are {}", headers.join(", ")).into()
            })
    };
    let row_field = column(req_str(args, "row_field")?)?;
    let Some(Value::Array(list)) = args.get("values") else {
        return Err("values must be a list".into());
    };
    if list.is_empty() || list.len() > MAX_VALUES {
        return Err("give 1 to 16 values".into());
    }
    let mut values = Vec::new();
    for entry in list {
        let entry = entry.as_object().ok_or("each value is an object")?;
        let index = column(req_str(entry, "column")?)?;
        let (agg, verb) = match opt_str(entry, "agg")?.unwrap_or("sum") {
            "sum" => ("sum", "Sum"),
            "count" => ("count", "Count"),
            "average" => ("average", "Average"),
            "min" => ("min", "Min"),
            "max" => ("max", "Max"),
            other => return Err(format!("unknown agg '{other}'").into()),
        };
        values.push((index, agg, format!("{verb} of {}", headers[index])));
    }

    // Collect the rows of each item.
    let mut items: Vec<(Item, Vec<u32>)> = Vec::new();
    let mut index = std::collections::HashMap::new();
    for r in r1 + 1..=r2 {
        if (c1..=c2).all(|c| matches!(cell_value(&draft, &key, (r, c)), Variant::Empty)) {
            continue;
        }
        let item = item_of(&cell_value(&draft, &key, (r, c1 + row_field as u32)))
            .ok_or_else(|| format!("row {r} has no value in the row field"))?;
        // Excel groups text without regard to case.
        let id = match &item {
            Item::Number(n) => format!("n{n}"),
            Item::Text(s) => format!("s{}", s.to_lowercase()),
        };
        let slot = *index.entry(id).or_insert_with(|| {
            items.push((item, Vec::new()));
            items.len() - 1
        });
        items[slot].1.push(r);
        if items.len() > MAX_ITEMS {
            return Err("the row field has more than 5000 different values".into());
        }
    }
    if items.is_empty() {
        return Err("the source has no data rows".into());
    }
    items.sort_by(|a, b| match (&a.0, &b.0) {
        (Item::Number(x), Item::Number(y)) => x.total_cmp(y),
        (Item::Number(_), Item::Text(_)) => std::cmp::Ordering::Less,
        (Item::Text(_), Item::Number(_)) => std::cmp::Ordering::Greater,
        (Item::Text(x), Item::Text(y)) => x.to_lowercase().cmp(&y.to_lowercase()),
    });

    let total = |rows: &[u32], col: usize, agg: &str| -> Variant {
        let cells = rows
            .iter()
            .map(|&r| cell_value(&draft, &key, (r, c1 + col as u32)));
        if agg == "count" {
            let n = cells.filter(|v| !matches!(v, Variant::Empty)).count();
            return Variant::Integer(n as i64);
        }
        let numbers: Vec<f64> = cells
            .filter_map(|v| match item_of(&v) {
                Some(Item::Number(n)) => Some(n),
                _ => None,
            })
            .collect();
        let sum: f64 = numbers.iter().sum();
        Variant::Float(match agg {
            "sum" => sum,
            "average" if !numbers.is_empty() => sum / numbers.len() as f64,
            "min" if !numbers.is_empty() => numbers.iter().copied().fold(f64::MAX, f64::min),
            "max" if !numbers.is_empty() => numbers.iter().copied().fold(f64::MIN, f64::max),
            _ => 0.0,
        })
    };
    let mut table: Vec<Vec<Variant>> = Vec::new();
    let mut header = vec![Variant::Str(headers[row_field].clone().into())];
    header.extend(values.iter().map(|v| Variant::Str(v.2.clone().into())));
    table.push(header);
    for (item, rows) in &items {
        let mut line = vec![match item {
            Item::Number(n) => Variant::Float(*n),
            Item::Text(s) => Variant::Str(s.clone().into()),
        }];
        line.extend(values.iter().map(|(c, agg, _)| total(rows, *c, agg)));
        table.push(line);
    }
    let all: Vec<u32> = items.iter().flat_map(|(_, rows)| rows.clone()).collect();
    let mut grand = vec![Variant::Str("Grand Total".to_string().into())];
    grand.extend(values.iter().map(|(c, agg, _)| total(&all, *c, agg)));
    table.push(grand);

    let (target_sheet, cell) = split_sheet(Some(req_str(args, "target")?), None);
    let cell = cell.ok_or("target is required")?;
    let (top, left) = parse_cell(&cell).ok_or_else(|| format!("'{cell}' is not a cell"))?;
    let target_key = match &target_sheet {
        Some(name) => {
            if draft.resolve_sheet_key(Some(name)).is_err() {
                draft.ensure_sheet_at(name, None);
            }
            draft.resolve_sheet_key(Some(name))?
        }
        None => draft.resolve_sheet_key(None)?,
    };
    let (height, width) = (table.len() as u32, table[0].len() as u32);
    let (bottom, right) = (top + height - 1, left + width - 1);
    if bottom > crate::MAX_ROW || right > crate::MAX_COL {
        return Err("the PivotTable runs past the edge of the sheet".into());
    }
    let occupied = (top..=bottom).any(|r| {
        (left..=right).any(|c| !matches!(cell_value(&draft, &target_key, (r, c)), Variant::Empty))
    });
    if occupied {
        return Err("the target area is not empty".into());
    }
    let active = std::mem::replace(&mut draft.active_sheet, target_key.clone());
    for (r, line) in table.into_iter().enumerate() {
        for (c, value) in line.into_iter().enumerate() {
            draft.set_cell_value(top + r as u32, left + c as u32, value)?;
        }
    }
    draft.active_sheet = active;
    draft.deadline = None;

    let source_sheet = crate::sheet_title(&draft, &key);
    let target_title = crate::sheet_title(&draft, &target_key);
    let location = range_text(top, left, bottom, right);
    let count = items.len();
    workbook.extras.pivots.push(Pivot {
        source_sheet,
        source_ref: range_text(r1, c1, r2, c2),
        headers,
        row_field,
        items: items.into_iter().map(|(item, _)| item).collect(),
        values,
        target_sheet: target_title.clone(),
        location: location.clone(),
    });
    workbook.vm = draft;
    Ok(json!({ "ok": true, "sheet": target_title, "range": location, "items": count }))
}

pub(super) fn add_sparklines(server: &mut Server, args: &Map<String, Value>) -> ToolResult {
    let kind = match opt_str(args, "type")?.unwrap_or("line") {
        "line" => "line",
        "column" => "column",
        "win_loss" => "stacked",
        other => return Err(format!("unknown type '{other}'").into()),
    };
    let color = super::argb(opt_str(args, "color")?.unwrap_or("#376092"))?;
    let workbook = server.workbook_mut(args)?;
    let vm = &workbook.vm;
    let (data_key, data) = super::sheet_and_range(vm, args, "data")?;
    let (key, location) = super::sheet_and_range(vm, args, "location")?;
    let ((dr1, dc1), (dr2, dc2)) = parse_range(&data.ok_or("data is required")?)?;
    let ((r1, c1), (r2, c2)) = parse_range(&location.ok_or("location is required")?)?;
    let data_title = crate::sheet_title(vm, &data_key).replace('\'', "''");
    let count = (r2 - r1 + 1).max(c2 - c1 + 1);
    let per_row = c1 == c2 && dr2 - dr1 + 1 == count;
    let per_column = r1 == r2 && dc2 - dc1 + 1 == count;
    if !per_row && !per_column {
        return Err(
            "location must be one column with a cell per data row, or one row with a \
             cell per data column"
                .into(),
        );
    }
    if count > MAX_SPARKLINES {
        return Err("too many sparklines at once".into());
    }
    let lines = (0..count)
        .map(|i| {
            let (range, cell) = if per_row {
                (
                    range_text(dr1 + i, dc1, dr1 + i, dc2),
                    range_text(r1 + i, c1, r1 + i, c1),
                )
            } else {
                (
                    range_text(dr1, dc1 + i, dr2, dc1 + i),
                    range_text(r1, c1 + i, r1, c1 + i),
                )
            };
            (format!("'{data_title}'!{range}"), cell)
        })
        .collect();
    let sheet = crate::sheet_title(vm, &key);
    workbook.extras.sparklines.push(Sparklines {
        sheet,
        kind,
        color,
        lines,
    });
    Ok(json!({ "ok": true, "sparklines": count }))
}

fn escape(text: &str) -> String {
    text.replace('&', "&amp;")
        .replace('<', "&lt;")
        .replace('>', "&gt;")
        .replace('"', "&quot;")
}

fn cache_xml(pivot: &Pivot) -> String {
    let mut fields = String::new();
    for (i, header) in pivot.headers.iter().enumerate() {
        fields.push_str(&format!(
            "<cacheField name=\"{}\" numFmtId=\"0\">",
            escape(header)
        ));
        if i == pivot.row_field {
            let numbers = pivot
                .items
                .iter()
                .filter(|item| matches!(item, Item::Number(_)))
                .count();
            let flags = if numbers == pivot.items.len() {
                " containsSemiMixedTypes=\"0\" containsString=\"0\" containsNumber=\"1\""
            } else if numbers > 0 {
                " containsMixedTypes=\"1\" containsNumber=\"1\""
            } else {
                ""
            };
            fields.push_str(&format!(
                "<sharedItems{flags} count=\"{}\">",
                pivot.items.len()
            ));
            for item in &pivot.items {
                match item {
                    Item::Number(n) => fields.push_str(&format!("<n v=\"{n}\"/>")),
                    Item::Text(s) => fields.push_str(&format!("<s v=\"{}\"/>", escape(s))),
                }
            }
            fields.push_str("</sharedItems>");
        } else {
            fields.push_str("<sharedItems/>");
        }
        fields.push_str("</cacheField>");
    }
    format!(
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\
         <pivotCacheDefinition xmlns=\"{MAIN}\" xmlns:r=\"{RELS}\" saveData=\"0\" refreshOnLoad=\"1\" \
         createdVersion=\"6\" refreshedVersion=\"6\" minRefreshableVersion=\"3\">\
         <cacheSource type=\"worksheet\"><worksheetSource ref=\"{}\" sheet=\"{}\"/></cacheSource>\
         <cacheFields count=\"{}\">{fields}</cacheFields></pivotCacheDefinition>",
        pivot.source_ref,
        escape(&pivot.source_sheet),
        pivot.headers.len(),
    )
}

fn table_xml(pivot: &Pivot, number: usize, cache_id: u32) -> String {
    let n = pivot.items.len();
    let mut fields = String::new();
    for i in 0..pivot.headers.len() {
        let data = pivot.values.iter().any(|v| v.0 == i);
        let data = if data { " dataField=\"1\"" } else { "" };
        if i == pivot.row_field {
            fields.push_str(&format!(
                "<pivotField axis=\"axisRow\"{data} showAll=\"0\"><items count=\"{}\">",
                n + 1
            ));
            for x in 0..n {
                fields.push_str(&format!("<item x=\"{x}\"/>"));
            }
            fields.push_str("<item t=\"default\"/></items></pivotField>");
        } else {
            fields.push_str(&format!("<pivotField{data} showAll=\"0\"/>"));
        }
    }
    let mut row_items = String::from("<i><x/></i>");
    for x in 1..n {
        row_items.push_str(&format!("<i><x v=\"{x}\"/></i>"));
    }
    row_items.push_str("<i t=\"grand\"><x/></i>");
    let m = pivot.values.len();
    let columns = if m > 1 {
        let mut items = String::from("<i><x/></i>");
        for x in 1..m {
            items.push_str(&format!("<i i=\"{x}\"><x v=\"{x}\"/></i>"));
        }
        format!(
            "<colFields count=\"1\"><field x=\"-2\"/></colFields><colItems count=\"{m}\">{items}</colItems>"
        )
    } else {
        "<colItems count=\"1\"><i/></colItems>".to_string()
    };
    let data: String = pivot
        .values
        .iter()
        .map(|(col, agg, caption)| {
            let subtotal = match *agg {
                "sum" => String::new(),
                other => format!(" subtotal=\"{other}\""),
            };
            format!(
                "<dataField name=\"{}\" fld=\"{col}\"{subtotal} baseField=\"0\" baseItem=\"0\"/>",
                escape(caption)
            )
        })
        .collect();
    format!(
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\
         <pivotTableDefinition xmlns=\"{MAIN}\" name=\"PivotTable{number}\" cacheId=\"{cache_id}\" \
         applyNumberFormats=\"0\" applyBorderFormats=\"0\" applyFontFormats=\"0\" \
         applyPatternFormats=\"0\" applyAlignmentFormats=\"0\" applyWidthHeightFormats=\"1\" \
         dataCaption=\"Values\" updatedVersion=\"6\" minRefreshableVersion=\"3\" useAutoFormatting=\"1\" \
         itemPrintTitles=\"1\" createdVersion=\"6\" indent=\"0\" outline=\"1\" outlineData=\"1\" \
         multipleFieldFilters=\"0\">\
         <location ref=\"{}\" firstHeaderRow=\"1\" firstDataRow=\"1\" firstDataCol=\"1\"/>\
         <pivotFields count=\"{}\">{fields}</pivotFields>\
         <rowFields count=\"1\"><field x=\"{}\"/></rowFields>\
         <rowItems count=\"{}\">{row_items}</rowItems>{columns}\
         <dataFields count=\"{m}\">{data}</dataFields>\
         <pivotTableStyleInfo name=\"PivotStyleLight16\" showRowHeaders=\"1\" showColHeaders=\"1\" \
         showRowStripes=\"0\" showColStripes=\"0\" showLastColumn=\"1\"/></pivotTableDefinition>",
        pivot.location,
        pivot.headers.len(),
        pivot.row_field,
        n + 1,
    )
}

fn sparkline_ext(groups: &[&Sparklines]) -> String {
    let mut xml = String::from(
        "<ext xmlns:x14=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main\" \
         uri=\"{05C60535-1F16-4fd2-B633-F4F36F0B64E0}\"><x14:sparklineGroups \
         xmlns:xm=\"http://schemas.microsoft.com/office/excel/2006/main\">",
    );
    for group in groups {
        let kind = match group.kind {
            "line" => String::new(),
            other => format!(" type=\"{other}\""),
        };
        xml.push_str(&format!(
            "<x14:sparklineGroup{kind} displayEmptyCellsAs=\"gap\"><x14:colorSeries rgb=\"{}\"/><x14:sparklines>",
            group.color
        ));
        for (data, cell) in &group.lines {
            xml.push_str(&format!(
                "<x14:sparkline><xm:f>{}</xm:f><xm:sqref>{cell}</xm:sqref></x14:sparkline>",
                escape(data)
            ));
        }
        xml.push_str("</x14:sparklines></x14:sparklineGroup>");
    }
    xml.push_str("</x14:sparklineGroups></ext>");
    xml
}

/// The package being rewritten: its parts, in order.
struct Package {
    parts: Vec<(String, Vec<u8>)>,
}

impl Package {
    fn read(path: &Path) -> Result<Package, ToolError> {
        let file = std::fs::File::open(path).map_err(|e| e.to_string())?;
        let mut zip = zip::ZipArchive::new(file).map_err(|e| e.to_string())?;
        let mut parts = Vec::new();
        for i in 0..zip.len() {
            let mut entry = zip.by_index(i).map_err(|e| e.to_string())?;
            let name = entry.name().map_err(|e| e.to_string())?.into_owned();
            let mut data = Vec::new();
            entry.read_to_end(&mut data).map_err(|e| e.to_string())?;
            parts.push((name, data));
        }
        Ok(Package { parts })
    }

    fn write(&self, path: &Path) -> Result<(), ToolError> {
        let file = std::fs::File::create(path).map_err(|e| e.to_string())?;
        let mut zip = zip::ZipWriter::new(file);
        let options = zip::write::SimpleFileOptions::default()
            .compression_method(zip::CompressionMethod::Deflated);
        for (name, data) in &self.parts {
            zip.start_file(name.as_str(), options)
                .map_err(|e| e.to_string())?;
            zip.write_all(data).map_err(|e| e.to_string())?;
        }
        zip.finish().map_err(|e| e.to_string())?;
        Ok(())
    }

    fn text(&self, name: &str) -> Option<String> {
        self.parts
            .iter()
            .find(|(n, _)| n == name)
            .map(|(_, d)| String::from_utf8_lossy(d).into_owned())
    }

    fn put(&mut self, name: &str, text: String) {
        match self.parts.iter_mut().find(|(n, _)| n == name) {
            Some(part) => part.1 = text.into_bytes(),
            None => self.parts.push((name.to_string(), text.into_bytes())),
        }
    }

    /// The first `{prefix}{n}.xml` that is free.
    fn free(&self, prefix: &str) -> (usize, String) {
        let mut n = 1;
        loop {
            let name = format!("{prefix}{n}.xml");
            if !self.parts.iter().any(|(p, _)| *p == name) {
                return (n, name);
            }
            n += 1;
        }
    }

    /// Add a relationship to the part `name`, returning its id.
    fn relate(&mut self, name: &str, kind: &str, target: &str) -> Result<String, ToolError> {
        let (dir, file) = name.rsplit_once('/').unwrap_or(("", name));
        let rels = format!("{dir}/_rels/{file}.rels");
        let mut xml = self.text(&rels).unwrap_or_else(|| {
            format!(
                "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\
                 <Relationships xmlns=\"{PACKAGE_RELS}\"></Relationships>"
            )
        });
        let used: Vec<String> = tags(&xml, "Relationship")
            .filter_map(|t| attribute(t, "Id"))
            .collect();
        let id = (1..)
            .map(|n| format!("rId{n}"))
            .find(|id| !used.contains(id))
            .ok_or("no free relationship id")?;
        let entry =
            format!("<Relationship Id=\"{id}\" Type=\"{RELS}/{kind}\" Target=\"{target}\"/>");
        insert_before(&mut xml, "</Relationships>", &entry)?;
        self.put(&rels, xml);
        Ok(id)
    }

    fn content_type(&mut self, part: &str, kind: &str) -> Result<(), ToolError> {
        let mut xml = self
            .text("[Content_Types].xml")
            .ok_or("the package has no content types")?;
        let entry = format!(
            "<Override PartName=\"/{part}\" \
             ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.{kind}+xml\"/>"
        );
        insert_before(&mut xml, "</Types>", &entry)?;
        self.put("[Content_Types].xml", xml);
        Ok(())
    }
}

fn insert_before(xml: &mut String, marker: &str, text: &str) -> Result<(), ToolError> {
    let at = xml
        .rfind(marker)
        .ok_or_else(|| format!("the package has no {marker}"))?;
    xml.insert_str(at, text);
    Ok(())
}

/// The worksheet part of a sheet title.
fn sheet_part(path: &Path, title: &str) -> Result<String, ToolError> {
    let file = std::fs::File::open(path).map_err(|e| e.to_string())?;
    let mut zip = zip::ZipArchive::new(file).map_err(|e| e.to_string())?;
    let sheets = relations(&mut zip, "xl/workbook.xml");
    let mut workbook = String::new();
    zip.by_name("xl/workbook.xml")
        .map_err(|e| e.to_string())?
        .read_to_string(&mut workbook)
        .map_err(|e| e.to_string())?;
    tags(&workbook, "sheet")
        .find(|t| attribute(t, "name").is_some_and(|n| n.eq_ignore_ascii_case(title)))
        .and_then(|t| attribute(t, "r:id"))
        .and_then(|id| sheets.get(&id).map(|(_, part)| part.clone()))
        .ok_or_else(|| format!("the saved file has no sheet '{title}'").into())
}

/// Add the remembered PivotTables and sparklines to the package at `path`.
pub(crate) fn apply(path: &Path, extras: &Extras) -> Result<(), ToolError> {
    if extras.is_empty() {
        return Ok(());
    }
    let extension = path
        .extension()
        .and_then(|e| e.to_str())
        .unwrap_or("")
        .to_ascii_lowercase();
    if !["xlsx", "xlsm"].contains(&extension.as_str()) {
        return Err("PivotTables and sparklines can be saved to .xlsx and .xlsm only".into());
    }
    let mut package = Package::read(path)?;
    for pivot in &extras.pivots {
        let sheet = sheet_part(path, &pivot.target_sheet)?;
        let mut workbook = package.text("xl/workbook.xml").ok_or("no workbook part")?;
        let cache_id = tags(&workbook, "pivotCache")
            .filter_map(|t| attribute(t, "cacheId")?.parse::<u32>().ok())
            .max()
            .map_or(1, |n| n + 1);
        let (_, cache_part) = package.free("xl/pivotCache/pivotCacheDefinition");
        let (number, table_part) = package.free("xl/pivotTables/pivotTable");
        package.put(&cache_part, cache_xml(pivot));
        package.put(&table_part, table_xml(pivot, number, cache_id));
        let cache_file = cache_part.trim_start_matches("xl/");
        let id = package.relate("xl/workbook.xml", "pivotCacheDefinition", cache_file)?;
        package.relate(
            &table_part,
            "pivotCacheDefinition",
            &format!("../{cache_file}"),
        )?;
        package.relate(
            &sheet,
            "pivotTable",
            &format!("../{}", table_part.trim_start_matches("xl/")),
        )?;
        package.content_type(&cache_part, "pivotCacheDefinition")?;
        package.content_type(&table_part, "pivotTable")?;
        let entry = format!("<pivotCache cacheId=\"{cache_id}\" r:id=\"{id}\"/>");
        if workbook.contains("</pivotCaches>") {
            insert_before(&mut workbook, "</pivotCaches>", &entry)?;
        } else {
            // pivotCaches follows these elements of CT_Workbook.
            let after = [
                "</customWorkbookViews>",
                "<oleSize",
                "<calcPr",
                "</definedNames>",
                "</externalReferences>",
                "</functionGroups>",
                "</sheets>",
            ];
            let at = after
                .iter()
                .find_map(|marker| {
                    let start = workbook.find(marker)?;
                    let end = if marker.starts_with("</") {
                        start + marker.len()
                    } else {
                        start + workbook[start..].find('>')? + 1
                    };
                    Some(end)
                })
                .ok_or("the workbook part has no sheets")?;
            workbook.insert_str(at, &format!("<pivotCaches>{entry}</pivotCaches>"));
        }
        package.put("xl/workbook.xml", workbook);
    }
    let mut titles: Vec<&str> = extras.sparklines.iter().map(|s| s.sheet.as_str()).collect();
    titles.dedup();
    for title in titles {
        let groups: Vec<&Sparklines> = extras
            .sparklines
            .iter()
            .filter(|s| s.sheet == title)
            .collect();
        let part = sheet_part(path, title)?;
        let mut xml = package.text(&part).ok_or("no worksheet part")?;
        let ext = sparkline_ext(&groups);
        if xml.contains("</extLst>") {
            insert_before(&mut xml, "</extLst>", &ext)?;
        } else {
            insert_before(&mut xml, "</worksheet>", &format!("<extLst>{ext}</extLst>"))?;
        }
        package.put(&part, xml);
    }
    package.write(path)
}
