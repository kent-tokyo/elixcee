//! `writeWorkbook`: a SheetJS-shaped `WorkBook` object to `.xlsx`/`.xlsm` bytes.
//!
//! The input is whatever a JavaScript caller built, so every property is read
//! with JavaScript's own conversions, and unusable metadata (charts, tables,
//! validations) is left out instead of failing the write. Cells use inline
//! strings, which this package's reader and Excel both accept.

use crate::js_num;
use crate::js_value::{
    Cell, Result, array, coalesce, error, get, integer, is_nullish, items, number, range_error,
    text, text_or, text_or_empty,
};
use crate::zip_writer::{Entry, zip};
use js_sys::{ArrayBuffer, Date, Object, Uint8Array};
use std::collections::HashMap;
use std::fmt::Write;
use wasm_bindgen::{JsCast, prelude::*};

const UNSUPPORTED_CELL: &str = "ELIXCEE_UNSUPPORTED_CELL_TYPE";
const UNSUPPORTED_SHAPE: &str = "ELIXCEE_UNSUPPORTED_SHEET_SHAPE";
const RANGE_TOO_LARGE: &str = "ELIXCEE_RANGE_TOO_LARGE";
/// As in `range-guard.cjs`, which the other worksheet functions use.
const MAX_RANGE_CELLS: f64 = 5_000_000.0;

/// Zero-based column XFD.
const MAX_COLUMN: f64 = 16_383.0;

const XML: &str = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n";
const MAIN_NS: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const REL_NS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const PACKAGE_NS: &str = "http://schemas.openxmlformats.org/package/2006";

// ---- text ----

/// Escape text; control characters that XML 1.0 forbids are dropped.
fn push_escaped(out: &mut String, text: &str, attribute: bool) {
    let mut start = 0;
    for (i, byte) in text.bytes().enumerate() {
        let replacement = match byte {
            b'&' => "&amp;",
            b'<' => "&lt;",
            b'>' => "&gt;",
            b'"' if attribute => "&quot;",
            0..=8 | 0x0b | 0x0c | 0x0e..=0x1f => "",
            _ => continue,
        };
        out.push_str(&text[start..i]);
        out.push_str(replacement);
        start = i + 1;
    }
    out.push_str(&text[start..]);
}

fn esc(text: &str) -> String {
    let mut out = String::with_capacity(text.len());
    push_escaped(&mut out, text, false);
    out
}

fn attr(text: &str) -> String {
    let mut out = String::with_capacity(text.len());
    push_escaped(&mut out, text, true);
    out
}

/// An ASCII identifier: a first character, then up to `max - 1` more.
fn is_identifier(text: &str, first: &str, rest: &str, max: usize) -> bool {
    let mut bytes = text.bytes();
    let allowed = |b: u8, extra: &str| extra.as_bytes().contains(&b);
    text.len() <= max
        && bytes
            .next()
            .is_some_and(|b| b.is_ascii_alphabetic() || allowed(b, first))
        && bytes.all(|b| b.is_ascii_alphanumeric() || allowed(b, rest))
}

/// Letters followed by digits, such as `A1`.
fn is_cell_like(text: &str, letter: fn(&u8) -> bool) -> bool {
    let letters = text.bytes().take_while(letter).count();
    letters > 0 && letters < text.len() && text.as_bytes()[letters..].iter().all(u8::is_ascii_digit)
}

// ---- references ----

/// Zero-based cell position. `f64` because callers pass plain JS numbers.
#[derive(Clone, Copy)]
struct Pos {
    r: f64,
    c: f64,
}

struct Range {
    s: Pos,
    e: Pos,
}

fn column_name(c: f64) -> String {
    let mut col = js_num::to_int32(c + 1.0);
    let mut letters = Vec::new();
    while col > 0 {
        letters.push(b'A' + ((col - 1) % 26) as u8);
        col = (col - 1) / 26;
    }
    letters.iter().rev().map(|b| *b as char).collect()
}

fn cell_name(r: f64, c: f64) -> String {
    format!("{}{}", column_name(c), js_num::to_string(r + 1.0))
}

fn decode_cell(name: &str) -> Pos {
    let (mut r, mut c) = (0.0, 0.0);
    for b in name.bytes() {
        if b.is_ascii_digit() {
            r = 10.0 * r + f64::from(b - b'0');
        } else {
            c = 26.0 * c + f64::from(b - b'A' + 1);
        }
    }
    Pos {
        r: r - 1.0,
        c: c - 1.0,
    }
}

/// Same result as `safe-decode-range.cjs`: malformed text gives positions
/// of -1 instead of an error.
fn decode_range(text: &str) -> Range {
    let (s, rest) = take_cell(text);
    let e = rest.strip_prefix(':').map_or(s, |rest| take_cell(rest).0);
    Range { s, e }
}

/// Read a cell name from the start of `text`; missing parts give -1.
fn take_cell(text: &str) -> (Pos, &str) {
    let letters = text.bytes().take_while(u8::is_ascii_uppercase).count();
    let digits = text[letters..]
        .bytes()
        .take_while(u8::is_ascii_digit)
        .count();
    let (name, rest) = text.split_at(letters + digits);
    (decode_cell(name), rest)
}

fn check_range_size(range: &Range) -> Result<()> {
    let rows = range.e.r - range.s.r + 1.0;
    let cols = range.e.c - range.s.c + 1.0;
    if rows > 0.0 && cols > 0.0 && rows * cols > MAX_RANGE_CELLS {
        return Err(range_error(
            RANGE_TOO_LARGE,
            &format!(
                "!ref spans {} cells, exceeding the {MAX_RANGE_CELLS}-cell safety limit",
                js_num::to_string(rows * cols)
            ),
        ));
    }
    Ok(())
}

/// The serial number of a `Date`, from its UTC time as SheetJS 0.20 does.
fn date_serial(date: &Date, date1904: bool) -> f64 {
    const DAY_MS: f64 = 86_400_000.0;
    /// 1899-12-30T00:00:00Z.
    const EPOCH_MS: f64 = -2_209_161_600_000.0;
    let serial = (date.get_time() - EPOCH_MS) / DAY_MS;
    if date1904 {
        let serial = serial - 1462.0;
        if serial < -1402.0 {
            serial - 1.0
        } else {
            serial
        }
    } else if serial < 60.0 {
        serial - 1.0
    } else {
        serial
    }
}

// ---- styles ----

fn builtin_format_id(code: &str) -> Option<u32> {
    crate::ssf::TABLE
        .iter()
        .find(|(id, builtin)| matches!(id, 0..=4 | 9 | 10 | 14..=22) && *builtin == code)
        .map(|(id, _)| *id)
}

/// `AARRGGBB` in upper case, or empty for anything else.
fn color(value: &JsValue) -> Result<String> {
    if !value.is_truthy() {
        return Ok(String::new());
    }
    let raw = if value.is_string() {
        value.clone()
    } else {
        let rgb = get(value, "rgb")?;
        if rgb.is_truthy() {
            rgb
        } else {
            get(value, "RGB")?
        }
    };
    let raw = text_or(&raw, "")?;
    let hex = raw.strip_prefix('#').unwrap_or(&raw).to_uppercase();
    let valid = hex.bytes().all(|b| matches!(b, b'0'..=b'9' | b'A'..=b'F'));
    Ok(match hex.len() {
        6 if valid => format!("FF{hex}"),
        8 if valid => hex,
        _ => String::new(),
    })
}

/// The first truthy property of `value` among `names`.
fn first_of(value: &JsValue, names: &[&str]) -> Result<JsValue> {
    for name in names {
        let found = get(value, name)?;
        if found.is_truthy() {
            return Ok(found);
        }
    }
    Ok(JsValue::UNDEFINED)
}

/// Rendered XML fragments, each stored once.
struct Pool {
    xml: Vec<String>,
    ids: HashMap<String, usize>,
}

impl Pool {
    fn new(defaults: &[&str]) -> Self {
        Pool {
            xml: defaults.iter().map(|xml| xml.to_string()).collect(),
            ids: HashMap::new(),
        }
    }

    fn id(&mut self, key: String, xml: impl FnOnce() -> String) -> usize {
        let next = self.xml.len();
        *self.ids.entry(key).or_insert_with(|| {
            self.xml.push(xml());
            next
        })
    }

    fn element(&self, name: &str) -> String {
        format!(
            "<{name} count=\"{}\">{}</{name}>",
            self.xml.len(),
            self.xml.concat()
        )
    }
}

/// Fonts, fills, borders and cell formats used so far in one workbook.
struct Styles {
    format_ids: HashMap<String, u32>,
    custom_formats: Vec<(u32, String)>,
    fonts: Pool,
    fills: Pool,
    borders: Pool,
    dxfs: Pool,
    xfs: Pool,
}

fn font_flags(font: &JsValue) -> Result<String> {
    let mut out = String::new();
    for (name, xml) in [("bold", "<b/>"), ("italic", "<i/>"), ("underline", "<u/>")] {
        if get(font, name)?.is_truthy() {
            out.push_str(xml);
        }
    }
    Ok(out)
}

fn color_xml(color: &str) -> String {
    if color.is_empty() {
        String::new()
    } else {
        format!("<color rgb=\"{color}\"/>")
    }
}

fn solid_fill(color: &str) -> String {
    format!(
        "<fill><patternFill patternType=\"solid\"><fgColor rgb=\"{color}\"/><bgColor indexed=\"64\"/></patternFill></fill>"
    )
}

fn fill_color(style: &JsValue) -> Result<String> {
    color(&first_of(
        &get(style, "fill")?,
        &["fgColor", "fg", "color"],
    )?)
}

impl Styles {
    fn new() -> Self {
        let xf = "<xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\"></xf>";
        let xfs = Pool::new(&[xf]);
        Styles {
            format_ids: HashMap::new(),
            custom_formats: Vec::new(),
            fonts: Pool::new(&["<font><sz val=\"11\"/><name val=\"Calibri\"/></font>"]),
            // Excel reserves the first two fills for these patterns.
            fills: Pool::new(&[
                "<fill><patternFill patternType=\"none\"/></fill>",
                "<fill><patternFill patternType=\"gray125\"/></fill>",
            ]),
            borders: Pool::new(&[
                "<border><left></left><right></right><top></top><bottom></bottom><diagonal/></border>",
            ]),
            dxfs: Pool::new(&[]),
            xfs,
        }
    }

    fn format_id(&mut self, code: &str) -> u32 {
        if let Some(id) = self.format_ids.get(code) {
            return *id;
        }
        let id = builtin_format_id(code).unwrap_or_else(|| {
            let id = 164 + self.custom_formats.len() as u32;
            self.custom_formats.push((id, code.into()));
            id
        });
        self.format_ids.insert(code.into(), id);
        id
    }

    fn font_id(&mut self, style: &JsValue) -> Result<usize> {
        let font = get(style, "font")?;
        let size = first_of(&font, &["sz", "size"])?;
        let size = if size.is_undefined() {
            11.0
        } else {
            number(&size)
        };
        let xml = format!(
            "<font>{}<sz val=\"{}\"/><name val=\"{}\"/>{}</font>",
            font_flags(&font)?,
            js_num::to_string(size),
            attr(&text_or(&get(&font, "name")?, "Calibri")?),
            color_xml(&color(&get(&font, "color")?)?)
        );
        Ok(self.fonts.id(xml.clone(), || xml))
    }

    fn fill_id(&mut self, style: &JsValue) -> Result<usize> {
        let color = fill_color(style)?;
        if color.is_empty() {
            return Ok(0);
        }
        let xml = solid_fill(&color);
        Ok(self.fills.id(color, || xml))
    }

    fn border_id(&mut self, style: &JsValue) -> Result<usize> {
        let border = get(style, "border")?;
        if !border.is_truthy() {
            return Ok(0);
        }
        let mut xml = String::from("<border>");
        let mut any = false;
        for name in ["left", "right", "top", "bottom"] {
            let side = get(&border, name)?;
            let line = get(&side, "style")?;
            if !line.is_truthy() {
                let _ = write!(xml, "<{name}></{name}>");
                continue;
            }
            any = true;
            let _ = write!(xml, "<{name}");
            let line = text(&line)?;
            if !line.is_empty() {
                let _ = write!(xml, " style=\"{}\"", attr(&line));
            }
            let color = color_xml(&color(&get(&side, "color")?)?);
            let _ = write!(xml, ">{color}</{name}>");
        }
        xml.push_str("<diagonal/></border>");
        if !any {
            return Ok(0);
        }
        Ok(self.borders.id(xml.clone(), || xml))
    }

    fn alignment(style: &JsValue) -> Result<String> {
        let alignment = get(style, "alignment")?;
        if !alignment.is_truthy() {
            return Ok(String::new());
        }
        let mut out = String::new();
        for name in ["horizontal", "vertical"] {
            let value = get(&alignment, name)?;
            if value.is_truthy() {
                let _ = write!(out, " {name}=\"{}\"", attr(&text(&value)?));
            }
        }
        let wrap = get(&alignment, "wrapText")?;
        if !wrap.is_undefined() {
            let _ = write!(out, " wrapText=\"{}\"", u8::from(wrap.is_truthy()));
        }
        for name in ["textRotation", "indent"] {
            let value = get(&alignment, name)?;
            if !value.is_undefined() {
                let _ = write!(out, " {name}=\"{}\"", js_num::to_string(number(&value)));
            }
        }
        Ok(if out.is_empty() {
            out
        } else {
            format!("<alignment{out}/>")
        })
    }

    /// The ` s="N"` attribute of a cell.
    fn cell_attr(&mut self, code: Option<&str>, style: &JsValue) -> Result<String> {
        let format = match code {
            None | Some("General") => 0,
            Some(code) => self.format_id(code),
        };
        let (mut font, mut fill, mut border, mut alignment) = (0, 0, 0, String::new());
        if style.is_truthy() {
            font = self.font_id(style)?;
            fill = self.fill_id(style)?;
            border = self.border_id(style)?;
            alignment = Self::alignment(style)?;
        }
        let key = format!("{format}|{font}|{fill}|{border}|{alignment}");
        let id = self.xfs.id(key, || {
            let apply = if alignment.is_empty() { "" } else { " applyAlignment=\"1\"" };
            format!(
                "<xf numFmtId=\"{format}\" fontId=\"{font}\" fillId=\"{fill}\" borderId=\"{border}\" xfId=\"0\"{apply}>{alignment}</xf>"
            )
        });
        Ok(format!(" s=\"{id}\""))
    }

    fn dxf_id(&mut self, style: &JsValue) -> Result<usize> {
        let font = get(style, "font")?;
        let font = font_flags(&font)? + &color_xml(&color(&get(&font, "color")?)?);
        let fill = fill_color(style)?;
        let mut xml = String::from("<dxf>");
        if !font.is_empty() {
            let _ = write!(xml, "<font>{font}</font>");
        }
        if !fill.is_empty() {
            // Excel takes a solid conditional fill from the background colour.
            let _ = write!(
                xml,
                "<fill><patternFill patternType=\"solid\"><fgColor rgb=\"{fill}\"/><bgColor rgb=\"{fill}\"/></patternFill></fill>"
            );
        }
        xml.push_str("</dxf>");
        Ok(self.dxfs.id(xml.clone(), || xml))
    }

    fn xml(&self) -> String {
        let mut out = format!("{XML}<styleSheet xmlns=\"{MAIN_NS}\">");
        if !self.custom_formats.is_empty() {
            let _ = write!(out, "<numFmts count=\"{}\">", self.custom_formats.len());
            for (id, code) in &self.custom_formats {
                let _ = write!(
                    out,
                    "<numFmt numFmtId=\"{id}\" formatCode=\"{}\"/>",
                    attr(code)
                );
            }
            out.push_str("</numFmts>");
        }
        out.push_str(&self.fonts.element("fonts"));
        out.push_str(&self.fills.element("fills"));
        out.push_str(&self.borders.element("borders"));
        out.push_str("<cellStyleXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/></cellStyleXfs>");
        out.push_str(&self.xfs.element("cellXfs"));
        out.push_str("<cellStyles count=\"1\"><cellStyle name=\"Normal\" xfId=\"0\" builtinId=\"0\"/></cellStyles>");
        if !self.dxfs.xml.is_empty() {
            out.push_str(&self.dxfs.element("dxfs"));
        }
        out.push_str("<tableStyles count=\"0\" defaultTableStyle=\"TableStyleMedium2\" defaultPivotStyle=\"PivotStyleMedium9\"/></styleSheet>");
        out
    }
}

// ---- worksheet ----

struct PlacedCell {
    r: f64,
    c: f64,
    cell: JsValue,
}

/// A worksheet object, in SheetJS's sparse or dense form.
struct Sheet<'a> {
    object: &'a JsValue,
    /// The rows of a dense sheet.
    dense: Option<JsValue>,
}

impl<'a> Sheet<'a> {
    fn new(object: &'a JsValue) -> Result<Self> {
        let data = get(object, "!data")?;
        let dense = if array(&data).is_some() {
            Some(data)
        } else if array(object).is_some() {
            Some(object.clone())
        } else {
            None
        };
        if dense.is_none() && !object.is_object() {
            return Err(error(
                UNSUPPORTED_SHAPE,
                "worksheet must be an object (sparse) or an array (dense)",
            ));
        }
        Ok(Sheet { object, dense })
    }

    fn cells(&self) -> Result<Vec<PlacedCell>> {
        let mut out = Vec::new();
        if let Some(rows) = &self.dense {
            for (r, row) in items(rows).into_iter().enumerate() {
                if is_nullish(&row) {
                    continue;
                }
                let Some(row) = array(&row) else {
                    return Err(error(
                        UNSUPPORTED_SHAPE,
                        &format!("dense worksheet row {r} is not an array"),
                    ));
                };
                for (c, cell) in row.iter().enumerate() {
                    if !is_nullish(&cell) {
                        out.push(PlacedCell {
                            r: r as f64,
                            c: c as f64,
                            cell,
                        });
                    }
                }
            }
            return Ok(out);
        }
        for entry in Object::entries(self.object.unchecked_ref()).iter() {
            let entry: js_sys::Array = entry.unchecked_into();
            let Some(name) = entry.get(0).as_string() else {
                continue;
            };
            if is_cell_like(&name, u8::is_ascii_uppercase) {
                let Pos { r, c } = decode_cell(&name);
                out.push(PlacedCell {
                    r,
                    c,
                    cell: entry.get(1),
                });
            }
        }
        Ok(out)
    }

    /// The value of one cell.
    fn value(&self, r: f64, c: f64) -> Result<JsValue> {
        let cell = match &self.dense {
            Some(rows) => get(&get(rows, &js_num::to_string(r))?, &js_num::to_string(c))?,
            None => get(self.object, &cell_name(r, c))?,
        };
        get(&cell, "v")
    }
}

fn unsupported_cell(message: String) -> JsValue {
    error(UNSUPPORTED_CELL, &message)
}

/// `cell.z`, when it is set.
fn format_code(z: &JsValue) -> Result<Option<String>> {
    z.is_truthy().then(|| text(z)).transpose()
}

/// Append one `<c>` element; an empty cell adds nothing.
fn push_cell(
    out: &mut String,
    name: &str,
    cell: &JsValue,
    styles: &mut Styles,
    date1904: bool,
) -> Result<()> {
    if is_nullish(cell) {
        return Ok(());
    }
    let cell: &Cell = cell.unchecked_ref();
    let (kind, value, formula) = (cell.t(), cell.v(), cell.f());
    let (format, style) = (cell.z(), cell.s());
    let kind_text = kind.as_string();
    let kind_is = |name: &str| kind_text.as_deref() == Some(name);
    let mut style_attr = |default: Option<&str>| -> Result<String> {
        let code = format_code(&format)?;
        let code = code.as_deref().or(default);
        if code.is_none() && !style.is_truthy() {
            return Ok(String::new());
        }
        styles.cell_attr(code, &style)
    };

    if formula.is_truthy() {
        let formula = text(&formula)?;
        let formula = formula.strip_prefix('=').unwrap_or(&formula);
        // Without a cached value the reader would not see the cell at all.
        let (kind, cached) = if value.is_undefined() {
            ("", "0".into())
        } else if let Some(text) = value.as_string() {
            (" t=\"str\"", esc(&text))
        } else if let Some(flag) = value.as_bool() {
            (" t=\"b\"", u8::from(flag).to_string())
        } else if let Some(number) = value.as_f64().filter(|n| n.is_finite()) {
            ("", js_num::to_string(number))
        } else {
            return Err(unsupported_cell(format!(
                "formula cell {name} has an unsupported cached value (must be a string, boolean, or finite number)"
            )));
        };
        let style = style_attr(None)?;
        let _ = write!(
            out,
            "<c r=\"{name}\"{kind}{style}><f>{}</f><v>{cached}</v></c>",
            esc(formula)
        );
        return Ok(());
    }

    let date = value.dyn_ref::<Date>();
    if date.is_some() || kind_is("d") {
        let serial = match date {
            Some(date) => Some(date_serial(date, date1904)),
            None => value.as_f64(),
        };
        let Some(serial) = serial.filter(|n| n.is_finite()) else {
            return Err(unsupported_cell(format!(
                "date cell {name} has neither a Date nor a finite serial value"
            )));
        };
        let style = style_attr(Some("m/d/yy"))?;
        let _ = write!(
            out,
            "<c r=\"{name}\"{style}><v>{}</v></c>",
            js_num::to_string(serial)
        );
        return Ok(());
    }

    let untyped = kind.is_undefined();
    let style = style_attr(None)?;
    if kind_is("n") || (untyped && value.as_f64().is_some()) {
        let Some(number) = value.as_f64().filter(|n| n.is_finite()) else {
            return Err(unsupported_cell(format!(
                "numeric cell {name} value is not a finite number"
            )));
        };
        let _ = write!(
            out,
            "<c r=\"{name}\"{style}><v>{}</v></c>",
            js_num::to_string(number)
        );
    } else if kind_is("b") || (untyped && value.as_bool().is_some()) {
        let _ = write!(
            out,
            "<c r=\"{name}\" t=\"b\"{style}><v>{}</v></c>",
            u8::from(value.is_truthy())
        );
    } else if kind_is("s") || (untyped && value.is_string()) {
        let _ = write!(
            out,
            "<c r=\"{name}\" t=\"inlineStr\"{style}><is><t xml:space=\"preserve\">"
        );
        push_escaped(out, &text(&value)?, false);
        out.push_str("</t></is></c>");
    } else if !(kind_is("z") || value.is_undefined()) {
        return Err(unsupported_cell(format!(
            "cell {name} has unsupported type '{}'",
            text(&kind)?
        )));
    }
    Ok(())
}

/// The `<row>` elements and the used range.
fn sheet_data(
    sheet: &Sheet,
    cells: &[PlacedCell],
    styles: &mut Styles,
    date1904: bool,
) -> Result<(String, String)> {
    let mut order: Vec<&PlacedCell> = cells.iter().collect();
    order.sort_by(|a, b| a.r.total_cmp(&b.r).then(a.c.total_cmp(&b.c)));
    let dimension = match (order.first(), order.last()) {
        (Some(first), Some(last)) => {
            let min = cells
                .iter()
                .fold(f64::INFINITY, |min, cell| min.min(cell.c));
            let max = cells
                .iter()
                .fold(f64::NEG_INFINITY, |max, cell| max.max(cell.c));
            format!("{}:{}", cell_name(first.r, min), cell_name(last.r, max))
        }
        _ => "A1".into(),
    };

    let rows = get(sheet.object, "!rows")?;
    let mut hidden = Vec::new();
    for (r, row) in items(&rows).iter().enumerate() {
        if get(row, "hidden")?.is_truthy() {
            hidden.push(r as f64);
        }
    }
    let mut hidden = hidden.into_iter().peekable();
    let mut out = String::with_capacity(cells.len() * 32);
    let mut at = 0;
    loop {
        let next_cell = order.get(at).map(|cell| cell.r);
        let r = match (next_cell, hidden.peek()) {
            (Some(r), Some(h)) => r.min(*h),
            (Some(r), None) => r,
            (None, Some(h)) => *h,
            (None, None) => break,
        };
        let row = get(&rows, &js_num::to_string(r))?;
        let row_number = js_num::to_string(r + 1.0);
        let _ = write!(out, "<row r=\"{row_number}\"");
        let height = number(&coalesce(get(&row, "hpt")?, || get(&row, "height"))?);
        if (1.0..=409.0).contains(&height) {
            let _ = write!(
                out,
                " ht=\"{}\" customHeight=\"1\"",
                js_num::to_string(height)
            );
        }
        if hidden.next_if_eq(&r).is_some() {
            out.push_str(" hidden=\"1\"");
        }
        out.push('>');
        while let Some(cell) = order.get(at).filter(|cell| cell.r == r) {
            let name = column_name(cell.c) + &row_number;
            push_cell(&mut out, &name, &cell.cell, styles, date1904)?;
            at += 1;
        }
        out.push_str("</row>");
    }
    Ok((out, dimension))
}

fn cols_xml(cols: &JsValue) -> Result<String> {
    let mut out = String::new();
    for (i, col) in items(cols).iter().enumerate() {
        if !col.is_truthy() {
            continue;
        }
        let width = number(&coalesce(get(col, "wch")?, || get(col, "width"))?);
        let width = (0.5..=255.0).contains(&width).then_some(width);
        let hidden = get(col, "hidden")?.is_truthy();
        if width.is_none() && !hidden {
            continue;
        }
        let n = i + 1;
        let _ = write!(out, "<col min=\"{n}\" max=\"{n}\"");
        match width {
            Some(width) => {
                let width = js_num::to_string(width);
                let _ = write!(out, " width=\"{width}\" customWidth=\"1\"");
            }
            None => out.push_str(" width=\"9.140625\""),
        }
        out.push_str(if hidden { " hidden=\"1\"/>" } else { "/>" });
    }
    Ok(if out.is_empty() {
        out
    } else {
        format!("<cols>{out}</cols>")
    })
}

fn freeze_xml(sheet: &JsValue) -> Result<String> {
    let freeze = get(sheet, "!freezePane")?;
    let (rows, cols) = (
        number(&get(&freeze, "rows")?),
        number(&get(&freeze, "cols")?),
    );
    let valid = rows.fract() == 0.0
        && cols.fract() == 0.0
        && (0.0..=1_048_575.0).contains(&rows)
        && (0.0..=16_383.0).contains(&cols);
    if !valid || (rows == 0.0 && cols == 0.0) {
        return Ok(String::new());
    }
    let cell = cell_name(rows, cols);
    let pane = match (rows > 0.0, cols > 0.0) {
        (true, true) => "bottomRight",
        (true, false) => "bottomLeft",
        _ => "topRight",
    };
    let mut split = String::new();
    if cols > 0.0 {
        let _ = write!(split, " xSplit=\"{}\"", js_num::to_string(cols));
    }
    if rows > 0.0 {
        let _ = write!(split, " ySplit=\"{}\"", js_num::to_string(rows));
    }
    Ok(format!(
        "<sheetViews><sheetView workbookViewId=\"0\"><pane{split} topLeftCell=\"{cell}\" activePane=\"{pane}\" state=\"frozen\"/><selection pane=\"{pane}\" activeCell=\"{cell}\" sqref=\"{cell}\"/></sheetView></sheetViews>"
    ))
}

fn merges_xml(merges: &JsValue) -> Result<String> {
    let merges = items(merges);
    if merges.is_empty() {
        return Ok(String::new());
    }
    let corner = |merge: &JsValue, name: &str| -> Result<String> {
        let corner = get(merge, name)?;
        Ok(cell_name(
            number(&get(&corner, "r")?),
            number(&get(&corner, "c")?),
        ))
    };
    let mut out = format!("<mergeCells count=\"{}\">", merges.len());
    for merge in &merges {
        let _ = write!(
            out,
            "<mergeCell ref=\"{}:{}\"/>",
            corner(merge, "s")?,
            corner(merge, "e")?
        );
    }
    out.push_str("</mergeCells>");
    Ok(out)
}

/// The ranges of a rule, joined by spaces; `None` unless all are text.
fn sqref(rule: &JsValue) -> Result<Option<String>> {
    let value = get(rule, "sqref")?;
    let ranges = if array(&value).is_some() {
        items(&value)
    } else {
        vec![value]
    };
    let ranges: Option<Vec<String>> = ranges
        .iter()
        .map(|range| range.as_string().filter(|range| !range.trim().is_empty()))
        .collect();
    Ok(ranges
        .filter(|ranges| !ranges.is_empty())
        .map(|ranges| ranges.join(" ")))
}

fn data_validations_xml(validations: &JsValue) -> Result<String> {
    let mut count = 0;
    let mut out = String::new();
    for rule in items(validations) {
        let kind = text_or(&get(&rule, "type")?, "list")?;
        let allowed = [
            "list",
            "whole",
            "decimal",
            "date",
            "time",
            "textLength",
            "custom",
        ];
        let Some(ranges) = sqref(&rule)?.filter(|_| allowed.contains(&kind.as_str())) else {
            continue;
        };
        count += 1;
        let _ = write!(
            out,
            "<dataValidation type=\"{kind}\" sqref=\"{}\"",
            attr(&ranges)
        );
        let truthy_text = |out: &mut String, name: &str| -> Result<()> {
            let value = get(&rule, name)?;
            if value.is_truthy() {
                let _ = write!(out, " {name}=\"{}\"", attr(&text(&value)?));
            }
            Ok(())
        };
        truthy_text(&mut out, "operator")?;
        if get(&rule, "allowBlank")?.as_bool() != Some(false) {
            out.push_str(" allowBlank=\"1\"");
        }
        if get(&rule, "showInputMessage")?.is_truthy() {
            out.push_str(" showInputMessage=\"1\"");
        }
        if get(&rule, "showErrorMessage")?.as_bool() != Some(false) {
            out.push_str(" showErrorMessage=\"1\"");
        }
        truthy_text(&mut out, "errorTitle")?;
        truthy_text(&mut out, "error")?;
        out.push('>');
        let first = coalesce(get(&rule, "formula1")?, || get(&rule, "formula"))?;
        for (name, formula) in [("formula1", first), ("formula2", get(&rule, "formula2")?)] {
            if !formula.is_undefined() {
                let _ = write!(out, "<{name}>{}</{name}>", esc(&text(&formula)?));
            }
        }
        out.push_str("</dataValidation>");
    }
    Ok(if count == 0 {
        out
    } else {
        format!("<dataValidations count=\"{count}\">{out}</dataValidations>")
    })
}

fn conditional_formats_xml(rules: &JsValue, styles: &mut Styles) -> Result<String> {
    let mut out = String::new();
    for rule in items(rules) {
        if !rule.is_object() {
            continue;
        }
        let kind = text_or(&get(&rule, "type")?, "cellIs")?;
        let expression = kind == "expression";
        let operator = text_or(&get(&rule, "operator")?, "greaterThan")?;
        let known_operator = matches!(
            operator.as_str(),
            "equal"
                | "notEqual"
                | "lessThan"
                | "lessThanOrEqual"
                | "greaterThan"
                | "greaterThanOrEqual"
                | "between"
                | "notBetween"
        );
        let formula = text_or_empty(&get(&rule, "formula")?)?;
        let formula = formula.trim();
        let valid = !formula.is_empty()
            && formula.encode_utf16().count() <= 4096
            && !formula.bytes().any(|b| b < 0x20);
        let Some(ranges) =
            sqref(&rule)?.filter(|_| valid && (expression || (kind == "cellIs" && known_operator)))
        else {
            continue;
        };
        let dxf = styles.dxf_id(&get(&rule, "dxf")?)?;
        let priority = integer(&get(&rule, "priority")?)
            .filter(|n| *n > 0.0)
            .unwrap_or(1.0);
        let _ = write!(
            out,
            "<conditionalFormatting sqref=\"{}\"><cfRule type=\"{kind}\" priority=\"{}\" dxfId=\"{dxf}\"",
            attr(&ranges),
            js_num::to_string(priority)
        );
        if get(&rule, "stopIfTrue")?.as_bool() == Some(true) {
            out.push_str(" stopIfTrue=\"1\"");
        }
        if !expression {
            let _ = write!(out, " operator=\"{operator}\"");
        }
        let _ = write!(
            out,
            "><formula>{}</formula>",
            esc(formula.strip_prefix('=').unwrap_or(formula))
        );
        let second = get(&rule, "formula2")?;
        if second.is_truthy() {
            let second = text(&second)?;
            let second = second.strip_prefix('=').unwrap_or(&second);
            let _ = write!(out, "<formula>{}</formula>", esc(second));
        }
        out.push_str("</cfRule></conditionalFormatting>");
    }
    Ok(out)
}

// ---- hyperlinks and comments ----

fn relationship(id: usize, kind: &str, target: &str) -> String {
    format!("<Relationship Id=\"rId{id}\" Type=\"{REL_NS}/{kind}\" Target=\"{target}\"/>")
}

fn relationships_xml(relationships: &[String]) -> String {
    format!(
        "{XML}<Relationships xmlns=\"{PACKAGE_NS}/relationships\">{}</Relationships>",
        relationships.concat()
    )
}

/// The `<hyperlink>` elements; external targets go to `relationships`.
fn hyperlinks(cells: &[PlacedCell], relationships: &mut Vec<String>) -> Result<String> {
    let mut out = String::new();
    for PlacedCell { r, c, cell } in cells {
        if is_nullish(cell) {
            continue;
        }
        let link = cell.unchecked_ref::<Cell>().l();
        let target = get(&link, "Target")?;
        if !target.is_truthy() {
            continue;
        }
        let target = text(&target)?;
        let _ = write!(out, "<hyperlink ref=\"{}\"", cell_name(*r, *c));
        if let Some(location) = target.strip_prefix('#') {
            let _ = write!(out, " location=\"{}\"", attr(location));
        } else {
            let id = relationships.len() + 1;
            relationships.push(format!(
                "<Relationship Id=\"rId{id}\" Type=\"{REL_NS}/hyperlink\" Target=\"{}\" TargetMode=\"External\"/>",
                attr(&target)
            ));
            let _ = write!(out, " r:id=\"rId{id}\"");
        }
        let tooltip = get(&link, "Tooltip")?;
        if tooltip.is_truthy() {
            let _ = write!(out, " tooltip=\"{}\"", attr(&text(&tooltip)?));
        }
        out.push_str("/>");
    }
    Ok(if out.is_empty() {
        out
    } else {
        format!("<hyperlinks>{out}</hyperlinks>")
    })
}

/// The comments part and its legacy VML drawing.
struct Comments {
    xml: String,
    vml: String,
}

fn comments(cells: &[PlacedCell]) -> Result<Option<Comments>> {
    let mut authors: Vec<String> = Vec::new();
    let mut list = String::new();
    let mut shapes = String::new();
    let mut count = 0;
    for PlacedCell { r, c, cell } in cells {
        if is_nullish(cell) {
            continue;
        }
        let notes = items(&cell.unchecked_ref::<Cell>().c());
        if notes.is_empty() {
            continue;
        }
        let mut first_author = None;
        let mut texts = Vec::new();
        for note in &notes {
            let author = text_or(&get(note, "a")?, "SheetJS")?;
            let id = authors
                .iter()
                .position(|known| *known == author)
                .unwrap_or_else(|| {
                    authors.push(author);
                    authors.len() - 1
                });
            first_author.get_or_insert(id);
            texts.push(text(&get(note, "t")?)?);
        }
        let (space, body) = if let [only] = texts.as_slice() {
            ("", only.clone())
        } else {
            let parts: Vec<String> = texts
                .iter()
                .enumerate()
                .map(|(i, text)| {
                    format!("{}:\n    {text}", if i == 0 { "Comment" } else { "Reply" })
                })
                .collect();
            (" xml:space=\"preserve\"", parts.join("\n"))
        };
        let _ = write!(
            list,
            "<comment ref=\"{}\" authorId=\"{}\"><text><t{space}>{}</t></text></comment>",
            cell_name(*r, *c),
            first_author.unwrap_or(0),
            esc(&body)
        );
        let _ = write!(
            shapes,
            "<v:shape id=\"_x0000_s{}\" type=\"#_x0000_t202\" style=\"position:absolute; margin-left:80pt;margin-top:5pt;width:104pt;height:64pt;z-index:10\" fillcolor=\"#ECFAD4\" strokecolor=\"#edeaa1\"><v:fill color2=\"#BEFF82\" type=\"gradient\" angle=\"-180\"><o:fill type=\"gradientUnscaled\" v:ext=\"view\"/></v:fill><v:shadow on=\"t\" obscured=\"t\"/><v:path o:connecttype=\"none\"/><v:textbox><div style=\"text-align:left\"></div></v:textbox><x:ClientData ObjectType=\"Note\"><x:MoveWithCells/><x:SizeWithCells/><x:Anchor>1,0,1,0,3,20,5,20</x:Anchor><x:AutoFill>False</x:AutoFill><x:Row>{}</x:Row><x:Column>{}</x:Column><x:Visible/></x:ClientData></v:shape>",
            1025 + count,
            js_num::to_string(*r),
            js_num::to_string(*c)
        );
        count += 1;
    }
    if count == 0 {
        return Ok(None);
    }
    let authors: String = authors
        .iter()
        .map(|author| format!("<author>{}</author>", esc(author)))
        .collect();
    Ok(Some(Comments {
        xml: format!(
            "{XML}<comments xmlns=\"{MAIN_NS}\"><authors>{authors}</authors><commentList>{list}</commentList></comments>"
        ),
        vml: format!(
            "<xml xmlns:v=\"urn:schemas-microsoft-com:vml\" xmlns:o=\"urn:schemas-microsoft-com:office:office\" xmlns:x=\"urn:schemas-microsoft-com:office:excel\" xmlns:mv=\"http://macVmlSchemaUri\"><o:shapelayout v:ext=\"edit\"><o:idmap v:ext=\"edit\" data=\"1\"/></o:shapelayout><v:shapetype id=\"_x0000_t202\" o:spt=\"202\" coordsize=\"21600,21600\" path=\"m0,0l0,21600,21600,21600,21600,0xe\"><v:stroke joinstyle=\"miter\"/><v:path gradientshapeok=\"t\" o:connecttype=\"rect\"/></v:shapetype>{shapes}</xml>"
        ),
    }))
}

// ---- tables ----

/// A named part of the package.
struct Part {
    name: String,
    xml: String,
}

fn table(
    sheet: &Sheet,
    source: &JsValue,
    sheet_number: usize,
    ordinal: usize,
) -> Result<Option<Part>> {
    let reference = get(source, "ref")?.as_string().unwrap_or_default();
    let reference = reference.trim();
    let range = decode_range(reference);
    if range.s.r >= range.e.r || range.s.c > range.e.c {
        return Ok(None);
    }
    let name = text_or(
        &first_of(source, &["displayName", "name"])?,
        &format!("Table{sheet_number}"),
    )?;
    let name = name.trim();
    if !is_identifier(name, "_", "_.", 255) || is_cell_like(name, u8::is_ascii_alphabetic) {
        return Ok(None);
    }
    if range.e.c > MAX_COLUMN {
        return Ok(None);
    }
    let mut headers = Vec::new();
    let mut col = range.s.c;
    while col <= range.e.c {
        let label = text_or_empty(&sheet.value(range.s.r, col)?)?;
        let label = label.trim();
        headers.push(if label.is_empty() {
            format!("Column{}", js_num::to_string(col - range.s.c + 1.0))
        } else {
            label.to_string()
        });
        col += 1.0;
    }
    let named = items(&get(source, "columns")?)
        .iter()
        .map(|column| Ok(text_or_empty(&get(column, "name")?)?.trim().to_string()))
        .collect::<Result<Vec<String>>>()?;
    if named.len() == headers.len() && named.iter().all(|name| !name.is_empty()) {
        headers = named;
    }
    let style = text_or(&get(source, "styleName")?, "TableStyleMedium2")?;
    let style = if is_identifier(&style, "_", "_.-", 255) {
        style
    } else {
        "TableStyleMedium2".into()
    };
    let filter = get(source, "autoFilterRef")?
        .as_string()
        .unwrap_or_default();
    let filter = filter.trim();
    let filter_range = decode_range(filter);
    let filter = if !filter.is_empty()
        && filter_range.s.r <= filter_range.e.r
        && filter_range.s.c <= filter_range.e.c
    {
        filter
    } else {
        reference
    };
    // The first table of a sheet has the plain number.
    let (part, id) = if ordinal == 1 {
        (sheet_number.to_string(), sheet_number)
    } else {
        (
            format!("{sheet_number}_{ordinal}"),
            sheet_number * 1000 + ordinal,
        )
    };
    let mut xml = format!(
        "{XML}<table xmlns=\"{MAIN_NS}\" id=\"{id}\" name=\"{name}\" displayName=\"{name}\" ref=\"{}\">",
        attr(reference)
    );
    push_auto_filter(&mut xml, filter, source, headers.len())?;
    let _ = write!(xml, "<tableColumns count=\"{}\">", headers.len());
    for (i, header) in headers.iter().enumerate() {
        let _ = write!(
            xml,
            "<tableColumn id=\"{}\" name=\"{}\"/>",
            i + 1,
            attr(header)
        );
    }
    let _ = write!(
        xml,
        "</tableColumns><tableStyleInfo name=\"{style}\" showFirstColumn=\"0\" showLastColumn=\"0\" showRowStripes=\"1\" showColumnStripes=\"0\"/></table>"
    );
    Ok(Some(Part { name: part, xml }))
}

fn push_auto_filter(
    out: &mut String,
    reference: &str,
    source: &JsValue,
    width: usize,
) -> Result<()> {
    let _ = write!(out, "<autoFilter ref=\"{}\">", attr(reference));
    for column in items(&get(source, "autoFilterColumns")?) {
        let id = number(&get(&column, "colId")?);
        if id.fract() != 0.0 || !(0.0..width as f64).contains(&id) {
            continue;
        }
        let criteria = get(&column, "criteria")?;
        let kind = get(&criteria, "kind")?.as_string().unwrap_or_default();
        let property = |name: &str| get(&criteria, name);
        let body = match kind.as_str() {
            "values" => {
                let values = items(&property("values")?);
                let mut body = String::new();
                for value in values.iter().take(1000) {
                    let _ = write!(body, "<filter val=\"{}\"/>", attr(&text(value)?));
                }
                if body.is_empty() {
                    continue;
                }
                format!("<filters>{body}</filters>")
            }
            "blank" => "<filters blank=\"1\"/>".into(),
            "custom" => {
                let mut body = String::new();
                for (op, val) in [("op1", "val1"), ("op2", "val2")] {
                    let (op, val) = (property(op)?, property(val)?);
                    if op.is_truthy() && !val.is_undefined() {
                        let _ = write!(
                            body,
                            "<customFilter operator=\"{}\" val=\"{}\"/>",
                            attr(&text(&op)?),
                            attr(&text(&val)?)
                        );
                    } else if body.is_empty() {
                        break;
                    }
                }
                if body.is_empty() {
                    continue;
                }
                let and = property("and")?.as_bool() == Some(true);
                let and = if and { " and=\"1\"" } else { "" };
                format!("<customFilters{and}>{body}</customFilters>")
            }
            "top10" => {
                let val = number(&property("val")?);
                if !val.is_finite() {
                    continue;
                }
                format!(
                    "<top10 top=\"{}\" percent=\"{}\" val=\"{}\"/>",
                    u8::from(property("top")?.as_bool() != Some(false)),
                    u8::from(property("percent")?.as_bool() == Some(true)),
                    js_num::to_string(val)
                )
            }
            _ => continue,
        };
        let _ = write!(out, "<filterColumn colId=\"{}\"", js_num::to_string(id));
        if get(&column, "hiddenButton")?.as_bool() == Some(true) {
            out.push_str(" hiddenButton=\"1\"");
        }
        if get(&column, "showButton")?.as_bool() == Some(false) {
            out.push_str(" showButton=\"0\"");
        }
        let _ = write!(out, ">{body}</filterColumn>");
    }
    out.push_str("</autoFilter>");
    Ok(())
}

// ---- charts ----

const SERIES_COLORS: [&str; 5] = ["3856D9", "1C8B52", "D97706", "B33A8A", "64748B"];
const DRAWING_NS: &str = "http://schemas.openxmlformats.org/drawingml/2006";

struct Chart {
    part: Part,
    width_cols: f64,
    height_rows: f64,
}

fn chart_text_xml(text: &str) -> String {
    format!(
        "<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:pPr/><a:r><a:rPr lang=\"en-US\"/><a:t>{}</a:t></a:r><a:endParaRPr lang=\"en-US\"/></a:p></c:rich></c:tx><c:layout/>",
        esc(text)
    )
}

fn axis_title_xml(source: &JsValue, name: &str) -> Result<String> {
    let title = get(source, name)?.as_string().unwrap_or_default();
    let title: Vec<u16> = title.trim().encode_utf16().take(255).collect();
    Ok(if title.is_empty() {
        String::new()
    } else {
        chart_text_xml(&String::from_utf16_lossy(&title)) + "</c:title>"
    })
}

fn chart(
    sheet: &Sheet,
    source: &JsValue,
    sheet_name: &str,
    sheet_number: usize,
    ordinal: usize,
) -> Result<Option<Chart>> {
    let Some(reference) = get(source, "ref")?.as_string() else {
        return Ok(None);
    };
    let Range { s, e } = decode_range(&reference);
    if check_range_size(&Range { s, e }).is_err() || e.c - s.c < 1.0 || e.r - s.r < 1.0 {
        return Ok(None);
    }
    let sheet_ref = esc(&format!("'{}'", sheet_name.replace('\'', "''")));
    let (first_row, last_row) = (js_num::to_string(s.r + 2.0), js_num::to_string(e.r + 1.0));
    let column_ref = |c: f64| {
        let col = column_name(c);
        format!("{sheet_ref}!${col}${first_row}:${col}${last_row}")
    };
    let line = get(source, "type")?.as_string().as_deref() == Some("line");
    let colors = get(source, "colors")?;
    let mut series = String::new();
    let mut count = 0;
    let mut col = s.c + 1.0;
    while col <= e.c.min(s.c + 65.0) {
        let mut row = s.r + 1.0;
        let mut has_number = false;
        while row <= e.r && !has_number {
            let value = sheet.value(row, col)?;
            has_number = number(&value).is_finite();
            row += 1.0;
        }
        if has_number {
            let color = text_or(&get(&colors, &count.to_string())?, "")?;
            let color = color.strip_prefix('#').unwrap_or(&color);
            let color = if color.len() == 6 && color.bytes().all(|b| b.is_ascii_hexdigit()) {
                color.to_uppercase()
            } else {
                SERIES_COLORS[count % SERIES_COLORS.len()].into()
            };
            let fill = format!("<a:solidFill><a:srgbClr val=\"{color}\"/></a:solidFill>");
            let look = if line {
                format!(
                    "<c:spPr><a:ln w=\"28575\">{fill}</a:ln></c:spPr><c:marker><c:symbol val=\"none\"/></c:marker>"
                )
            } else {
                format!("<c:spPr>{fill}</c:spPr><c:invertIfNegative val=\"0\"/>")
            };
            let _ = write!(
                series,
                "<c:ser><c:idx val=\"{count}\"/><c:order val=\"{count}\"/><c:tx><c:strRef><c:f>{sheet_ref}!${}${}</c:f></c:strRef></c:tx>{look}<c:cat><c:strRef><c:f>{}</c:f></c:strRef></c:cat><c:val><c:numRef><c:f>{}</c:f></c:numRef></c:val></c:ser>",
                column_name(col),
                js_num::to_string(s.r + 1.0),
                column_ref(s.c),
                column_ref(col)
            );
            count += 1;
        }
        col += 1.0;
    }
    if count == 0 {
        return Ok(None);
    }
    const AXES: &str = "<c:axId val=\"202100\"/><c:axId val=\"202099\"/>";
    let plot = if line {
        format!(
            "<c:lineChart><c:grouping val=\"standard\"/><c:varyColors val=\"0\"/>{series}{AXES}</c:lineChart>"
        )
    } else {
        format!(
            "<c:barChart><c:barDir val=\"col\"/><c:grouping val=\"clustered\"/><c:varyColors val=\"0\"/>{series}<c:gapWidth val=\"150\"/>{AXES}</c:barChart>"
        )
    };
    let legend = if count > 1 && get(source, "legend")?.as_bool() != Some(false) {
        "<c:legend><c:legendPos val=\"r\"/><c:layout/><c:overlay val=\"0\"/></c:legend>"
    } else {
        ""
    };
    let axis = |name: &str, id: u32, other: u32, position: &str, title: String| {
        format!(
            "<c:{name}><c:axId val=\"{id}\"/><c:scaling><c:orientation val=\"minMax\"/></c:scaling><c:delete val=\"0\"/><c:axPos val=\"{position}\"/>{title}<c:crossAx val=\"{other}\"/><c:crosses val=\"autoZero\"/></c:{name}>"
        )
    };
    let xml = format!(
        "{XML}<c:chartSpace xmlns:c=\"{DRAWING_NS}/chart\" xmlns:a=\"{DRAWING_NS}/main\" xmlns:r=\"{REL_NS}\"><c:lang val=\"en-US\"/><c:roundedCorners val=\"0\"/><c:style val=\"2\"/><c:chart>{}<c:overlay val=\"0\"/></c:title><c:autoTitleDeleted val=\"0\"/><c:plotArea><c:layout/>{plot}{}{}</c:plotArea>{legend}<c:plotVisOnly val=\"1\"/><c:dispBlanksAs val=\"gap\"/></c:chart></c:chartSpace>",
        chart_text_xml(&text_or(&get(source, "title")?, "Chart")?),
        axis(
            "catAx",
            202_100,
            202_099,
            "b",
            axis_title_xml(source, "xAxisTitle")?
        ),
        axis(
            "valAx",
            202_099,
            202_100,
            "l",
            axis_title_xml(source, "yAxisTitle")?
        ),
    );
    let size = |name: &str, min: f64, max: f64, default: f64| -> Result<f64> {
        let value = number(&get(source, name)?);
        Ok(if value.is_finite() {
            value.clamp(min, max)
        } else {
            default
        })
    };
    Ok(Some(Chart {
        part: Part {
            name: if ordinal == 0 {
                sheet_number.to_string()
            } else {
                format!("{sheet_number}_{}", ordinal + 1)
            },
            xml,
        },
        width_cols: size("widthCols", 4.0, 20.0, 7.0)?,
        height_rows: size("heightRows", 8.0, 40.0, 16.0)?,
    }))
}

fn drawing_xml(charts: &[(usize, Chart)], sheet_number: usize) -> String {
    let mut out = format!(
        "{XML}<xdr:wsDr xmlns:xdr=\"{DRAWING_NS}/spreadsheetDrawing\" xmlns:a=\"{DRAWING_NS}/main\" xmlns:c=\"{DRAWING_NS}/chart\" xmlns:r=\"{REL_NS}\">"
    );
    for (i, (ordinal, chart)) in charts.iter().enumerate() {
        // Two charts per row. One anchor cell and a size in EMUs is the shape
        // Excel writes; an empty two-cell anchor can trigger a repair.
        let col = if i % 2 == 0 {
            3.0
        } else {
            4.0 + chart.width_cols
        };
        let row = 1.0 + (i / 2) as f64 * (chart.height_rows + 1.0);
        let id = sheet_number * 100 + ordinal + 1;
        let _ = write!(
            out,
            "<xdr:oneCellAnchor><xdr:from><xdr:col>{}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>{}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx=\"{}\" cy=\"{}\"/><xdr:graphicFrame><xdr:nvGraphicFramePr><xdr:cNvPr id=\"{id}\" name=\"Chart {id}\"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm/><a:graphic><a:graphicData uri=\"{DRAWING_NS}/chart\"><c:chart r:id=\"rId{}\"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:oneCellAnchor>",
            js_num::to_string(col),
            js_num::to_string(row),
            js_num::to_string(js_num::round(chart.width_cols * 675_000.0)),
            js_num::to_string(js_num::round(chart.height_rows * 168_750.0)),
            i + 1
        );
    }
    out.push_str("</xdr:wsDr>");
    out
}

// ---- workbook ----

/// Everything one worksheet adds to the package.
struct SheetParts {
    xml: String,
    relationships: Vec<String>,
    comments: Option<Comments>,
    charts: Vec<(usize, Chart)>,
    tables: Vec<Part>,
}

fn sheet_parts(
    object: &JsValue,
    styles: &mut Styles,
    sheet_number: usize,
    name: &str,
    date1904: bool,
) -> Result<SheetParts> {
    let sheet = Sheet::new(object)?;
    let cells = sheet.cells()?;
    let mut relationships = Vec::new();
    let links = hyperlinks(&cells, &mut relationships)?;
    let comments = comments(&cells)?;
    let mut charts = Vec::new();
    for (i, source) in items(&get(object, "!charts")?).iter().enumerate() {
        if let Some(chart) = chart(&sheet, source, name, sheet_number, i)? {
            charts.push((i, chart));
        }
    }
    let mut tables = Vec::new();
    for (i, source) in items(&get(object, "!tables")?).iter().enumerate() {
        tables.extend(table(&sheet, source, sheet_number, i + 1)?);
    }

    let mut drawings = String::new();
    let mut relate = |kind: &str, target: String| {
        let id = relationships.len() + 1;
        relationships.push(relationship(id, kind, &target));
        id
    };
    if !charts.is_empty() {
        let id = relate("drawing", format!("../drawings/drawing{sheet_number}.xml"));
        let _ = write!(drawings, "<drawing r:id=\"rId{id}\"/>");
    }
    let mut table_parts = String::new();
    for table in &tables {
        let id = relate("table", format!("../tables/table{}.xml", table.name));
        let _ = write!(table_parts, "<tablePart r:id=\"rId{id}\"/>");
    }
    if comments.is_some() {
        let id = relate(
            "vmlDrawing",
            format!("../drawings/vmlDrawing{sheet_number}.vml"),
        );
        relate("comments", format!("../comments{sheet_number}.xml"));
        let _ = write!(drawings, "<legacyDrawing r:id=\"rId{id}\"/>");
    }

    let declared = get(object, "!ref")?.as_string();
    if let Some(declared) = &declared {
        check_range_size(&decode_range(declared))?;
    }
    let (rows, used) = sheet_data(&sheet, &cells, styles, date1904)?;
    let dimension = declared.filter(|d| !d.is_empty()).unwrap_or(used);

    // The schema fixes the order of these elements.
    let mut xml = format!("{XML}<worksheet xmlns=\"{MAIN_NS}\"");
    if !relationships.is_empty() {
        let _ = write!(xml, " xmlns:r=\"{REL_NS}\"");
    }
    let _ = write!(xml, "><dimension ref=\"{}\"/>", attr(&dimension));
    xml.push_str(&freeze_xml(object)?);
    xml.push_str(&cols_xml(&get(object, "!cols")?)?);
    xml.push_str("<sheetData>");
    xml.push_str(&rows);
    xml.push_str("</sheetData>");
    xml.push_str(&merges_xml(&get(object, "!merges")?)?);
    xml.push_str(&conditional_formats_xml(
        &get(object, "!conditionalFormats")?,
        styles,
    )?);
    xml.push_str(&data_validations_xml(&get(object, "!dataValidations")?)?);
    xml.push_str(&links);
    xml.push_str(&drawings);
    if !tables.is_empty() {
        let _ = write!(
            xml,
            "<tableParts count=\"{}\">{table_parts}</tableParts>",
            tables.len()
        );
    }
    xml.push_str("</worksheet>");
    Ok(SheetParts {
        xml,
        relationships,
        comments,
        charts,
        tables,
    })
}

fn content_types(sheets: &[SheetParts], has_vba: bool) -> String {
    const SHEET_TYPE: &str = "application/vnd.openxmlformats-officedocument.spreadsheetml";
    const DRAWING_TYPE: &str = "application/vnd.openxmlformats-officedocument";
    let mut parts: Vec<(String, String)> = vec![(
        "xl/workbook.xml".into(),
        if has_vba {
            "application/vnd.ms-excel.sheet.macroEnabled.main+xml".into()
        } else {
            format!("{SHEET_TYPE}.sheet.main+xml")
        },
    )];
    for i in 1..=sheets.len() {
        parts.push((
            format!("xl/worksheets/sheet{i}.xml"),
            format!("{SHEET_TYPE}.worksheet+xml"),
        ));
    }
    for (i, sheet) in sheets.iter().enumerate() {
        let n = i + 1;
        if sheet.comments.is_some() {
            parts.push((
                format!("xl/comments{n}.xml"),
                format!("{SHEET_TYPE}.comments+xml"),
            ));
        }
        if !sheet.charts.is_empty() {
            parts.push((
                format!("xl/drawings/drawing{n}.xml"),
                format!("{DRAWING_TYPE}.drawing+xml"),
            ));
        }
        for (_, chart) in &sheet.charts {
            parts.push((
                format!("xl/charts/chart{}.xml", chart.part.name),
                format!("{DRAWING_TYPE}.drawingml.chart+xml"),
            ));
        }
        for table in &sheet.tables {
            parts.push((
                format!("xl/tables/table{}.xml", table.name),
                format!("{SHEET_TYPE}.table+xml"),
            ));
        }
    }
    if has_vba {
        parts.push((
            "xl/vbaProject.bin".into(),
            "application/vnd.ms-office.vbaProject".into(),
        ));
    }
    parts.push(("xl/styles.xml".into(), format!("{SHEET_TYPE}.styles+xml")));
    parts.push((
        "docProps/core.xml".into(),
        "application/vnd.openxmlformats-package.core-properties+xml".into(),
    ));
    parts.push((
        "docProps/app.xml".into(),
        format!("{DRAWING_TYPE}.extended-properties+xml"),
    ));
    let mut out = format!(
        "{XML}<Types xmlns=\"{PACKAGE_NS}/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/>"
    );
    if sheets.iter().any(|sheet| sheet.comments.is_some()) {
        let _ = write!(
            out,
            "<Default Extension=\"vml\" ContentType=\"{DRAWING_TYPE}.vmlDrawing\"/>"
        );
    }
    for (name, kind) in parts {
        let _ = write!(
            out,
            "<Override PartName=\"/{name}\" ContentType=\"{kind}\"/>"
        );
    }
    out.push_str("</Types>");
    out
}

fn app_xml(names: &[String]) -> String {
    let count = names.len();
    let titles: String = names
        .iter()
        .map(|name| format!("<vt:lpstr>{}</vt:lpstr>", esc(name)))
        .collect();
    format!(
        "{XML}<Properties xmlns=\"http://schemas.openxmlformats.org/officeDocument/2006/extended-properties\" xmlns:vt=\"http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes\"><Application>@elixcee/xlsx</Application><HeadingPairs><vt:vector size=\"2\" baseType=\"variant\"><vt:variant><vt:lpstr>Worksheets</vt:lpstr></vt:variant><vt:variant><vt:i4>{count}</vt:i4></vt:variant></vt:vector></HeadingPairs><TitlesOfParts><vt:vector size=\"{count}\" baseType=\"lpstr\">{titles}</vt:vector></TitlesOfParts></Properties>"
    )
}

fn core_xml() -> String {
    format!(
        "{XML}<cp:coreProperties xmlns:cp=\"{PACKAGE_NS}/metadata/core-properties\" xmlns:dc=\"http://purl.org/dc/elements/1.1/\" xmlns:dcterms=\"http://purl.org/dc/terms/\" xmlns:xsi=\"http://www.w3.org/2001/XMLSchema-instance\"><dc:creator>@elixcee/xlsx</dc:creator></cp:coreProperties>"
    )
}

fn workbook_xml(names: &[String], meta: &JsValue, date1904: bool) -> Result<String> {
    let mut out = format!("{XML}<workbook xmlns=\"{MAIN_NS}\" xmlns:r=\"{REL_NS}\">");
    if date1904 {
        out.push_str("<workbookPr date1904=\"1\"/>");
    }
    out.push_str("<sheets>");
    let sheets = get(meta, "Sheets")?;
    for (i, name) in names.iter().enumerate() {
        let state = match get(&get(&sheets, &i.to_string())?, "Hidden")?.as_f64() {
            Some(1.0) => " state=\"hidden\"",
            Some(2.0) => " state=\"veryHidden\"",
            _ => "",
        };
        let n = i + 1;
        let _ = write!(
            out,
            "<sheet name=\"{}\" sheetId=\"{n}\" r:id=\"rId{n}\"{state}/>",
            attr(name)
        );
    }
    out.push_str("</sheets>");
    let mut defined = String::new();
    for entry in items(&get(meta, "Names")?) {
        let name = coalesce(get(&entry, "Name")?, || get(&entry, "name"))?;
        let reference = coalesce(get(&entry, "Ref")?, || get(&entry, "ref"))?;
        let (name, reference) = (text_or_empty(&name)?, text_or_empty(&reference)?);
        let sheet = integer(&get(&entry, "Sheet")?);
        if !is_identifier(&name, "_\\", "_.", usize::MAX)
            || reference.is_empty()
            || reference.contains(['[', ']'])
            || (!reference.contains('!') && sheet.is_none())
        {
            continue;
        }
        let _ = write!(defined, "<definedName name=\"{name}\"");
        if let Some(sheet) = sheet.filter(|n| *n >= 0.0) {
            let _ = write!(defined, " localSheetId=\"{}\"", js_num::to_string(sheet));
        }
        if get(&entry, "Hidden")?.is_truthy() {
            defined.push_str(" hidden=\"1\"");
        }
        let _ = write!(defined, ">{}</definedName>", esc(&reference));
    }
    if !defined.is_empty() {
        let _ = write!(out, "<definedNames>{defined}</definedNames>");
    }
    out.push_str("</workbook>");
    Ok(out)
}

fn vba_project(workbook: &JsValue) -> Result<Option<Vec<u8>>> {
    let vba = get(workbook, "!vbaProject")?;
    if is_nullish(&vba) {
        Ok(None)
    } else if let Some(bytes) = vba.dyn_ref::<Uint8Array>() {
        Ok(Some(bytes.to_vec()))
    } else if vba.is_instance_of::<ArrayBuffer>() {
        Ok(Some(Uint8Array::new(&vba).to_vec()))
    } else {
        Err(error(
            UNSUPPORTED_SHAPE,
            "'!vbaProject' must be Uint8Array or ArrayBuffer",
        ))
    }
}

fn entries(workbook: &JsValue) -> Result<Vec<Entry>> {
    let shape = |message: &str| error(UNSUPPORTED_SHAPE, message);
    let names = get(workbook, "SheetNames")?;
    let sheets = get(workbook, "Sheets")?;
    if array(&names).is_none() || !(sheets.is_object() || sheets.is_null()) {
        return Err(shape(
            "write() requires a WorkBook ({ SheetNames, Sheets })",
        ));
    }
    let names = items(&names)
        .iter()
        .map(text)
        .collect::<Result<Vec<String>>>()?;
    if names.is_empty() {
        return Err(shape("write() requires at least one worksheet"));
    }
    let vba = vba_project(workbook)?;
    let meta = get(workbook, "Workbook")?;
    let date1904 = get(&get(&meta, "WBProps")?, "date1904")?.is_truthy();

    let mut styles = Styles::new();
    let mut parts = Vec::new();
    for (i, name) in names.iter().enumerate() {
        let sheet = get(&sheets, name)?;
        if is_nullish(&sheet) {
            return Err(shape(&format!(
                "sheet '{name}' is listed in SheetNames but missing from Sheets"
            )));
        }
        parts.push(sheet_parts(&sheet, &mut styles, i + 1, name, date1904)?);
    }

    let mut out = Vec::new();
    let mut add = |name: String, data: Vec<u8>| out.push(Entry { name, data });
    add(
        "[Content_Types].xml".into(),
        content_types(&parts, vba.is_some()).into(),
    );
    let package_rel = |id: usize, kind: &str, target: &str| {
        format!(
            "<Relationship Id=\"rId{id}\" Type=\"{PACKAGE_NS}/relationships/{kind}\" Target=\"{target}\"/>"
        )
    };
    add(
        "_rels/.rels".into(),
        relationships_xml(&[
            relationship(1, "officeDocument", "xl/workbook.xml"),
            package_rel(2, "metadata/core-properties", "docProps/core.xml"),
            relationship(3, "extended-properties", "docProps/app.xml"),
        ])
        .into(),
    );
    add("docProps/core.xml".into(), core_xml().into());
    add("docProps/app.xml".into(), app_xml(&names).into());
    add(
        "xl/workbook.xml".into(),
        workbook_xml(&names, &meta, date1904)?.into(),
    );
    let mut rels: Vec<String> = (1..=names.len())
        .map(|i| relationship(i, "worksheet", &format!("worksheets/sheet{i}.xml")))
        .collect();
    rels.push(relationship(names.len() + 1, "styles", "styles.xml"));
    if vba.is_some() {
        rels.push(format!(
            "<Relationship Id=\"rId{}\" Type=\"http://schemas.microsoft.com/office/2006/relationships/vbaProject\" Target=\"vbaProject.bin\"/>",
            names.len() + 2
        ));
    }
    add(
        "xl/_rels/workbook.xml.rels".into(),
        relationships_xml(&rels).into(),
    );
    for (i, sheet) in parts.into_iter().enumerate() {
        let n = i + 1;
        add(format!("xl/worksheets/sheet{n}.xml"), sheet.xml.into());
        if !sheet.relationships.is_empty() {
            add(
                format!("xl/worksheets/_rels/sheet{n}.xml.rels"),
                relationships_xml(&sheet.relationships).into(),
            );
        }
        if let Some(comments) = sheet.comments {
            add(format!("xl/comments{n}.xml"), comments.xml.into());
            add(
                format!("xl/drawings/vmlDrawing{n}.vml"),
                comments.vml.into(),
            );
        }
        if !sheet.charts.is_empty() {
            add(
                format!("xl/drawings/drawing{n}.xml"),
                drawing_xml(&sheet.charts, n).into(),
            );
            let rels: Vec<String> = sheet
                .charts
                .iter()
                .enumerate()
                .map(|(i, (_, chart))| {
                    let target = format!("../charts/chart{}.xml", chart.part.name);
                    relationship(i + 1, "chart", &target)
                })
                .collect();
            add(
                format!("xl/drawings/_rels/drawing{n}.xml.rels"),
                relationships_xml(&rels).into(),
            );
        }
        for (_, chart) in sheet.charts {
            add(
                format!("xl/charts/chart{}.xml", chart.part.name),
                chart.part.xml.into(),
            );
        }
        for table in sheet.tables {
            add(
                format!("xl/tables/table{}.xml", table.name),
                table.xml.into(),
            );
        }
    }
    add("xl/styles.xml".into(), styles.xml().into());
    if let Some(vba) = vba {
        add("xl/vbaProject.bin".into(), vba);
    }
    Ok(out)
}

/// Write a SheetJS-shaped `WorkBook` as `.xlsx`, or as `.xlsm` when it carries
/// `!vbaProject` bytes.
#[wasm_bindgen(js_name = writeWorkbook)]
pub fn write_workbook(workbook: &JsValue) -> Result<Vec<u8>> {
    zip(entries(workbook)?)
        .ok_or_else(|| range_error(RANGE_TOO_LARGE, "the workbook needs a file over 4 GiB"))
}
