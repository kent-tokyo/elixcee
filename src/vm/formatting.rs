//! Cell formatting from VBA: `Font.*`, `Interior.Color`, alignment,
//! `WrapText`, `ColumnWidth`, `RowHeight` and `Hidden`, read and written on
//! any Range. Writes go through the same pending style edits as the Python
//! `set_style` API, so they are saved; reads combine those edits with the
//! loaded workbook's `xl/styles.xml`.

use super::*;

pub(crate) use elixcee_vba::names::FORMAT_PROPERTIES;

const XL_NONE: i64 = -4142;
const XL_AUTOMATIC: i64 = -4105;

/// Excel's default 56-color palette (`ColorIndex` 1..=56), as `0xRRGGBB`.
const PALETTE: [u32; 56] = [
    0x000000, 0xFFFFFF, 0xFF0000, 0x00FF00, 0x0000FF, 0xFFFF00, 0xFF00FF, 0x00FFFF, 0x800000,
    0x008000, 0x000080, 0x808000, 0x800080, 0x008080, 0xC0C0C0, 0x808080, 0x9999FF, 0x993366,
    0xFFFFCC, 0xCCFFFF, 0x660066, 0xFF8080, 0x0066CC, 0xCCCCFF, 0x000080, 0xFF00FF, 0xFFFF00,
    0x00FFFF, 0x800080, 0x800000, 0x008080, 0x0000FF, 0x00CCFF, 0xCCFFFF, 0xCCFFCC, 0xFFFF99,
    0x99CCFF, 0xFF99CC, 0xCC99FF, 0xFFCC99, 0x3366FF, 0x33CCCC, 0x99CC00, 0xFFCC00, 0xFF9900,
    0xFF6600, 0x666699, 0x969696, 0x003366, 0x339966, 0x003300, 0x333300, 0x993300, 0x993366,
    0x333399, 0x333333,
];

/// `ColorIndex` -> `FFRRGGBB`.
pub(super) fn color_index_argb(index: i64) -> Result<String, String> {
    usize::try_from(index)
        .ok()
        .and_then(|i| i.checked_sub(1))
        .and_then(|i| PALETTE.get(i))
        .map(|rgb| format!("FF{rgb:06X}"))
        .ok_or_else(|| format!("Unable to set the ColorIndex property: {index}"))
}

/// The palette entry closest to `rgb`, as Excel reports `ColorIndex` for a
/// color that isn't in the palette.
pub(super) fn nearest_color_index(rgb: u32) -> i64 {
    let channel = |c: u32, shift: u32| ((c >> shift) & 0xFF) as i64;
    let distance = |p: u32| {
        (0..3)
            .map(|i| channel(p, i * 8) - channel(rgb, i * 8))
            .map(|d| d * d)
            .sum::<i64>()
    };
    PALETTE
        .iter()
        .enumerate()
        .min_by_key(|(_, p)| distance(**p))
        .map_or(1, |(i, _)| i as i64 + 1)
}
const XL_UNDERLINE_SINGLE: i64 = 2;
const DEFAULT_COLUMN_WIDTH: f64 = 8.43;
const DEFAULT_ROW_HEIGHT: f64 = 15.0;
impl CellFormat {
    /// The properties in which `self` and `other` differ, with the values of
    /// one of them (`other` if `second`).
    pub(crate) fn describe_difference(&self, other: &Self, second: bool) -> String {
        let (a, b) = (format!("{self:#?}"), format!("{other:#?}"));
        let shown = if second { &b } else { &a };
        let mut changed = Vec::new();
        for ((x, y), line) in a.lines().zip(b.lines()).zip(shown.lines()) {
            if x != y {
                changed.push(line.trim().trim_end_matches(','));
            }
        }
        if changed.is_empty() {
            changed.push("borders or other formatting");
        }
        changed.join(", ")
    }
}

/// Reads over bigger ranges look at the top-left cell only.
const MAX_READ_CELLS: usize = 10_000;
/// Per-cell writes over bigger ranges (not whole rows/columns) are refused.
const MAX_WRITE_CELLS: usize = 1_000_000;

/// The five border sides in `CellFormat::border` order.
pub(crate) const BORDER_SIDES: [&str; 5] = ["left", "right", "top", "bottom", "diagonal"];

/// One side of a cell border as read back.
#[derive(Debug, Clone, PartialEq, Default)]
pub(crate) struct BorderSideFormat {
    pub(crate) style: Option<String>,
    pub(crate) rgb: Option<u32>,
}

/// One cell's effective formatting.
#[derive(Debug, Clone, PartialEq, Default)]
pub(crate) struct CellFormat {
    pub(crate) bold: bool,
    pub(crate) italic: bool,
    pub(crate) underline: bool,
    pub(crate) strike: bool,
    pub(crate) size: f64,
    pub(crate) name: String,
    /// `0xRRGGBB`; `None` is automatic (black).
    pub(crate) font_rgb: Option<u32>,
    /// `0xRRGGBB` solid fill; `None` is no fill.
    pub(crate) fill_rgb: Option<u32>,
    pub(crate) horizontal: String,
    pub(crate) vertical: String,
    pub(crate) wrap: bool,
    pub(crate) indent: u32,
    pub(crate) border: [BorderSideFormat; 5],
    pub(crate) locked: bool,
    pub(crate) hidden: bool,
}

/// The loaded workbook's `cellXfs`, resolved to formats.
#[derive(Debug, Clone, Default)]
pub(crate) struct LoadedFormats {
    path: String,
    xfs: Vec<CellFormat>,
    default: CellFormat,
}

fn builtin_default() -> CellFormat {
    CellFormat {
        size: 11.0,
        name: "Calibri".to_string(),
        horizontal: "general".to_string(),
        vertical: "bottom".to_string(),
        locked: true,
        ..CellFormat::default()
    }
}

impl Vm {
    /// `Range.<format property>` read. Mixed values over the range are
    /// `Null`, as in Excel.
    pub(super) fn range_format_read(
        &mut self,
        range: &RangeRef,
        property: &str,
    ) -> Result<Variant, String> {
        match property {
            "columnwidth" => return Ok(self.axis_read(range, false)),
            "rowheight" => return Ok(self.axis_read(range, true)),
            "hidden" => return self.hidden_read(range),
            _ => {}
        }
        self.ensure_loaded_formats();
        let cells = sample_cells(range);
        let mut result: Option<Variant> = None;
        for (row, col) in cells {
            let format = self.effective_format(&range.sheet, row, col);
            let value = format_property_value(&format, property)?;
            match &result {
                None => result = Some(value),
                Some(previous) if *previous == value => {}
                Some(_) => return Ok(Variant::Null),
            }
        }
        Ok(result.unwrap_or(Variant::Null))
    }

    /// `Range.<format property> = value`.
    pub(super) fn range_format_write(
        &mut self,
        range: &RangeRef,
        property: &str,
        value: &Variant,
    ) -> Result<(), String> {
        self.check_sheet_not_protected(&range.sheet, &range.sheet)?;
        match property {
            "columnwidth" => return self.axis_write(range, false, value),
            "rowheight" => return self.axis_write(range, true, value),
            "hidden" => return self.hidden_write(range, value),
            _ => {}
        }
        let edit = style_edit_for(property, value)?;
        for area in &range.areas {
            let whole_columns = area.start_row == 1 && area.end_row == MAX_WORKSHEET_ROW;
            let whole_rows = area.start_col == 1 && area.end_col == MAX_WORKSHEET_COLUMN;
            if whole_columns {
                for col in area.start_col..=area.end_col {
                    self.set_column_style_on_sheet(&range.sheet, col, &edit);
                }
            } else if whole_rows {
                for row in area.start_row..=area.end_row {
                    self.set_row_style_on_sheet(&range.sheet, row, &edit);
                }
            } else {
                if area.rows() as usize * area.cols() as usize > MAX_WRITE_CELLS {
                    return Err(format!(
                        "Range.{property}: ranges over {MAX_WRITE_CELLS} cells are not supported"
                    ));
                }
                self.set_style_on_sheet(
                    &range.sheet,
                    area.start_row,
                    area.start_col,
                    area.end_row,
                    area.end_col,
                    &edit,
                );
            }
        }
        Ok(())
    }

    /// The effective style of one cell: loaded `styles.xml` plus pending edits.
    pub(crate) fn cell_format(&mut self, sheet: &str, row: u32, col: u32) -> CellFormat {
        self.ensure_loaded_formats();
        self.effective_format(sheet, row, col)
    }

    /// Cells of `sheet` that carry a style of their own, with or without a value.
    pub(crate) fn styled_cells(&self, sheet: &str) -> Vec<(u32, u32)> {
        let xl = &self.0.xl;
        let mut cells: Vec<(u32, u32)> = xl
            .cell_style_indices
            .get(sheet)
            .into_iter()
            .flat_map(|m| m.keys().copied())
            .chain(
                xl.pending_style_attrs
                    .get(sheet)
                    .into_iter()
                    .flat_map(|m| m.keys().copied()),
            )
            .collect();
        // Whole-row and whole-column styles reach the cells in them.
        let rows = xl.pending_row_styles.get(sheet);
        let cols = xl.pending_column_styles.get(sheet);
        if rows.is_some() || cols.is_some() {
            let covered = |&&(r, c): &&(u32, u32)| {
                rows.is_some_and(|m| m.contains_key(&r)) || cols.is_some_and(|m| m.contains_key(&c))
            };
            if let Some(map) = xl.sheets.get(sheet) {
                cells.extend(map.keys().filter(covered).copied());
            }
        }
        cells.sort_unstable();
        cells.dedup();
        cells
    }

    /// Merged ranges of `sheet`, as A1 text.
    pub(crate) fn merged_ranges_text(&self, sheet: &str) -> Vec<String> {
        self.0
            .xl
            .merged_ranges
            .get(sheet)
            .into_iter()
            .flatten()
            .map(|&(a, b)| rect_text(a, b))
            .collect()
    }

    /// `(name, range)` of every table of `sheet`.
    pub(crate) fn table_ranges(&self, sheet: &str) -> Vec<(String, String)> {
        self.0
            .xl
            .tables
            .get(sheet)
            .into_iter()
            .flatten()
            .map(|t| (t.name.clone(), rect_text(t.ref_range.0, t.ref_range.1)))
            .collect()
    }

    fn effective_format(&self, sheet: &str, row: u32, col: u32) -> CellFormat {
        let loaded = self.0.xl.loaded_formats.as_deref();
        let mut format = self
            .0
            .xl
            .cell_style_indices
            .get(sheet)
            .and_then(|styles| styles.get(&(row, col)))
            .and_then(|xf| loaded.and_then(|loaded| loaded.xfs.get(*xf as usize)))
            .or(loaded.map(|loaded| &loaded.default))
            .cloned()
            .unwrap_or_else(builtin_default);
        let edits = [
            self.0
                .xl
                .pending_column_styles
                .get(sheet)
                .and_then(|styles| styles.get(&col)),
            self.0
                .xl
                .pending_row_styles
                .get(sheet)
                .and_then(|styles| styles.get(&row)),
            self.0
                .xl
                .pending_style_attrs
                .get(sheet)
                .and_then(|styles| styles.get(&(row, col))),
        ];
        for edit in edits.into_iter().flatten() {
            apply_edit(&mut format, edit);
        }
        format
    }

    /// Parse the loaded workbook's styles once per loaded file.
    fn ensure_loaded_formats(&mut self) {
        let Some(path) = self.0.xl.loaded_workbook_path.clone() else {
            self.0.xl.loaded_formats = None;
            return;
        };
        if self
            .0
            .xl
            .loaded_formats
            .as_ref()
            .is_some_and(|loaded| loaded.path == path)
        {
            return;
        }
        let xml = reader::read_raw_zip_entry_if_present(&path, "xl/styles.xml")
            .ok()
            .flatten()
            .and_then(|bytes| String::from_utf8(bytes).ok());
        let mut loaded = xml
            .map(|xml| parse_loaded_formats(&xml))
            .unwrap_or_default();
        loaded.path = path;
        self.0.xl.loaded_formats = Some(Arc::new(loaded));
    }

    fn axis_read(&self, range: &RangeRef, rows: bool) -> Variant {
        let Some(area) = range.areas.first() else {
            return Variant::Null;
        };
        let (first, last) = if rows {
            (area.start_row, area.end_row)
        } else {
            (area.start_col, area.end_col)
        };
        let size = |unit: u32| {
            if rows {
                self.0
                    .xl
                    .row_heights
                    .get(&range.sheet)
                    .and_then(|heights| heights.get(&unit))
                    .copied()
                    .unwrap_or(DEFAULT_ROW_HEIGHT)
            } else {
                self.0
                    .xl
                    .column_widths
                    .get(&range.sheet)
                    .and_then(|widths| {
                        widths
                            .iter()
                            .find(|(min, max, _)| (*min..=*max).contains(&unit))
                            .map(|(_, _, width)| *width)
                    })
                    .unwrap_or(DEFAULT_COLUMN_WIDTH)
            }
        };
        let value = size(first);
        let last = last.min(first.saturating_add(MAX_READ_CELLS as u32));
        if (first..=last).any(|unit| size(unit) != value) {
            return Variant::Null;
        }
        Variant::Float(value)
    }

    fn axis_write(&mut self, range: &RangeRef, rows: bool, value: &Variant) -> Result<(), String> {
        let size = to_f64(value)?;
        let limit = if rows { 409.0 } else { 255.0 };
        if !(0.0..=limit).contains(&size) {
            return Err(format!(
                "Unable to set the {} property: {} is outside 0..{}",
                if rows { "RowHeight" } else { "ColumnWidth" },
                size,
                limit
            ));
        }
        for area in &range.areas {
            if rows {
                for row in area.start_row..=area.end_row {
                    self.set_row_height_on_sheet(&range.sheet, row, Some(size));
                }
            } else {
                self.set_column_width_on_sheet(
                    &range.sheet,
                    area.start_col,
                    area.end_col,
                    Some(size),
                );
            }
        }
        Ok(())
    }

    fn hidden_read(&self, range: &RangeRef) -> Result<Variant, String> {
        let area = range
            .areas
            .first()
            .ok_or_else(|| "Range has no areas".to_string())?;
        let rows = whole_axis(range)?;
        let visibility = self.0.xl.sheet_visibility.get(&range.sheet);
        let hidden = |unit: u32| {
            visibility.is_some_and(|vis| {
                interval_list_contains(
                    if rows {
                        &vis.hidden_rows
                    } else {
                        &vis.hidden_columns
                    },
                    unit,
                )
            })
        };
        let (first, last) = if rows {
            (area.start_row, area.end_row)
        } else {
            (area.start_col, area.end_col)
        };
        let value = hidden(first);
        let last = last.min(first.saturating_add(MAX_READ_CELLS as u32));
        Ok(if (first..=last).all(|unit| hidden(unit) == value) {
            Variant::Boolean(value)
        } else {
            Variant::Null
        })
    }

    fn hidden_write(&mut self, range: &RangeRef, value: &Variant) -> Result<(), String> {
        let hidden = is_truthy(value);
        let rows = whole_axis(range)?;
        for area in &range.areas {
            if rows {
                for row in area.start_row..=area.end_row {
                    self.set_row_hidden_on_sheet(&range.sheet, row, hidden);
                }
            } else {
                for col in area.start_col..=area.end_col {
                    self.set_column_hidden_on_sheet(&range.sheet, col, hidden);
                }
            }
        }
        Ok(())
    }
}

/// `true` for whole rows, `false` for whole columns; anything else can't
/// be hidden (Excel's "Unable to set the Hidden property").
fn whole_axis(range: &RangeRef) -> Result<bool, String> {
    let all = |pred: &dyn Fn(&Rect) -> bool| range.areas.iter().all(pred);
    if all(&|area| area.start_col == 1 && area.end_col == MAX_WORKSHEET_COLUMN) {
        Ok(true)
    } else if all(&|area| area.start_row == 1 && area.end_row == MAX_WORKSHEET_ROW) {
        Ok(false)
    } else {
        Err(
            "Unable to set the Hidden property of the Range class: use EntireRow or EntireColumn"
                .to_string(),
        )
    }
}

fn sample_cells(range: &RangeRef) -> Vec<(u32, u32)> {
    if range.cell_count() > MAX_READ_CELLS {
        return range
            .areas
            .first()
            .map(|area| vec![(area.start_row, area.start_col)])
            .unwrap_or_default();
    }
    let mut cells = Vec::new();
    for area in &range.areas {
        for row in area.start_row..=area.end_row {
            for col in area.start_col..=area.end_col {
                cells.push((row, col));
            }
        }
    }
    cells
}

fn format_property_value(format: &CellFormat, property: &str) -> Result<Variant, String> {
    Ok(match property {
        "font.bold" => Variant::Boolean(format.bold),
        "font.italic" => Variant::Boolean(format.italic),
        "font.strikethrough" => Variant::Boolean(format.strike),
        "font.underline" => Variant::Integer(if format.underline {
            XL_UNDERLINE_SINGLE
        } else {
            XL_NONE
        }),
        "font.size" => as_number(format.size),
        "font.name" => Variant::Str(format.name.clone().into()),
        "font.color" => Variant::Integer(rgb_to_vba(format.font_rgb.unwrap_or(0))),
        "interior.color" => Variant::Integer(rgb_to_vba(format.fill_rgb.unwrap_or(0xFFFFFF))),
        "interior.colorindex" => {
            Variant::Integer(format.fill_rgb.map_or(XL_NONE, nearest_color_index))
        }
        "font.colorindex" => {
            Variant::Integer(format.font_rgb.map_or(XL_AUTOMATIC, nearest_color_index))
        }
        "indentlevel" => Variant::Integer(format.indent as i64),
        "horizontalalignment" => Variant::Integer(horizontal_constant(&format.horizontal)),
        "verticalalignment" => Variant::Integer(vertical_constant(&format.vertical)),
        "wraptext" => Variant::Boolean(format.wrap),
        other => return Err(format!("Range property '{other}' is not implemented")),
    })
}

fn as_number(value: f64) -> Variant {
    if value.fract() == 0.0 {
        Variant::Integer(value as i64)
    } else {
        Variant::Float(value)
    }
}

fn style_edit_for(property: &str, value: &Variant) -> Result<StyleAttrEdit, String> {
    let mut edit = StyleAttrEdit::default();
    let mut font = reader::FontEdit::default();
    let mut alignment = reader::AlignmentEdit::default();
    match property {
        "font.bold" => font.bold = Some(is_truthy(value)),
        "font.italic" => font.italic = Some(is_truthy(value)),
        "font.strikethrough" => font.strike = Some(is_truthy(value)),
        "font.underline" => {
            // True / xlUnderlineStyleSingle (2) / xlUnderlineStyleNone (-4142)
            font.underline = Some(match value {
                Variant::Boolean(b) => *b,
                other => {
                    let n = to_i64_rounded(other)?;
                    n != XL_NONE && n != 0
                }
            });
        }
        "font.size" => {
            let size = to_f64(value)?;
            if !(1.0..=409.0).contains(&size) {
                return Err(format!("Unable to set the Size property: {size}"));
            }
            font.size = Some(size);
        }
        "font.name" => font.name = Some(vba_to_str(value)),
        "font.color" => font.color_argb = Some(vba_to_argb(value)?),
        "font.colorindex" => {
            let index = to_i64_rounded(value)?;
            font.color_argb = Some(if index == XL_AUTOMATIC || index == XL_NONE {
                "FF000000".to_string()
            } else {
                color_index_argb(index)?
            });
        }
        "interior.color" => {
            edit.fill = Some(FillEdit {
                color_argb: vba_to_argb(value)?,
            });
        }
        // `xlNone` / `xlColorIndexNone` removes the fill.
        "interior.colorindex" => {
            let index = to_i64_rounded(value)?;
            edit.fill = Some(FillEdit {
                color_argb: if index == XL_NONE || index == XL_AUTOMATIC {
                    reader::NO_FILL.to_string()
                } else {
                    color_index_argb(index)?
                },
            });
        }
        "indentlevel" => {
            let level = to_i64_rounded(value)?;
            if !(0..=250).contains(&level) {
                return Err(format!("Unable to set the IndentLevel property: {level}"));
            }
            alignment.indent = Some(level as u32);
        }
        "horizontalalignment" => {
            alignment.horizontal = Some(horizontal_name(to_i64_rounded(value)?)?.to_string())
        }
        "verticalalignment" => {
            alignment.vertical = Some(vertical_name(to_i64_rounded(value)?)?.to_string())
        }
        "wraptext" => alignment.wrap_text = Some(is_truthy(value)),
        other => return Err(format!("Range property '{other}' can't be set here")),
    }
    if property.starts_with("font.") {
        edit.font = Some(font);
    }
    if matches!(
        property,
        "horizontalalignment" | "verticalalignment" | "wraptext" | "indentlevel"
    ) {
        edit.alignment = Some(alignment);
    }
    Ok(edit)
}

fn apply_edit(format: &mut CellFormat, edit: &StyleAttrEdit) {
    if let Some(font) = &edit.font {
        if let Some(b) = font.bold {
            format.bold = b;
        }
        if let Some(i) = font.italic {
            format.italic = i;
        }
        if let Some(u) = font.underline {
            format.underline = u;
        }
        if let Some(s) = font.strike {
            format.strike = s;
        }
        if let Some(size) = font.size {
            format.size = size;
        }
        if let Some(name) = &font.name {
            format.name = name.clone();
        }
        if let Some(color) = &font.color_argb {
            format.font_rgb = argb_to_rgb(color);
        }
    }
    if let Some(fill) = &edit.fill {
        format.fill_rgb = argb_to_rgb(&fill.color_argb);
    }
    if let Some(alignment) = &edit.alignment {
        if let Some(h) = &alignment.horizontal {
            format.horizontal = h.clone();
        }
        if let Some(v) = &alignment.vertical {
            format.vertical = v.clone();
        }
        if let Some(w) = alignment.wrap_text {
            format.wrap = w;
        }
        if let Some(indent) = alignment.indent {
            format.indent = indent;
        }
    }
    if let Some(border) = &edit.border {
        let sides = [
            &border.left,
            &border.right,
            &border.top,
            &border.bottom,
            &border.diagonal,
        ];
        for (slot, side) in format.border.iter_mut().zip(sides) {
            if let Some(side) = side {
                *slot = BorderSideFormat {
                    style: side.style.clone(),
                    rgb: side.color_argb.as_deref().and_then(argb_to_rgb),
                };
            }
        }
    }
    if let Some(protection) = &edit.protection {
        if let Some(locked) = protection.locked {
            format.locked = locked;
        }
        if let Some(hidden) = protection.hidden {
            format.hidden = hidden;
        }
    }
}

/// VBA colors are `R + G*256 + B*65536`.
fn rgb_to_vba(rgb: u32) -> i64 {
    let r = (rgb >> 16) & 0xFF;
    let g = (rgb >> 8) & 0xFF;
    let b = rgb & 0xFF;
    (r | (g << 8) | (b << 16)) as i64
}

pub(super) fn vba_to_argb(value: &Variant) -> Result<String, String> {
    let n = to_i64_rounded(value)?;
    if !(0..=0xFF_FFFF).contains(&n) {
        return Err(format!("Invalid color value {n}"));
    }
    let n = n as u32;
    let (r, g, b) = (n & 0xFF, (n >> 8) & 0xFF, (n >> 16) & 0xFF);
    Ok(format!("FF{r:02X}{g:02X}{b:02X}"))
}

/// An `FFRRGGBB` color as a VBA color number (0 when it doesn't parse).
pub(super) fn argb_to_vba(argb: &str) -> i64 {
    argb_to_rgb(argb).map_or(0, rgb_to_vba)
}

fn argb_to_rgb(argb: &str) -> Option<u32> {
    let hex = argb.trim();
    let hex = if hex.len() == 8 { &hex[2..] } else { hex };
    u32::from_str_radix(hex, 16).ok().filter(|_| hex.len() == 6)
}

fn horizontal_constant(name: &str) -> i64 {
    match name {
        "left" => -4131,
        "center" => -4108,
        "right" => -4152,
        "fill" => 5,
        "justify" => -4130,
        "centerContinuous" => 7,
        "distributed" => -4117,
        _ => 1, // xlGeneral
    }
}

fn horizontal_name(value: i64) -> Result<&'static str, String> {
    Ok(match value {
        1 => "general",
        -4131 => "left",
        -4108 => "center",
        -4152 => "right",
        5 => "fill",
        -4130 => "justify",
        7 => "centerContinuous",
        -4117 => "distributed",
        other => {
            return Err(format!(
                "Unable to set the HorizontalAlignment property: {other}"
            ));
        }
    })
}

fn vertical_constant(name: &str) -> i64 {
    match name {
        "top" => -4160,
        "center" => -4108,
        "justify" => -4130,
        "distributed" => -4117,
        _ => -4107, // xlBottom
    }
}

fn vertical_name(value: i64) -> Result<&'static str, String> {
    Ok(match value {
        -4160 => "top",
        -4108 => "center",
        -4107 => "bottom",
        -4130 => "justify",
        -4117 => "distributed",
        other => {
            return Err(format!(
                "Unable to set the VerticalAlignment property: {other}"
            ));
        }
    })
}

fn attr(tag: &str, name: &str) -> Option<String> {
    let needle = format!(" {name}=\"");
    let start = tag.find(&needle)? + needle.len();
    let end = start + tag[start..].find('"')?;
    Some(tag[start..end].to_string())
}

/// The first `<child .../>` (or open tag) named `name` inside `xml`.
fn child_tag<'a>(xml: &'a str, name: &str) -> Option<&'a str> {
    let mut from = 0;
    while let Some(rel) = xml[from..].find(&format!("<{name}")) {
        let start = from + rel;
        let after = xml[start + 1 + name.len()..].chars().next()?;
        if after == ' ' || after == '/' || after == '>' {
            let end = start + xml[start..].find('>')?;
            return Some(&xml[start..=end]);
        }
        from = start + 1;
    }
    None
}

fn flag(xml: &str, name: &str) -> bool {
    child_tag(xml, name).is_some_and(|tag| {
        attr(tag, "val").is_none_or(|v| !matches!(v.as_str(), "0" | "false" | "none"))
    })
}

fn rgb_attr(tag: Option<&str>) -> Option<u32> {
    tag.and_then(|tag| attr(tag, "rgb"))
        .and_then(|argb| argb_to_rgb(&argb))
}

/// The `left`/`right`/... children of one `<border>` record.
fn parse_border(border: &str) -> [BorderSideFormat; 5] {
    BORDER_SIDES.map(|name| {
        let Some(tag) = child_tag(border, name) else {
            return BorderSideFormat::default();
        };
        let start = tag.as_ptr() as usize - border.as_ptr() as usize;
        let inner = if tag.ends_with("/>") {
            ""
        } else {
            let rest = &border[start..];
            &rest[..rest.find(&format!("</{name}>")).unwrap_or(rest.len())]
        };
        BorderSideFormat {
            style: attr(tag, "style"),
            rgb: rgb_attr(child_tag(inner, "color")),
        }
    })
}

fn parse_loaded_formats(xml: &str) -> LoadedFormats {
    let fonts: Vec<CellFormat> = reader::extract_records(xml, "fonts", "font")
        .iter()
        .map(|font| {
            let mut format = builtin_default();
            format.bold = flag(font, "b");
            format.italic = flag(font, "i");
            format.strike = flag(font, "strike");
            format.underline = flag(font, "u");
            if let Some(size) = child_tag(font, "sz")
                .and_then(|tag| attr(tag, "val"))
                .and_then(|v| v.parse::<f64>().ok())
            {
                format.size = size;
            }
            if let Some(name) = child_tag(font, "name").and_then(|tag| attr(tag, "val")) {
                format.name = name;
            }
            format.font_rgb = rgb_attr(child_tag(font, "color"));
            format
        })
        .collect();
    let fills: Vec<Option<u32>> = reader::extract_records(xml, "fills", "fill")
        .iter()
        .map(|fill| {
            let pattern = child_tag(fill, "patternFill")?;
            if attr(pattern, "patternType").is_none_or(|p| p == "none") {
                return None;
            }
            rgb_attr(child_tag(fill, "fgColor"))
        })
        .collect();
    let borders: Vec<[BorderSideFormat; 5]> = reader::extract_records(xml, "borders", "border")
        .iter()
        .map(|border| parse_border(border))
        .collect();
    let default = fonts.first().cloned().unwrap_or_else(builtin_default);
    let xfs = reader::extract_records(xml, "cellXfs", "xf")
        .iter()
        .map(|xf| {
            let head = &xf[..xf.find('>').map_or(xf.len(), |end| end + 1)];
            let mut format = attr(head, "fontId")
                .and_then(|id| id.parse::<usize>().ok())
                .and_then(|id| fonts.get(id))
                .cloned()
                .unwrap_or_else(|| default.clone());
            format.fill_rgb = attr(head, "fillId")
                .and_then(|id| id.parse::<usize>().ok())
                .and_then(|id| fills.get(id).copied().flatten());
            if let Some(border) = attr(head, "borderId")
                .and_then(|id| id.parse::<usize>().ok())
                .and_then(|id| borders.get(id))
            {
                format.border = border.clone();
            }
            if let Some(protection) = child_tag(xf, "protection") {
                if let Some(v) = attr(protection, "locked") {
                    format.locked = v == "1" || v == "true";
                }
                format.hidden = attr(protection, "hidden").is_some_and(|v| v == "1" || v == "true");
            }
            if let Some(alignment) = child_tag(xf, "alignment") {
                if let Some(h) = attr(alignment, "horizontal") {
                    format.horizontal = h;
                }
                if let Some(v) = attr(alignment, "vertical") {
                    format.vertical = v;
                }
                format.wrap = attr(alignment, "wrapText").is_some_and(|v| v == "1" || v == "true");
                format.indent = attr(alignment, "indent")
                    .and_then(|v| v.parse().ok())
                    .unwrap_or(0);
            }
            format
        })
        .collect();
    LoadedFormats {
        path: String::new(),
        xfs,
        default,
    }
}

fn rect_text((r1, c1): (u32, u32), (r2, c2): (u32, u32)) -> String {
    format!(
        "{}{r1}:{}{r2}",
        crate::a1::column_letters(c1),
        crate::a1::column_letters(c2)
    )
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::parser;

    fn messages(vm: &mut Vm, body: &str) -> Vec<String> {
        let program = parser::parse(&format!("Sub T()\n{body}\nEnd Sub\n")).unwrap();
        vm.run_sub(&program, "t").unwrap();
        vm.take_messages()
    }

    #[test]
    fn format_properties_read_back_what_was_written() {
        let mut vm = Vm::new();
        let out = messages(
            &mut vm,
            "Range(\"A1\").Font.Bold = True\n\
             Range(\"A1:B2\").Interior.Color = RGB(255, 0, 0)\n\
             Cells(2, 2).Font.Size = 14\n\
             Range(\"A1\").HorizontalAlignment = xlCenter\n\
             Range(\"A1\").WrapText = True\n\
             Columns(\"B\").ColumnWidth = 20\n\
             Rows(3).RowHeight = 30\n\
             Rows(4).Hidden = True\n\
             MsgBox Range(\"A1\").Font.Bold & \" \" & Range(\"B1\").Font.Bold & \" \" & IsNull(Range(\"A1:B1\").Font.Bold)\n\
             MsgBox Range(\"B2\").Interior.Color & \" \" & Range(\"C3\").Interior.Color & \" \" & Range(\"B2\").Font.Size & \" \" & Range(\"A1\").Font.Name\n\
             MsgBox (Range(\"A1\").HorizontalAlignment = xlCenter) & \" \" & Range(\"A1\").WrapText & \" \" & Range(\"B9\").ColumnWidth & \" \" & Range(\"A3\").RowHeight & \" \" & Rows(4).Hidden & \" \" & Rows(5).Hidden",
        );
        assert_eq!(
            out,
            [
                "True False True",
                "255 16777215 14 Calibri",
                "True True 20 30 True False"
            ]
        );
        // Writes are also queued for save.
        assert!(vm.xl.pending_style_attrs["sheet1"].contains_key(&(1, 1)));
    }

    #[test]
    fn with_font_variables_selection_and_with_cells_qualifiers() {
        let mut vm = Vm::new();
        let out = messages(
            &mut vm,
            "With Range(\"A1:B1\").Font\n\
             .Bold = True\n\
             .Color = vbBlue\n\
             End With\n\
             Set r = Range(\"C1\")\n\
             r.Font.Italic = True\n\
             With r.Interior\n\
             .Color = vbYellow\n\
             End With\n\
             Range(\"D1:E2\").Select\n\
             Selection.Font.Underline = xlUnderlineStyleSingle\n\
             ActiveCell.Value = 7\n\
             With ActiveSheet\n\
             .Cells(5, 1).Font.Bold = True\n\
             End With\n\
             MsgBox Range(\"B1\").Font.Bold & \" \" & Range(\"B1\").Font.Color & \" \" & r.Font.Italic & \" \" & r.Interior.Color\n\
             MsgBox Range(\"E2\").Font.Underline & \" \" & ActiveCell.Address & \" \" & Selection.Address & \" \" & Range(\"D1\").Value\n\
             MsgBox Range(\"A5\").Font.Bold & \" [\" & Range(\"A5\").Value & \"]\"",
        );
        assert_eq!(
            out,
            ["True 16711680 True 65535", "2 $D$1 $D$1:$E$2 7", "True []"]
        );
    }

    #[test]
    fn single_line_for_each_over_a_range_variable() {
        let mut vm = Vm::new();
        let out = messages(
            &mut vm,
            "Set r = Range(\"A1:B2\")\n\
             For Each c In r: c.Value = c.Row * 10 + c.Column: Next\n\
             Range(\"A1:A2\").Select\n\
             n = 0\n\
             For Each c In Selection: n = n + c.Value: Next c\n\
             MsgBox Range(\"B2\").Value & \" \" & n",
        );
        assert_eq!(out, ["22 32"]);
    }

    #[test]
    fn list_objects_count_counts_the_sheet_tables() {
        let mut vm = Vm::new();
        vm.ensure_sheet("sheet1");
        let table = reader::TableDef {
            name: "Table1".to_string(),
            display_name: "Table1".to_string(),
            ref_range: ((1, 1), (3, 2)),
            header_row_count: 1,
            totals_row_count: 0,
            totals_row_shown: true,
            columns: vec![],
            style_name: None,
            auto_filter_ref: None,
            autofilter_columns: Vec::new(),
            source_part: String::new(),
            pending_edits: Vec::new(),
        };
        vm.xl.tables.insert("sheet1".to_string(), vec![table]);
        let out = messages(
            &mut vm,
            "Set ws = ActiveSheet\n\
             MsgBox ActiveSheet.ListObjects.Count & ws.ListObjects.Count & Worksheets(1).ListObjects.Count\n\
             With ws\n\
             MsgBox .ListObjects.Count\n\
             End With",
        );
        assert_eq!(out, ["111", "1"]);
    }

    #[test]
    fn on_time_runs_queued_procedures_after_the_macro() {
        let source = "Sub T()\n\
             Application.OnTime Now + TimeValue(\"00:00:05\"), \"Later\"\n\
             Application.OnTime Now + TimeValue(\"00:00:01\"), \"Sooner\"\n\
             Application.OnTime Now + 1, \"Cancelled\"\n\
             Application.OnTime Now + 1, \"Cancelled\", , False\n\
             MsgBox \"main\"\n\
             End Sub\n\
             Sub Later()\nMsgBox \"later\"\nEnd Sub\n\
             Sub Sooner()\nMsgBox \"sooner\"\nEnd Sub\n\
             Sub Cancelled()\nMsgBox \"cancelled\"\nEnd Sub\n\
             Sub Again()\nApplication.OnTime Now, \"Again\"\nEnd Sub\n";
        let program = parser::parse(source).unwrap();
        let mut vm = Vm::new();
        vm.run_sub(&program, "t").unwrap();
        assert_eq!(vm.take_messages(), ["main", "sooner", "later"]);
        let err = vm.run_sub(&program, "again").unwrap_err();
        assert!(err.contains("keeps rescheduling"), "{err}");
    }

    #[test]
    fn type_name_of_a_class_instance_keeps_its_case() {
        let class = parser::parse("Attribute VB_Name = \"MyCounter\"\nPublic n As Long\n").unwrap();
        let mut class = class;
        class.is_class_module = true;
        let module = parser::parse(
            "Sub T()\nDim c As MyCounter\nSet c = New MyCounter\nMsgBox TypeName(c)\nEnd Sub\n",
        )
        .unwrap();
        let mut vm = Vm::new();
        vm.run_sub_multi(
            &[
                ("MyCounter".to_string(), class),
                ("Module1".to_string(), module),
            ],
            "T",
        )
        .unwrap();
        assert_eq!(vm.take_messages(), ["MyCounter"]);
    }

    #[test]
    fn colors_round_trip_between_vba_and_argb() {
        assert_eq!(vba_to_argb(&Variant::Integer(255)).unwrap(), "FFFF0000");
        assert_eq!(rgb_to_vba(argb_to_rgb("FFFF0000").unwrap()), 255);
        assert_eq!(rgb_to_vba(argb_to_rgb("FF0000FF").unwrap()), 0xFF0000);
    }

    #[test]
    fn loaded_styles_resolve_fonts_fills_and_alignment() {
        let xml = r#"<styleSheet><fonts count="2"><font><sz val="11"/><name val="Aptos"/></font><font><b/><i val="0"/><sz val="14"/><color rgb="FF00FF00"/><name val="Arial"/></font></fonts><fills><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FFFFFF00"/></patternFill></fill></fills><cellXfs><xf fontId="0" fillId="0"/><xf fontId="1" fillId="2"><alignment horizontal="center" wrapText="1"/></xf></cellXfs></styleSheet>"#;
        let loaded = parse_loaded_formats(xml);
        assert_eq!(loaded.default.name, "Aptos");
        let xf = &loaded.xfs[1];
        assert!(xf.bold && !xf.italic && xf.wrap);
        assert_eq!(xf.size, 14.0);
        assert_eq!(xf.font_rgb, Some(0x00FF00));
        assert_eq!(xf.fill_rgb, Some(0xFFFF00));
        assert_eq!(xf.horizontal, "center");
    }
}
