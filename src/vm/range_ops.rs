//! Range methods for tidying a report: `AutoFit`, `Replace`,
//! `RemoveDuplicates`, `AddComment` / `ClearComments`, and
//! `Worksheet.Hyperlinks.Add`.

use super::object_chain::{MAX_COL, MAX_ROW, display_text};
use super::*;

/// Excel's widest column.
const MAX_COLUMN_WIDTH: f64 = 255.0;

impl Vm {
    /// `area` limited to the sheet's used range (whole rows / columns).
    pub(super) fn used_part(&self, sheet: &str, area: Rect) -> Option<Rect> {
        let ((r1, c1), (r2, c2)) = self.sheet_used_range(sheet)?;
        let rect = Rect {
            start_row: area.start_row.max(r1),
            start_col: area.start_col.max(c1),
            end_row: area.end_row.min(r2),
            end_col: area.end_col.min(c2),
        };
        (rect.start_row <= rect.end_row && rect.start_col <= rect.end_col).then_some(rect)
    }

    fn cell_content(&self, sheet: &str, row: u32, col: u32) -> Option<CellContent> {
        self.0
            .xl
            .sheets
            .get(sheet)
            .and_then(|cells| cells.get(&(row, col)))
            .cloned()
    }

    /// `Columns("A:G").AutoFit` / `Rows(1).AutoFit` / `r.Columns.AutoFit`:
    /// a column gets the width of its widest displayed text (East Asian
    /// characters count double); a row loses its fixed height.
    pub(super) fn range_autofit(&mut self, range: &RangeRef) -> Result<(), String> {
        self.check_sheet_not_protected(&range.sheet, &range.sheet)?;
        for area in range.areas.clone() {
            let whole_rows = area.start_col == 1 && area.end_col == MAX_COL;
            let whole_cols = area.start_row == 1 && area.end_row == MAX_ROW;
            if whole_rows && !whole_cols {
                for row in area.start_row..=area.end_row.min(MAX_ROW) {
                    self.set_row_height_on_sheet(&range.sheet, row, None);
                }
                continue;
            }
            let Some(used) = self.used_part(&range.sheet, area) else {
                continue;
            };
            for col in used.start_col..=used.end_col {
                let mut widest = 0usize;
                for row in used.start_row..=used.end_row {
                    let Some(value) = self
                        .0
                        .xl
                        .sheets
                        .get(&range.sheet)
                        .and_then(|cells| cells.get(&(row, col)))
                        .map(|content| &content.value)
                    else {
                        continue;
                    };
                    let format = self.range_number_format(&range.sheet, row, col);
                    // Unformatted text shows as it is: no copy needed.
                    widest = widest.max(match (value, format.as_deref()) {
                        (Variant::Str(text), None) => display_width(text),
                        _ => display_width(&display_text(value, format.as_deref())),
                    });
                }
                if widest > 0 {
                    let width = (widest as f64 * 1.1 + 1.0).min(MAX_COLUMN_WIDTH);
                    let width = (width * 100.0).round() / 100.0;
                    self.set_column_width_on_sheet(&range.sheet, col, col, Some(width));
                }
            }
        }
        Ok(())
    }

    /// `r.Replace What, Replacement, [LookAt], [SearchOrder], [MatchCase]`:
    /// in values and formulas, as Excel's Replace All.
    pub(super) fn range_replace(&mut self, range: &RangeRef, args: &[Expr]) -> Result<(), String> {
        let values = self.chain_args(
            args,
            &[
                "what",
                "replacement",
                "lookat",
                "searchorder",
                "matchcase",
                "matchbyte",
                "searchformat",
                "replaceformat",
            ],
            "Range.Replace",
        )?;
        let what = values[0]
            .as_ref()
            .map(vba_to_str)
            .ok_or("Range.Replace requires What")?;
        let replacement = values[1]
            .as_ref()
            .map(vba_to_str)
            .ok_or("Range.Replace requires Replacement")?;
        if what.is_empty() {
            return Ok(());
        }
        // xlWhole 1, xlPart 2 (the default).
        let whole = values[2]
            .as_ref()
            .map(to_i64_rounded)
            .transpose()?
            .is_some_and(|n| n == 1);
        let match_case = values[4].as_ref().is_some_and(is_truthy);
        // Compiled once for the whole range; a pattern too large to compile
        // changes nothing.
        let pattern = replace_regex(&what, whole, match_case);
        let replace = |text: &str| -> Option<String> {
            let out = pattern
                .as_ref()?
                .replace_all(text, regex::NoExpand(&replacement));
            (out != text).then(|| out.into_owned())
        };
        self.check_sheet_not_protected(&range.sheet, &range.sheet)?;
        for area in range.areas.clone() {
            let Some(used) = self.used_part(&range.sheet, area) else {
                continue;
            };
            for row in used.start_row..=used.end_row {
                for col in used.start_col..=used.end_col {
                    let Some(content) = self.cell_content(&range.sheet, row, col) else {
                        continue;
                    };
                    let cell = RangeRef::single(
                        range.sheet.clone(),
                        Rect {
                            start_row: row,
                            start_col: col,
                            end_row: row,
                            end_col: col,
                        },
                    );
                    if let Some(formula) = &content.formula {
                        let body = formula.trim_start_matches('=');
                        if let Some(new) = replace(body) {
                            self.write_range_ref_value(
                                &cell,
                                true,
                                &Variant::Str(format!("={new}").into()),
                            )?;
                        }
                        continue;
                    }
                    let text = match &content.value {
                        Variant::Str(s) => s.clone(),
                        Variant::Integer(_) | Variant::Float(_) => {
                            vba_to_str(&content.value).into()
                        }
                        _ => continue,
                    };
                    if let Some(new) = replace(&text) {
                        // A replaced number stays a number when it still reads as one.
                        let value = match (&content.value, new.trim().parse::<f64>()) {
                            (Variant::Str(_), _) | (_, Err(_)) => Variant::Str(new.into()),
                            (_, Ok(n)) if n.fract() == 0.0 && n.abs() < 1e15 => {
                                Variant::Integer(n as i64)
                            }
                            (_, Ok(n)) => Variant::Float(n),
                        };
                        self.write_range_ref_value(&cell, false, &value)?;
                    }
                }
            }
        }
        Ok(())
    }

    /// `r.RemoveDuplicates Columns:=Array(1, 3), Header:=xlYes`: keeps the
    /// first row of each distinct key (text compared case-insensitively),
    /// moves the kept rows up and clears the rest of the range.
    pub(super) fn range_remove_duplicates(
        &mut self,
        range: &RangeRef,
        args: &[Expr],
    ) -> Result<(), String> {
        let values = self.chain_args(args, &["columns", "header"], "Range.RemoveDuplicates")?;
        let area = *range
            .single_rect()
            .ok_or("Range.RemoveDuplicates: multi-area range")?;
        let Some(used) = self.used_part(&range.sheet, area) else {
            return Ok(());
        };
        let area = Rect {
            start_row: area.start_row,
            end_row: used.end_row,
            ..area
        };
        let width = area.cols() as i64;
        let mut columns: Vec<usize> = match &values[0] {
            None => (0..width as usize).collect(),
            Some(Variant::Array(items)) => items
                .iter()
                .map(to_i64_rounded)
                .collect::<Result<Vec<_>, _>>()?
                .into_iter()
                .map(|n| column_offset(n, width))
                .collect::<Result<_, _>>()?,
            Some(Variant::VbaArray(array)) => array
                .elements
                .iter()
                .map(to_i64_rounded)
                .collect::<Result<Vec<_>, _>>()?
                .into_iter()
                .map(|n| column_offset(n, width))
                .collect::<Result<_, _>>()?,
            Some(other) => vec![column_offset(to_i64_rounded(other)?, width)?],
        };
        columns.dedup();
        let cell = |vm: &Vm, row: u32, col: u32| {
            vm.cell_content(&range.sheet, row, col)
                .map(|c| c.value)
                .unwrap_or(Variant::Empty)
        };
        // xlYes 1, xlNo 2, xlGuess 0 (a header when the first row is all text).
        let header = match values[1].as_ref().map(to_i64_rounded).transpose()? {
            Some(1) => true,
            Some(0) => (area.start_col..=area.end_col)
                .all(|col| matches!(cell(self, area.start_row, col), Variant::Str(_))),
            _ => false,
        };
        let first = area.start_row + u32::from(header);
        if first > area.end_row {
            return Ok(());
        }
        let mut seen = HashSet::new();
        let mut kept: Vec<Vec<Variant>> = Vec::new();
        for row in first..=area.end_row {
            let values: Vec<Variant> = (area.start_col..=area.end_col)
                .map(|col| cell(self, row, col))
                .collect();
            let key: Vec<String> = columns
                .iter()
                .map(|&i| match &values[i] {
                    Variant::Str(s) => format!("s{}", s.to_lowercase()),
                    other => format!("v{}", vba_to_str(other)),
                })
                .collect();
            if seen.insert(key) {
                kept.push(values);
            }
        }
        let total = (area.end_row - first + 1) as usize;
        if kept.len() == total {
            return Ok(());
        }
        let cols = area.cols() as usize;
        let mut flat = Vec::with_capacity(total * cols);
        for row in &kept {
            flat.extend(row.iter().cloned());
        }
        flat.resize(total * cols, Variant::Empty);
        let body = Rect {
            start_row: first,
            ..area
        };
        let value = range_value_array(total as u32, cols as u32, flat);
        self.write_range_ref_value(&RangeRef::single(range.sheet.clone(), body), false, &value)
    }

    /// `r.AddComment "text"` on the top-left cell (an error when it already
    /// has one, as in Excel).
    pub(super) fn range_add_comment(
        &mut self,
        range: &RangeRef,
        args: &[Expr],
    ) -> Result<(), String> {
        let values = self.chain_args(args, &["text"], "Range.AddComment")?;
        let text = values[0].as_ref().map(vba_to_str).unwrap_or_default();
        let area = range.areas.first().ok_or("Range has no areas")?;
        let (row, col) = (area.start_row, area.start_col);
        if self.comment_on_sheet(&range.sheet, row, col).is_some() {
            return Err(
                "Application-defined or object-defined error: the cell already has a comment"
                    .to_string(),
            );
        }
        self.set_comment_on_sheet(
            &range.sheet,
            row,
            col,
            Some(CommentSpec {
                text,
                author: String::new(),
            }),
        );
        Ok(())
    }

    /// `r.ClearComments`: every note in the range.
    pub(super) fn range_clear_comments(&mut self, range: &RangeRef) -> Result<(), String> {
        let cells: Vec<(u32, u32)> = self
            .comments_on_sheet(&range.sheet)
            .into_iter()
            .map(|(cell, _)| cell)
            .filter(|&(row, col)| {
                range.areas.iter().any(|a| {
                    (a.start_row..=a.end_row).contains(&row)
                        && (a.start_col..=a.end_col).contains(&col)
                })
            })
            .collect();
        for (row, col) in cells {
            self.set_comment_on_sheet(&range.sheet, row, col, None);
        }
        Ok(())
    }

    /// `ws.Hyperlinks.Add Anchor:=Range("A1"), Address:="https://...",
    /// SubAddress:="'Sheet'!A1", ScreenTip:=..., TextToDisplay:=...`.
    pub(super) fn hyperlinks_add(&mut self, sheet: &str, args: &[Expr]) -> Result<(), String> {
        let mut anchor = None;
        let mut rest = Vec::new();
        for (position, arg) in args.iter().enumerate() {
            match arg {
                Expr::NamedArg { name, value } if name == "anchor" => anchor = Some(value.as_ref()),
                other if position == 0 && !matches!(other, Expr::NamedArg { .. }) => {
                    anchor = Some(other)
                }
                other => rest.push(other.clone()),
            }
        }
        let anchor = anchor.ok_or("Hyperlinks.Add requires Anchor")?;
        let ObjectRef::Range(range) = self.expr_to_object(anchor)? else {
            return Err("Hyperlinks.Add: Anchor must be a Range".to_string());
        };
        if range.sheet != sheet {
            return Err("Hyperlinks.Add: Anchor must be on the same sheet".to_string());
        }
        let values = self.chain_args(
            &rest,
            &["address", "subaddress", "screentip", "texttodisplay"],
            "Hyperlinks.Add",
        )?;
        let text = |i: usize| values[i].as_ref().map(vba_to_str).filter(|s| !s.is_empty());
        let target = match (text(0), text(1)) {
            (Some(url), _) => HyperlinkTarget::Url(url),
            (None, Some(location)) => HyperlinkTarget::Location(location),
            (None, None) => return Err("Hyperlinks.Add requires Address or SubAddress".to_string()),
        };
        let display = text(3);
        let area = *range.areas.first().ok_or("Range has no areas")?;
        let shown = display.clone().or_else(|| match &target {
            HyperlinkTarget::Url(url) => Some(url.clone()),
            HyperlinkTarget::Location(location) => Some(location.clone()),
        });
        // The anchor cell shows TextToDisplay (or the address) when it is empty
        // or TextToDisplay is given, as in Excel.
        let current = self.cell_content(sheet, area.start_row, area.start_col);
        let empty = current.is_none_or(|c| matches!(c.value, Variant::Empty));
        if let Some(shown) = shown
            && (empty || display.is_some())
        {
            let cell = RangeRef::single(
                sheet.to_string(),
                Rect {
                    end_row: area.start_row,
                    end_col: area.start_col,
                    ..area
                },
            );
            self.write_range_ref_value(&cell, false, &Variant::Str(shown.into()))?;
        }
        self.set_hyperlink_on_sheet(
            sheet,
            area.start_row,
            area.start_col,
            Some(HyperlinkSpec {
                target,
                tooltip: text(2),
                display,
            }),
        );
        Ok(())
    }
}

/// Display width of `text`: East Asian wide and fullwidth characters count 2
/// (same ranges as `stream_writer::display_width`, which is feature-gated).
fn display_width(text: &str) -> usize {
    if text.is_ascii() {
        return text.len();
    }
    text.chars()
        .map(|c| {
            let c = c as u32;
            let wide = matches!(c,
                0x1100..=0x115F
                | 0x2E80..=0x303E
                | 0x3041..=0x33FF
                | 0x3400..=0x4DBF
                | 0x4E00..=0x9FFF
                | 0xA000..=0xA4CF
                | 0xA960..=0xA97F
                | 0xAC00..=0xD7A3
                | 0xF900..=0xFAFF
                | 0xFE10..=0xFE19
                | 0xFE30..=0xFE6F
                | 0xFF00..=0xFF60
                | 0xFFE0..=0xFFE6
                | 0x1F300..=0x1F64F
                | 0x1F900..=0x1F9FF
                | 0x20000..=0x3FFFD);
            if wide { 2 } else { 1 }
        })
        .sum()
}

/// A 1-based `Columns:=` entry as an offset into the range.
fn column_offset(n: i64, width: i64) -> Result<usize, String> {
    if (1..=width).contains(&n) {
        Ok((n - 1) as usize)
    } else {
        Err(format!(
            "Range.RemoveDuplicates: column {n} is outside the range"
        ))
    }
}

/// Excel's Replace pattern: `*` and `?` are wildcards, `~` escapes them;
/// `whole` matches only the whole text.
fn replace_regex(what: &str, whole: bool, match_case: bool) -> Option<regex::Regex> {
    let pattern = wildcard_regex(what, whole);
    let pattern = if match_case {
        pattern
    } else {
        format!("(?i){pattern}")
    };
    regex::Regex::new(&pattern).ok()
}

#[cfg(test)]
fn replace_text(
    text: &str,
    what: &str,
    replacement: &str,
    whole: bool,
    match_case: bool,
) -> String {
    match replace_regex(what, whole, match_case) {
        Some(re) => re
            .replace_all(text, regex::NoExpand(replacement))
            .into_owned(),
        None => text.to_string(),
    }
}

fn wildcard_regex(what: &str, whole: bool) -> String {
    let mut out = String::new();
    let mut chars = what.chars();
    while let Some(c) = chars.next() {
        match c {
            '~' => match chars.next() {
                Some(next) => out.push_str(&regex::escape(&next.to_string())),
                None => out.push('~'),
            },
            '*' => out.push_str(".*?"),
            '?' => out.push('.'),
            other => out.push_str(&regex::escape(&other.to_string())),
        }
    }
    if whole {
        // `.*?` must still cover the whole text when anchored.
        format!("^(?s:{})$", out.replace(".*?", ".*"))
    } else {
        format!("(?s:{out})")
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn replace_text_follows_excel_wildcards() {
        assert_eq!(
            replace_text("売上高", "売上高", "売上", true, false),
            "売上"
        );
        assert_eq!(
            replace_text("売上高計", "売上高", "売上", true, false),
            "売上高計"
        );
        assert_eq!(
            replace_text("売上高計", "売上高", "売上", false, false),
            "売上計"
        );
        assert_eq!(replace_text("ABC abc", "abc", "x", false, false), "x x");
        assert_eq!(replace_text("ABC abc", "abc", "x", false, true), "ABC x");
        assert_eq!(replace_text("a*b", "~*", "+", false, false), "a+b");
        assert_eq!(
            replace_text("2026年1月", "1?", "01", false, false),
            "2026年01"
        );
        assert_eq!(replace_text("(株)山田", "(株)*", "$1", true, false), "$1");
    }
}
