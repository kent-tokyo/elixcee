//! VBA filtering: `Range.AutoFilter` (comparison, wildcard, two-condition,
//! value-list and top-N criteria), the `AutoFilter` object,
//! `Worksheet.ShowAllData` / `AutoFilterMode` / `FilterMode`, and
//! `Range.AdvancedFilter` (in place or copied, with `Unique:=True`).
//!
//! Criteria are stored in the same `FilterCriteria` model the Python filter
//! API uses, so a filter set from VBA is saved as a real `<autoFilter>`.

use super::merge::to_merge_rect;
use super::*;
use crate::CellMap;

/// The `AutoFilter` object of a worksheet (`table: None`) or of a table.
#[derive(Debug, Clone, PartialEq)]
pub struct AutoFilterRef {
    pub sheet: String,
    pub table: Option<String>,
}

// XlAutoFilterOperator
const XL_AND: i64 = 1;
const XL_OR: i64 = 2;
const XL_TOP10_ITEMS: i64 = 3;
const XL_BOTTOM10_ITEMS: i64 = 4;
const XL_TOP10_PERCENT: i64 = 5;
const XL_BOTTOM10_PERCENT: i64 = 6;
const XL_FILTER_VALUES: i64 = 7;
// XlFilterAction
const XL_FILTER_IN_PLACE: i64 = 1;
const XL_FILTER_COPY: i64 = 2;

const AUTOFILTER_FAILED: &str = "AutoFilter method of Range class failed (Error 1004)";
const ADVANCED_FILTER_FAILED: &str = "AdvancedFilter method of Range class failed (Error 1004)";

/// What one `Range.AutoFilter Field:=n, ...` call does to column `n`.
enum ColumnFilter {
    Set(FilterCriteria),
    Clear,
    /// A criteria kind the filter model doesn't hold (cell color, icon,
    /// dynamic). Reported as skipped rather than guessed.
    Unsupported(String),
}

fn rects_intersect(a: MergeRect, b: Rect) -> bool {
    let ((r1, c1), (r2, c2)) = a;
    r1 <= b.end_row && b.start_row <= r2 && c1 <= b.end_col && b.start_col <= c2
}

/// The items of a criteria argument: an `Array(...)` or a single value.
fn criteria_items(value: &Variant) -> Vec<Variant> {
    match value {
        Variant::Array(items) => items.to_vec(),
        Variant::VbaArray(array) => array.elements.clone(),
        other => vec![other.clone()],
    }
}

/// `">=10"` -> `("greaterThanOrEqual", "10")`; no operator -> `None`.
fn split_operator(text: &str) -> (Option<&'static str>, &str) {
    for (prefix, op) in [
        (">=", "greaterThanOrEqual"),
        ("<=", "lessThanOrEqual"),
        ("<>", "notEqual"),
        (">", "greaterThan"),
        ("<", "lessThan"),
        ("=", "equal"),
    ] {
        if let Some(rest) = text.strip_prefix(prefix) {
            return (Some(op), rest);
        }
    }
    (None, text)
}

/// One condition as Excel stores it: `"<>"` (not blank) becomes `notEqual`
/// a single space, the value Excel itself writes.
fn condition(text: &str) -> (String, String) {
    match split_operator(text) {
        (Some("notEqual"), "") => ("notEqual".to_string(), " ".to_string()),
        (Some(op), rest) => (op.to_string(), rest.to_string()),
        (None, rest) => ("equal".to_string(), rest.to_string()),
    }
}

/// `Criteria1` alone: a plain value is a value-list filter, `"="` means
/// blanks, anything with an operator or a wildcard is a custom filter.
fn single_criterion(text: &str) -> FilterCriteria {
    match split_operator(text) {
        (None, "") | (Some("equal"), "") => FilterCriteria::Blank,
        (None, value) if !value.contains(['*', '?']) => {
            FilterCriteria::Values(vec![value.to_string()])
        }
        _ => {
            let (op1, val1) = condition(text);
            FilterCriteria::Custom {
                op1,
                val1,
                and: true,
                op2: None,
                val2: None,
            }
        }
    }
}

/// `Criteria2:=Array(level, date, ...)` with `xlFilterValues`: one date
/// group per pair (level 0 = year, 1 = month, 2 = day, 3 = hour, 4 = minute,
/// 5 = second).
fn date_groups(items: &[Variant]) -> Result<Vec<DateGroupItem>, String> {
    if !items.len().is_multiple_of(2) {
        return Err(AUTOFILTER_FAILED.to_string());
    }
    items
        .chunks(2)
        .map(|pair| {
            let level = to_f64(&pair[0])? as i64;
            let serial = match &pair[1] {
                Variant::Str(text) => {
                    parse_vba_date_string(text).ok_or_else(|| AUTOFILTER_FAILED.to_string())?
                }
                other => to_f64(other)?,
            };
            let (y, m, d) = crate::types::serial_to_ymd(serial.floor() as i64);
            let seconds = ((serial - serial.floor()) * 86400.0).round() as u32;
            let (grouping, depth) = match level {
                0 => ("year", 1),
                1 => ("month", 2),
                2 => ("day", 3),
                3 => ("hour", 4),
                4 => ("minute", 5),
                5 => ("second", 6),
                _ => return Err(AUTOFILTER_FAILED.to_string()),
            };
            Ok(DateGroupItem {
                year: Some(y),
                month: (depth >= 2).then_some(m),
                day: (depth >= 3).then_some(d),
                hour: (depth >= 4).then_some(seconds / 3600),
                minute: (depth >= 5).then_some(seconds % 3600 / 60),
                second: (depth >= 6).then_some(seconds % 60),
                date_time_grouping: grouping.to_string(),
            })
        })
        .collect()
}

/// The criteria `Range.AutoFilter` sets for one column.
fn column_filter(
    criteria1: Option<&Variant>,
    operator: Option<i64>,
    criteria2: Option<&Variant>,
) -> Result<ColumnFilter, String> {
    let text = |value: &Variant| vba_to_str(value);
    match operator {
        None | Some(XL_AND) | Some(XL_OR) => {
            let Some(criteria1) = criteria1 else {
                return Ok(match criteria2 {
                    Some(criteria2) => ColumnFilter::Set(single_criterion(&text(criteria2))),
                    None => ColumnFilter::Clear,
                });
            };
            let items = criteria_items(criteria1);
            if items.len() > 1 {
                // An array without xlFilterValues: Excel takes its values too.
                return Ok(ColumnFilter::Set(value_list(&items)));
            }
            let first = text(&items[0]);
            match criteria2 {
                None => Ok(ColumnFilter::Set(single_criterion(&first))),
                Some(criteria2) => {
                    let (op1, val1) = condition(&first);
                    let (op2, val2) = condition(&text(criteria2));
                    Ok(ColumnFilter::Set(FilterCriteria::Custom {
                        op1,
                        val1,
                        and: operator != Some(XL_OR),
                        op2: Some(op2),
                        val2: Some(val2),
                    }))
                }
            }
        }
        Some(
            op @ (XL_TOP10_ITEMS | XL_BOTTOM10_ITEMS | XL_TOP10_PERCENT | XL_BOTTOM10_PERCENT),
        ) => {
            let val = match criteria1 {
                Some(value) => to_f64(value)?,
                None => 10.0,
            };
            if !(1.0..=500.0).contains(&val) {
                return Err(AUTOFILTER_FAILED.to_string());
            }
            Ok(ColumnFilter::Set(FilterCriteria::Top10 {
                top: matches!(op, XL_TOP10_ITEMS | XL_TOP10_PERCENT),
                percent: matches!(op, XL_TOP10_PERCENT | XL_BOTTOM10_PERCENT),
                val,
            }))
        }
        Some(XL_FILTER_VALUES) => match (criteria1, criteria2) {
            (Some(values), None) => Ok(ColumnFilter::Set(value_list(&criteria_items(values)))),
            (None, Some(dates)) => Ok(ColumnFilter::Set(FilterCriteria::DateGroup(date_groups(
                &criteria_items(dates),
            )?))),
            (Some(_), Some(_)) => Ok(ColumnFilter::Unsupported(
                "AutoFilter with both values and date groups is not modeled".to_string(),
            )),
            (None, None) => Ok(ColumnFilter::Clear),
        },
        Some(other) => Ok(ColumnFilter::Unsupported(format!(
            "AutoFilter Operator:={} (cell color, font color, icon or dynamic filter) is not modeled",
            other
        ))),
    }
}

/// `Array("East", "=North")`: the values a value-list filter keeps. An
/// item `"="` keeps blanks too.
fn value_list(items: &[Variant]) -> FilterCriteria {
    let values: Vec<String> = items
        .iter()
        .map(|item| {
            let text = vba_to_str(item);
            text.strip_prefix('=').map(str::to_string).unwrap_or(text)
        })
        .collect();
    if values.len() == 1 && values[0].is_empty() {
        return FilterCriteria::Blank;
    }
    FilterCriteria::Values(values)
}

impl Vm {
    /// `<range>.AutoFilter [Field], [Criteria1], [Operator], [Criteria2],
    /// [SubField], [VisibleDropDown]`.
    pub(super) fn range_autofilter(
        &mut self,
        range: RangeRef,
        args: &[Expr],
    ) -> Result<(), String> {
        let values = self.chain_args(
            args,
            &[
                "field",
                "criteria1",
                "operator",
                "criteria2",
                "subfield",
                "visibledropdown",
            ],
            "Range.AutoFilter",
        )?;
        let area = *range
            .single_rect()
            .ok_or_else(|| AUTOFILTER_FAILED.to_string())?;
        let sheet = range.sheet.clone();
        self.check_sheet_not_protected(&sheet, &sheet)?;
        let field = values[0].as_ref().map(to_f64).transpose()?;
        let operator = values[2]
            .as_ref()
            .map(to_f64)
            .transpose()?
            .map(|op| op as i64);
        let filter = match field {
            Some(_) => Some(column_filter(
                values[1].as_ref(),
                operator,
                values[3].as_ref(),
            )?),
            None if values[1].is_some() || values[3].is_some() => {
                return Err(AUTOFILTER_FAILED.to_string());
            }
            None => None,
        };
        if let Some(table) = self.table_containing(&sheet, area) {
            return self.table_autofilter(&sheet, &table, field, filter);
        }

        let existing = self.0.xl.autofilters.get(&sheet).map(|af| af.ref_range);
        let Some(field) = field else {
            // A bare `.AutoFilter` turns the sheet's filter off when there
            // is one, and on otherwise.
            if existing.is_some() {
                self.remove_autofilter_on_sheet(&sheet);
            } else {
                let list = self.autofilter_list(&sheet, area);
                self.add_autofilter_on_sheet(&sheet, list);
            }
            return Ok(());
        };
        let list = match existing {
            Some(current) if rects_intersect(current, area) => current,
            _ => {
                if existing.is_some() {
                    self.remove_autofilter_on_sheet(&sheet);
                }
                let list = self.autofilter_list(&sheet, area);
                self.add_autofilter_on_sheet(&sheet, list);
                list
            }
        };
        let width = list.1.1 - list.0.1 + 1;
        if field < 1.0 || field as u32 > width {
            return Err(AUTOFILTER_FAILED.to_string());
        }
        let offset = field as u32 - 1;
        match filter.expect("field implies a filter") {
            ColumnFilter::Set(criteria) => {
                self.set_filter_column_on_sheet(&sheet, offset, criteria)
            }
            ColumnFilter::Clear => self.clear_filter_column_on_sheet(&sheet, offset),
            ColumnFilter::Unsupported(reason) => self.skip_unsupported(&reason),
        }
    }

    /// The list a new AutoFilter covers: one cell grows to its current
    /// region, one row grows down to the end of the data under it.
    fn autofilter_list(&self, sheet: &str, area: Rect) -> MergeRect {
        if area.rows() > 1 {
            return to_merge_rect(area);
        }
        let region = self.current_region(sheet, area);
        if area.cols() == 1 {
            return to_merge_rect(region);
        }
        to_merge_rect(Rect {
            end_row: region.end_row.max(area.end_row),
            ..area
        })
    }

    /// The table whose range holds `area`, by internal name.
    fn table_containing(&self, sheet: &str, area: Rect) -> Option<String> {
        self.0.xl.tables.get(sheet)?.iter().find_map(|table| {
            let ((r1, c1), (r2, c2)) = table.ref_range;
            (r1 <= area.start_row
                && area.end_row <= r2
                && c1 <= area.start_col
                && area.end_col <= c2)
                .then(|| table.name.clone())
        })
    }

    fn table_autofilter(
        &mut self,
        sheet: &str,
        table: &str,
        field: Option<f64>,
        filter: Option<ColumnFilter>,
    ) -> Result<(), String> {
        let def = self
            .0
            .xl
            .tables
            .get(sheet)
            .and_then(|tables| tables.iter().find(|t| t.name == table))
            .cloned()
            .ok_or_else(|| AUTOFILTER_FAILED.to_string())?;
        let Some(af_ref) = def.auto_filter_ref else {
            return Err(format!(
                "{}: table '{}' has no AutoFilter (ShowAutoFilter is off)",
                AUTOFILTER_FAILED, def.display_name
            ));
        };
        let Some(field) = field else {
            // A bare `.AutoFilter` on a table shows every row again.
            return self.clear_table_filters(sheet, table);
        };
        let width = af_ref.1.1 - af_ref.0.1 + 1;
        if field < 1.0 || field as u32 > width {
            return Err(AUTOFILTER_FAILED.to_string());
        }
        let offset = field as u32 - 1;
        match filter.expect("field implies a filter") {
            ColumnFilter::Set(criteria) => {
                self.set_table_filter_column_on_sheet(sheet, table, offset, criteria)
            }
            ColumnFilter::Clear => self.clear_table_filter_column_on_sheet(sheet, table, offset),
            ColumnFilter::Unsupported(reason) => self.skip_unsupported(&reason),
        }
    }

    fn clear_table_filters(&mut self, sheet: &str, table: &str) -> Result<(), String> {
        let offsets: Vec<u32> = self
            .0
            .xl
            .tables
            .get(sheet)
            .and_then(|tables| tables.iter().find(|t| t.name == table))
            .map(|t| t.autofilter_columns.iter().map(|c| c.col_offset).collect())
            .unwrap_or_default();
        for offset in offsets {
            self.clear_table_filter_column_on_sheet(sheet, table, offset)?;
        }
        Ok(())
    }

    /// `ws.AutoFilter` (`Nothing` without one) or `lo.AutoFilter`.
    pub(super) fn autofilter_object(&self, sheet: &str, table: Option<String>) -> ObjectRef {
        match table {
            Some(table) => ObjectRef::AutoFilter(AutoFilterRef {
                sheet: sheet.to_string(),
                table: Some(table),
            }),
            None if self.0.xl.autofilters.contains_key(sheet) => {
                ObjectRef::AutoFilter(AutoFilterRef {
                    sheet: sheet.to_string(),
                    table: None,
                })
            }
            None => ObjectRef::Nothing,
        }
    }

    /// The list an `AutoFilter` object covers.
    fn autofilter_range(&self, filter: &AutoFilterRef) -> Result<MergeRect, String> {
        match &filter.table {
            Some(table) => self
                .0
                .xl
                .tables
                .get(&filter.sheet)
                .and_then(|tables| tables.iter().find(|t| &t.name == table))
                .and_then(|t| t.auto_filter_ref)
                .ok_or_else(|| "AutoFilter no longer exists".to_string()),
            None => self
                .0
                .xl
                .autofilters
                .get(&filter.sheet)
                .map(|af| af.ref_range)
                .ok_or_else(|| "AutoFilter no longer exists".to_string()),
        }
    }

    /// `AutoFilter.Range`.
    pub(super) fn autofilter_nav(
        &mut self,
        filter: AutoFilterRef,
        member: &str,
        args: &[Expr],
    ) -> Result<ObjectRef, String> {
        match member {
            "range" if args.is_empty() => {
                let ((r1, c1), (r2, c2)) = self.autofilter_range(&filter)?;
                Ok(ObjectRef::Range(RangeRef::single(
                    filter.sheet,
                    Rect {
                        start_row: r1,
                        start_col: c1,
                        end_row: r2,
                        end_col: c2,
                    },
                )))
            }
            other => Err(format!(
                "AutoFilter property '{}' is not implemented",
                other
            )),
        }
    }

    /// `AutoFilter.FilterMode`.
    pub(super) fn autofilter_member_value(
        &mut self,
        filter: AutoFilterRef,
        member: &str,
    ) -> Result<Variant, String> {
        match member {
            "filtermode" => Ok(Variant::Boolean(self.autofilter_has_criteria(&filter))),
            "range" => {
                let range = self.autofilter_nav(filter, "range", &[])?;
                self.object_member_value(range, "", &[])
            }
            "" => Err("AutoFilter has no default value".to_string()),
            other => Err(format!(
                "AutoFilter property '{}' is not implemented",
                other
            )),
        }
    }

    fn autofilter_has_criteria(&self, filter: &AutoFilterRef) -> bool {
        match &filter.table {
            Some(table) => self
                .0
                .xl
                .tables
                .get(&filter.sheet)
                .and_then(|tables| tables.iter().find(|t| &t.name == table))
                .is_some_and(|t| !t.autofilter_columns.is_empty()),
            None => self
                .0
                .xl
                .autofilters
                .get(&filter.sheet)
                .is_some_and(|af| !af.columns.is_empty()),
        }
    }

    /// `AutoFilter.ShowAllData` / `.ApplyFilter`.
    pub(super) fn autofilter_method(
        &mut self,
        filter: AutoFilterRef,
        method: &str,
        args: &[Expr],
    ) -> Result<(), String> {
        if !args.is_empty() {
            return Err(format!("AutoFilter.{} takes no arguments", method));
        }
        match (method, &filter.table) {
            ("showalldata", Some(table)) => self.clear_table_filters(&filter.sheet, table),
            ("showalldata", None) => self.show_all_autofilter_data(&filter.sheet),
            ("applyfilter", Some(table)) => {
                let index = self
                    .0
                    .xl
                    .tables
                    .get(&filter.sheet)
                    .and_then(|tables| tables.iter().position(|t| &t.name == table))
                    .ok_or_else(|| "AutoFilter no longer exists".to_string())?;
                self.reapply_table_autofilter_hide_state(&filter.sheet, index);
                Ok(())
            }
            ("applyfilter", None) => {
                self.reapply_autofilter_hide_state(&filter.sheet);
                Ok(())
            }
            (other, _) => Err(format!("AutoFilter method '{}' is not implemented", other)),
        }
    }

    /// Clears every criteria of the sheet's AutoFilter, keeping its arrows.
    fn show_all_autofilter_data(&mut self, sheet: &str) -> Result<(), String> {
        let offsets: Vec<u32> = self
            .0
            .xl
            .autofilters
            .get(sheet)
            .map(|af| af.columns.iter().map(|c| c.col_offset).collect())
            .unwrap_or_default();
        for offset in offsets {
            self.clear_filter_column_on_sheet(sheet, offset)?;
        }
        Ok(())
    }

    /// `Worksheet.FilterMode`: rows are filtered by the sheet's AutoFilter
    /// or by an in-place advanced filter.
    pub(super) fn worksheet_filter_mode(&self, sheet: &str) -> bool {
        self.0.xl.advanced_filters.contains_key(sheet)
            || self
                .0
                .xl
                .autofilters
                .get(sheet)
                .is_some_and(|af| !af.columns.is_empty())
    }

    /// `Worksheet.ShowAllData`: Excel's Error 1004 when nothing is filtered.
    pub(super) fn worksheet_show_all_data(&mut self, sheet: &str) -> Result<(), String> {
        if !self.worksheet_filter_mode(sheet) {
            return Err("ShowAllData method of Worksheet class failed (Error 1004)".to_string());
        }
        if let Some(((r1, _), (r2, _))) = self.0.xl.advanced_filters.remove(sheet) {
            let shown: Vec<_> = ((r1 + 1)..=r2).map(|row| (row, false)).collect();
            self.set_rows_hidden_on_sheet(sheet, &shown);
        }
        self.show_all_autofilter_data(sheet)
    }

    /// `Worksheet.AutoFilterMode = False` removes the AutoFilter; `True`
    /// cannot be set (Excel ignores it).
    pub(super) fn set_worksheet_autofilter_mode(
        &mut self,
        sheet: &str,
        value: &Variant,
    ) -> Result<(), String> {
        if !is_truthy(value) {
            self.remove_autofilter_on_sheet(sheet);
        }
        Ok(())
    }

    /// `<list>.AdvancedFilter Action, [CriteriaRange], [CopyToRange], [Unique]`.
    pub(super) fn range_advanced_filter(
        &mut self,
        range: RangeRef,
        args: &[Expr],
    ) -> Result<(), String> {
        let mut action = None;
        let mut criteria = None;
        let mut copy_to = None;
        let mut unique = false;
        let mut position = 0;
        for arg in args {
            let (index, expr) = match arg {
                Expr::NamedArg { name, value } => {
                    let index = ["action", "criteriarange", "copytorange", "unique"]
                        .iter()
                        .position(|candidate| candidate == name)
                        .ok_or_else(|| {
                            format!("Range.AdvancedFilter: unknown argument '{}'", name)
                        })?;
                    (index, value.as_ref())
                }
                Expr::OmittedArg => {
                    position += 1;
                    continue;
                }
                other => {
                    position += 1;
                    (position - 1, other)
                }
            };
            match index {
                0 => action = Some(to_f64(&self.eval_expr(expr)?)? as i64),
                1 | 2 => {
                    let ObjectRef::Range(target) = self.expr_to_object(expr)? else {
                        return Err(format!("{}: expected a Range", ADVANCED_FILTER_FAILED));
                    };
                    if index == 1 {
                        criteria = Some(target);
                    } else {
                        copy_to = Some(target);
                    }
                }
                3 => unique = is_truthy(&self.eval_expr(expr)?),
                _ => return Err("Range.AdvancedFilter: too many arguments".to_string()),
            }
        }
        let action =
            action.ok_or_else(|| format!("{}: Action is required", ADVANCED_FILTER_FAILED))?;
        let area = *range
            .single_rect()
            .ok_or_else(|| ADVANCED_FILTER_FAILED.to_string())?;
        let sheet = range.sheet.clone();
        // One cell means its current region, as in Excel.
        let list = if area.rows() == 1 && area.cols() == 1 {
            self.current_region(&sheet, area)
        } else {
            area
        };
        if list.rows() < 2 {
            return Err(ADVANCED_FILTER_FAILED.to_string());
        }
        let Some(keep) = self.advanced_filter_rows(&sheet, list, criteria.as_ref())? else {
            return Ok(());
        };
        match action {
            XL_FILTER_IN_PLACE => {
                self.check_sheet_not_protected(&sheet, &sheet)?;
                let keep = if unique {
                    self.unique_rows(
                        &sheet,
                        list,
                        &keep,
                        &(list.start_col..=list.end_col).collect::<Vec<_>>(),
                    )
                } else {
                    keep
                };
                let kept: HashSet<u32> = keep.into_iter().collect();
                let changes: Vec<_> = ((list.start_row + 1)..=list.end_row)
                    .map(|row| (row, !kept.contains(&row)))
                    .collect();
                self.set_rows_hidden_on_sheet(&sheet, &changes);
                self.0
                    .xl
                    .advanced_filters
                    .insert(sheet, to_merge_rect(list));
                Ok(())
            }
            XL_FILTER_COPY => {
                let target = copy_to.ok_or_else(|| {
                    format!("{}: CopyToRange is required", ADVANCED_FILTER_FAILED)
                })?;
                self.advanced_filter_copy(&sheet, list, keep, unique, target)
            }
            _ => Err(ADVANCED_FILTER_FAILED.to_string()),
        }
    }

    /// The data rows of `list` that pass the criteria range (every row when
    /// there is none). `None` when the criteria uses a computed (formula)
    /// condition, which is reported as skipped.
    fn advanced_filter_rows(
        &mut self,
        sheet: &str,
        list: Rect,
        criteria: Option<&RangeRef>,
    ) -> Result<Option<Vec<u32>>, String> {
        let rows: Vec<u32> = ((list.start_row + 1)..=list.end_row).collect();
        let Some(criteria) = criteria else {
            return Ok(Some(rows));
        };
        let crit = *criteria
            .single_rect()
            .ok_or_else(|| ADVANCED_FILTER_FAILED.to_string())?;
        let empty = CellMap::new();
        let list_cells = self.0.xl.sheets.get(sheet).unwrap_or(&empty);
        let crit_cells = self.0.xl.sheets.get(&criteria.sheet).unwrap_or(&empty);
        let value_at = |cells: &CellMap, row: u32, col: u32| {
            cells
                .get(&(row, col))
                .map(|cell| cell.value.clone())
                .unwrap_or(Variant::Empty)
        };
        let headers: HashMap<String, u32> = (list.start_col..=list.end_col)
            .map(|col| {
                (
                    vba_to_str(&value_at(list_cells, list.start_row, col)).to_lowercase(),
                    col,
                )
            })
            .collect();
        // OR across criteria rows, AND within a row; a blank criteria row
        // matches everything.
        let mut branches: Vec<Vec<(u32, Variant)>> = Vec::new();
        for row in (crit.start_row + 1)..=crit.end_row {
            let mut branch = Vec::new();
            for col in crit.start_col..=crit.end_col {
                let condition = value_at(crit_cells, row, col);
                if matches!(condition, Variant::Empty) {
                    continue;
                }
                let header = vba_to_str(&value_at(crit_cells, crit.start_row, col)).to_lowercase();
                match headers.get(&header) {
                    Some(&list_col) => branch.push((list_col, condition)),
                    None => {
                        let computed = crit_cells
                            .get(&(row, col))
                            .is_some_and(|cell| cell.formula.is_some());
                        if computed {
                            self.skip_unsupported(
                                "AdvancedFilter with a computed (formula) criteria is not modeled",
                            )?;
                            return Ok(None);
                        }
                        return Err(ADVANCED_FILTER_FAILED.to_string());
                    }
                }
            }
            branches.push(branch);
        }
        if branches.is_empty() {
            return Ok(Some(rows));
        }
        Ok(Some(
            rows.into_iter()
                .filter(|&row| {
                    branches.iter().any(|branch| {
                        branch.iter().all(|(col, condition)| {
                            formula::database_criteria_matches(
                                &value_at(list_cells, row, *col),
                                condition,
                            )
                        })
                    })
                })
                .collect(),
        ))
    }

    /// `rows` without later rows whose `columns` repeat an earlier row
    /// (compared as text, ignoring case, as Excel does).
    fn unique_rows(&self, sheet: &str, _list: Rect, rows: &[u32], columns: &[u32]) -> Vec<u32> {
        let empty = CellMap::new();
        let cells = self.0.xl.sheets.get(sheet).unwrap_or(&empty);
        let mut seen = HashSet::new();
        rows.iter()
            .copied()
            .filter(|&row| {
                let key: Vec<String> = columns
                    .iter()
                    .map(|&col| {
                        cells
                            .get(&(row, col))
                            .map(|cell| vba_to_str(&cell.value).to_lowercase())
                            .unwrap_or_default()
                    })
                    .collect();
                seen.insert(key)
            })
            .collect()
    }

    /// `Action:=xlFilterCopy`: writes the header and the kept rows at
    /// `target`. When `target`'s first row already holds column labels,
    /// only those columns are copied, in that order. Rows left below from
    /// an earlier extract are cleared.
    fn advanced_filter_copy(
        &mut self,
        sheet: &str,
        list: Rect,
        keep: Vec<u32>,
        unique: bool,
        target: RangeRef,
    ) -> Result<(), String> {
        let dest = *target
            .areas
            .first()
            .ok_or_else(|| ADVANCED_FILTER_FAILED.to_string())?;
        let dest_sheet = target.sheet.clone();
        self.check_sheet_not_protected(&dest_sheet, &dest_sheet)?;
        let read = |vm: &Vm, sheet: &str, row: u32, col: u32| {
            vm.0.xl
                .sheets
                .get(sheet)
                .and_then(|cells| cells.get(&(row, col)))
                .map(|cell| cell.value.clone())
                .unwrap_or(Variant::Empty)
        };
        let headers: Vec<(String, u32)> = (list.start_col..=list.end_col)
            .map(|col| {
                (
                    vba_to_str(&read(self, sheet, list.start_row, col)).to_lowercase(),
                    col,
                )
            })
            .collect();
        // Labels in a copy-to row range pick the columns, in that order. A
        // single copy-to cell uses the labels it starts, as far as they name
        // list columns; with none, every column is copied.
        let mut columns = Vec::new();
        let labelled = dest.cols() > 1;
        let last = if labelled { dest.end_col } else { 16_384 };
        for col in dest.start_col..=last {
            let label = read(self, &dest_sheet, dest.start_row, col);
            if matches!(label, Variant::Empty) {
                if labelled {
                    return Err(format!(
                        "{}: the copy-to range has a blank label",
                        ADVANCED_FILTER_FAILED
                    ));
                }
                break;
            }
            let label = vba_to_str(&label).to_lowercase();
            match headers.iter().find(|(name, _)| *name == label) {
                Some(&(_, source)) => columns.push(source),
                None if labelled => {
                    return Err(format!(
                        "{}: copy-to label '{}' is not in the list",
                        ADVANCED_FILTER_FAILED, label
                    ));
                }
                None => break,
            }
        }
        if columns.is_empty() {
            columns = (list.start_col..=list.end_col).collect();
        }
        let keep = if unique {
            self.unique_rows(sheet, list, &keep, &columns)
        } else {
            keep
        };
        let mut output: Vec<Vec<Variant>> = Vec::with_capacity(keep.len() + 1);
        output.push(
            columns
                .iter()
                .map(|&c| read(self, sheet, list.start_row, c))
                .collect(),
        );
        for &row in &keep {
            output.push(columns.iter().map(|&c| read(self, sheet, row, c)).collect());
        }
        // Clear what an earlier extract left below the new one.
        let last_col = dest.start_col + columns.len() as u32 - 1;
        let old = self.current_region(
            &dest_sheet,
            Rect {
                start_row: dest.start_row,
                start_col: dest.start_col,
                end_row: dest.start_row,
                end_col: last_col,
            },
        );
        let new_last_row = dest.start_row + output.len() as u32 - 1;
        if old.start_row == dest.start_row && old.end_row > new_last_row {
            self.clear_range_on_sheet(
                &dest_sheet,
                Rect {
                    start_row: new_last_row + 1,
                    start_col: dest.start_col,
                    end_row: old.end_row,
                    end_col: last_col,
                },
                true,
            )?;
        }
        for (r, values) in output.into_iter().enumerate() {
            for (c, value) in values.into_iter().enumerate() {
                self.set_cell_value_on_sheet(
                    &dest_sheet,
                    dest.start_row + r as u32,
                    dest.start_col + c as u32,
                    value,
                )?;
            }
        }
        Ok(())
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    const DATA: &str = "    Range(\"A1:C1\").Value = Array(\"Name\", \"Qty\", \"Region\")\n\
        Range(\"A2:C2\").Value = Array(\"apple\", 5, \"East\")\n\
        Range(\"A3:C3\").Value = Array(\"banana\", 12, \"West\")\n\
        Range(\"A4:C4\").Value = Array(\"avocado\", 20, \"East\")\n\
        Range(\"A5:C5\").Value = Array(\"cherry\", 3, \"North\")\n\
        Range(\"A6:C6\").Value = Array(\"Apricot\", 8, \"West\")\n";

    /// Runs `body` after loading the sample list into A1:C6.
    fn run(body: &str) -> Vm {
        let source = format!("Sub M()\n{DATA}{body}\nEnd Sub\n");
        let program = parser::parse(&source).unwrap_or_else(|e| panic!("parse: {e}\n{source}"));
        let mut vm = Vm::new();
        vm.run_sub(&program, "M")
            .unwrap_or_else(|e| panic!("run: {e}\n{source}"));
        vm
    }

    fn run_err(body: &str) -> String {
        let source = format!("Sub M()\n{DATA}{body}\nEnd Sub\n");
        let program = parser::parse(&source).unwrap_or_else(|e| panic!("parse: {e}\n{source}"));
        Vm::new().run_sub(&program, "M").unwrap_err()
    }

    /// The data rows (2..=6) left visible.
    fn visible(vm: &Vm) -> Vec<u32> {
        let hidden = vm.hidden_rows_on_sheet("sheet1");
        (2..=6).filter(|row| !hidden.contains(row)).collect()
    }

    fn visible_after(body: &str) -> Vec<u32> {
        visible(&run(body))
    }

    fn messages(body: &str) -> Vec<String> {
        run(body).take_messages()
    }

    fn value(vm: &Vm, row: u32, col: u32) -> Variant {
        vm.get_sheet_cells("sheet1")
            .and_then(|cells| cells.get(&(row, col)))
            .map(|c| c.value.clone())
            .unwrap_or(Variant::Empty)
    }

    #[test]
    fn comparison_criteria_filter_numbers() {
        let af = |c: &str| {
            visible_after(&format!(
                "Range(\"A1:C6\").AutoFilter Field:=2, Criteria1:=\"{c}\""
            ))
        };
        assert_eq!(af(">5"), vec![3, 4, 6]);
        assert_eq!(af(">=8"), vec![3, 4, 6]);
        assert_eq!(af("<5"), vec![5]);
        assert_eq!(af("<=5"), vec![2, 5]);
        assert_eq!(af("<>12"), vec![2, 4, 5, 6]);
        assert_eq!(af("=20"), vec![4]);
        assert_eq!(af("12"), vec![3]);
    }

    #[test]
    fn text_criteria_ignore_case_and_take_wildcards() {
        let af = |c: &str| {
            visible_after(&format!(
                "Range(\"A1:C6\").AutoFilter Field:=1, Criteria1:=\"{c}\""
            ))
        };
        assert_eq!(af("APPLE"), vec![2]);
        assert_eq!(af("a*"), vec![2, 4, 6]);
        assert_eq!(af("=*an*"), vec![3]);
        assert_eq!(af("<>*an*"), vec![2, 4, 5, 6]);
        assert_eq!(af("?????"), vec![2]);
        assert_eq!(af(">b"), vec![3, 5]);
    }

    #[test]
    fn blank_and_non_blank_criteria() {
        let base = "Range(\"B4\").ClearContents\n";
        assert_eq!(
            visible_after(&format!(
                "{base}Range(\"A1:C6\").AutoFilter Field:=2, Criteria1:=\"=\""
            )),
            vec![4]
        );
        assert_eq!(
            visible_after(&format!(
                "{base}Range(\"A1:C6\").AutoFilter Field:=2, Criteria1:=\"<>\""
            )),
            vec![2, 3, 5, 6]
        );
        // A blank cell never passes a numeric comparison.
        assert_eq!(
            visible_after(&format!(
                "{base}Range(\"A1:C6\").AutoFilter Field:=2, Criteria1:=\"<10\""
            )),
            vec![2, 5, 6]
        );
    }

    #[test]
    fn two_conditions_with_xland_and_xlor() {
        assert_eq!(
            visible_after(
                "Range(\"A1:C6\").AutoFilter Field:=2, Criteria1:=\">=5\", Operator:=xlAnd, Criteria2:=\"<15\""
            ),
            vec![2, 3, 6]
        );
        assert_eq!(
            visible_after(
                "Range(\"A1:C6\").AutoFilter Field:=3, Criteria1:=\"East\", Operator:=xlOr, Criteria2:=\"North\""
            ),
            vec![2, 4, 5]
        );
        // Positional arguments, as the macro recorder sometimes writes them.
        assert_eq!(
            visible_after("Range(\"A1:C6\").AutoFilter 2, \"<5\", xlOr, \">15\""),
            vec![4, 5]
        );
    }

    #[test]
    fn value_lists_top_n_and_date_groups() {
        assert_eq!(
            visible_after(
                "Range(\"A1:C6\").AutoFilter Field:=3, Criteria1:=Array(\"East\", \"=North\"), Operator:=xlFilterValues"
            ),
            vec![2, 4, 5]
        );
        assert_eq!(
            visible_after(
                "Range(\"A1:C6\").AutoFilter Field:=2, Criteria1:=\"2\", Operator:=xlTop10Items"
            ),
            vec![3, 4]
        );
        assert_eq!(
            visible_after(
                "Range(\"A1:C6\").AutoFilter Field:=2, Criteria1:=2, Operator:=xlBottom10Items"
            ),
            vec![2, 5]
        );
        assert_eq!(
            visible_after(
                "Range(\"A1:C6\").AutoFilter Field:=2, Criteria1:=\"40\", Operator:=xlTop10Percent"
            ),
            vec![3, 4]
        );
        assert_eq!(
            visible_after(
                "Range(\"B2\").Value = DateSerial(2024, 3, 5)\nRange(\"B3\").Value = DateSerial(2024, 3, 20)\n\
                 Range(\"B4\").Value = DateSerial(2024, 4, 1)\nRange(\"B5\").Value = DateSerial(2023, 3, 9)\n\
                 Range(\"B6\").Value = DateSerial(2024, 12, 31)\n\
                 Range(\"A1:C6\").AutoFilter Field:=2, Operator:=xlFilterValues, Criteria2:=Array(1, \"3/1/2024\", 2, \"12/31/2024\")"
            ),
            vec![2, 3, 6]
        );
    }

    #[test]
    fn criteria_on_several_columns_combine_and_a_field_alone_clears_one() {
        let filtered = "Range(\"A1:C6\").AutoFilter Field:=3, Criteria1:=\"East\"\n\
                        Range(\"A1:C6\").AutoFilter Field:=2, Criteria1:=\">10\"\n";
        assert_eq!(visible_after(filtered), vec![4]);
        assert_eq!(
            visible_after(&format!("{filtered}Range(\"A1:C6\").AutoFilter Field:=2")),
            vec![2, 4]
        );
    }

    #[test]
    fn a_single_cell_filters_its_current_region() {
        let vm = run("Range(\"A1\").AutoFilter Field:=3, Criteria1:=\"West\"");
        assert_eq!(visible(&vm), vec![3, 6]);
        assert_eq!(vm.xl.autofilters["sheet1"].ref_range, ((1, 1), (6, 3)));
        let vm = run("Range(\"A1:C1\").AutoFilter Field:=3, Criteria1:=\"West\"");
        assert_eq!(vm.xl.autofilters["sheet1"].ref_range, ((1, 1), (6, 3)));
    }

    #[test]
    fn every_way_of_naming_the_range_filters() {
        for body in [
            "ActiveSheet.Range(\"A1:C6\").AutoFilter Field:=3, Criteria1:=\"West\"",
            "Worksheets(\"Sheet1\").Range(\"A1\").AutoFilter Field:=3, Criteria1:=\"West\"",
            "Dim r As Range\nSet r = Range(\"A1:C6\")\nr.AutoFilter Field:=3, Criteria1:=\"West\"",
            "With ActiveSheet.Range(\"A1:C6\")\n.AutoFilter Field:=3, Criteria1:=\"West\"\nEnd With",
            "Range(\"A1\").CurrentRegion.AutoFilter Field:=3, Criteria1:=\"West\"",
            "Dim ws As Worksheet\nSet ws = ActiveSheet\nws.Range(\"A1:C6\").AutoFilter 3, \"West\"",
        ] {
            assert_eq!(visible_after(body), vec![3, 6], "{body}");
        }
    }

    #[test]
    fn a_filter_on_another_sheet_reads_that_sheets_cells() {
        let vm = run(
            "Worksheets.Add\nWorksheets(\"Sheet1\").Range(\"A1:C6\").AutoFilter Field:=3, Criteria1:=\"West\"",
        );
        assert_eq!(visible(&vm), vec![3, 6]);
    }

    #[test]
    fn show_all_data_autofilter_mode_and_filter_mode() {
        let filtered = "Range(\"A1:C6\").AutoFilter Field:=3, Criteria1:=\"West\"\n";
        assert_eq!(
            messages(&format!(
                "MsgBox ActiveSheet.AutoFilterMode & ActiveSheet.FilterMode\n{filtered}\
                 MsgBox ActiveSheet.AutoFilterMode & ActiveSheet.FilterMode\n\
                 MsgBox ActiveSheet.AutoFilter.Range.Address & ActiveSheet.AutoFilter.FilterMode"
            )),
            vec!["FalseFalse", "TrueTrue", "$A$1:$C$6True"]
        );
        let vm = run(&format!(
            "{filtered}If ActiveSheet.FilterMode Then ActiveSheet.ShowAllData"
        ));
        assert_eq!(visible(&vm), vec![2, 3, 4, 5, 6]);
        assert!(
            vm.xl.autofilters.contains_key("sheet1"),
            "ShowAllData keeps the arrows"
        );
        let vm = run(&format!("{filtered}Worksheets(1).AutoFilter.ShowAllData"));
        assert_eq!(visible(&vm), vec![2, 3, 4, 5, 6]);
        let vm = run(&format!("{filtered}ActiveSheet.AutoFilterMode = False"));
        assert_eq!(visible(&vm), vec![2, 3, 4, 5, 6]);
        assert!(!vm.xl.autofilters.contains_key("sheet1"));
        let vm = run(&format!(
            "{filtered}Dim ws As Worksheet\nSet ws = ActiveSheet\nws.AutoFilterMode = False"
        ));
        assert!(!vm.xl.autofilters.contains_key("sheet1"));
        // A bare .AutoFilter toggles the filter off again.
        let vm = run(&format!("{filtered}Range(\"A1:C6\").AutoFilter"));
        assert_eq!(visible(&vm), vec![2, 3, 4, 5, 6]);
        assert!(!vm.xl.autofilters.contains_key("sheet1"));
    }

    #[test]
    fn show_all_data_without_a_filter_is_error_1004() {
        assert!(
            run_err("ActiveSheet.ShowAllData")
                .contains("ShowAllData method of Worksheet class failed")
        );
        assert_eq!(
            messages("On Error Resume Next\nActiveSheet.ShowAllData\nMsgBox Err.Number"),
            vec!["1004"]
        );
    }

    #[test]
    fn bad_fields_fail_like_excel() {
        assert!(
            run_err("Range(\"A1:C6\").AutoFilter Field:=4, Criteria1:=\"x\"")
                .contains("AutoFilter method of Range class failed")
        );
        assert!(
            run_err("Range(\"A1:C6\").AutoFilter Criteria1:=\"x\"")
                .contains("AutoFilter method of Range class failed")
        );
    }

    #[test]
    fn unmodeled_operators_are_reported_as_skipped() {
        let vm = run(
            "Range(\"A1:C6\").AutoFilter Field:=2, Criteria1:=xlFilterAboveAverage, Operator:=xlFilterDynamic",
        );
        assert_eq!(visible(&vm), vec![2, 3, 4, 5, 6]);
        assert!(
            vm.skipped_statements()
                .iter()
                .any(|s| s.reason.contains("dynamic filter")),
            "{:?}",
            vm.skipped_statements()
        );
    }

    #[test]
    fn tables_filter_through_their_own_autofilter() {
        let table = "Set lo = ActiveSheet.ListObjects.Add(xlSrcRange, Range(\"A1:C6\"), , xlYes)\n\
                     lo.Range.AutoFilter Field:=3, Criteria1:=\"East\"\n";
        let vm = run(table);
        assert_eq!(visible(&vm), vec![2, 4]);
        assert!(!vm.xl.autofilters.contains_key("sheet1"));
        assert_eq!(vm.xl.tables["sheet1"][0].autofilter_columns.len(), 1);
        assert_eq!(
            messages(&format!("{table}MsgBox lo.AutoFilter.FilterMode")),
            vec!["True"]
        );
        assert_eq!(
            visible_after(&format!("{table}lo.AutoFilter.ShowAllData")),
            vec![2, 3, 4, 5, 6]
        );
    }

    #[test]
    fn visible_cells_copy_as_one_block() {
        let vm = run(
            "Range(\"A1:C6\").AutoFilter Field:=3, Criteria1:=\"West\"\n\
             ActiveSheet.AutoFilter.Range.SpecialCells(xlCellTypeVisible).Copy Range(\"H1\")",
        );
        assert_eq!(value(&vm, 1, 8), Variant::Str("Name".into()));
        assert_eq!(value(&vm, 2, 8), Variant::Str("banana".into()));
        assert_eq!(value(&vm, 3, 8), Variant::Str("Apricot".into()));
        assert_eq!(value(&vm, 3, 10), Variant::Str("West".into()));
        assert_eq!(value(&vm, 4, 8), Variant::Empty);
        assert_eq!(
            messages(
                "Range(\"A1:C6\").AutoFilter Field:=3, Criteria1:=\"West\"\n\
                 MsgBox ActiveSheet.AutoFilter.Range.Columns(1).SpecialCells(xlCellTypeVisible).Count"
            ),
            vec!["3"]
        );
    }

    #[test]
    fn advanced_filter_in_place_ors_rows_and_ands_columns() {
        let vm = run("Range(\"E1:F1\").Value = Array(\"Region\", \"Qty\")\n\
             Range(\"E2:F2\").Value = Array(\"East\", \">10\")\n\
             Range(\"E3\").Value = \"North\"\n\
             Range(\"A1:C6\").AdvancedFilter xlFilterInPlace, Range(\"E1:F3\")\n\
             MsgBox ActiveSheet.FilterMode");
        assert_eq!(visible(&vm), vec![4, 5]);
        // Plain text in a criteria cell means "begins with".
        assert_eq!(
            visible_after(
                "Range(\"E1\").Value = \"Name\"\nRange(\"E2\").Value = \"a\"\n\
                 Range(\"A1:C6\").AdvancedFilter Action:=xlFilterInPlace, CriteriaRange:=Range(\"E1:E2\")"
            ),
            vec![2, 4, 6]
        );
        let vm = run(
            "Range(\"E1\").Value = \"Region\"\nRange(\"E2\").Value = \"West\"\n\
             Range(\"A1:C6\").AdvancedFilter Action:=xlFilterInPlace, CriteriaRange:=Range(\"E1:E2\")\n\
             ActiveSheet.ShowAllData\nMsgBox ActiveSheet.FilterMode",
        );
        assert_eq!(visible(&vm), vec![2, 3, 4, 5, 6]);
    }

    #[test]
    fn advanced_filter_copy_unique_and_chosen_columns() {
        let vm = run("Range(\"C7\").Value = \"east\"\n\
             Range(\"C1:C7\").AdvancedFilter Action:=xlFilterCopy, CopyToRange:=Range(\"J1\"), Unique:=True");
        let column: Vec<Variant> = (1..=5).map(|row| value(&vm, row, 10)).collect();
        assert_eq!(
            column,
            vec![
                Variant::Str("Region".into()),
                Variant::Str("East".into()),
                Variant::Str("West".into()),
                Variant::Str("North".into()),
                Variant::Empty,
            ]
        );
        let vm = run(
            "Range(\"E1\").Value = \"Qty\"\nRange(\"E2\").Value = \">=8\"\n\
             Range(\"H1:I1\").Value = Array(\"Region\", \"Name\")\n\
             Range(\"H2:I6\").Value = \"stale\"\n\
             Range(\"A1:C6\").AdvancedFilter Action:=xlFilterCopy, CriteriaRange:=Range(\"E1:E2\"), CopyToRange:=Range(\"H1:I1\")",
        );
        assert_eq!(value(&vm, 2, 8), Variant::Str("West".into()));
        assert_eq!(value(&vm, 2, 9), Variant::Str("banana".into()));
        assert_eq!(value(&vm, 4, 9), Variant::Str("Apricot".into()));
        assert_eq!(
            value(&vm, 5, 8),
            Variant::Empty,
            "rows of an earlier extract are cleared"
        );
        assert_eq!(value(&vm, 6, 9), Variant::Empty);
        assert_eq!(visible(&vm), vec![2, 3, 4, 5, 6], "copying hides nothing");
    }

    #[test]
    fn subtotal_and_aggregate_leave_out_filtered_and_hidden_rows() {
        let formulas = "Range(\"E1\").Formula = \"=SUBTOTAL(9,B2:B6)\"\n\
                        Range(\"E2\").Formula = \"=SUBTOTAL(109,B2:B6)\"\n\
                        Range(\"E3\").Formula = \"=AGGREGATE(9,5,B2:B6)\"\n\
                        Range(\"E4\").Formula = \"=AGGREGATE(9,4,B2:B6)\"\n\
                        Range(\"E5\").Formula = \"=SUM(B2:B6)\"\n\
                        Range(\"E6\").Formula = \"=SUBTOTAL(3,A2:A6)\"\n";
        let totals = |vm: &mut Vm| {
            vm.recalculate_all().unwrap();
            (1..=6)
                .map(|row| to_f64(&value(vm, row, 5)).unwrap())
                .collect::<Vec<_>>()
        };
        let mut vm = run(&format!(
            "{formulas}Range(\"A1:C6\").AutoFilter Field:=3, Criteria1:=\"West\""
        ));
        assert_eq!(totals(&mut vm), vec![20.0, 20.0, 20.0, 48.0, 48.0, 2.0]);
        // Rows hidden by hand only drop out of 101-111 and AGGREGATE's
        // ignore-hidden options.
        let mut vm = run(&format!("{formulas}Rows(3).Hidden = True"));
        assert_eq!(totals(&mut vm), vec![48.0, 36.0, 36.0, 48.0, 48.0, 5.0]);
        assert_eq!(
            messages(
                "Range(\"A1:C6\").AutoFilter Field:=3, Criteria1:=\"West\"\n\
                 MsgBox WorksheetFunction.Subtotal(109, Range(\"B2:B6\"))"
            ),
            vec!["20"]
        );
    }

    #[test]
    fn criteria_are_saved_in_excels_model() {
        let vm = run(
            "Range(\"A1:C6\").AutoFilter Field:=2, Criteria1:=\">=5\", Operator:=xlAnd, Criteria2:=\"<15\"\n\
             Range(\"A1:C6\").AutoFilter Field:=1, Criteria1:=\"<>\"",
        );
        let columns = &vm.xl.autofilters["sheet1"].columns;
        assert_eq!(
            columns[0].criteria,
            FilterCriteria::Custom {
                op1: "greaterThanOrEqual".into(),
                val1: "5".into(),
                and: true,
                op2: Some("lessThan".into()),
                val2: Some("15".into()),
            }
        );
        assert_eq!(
            columns[1].criteria,
            FilterCriteria::Custom {
                op1: "notEqual".into(),
                val1: " ".into(),
                and: true,
                op2: None,
                val2: None,
            }
        );
    }

    #[test]
    fn formula_reads_inside_a_macro_see_edits_and_filters() {
        assert_eq!(
            messages(
                "Range(\"E1\").Formula = \"=SUM(B2:B6)\"\nRange(\"E2\").Formula = \"=SUBTOTAL(9,B2:B6)\"\n\
                 Range(\"B2\").Value = 100\nMsgBox Range(\"E1\").Value\n\
                 Range(\"A1:C6\").AutoFilter Field:=3, Criteria1:=\"West\"\nMsgBox Cells(2, 5).Value\n\
                 ActiveSheet.ShowAllData\nMsgBox Range(\"E2\").Value\n\
                 MsgBox WorksheetFunction.Sum(Range(\"E1:E2\"))"
            ),
            vec!["143", "20", "143", "286"]
        );
        // Another sheet, and a formula reading across sheets.
        assert_eq!(
            messages(
                "Worksheets.Add\nWorksheets(\"Sheet1\").Range(\"E1\").Formula = \"=SUM(B2:B6)\"\n\
                 Range(\"A1\").Formula = \"=Sheet1!E1*2\"\n\
                 Worksheets(\"Sheet1\").Range(\"B3\").Value = 0\n\
                 MsgBox Worksheets(\"Sheet1\").Range(\"E1\").Value & \" \" & Range(\"A1\").Value"
            ),
            vec!["36 72"]
        );
        // Manual calculation keeps the old value until it is switched back.
        assert_eq!(
            messages(
                "Application.Calculation = xlCalculationManual\nRange(\"E1\").Formula = \"=SUM(B2:B6)\"\n\
                 Range(\"B2\").Value = 100\nMsgBox Range(\"E1\").Value\n\
                 Application.Calculation = xlCalculationAutomatic\nMsgBox Range(\"E1\").Value"
            ),
            vec!["48", "143"]
        );
    }
}
