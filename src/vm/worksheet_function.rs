//! `WorksheetFunction.X(...)` / `Application.X(...)` for any function the
//! formula engine implements: the call is written as a formula over the
//! Range arguments' addresses and evaluated against their sheet.

use super::*;
use crate::CellMap;

impl Vm {
    /// Evaluates worksheet function `func` with VBA arguments `args`.
    /// `raise` is `WorksheetFunction.X` (an error result is a runtime
    /// error, Excel's 1004); otherwise it is `Application.X`, which returns
    /// the error value (`IsError(Application.Match(...))`).
    pub(super) fn eval_worksheet_function(
        &mut self,
        func: &str,
        args: &[Expr],
        raise: bool,
    ) -> Result<Variant, String> {
        if !raise && func == "evaluate" {
            return self.eval_application_evaluate(args);
        }
        // Unit conversions used with `PageSetup` margins.
        if !raise && matches!(func, "inchestopoints" | "centimeterstopoints") {
            let [arg] = args else {
                return Err(format!("Application.{func} takes one argument"));
            };
            let n = to_f64(&self.eval_expr(arg)?)?;
            let points = if func == "inchestopoints" {
                n * 72.0
            } else {
                n * 72.0 / 2.54
            };
            return Ok(Variant::Float(points));
        }
        // Each argument is a Range, or else already text for the formula.
        let mut parts = Vec::with_capacity(args.len());
        for arg in args {
            if matches!(arg, Expr::OmittedArg) {
                parts.push(Err(String::new()));
                continue;
            }
            if let Some(range) = self.arg_range(arg)? {
                self.settle_formulas_in_range(&range)?;
                parts.push(Ok(range));
                continue;
            }
            let value = self.eval_expr(arg)?;
            parts.push(Err(formula_literal(&value)?));
        }
        let mut sheets = parts.iter().filter_map(|part| part.as_ref().ok());
        let sheet = sheets
            .next()
            .map_or_else(|| self.0.active_sheet.clone(), |range| range.sheet.clone());
        // Ranges on several sheets are copied side by side into a scratch
        // sheet, so the engine still sees them as ranges.
        let mut scratch = sheets.any(|range| range.sheet != sheet).then(CellMap::new);
        let mut next_col = 1;
        let mut rendered = Vec::with_capacity(parts.len());
        for part in parts {
            let range = match part {
                Ok(range) => range,
                Err(text) => {
                    rendered.push(text);
                    continue;
                }
            };
            let mut areas = Vec::with_capacity(range.areas.len());
            for mut area in range.areas.iter().copied() {
                if let Some(scratch) = scratch.as_mut() {
                    let source = self.0.xl.sheets.get(&range.sheet);
                    if area.start_col == 1 && area.end_col == MAX_WORKSHEET_COLUMN {
                        let used = source.and_then(CellMap::used_ends).map_or(1, |e| e.1);
                        area.end_col = used.max(1);
                    }
                    let width = area.end_col - area.start_col + 1;
                    if next_col + width - 1 > MAX_WORKSHEET_COLUMN {
                        return Err(format!(
                            "WorksheetFunction.{func}: the ranges on different worksheets are too wide"
                        ));
                    }
                    if let Some(source) = source {
                        let cells = source.iter_in(
                            (area.start_row, area.start_col),
                            (area.end_row, area.end_col),
                        );
                        for (&(row, col), cell) in cells {
                            let value = CellContent {
                                value: cell.value.clone(),
                                formula: None,
                            };
                            scratch.insert((row, col - area.start_col + next_col), value);
                        }
                    }
                    area.start_col = next_col;
                    area.end_col = next_col + width - 1;
                    next_col += width;
                }
                areas.push(area_reference(area));
            }
            rendered.push(match areas.as_slice() {
                [area] => area.clone(),
                _ => format!("({})", areas.join(",")),
            });
        }
        let text = format!("={}({})", func.to_uppercase(), rendered.join(","));
        let result = match &scratch {
            Some(cells) => formula::with_locale(self.0.vba.formula_locale, || {
                formula::evaluate_formula(&formula::parse(&text)?, cells)
            })?,
            None => self.eval_formula_text_on(&sheet, &text)?,
        };
        // The matrix functions give VBA a 1-based array in the shape of the
        // result, or a 1-D one for a single row, as Excel does.
        if matches!(func, "mmult" | "minverse" | "munit" | "transpose")
            && let Variant::Array(values) = &result
        {
            let empty = CellMap::new();
            let cells = match &scratch {
                Some(cells) => cells,
                None => self.0.xl.sheets.get(&sheet).unwrap_or(&empty),
            };
            let (rows, cols) =
                formula::array_shape_for_expr(&formula::parse(&text)?, cells, values.len());
            if rows.checked_mul(cols) != Some(values.len()) {
                return Ok(result);
            }
            return matrix_result(values, rows as i64, cols as i64);
        }
        match result {
            Variant::Error(error) if raise => Err(format!(
                "Unable to get the {} property of the WorksheetFunction class ({})",
                func, error
            )),
            // The numbers VBA code has always got back from these: a whole
            // result is an integer.
            Variant::Float(number) if LEGACY_WSF.contains(&func) => Ok(as_int_if_whole(number)),
            other => Ok(other),
        }
    }

    /// `Application.Evaluate("formula")`, evaluated on the active sheet.
    fn eval_application_evaluate(&mut self, args: &[Expr]) -> Result<Variant, String> {
        let [arg] = args else {
            return Err("Application.Evaluate takes one argument".to_string());
        };
        let text = vba_to_str(&self.eval_expr(arg)?);
        let text = if text.starts_with('=') {
            text
        } else {
            format!("={text}")
        };
        let sheet = self.0.active_sheet.clone();
        self.eval_formula_text_on(&sheet, &text)
    }

    pub(super) fn eval_formula_text_on(
        &mut self,
        sheet: &str,
        text: &str,
    ) -> Result<Variant, String> {
        let expr = formula::parse(text)?;
        let sheet_number = self
            .0
            .xl
            .sheet_order
            .iter()
            .position(|name| name == sheet)
            .map_or(1, |index| index + 1);
        let empty = CellMap::new();
        let cells = self.0.xl.sheets.get(sheet).unwrap_or(&empty);
        let _hidden = self.hidden_rows_guard(sheet);
        formula::with_locale(self.0.vba.formula_locale, || {
            formula::with_sheet_context(sheet_number, self.0.xl.sheet_order.len(), || {
                formula::evaluate_formula(&expr, cells)
            })
        })
    }

    /// Whether any argument is a whole-row/whole-column range
    /// (`ws.Range("A:A")`), which only the formula engine can take.
    pub(super) fn has_whole_line_range_arg(&mut self, args: &[Expr]) -> Result<bool, String> {
        for arg in args {
            if let Some(range) = self.arg_range(arg)?
                && range.areas.iter().any(|area| {
                    (area.start_row == 1 && area.end_row == MAX_WORKSHEET_ROW)
                        || (area.start_col == 1 && area.end_col == MAX_WORKSHEET_COLUMN)
                })
            {
                return Ok(true);
            }
        }
        Ok(false)
    }

    /// Whether `func` should be answered by the formula engine from the
    /// ranges themselves rather than from arrays copied out of them. That
    /// also gives Excel's rules for a range (blank cells, text and Booleans
    /// are not numbers) and lets repeated `CountIf`s share an index.
    pub(super) fn reads_ranges(&mut self, func: &str, args: &[Expr]) -> Result<bool, String> {
        if !matches!(
            func,
            "sum" | "average" | "min" | "max" | "count" | "counta" | "countif" | "sumif" | "index"
        ) {
            return Ok(false);
        }
        // CountIf's and SumIf's first argument has to be a range for this.
        let ranges = if matches!(func, "countif" | "sumif" | "index") {
            1
        } else {
            args.len()
        };
        for arg in args.iter().take(ranges) {
            if self.arg_range(arg)?.is_some() {
                return Ok(true);
            }
        }
        Ok(false)
    }

    /// The Range an argument names, if it names one (`Range("A1:B9")`,
    /// `ws.Range(...)`, a Range variable, `Columns(1)`), else `None`.
    fn arg_range(&mut self, arg: &Expr) -> Result<Option<RangeRef>, String> {
        let names_range = match arg {
            Expr::RangeRead { .. } | Expr::SheetRangeRead { .. } => true,
            Expr::FuncCall { name, .. } => name == "range",
            Expr::ObjectRead { member, args, .. } => member.is_empty() && args.is_empty(),
            Expr::WithRangeAddrs { expr, .. } => {
                matches!(
                    expr.as_ref(),
                    Expr::RangeRead { .. } | Expr::SheetRangeRead { .. } | Expr::ObjectRead { .. }
                ) || matches!(expr.as_ref(), Expr::FuncCall { name, .. } if name == "range")
            }
            Expr::Var(name) => matches!(self.object_variable_ref(name), Some(ObjectRef::Range(_))),
            _ => false,
        };
        if !names_range {
            return Ok(None);
        }
        match self.expr_to_object(arg)? {
            ObjectRef::Range(range) => Ok(Some(range)),
            _ => Ok(None),
        }
    }
}

fn area_reference(area: Rect) -> String {
    if area.start_row == 1 && area.end_row == 1_048_576 {
        return format!(
            "{}:{}",
            column_letters(area.start_col),
            column_letters(area.end_col)
        );
    }
    if area.start_col == 1 && area.end_col == 16_384 {
        return format!("{}:{}", area.start_row, area.end_row);
    }
    let start = format!("{}{}", column_letters(area.start_col), area.start_row);
    if area.rows() == 1 && area.cols() == 1 {
        start
    } else {
        format!("{}:{}{}", start, column_letters(area.end_col), area.end_row)
    }
}

/// The row-major `values` of a matrix as a VBA array with lower bounds 1.
fn matrix_result(values: &[Variant], rows: i64, cols: i64) -> Result<Variant, String> {
    let bound = |upper| ArrayBound { lower: 1, upper };
    let bounds = if rows == 1 {
        vec![bound(cols)]
    } else {
        vec![bound(rows), bound(cols)]
    };
    let mut array = VbaArray::new_zeroed(bounds)?;
    for (at, value) in values.iter().enumerate() {
        let (row, col) = (at as i64 / cols + 1, at as i64 % cols + 1);
        let index: &[i64] = if rows == 1 { &[col] } else { &[row, col] };
        let slot = array.linear_index(index)?;
        array.elements[slot] = value.clone();
    }
    Ok(Variant::VbaArray(Box::new(array)))
}

/// A VBA value written as a formula literal.
fn formula_literal(value: &Variant) -> Result<String, String> {
    Ok(match value {
        Variant::Integer(n) => n.to_string(),
        Variant::Float(f) => {
            if f.is_finite() {
                format!("{f}")
            } else {
                return Err("worksheet function argument is not a finite number".to_string());
            }
        }
        Variant::Date(n) => n.to_string(),
        Variant::Str(text) => format!("\"{}\"", text.replace('"', "\"\"")),
        Variant::Boolean(b) => if *b { "TRUE" } else { "FALSE" }.to_string(),
        Variant::Empty | Variant::Null => String::new(),
        Variant::Error(error) => error.to_string(),
        Variant::Array(items) => format!("{{{}}}", array_items_literal(items.iter())?),
        // `Array(...)` and `Dim a(1 To 3, 1 To 2)`: a VBA array becomes an
        // array constant, a 2-D one row by row.
        Variant::VbaArray(array) => match array.rank() {
            1 => format!("{{{}}}", array_items_literal(array.elements.iter())?),
            2 => {
                let (rows, cols) = (array.bounds[0], array.bounds[1]);
                let mut lines = Vec::new();
                for row in rows.lower..=rows.upper {
                    let items = (cols.lower..=cols.upper)
                        .map(|col| array.get(&[row, col]))
                        .collect::<Result<Vec<_>, _>>()?;
                    lines.push(array_items_literal(items.into_iter())?);
                }
                format!("{{{}}}", lines.join(";"))
            }
            _ => {
                return Err(
                    "worksheet function argument: arrays of more than two dimensions are not supported"
                        .to_string(),
                );
            }
        },
        other => {
            return Err(format!(
                "unsupported worksheet function argument: {:?}",
                other
            ));
        }
    })
}

/// Array elements as one row of an array constant (blanks count as 0).
fn array_items_literal<'a>(items: impl Iterator<Item = &'a Variant>) -> Result<String, String> {
    let parts = items
        .map(|item| match item {
            Variant::Array(_) | Variant::VbaArray(_) => {
                Err("worksheet function argument: nested arrays are not supported".to_string())
            }
            other => formula_literal(other).map(|text| {
                if text.is_empty() {
                    "0".to_string()
                } else {
                    text
                }
            }),
        })
        .collect::<Result<Vec<_>, _>>()?;
    Ok(parts.join(","))
}

pub(super) fn eval_wsf(func: &str, vals: &[Variant]) -> Result<Variant, String> {
    match func {
        "sum" => {
            let nums = flat_nums(vals);
            Ok(as_int_if_whole(nums.iter().sum::<f64>()))
        }
        "max" => {
            let nums = flat_nums(vals);
            nums.iter()
                .cloned()
                .reduce(f64::max)
                .map(as_int_if_whole)
                .ok_or_else(|| "WorksheetFunction.Max: no values".into())
        }
        "min" => {
            let nums = flat_nums(vals);
            nums.iter()
                .cloned()
                .reduce(f64::min)
                .map(as_int_if_whole)
                .ok_or_else(|| "WorksheetFunction.Min: no values".into())
        }
        "average" => {
            let nums = flat_nums(vals);
            if nums.is_empty() {
                return Err("WorksheetFunction.Average: no values".into());
            }
            Ok(as_int_if_whole(
                nums.iter().sum::<f64>() / nums.len() as f64,
            ))
        }
        "count" => {
            let n = flat_iter(vals)
                .filter(|v| matches!(v, Variant::Integer(_) | Variant::Float(_)))
                .count();
            Ok(Variant::Integer(n as i64))
        }
        "counta" => {
            let n = flat_iter(vals)
                .filter(|v| !matches!(v, Variant::Empty))
                .count();
            Ok(Variant::Integer(n as i64))
        }
        "countblank" => {
            let n = flat_iter(vals)
                .filter(|v| matches!(v, Variant::Empty))
                .count();
            Ok(Variant::Integer(n as i64))
        }
        "countif" => {
            if vals.len() < 2 {
                return Err("WorksheetFunction.CountIf requires 2 arguments".into());
            }
            // the same rules as the COUNTIF/SUMIF formulas: operators,
            // "=x", text comparisons and wildcards
            let matches = formula::criteria_matcher(&vals[1]);
            let n = flat_iter(&vals[..1]).filter(|v| matches(v)).count();
            Ok(Variant::Integer(n as i64))
        }
        "sumif" => {
            // SumIf(range, criteria [, sum_range])
            if vals.len() < 2 {
                return Err("WorksheetFunction.SumIf requires at least 2 arguments".into());
            }
            let matches = formula::criteria_matcher(&vals[1]);
            let sum_range = if vals.len() >= 3 {
                &vals[2..3]
            } else {
                &vals[..1]
            };
            let total: f64 = flat_iter(&vals[..1])
                .zip(flat_iter(sum_range))
                .filter(|(cv, _)| matches(cv))
                .filter_map(|(_, sv)| to_f64_excel(sv).ok())
                .sum();
            Ok(as_int_if_whole(total))
        }
        "textjoin" => {
            if vals.len() < 3 {
                return Err("WorksheetFunction.TextJoin requires at least 3 arguments".into());
            }
            let delimiter = vba_to_str(&vals[0]);
            let ignore_empty = is_truthy(&vals[1]);
            let parts = flat_all(&vals[2..])
                .into_iter()
                .map(|value| vba_to_str(&value))
                .filter(|value| !ignore_empty || !value.is_empty())
                .collect::<Vec<_>>();
            Ok(Variant::Str(parts.join(&delimiter).into()))
        }
        "xlookup" => {
            if !(3..=6).contains(&vals.len()) {
                return Err("WorksheetFunction.XLookup requires 3 to 6 arguments".into());
            }
            let key = &vals[0];
            let lookup = flat_all(std::slice::from_ref(&vals[1]));
            let result = flat_all(std::slice::from_ref(&vals[2]));
            if lookup.len() != result.len() {
                return Err(
                    "WorksheetFunction.XLookup lookup and return arrays differ in size".into(),
                );
            }
            let not_found = vals.get(3).cloned();
            let match_mode = vals.get(4).map(to_f64_excel).transpose()?.unwrap_or(0.0);
            let search_mode = vals.get(5).map(to_f64_excel).transpose()?.unwrap_or(1.0);
            if !(match_mode == 0.0 || match_mode == 2.0)
                || !matches!(search_mode, 1.0 | -1.0 | 2.0 | -2.0)
            {
                return Err("WorksheetFunction.XLookup supports exact/wildcard match and search_mode 1/-1/2/-2".into());
            }
            if matches!(search_mode, 2.0 | -2.0) {
                if match_mode == 2.0 {
                    return Err("WorksheetFunction.XLookup wildcard match is incompatible with binary search".into());
                }
                let index = crate::formula::eval::xlookup_binary_index(
                    &lookup,
                    key,
                    search_mode == 2.0,
                    0,
                )?;
                return Ok(index
                    .and_then(|i| result.get(i).cloned())
                    .or(not_found)
                    .unwrap_or(Variant::Error(ExcelError::NA)));
            }
            let indices: Box<dyn Iterator<Item = usize>> = if search_mode == -1.0 {
                Box::new((0..lookup.len()).rev())
            } else {
                Box::new(0..lookup.len())
            };
            for index in indices {
                if (match_mode == 0.0 && vba_eq(&lookup[index], key))
                    || (match_mode == 2.0
                        && crate::formula::eval::wildcard_match(
                            &vba_to_str(&lookup[index]),
                            &vba_to_str(key),
                        ))
                {
                    return Ok(result[index].clone());
                }
            }
            Ok(not_found.unwrap_or(Variant::Error(ExcelError::NA)))
        }
        "xmatch" => {
            if !(2..=4).contains(&vals.len()) {
                return Err("WorksheetFunction.XMatch requires 2 to 4 arguments".into());
            }
            let key = &vals[0];
            let lookup = flat_all(std::slice::from_ref(&vals[1]));
            let match_mode = vals.get(2).map(to_f64_excel).transpose()?.unwrap_or(0.0);
            let search_mode = vals.get(3).map(to_f64_excel).transpose()?.unwrap_or(1.0);
            if !(match_mode == 0.0 || match_mode == 2.0)
                || !matches!(search_mode, 1.0 | -1.0 | 2.0 | -2.0)
            {
                return Err("WorksheetFunction.XMatch supports exact/wildcard match and search_mode 1/-1/2/-2".into());
            }
            if matches!(search_mode, 2.0 | -2.0) {
                if match_mode == 2.0 {
                    return Err("WorksheetFunction.XMatch wildcard match is incompatible with binary search".into());
                }
                let index = crate::formula::eval::xlookup_binary_index(
                    &lookup,
                    key,
                    search_mode == 2.0,
                    0,
                )?;
                return Ok(index
                    .map(|i| Variant::Integer(i as i64 + 1))
                    .unwrap_or(Variant::Error(ExcelError::NA)));
            }
            let indices: Box<dyn Iterator<Item = usize>> = if search_mode == -1.0 {
                Box::new((0..lookup.len()).rev())
            } else {
                Box::new(0..lookup.len())
            };
            for index in indices {
                if (match_mode == 0.0 && vba_eq(&lookup[index], key))
                    || (match_mode == 2.0
                        && crate::formula::eval::wildcard_match(
                            &vba_to_str(&lookup[index]),
                            &vba_to_str(key),
                        ))
                {
                    return Ok(Variant::Integer(index as i64 + 1));
                }
            }
            Ok(Variant::Error(ExcelError::NA))
        }
        "round" => {
            if vals.is_empty() {
                return Err("WorksheetFunction.Round requires arguments".into());
            }
            let f = to_f64_excel(&vals[0])?;
            let digits = if vals.len() >= 2 {
                to_f64_excel(&vals[1])? as i32
            } else {
                0
            };
            let factor = 10f64.powi(digits);
            // On the 15 digits Excel shows, so `Round(1.005, 2)` is 1.01.
            let sig15 = |x: f64| vba_float_string(x).parse().unwrap_or(x);
            let scaled: f64 = sig15(sig15(f) * factor);
            Ok(as_int_if_whole(scaled.round() / factor))
        }
        "abs" => {
            let f = to_f64_excel(vals.first().ok_or("Abs: no arg")?)?;
            Ok(as_int_if_whole(f.abs()))
        }
        "sqrt" => {
            let f = to_f64_excel(vals.first().ok_or("Sqrt: no arg")?)?;
            Ok(Variant::Float(f.sqrt()))
        }
        "power" => {
            if vals.len() < 2 {
                return Err("Power requires 2 arguments".into());
            }
            Ok(as_int_if_whole(
                to_f64_excel(&vals[0])?.powf(to_f64_excel(&vals[1])?),
            ))
        }
        "log" => {
            let x = to_f64_excel(vals.first().ok_or("Log: no arg")?)?;
            let base = if vals.len() >= 2 {
                to_f64_excel(&vals[1])?
            } else {
                std::f64::consts::E
            };
            Ok(Variant::Float(x.log(base)))
        }
        "match" => {
            // Match(lookup_val, lookup_array, [match_type]) — returns 1-based position
            if vals.len() < 2 {
                return Err("Match: requires at least 2 arguments".into());
            }
            let target = &vals[0];
            let pos = flat_iter(&vals[1..2])
                .position(|v| vba_eq(v, target))
                .map(|i| Variant::Integer(i as i64 + 1))
                .unwrap_or(Variant::Error(ExcelError::NA));
            Ok(pos)
        }
        "index" => {
            // Index(array, row_num [, col_num])
            if vals.len() < 2 {
                return Err("Index: requires at least 2 arguments".into());
            }
            let idx = (to_f64_excel(&vals[1])? as usize).saturating_sub(1);
            Ok(flat_iter(&vals[0..1])
                .nth(idx)
                .cloned()
                .unwrap_or(Variant::Error(ExcelError::Ref)))
        }
        _ => Err(format!("WorksheetFunction.{} is not implemented", func)),
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::parser;

    /// Runs `body` after A1..A3 = 1, 2, 3 and returns B1 or the error.
    fn b1(body: &str) -> Result<Variant, String> {
        let source = format!(
            "Function Twice(x)\n    Twice = x * 2\nEnd Function\n\
             Sub Mark()\n    Range(\"E1\").Value = \"ran\"\nEnd Sub\n\
             Sub M()\n    Range(\"A1\").Value = 1\n    Range(\"A2\").Value = 2\n    \
             Range(\"A3\").Value = 3\n{body}\nEnd Sub\n"
        );
        let program = parser::parse(&source)?;
        let mut vm = Vm::new();
        vm.run_sub(&program, "M")?;
        Ok(vm
            .get_sheet_cells("sheet1")
            .and_then(|cells| cells.get(&(1, 2)))
            .map(|cell| cell.value.clone())
            .unwrap_or(Variant::Empty))
    }

    fn num(value: Variant) -> f64 {
        match value {
            Variant::Integer(i) => i as f64,
            Variant::Float(f) => f,
            other => panic!("not a number: {other:?}"),
        }
    }

    /// Ranges with several areas or on several sheets follow Excel's rules:
    /// blank cells, text and Booleans in them are not numbers.
    #[test]
    fn ranges_of_several_areas_and_sheets_are_read_as_ranges() {
        let run = |call: &str| {
            num(b1(&format!(
                "Set one = ActiveSheet\nWorksheets.Add\nSet two = ActiveSheet\n\
                 two.Range(\"A1\").Value = 10\ntwo.Range(\"A2\").Value = True\n\
                 one.Activate\nRange(\"B1\").Value = WorksheetFunction.{call}"
            ))
            .unwrap())
        };
        // Sheet one has 1, 2, 3 in A1:A3; sheet two has 10 and TRUE.
        let both = "one.Range(\"A1:A9\"), two.Range(\"A1:A9\")";
        assert_eq!(run(&format!("Sum({both})")), 16.0);
        assert_eq!(run(&format!("Average({both})")), 4.0);
        assert_eq!(run(&format!("Min({both})")), 1.0);
        assert_eq!(run(&format!("Median({both})")), 2.5);
        assert_eq!(run("Average(one.Range(\"A1:A2,A3:A9\"))"), 2.0);
        assert_eq!(run("Large(one.Range(\"A1:A2,A3\"), 2)"), 2.0);
        assert_eq!(
            run("SumProduct(one.Range(\"A1:A2\"), two.Range(\"A1:A2\"))"),
            10.0
        );
    }

    #[test]
    fn whole_line_ranges_and_range_variables_become_formula_references() {
        let sum = |body: &str| num(b1(body).unwrap());
        assert_eq!(
            sum("Set c = ActiveSheet.Columns(1)\nRange(\"B1\").Value = WorksheetFunction.Sum(c)"),
            6.0
        );
        assert_eq!(
            sum("Set w = ActiveSheet.Rows(2)\nRange(\"B1\").Value = WorksheetFunction.Sum(w)"),
            2.0
        );
        assert_eq!(
            sum("Set r = Range(\"A1:A2\")\nRange(\"B1\").Value = WorksheetFunction.Sum(r)"),
            3.0
        );
        assert_eq!(
            sum("Range(\"B1\").Value = WorksheetFunction.Sum(Range(\"A1\"), Range(\"A3\"))"),
            4.0
        );
    }

    #[test]
    fn scalar_and_array_arguments_become_formula_literals() {
        let value = |body: &str| b1(body).unwrap();
        assert_eq!(
            num(value(
                "Range(\"B1\").Value = WorksheetFunction.Sum(1.5, 2.25)"
            )),
            3.75
        );
        assert_eq!(
            num(value(
                "Range(\"B1\").Value = WorksheetFunction.Sum(Array(1, 2, 3))"
            )),
            6.0
        );
        assert_eq!(
            num(value(
                "Range(\"B1\").Value = WorksheetFunction.Sum(Array(1, Empty, 3))"
            )),
            4.0
        );
        assert_eq!(
            num(value(
                "Range(\"B1\").Value = WorksheetFunction.Max(DateSerial(2024, 1, 1), 1)"
            )),
            45292.0
        );
        assert_eq!(
            num(value("Range(\"B1\").Value = Application.Max(Empty, 2)")),
            2.0
        );
        assert_eq!(
            value("Range(\"B1\").Value = Application.IfError(CVErr(2007), \"x\")"),
            Variant::Str("x".into())
        );
    }

    #[test]
    fn application_run_and_evaluate() {
        assert_eq!(
            num(b1("Range(\"B1\").Value = Application.Run(\"Module1.Twice\", 4)").unwrap()),
            8.0
        );
        b1("Application.Run \"'Book.xlsm'!Mark\"").unwrap();
        assert_eq!(
            num(b1("Range(\"B1\").Value = Application.Evaluate(\"SUM(A1:A3)\")").unwrap()),
            6.0
        );
        assert_eq!(
            num(b1("Range(\"B1\").Value = Application.Evaluate(\"=A2*10\")").unwrap()),
            20.0
        );
    }

    #[test]
    fn worksheet_function_errors_are_reported() {
        for (body, needle) in [
            ("x = Application.Run(\"\")", "requires a macro name"),
            (
                "x = Application.Evaluate(\"1\", \"2\")",
                "takes one argument",
            ),
            (
                "x = WorksheetFunction.VLookup(99, Range(\"A1:A3\"), 1, False)",
                "WorksheetFunction class",
            ),
        ] {
            let error = b1(body).expect_err(body);
            assert!(error.contains(needle), "{body}: {error}");
        }
    }
}
