//! `WorksheetFunction.X(...)` / `Application.X(...)` for any function the
//! formula engine implements: the call is written as a formula over the
//! Range arguments' addresses and evaluated against their sheet.

use super::*;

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
        let mut sheet: Option<String> = None;
        let mut rendered = Vec::with_capacity(args.len());
        for arg in args {
            if matches!(arg, Expr::OmittedArg) {
                rendered.push(String::new());
                continue;
            }
            if let Some(range) = self.arg_range(arg)? {
                match &sheet {
                    Some(current) if *current != range.sheet => {
                        return Err(format!(
                            "WorksheetFunction.{}: ranges on different worksheets are not supported",
                            func
                        ));
                    }
                    _ => sheet = Some(range.sheet.clone()),
                }
                rendered.push(
                    range
                        .areas
                        .iter()
                        .map(|area| area_reference(*area))
                        .collect::<Vec<_>>()
                        .join(","),
                );
                continue;
            }
            let value = self.eval_expr(arg)?;
            rendered.push(formula_literal(&value)?);
        }
        let text = format!("={}({})", func.to_uppercase(), rendered.join(","));
        let sheet = sheet.unwrap_or_else(|| self.active_sheet.clone());
        let result = self.eval_formula_text_on(&sheet, &text)?;
        match result {
            Variant::Error(error) if raise => Err(format!(
                "Unable to get the {} property of the WorksheetFunction class ({})",
                func, error
            )),
            other => Ok(other),
        }
    }

    /// `Application.Run "Macro", args...`: calls a Sub or Function by name.
    /// A `Module1.` or `'Book.xlsm'!` prefix on the name is ignored.
    pub(super) fn application_run(&mut self, args: &[Expr]) -> Result<Variant, String> {
        let (target, rest) = args
            .split_first()
            .ok_or_else(|| "Application.Run requires a macro name".to_string())?;
        let target = vba_to_str(&self.eval_expr(target)?);
        let name = target
            .rsplit('!')
            .next()
            .unwrap_or(&target)
            .rsplit('.')
            .next()
            .unwrap_or(&target)
            .trim()
            .to_lowercase();
        if name.is_empty() {
            return Err("Application.Run requires a macro name".to_string());
        }
        if self.user_funcs.contains_key(&name) {
            return self.eval_expr(&Expr::FuncCall {
                name,
                args: rest.to_vec(),
            });
        }
        self.exec_stmt_inner(&Stmt::CallSub {
            name,
            args: rest.to_vec(),
        })?;
        Ok(Variant::Empty)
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
        let sheet = self.active_sheet.clone();
        self.eval_formula_text_on(&sheet, &text)
    }

    fn eval_formula_text_on(&mut self, sheet: &str, text: &str) -> Result<Variant, String> {
        let expr = formula::parse(text)?;
        let sheet_number = self
            .sheet_order
            .iter()
            .position(|name| name == sheet)
            .map_or(1, |index| index + 1);
        let empty = HashMap::new();
        let cells = self.sheets.get(sheet).unwrap_or(&empty);
        formula::with_sheet_context(sheet_number, self.sheet_order.len(), || {
            formula::evaluate_formula(&expr, cells)
        })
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
        Variant::Array(items) => {
            let parts = items
                .iter()
                .map(|item| match item {
                    Variant::Array(_) => Err(
                        "worksheet function argument: nested arrays are not supported".to_string(),
                    ),
                    other => formula_literal(other).map(|text| {
                        if text.is_empty() {
                            "0".to_string()
                        } else {
                            text
                        }
                    }),
                })
                .collect::<Result<Vec<_>, _>>()?;
            format!("{{{}}}", parts.join(","))
        }
        other => {
            return Err(format!(
                "unsupported worksheet function argument: {:?}",
                other
            ));
        }
    })
}
