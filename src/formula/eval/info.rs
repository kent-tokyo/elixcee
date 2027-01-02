//! Logic, lookup and information functions.

use super::*;

// ── Logic ─────────────────────────────────────────────────────────────────────

pub(super) fn func_switch(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() < 3 {
        return Err("SWITCH requires at least 3 arguments".into());
    }
    let expr = evaluate(&args[0], cells)?;
    if matches!(&expr, Variant::Array(_) | Variant::VbaArray(_)) {
        let expression_values = variant_values(expr);
        let count = expression_values.len();
        let has_default = args.len().is_multiple_of(2);
        let pair_end = if has_default {
            args.len() - 1
        } else {
            args.len()
        };
        let mut selected = vec![None; count];

        let broadcast = |value: Variant| -> Result<Vec<Variant>, ExcelError> {
            let values = variant_values(value);
            if values.len() == 1 {
                Ok(vec![values[0].clone(); count])
            } else if values.len() == count {
                Ok(values)
            } else {
                Err(ExcelError::Value)
            }
        };

        let mut i = 1;
        while i + 1 < pair_end {
            let match_values = broadcast(evaluate(&args[i], cells)?);
            let match_values = match match_values {
                Ok(values) => values,
                Err(error) => return Ok(Variant::Error(error)),
            };
            let mut matched = vec![false; count];
            for index in 0..count {
                if selected[index].is_some() {
                    continue;
                }
                if let Variant::Error(error) = &expression_values[index] {
                    selected[index] = Some(Variant::Error(error.clone()));
                    continue;
                }
                if !matches!(&match_values[index], Variant::Error(_))
                    && variant_eq(&expression_values[index], &match_values[index])
                {
                    matched[index] = true;
                }
            }
            if matched.iter().any(|matched| *matched) {
                let result_values = match broadcast(evaluate(&args[i + 1], cells)?) {
                    Ok(values) => values,
                    Err(error) => return Ok(Variant::Error(error)),
                };
                for index in 0..count {
                    if matched[index] {
                        selected[index] = Some(result_values[index].clone());
                    }
                }
            }
            i += 2;
        }

        if selected.iter().any(Option::is_none) {
            if has_default {
                let default_values = match broadcast(evaluate(&args[args.len() - 1], cells)?) {
                    Ok(values) => values,
                    Err(error) => return Ok(Variant::Error(error)),
                };
                for (index, value) in selected.iter_mut().enumerate() {
                    if value.is_none() {
                        *value = Some(default_values[index].clone());
                    }
                }
            } else {
                for value in &mut selected {
                    if value.is_none() {
                        *value = Some(Variant::Error(ExcelError::NA));
                    }
                }
            }
        }
        return Ok(Variant::Array(
            selected.into_iter().map(Option::unwrap).collect(),
        ));
    }
    let mut i = 1;
    while i + 1 < args.len() {
        let v = evaluate(&args[i], cells)?;
        if variant_eq(&expr, &v) {
            return evaluate(&args[i + 1], cells);
        }
        i += 2;
    }
    // odd remaining arg = default
    if args.len().is_multiple_of(2) {
        evaluate(&args[args.len() - 1], cells)
    } else {
        Err("SWITCH: no match found".into())
    }
}

pub(super) fn func_xor(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.is_empty() {
        return Err("XOR requires at least 1 argument".into());
    }
    let mut count = 0;
    for arg in args {
        for value in collect_values(arg, cells)? {
            match value {
                Variant::Error(error) => return Ok(Variant::Error(error)),
                value if is_truthy(&value) => count += 1,
                _ => {}
            }
        }
    }
    Ok(Variant::Boolean(count % 2 == 1))
}

// ── Lookup ────────────────────────────────────────────────────────────────────

pub(super) fn func_choose(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() < 2 {
        return Err("CHOOSE requires at least 2 arguments".into());
    }
    let choose_index = |index: &Variant| -> Result<Option<usize>, String> {
        let index = to_float(index)?;
        if !index.is_finite() {
            return Ok(None);
        }
        let idx = index as i64;
        if idx < 1 || idx >= args.len() as i64 {
            return Ok(None);
        }
        Ok(Some(idx as usize))
    };
    let choose_one = |index: &Variant| -> Result<Variant, String> {
        let Some(idx) = choose_index(index)? else {
            return Ok(Variant::Error(ExcelError::Value));
        };
        // A selected reference is an array result in worksheet context.  Do
        // not force it through the scalar evaluator, which would reject a
        // Range.
        match &args[idx] {
            FormulaExpr::Range { .. } => {
                Ok(Variant::Array((collect_values(&args[idx], cells)?).into()))
            }
            _ => evaluate(&args[idx], cells),
        }
    };

    match evaluate(&args[0], cells)? {
        Variant::Array(indices) => {
            let mut result = Vec::new();
            for index in indices {
                // An invalid index is a CHOOSE argument error, not an
                // elementwise worksheet error.  Validate the complete index
                // array before allowing selected expressions to contribute
                // their own errors to the result array.
                if choose_index(&index)?.is_none() {
                    return Ok(Variant::Error(ExcelError::Value));
                }
                match choose_one(&index)? {
                    Variant::Array(values) => result.extend(values),
                    Variant::VbaArray(array) => result.extend(array.elements),
                    Variant::Error(error) => result.push(Variant::Error(error)),
                    value => result.push(value),
                }
            }
            Ok(Variant::Array(result.into()))
        }
        Variant::VbaArray(indices) => {
            let mut result = Vec::new();
            for index in indices.elements {
                if choose_index(&index)?.is_none() {
                    return Ok(Variant::Error(ExcelError::Value));
                }
                match choose_one(&index)? {
                    Variant::Array(values) => result.extend(values),
                    Variant::VbaArray(array) => result.extend(array.elements),
                    Variant::Error(error) => result.push(Variant::Error(error)),
                    value => result.push(value),
                }
            }
            Ok(Variant::Array(result.into()))
        }
        index => choose_one(&index),
    }
}

pub(super) fn func_column(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    match args.first() {
        None => Ok(Variant::Integer(caller_cell().1 as i64)),
        Some(FormulaExpr::CellRef { col, .. }) => Ok(Variant::Integer(*col as i64)),
        Some(FormulaExpr::Range { c1, .. }) => Ok(Variant::Integer(*c1 as i64)),
        Some(FormulaExpr::FuncCall { name, args }) if name == "INDIRECT" => {
            Ok(match super::lambda::indirect_target(args, cells)? {
                Some((((_, c1), (_, c2)), _)) => Variant::Integer(i64::from(c1.min(c2))),
                None => Variant::Error(ExcelError::Ref),
            })
        }
        Some(other) => {
            evaluate(other, cells)?;
            Ok(Variant::Integer(1))
        }
    }
}

pub(super) fn func_columns(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 1 {
        return Err("COLUMNS requires 1 argument".into());
    }
    let columns = formula_array_dimensions(&args[0], cells)?.map_or(1, |(_, columns)| columns);
    Ok(Variant::Integer(columns as i64))
}

pub(super) fn func_lookup(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() < 2 || args.len() > 3 {
        return Err("LOOKUP requires 2 or 3 arguments".into());
    }
    let key = evaluate(&args[0], cells)?;
    let lookup_shape = expression_shape(&args[1], cells)?;
    let (rows, cols) = (lookup_shape.0 as usize, lookup_shape.1 as usize);
    if rows != 1 && cols != 1 {
        if args.len() != 2 {
            return Ok(Variant::Error(ExcelError::Value));
        }
        // The array form searches the first column of a tall array (or the
        // first row of a wide one) and returns from the last.
        let values = collect_values(&args[1], cells)?;
        if values.len() != rows * cols {
            return Ok(Variant::Error(ExcelError::Value));
        }
        let (len, step, last) = if cols > rows {
            (cols, 1, (rows - 1) * cols)
        } else {
            (rows, cols, cols - 1)
        };
        return Ok(approximate_match(
            len,
            |i| values[i * step].clone(),
            &key,
            std::cmp::Ordering::Greater,
        )
        .map(|i| values[i * step + last].clone())
        .unwrap_or(Variant::Error(ExcelError::NA)));
    }
    let lookup = collect_values(&args[1], cells)?;
    let result = if args.len() == 3 {
        let shape = expression_shape(&args[2], cells)?;
        if shape != lookup_shape && shape.0 != 1 && shape.1 != 1 {
            return Ok(Variant::Error(ExcelError::Value));
        }
        collect_values(&args[2], cells)?
    } else {
        lookup.clone()
    };
    if result.len() != lookup.len() {
        return Ok(Variant::Error(ExcelError::Value));
    }

    approximate_match(
        lookup.len(),
        |i| lookup[i].clone(),
        &key,
        std::cmp::Ordering::Greater,
    )
    .and_then(|i| result.get(i).cloned())
    .map(Ok)
    .unwrap_or(Ok(Variant::Error(ExcelError::NA)))
}

pub(super) fn func_xmatch(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() < 2 || args.len() > 4 {
        return Err("XMATCH requires 2 to 4 arguments".into());
    }
    let key = evaluate(&args[0], cells)?;
    let lookup_shape = expression_shape(&args[1], cells)?;
    if lookup_shape.0 != 1 && lookup_shape.1 != 1 {
        return Ok(Variant::Error(ExcelError::Value));
    }
    let match_mode = if args.len() >= 3 {
        match lookup_mode(&evaluate(&args[2], cells)?) {
            Ok(mode) => mode,
            Err(_) => return Ok(Variant::Error(ExcelError::Value)),
        }
    } else {
        0
    };
    let search_mode = if args.len() >= 4 {
        match lookup_mode(&evaluate(&args[3], cells)?) {
            Ok(mode) => mode,
            Err(_) => return Ok(Variant::Error(ExcelError::Value)),
        }
    } else {
        1
    };

    if match_mode == 0
        && matches!(search_mode, 1 | -1)
        && let Some(area) = RangeArea::of(&args[1])
    {
        let found = first_exact(&args[1], cells, &area, &key, search_mode == -1);
        return Ok(found.map_or(Variant::Error(ExcelError::NA), |i| {
            Variant::Integer((i + 1) as i64)
        }));
    }
    let lookup = collect_values(&args[1], cells)?;

    if matches!(search_mode, 2 | -2) {
        if match_mode == 2 {
            return Err("XMATCH: wildcard match_mode is incompatible with binary search".into());
        }
        match validate_lookup_sorted(&lookup, search_mode == 2) {
            Ok(true) => {}
            Ok(false) => return Ok(Variant::Error(ExcelError::NA)),
            Err(_) => return Ok(Variant::Error(ExcelError::Value)),
        }
        let index = xlookup_binary_index(&lookup, &key, search_mode == 2, match_mode)?;
        return Ok(index
            .map(|i| Variant::Integer((i + 1) as i64))
            .unwrap_or(Variant::Error(ExcelError::NA)));
    }

    let iter: Box<dyn Iterator<Item = usize>> = match search_mode {
        -1 => Box::new((0..lookup.len()).rev()),
        1 => Box::new(0..lookup.len()),
        mode => return Err(format!("XMATCH: unsupported search_mode {}", mode)),
    };

    match match_mode {
        0 => {
            for i in iter {
                if variant_eq(&lookup[i], &key) {
                    return Ok(Variant::Integer((i + 1) as i64));
                }
            }
        }
        -1 | 1 => {
            if let Some(i) = approximate_lookup_index(&lookup, &key, match_mode == 1, iter) {
                return Ok(Variant::Integer((i + 1) as i64));
            }
        }
        2 => {
            let pattern = to_str(&key);
            for i in iter {
                if wildcard_match(&to_str(&lookup[i]), &pattern) {
                    return Ok(Variant::Integer((i + 1) as i64));
                }
            }
        }
        m => return Err(format!("XMATCH: unsupported match_mode {}", m)),
    }
    Ok(Variant::Error(ExcelError::NA))
}

// ── Info functions ────────────────────────────────────────────────────────────

/// Answers `test` for the argument's value, or for each element of an array
/// inside an array formula. An argument that cannot be a single value is
/// `#VALUE!`, which the `IS` functions report on rather than fail with.
fn each_operand(expr: &FormulaExpr, cells: &CellMap, test: impl Fn(&Variant) -> bool) -> Variant {
    match operator_operand(expr, cells).map(|(value, _)| value) {
        Ok(Variant::Array(items)) => Variant::Array(
            items
                .iter()
                .map(|item| Variant::Boolean(test(item)))
                .collect::<Vec<_>>()
                .into(),
        ),
        Ok(value) => Variant::Boolean(test(&value)),
        Err(_) => Variant::Boolean(test(&Variant::Error(ExcelError::Value))),
    }
}

pub(super) fn func_isblank(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 1 {
        return Err("ISBLANK requires 1 argument".into());
    }
    Ok(each_operand(&args[0], cells, |v| {
        matches!(v, Variant::Empty)
    }))
}

pub(super) fn func_isformula(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 1 {
        return Err("ISFORMULA requires 1 argument".into());
    }
    match &args[0] {
        FormulaExpr::CellRef {
            col, row, sheet, ..
        } if sheet.is_none() => Ok(Variant::Boolean(
            cells
                .get(&(*row, *col))
                .is_some_and(|cell| cell.formula.is_some()),
        )),
        FormulaExpr::Range {
            c1,
            r1,
            c2,
            r2,
            sheet,
            ..
        } if sheet.is_none() => Ok(Variant::Array(
            (*r1..=*r2)
                .flat_map(|row| {
                    (*c1..=*c2).map(move |col| {
                        Variant::Boolean(
                            cells
                                .get(&(row, col))
                                .is_some_and(|cell| cell.formula.is_some()),
                        )
                    })
                })
                .collect(),
        )),
        FormulaExpr::CellRef { .. } | FormulaExpr::Range { .. } => {
            Err("ISFORMULA: cross-sheet references require workbook context".into())
        }
        _ => Ok(Variant::Boolean(false)),
    }
}

pub(super) fn func_isomitted(args: &[FormulaExpr], _cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 1 {
        return Err("ISOMITTED requires 1 argument".into());
    }
    Ok(Variant::Boolean(
        matches!(args[0], FormulaExpr::Omitted)
            || matches!(&args[0], FormulaExpr::FuncCall { name, args } if args.is_empty() && binding_is_omitted(name)),
    ))
}

pub(super) fn func_sheet(args: &[FormulaExpr], _cells: &CellMap) -> Result<Variant, String> {
    if args.len() > 1 {
        return Err("SHEET requires 0 or 1 argument".into());
    }
    let (sheet_number, _) = sheet_context();
    if let Some(reference) = args.first() {
        match reference {
            FormulaExpr::CellRef { sheet, .. } | FormulaExpr::Range { sheet, .. }
                if sheet.is_some() =>
            {
                return Ok(Variant::Error(ExcelError::NA));
            }
            FormulaExpr::CellRef { .. }
            | FormulaExpr::Range { .. }
            | FormulaExpr::FuncCall { .. } => {}
            _ => return Ok(Variant::Error(ExcelError::Value)),
        }
    }
    Ok(Variant::Integer(sheet_number as i64))
}

pub(super) fn func_sheets(args: &[FormulaExpr], _cells: &CellMap) -> Result<Variant, String> {
    if args.len() > 1 {
        return Err("SHEETS requires 0 or 1 argument".into());
    }
    let (_, sheet_count) = sheet_context();
    if let Some(reference) = args.first() {
        match reference {
            FormulaExpr::CellRef { sheet, .. } | FormulaExpr::Range { sheet, .. }
                if sheet.is_some() =>
            {
                return Ok(Variant::Integer(1));
            }
            FormulaExpr::CellRef { .. }
            | FormulaExpr::Range { .. }
            | FormulaExpr::FuncCall { .. } => return Ok(Variant::Integer(1)),
            _ => return Ok(Variant::Error(ExcelError::Value)),
        }
    }
    Ok(Variant::Integer(sheet_count as i64))
}

pub(super) fn func_isref(args: &[FormulaExpr], _cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 1 {
        return Err("ISREF requires 1 argument".into());
    }
    let is_reference = match &args[0] {
        FormulaExpr::CellRef { .. } | FormulaExpr::Range { .. } => true,
        FormulaExpr::FuncCall { name, .. } => {
            name.eq_ignore_ascii_case("INDIRECT") || name.eq_ignore_ascii_case("OFFSET")
        }
        _ => false,
    };
    Ok(Variant::Boolean(is_reference))
}

pub(super) fn func_areas(args: &[FormulaExpr], _cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 1 {
        return Err("AREAS requires 1 argument".into());
    }
    if let FormulaExpr::FuncCall { name, args } = &args[0]
        && name == super::UNION_FN
    {
        return Ok(Variant::Integer(args.len() as i64));
    }
    let is_reference = match &args[0] {
        FormulaExpr::CellRef { .. } | FormulaExpr::Range { .. } => true,
        FormulaExpr::FuncCall { name, .. } => {
            name.eq_ignore_ascii_case("INDIRECT") || name.eq_ignore_ascii_case("OFFSET")
        }
        _ => false,
    };
    if is_reference {
        Ok(Variant::Integer(1))
    } else {
        Ok(Variant::Error(ExcelError::Value))
    }
}

pub(super) fn func_info(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 1 {
        return Err("INFO requires 1 argument".into());
    }
    let info_type = to_str(&evaluate(&args[0], cells)?).to_ascii_lowercase();
    match info_type.as_str() {
        "system" => Ok(Variant::Str(
            if cfg!(target_os = "macos") {
                "mac"
            } else {
                "pcdos"
            }
            .into(),
        )),
        "osversion" => Ok(Variant::Str(std::env::consts::OS.into())),
        "release" => Ok(Variant::Str(env!("CARGO_PKG_VERSION").into())),
        "recalc" => Ok(Variant::Str("Automatic".into())),
        // Directory, memory, and file-count values are host-sensitive and can
        // disclose information in a headless service, so they remain explicit
        // unsupported results rather than guessed placeholders.
        _ => Ok(Variant::Error(ExcelError::NA)),
    }
}

pub(super) fn func_iserror(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 1 {
        return Err("ISERROR requires 1 argument".into());
    }
    Ok(each_operand(&args[0], cells, |v| {
        matches!(v, Variant::Error(_))
    }))
}

/// ISERR: an error other than #N/A.
pub(super) fn func_iserr(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 1 {
        return Err("ISERR requires 1 argument".into());
    }
    Ok(Variant::Boolean(match evaluate(&args[0], cells) {
        Ok(Variant::Error(error)) => error != ExcelError::NA,
        Ok(_) => false,
        Err(_) => true,
    }))
}

pub(super) fn func_isna(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 1 {
        return Err("ISNA requires 1 argument".into());
    }
    Ok(Variant::Boolean(matches!(
        evaluate(&args[0], cells),
        Ok(Variant::Error(ExcelError::NA))
    )))
}

pub(super) fn func_isnumber(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 1 {
        return Err("ISNUMBER requires 1 argument".into());
    }
    Ok(match operator_operand(&args[0], cells)?.0 {
        // Inside an array formula each element answers, errors included.
        Variant::Array(items) => Variant::Array(
            items
                .iter()
                .map(|item| {
                    Variant::Boolean(matches!(item, Variant::Integer(_) | Variant::Float(_)))
                })
                .collect::<Vec<_>>()
                .into(),
        ),
        value => Variant::Boolean(matches!(value, Variant::Integer(_) | Variant::Float(_))),
    })
}

pub(super) fn func_istext(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 1 {
        return Err("ISTEXT requires 1 argument".into());
    }
    Ok(each_operand(&args[0], cells, |v| {
        matches!(v, Variant::Str(_))
    }))
}

pub(super) fn func_islogical(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 1 {
        return Err("ISLOGICAL requires 1 argument".into());
    }
    Ok(each_operand(&args[0], cells, |v| {
        matches!(v, Variant::Boolean(_))
    }))
}

pub(super) fn func_isnontext(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 1 {
        return Err("ISNONTEXT requires 1 argument".into());
    }
    Ok(Variant::Boolean(!matches!(
        evaluate(&args[0], cells).unwrap_or(Variant::Empty),
        Variant::Str(_)
    )))
}

// ── N / NA / TYPE / ERROR.TYPE / FORMULATEXT / CELL ──────────────────────────

pub(super) fn func_na(args: &[FormulaExpr], _cells: &CellMap) -> Result<Variant, String> {
    if !args.is_empty() {
        return Err("NA takes no arguments".into());
    }
    Ok(Variant::Error(ExcelError::NA))
}

pub(super) fn func_n(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 1 {
        return Err("N requires 1 argument".into());
    }
    Ok(match evaluate(&args[0], cells)? {
        Variant::Integer(n) => Variant::Integer(n),
        Variant::Float(f) => Variant::Float(f),
        Variant::Date(s) => Variant::Integer(s),
        Variant::Boolean(b) => Variant::Integer(if b { 1 } else { 0 }),
        Variant::Error(e) => Variant::Error(e),
        _ => Variant::Integer(0),
    })
}

pub(super) fn func_type_fn(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 1 {
        return Err("TYPE requires 1 argument".into());
    }
    // A range can't be shown in one cell: its type is that of an error.
    let code = match evaluate(&args[0], cells).unwrap_or(Variant::Error(ExcelError::Value)) {
        Variant::Integer(_)
        | Variant::Float(_)
        | Variant::Date(_)
        | Variant::Currency(_)
        | Variant::Empty
        | Variant::Null => 1,
        Variant::Str(_) => 2,
        Variant::Boolean(_) => 4,
        Variant::Error(_) => 16,
        Variant::Array(_) | Variant::VbaArray(_) => 64,
        Variant::Record(_) => 64,
    };
    Ok(Variant::Integer(code))
}

pub(super) fn func_error_type(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 1 {
        return Err("ERROR.TYPE requires 1 argument".into());
    }
    // Evaluation errors map to #VALUE! (code 3); non-errors return #N/A
    let v = evaluate(&args[0], cells).unwrap_or(Variant::Error(ExcelError::Value));
    let code: i64 = match v {
        Variant::Error(ExcelError::Null) => 1,
        Variant::Error(ExcelError::DivZero) => 2,
        Variant::Error(ExcelError::Value) => 3,
        Variant::Error(ExcelError::Ref) => 4,
        Variant::Error(ExcelError::Name) => 5,
        Variant::Error(ExcelError::Num) => 6,
        Variant::Error(ExcelError::NA) => 7,
        _ => return Ok(Variant::Error(ExcelError::NA)),
    };
    Ok(Variant::Integer(code))
}

pub(super) fn func_formulatext(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 1 {
        return Err("FORMULATEXT requires 1 argument".into());
    }
    let (row, col) = match &args[0] {
        FormulaExpr::CellRef { row, col, .. } => (*row, *col),
        FormulaExpr::Range { r1, c1, .. } => (*r1, *c1),
        _ => return Ok(Variant::Error(ExcelError::Value)),
    };
    match cells.get(&(row, col)).and_then(|c| c.formula.as_ref()) {
        Some(f) => Ok(Variant::Str(
            format!("={}", f.strip_prefix('=').unwrap_or(f)).into(),
        )),
        None => Ok(Variant::Error(ExcelError::NA)),
    }
}

pub(crate) fn col_to_letter(mut col: u32) -> String {
    let mut s = String::new();
    while col > 0 {
        col -= 1;
        s.insert(0, (b'A' + (col % 26) as u8) as char);
        col /= 26;
    }
    s
}

pub(super) fn func_cell(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.is_empty() || args.len() > 2 {
        return Err("CELL requires 1 or 2 arguments".into());
    }
    let info = to_str(&evaluate(&args[0], cells)?).to_lowercase();
    let (row, col) = if args.len() == 2 {
        match &args[1] {
            FormulaExpr::CellRef { row, col, .. } => (*row, *col),
            FormulaExpr::Range { r1, c1, .. } => (*r1, *c1),
            _ => (1u32, 1u32),
        }
    } else {
        (1u32, 1u32)
    };

    // Excel in French or German takes its own names for these, and saves the
    // formula with them.
    let info = match info.as_str() {
        "adresse" => "address",
        "colonne" | "spalte" => "col",
        "ligne" | "zeile" => "row",
        "contenu" | "inhalt" => "contents",
        other => other,
    };
    Ok(match info {
        "address" => Variant::Str(format!("${}${}", col_to_letter(col), row).into()),
        "col" => Variant::Integer(col as i64),
        "row" => Variant::Integer(row as i64),
        "contents" => cell_val(cells, row, col),
        "type" => {
            let v = cell_val(cells, row, col);
            Variant::Str(match v {
                Variant::Empty => "b".into(),
                Variant::Str(_) => "l".into(),
                _ => "v".into(),
            })
        }
        "filename" | "prefix" | "format" => Variant::Str(String::new().into()),
        "protect" | "parentheses" | "color" => Variant::Integer(0),
        "width" => Variant::Integer(8),
        _ => Variant::Error(ExcelError::Value),
    })
}

// ── Statistics ────────────────────────────────────────────────────────────────

pub(super) fn collect_nums(args: &[FormulaExpr], cells: &CellMap) -> Result<Vec<f64>, String> {
    Ok(flatten_values(collect_all(args, cells)?)
        .into_iter()
        .filter_map(|value| as_f64(&value))
        .collect())
}

pub(super) fn func_stdev_s(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    let nums = match collect_direct_numeric_args(args, cells, true) {
        Ok(values) => values,
        Err(error) => return Ok(Variant::Error(error)),
    };
    if nums.len() < 2 {
        return Ok(Variant::Error(ExcelError::DivZero));
    }
    let mean = nums.iter().sum::<f64>() / nums.len() as f64;
    let var = nums.iter().map(|x| (x - mean).powi(2)).sum::<f64>() / (nums.len() - 1) as f64;
    Ok(Variant::Float(var.sqrt()))
}

pub(super) fn func_stdev_p(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    let nums = match collect_direct_numeric_args(args, cells, true) {
        Ok(values) => values,
        Err(error) => return Ok(Variant::Error(error)),
    };
    if nums.is_empty() {
        return Ok(Variant::Error(ExcelError::DivZero));
    }
    let mean = nums.iter().sum::<f64>() / nums.len() as f64;
    let var = nums.iter().map(|x| (x - mean).powi(2)).sum::<f64>() / nums.len() as f64;
    Ok(Variant::Float(var.sqrt()))
}

pub(super) fn func_var_s(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    let nums = match collect_direct_numeric_args(args, cells, true) {
        Ok(values) => values,
        Err(error) => return Ok(Variant::Error(error)),
    };
    if nums.len() < 2 {
        return Ok(Variant::Error(ExcelError::DivZero));
    }
    let mean = nums.iter().sum::<f64>() / nums.len() as f64;
    Ok(Variant::Float(
        nums.iter().map(|x| (x - mean).powi(2)).sum::<f64>() / (nums.len() - 1) as f64,
    ))
}

pub(super) fn func_var_p(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    let nums = match collect_direct_numeric_args(args, cells, true) {
        Ok(values) => values,
        Err(error) => return Ok(Variant::Error(error)),
    };
    if nums.is_empty() {
        return Ok(Variant::Error(ExcelError::DivZero));
    }
    let mean = nums.iter().sum::<f64>() / nums.len() as f64;
    Ok(Variant::Float(
        nums.iter().map(|x| (x - mean).powi(2)).sum::<f64>() / nums.len() as f64,
    ))
}

pub(super) fn func_var_a(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    let values = match collect_a_values(args, cells) {
        Ok(values) => values,
        Err(error) => return Ok(Variant::Error(error)),
    };
    if values.len() < 2 {
        return Ok(Variant::Error(ExcelError::DivZero));
    }
    let mean = values.iter().sum::<f64>() / values.len() as f64;
    Ok(Variant::Float(
        values.iter().map(|x| (x - mean).powi(2)).sum::<f64>() / (values.len() - 1) as f64,
    ))
}

pub(super) fn func_var_pa(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    let values = match collect_a_values(args, cells) {
        Ok(values) => values,
        Err(error) => return Ok(Variant::Error(error)),
    };
    if values.is_empty() {
        return Err("VARPA requires at least 1 value".into());
    }
    let mean = values.iter().sum::<f64>() / values.len() as f64;
    Ok(Variant::Float(
        values.iter().map(|x| (x - mean).powi(2)).sum::<f64>() / values.len() as f64,
    ))
}

pub(super) fn func_ftest(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 2 {
        return Err("FTEST requires 2 arguments".into());
    }
    let first = collect_nums(std::slice::from_ref(&args[0]), cells)?;
    let second = collect_nums(std::slice::from_ref(&args[1]), cells)?;
    if first.len() < 2 || second.len() < 2 {
        return Ok(Variant::Error(ExcelError::DivZero));
    }
    let variance = |values: &[f64]| {
        let mean = values.iter().sum::<f64>() / values.len() as f64;
        values
            .iter()
            .map(|value| (value - mean).powi(2))
            .sum::<f64>()
            / (values.len() - 1) as f64
    };
    let first_variance = variance(&first);
    let second_variance = variance(&second);
    if !first_variance.is_finite()
        || !second_variance.is_finite()
        || first_variance <= 0.0
        || second_variance <= 0.0
    {
        return Ok(Variant::Error(ExcelError::DivZero));
    }
    let ratio = (first_variance / second_variance).max(second_variance / first_variance);
    let p = (2.0 * f_cdf_rt(ratio, (first.len() - 1) as f64, (second.len() - 1) as f64)).min(1.0);
    Ok(Variant::Float(p))
}

pub(super) fn func_chitest(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 2 {
        return Err("CHITEST requires 2 arguments".into());
    }
    let observed = collect_nums(std::slice::from_ref(&args[0]), cells)?;
    let expected = collect_nums(std::slice::from_ref(&args[1]), cells)?;
    if observed.is_empty() || observed.len() != expected.len() {
        return Ok(Variant::Error(ExcelError::NA));
    }
    let dimensions = |expr: &FormulaExpr| match expr {
        FormulaExpr::Range { r1, r2, c1, c2, .. } => Some((
            ((*r1).max(*r2) - (*r1).min(*r2) + 1) as usize,
            ((*c1).max(*c2) - (*c1).min(*c2) + 1) as usize,
        )),
        _ => array_literal_shape(expr),
    };
    let (rows, cols) = dimensions(&args[0]).unwrap_or((1, observed.len()));
    if dimensions(&args[1]).is_some_and(|shape| shape != (rows, cols)) {
        return Ok(Variant::Error(ExcelError::NA));
    }
    let degrees = match (rows, cols) {
        (1, 1) => return Ok(Variant::Error(ExcelError::NA)),
        (1, cols) => cols - 1,
        (rows, 1) => rows - 1,
        (rows, cols) => (rows - 1) * (cols - 1),
    };
    let mut statistic = 0.0;
    for (actual, expected) in observed.iter().zip(expected.iter()) {
        if *expected == 0.0 {
            return Ok(Variant::Error(ExcelError::DivZero));
        }
        if !actual.is_finite() || !expected.is_finite() || *expected < 0.0 {
            return Ok(Variant::Error(ExcelError::Num));
        }
        statistic += (actual - expected).powi(2) / expected;
    }
    Ok(Variant::Float(reg_inc_gamma_q(
        degrees as f64 / 2.0,
        statistic / 2.0,
    )))
}

pub(super) fn func_stdev_a(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    Ok(Variant::Float(to_float(&func_var_a(args, cells)?)?.sqrt()))
}

pub(super) fn func_stdev_pa(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    Ok(Variant::Float(to_float(&func_var_pa(args, cells)?)?.sqrt()))
}
