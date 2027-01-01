//! Binary operators and type coercion.

use super::*;

// ── Binary operators ──────────────────────────────────────────────────────────

/// `{1,2;3,4}` (parsed into `ARRAY_LITERAL_FN` of `ARRAY_ROW_FN` rows): a
/// flat row-major array; `array_shape_for_expr` reports its real shape. A
/// 1x1 constant is a plain scalar, as in Excel.
pub(super) fn eval_array_literal(rows: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    let mut values = Vec::new();
    for row in rows {
        let FormulaExpr::FuncCall { args, .. } = row else {
            return Err("malformed array constant".into());
        };
        for item in args {
            values.push(evaluate(item, cells)?);
        }
    }
    Ok(wrap_array(values))
}

/// Shape of a parsed array constant, if `expr` is one.
pub(super) fn array_literal_shape(expr: &FormulaExpr) -> Option<(usize, usize)> {
    match expr {
        FormulaExpr::FuncCall { name, args } if name == ARRAY_LITERAL_FN => {
            let cols = match args.first() {
                Some(FormulaExpr::FuncCall { args: row, .. }) => row.len(),
                _ => 0,
            };
            Some((args.len(), cols))
        }
        _ => None,
    }
}

/// Evaluates an operand of an arithmetic/comparison operator: a range is
/// lifted to its row-major array (Excel's array evaluation, e.g.
/// `A1:A5*2` or `SUMPRODUCT((A1:A5>2)*A1:A5)`); everything else as usual.
pub(super) fn evaluate_operand(expr: &FormulaExpr, cells: &CellMap) -> Result<Variant, String> {
    match expr {
        // Built as the array it ends up in, so the values are copied once.
        FormulaExpr::Range { c1, r1, c2, r2, .. } => {
            let cells_wanted =
                (u64::from(r1.abs_diff(*r2)) + 1) * (u64::from(c1.abs_diff(*c2)) + 1);
            let mut values = ThinVec::with_capacity(cells_wanted.min(1_000_000) as usize);
            for_each_collected(expr, cells, |value| values.push(value.clone()))?;
            Ok(Variant::Array(values))
        }
        _ => evaluate(expr, cells),
    }
}

/// An operand of an operator: a reference of several cells is cut down to
/// one in a formula that is not an array formula.
pub(super) fn operator_operand(
    expr: &FormulaExpr,
    cells: &CellMap,
) -> Result<(Variant, Shape), String> {
    if implicit_intersection()
        && let Some(area) = referenced_area(expr, cells)
    {
        let value = intersected_cell(area, cells).unwrap_or(Variant::Error(ExcelError::Value));
        return Ok((value, (1, 1)));
    }
    evaluate_operand_with_shape(expr, cells)
}

/// Applies `one` to a value, or to each element when it is an array, as a
/// one-value function does inside an array formula. An error element stays.
pub(super) fn for_each_value(value: Variant, one: impl Fn(&Variant) -> Variant) -> Variant {
    match value {
        Variant::Array(items) => Variant::Array(
            items
                .iter()
                .map(|item| match item {
                    Variant::Error(error) => Variant::Error(error.clone()),
                    item => one(item),
                })
                .collect::<Vec<_>>()
                .into(),
        ),
        Variant::Error(error) => Variant::Error(error),
        value => one(&value),
    }
}

/// Unary minus on an evaluated operand, element by element for an array.
pub(super) fn negate(value: Variant) -> Result<Variant, String> {
    match value {
        Variant::Integer(n) => Ok(Variant::Integer(-n)),
        Variant::Float(f) => Ok(Variant::Float(-f)),
        Variant::Array(values) => Ok(Variant::Array(
            values
                .into_iter()
                .map(|value| match value {
                    Variant::Error(error) => Variant::Error(error),
                    value => to_float(&value)
                        .map(|number| as_integer_if_whole(-number))
                        .unwrap_or(Variant::Error(ExcelError::Value)),
                })
                .collect(),
        )),
        Variant::VbaArray(array) => Ok(Variant::Array(
            array
                .elements
                .into_iter()
                .map(|value| match value {
                    Variant::Error(error) => Variant::Error(error),
                    value => to_float(&value)
                        .map(|number| as_integer_if_whole(-number))
                        .unwrap_or(Variant::Error(ExcelError::Value)),
                })
                .collect(),
        )),
        Variant::Error(error) => Ok(Variant::Error(error)),
        other => Ok(to_float(&other)
            .map(|number| as_integer_if_whole(-number))
            .unwrap_or(Variant::Error(ExcelError::Value))),
    }
}

/// Rows and columns of an array value.
pub(super) type Shape = (usize, usize);

/// Evaluates an operand together with its shape, each sub-expression once.
/// Asking `array_shape_for_expr` for the shape of an operator that was just
/// evaluated evaluates its operands again, which doubles the work for every
/// operator in a chain such as `1<2:52<1<2<3`.
pub(super) fn evaluate_operand_with_shape(
    expr: &FormulaExpr,
    cells: &CellMap,
) -> Result<(Variant, Shape), String> {
    match expr {
        FormulaExpr::BinOp { op, lhs, rhs } => {
            broadcast_binary_with_shape(lhs, rhs, cells, &|l, r| eval_scalar_binop(op, l, r))
        }
        FormulaExpr::FuncCall { name, args } if name == "POWER" && args.len() == 2 => {
            broadcast_binary_with_shape(&args[0], &args[1], cells, &scalar_power)
        }
        FormulaExpr::UnaryMinus(inner) => {
            let (value, shape) = operator_operand(inner, cells)?;
            Ok((negate(value)?, shape))
        }
        _ => {
            let value = evaluate_operand(expr, cells)?;
            let shape = match &value {
                Variant::Array(values) => array_shape_for_expr(expr, cells, values.len()),
                Variant::VbaArray(array) => array_shape_for_expr(expr, cells, array.elements.len()),
                _ => (1, 1),
            };
            Ok((value, shape))
        }
    }
}

/// Applies `f` element-wise with Excel's broadcasting rules (a 1-row/1-col
/// side stretches; mismatched sizes are `#VALUE!`) when either side is an
/// array, otherwise once on the two scalars.
pub(super) fn broadcast_binary(
    lhs: &FormulaExpr,
    rhs: &FormulaExpr,
    cells: &CellMap,
    f: &dyn Fn(&Variant, &Variant) -> Result<Variant, String>,
) -> Result<Variant, String> {
    broadcast_binary_with_shape(lhs, rhs, cells, f).map(|(value, _)| value)
}

/// `broadcast_binary`, also returning the shape of the result.
pub(super) fn broadcast_binary_with_shape(
    lhs: &FormulaExpr,
    rhs: &FormulaExpr,
    cells: &CellMap,
    f: &dyn Fn(&Variant, &Variant) -> Result<Variant, String>,
) -> Result<(Variant, Shape), String> {
    let (l, l_shape) = operator_operand(lhs, cells)?;
    let (r, r_shape) = operator_operand(rhs, cells)?;
    let mismatch = (Variant::Error(ExcelError::Value), (1, 1));
    // Propagate Excel error values through arithmetic
    if let Variant::Error(_) = &l {
        return Ok((l, (1, 1)));
    }
    if let Variant::Error(_) = &r {
        return Ok((r, (1, 1)));
    }
    let is_array = |v: &Variant| matches!(v, Variant::Array(_) | Variant::VbaArray(_));
    if is_array(&l) || is_array(&r) {
        let elements = |v: Variant| -> ThinVec<Variant> {
            match v {
                Variant::Array(values) => values,
                Variant::VbaArray(array) => ThinVec::from(array.elements.as_slice()),
                scalar => vec![scalar].into(),
            }
        };
        let (l_values, r_values) = (elements(l), elements(r));
        if l_shape.0.saturating_mul(l_shape.1) != l_values.len()
            || r_shape.0.saturating_mul(r_shape.1) != r_values.len()
        {
            return Ok(mismatch);
        }
        let rows = broadcast_dimension(l_shape.0, r_shape.0);
        let cols = broadcast_dimension(l_shape.1, r_shape.1);
        let (Some(rows), Some(cols)) = (rows, cols) else {
            return Ok(mismatch);
        };
        if array_too_large(rows, cols) {
            return Ok((Variant::Error(ExcelError::Num), (1, 1)));
        }
        let mut result = ThinVec::with_capacity(rows * cols);
        let mut held = ArrayBytes::default();
        for row in 0..rows {
            for col in 0..cols {
                let left_row = if l_shape.0 == 1 { 0 } else { row };
                let left_col = if l_shape.1 == 1 { 0 } else { col };
                let right_row = if r_shape.0 == 1 { 0 } else { row };
                let right_col = if r_shape.1 == 1 { 0 } else { col };
                let left = &l_values[left_row * l_shape.1 + left_col];
                let right = &r_values[right_row * r_shape.1 + right_col];
                result.push(held.keep(f(left, right)?)?);
            }
        }
        return Ok((Variant::Array(result), (rows, cols)));
    }
    Ok((f(&l, &r)?, (1, 1)))
}

pub(super) fn eval_binop(
    op: &BinOpKind,
    lhs: &FormulaExpr,
    rhs: &FormulaExpr,
    cells: &CellMap,
) -> Result<Variant, String> {
    broadcast_binary(lhs, rhs, cells, &|l, r| eval_scalar_binop(op, l, r))
}

/// Excel's `^`/`POWER` on two scalars: `0^0` and a negative base with a
/// fractional exponent are `#NUM!`, `0^negative` is `#DIV/0!`, overflow is
/// `#NUM!`, and text that isn't a number is `#VALUE!`.
pub(super) fn scalar_power(base: &Variant, exp: &Variant) -> Result<Variant, String> {
    if let Variant::Error(error) = base {
        return Ok(Variant::Error(error.clone()));
    }
    if let Variant::Error(error) = exp {
        return Ok(Variant::Error(error.clone()));
    }
    let (Ok(b), Ok(e)) = (to_float(base), to_float(exp)) else {
        return Ok(Variant::Error(ExcelError::Value));
    };
    if b == 0.0 && e == 0.0 {
        return Ok(Variant::Error(ExcelError::Num));
    }
    if b == 0.0 && e < 0.0 {
        return Ok(Variant::Error(ExcelError::DivZero));
    }
    // A negative number has a real root when the exponent is 1/odd.
    let root = (1.0 / e).round();
    let odd_root = b < 0.0 && root % 2.0 != 0.0 && (1.0 / e - root).abs() < 1e-9;
    let result = if odd_root && e.fract() != 0.0 {
        -(-b).powf(e)
    } else {
        b.powf(e)
    };
    if !result.is_finite() {
        return Ok(Variant::Error(ExcelError::Num));
    }
    Ok(as_integer_if_whole(result))
}

pub(super) fn broadcast_dimension(left: usize, right: usize) -> Option<usize> {
    if left == right {
        Some(left)
    } else if left == 1 {
        Some(right)
    } else if right == 1 {
        Some(left)
    } else {
        None
    }
}

/// The cell formula `lhs + rhs` or `lhs - rhs`. Excel drops the cancellation
/// noise of `=0.1+0.2-0.3` only in the last step of a formula.
pub(super) fn eval_final_sum(
    op: &BinOpKind,
    lhs: &FormulaExpr,
    rhs: &FormulaExpr,
    cells: &CellMap,
) -> Result<Variant, String> {
    broadcast_binary(lhs, rhs, cells, &|l, r| {
        let result = eval_scalar_binop(op, l, r)?;
        Ok(match (&result, to_float(l), to_float(r)) {
            (Variant::Float(x), Ok(a), Ok(b)) if snap_sum(*x, a, b) == 0.0 => Variant::Integer(0),
            _ => result,
        })
    })
}

pub(super) fn eval_scalar_binop(
    op: &BinOpKind,
    l: &Variant,
    r: &Variant,
) -> Result<Variant, String> {
    if let Variant::Error(error) = l {
        return Ok(Variant::Error(error.clone()));
    }
    if let Variant::Error(error) = r {
        return Ok(Variant::Error(error.clone()));
    }
    match op {
        BinOpKind::Add | BinOpKind::Sub | BinOpKind::Mul | BinOpKind::Div => {
            let (Ok(lf), Ok(rf)) = (to_float(l), to_float(r)) else {
                return Ok(Variant::Error(ExcelError::Value));
            };
            let result = match op {
                BinOpKind::Add => lf + rf,
                BinOpKind::Sub => lf - rf,
                BinOpKind::Mul => lf * rf,
                BinOpKind::Div => {
                    if rf == 0.0 {
                        return Ok(Variant::Error(ExcelError::DivZero));
                    }
                    lf / rf
                }
                _ => unreachable!(),
            };
            if !result.is_finite() {
                return Ok(Variant::Error(ExcelError::Num));
            }
            if result.is_subnormal() {
                return Ok(Variant::Integer(0));
            }
            Ok(as_integer_if_whole(result))
        }
        BinOpKind::Concat => {
            if let (Variant::Str(a), Variant::Str(b)) = (l, r)
                && text_too_long(a.len().saturating_add(b.len()))
            {
                return Ok(Variant::Error(ExcelError::Value));
            }
            Ok(Variant::Str(format!("{}{}", to_str(l), to_str(r)).into()))
        }
        BinOpKind::Eq => Ok(Variant::Boolean(operator_eq(l, r))),
        BinOpKind::Ne => Ok(Variant::Boolean(!operator_eq(l, r))),
        BinOpKind::Lt => Ok(Variant::Boolean(operator_cmp(l, r) == Ordering::Less)),
        BinOpKind::Le => Ok(Variant::Boolean(operator_cmp(l, r) != Ordering::Greater)),
        BinOpKind::Gt => Ok(Variant::Boolean(operator_cmp(l, r) == Ordering::Greater)),
        BinOpKind::Ge => Ok(Variant::Boolean(operator_cmp(l, r) != Ordering::Less)),
    }
}

/// The `=` operator: unlike a lookup, a blank cell equals 0, "" and FALSE.
pub(super) fn operator_eq(l: &Variant, r: &Variant) -> bool {
    match (l, r) {
        (Variant::Empty | Variant::Null, _) | (_, Variant::Empty | Variant::Null) => {
            operator_cmp(l, r) == Ordering::Equal
        }
        _ => variant_eq(l, r),
    }
}

/// Excel's ordering for the `<`/`<=`/`>`/`>=` operators: numbers sort
/// before text, text before logical values; text compares case-insensitively;
/// a blank cell is 0 against a number, "" against text and FALSE against a
/// logical. Never fails, unlike `variant_cmp` (used by functions with their
/// own coercion rules).
pub(super) fn operator_cmp(l: &Variant, r: &Variant) -> Ordering {
    #[derive(PartialEq, PartialOrd)]
    enum Key {
        Num(f64),
        Text(String),
        Bool(bool),
    }
    fn key(v: &Variant, other: &Variant) -> Key {
        match v {
            Variant::Integer(n) => Key::Num(*n as f64),
            Variant::Float(f) => Key::Num(*f),
            Variant::Date(d) => Key::Num(*d as f64),
            Variant::Boolean(b) => Key::Bool(*b),
            Variant::Str(s) => Key::Text(s.to_lowercase()),
            Variant::Empty | Variant::Null => match other {
                Variant::Str(_) => Key::Text(String::new()),
                Variant::Boolean(_) => Key::Bool(false),
                _ => Key::Num(0.0),
            },
            other => Key::Text(to_str(other).to_lowercase()),
        }
    }
    // The common cases, without building the keys below.
    match (l, r) {
        (Variant::Integer(x), Variant::Integer(y)) => {
            return x.cmp(y);
        }
        (Variant::Float(x), Variant::Float(y)) => {
            return num_cmp(*x, *y);
        }
        (Variant::Str(x), Variant::Str(y)) if x.is_ascii() && y.is_ascii() => {
            return x
                .bytes()
                .map(|b| b.to_ascii_lowercase())
                .cmp(y.bytes().map(|b| b.to_ascii_lowercase()));
        }
        _ => {}
    }
    let rank = |k: &Key| match k {
        Key::Num(_) => 0,
        Key::Text(_) => 1,
        Key::Bool(_) => 2,
    };
    let (a, b) = (key(l, r), key(r, l));
    match (&a, &b) {
        (Key::Num(x), Key::Num(y)) => num_cmp(*x, *y),
        (Key::Text(x), Key::Text(y)) => x.cmp(y),
        (Key::Bool(x), Key::Bool(y)) => x.cmp(y),
        _ => rank(&a).cmp(&rank(&b)),
    }
}

// ── Type helpers ──────────────────────────────────────────────────────────────

pub(super) fn to_float(v: &Variant) -> Result<f64, String> {
    match v {
        Variant::Integer(n) => Ok(*n as f64),
        Variant::Float(f) => Ok(*f),
        Variant::Currency(value) => Ok(elixcee_types::currency_to_f64(*value)),
        Variant::Boolean(b) => Ok(if *b { 1.0 } else { 0.0 }),
        Variant::Date(s) => Ok(*s as f64),
        Variant::Error(e) => Err(e.to_string()),
        Variant::Empty => Ok(0.0),
        // VBA Null never reaches the worksheet-formula engine (a Null is
        // never stored in a cell -- see the write path, which treats it as
        // blank). Grouped with Empty for the same reason a blank cell is 0.
        Variant::Null => Ok(0.0),
        Variant::Str(s) => {
            text_to_number(s).ok_or_else(|| format!("Cannot convert '{}' to a number", s))
        }
        Variant::Array(_) | Variant::VbaArray(_) => Err("Cannot convert array to number".into()),
        Variant::Record(_) => Err("Cannot convert record to number".into()),
    }
}

pub(super) fn to_str(v: &Variant) -> String {
    match v {
        Variant::Str(s) => s.clone().into(),
        // Excel holds 15 digits.
        Variant::Integer(n) if n.unsigned_abs() >= 1_000_000_000_000_000 => {
            number_to_text(*n as f64)
        }
        Variant::Integer(n) => n.to_string(),
        Variant::Float(f) => number_to_text(*f),
        Variant::Currency(value) => number_to_text(elixcee_types::currency_to_f64(*value)),
        Variant::Boolean(b) => {
            if *b {
                "TRUE".into()
            } else {
                "FALSE".into()
            }
        }
        Variant::Date(s) => s.to_string(),
        Variant::Error(e) => e.as_str().to_string(),
        Variant::Empty | Variant::Null => String::new(),
        Variant::Array(a) => a.iter().map(to_str).collect::<Vec<_>>().join(", "),
        Variant::VbaArray(a) => a.elements.iter().map(to_str).collect::<Vec<_>>().join(", "),
        Variant::Record(_) => "[Record]".into(),
    }
}

pub(super) fn is_truthy(v: &Variant) -> bool {
    match v {
        Variant::Boolean(b) => *b,
        Variant::Integer(n) => *n != 0,
        Variant::Float(f) => *f != 0.0,
        Variant::Currency(value) => *value != 0,
        Variant::Str(s) => !s.is_empty(),
        Variant::Date(_) => true,
        Variant::Error(_) => false,
        Variant::Empty | Variant::Null => false,
        Variant::Array(a) => !a.is_empty(),
        Variant::VbaArray(a) => !a.elements.is_empty(),
        Variant::Record(_) => true,
    }
}

pub(super) fn variant_eq(a: &Variant, b: &Variant) -> bool {
    match (a, b) {
        (Variant::Integer(x), Variant::Integer(y)) => x == y,
        (Variant::Float(x), Variant::Float(y)) => num_eq(*x, *y),
        (Variant::Integer(x), Variant::Float(y)) => num_eq(*x as f64, *y),
        (Variant::Float(x), Variant::Integer(y)) => num_eq(*x, *y as f64),
        (Variant::Date(x), Variant::Date(y)) => x == y,
        (Variant::Date(x), Variant::Integer(y)) => x == y,
        (Variant::Integer(x), Variant::Date(y)) => x == y,
        (Variant::Str(x), Variant::Str(y)) => x.eq_ignore_ascii_case(y),
        (Variant::Boolean(x), Variant::Boolean(y)) => x == y,
        (Variant::Empty, Variant::Empty) => true,
        (Variant::Error(_), _) | (_, Variant::Error(_)) => false,
        _ => false,
    }
}

/// Equality for an exact-match lookup, which tells numbers apart to the last
/// bit (`0.1+0.2` is not found as `0.3`), and matches `*`, `?` and `~` in a
/// text key as wildcards.
pub(super) fn lookup_eq(value: &Variant, key: &Variant) -> bool {
    match (value, key) {
        (Variant::Float(x), Variant::Float(y)) => x == y,
        (Variant::Integer(x), Variant::Float(y)) => *x as f64 == *y,
        (Variant::Float(x), Variant::Integer(y)) => *x == *y as f64,
        (Variant::Str(text), Variant::Str(pattern)) if has_wildcard(pattern) => {
            wildcard_match(&text.to_uppercase(), &pattern.to_uppercase())
        }
        _ => variant_eq(value, key),
    }
}

/// Whether a lookup key is a wildcard pattern.
pub(super) fn has_wildcard(key: &str) -> bool {
    key.contains(['*', '?', '~'])
}

pub(super) fn variant_cmp(a: &Variant, b: &Variant) -> Result<Ordering, String> {
    let af = to_float(a)?;
    let bf = to_float(b)?;
    af.partial_cmp(&bf)
        .ok_or_else(|| "Cannot compare NaN values".into())
}

pub(super) fn as_integer_if_whole(f: f64) -> Variant {
    if f.fract() == 0.0 && f >= i64::MIN as f64 && f <= i64::MAX as f64 {
        Variant::Integer(f as i64)
    } else {
        Variant::Float(f)
    }
}

/// Extract a numeric value from a Variant, ignoring non-numeric types.
pub(super) fn as_f64(v: &Variant) -> Option<f64> {
    match v {
        Variant::Integer(n) => Some(*n as f64),
        Variant::Float(f) => Some(*f),
        _ => None,
    }
}

/// Calls `f` for every position of the rectangle, row by row, with the empty
/// value where there is no cell. A whole row is read at once instead of
/// looking each column up.
pub(super) fn for_each_in_rows(
    cells: &CellMap,
    (r1, c1): (u32, u32),
    (r2, c2): (u32, u32),
    mut f: impl FnMut(&Variant),
) {
    let width = (c2 - c1) as usize + 1;
    if width == 1 {
        let empty = Variant::Empty;
        (r1..=r2).for_each(|row| f(cell_ref(cells, row, c1).unwrap_or(&empty)));
        return;
    }
    for row in r1..=r2 {
        let (keys, contents) = cells.row_span(row, c1, c2);
        if keys.len() == width {
            contents.iter().for_each(|cell| f(&cell.value));
            continue;
        }
        let mut done = 0;
        for (&(_, col), cell) in keys.iter().zip(contents) {
            while done < (col - c1) as usize {
                f(&Variant::Empty);
                done += 1;
            }
            f(&cell.value);
            done += 1;
        }
        while done < width {
            f(&Variant::Empty);
            done += 1;
        }
    }
}

/// Expand a single formula argument into a flat list of Variant values.
/// Range → all cells row-major. Scalar → single value.
pub(super) fn collect_values(expr: &FormulaExpr, cells: &CellMap) -> Result<Vec<Variant>, String> {
    match expr {
        FormulaExpr::Range { c1, r1, c2, r2, .. } => {
            let (rmin, rmax) = (r1.min(r2), r1.max(r2));
            let (cmin, cmax) = (c1.min(c2), c1.max(c2));
            let rows = (rmax - rmin + 1) as u64;
            let cols = (cmax - cmin + 1) as u64;
            if rows * cols > 1_000_000 {
                return Err(format!(
                    "Range too large ({} cells); maximum is 1,000,000",
                    rows * cols
                ));
            }
            let mut vals = Vec::with_capacity((rows * cols) as usize);
            for_each_in_rows(cells, (*rmin, *cmin), (*rmax, *cmax), |value| {
                vals.push(value.clone());
            });
            Ok(vals)
        }
        FormulaExpr::FuncCall { name, args }
            if name.eq_ignore_ascii_case("OFFSET") && args.len() >= 3 =>
        {
            Ok(offset_values(args, cells)?)
        }
        other => match evaluate(other, cells)? {
            Variant::Array(values) => Ok(values.into()),
            Variant::VbaArray(array) => Ok(array.elements),
            value => Ok(vec![value]),
        },
    }
}

/// `f` over the values `collect_values` would return, reading a plain range
/// where it lies instead of copying it.
pub(super) fn for_each_collected(
    expr: &FormulaExpr,
    cells: &CellMap,
    mut f: impl FnMut(&Variant),
) -> Result<(), String> {
    if let FormulaExpr::Range { c1, r1, c2, r2, .. } = expr {
        let (rmin, rmax) = (r1.min(r2), r1.max(r2));
        let (cmin, cmax) = (c1.min(c2), c1.max(c2));
        let size = (rmax - rmin + 1) as u64 * (cmax - cmin + 1) as u64;
        if size > 1_000_000 {
            return Err(format!(
                "Range too large ({size} cells); maximum is 1,000,000"
            ));
        }
        for_each_in_rows(cells, (*rmin, *cmin), (*rmax, *cmax), f);
        return Ok(());
    }
    collect_values(expr, cells)?.iter().for_each(&mut f);
    Ok(())
}

/// The numbers of `expr`: what is not a number is left out.
pub(super) fn collect_numbers(expr: &FormulaExpr, cells: &CellMap) -> Result<Vec<f64>, String> {
    let mut numbers = Vec::new();
    for_each_collected(expr, cells, |value| numbers.extend(as_f64(value)))?;
    Ok(numbers)
}

/// Resolve an OFFSET reference to its bounded row-major cell values.
///
/// OFFSET is a reference-producing function.  Keeping the reference expansion
/// here (rather than returning only its top-left cell) lets aggregators and
/// dynamic-array consumers share the same height/width semantics.
/// The reference `OFFSET` returns, as its top row, left column, height and width.
pub(super) fn offset_reference(
    args: &[FormulaExpr],
    cells: &CellMap,
) -> Result<(i64, i64, i64, i64), String> {
    if args.len() < 3 || args.len() > 5 {
        return Err("OFFSET requires 3 to 5 arguments".into());
    }
    let (base_row, base_col, base_height, base_width) = match &args[0] {
        FormulaExpr::CellRef { row, col, .. } => (*row, *col, 1_i64, 1_i64),
        FormulaExpr::Range { r1, c1, r2, c2, .. } => (
            *r1,
            *c1,
            (i64::from(r1.max(r2) - r1.min(r2)) + 1),
            (i64::from(c1.max(c2) - c1.min(c2)) + 1),
        ),
        _ => return Err("OFFSET: first argument must be a cell or range reference".into()),
    };
    let integer_argument = |arg: &FormulaExpr, label: &str| -> Result<i64, String> {
        let value = to_float(&evaluate(arg, cells)?)?;
        if !value.is_finite() || value.fract() != 0.0 || value < i64::MIN as f64 {
            return Err(format!("OFFSET: {label} must be an integer"));
        }
        if value > i64::MAX as f64 {
            return Err(format!("OFFSET: {label} is out of range"));
        }
        Ok(value as i64)
    };
    let row_offset = integer_argument(&args[1], "row offset")?;
    let col_offset = integer_argument(&args[2], "column offset")?;
    // `OFFSET(a,0,0,,1)` keeps the height of `a`.
    let given = |i: usize| {
        args.get(i)
            .filter(|arg| !matches!(arg, FormulaExpr::Omitted))
    };
    let mut height = given(3)
        .map(|arg| integer_argument(arg, "height"))
        .transpose()?
        .unwrap_or(base_height);
    let mut width = given(4)
        .map(|arg| integer_argument(arg, "width"))
        .transpose()?
        .unwrap_or(base_width);
    if height == 0 || width == 0 {
        return Err("OFFSET: reference is outside the worksheet".into());
    }
    let mut row = i64::from(base_row)
        .checked_add(row_offset)
        .ok_or_else(|| "OFFSET: row overflow".to_string())?;
    let mut col = i64::from(base_col)
        .checked_add(col_offset)
        .ok_or_else(|| "OFFSET: column overflow".to_string())?;
    // A negative size counts upwards or leftwards from that cell.
    let flip = |start: &mut i64, size: &mut i64| {
        if *size < 0 {
            *start = start.saturating_add(*size).saturating_add(1);
            *size = size.saturating_neg();
        }
    };
    flip(&mut row, &mut height);
    flip(&mut col, &mut width);
    if row < 1 || col < 1 {
        return Err("OFFSET: reference is outside the worksheet".into());
    }
    Ok((row, col, height, width))
}

pub(super) fn offset_values(args: &[FormulaExpr], cells: &CellMap) -> Result<Vec<Variant>, String> {
    let (row, col, height, width) = offset_reference(args, cells)?;
    let total = (height as u64)
        .checked_mul(width as u64)
        .ok_or_else(|| "OFFSET: range is too large".to_string())?;
    if total > 1_000_000 {
        return Err("OFFSET: range too large (maximum is 1,000,000 cells)".into());
    }
    let mut values = Vec::with_capacity(total as usize);
    for row_delta in 0..height {
        for col_delta in 0..width {
            let target_row = row
                .checked_add(row_delta)
                .ok_or_else(|| "OFFSET: row overflow".to_string())?;
            let target_col = col
                .checked_add(col_delta)
                .ok_or_else(|| "OFFSET: column overflow".to_string())?;
            if target_row > u32::MAX as i64 || target_col > u32::MAX as i64 {
                return Err("OFFSET: reference is outside the worksheet".into());
            }
            values.push(cell_val(cells, target_row as u32, target_col as u32));
        }
    }
    Ok(values)
}

pub(super) fn collect_all(args: &[FormulaExpr], cells: &CellMap) -> Result<Vec<Variant>, String> {
    let mut out = vec![];
    for a in args {
        let values = collect_values(a, cells)?;
        if array_too_large(out.len().saturating_add(values.len()), 1) {
            return Err(array_limit_error("function arguments"));
        }
        out.extend(values);
    }
    Ok(out)
}

/// Flatten the engine's bounded one-dimensional array representation for
/// functions whose worksheet contract consumes a value range.
pub(super) fn flatten_values(values: Vec<Variant>) -> Vec<Variant> {
    // Plain cell ranges hold no nested arrays; `variant_values` would
    // allocate a one-element vector for each of their cells.
    if !values
        .iter()
        .any(|v| matches!(v, Variant::Array(_) | Variant::VbaArray(_)))
    {
        return values;
    }
    values.into_iter().flat_map(variant_values).collect()
}

/// Collect numeric values for scalar statistical aggregators while retaining
/// Excel worksheet errors.  Range text and logical values remain excluded;
/// array-produced values are flattened one level, matching the existing
/// bounded-array representation.
pub(super) fn collect_numeric_values_with_errors(
    args: &[FormulaExpr],
    cells: &CellMap,
) -> Result<Vec<f64>, ExcelError> {
    let mut numbers = Vec::new();
    if args
        .iter()
        .all(|arg| matches!(arg, FormulaExpr::Range { .. }))
    {
        let (mut seen, mut first_error) = (0usize, None);
        for arg in args {
            for_each_collected(arg, cells, |value| {
                seen += 1;
                if let Variant::Error(error) = value {
                    first_error.get_or_insert_with(|| error.clone());
                } else {
                    numbers.extend(as_f64(value));
                }
            })
            .map_err(|_| ExcelError::Value)?;
            if array_too_large(seen, 1) {
                return Err(ExcelError::Value);
            }
        }
        return match first_error {
            Some(error) => Err(error),
            None => Ok(numbers),
        };
    }
    let values = collect_all(args, cells).map_err(|_| ExcelError::Value)?;
    for value in values {
        match value {
            Variant::Error(error) => return Err(error),
            Variant::Array(values) => {
                for value in values {
                    if let Variant::Error(error) = value {
                        return Err(error);
                    }
                    if let Some(number) = as_f64(&value) {
                        numbers.push(number);
                    }
                }
            }
            Variant::VbaArray(array) => {
                for value in array.elements {
                    if let Variant::Error(error) = value {
                        return Err(error);
                    }
                    if let Some(number) = as_f64(&value) {
                        numbers.push(number);
                    }
                }
            }
            value => {
                if let Some(number) = as_f64(&value) {
                    numbers.push(number);
                }
            }
        }
    }
    Ok(numbers)
}

pub(super) fn expression_shape(expr: &FormulaExpr, cells: &CellMap) -> Result<(u64, u64), String> {
    match expr {
        FormulaExpr::Range { c1, r1, c2, r2, .. } => Ok((
            (r1.max(r2) - r1.min(r2) + 1) as u64,
            (c1.max(c2) - c1.min(c2) + 1) as u64,
        )),
        _ => Ok((collect_values(expr, cells)?.len() as u64, 1)),
    }
}

pub(super) fn ensure_same_shape(
    expected: (u64, u64),
    expr: &FormulaExpr,
    cells: &CellMap,
    function_name: &str,
) -> Result<(), String> {
    if expression_shape(expr, cells)? != expected {
        return Err(format!("{function_name}: ranges must have the same shape"));
    }
    Ok(())
}

/// A plain range argument read in place: its cells in row-major order,
/// without copying them into a list the way `collect_values` does.
#[derive(Clone, Copy)]
pub(super) struct RangeArea {
    row: u32,
    col: u32,
    cols: u32,
    pub(super) len: usize,
}

impl RangeArea {
    /// `None` when `expr` is not a range, or is one `collect_values` rejects.
    pub(super) fn of(expr: &FormulaExpr) -> Option<Self> {
        let FormulaExpr::Range { c1, r1, c2, r2, .. } = expr else {
            return None;
        };
        let rows = u64::from(r1.max(r2) - r1.min(r2)) + 1;
        let cols = u64::from(c1.max(c2) - c1.min(c2)) + 1;
        (rows * cols <= 1_000_000).then(|| RangeArea {
            row: *r1.min(r2),
            col: *c1.min(c2),
            cols: cols as u32,
            len: (rows * cols) as usize,
        })
    }

    pub(super) fn get<'a>(&self, cells: &'a CellMap, index: usize) -> &'a Variant {
        let index = index as u32;
        cell_ref(
            cells,
            self.row + index / self.cols,
            self.col + index % self.cols,
        )
        .unwrap_or(&Variant::Empty)
    }
}

pub(super) fn cell_val(cells: &CellMap, row: u32, col: u32) -> Variant {
    cells
        .get(&(row, col))
        .map(|c| c.value.clone())
        .unwrap_or(Variant::Empty)
}

/// Borrow a cell value without cloning. Returns `None` for missing/empty cells.
pub(super) fn cell_ref(cells: &CellMap, row: u32, col: u32) -> Option<&Variant> {
    cells.get(&(row, col)).map(|c| &c.value)
}
