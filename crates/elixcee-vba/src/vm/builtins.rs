//! VBA built-in functions.

use super::*;

impl<X: Backend> Engine<X> {
    #[doc(hidden)]
    pub fn eval_vba_func(&mut self, name: &str, args: &[Expr]) -> Result<Variant, String> {
        if name == "inputbox" {
            if args.is_empty() {
                // Zero-argument probe from `is_known_builtin_function`.
                return Err("InputBox requires a Prompt".to_string());
            }
            return self.eval_input_box(args, false);
        }
        if name == "isobject" {
            if args.len() != 1 {
                return Err("IsObject requires 1 argument".to_string());
            }
            let is_object = match &args[0] {
                Expr::Var(name) if name == "nothing" => true,
                Expr::Var(name) => {
                    self.object_variable_ref(name).is_some()
                        || self
                            .current_class_instance_id()
                            .is_some_and(|id| self.class_object_field(id, name).is_some())
                }
                Expr::FuncCall { name, .. } => {
                    self.vba
                        .user_funcs
                        .get(name)
                        .and_then(|function| function.return_type.as_deref())
                        .is_some_and(|type_name| self.is_object_type_name(Some(type_name)))
                        || self.vba.object_arrays.contains_key(name)
                }
                _ => false,
            };
            return Ok(Variant::Boolean(is_object));
        }
        if name == "typename"
            && let [arg] = args
            && let Some(type_name) = self.object_type_name(arg)?
        {
            return Ok(Variant::Str(type_name.into()));
        }
        if matches!(name, "typename" | "vartype")
            && self.vba.excel_compat
            && let [Expr::Integer(n)] = args
            && i16::try_from(*n).is_ok()
        {
            return Ok(if name == "typename" {
                Variant::Str("Integer".into())
            } else {
                Variant::Integer(2)
            });
        }
        // `TypeName(CInt(x))` names the type of the conversion, which the
        // value itself does not carry.
        if name == "typename"
            && self.vba.excel_compat
            && let [Expr::FuncCall { name: function, .. }] = args
            && !self.vba.user_funcs.contains_key(function)
        {
            let converted = match function.as_str() {
                "cbyte" => Some("Byte"),
                "cint" => Some("Integer"),
                "csng" => Some("Single"),
                _ => None,
            };
            if let Some(converted) = converted {
                // The conversion still runs, for its own errors.
                self.eval_expr(&args[0])?;
                return Ok(Variant::Str(converted.into()));
            }
        }
        // `TypeName(CByte(1) + CByte(2))`: the values do not carry their
        // types, so read them off the expression.
        if matches!(name, "typename" | "vartype")
            && self.vba.excel_compat
            && let [expr @ Expr::BinOp { .. }] = args
            && let Some(ty) = self.static_numeric_type(expr)
        {
            self.eval_expr(expr)?;
            return Ok(if name == "typename" {
                Variant::Str(ty.name().into())
            } else {
                Variant::Integer(ty.var_type())
            });
        }
        if name == "typename"
            && self.vba.excel_compat
            && let [Expr::Var(var)] = args
            && self.vba.typed_locals.get(var) == Some(&ScalarType::Date)
        {
            return Ok(Variant::Str("Date".into()));
        }
        // A variable declared `As Integer` reports its declared type.
        if name == "typename"
            && let [Expr::Var(var)] = args
            && let Some(ty @ (ScalarType::Byte | ScalarType::Integer | ScalarType::Single)) =
                self.vba.typed_locals.get(var).copied()
        {
            let name = match ty {
                ScalarType::Byte => "Byte",
                ScalarType::Integer => "Integer",
                _ => "Single",
            };
            return Ok(Variant::Str(name.into()));
        }
        if matches!(name, "lbound" | "ubound")
            && let Some(Expr::Var(array_name)) = args.first()
        {
            let dimension = self.array_func_dimension(args.get(1))?;
            if let Some(array) = self.vba.object_arrays.get(array_name) {
                return match array.bounds.get(dimension - 1) {
                    Some(bound) => Ok(Variant::Integer(if name == "lbound" {
                        bound.lower
                    } else {
                        bound.upper
                    })),
                    None => Err("Subscript out of range".to_string()),
                };
            }
        }
        if name == "isarray"
            && let Some(Expr::Var(array_name)) = args.first()
            && self.vba.object_arrays.contains_key(array_name)
        {
            return Ok(Variant::Boolean(true));
        }
        let vals: Vec<Variant> = args
            .iter()
            .map(|a| self.eval_expr(a))
            .collect::<Result<_, _>>()?;
        match name {
            "dir" => self.eval_dir(&vals),
            "rgb" => {
                if vals.len() != 3 {
                    return Err("RGB requires 3 arguments".to_string());
                }
                let mut parts = [0i64; 3];
                for (part, value) in parts.iter_mut().zip(&vals) {
                    *part = to_i64_rounded(value)?.clamp(0, 255);
                }
                Ok(Variant::Integer(
                    parts[0] + parts[1] * 256 + parts[2] * 65536,
                ))
            }
            "int" => {
                let f = to_f64(vals.first().ok_or("INT requires 1 argument")?)?;
                Ok(as_int_if_whole(f.floor()))
            }
            "cbyte" | "clng" | "cint" => {
                // Real VBA's CInt/CLng use banker's rounding (round-half-
                // to-even), same as Round() — `to_i64_rounded`'s own doc
                // comment already claims this ("the same round-half-to-
                // even ... that CLng/Round use"), but this arm used Rust's
                // default round-half-away-from-zero until now: `CInt(0.5)`
                // was `1`, not real VBA's `0`.
                let v = vals.first().ok_or("CByte/CInt/CLng requires 1 argument")?;
                let rounded =
                    coerce_vba_numeric(v, self.vba.formula_locale)?.round_ties_even() as i64;
                let (type_name, lower, upper) = match name {
                    "cbyte" => ("Byte", 0, 255),
                    "cint" => ("Integer", i16::MIN as i64, i16::MAX as i64),
                    _ => ("Long", i32::MIN as i64, i32::MAX as i64),
                };
                if !(lower..=upper).contains(&rounded) {
                    return Err(format!(
                        "Overflow: {} value {} is outside {} range {}..{}",
                        type_name, rounded, type_name, lower, upper
                    ));
                }
                Ok(Variant::Integer(rounded))
            }
            "cbool" => {
                let v = vals.first().ok_or("CBool requires 1 argument")?;
                let b = match v {
                    Variant::Boolean(b) => *b,
                    // A string is only ever a literal "True"/"False" or a
                    // numeric-string in real VBA — never routed through the
                    // shared CLng/CInt numeric-coercion path (that's the
                    // bug this arm used to have: CBool("True") tried to
                    // parse "True" as a number and errored).
                    Variant::Str(s) => match s.trim().to_lowercase().as_str() {
                        "true" => true,
                        "false" => false,
                        _ => coerce_vba_numeric(v, self.vba.formula_locale)? != 0.0,
                    },
                    other => to_f64(other)? != 0.0,
                };
                Ok(Variant::Boolean(b))
            }
            "fix" => {
                // Truncates toward zero — unlike Int(), which floors toward
                // negative infinity. `Fix(-3.9)` is `-3`, not `-4`.
                let f = to_f64(vals.first().ok_or("Fix requires 1 argument")?)?;
                Ok(as_int_if_whole(f.trunc()))
            }
            "sgn" => {
                let f = to_f64(vals.first().ok_or("Sgn requires 1 argument")?)?;
                let n: i64 = if f > 0.0 {
                    1
                } else if f < 0.0 {
                    -1
                } else {
                    0
                };
                Ok(Variant::Integer(n))
            }
            "round" => {
                // VBA's own Round() uses banker's rounding (round-half-to-
                // even) — the same convention `to_i64_rounded` documents
                // for `\`/`Mod` operand coercion — which is NOT what
                // WorksheetFunction.Round (Excel's ROUND() formula, round-
                // half-away-from-zero) does. They're genuinely different
                // functions in real VBA/Excel, not aliases of each other,
                // so this doesn't share `eval_wsf`'s "round" arm.
                let f = to_f64(vals.first().ok_or("Round requires 1 argument")?)?;
                let digits = if vals.len() >= 2 {
                    to_f64(&vals[1])? as i32
                } else {
                    0
                };
                // Unlike WorksheetFunction.Round/Excel's ROUND(), which both
                // accept a negative NumDigitsAfterDecimal to round left of
                // the decimal point, real VBA's Round() raises "Invalid
                // procedure call or argument" for a negative digit count.
                if digits < 0 {
                    return Err("Invalid procedure call or argument".into());
                }
                let factor = 10f64.powi(digits);
                Ok(as_int_if_whole((f * factor).round_ties_even() / factor))
            }
            "ccur" => coerce_currency(
                vals.first().ok_or("CCur requires 1 argument")?,
                self.vba.formula_locale,
            ),
            "cvar" => Ok(vals.first().cloned().unwrap_or(Variant::Empty)),
            "atn" | "sin" | "cos" | "tan" => {
                let f = to_f64(vals.first().ok_or("Atn/Sin/Cos/Tan requires 1 argument")?)?;
                Ok(Variant::Float(match name {
                    "atn" => f.atan(),
                    "sin" => f.sin(),
                    "cos" => f.cos(),
                    _ => f.tan(),
                }))
            }
            "clnglng" => {
                let v = vals.first().ok_or("CLngLng requires 1 argument")?;
                Ok(Variant::Integer(
                    coerce_vba_numeric(v, self.vba.formula_locale)?.round_ties_even() as i64,
                ))
            }
            "cdbl" | "csng" => {
                let f = coerce_vba_numeric(
                    vals.first().ok_or("CDbl requires 1 argument")?,
                    self.vba.formula_locale,
                )?;
                Ok(Variant::Float(f))
            }
            "cstr" => {
                let value = vals.first().ok_or("CStr requires 1 argument")?;
                let mut text = match value {
                    Variant::Float(f) => vba_float_string(*f),
                    _ => value.to_string(),
                };
                if matches!(value, Variant::Date(_))
                    && self.vba.formula_locale == formula::FormulaLocale::JaJp
                {
                    text = text.replace('-', "/");
                }
                Ok(Variant::Str(text.into()))
            }
            "str" => {
                // Unlike CStr, real VBA's Str() reserves a leading space
                // for the sign position on a non-negative number
                // (`Str(459)` is `" 459"`, not `"459"`) — a well-known VBA
                // quirk, and a real behavior difference from CStr, not an
                // alias of it. Scoped to numeric inputs, the only case
                // Str() is documented for; anything else falls back to the
                // same plain-Display formatting CStr uses.
                let v = vals.first().ok_or("Str requires 1 argument")?;
                let non_negative_number = matches!(v, Variant::Integer(n) if *n >= 0)
                    || matches!(v, Variant::Float(f) if *f >= 0.0);
                let s = if non_negative_number {
                    format!(" {}", v)
                } else {
                    v.to_string()
                };
                Ok(Variant::Str(s.into()))
            }
            "val" => {
                // Real VBA's Val() parses a leading numeric prefix and
                // stops at the first character that doesn't fit, returning
                // 0 only if there's no valid numeric prefix at all —
                // Val("123abc") is 123, not 0. A strict whole-string parse
                // (what this used to do) makes any trailing non-numeric
                // character silently zero out the entire value.
                let s = match vals.first().ok_or("Val requires 1 argument")? {
                    Variant::Str(s) => s.clone(),
                    v => v.to_string().into(),
                };
                Ok(as_int_if_whole(parse_vba_val_prefix(&s)))
            }
            "len" | "lenb" => {
                // UTF-16 code units, as VBA strings are: Len("𠮷") is 2.
                // LenB counts their bytes.
                let units = match vals.first().ok_or("Len requires 1 argument")? {
                    Variant::Str(s) => crate::formula::cjk::utf16_len(s) as i64,
                    Variant::Empty => 0,
                    Variant::Null => return Ok(Variant::Null),
                    v => crate::formula::cjk::utf16_len(&v.to_string()) as i64,
                };
                Ok(Variant::Integer(if name == "lenb" {
                    units * 2
                } else {
                    units
                }))
            }
            "left" => {
                let s = value_text(vals.first().ok_or("Left requires 2 arguments")?);
                let n = vba_length_arg(vals.get(1).ok_or("Left requires 2 arguments")?)?;
                Ok(Variant::Str(char_slice(&s, 0, n).into()))
            }
            "right" => {
                let s = vba_to_str(vals.first().ok_or("Right requires 2 arguments")?);
                let n = vba_length_arg(vals.get(1).ok_or("Right requires 2 arguments")?)?;
                let chars: Vec<char> = s.chars().collect();
                Ok(Variant::Str(
                    chars[chars.len().saturating_sub(n)..].iter().collect(),
                ))
            }
            "mid" => {
                if vals.len() < 2 {
                    return Err("Mid requires at least 2 arguments".into());
                }
                let s = value_text(&vals[0]);
                // Excel: a start below 1 or a negative length is error 5
                let start = vba_start_arg(&vals[1])? - 1;
                let len = if vals.len() >= 3 {
                    vba_length_arg(&vals[2])?
                } else {
                    usize::MAX
                };
                Ok(Variant::Str(char_slice(&s, start, len).into()))
            }
            "ucase" => Ok(Variant::Str(
                crate::formula::cjk::excel_upper(&vba_to_str(
                    vals.first().ok_or("UCase requires 1 argument")?,
                ))
                .into(),
            )),
            "lcase" => Ok(Variant::Str(
                crate::formula::cjk::excel_lower(&vba_to_str(
                    vals.first().ok_or("LCase requires 1 argument")?,
                ))
                .into(),
            )),
            "trim" => {
                let s = vba_to_str(vals.first().ok_or("Trim requires 1 argument")?);
                // VBA strips spaces (and the full-width space), not tabs.
                Ok(Variant::Str(
                    s.trim_matches([' ', '\u{3000}']).to_string().into(),
                ))
            }
            "ltrim" => {
                let s = vba_to_str(vals.first().ok_or("LTrim requires 1 argument")?);
                // VBA strips spaces (and the full-width space), not tabs.
                Ok(Variant::Str(
                    s.trim_start_matches([' ', '\u{3000}']).to_string().into(),
                ))
            }
            "rtrim" => {
                let s = vba_to_str(vals.first().ok_or("RTrim requires 1 argument")?);
                // VBA strips spaces (and the full-width space), not tabs.
                Ok(Variant::Str(
                    s.trim_end_matches([' ', '\u{3000}']).to_string().into(),
                ))
            }
            "abs" => {
                // Abs(Null) is Null in VBA (checked in Excel for Mac 16.108)
                if matches!(vals.first(), Some(Variant::Null)) {
                    return Ok(Variant::Null);
                }
                let v = vals.first().ok_or("Abs requires 1 argument")?;
                if let Variant::Currency(value) = v {
                    return value
                        .checked_abs()
                        .map(Variant::Currency)
                        .ok_or_else(|| "Overflow".to_string());
                }
                let f = to_f64(v)?;
                Ok(as_int_if_whole(f.abs()))
            }
            "sqr" => {
                let f = to_f64(vals.first().ok_or("Sqr requires 1 argument")?)?;
                if f < 0.0 {
                    return Err("Invalid procedure call or argument".into());
                }
                Ok(Variant::Float(f.sqrt()))
            }
            // Genuinely different questions, so no longer one shared arm:
            // IsNull asks "is this the Null value", IsEmpty asks "is this an
            // uninitialized Variant". IsNull(Empty) and IsEmpty(Null) are
            // both False in real VBA.
            "isnull" => Ok(Variant::Boolean(matches!(
                vals.first(),
                Some(Variant::Null)
            ))),
            "isempty" => Ok(Variant::Boolean(matches!(
                vals.first(),
                Some(Variant::Empty) | None
            ))),
            "ismissing" => {
                if args.len() != 1 {
                    return Err("IsMissing requires 1 argument".to_string());
                }
                let Expr::Var(name) = &args[0] else {
                    return Err("IsMissing requires a parameter variable".to_string());
                };
                Ok(Variant::Boolean(
                    self.vba
                        .missing_parameter_frames
                        .last()
                        .is_some_and(|frame| frame.contains(name)),
                ))
            }
            "isnumeric" => {
                let is_numeric = match vals.first() {
                    Some(
                        Variant::Integer(_)
                        | Variant::Float(_)
                        | Variant::Currency(_)
                        | Variant::Empty,
                    ) => true,
                    Some(Variant::Str(s)) => {
                        parse_vba_numeric(s, self.vba.formula_locale).is_some()
                    }
                    _ => false,
                };
                Ok(Variant::Boolean(is_numeric))
            }
            "chr" => {
                let n = to_f64(vals.first().ok_or("Chr requires 1 argument")?)? as u32;
                char::from_u32(n)
                    .map(|c| Variant::Str(c.to_string().into()))
                    .ok_or_else(|| format!("Chr: invalid code {}", n))
            }
            "chrw" => {
                // ChrW takes a UTF-16 code unit; negative values -32768..-1
                // map to 0x8000..0xFFFF as in VBA.
                let n = to_f64(vals.first().ok_or("ChrW requires 1 argument")?)?.round() as i64;
                let code = if (-32768..0).contains(&n) {
                    n + 65536
                } else {
                    n
                };
                if !(0..=65535).contains(&code) {
                    return Err("Invalid procedure call or argument".into());
                }
                char::from_u32(code as u32)
                    .map(|c| Variant::Str(c.to_string().into()))
                    .ok_or_else(|| "Invalid procedure call or argument".into())
            }
            "ascw" => {
                let s = vba_to_str(vals.first().ok_or("AscW requires 1 argument")?);
                let mut units = [0u16; 2];
                s.chars()
                    .next()
                    .map(|c| Variant::Integer(c.encode_utf16(&mut units)[0] as i64))
                    .ok_or_else(|| "Invalid procedure call or argument".into())
            }
            "asc" => {
                let s = vba_to_str(vals.first().ok_or("Asc requires 1 argument")?);
                s.chars()
                    .next()
                    .map(|c| Variant::Integer(c as i64))
                    .ok_or_else(|| "Asc: empty string".into())
            }
            "instr" => {
                // InStr([start,] string1, string2 [, compare])
                let compare = match vals.get(3) {
                    Some(v) => compare_mode_arg(v)?,
                    None => self.vba.option_compare,
                };
                let (start, s1, s2) = if vals.len() >= 3 {
                    (
                        vba_start_arg(&vals[0])?,
                        vba_to_str(&vals[1]),
                        vba_to_str(&vals[2]),
                    )
                } else {
                    (
                        1,
                        vba_to_str(vals.first().ok_or("InStr requires at least 2 arguments")?),
                        vba_to_str(vals.get(1).ok_or("InStr requires at least 2 arguments")?),
                    )
                };
                let h: Vec<char> = s1.chars().collect();
                let n: Vec<char> = s2.chars().collect();
                // VBA: empty needle → return start position; start > len → return 0
                if n.is_empty() {
                    return Ok(Variant::Integer(start as i64));
                }
                let begin = start.saturating_sub(1);
                if begin >= h.len() {
                    return Ok(Variant::Integer(0));
                }
                let pos = h[begin..]
                    .windows(n.len())
                    .position(|w| chars_equal(w, &n, compare))
                    .map(|p| p + start)
                    .unwrap_or(0);
                Ok(Variant::Integer(pos as i64))
            }
            "instrrev" => {
                // InStrRev(string1, string2 [, start [, compare]])
                if vals.len() < 2 {
                    return Err("InStrRev requires at least 2 arguments".into());
                }
                let h: Vec<char> = vba_to_str(&vals[0]).chars().collect();
                let n: Vec<char> = vba_to_str(&vals[1]).chars().collect();
                let start = match vals.get(2) {
                    Some(v) => {
                        let f = to_f64(v)?.round();
                        if f == -1.0 {
                            h.len()
                        } else if f < 1.0 {
                            return Err("Invalid procedure call or argument".into());
                        } else {
                            f as usize
                        }
                    }
                    None => h.len(),
                };
                let compare = match vals.get(3) {
                    Some(v) => compare_mode_arg(v)?,
                    None => self.vba.option_compare,
                };
                if n.is_empty() {
                    return Ok(Variant::Integer(if start > h.len() {
                        0
                    } else {
                        start as i64
                    }));
                }
                if start > h.len() || n.len() > start {
                    return Ok(Variant::Integer(0));
                }
                let pos = (0..=start - n.len())
                    .rev()
                    .find(|&i| chars_equal(&h[i..i + n.len()], &n, compare))
                    .map(|i| i as i64 + 1)
                    .unwrap_or(0);
                Ok(Variant::Integer(pos))
            }
            "replace" => {
                if vals.len() < 3 {
                    return Err("Replace requires at least 3 arguments".into());
                }
                // Replace(expression, find, replace [, start [, count [, compare]]]).
                // VBA returns the string from `start` on, with at most `count`
                // replacements (-1 = all).
                let s = value_text(&vals[0]);
                let old = value_text(&vals[1]);
                let new = value_text(&vals[2]);
                let start = match vals.get(3) {
                    Some(v) => vba_start_arg(v)?,
                    None => 1,
                };
                let count = match vals.get(4) {
                    Some(v) => {
                        let f = to_f64(v)?.round();
                        if f < -1.0 {
                            return Err("Invalid procedure call or argument".into());
                        }
                        f as i64
                    }
                    None => -1,
                };
                let compare = match vals.get(5) {
                    Some(v) => compare_mode_arg(v)?,
                    None => self.vba.option_compare,
                };
                // Replacing everything, matching case: the standard search does it.
                if start == 1
                    && count == -1
                    && !old.is_empty()
                    && matches!(compare, OptionCompare::Binary)
                    && self.max_string_bytes.is_none()
                {
                    return Ok(Variant::Str(s.replace(&*old, &new).into()));
                }
                let chars: Vec<char> = s.chars().collect();
                if start > chars.len() {
                    return Ok(Variant::Str(String::new().into()));
                }
                let replaced = vba_replace(
                    &chars[start - 1..],
                    &old,
                    &new,
                    count,
                    compare,
                    self.max_string_bytes,
                );
                self.check_string_len(replaced.len())?;
                Ok(Variant::Str(replaced.into()))
            }
            // Real VBA's `Now`/`Date`/`Time` all return a Date-typed value —
            // Excel's own epoch-serial number, split into a whole-day part
            // (the date) and a 0.0-1.0 fractional part (the time of day).
            // `date_to_serial`'s 25569 offset (Excel serial of 1970-01-01)
            // matches the same constant the formula engine's own NOW()
            // (`formula::eval::func_now`) already uses — kept independent
            // rather than shared to avoid a new formula<->vm cross-module
            // dependency for one constant.
            "date" => {
                let unix_days = unix_epoch_days();
                Ok(Variant::Date(unix_days as i64 + 25569))
            }
            "time" => {
                // Time-of-day only, as a fraction — `Variant::Date` is a
                // whole-day-only `i64` in this codebase (see its doc in
                // `elixcee-types`), so a sub-day value can't round-trip
                // through it; `Variant::Float` at least carries the
                // numerically correct value, same as real VBA's own
                // internal Double representation for a time-only value.
                // `TypeName(Time)` will report "Double" here, not real
                // VBA's "Date" — a known, disclosed gap (see ROADMAP.md),
                // not something silently wrong.
                Ok(Variant::Float(unix_seconds_of_day() as f64 / 86400.0))
            }
            "now" => {
                let unix_days = unix_epoch_days();
                let frac = unix_seconds_of_day() as f64 / 86400.0;
                // Same TypeName caveat as "time" above.
                Ok(Variant::Float(unix_days as f64 + 25569.0 + frac))
            }
            "rnd" => {
                if vals.len() > 1 {
                    return Err("Rnd takes at most one argument".into());
                }
                let number = match vals.first() {
                    None | Some(Variant::Empty) => None,
                    Some(v) => Some(to_f64(v)?),
                };
                Ok(Variant::Float(crate::formula::eval::vba_rnd(number)))
            }
            // MonthName(month [, abbreviate])
            "monthname" => {
                let month = vba_round_arg(vals.first().ok_or("MonthName requires 1 argument")?)?;
                if !(1..=12).contains(&month) {
                    return Err("Invalid procedure call or argument".into());
                }
                let full = [
                    "January",
                    "February",
                    "March",
                    "April",
                    "May",
                    "June",
                    "July",
                    "August",
                    "September",
                    "October",
                    "November",
                    "December",
                ][month as usize - 1];
                if self.vba.formula_locale == formula::FormulaLocale::JaJp {
                    return Ok(Variant::Str(format!("{month}月").into()));
                }
                let abbreviate = vals.get(1).is_some_and(is_truthy);
                Ok(Variant::Str(if abbreviate {
                    full[..3].to_string().into()
                } else {
                    full.to_string().into()
                }))
            }
            // WeekdayName(weekday [, abbreviate [, firstdayofweek]])
            "weekdayname" => {
                let weekday =
                    vba_round_arg(vals.first().ok_or("WeekdayName requires 1 argument")?)?;
                let first = match vals.get(2) {
                    Some(v) if !matches!(v, Variant::Empty) => vba_round_arg(v)?,
                    _ => 1,
                };
                if !(1..=7).contains(&weekday) || !(0..=7).contains(&first) {
                    return Err("Invalid procedure call or argument".into());
                }
                let first = if first == 0 { 1 } else { first };
                let names = [
                    "Sunday",
                    "Monday",
                    "Tuesday",
                    "Wednesday",
                    "Thursday",
                    "Friday",
                    "Saturday",
                ];
                let index = ((weekday - 1 + first - 1) % 7) as usize;
                let full = names[index];
                let abbreviate = vals.get(1).is_some_and(is_truthy);
                if self.vba.formula_locale == formula::FormulaLocale::JaJp {
                    let day = ["日", "月", "火", "水", "木", "金", "土"][index];
                    let suffix = if abbreviate { "" } else { "曜日" };
                    return Ok(Variant::Str(format!("{day}{suffix}").into()));
                }
                Ok(Variant::Str(if abbreviate {
                    full[..3].to_string().into()
                } else {
                    full.to_string().into()
                }))
            }
            // DatePart(interval, date [, firstdayofweek])
            "datepart" => {
                if vals.len() < 2 {
                    return Err("DatePart requires 2 arguments".into());
                }
                let interval = vba_to_str(&vals[0]).to_lowercase();
                if matches!(vals[1], Variant::Null) {
                    return Ok(Variant::Null);
                }
                let serial = vba_date_value(&vals[1])?;
                let days = serial.floor() as i64;
                let (y, m, d) = vba_ymd_from_days(days);
                let secs = ((serial - serial.floor()) * 86400.0).round() as i64;
                let first = match vals.get(2) {
                    Some(v) if !matches!(v, Variant::Empty) => vba_round_arg(v)?,
                    _ => 1,
                };
                let first = if first == 0 { 1 } else { first };
                let weekday = |days: i64| ((days + 6).rem_euclid(7) + 1 - first).rem_euclid(7) + 1;
                let jan1 = vba_days_from_ymd(y, 1, 1);
                Ok(Variant::Integer(match interval.as_str() {
                    "yyyy" => y,
                    "q" => (m - 1) / 3 + 1,
                    "m" => m,
                    "y" => days - jan1 + 1,
                    "d" => d,
                    "w" => weekday(days),
                    // the week holding Jan 1 is week 1
                    "ww" => (days - jan1 + weekday(jan1) - 1) / 7 + 1,
                    "h" => secs / 3600 % 24,
                    "n" => secs / 60 % 60,
                    "s" => secs % 60,
                    _ => return Err("Invalid procedure call or argument".into()),
                }))
            }
            "timer" => {
                if !vals.is_empty() {
                    return Err("Timer takes no arguments".into());
                }
                Ok(Variant::Float(unix_seconds_of_day() as f64))
            }
            "choose" => {
                if vals.len() < 2 {
                    return Err("Choose requires an index and at least one choice".into());
                }
                let index = to_f64(&vals[0])?.trunc();
                if index < 1.0 || index as usize >= vals.len() {
                    return Ok(Variant::Null);
                }
                Ok(vals[index as usize].clone())
            }
            "switch" => {
                if vals.is_empty() || !vals.len().is_multiple_of(2) {
                    return Err("Switch requires condition/value pairs".into());
                }
                for pair in vals.chunks(2) {
                    if is_truthy(&pair[0]) {
                        return Ok(pair[1].clone());
                    }
                }
                Ok(Variant::Null)
            }
            "iserror" => {
                if vals.len() != 1 {
                    return Err("IsError requires 1 argument".into());
                }
                Ok(Variant::Boolean(matches!(vals[0], Variant::Error(_))))
            }
            "strreverse" => {
                if vals.len() != 1 {
                    return Err("StrReverse requires 1 argument".into());
                }
                Ok(Variant::Str(vba_to_str(&vals[0]).chars().rev().collect()))
            }
            // ── Inline conditional ───────────────────────────────────────────
            "iif" => {
                if vals.len() < 3 {
                    return Err("IIf requires 3 arguments".into());
                }
                Ok(if is_truthy(&vals[0]) {
                    vals[1].clone()
                } else {
                    vals[2].clone()
                })
            }
            // ── Format ───────────────────────────────────────────────────────
            "format" => {
                if vals.is_empty() {
                    return Err("Format requires at least 1 argument".into());
                }
                let v = &vals[0];
                let fmt = if vals.len() >= 2 {
                    vba_to_str(&vals[1])
                } else {
                    String::new()
                };
                // `@` holds a character of the text, or a space, filling from
                // the right.
                let mut text = match v {
                    Variant::Str(s) if fmt == ">" => crate::formula::cjk::excel_upper(s),
                    Variant::Str(s) if fmt == "<" => crate::formula::cjk::excel_lower(s),
                    Variant::Str(s) if !fmt.is_empty() && fmt.bytes().all(|b| b == b'@') => {
                        format!("{s:>width$}", width = fmt.len())
                    }
                    _ => format_vba(v, &fmt, self.vba.formula_locale),
                };
                // Japanese VBA writes an era's first year as 元年.
                if self.vba.formula_locale == formula::FormulaLocale::JaJp && fmt.contains("ggg") {
                    for era in ["明治", "大正", "昭和", "平成", "令和"] {
                        text = text.replace(&format!("{era}1年"), &format!("{era}元年"));
                    }
                }
                Ok(Variant::Str(text.into()))
            }
            // ── Type inspection ──────────────────────────────────────────────
            "typename" => {
                let name = match vals.first().ok_or("TypeName requires 1 argument")? {
                    Variant::Integer(_) => "Long",
                    Variant::Float(_) => "Double",
                    Variant::Currency(_) => "Currency",
                    Variant::Str(_) => "String",
                    Variant::Boolean(_) => "Boolean",
                    Variant::Date(_) => "Date",
                    Variant::Error(_) => "Error",
                    Variant::Array(_) | Variant::VbaArray(_) => "Variant()",
                    Variant::Empty => "Empty",
                    Variant::Null => "Null",
                    Variant::Record(_) => "Object",
                };
                Ok(Variant::Str(name.into()))
            }
            "vartype" => {
                let n: i64 = match vals.first().ok_or("VarType requires 1 argument")? {
                    Variant::Empty => 0,
                    Variant::Null => 1,                               // vbNull
                    Variant::Integer(_) => 3,                         // vbLong
                    Variant::Currency(_) => 6,                        // vbCurrency
                    Variant::Float(_) => 5,                           // vbDouble
                    Variant::Str(_) => 8,                             // vbString
                    Variant::Boolean(_) => 11,                        // vbBoolean
                    Variant::Date(_) => 7,                            // vbDate
                    Variant::Array(_) | Variant::VbaArray(_) => 8204, // vbArray + vbVariant
                    Variant::Error(_) => 10,                          // vbError
                    Variant::Record(_) => 0,                          // vbEmpty as fallback
                };
                Ok(Variant::Integer(n))
            }
            // ── Date built-ins ───────────────────────────────────────────────
            // VBA dates count days from 1899-12-30, so they agree with Excel's
            // serials from 1900-03-01 on. A whole-day result is a Date; a
            // value with a time part stays a Double (`Variant::Date` holds
            // whole days only). Answers checked in Excel for Mac 16.108.
            "dateserial" => {
                if vals.len() < 3 {
                    return Err("DateSerial requires 3 arguments".into());
                }
                let y = vba_round_arg(&vals[0])?;
                let m = vba_round_arg(&vals[1])?;
                let d = vba_round_arg(&vals[2])?;
                // VBA maps two-digit years 0-29 to 2000-2029 and 30-99 to 1930-1999
                let y = match y {
                    0..=29 => y + 2000,
                    30..=99 => y + 1900,
                    _ => y,
                };
                if y > 9999 || m.unsigned_abs() > 120_000 {
                    return Err("Invalid procedure call or argument".into());
                }
                vba_date_variant(vba_days_from_ymd(y, m, d) as f64)
            }
            "timeserial" => {
                if vals.len() < 3 {
                    return Err("TimeSerial requires 3 arguments".into());
                }
                let secs = vba_round_arg(&vals[0])? * 3600
                    + vba_round_arg(&vals[1])? * 60
                    + vba_round_arg(&vals[2])?;
                Ok(Variant::Float(secs as f64 / 86400.0))
            }
            "year" | "month" | "day" | "weekday" | "hour" | "minute" | "second" => {
                let v = vals
                    .first()
                    .ok_or_else(|| format!("{name} requires 1 argument"))?;
                if matches!(v, Variant::Null) {
                    return Ok(Variant::Null);
                }
                let serial = vba_date_value(v)?;
                let days = serial.floor() as i64;
                let (y, m, d) = vba_ymd_from_days(days);
                let secs = ((serial - serial.floor()) * 86400.0).round() as i64;
                Ok(Variant::Integer(match name {
                    "year" => y,
                    "month" => m,
                    "day" => d,
                    "hour" => secs / 3600 % 24,
                    "minute" => secs / 60 % 60,
                    "second" => secs % 60,
                    _ => {
                        // Weekday(date [, firstdayofweek]); vbSunday = 1 is the default
                        let first = match vals.get(1) {
                            Some(v) => vba_round_arg(v)?,
                            None => 1,
                        };
                        if !(0..=7).contains(&first) {
                            return Err("Invalid procedure call or argument".into());
                        }
                        let first = if first == 0 { 1 } else { first };
                        // 1899-12-30 (day 0) was a Saturday: day 0 -> vbSaturday (7)
                        let sunday_based = (days + 6).rem_euclid(7) + 1;
                        (sunday_based - first).rem_euclid(7) + 1
                    }
                }))
            }
            "dateadd" => {
                if vals.len() < 3 {
                    return Err("DateAdd requires 3 arguments".into());
                }
                let interval = vba_to_str(&vals[0]).to_lowercase();
                let n = to_f64(&vals[1])?.trunc() as i64;
                let serial = vba_date_value(&vals[2])?;
                let days = serial.floor() as i64;
                let frac = serial - serial.floor();
                let result = match interval.as_str() {
                    "yyyy" | "q" | "m" => {
                        let months = match interval.as_str() {
                            "yyyy" => n * 12,
                            "q" => n * 3,
                            _ => n,
                        };
                        let (y, m, d) = vba_ymd_from_days(days);
                        let total = y * 12 + (m - 1) + months;
                        let (ny, nm) = (total.div_euclid(12), total.rem_euclid(12) + 1);
                        // the day is clamped to the end of the target month
                        let nd = d.min(days_in_vba_month(ny, nm));
                        vba_days_from_ymd(ny, nm, nd) as f64 + frac
                    }
                    "y" | "d" | "w" => serial + n as f64,
                    "ww" => serial + (n * 7) as f64,
                    "h" => serial + n as f64 / 24.0,
                    "n" => serial + n as f64 / 1440.0,
                    "s" => serial + n as f64 / 86400.0,
                    _ => return Err("Invalid procedure call or argument".into()),
                };
                vba_date_variant(result)
            }
            "datediff" => {
                if vals.len() < 3 {
                    return Err("DateDiff requires 3 arguments".into());
                }
                let interval = vba_to_str(&vals[0]).to_lowercase();
                let a = vba_date_value(&vals[1])?;
                let b = vba_date_value(&vals[2])?;
                let (ad, bd) = (a.floor() as i64, b.floor() as i64);
                let (ay, am, _) = vba_ymd_from_days(ad);
                let (by, bm, _) = vba_ymd_from_days(bd);
                let secs = |x: f64| (x * 86400.0).round() as i64;
                let diff = match interval.as_str() {
                    "yyyy" => by - ay,
                    "q" => (by * 4 + (bm - 1) / 3) - (ay * 4 + (am - 1) / 3),
                    "m" => (by * 12 + bm) - (ay * 12 + am),
                    "y" | "d" => bd - ad,
                    "w" => (bd - ad) / 7,
                    "ww" => {
                        // calendar weeks: Sundays crossed (vbSunday default)
                        let week = |d: i64| (d + 6).div_euclid(7);
                        week(bd) - week(ad)
                    }
                    "h" => secs(b).div_euclid(3600) - secs(a).div_euclid(3600),
                    "n" => secs(b).div_euclid(60) - secs(a).div_euclid(60),
                    "s" => secs(b) - secs(a),
                    _ => return Err("Invalid procedure call or argument".into()),
                };
                Ok(Variant::Integer(diff))
            }
            "timevalue" => {
                let v = vals.first().ok_or("TimeValue requires 1 argument")?;
                let serial = vba_date_value(v)?;
                Ok(Variant::Float(serial - serial.floor()))
            }
            "datevalue" => {
                let v = vals.first().ok_or("DateValue requires 1 argument")?;
                vba_date_variant(vba_date_value(v)?.floor())
            }
            "cdate" => {
                let v = vals.first().ok_or("CDate requires 1 argument")?;
                vba_date_variant(vba_date_value(v)?)
            }
            "isdate" => {
                let v = vals.first().ok_or("IsDate requires 1 argument")?;
                Ok(Variant::Boolean(match v {
                    Variant::Date(_) => true,
                    Variant::Str(s) => {
                        parse_vba_date_string(s).is_some() || month_name_date(s.trim())
                    }
                    _ => false,
                }))
            }
            // ── More string and number built-ins ─────────────────────────────
            "strcomp" => {
                if vals.len() < 2 {
                    return Err("StrComp requires at least 2 arguments".into());
                }
                if matches!(vals[0], Variant::Null) || matches!(vals[1], Variant::Null) {
                    return Ok(Variant::Null);
                }
                let compare = match vals.get(2) {
                    Some(v) => compare_mode_arg(v)?,
                    None => self.vba.option_compare,
                };
                let (a, b) = (vba_to_str(&vals[0]), vba_to_str(&vals[1]));
                let ord = match compare {
                    OptionCompare::Binary => a.cmp(&b),
                    OptionCompare::Text | OptionCompare::Legacy => {
                        a.to_uppercase().cmp(&b.to_uppercase())
                    }
                };
                Ok(Variant::Integer(match ord {
                    std::cmp::Ordering::Less => -1,
                    std::cmp::Ordering::Equal => 0,
                    std::cmp::Ordering::Greater => 1,
                }))
            }
            "space" => {
                let n = vba_repeat_count(vals.first().ok_or("Space requires 1 argument")?)?;
                self.check_string_len(n)?;
                Ok(Variant::Str(" ".repeat(n).into()))
            }
            "string" => {
                if vals.len() < 2 {
                    return Err("String requires 2 arguments".into());
                }
                let n = vba_repeat_count(&vals[0])?;
                let c = match &vals[1] {
                    Variant::Str(s) => s
                        .chars()
                        .next()
                        .ok_or("Invalid procedure call or argument")?,
                    v => {
                        let code = vba_round_arg(v)?.rem_euclid(256) as u32;
                        char::from_u32(code).ok_or("Invalid procedure call or argument")?
                    }
                };
                self.check_string_len(n.saturating_mul(c.len_utf8()))?;
                Ok(Variant::Str(std::iter::repeat_n(c, n).collect()))
            }
            "hex" | "oct" => {
                let v = vals
                    .first()
                    .ok_or_else(|| format!("{name} requires 1 argument"))?;
                if matches!(v, Variant::Null) {
                    return Ok(Variant::Null);
                }
                let n = vba_round_arg(v)?;
                // a negative value prints in two's complement: 16 bits when it
                // fits an Integer (Hex(-1) = "FFFF"), 32 bits otherwise
                let bits = if n < 0 {
                    if n >= i16::MIN as i64 {
                        (n as i16 as u16) as u64
                    } else {
                        (n as i32 as u32) as u64
                    }
                } else {
                    n as u64
                };
                Ok(Variant::Str(if name == "hex" {
                    format!("{bits:X}").into()
                } else {
                    format!("{bits:o}").into()
                }))
            }
            "exp" => {
                let f = to_f64(vals.first().ok_or("Exp requires 1 argument")?)?;
                let r = f.exp();
                if r.is_infinite() {
                    return Err("Overflow".into());
                }
                Ok(Variant::Float(r))
            }
            "log" => {
                let f = to_f64(vals.first().ok_or("Log requires 1 argument")?)?;
                if f <= 0.0 {
                    return Err("Invalid procedure call or argument".into());
                }
                Ok(Variant::Float(f.ln()))
            }
            "strconv" => {
                if vals.len() < 2 {
                    return Err("StrConv requires 2 arguments".into());
                }
                let mut s = vba_to_str(&vals[0]);
                let conversion = vba_round_arg(&vals[1])?;
                // Bits: 1/2/3 case, 4 vbWide, 8 vbNarrow, 16 vbKatakana,
                // 32 vbHiragana. vbUnicode/vbFromUnicode (64/128) convert to
                // and from the ANSI code page, which a Rust string can't hold.
                if !(0..64).contains(&conversion) || conversion & 12 == 12 || conversion & 48 == 48
                {
                    return Err("Invalid procedure call or argument".into());
                }
                if conversion & 4 != 0 {
                    s = crate::formula::cjk::to_fullwidth(&s);
                }
                if conversion & 16 != 0 {
                    s = crate::formula::cjk::to_katakana(&s);
                }
                if conversion & 32 != 0 {
                    s = crate::formula::cjk::to_hiragana(&s);
                }
                if conversion & 8 != 0 {
                    s = crate::formula::cjk::to_halfwidth(&s);
                }
                Ok(Variant::Str(match conversion & 3 {
                    1 => crate::formula::cjk::excel_upper(&s).into(),
                    2 => crate::formula::cjk::excel_lower(&s).into(),
                    3 => proper_case(&s).into(),
                    _ => s.into(),
                }))
            }
            "cverr" => {
                let code = vba_round_arg(vals.first().ok_or("CVErr requires 1 argument")?)?;
                let err = match code {
                    2000 => ExcelError::Null,
                    2007 => ExcelError::DivZero,
                    2015 => ExcelError::Value,
                    2023 => ExcelError::Ref,
                    2029 => ExcelError::Name,
                    2036 => ExcelError::Num,
                    2042 => ExcelError::NA,
                    _ => return Err("Invalid procedure call or argument".into()),
                };
                Ok(Variant::Error(err))
            }
            // ── Array functions ──────────────────────────────────────────────
            // `Array(a, b, c)` builds a zero-based, rank-1 VbaArray from its
            // arguments. `Array()` with no arguments is a legal empty array.
            "array" => Ok(Variant::VbaArray(Box::new(VbaArray::from_vec(
                vals.to_vec(),
            )))),
            "split" => {
                if vals.is_empty() {
                    return Err("Split requires at least 1 argument".into());
                }
                let s = vba_to_str(&vals[0]);
                let delim = if vals.len() >= 2 {
                    vba_to_str(&vals[1])
                } else {
                    " ".to_string()
                };
                // Limit (the third argument) caps the number of pieces; -1
                // means all. Split("") is an empty array (UBound -1).
                let limit = match vals.get(2) {
                    Some(v) if !matches!(v, Variant::Empty) => to_f64(v)? as i64,
                    _ => -1,
                };
                let parts: Vec<Variant> = if s.is_empty() || limit == 0 {
                    Vec::new()
                } else if delim.is_empty() {
                    vec![Variant::Str(s.into())]
                } else if limit > 0 {
                    s.splitn(limit as usize, delim.as_str())
                        .map(|p| Variant::Str(p.to_string().into()))
                        .collect()
                } else {
                    s.split(delim.as_str())
                        .map(|p| Variant::Str(p.to_string().into()))
                        .collect()
                };
                Ok(Variant::VbaArray(Box::new(VbaArray::from_vec(parts))))
            }
            "filter" => {
                if vals.len() < 2 {
                    return Err("Filter requires at least 2 arguments".into());
                }
                let items: &[Variant] = match &vals[0] {
                    Variant::Array(a) => a,
                    Variant::VbaArray(a) => &a.elements,
                    _ => return Err("Type mismatch: Filter needs an array".into()),
                };
                let include = vals.get(2).is_none_or(is_truthy);
                // Compare:=vbTextCompare (1) ignores case.
                let text = match vals.get(3) {
                    Some(v) => to_f64(v)? as i64 == 1,
                    None => false,
                };
                let fold = |s: String| if text { s.to_lowercase() } else { s };
                let needle = fold(vba_to_str(&vals[1]));
                let kept = items
                    .iter()
                    .filter(|v| fold(vba_to_str(v)).contains(&needle) == include)
                    .cloned()
                    .collect();
                Ok(Variant::VbaArray(Box::new(VbaArray::from_vec(kept))))
            }
            "join" => {
                if vals.is_empty() {
                    return Err("Join requires at least 1 argument".into());
                }
                let parts = match &vals[0] {
                    Variant::Array(a) => a.iter().map(vba_to_str).collect::<Vec<_>>(),
                    Variant::VbaArray(a) => a.elements.iter().map(vba_to_str).collect::<Vec<_>>(),
                    v => vec![vba_to_str(v)],
                };
                let delim = if vals.len() >= 2 {
                    vba_to_str(&vals[1])
                } else {
                    " ".to_string()
                };
                let total = parts
                    .iter()
                    .map(String::len)
                    .sum::<usize>()
                    .saturating_add(delim.len().saturating_mul(parts.len().saturating_sub(1)));
                self.check_string_len(total)?;
                Ok(Variant::Str(parts.join(&delim).into()))
            }
            "ubound" => {
                match vals.first().ok_or("UBound requires 1 argument")? {
                    // Not a VBA `Dim`-declared array (a Range-value read, a
                    // formula-array result, a record array, …) — always
                    // 0-based and always answers for its one and only
                    // dimension, ignoring the optional dimension argument,
                    // unchanged from before this round (this type has no
                    // per-dimension bounds to consult in the first place).
                    Variant::Array(a) => Ok(Variant::Integer(a.len() as i64 - 1)),
                    Variant::VbaArray(a) => {
                        let dim = self.array_func_dimension(args.get(1))?;
                        a.ubound(dim).map(Variant::Integer)
                    }
                    _ => Err("UBound: argument is not an array".into()),
                }
            }
            "lbound" => match vals.first().ok_or("LBound requires 1 argument")? {
                Variant::Array(_) => Ok(Variant::Integer(0)),
                Variant::VbaArray(a) => {
                    let dim = self.array_func_dimension(args.get(1))?;
                    a.lbound(dim).map(Variant::Integer)
                }
                _ => Err("LBound: argument is not an array".into()),
            },
            "isarray" => Ok(Variant::Boolean(matches!(
                vals.first(),
                Some(Variant::Array(_) | Variant::VbaArray(_))
            ))),
            // `If MsgBox("...", vbYesNo) = vbYes Then`: nobody is there to
            // click, so the dialog's default button is the answer.
            "msgbox" => {
                let message = vals.first().ok_or("MsgBox requires a prompt")?;
                let buttons = match vals.get(1) {
                    Some(Variant::Empty) | None => 0,
                    Some(value) => to_i64_rounded(value)?,
                };
                self.charge_retained(message)?;
                self.vba.msgbox_log.push(message.to_string());
                if self.error_on_msgbox {
                    self.vba.last_runtime_failure = Some(RuntimeFailureKind::MsgBoxBlocked);
                    return Err(format!("MsgBox: {}", message));
                }
                if self.print_msgbox {
                    println!("{}", message);
                }
                Ok(Variant::Integer(msgbox_default_answer(buttons)))
            }
            "doevents" => Ok(Variant::Integer(0)),
            // The file number itself is harmless; `Open ... As #n` is what
            // stays blocked.
            "freefile" => Ok(Variant::Integer(1)),
            // ── WorksheetFunction.*  ─────────────────────────────────────────
            _ => X::eval_excel_builtin(self, name, &vals)
                .unwrap_or_else(|| Err(format!("Unknown VBA function: '{}'", name))),
        }
    }
}

/// The `len` characters of `text` after the first `start`.
fn char_slice(text: &str, start: usize, len: usize) -> &str {
    let at = |text: &str, n: usize| {
        text.char_indices()
            .nth(n)
            .map_or(text.len(), |(index, _)| index)
    };
    let rest = &text[at(text, start)..];
    &rest[..at(rest, len)]
}

/// The numeric types an expression of literals and conversions can have,
/// narrowest first.
#[derive(Debug, Clone, Copy, PartialEq, PartialOrd)]
enum StaticType {
    Byte,
    Integer,
    Long,
    Single,
    Double,
}

impl StaticType {
    fn name(self) -> &'static str {
        match self {
            Self::Byte => "Byte",
            Self::Integer => "Integer",
            Self::Long => "Long",
            Self::Single => "Single",
            Self::Double => "Double",
        }
    }

    fn var_type(self) -> i64 {
        match self {
            Self::Byte => 17,
            Self::Integer => 2,
            Self::Long => 3,
            Self::Single => 4,
            Self::Double => 5,
        }
    }
}

impl<X: Backend> Engine<X> {
    /// `None` when the type depends on a value.
    fn static_numeric_type(&self, expr: &Expr) -> Option<StaticType> {
        match expr {
            Expr::Integer(n) if i16::try_from(*n).is_ok() => Some(StaticType::Integer),
            Expr::Integer(n) if i32::try_from(*n).is_ok() => Some(StaticType::Long),
            Expr::Float(_) => Some(StaticType::Double),
            Expr::Bool(_) => Some(StaticType::Integer),
            Expr::FuncCall { name, .. } if !self.vba.user_funcs.contains_key(name) => {
                match name.as_str() {
                    "cbyte" => Some(StaticType::Byte),
                    "cint" => Some(StaticType::Integer),
                    "clng" => Some(StaticType::Long),
                    "csng" => Some(StaticType::Single),
                    "cdbl" => Some(StaticType::Double),
                    _ => None,
                }
            }
            Expr::BinOp { op, lhs, rhs } => {
                // `Empty` takes the other operand's type.
                let empty = |side: &Expr| matches!(side, Expr::Var(name) if name == "empty");
                // Text in `-`, `*` or `/` is read as a Double.
                let text =
                    matches!(lhs.as_ref(), Expr::Str(_)) || matches!(rhs.as_ref(), Expr::Str(_));
                match op {
                    VbaBinOp::Add | VbaBinOp::Sub if empty(lhs) => self.static_numeric_type(rhs),
                    VbaBinOp::Add | VbaBinOp::Sub if empty(rhs) => self.static_numeric_type(lhs),
                    VbaBinOp::Sub | VbaBinOp::Mul | VbaBinOp::Div if text => {
                        Some(StaticType::Double)
                    }
                    VbaBinOp::Div => {
                        self.static_numeric_type(lhs)?;
                        self.static_numeric_type(rhs)?;
                        Some(StaticType::Double)
                    }
                    VbaBinOp::Add | VbaBinOp::Sub | VbaBinOp::Mul => {
                        let a = self.static_numeric_type(lhs)?;
                        let b = self.static_numeric_type(rhs)?;
                        Some(if a > b { a } else { b })
                    }
                    _ => None,
                }
            }
            _ => None,
        }
    }
}
