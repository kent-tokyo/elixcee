use super::*;

/// Evaluates one filter column's criteria against a real cell value (0.16.0-B).
/// `Top10` is handled by the caller (`reapply_autofilter_hide_state`), which needs the
/// FULL column's values to compute a threshold before any single row can be judged --
/// unreachable here, every other variant is evaluable from one cell alone.
/// The text of `value`, borrowed when it already is text.
#[doc(hidden)]
pub fn value_text(value: &Variant) -> std::borrow::Cow<'_, str> {
    match value {
        Variant::Str(s) => std::borrow::Cow::Borrowed(s),
        other => vba_to_str(other).into(),
    }
}

// ── UDT helpers ──────────────────────────────────────────────────────────────

/// The reason text for a method call on something that is not a modeled
/// object, matching the `Unsupported` text the parser used to produce for it.
#[doc(hidden)]
pub fn object_method_noop_reason(target: &ObjectTarget, method: &str) -> String {
    let name = match target {
        ObjectTarget::Variable(name) => name.as_str(),
        ObjectTarget::CurrentWith => "",
    };
    format!("'{name}.{method}' read without assignment has no effect")
}

/// Elements of a Variant array in the order `For Each` visits them. VBA
/// stores arrays column-major, so a multi-dimensional array is walked with
/// its first subscript varying fastest; `None` when `value` is not an array.
#[doc(hidden)]
pub fn for_each_array_values(value: &Variant) -> Option<Vec<Variant>> {
    match value {
        Variant::Array(items) => Some(items.to_vec()),
        Variant::VbaArray(array) if array.bounds.len() <= 1 => Some(array.elements.clone()),
        Variant::VbaArray(array) => {
            let lens: Vec<usize> = array.bounds.iter().map(|b| b.len() as usize).collect();
            let mut values = Vec::with_capacity(array.elements.len());
            let mut counter = vec![0usize; lens.len()];
            for _ in 0..array.elements.len() {
                let flat = counter
                    .iter()
                    .zip(&lens)
                    .fold(0, |acc, (i, len)| acc * len + i);
                values.push(array.elements[flat].clone());
                for (digit, len) in counter.iter_mut().zip(&lens) {
                    *digit += 1;
                    if *digit < *len {
                        break;
                    }
                    *digit = 0;
                }
            }
            Some(values)
        }
        _ => None,
    }
}

/// Build a `Variant::Record` with type-appropriate defaults, supporting nested UDTs.
#[doc(hidden)]
pub fn make_record_default(
    fields: &[(String, String)],
    type_defs: &HashMap<String, Vec<(String, String)>>,
    module_scope: Option<&str>,
) -> Variant {
    let map: HashMap<String, Variant> = fields
        .iter()
        .map(|(name, vba_type)| {
            let (base, bounds) = match vba_type.split_once('[') {
                Some((base, bounds)) => (base, Some(bounds.trim_end_matches(']'))),
                None => (vba_type.as_str(), None),
            };
            let default = match base {
                "integer" | "long" | "longlong" | "byte" => Variant::Integer(0),
                "currency" => Variant::Currency(0),
                "single" | "double" | "decimal" => Variant::Float(0.0),
                "boolean" => Variant::Boolean(false),
                "string" => Variant::Str(String::new().into()),
                other => {
                    let nested = module_scope
                        .and_then(|module| type_defs.get(&format!("{module}.{other}")))
                        .or_else(|| type_defs.get(other));
                    if let Some(nested) = nested {
                        make_record_default(nested, type_defs, module_scope)
                    } else {
                        Variant::Empty
                    }
                }
            };
            let default = match bounds.and_then(|bounds| fixed_array(bounds, &default)) {
                Some(array) => array,
                None => default,
            };
            (name.clone(), default)
        })
        .collect();
    Variant::Record(Box::new(map))
}

/// A Type's array field: `bounds` is `lower:upper` per dimension.
fn fixed_array(bounds: &str, element: &Variant) -> Option<Variant> {
    let bounds = bounds
        .split(',')
        .map(|dimension| {
            let (lower, upper) = dimension.split_once(':')?;
            Some(ArrayBound {
                lower: lower.parse().ok()?,
                upper: upper.parse().ok()?,
            })
        })
        .collect::<Option<Vec<_>>>()?;
    let mut array = VbaArray::new_zeroed(bounds).ok()?;
    array.elements.fill(element.clone());
    Some(Variant::VbaArray(Box::new(array)))
}

/// Recursively set a value at the path given by `fields` inside a `Variant::Record` tree.
#[doc(hidden)]
pub fn nested_set(target: &mut Variant, fields: &[String], value: Variant) {
    if fields.is_empty() {
        *target = value;
        return;
    }
    let field = &fields[0];
    let rest = &fields[1..];
    match target {
        Variant::Record(m) => {
            let inner = m.entry(field.clone()).or_insert(Variant::Empty);
            nested_set(inner, rest, value);
        }
        _ => {
            let mut inner = Variant::Empty;
            nested_set(&mut inner, rest, value);
            let mut m = HashMap::new();
            m.insert(field.clone(), inner);
            *target = Variant::Record(Box::new(m));
        }
    }
}
