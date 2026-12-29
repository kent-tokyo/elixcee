//! VBA arrays: bounds, subscripts and `ReDim Preserve`.

use super::*;

impl<X: Backend> Engine<X> {
    /// Records `ArrayIndexOutOfBounds` evidence and returns the same
    /// message string every array-access site has always returned — a pure
    /// addition (the error was already unconditionally hard, in every
    /// mode, before Milestone B6a), so existing callers/tests see byte-
    /// identical output. `vba_idx`/`lower` are the VBA-facing values (the
    /// index actually written in source, and the array's real lower bound
    /// — 0 for the UDT-array call sites, which don't track an explicit
    /// bound), so `lower`/`upper` here are elixcee's true bounds, not a
    /// fabricated always-0-based guess.
    pub(super) fn array_oob_error(
        &mut self,
        name: &str,
        vba_idx: i64,
        lower: i64,
        len: usize,
    ) -> String {
        self.vba.last_resolution_failure = Some(ResolutionFailureKind::ArrayIndexOutOfBounds {
            name: name.to_string(),
            index: vba_idx,
            lower,
            upper: lower + len as i64 - 1,
        });
        // Real VBA's runtime error 9 message, verbatim — no array
        // name/index/length embellishment, matching this codebase's own
        // established convention for other runtime errors (e.g. "Division
        // by zero" carries no extra detail either). The rich per-failure
        // detail this used to put inline is not lost: `diagnose`/
        // `diagnose-workbook` already read it from the structured
        // `last_resolution_failure` side channel set just above, not by
        // parsing this string — see docs/agent-contract.md's own note that
        // `message` is free text, not a stable/matchable field.
        "Subscript out of range".to_string()
    }

    /// Same idea as `array_oob_error`, for a real (possibly multi-dim)
    /// `VbaArray` subscript failure: records evidence for the first
    /// dimension whose index is actually out of range, and returns
    /// "Subscript out of range" either way. A wrong subscript *count*
    /// (`arr(1)` on a 2-D array) has no single out-of-range dimension to
    /// report — `ArrayIndexOutOfBounds` evidence has no shape for that
    /// failure mode — so evidence is explicitly cleared for that case
    /// rather than left at whatever an earlier, unrelated operation set;
    /// the returned message is still correct, just without extra evidence.
    pub(super) fn vba_array_oob_error_for(
        &mut self,
        name: &str,
        indices: &[i64],
        bounds: &[ArrayBound],
    ) -> String {
        if indices.len() == bounds.len() {
            for (&sub, bound) in indices.iter().zip(bounds.iter()) {
                if sub < bound.lower || sub > bound.upper {
                    return self.array_oob_error(name, sub, bound.lower, bound.len() as usize);
                }
            }
        }
        self.vba.last_resolution_failure = None;
        "Subscript out of range".to_string()
    }

    /// Evaluates every dimension of a `Dim`/`ReDim` array declarator into
    /// real per-dimension bounds. Each dimension's explicit `lo To hi`
    /// supplies its own lower bound; a bare upper-bound expression defaults
    /// to `Option Base`'s value, independently per dimension (real VBA:
    /// `Option Base 1` followed by `Dim arr(3, 2)` means both dimensions
    /// start at 1, not just the first).
    pub(super) fn eval_array_bounds(
        &mut self,
        dims: &[ArrayDim],
    ) -> Result<Vec<ArrayBound>, String> {
        dims.iter()
            .map(|dim| {
                let lower = match &dim.lower {
                    Some(e) => to_f64(&self.eval_expr(e)?)? as i64,
                    None => self.vba.option_base,
                };
                let upper = to_f64(&self.eval_expr(&dim.upper)?)? as i64;
                Ok(ArrayBound { lower, upper })
            })
            .collect()
    }

    /// Evaluates `arr(i, j, ...)`-style subscript `Expr`s into the `i64`
    /// indices `VbaArray::get`/`set`/`linear_index` take.
    pub(super) fn eval_array_indices(&mut self, indices: &[Expr]) -> Result<Vec<i64>, String> {
        indices
            .iter()
            .map(|e| Ok(to_f64(&self.eval_expr(e)?)? as i64))
            .collect()
    }

    /// Evaluates `LBound`/`UBound`'s optional second (dimension) argument —
    /// 1 if omitted, matching real VBA's own default. Negative results clamp
    /// to 0 rather than erroring here — `VbaArray::lbound`/`ubound` already
    /// reject `dimension == 0` with the same "Subscript out of range" a
    /// too-large dimension gets, so there's no second error shape to keep
    /// consistent with.
    pub(super) fn array_func_dimension(&mut self, expr: Option<&Expr>) -> Result<usize, String> {
        let n = match expr {
            Some(e) => to_f64(&self.eval_expr(e)?)? as i64,
            None => 1,
        };
        Ok(n.max(0) as usize)
    }
}

/// `redim_preserve` for one dimension, resizing the array where it is so a
/// `ReDim Preserve` in a loop does not copy every element each time.
pub(super) fn redim_preserve_in_place(
    array: &mut VbaArray,
    new_bound: ArrayBound,
    max_elements: Option<usize>,
) -> Result<(), String> {
    if array.bounds[0].lower != new_bound.lower {
        return Err("Subscript out of range".to_string());
    }
    let len = new_bound.len();
    if len > elixcee_types::MAX_ARRAY_ELEMENTS as i64 {
        return Err("Out of memory".to_string());
    }
    let len = len as usize;
    if let Some(limit) = max_elements
        && len > limit
    {
        return Err(format!(
            "BUDGET: VBA array element limit exceeded ({len}; maximum is {limit})"
        ));
    }
    array.elements.resize(len, Variant::Empty);
    array.bounds[0] = new_bound;
    Ok(())
}

/// `ReDim Preserve arr(...)` on an array of the same rank as `new_bounds`.
/// Real VBA only allows the *last* dimension's *upper* bound to change under
/// `Preserve`; every other dimension (and the last one's lower bound) keeps
/// its existing value exactly, or there's no well-defined way to keep an
/// existing element at the same subscript it had before — that case is
/// Error 9, same family as every other array-shape mismatch this module
/// reports (not independently confirmed against a live Excel, but
/// internally consistent with this codebase's own established convention
/// for array-shape errors).
pub(super) fn redim_preserve(
    old: &VbaArray,
    new_bounds: &[ArrayBound],
) -> Result<VbaArray, String> {
    if new_bounds.is_empty() {
        // No real dimension to preserve into — surfaces the same
        // "at least one dimension" error `new_zeroed` itself would.
        return VbaArray::new_zeroed(new_bounds.to_vec());
    }
    let last = new_bounds.len() - 1;
    if old.bounds[last].lower != new_bounds[last].lower {
        return Err("Subscript out of range".to_string());
    }
    if old.bounds[..last] != new_bounds[..last] {
        return Err("Subscript out of range".to_string());
    }
    let mut new_arr = VbaArray::new_zeroed(new_bounds.to_vec())?;
    // Walk every index in `old`'s own shape (an odometer: the last
    // dimension advances fastest) and copy each element to the same
    // subscript in `new_arr`, if that subscript still exists there.
    let mut idx: Vec<i64> = old.bounds.iter().map(|b| b.lower).collect();
    if old.elements.is_empty() {
        return Ok(new_arr);
    }
    loop {
        if let (Ok(old_i), Ok(new_i)) = (old.linear_index(&idx), new_arr.linear_index(&idx)) {
            new_arr.elements[new_i] = old.elements[old_i].clone();
        }
        let mut d = idx.len();
        loop {
            if d == 0 {
                return Ok(new_arr);
            }
            d -= 1;
            idx[d] += 1;
            if idx[d] <= old.bounds[d].upper {
                break;
            }
            idx[d] = old.bounds[d].lower;
        }
    }
}
