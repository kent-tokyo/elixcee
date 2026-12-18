//! Fast decimal text for `f64` cell values, identical to `Display`.

/// Formats `f64` cell values; reuse one for many values.
#[derive(Default)]
pub(crate) struct FloatText {
    #[cfg(not(target_family = "wasm"))]
    buffer: zmij::Buffer,
}

impl FloatText {
    /// The `Display` text of `value` (`{value}`) when a fast shortest-digits
    /// formatter gives the same text, else `None` (the caller formats with
    /// `Display`). That is a finite value printed without an exponent with at
    /// most 15 significant digits: with so few digits the shortest text that
    /// reads back as `value` is unique, so both formatters agree (with 16-17
    /// digits two candidates can tie and they may pick differently). Always
    /// `None` on WASM.
    #[cfg(not(target_family = "wasm"))]
    pub(crate) fn display(&mut self, value: f64) -> Option<&str> {
        if !value.is_finite() {
            return None;
        }
        let text = self.buffer.format_finite(value);
        if text.contains(['e', 'E']) {
            return None;
        }
        let significant = text
            .bytes()
            .filter(u8::is_ascii_digit)
            .skip_while(|&b| b == b'0')
            .count();
        if significant > 15 {
            return None;
        }
        // `Display` writes whole numbers without the fraction.
        Some(text.strip_suffix(".0").unwrap_or(text))
    }

    #[cfg(target_family = "wasm")]
    pub(crate) fn display(&mut self, _value: f64) -> Option<&str> {
        None
    }
}

/// The error a cell shows for a value Excel's file format can't hold: XLSX
/// has no text for NaN or infinity (`<v>inf</v>` makes Excel repair the
/// file), so writers store `#NUM!` for NaN and `#DIV/0!` for ±infinity, the
/// same mapping XlsxWriter's `nan_inf_to_errors` uses. `None` for a finite
/// value.
pub(crate) fn nonfinite_cell_error(value: f64) -> Option<crate::types::ExcelError> {
    if value.is_nan() {
        Some(crate::types::ExcelError::Num)
    } else if value.is_infinite() {
        Some(crate::types::ExcelError::DivZero)
    } else {
        None
    }
}

#[cfg(test)]
mod tests {
    use super::FloatText;

    #[test]
    fn fast_text_matches_display_wherever_it_is_used() {
        let mut seed = 0x9e37_79b9_7f4a_7c15u64;
        let mut next = move || {
            seed ^= seed << 13;
            seed ^= seed >> 7;
            seed ^= seed << 17;
            seed
        };
        let mut formatter = FloatText::default();
        let mut fast = 0;
        let fixed = [
            0.0,
            -0.0,
            1.0,
            -1.0,
            0.5,
            0.125,
            1e15,
            1e16,
            1e21,
            1e-5,
            1e-7,
            123.456,
            0.1 + 0.2,
            f64::MAX,
            f64::MIN_POSITIVE,
            5e-324,
            f64::NAN,
            f64::INFINITY,
        ];
        let random = (0..200_000u64).map(|i| match i % 4 {
            0 => f64::from_bits(next()),
            1 => (next() % 10_000_000) as f64 / 8.0,
            2 => (next() % 1_000_000) as f64 / 1000.0,
            _ => ((next() % 2000) as f64 - 1000.0) * 10f64.powi((next() % 40) as i32 - 20),
        });
        for value in fixed.into_iter().chain(random) {
            if let Some(text) = formatter.display(value) {
                fast += 1;
                assert_eq!(text, format!("{value}"), "{value:?}");
            }
        }
        assert!(fast > 100_000, "{fast}");
    }
}
