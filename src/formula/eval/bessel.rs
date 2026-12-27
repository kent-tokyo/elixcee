//! Worksheet Bessel approximations validated against Excel results.
//!
//! The J/Y rational seeds and backward J recurrence are adapted from
//! DnaCalc/DnaCalc (bf54f01ce949, MIT), via SheetJS/bessel
//! (2e2331329891dc5c16bda3461db0b9fe590ff2e9, Apache-2.0).
//! The backward I recurrence is adapted from ITK's GaussianOperator
//! (311b7060ef39e371f3cd209ec135284ff5fde735, Apache-2.0).
//! Modified for elixcee: scalar f64 arithmetic and worksheet input handling.
//! The I/K seed polynomials are from Abramowitz and Stegun, 9.8.1–9.8.8.
//! See THIRD_PARTY_NOTICES.md and LICENSE-APACHE-2.0.

use super::*;

#[derive(Clone, Copy, PartialEq, Eq)]
pub(super) enum BesselKind {
    I,
    J,
    K,
    Y,
}

impl BesselKind {
    fn name(self) -> &'static str {
        match self {
            Self::I => "BESSELI",
            Self::J => "BESSELJ",
            Self::K => "BESSELK",
            Self::Y => "BESSELY",
        }
    }
}

pub(super) fn evaluate_bessel(
    args: &[FormulaExpr],
    cells: &CellMap,
    kind: BesselKind,
) -> Result<Variant, String> {
    let [x, order] = args else {
        return Err(format!("{} requires 2 arguments", kind.name()));
    };
    let x = to_float(&evaluate(x, cells)?)?;
    let order = to_float(&evaluate(order, cells)?)?;
    if !x.is_finite()
        || !order.is_finite()
        || order < 0.0
        || order.trunc() > 100.0
        || (matches!(kind, BesselKind::K | BesselKind::Y) && x <= 0.0)
        || (kind == BesselKind::I && x.abs() > 709.7)
    {
        return Ok(Variant::Error(ExcelError::Num));
    }
    let order = order as u32;
    // The trigonometric arguments used by the large-x J/Y seeds have a
    // finite domain in Excel. Order one uses a different phase from J0/Y0.
    let phase = if order == 1 {
        PHASE_ORDER_ONE
    } else {
        PHASE_ORDER_ZERO
    };
    if matches!(kind, BesselKind::J | BesselKind::Y)
        && x.abs() - phase > f64::from((1_u32 << 27) - 1)
    {
        return Ok(Variant::Error(ExcelError::Num));
    }
    let value = calculate(kind, x, order);
    Ok(if value.is_subnormal() {
        Variant::Integer(0)
    } else if value.is_finite() {
        as_integer_if_whole(value)
    } else {
        Variant::Error(ExcelError::Num)
    })
}

const J0_NUM: &[f64] = &[
    57568490574.0,
    -13362590354.0,
    651619640.7,
    -11214424.18,
    77392.33017,
    -184.9052456,
];
const J0_DEN: &[f64] = &[
    57568490411.0,
    1029532985.0,
    9494680.718,
    59272.64853,
    267.8532712,
    1.0,
];
const J1_NUM: &[f64] = &[
    72362614232.0,
    -7895059235.0,
    242396853.1,
    -2972611.439,
    15704.48260,
    -30.16036606,
];
const J1_DEN: &[f64] = &[
    144725228442.0,
    2300535178.0,
    18583304.74,
    99447.43394,
    376.9991397,
    1.0,
];
const Y0_NUM: &[f64] = &[
    -2957821389.0,
    7062834065.0,
    -512359803.6,
    10879881.29,
    -86327.92757,
    228.4622733,
];
const Y0_DEN: &[f64] = &[
    40076544269.0,
    745249964.8,
    7189466.438,
    47447.26470,
    226.1030244,
    1.0,
];
const Y1_NUM: &[f64] = &[
    -0.4900604943e13,
    0.1275274390e13,
    -0.5153438139e11,
    0.7349264551e9,
    -0.4237922726e7,
    0.8511937935e4,
];
const Y1_DEN: &[f64] = &[
    0.2499580570e14,
    0.4244419664e12,
    0.3733650367e10,
    0.2245904002e8,
    0.1020426050e6,
    0.3549632885e3,
    1.0,
];

// Rounded 2/π as published for these approximations.
#[allow(clippy::approx_constant)] // Keep the published coefficient precision.
const W: f64 = 0.636619772;
const PHASE_ORDER_ZERO: f64 = 0.785398164;
const PHASE_ORDER_ONE: f64 = 2.356194491;

fn polynomial(x: f64, coefficients: &[f64]) -> f64 {
    let (&last, rest) = coefficients
        .split_last()
        .expect("polynomial has coefficients");
    rest.iter()
        .rev()
        .fold(last, |value, &coefficient| coefficient + x * value)
}

fn j0(x: f64) -> f64 {
    let square = x * x;
    polynomial(square, J0_NUM) / polynomial(square, J0_DEN)
}

fn j1(x: f64) -> f64 {
    let square = x * x;
    (x * polynomial(square, J1_NUM)) / polynomial(square, J1_DEN)
}

fn y0(x: f64) -> f64 {
    let square = x * x;
    let rational = polynomial(square, Y0_NUM) / polynomial(square, Y0_DEN);
    rational + j0(x) * (W * x.ln())
}

fn y1(x: f64) -> f64 {
    let square = x * x;
    let rational = (x * polynomial(square, Y1_NUM)) / polynomial(square, Y1_DEN);
    rational + W * (j1(x) * x.ln() - 1.0 / x)
}

const AMP1: &[f64] = &[
    1.0,
    0.183105e-2,
    -0.3516396496e-4,
    0.2457520174e-5,
    -0.240337019e-6,
];
const PHASE1: &[f64] = &[
    0.04687499995,
    -0.2002690873e-3,
    0.8449199096e-5,
    -0.88228987e-6,
    0.105787412e-6,
];

// Backward recurrence avoids cancellation below the requested order.
fn jn(order: u32, x: f64) -> f64 {
    if x == 0.0 {
        return 0.0;
    }
    let magnitude = x;
    let n = f64::from(order);
    let start = 2.0 * ((n + (40.0 * n).sqrt().floor()) / 2.0).floor();
    let twice_over_x = 2.0 / magnitude;
    let mut result = 0.0;
    let mut current = 1.0;
    let mut next = 0.0;
    let mut total = 0.0;
    let mut add_to_total = false;
    for index in (1..=start as u32).rev() {
        let previous = f64::from(index) * twice_over_x * current - next;
        next = current;
        current = previous;
        if current.abs() > 1E10 {
            current *= 1E-10;
            next *= 1E-10;
            result *= 1E-10;
            total *= 1E-10;
        }
        if add_to_total {
            total += current;
        }
        add_to_total = !add_to_total;
        if index == order {
            result = next;
        }
    }
    total = 2.0 * total - current;
    result / total
}

fn y1_large(x: f64) -> f64 {
    let square = x * x;
    let phase = x - PHASE_ORDER_ONE;
    let reduction = 64.0 / square;
    let amplitude = polynomial(reduction, AMP1);
    let correction = polynomial(reduction, PHASE1);
    let leading = phase.sin() * amplitude;
    let trailing = ((8.0 / x) * phase.cos()) * correction;
    let combined = leading + trailing;
    let scale = (W / x).sqrt();
    scale * combined
}

const AMP0: &[f64] = &[
    1.0,
    -0.1098628627e-2,
    0.2734510407e-4,
    -0.2073370639e-5,
    0.2093887211e-6,
];
const PHASE_Y0: &[f64] = &[
    -0.1562499995e-1,
    0.1430488765e-3,
    -0.6911147651e-5,
    0.7621095161e-6,
    -0.934945152e-7,
];

// Keep J's tables separate from Y's published amplitudes. These are fixed
// transcription hypotheses: exchange the adjacent 6/2 digits in J0's first
// correction and repeat J1's existing second correction. No new coefficient
// or argument-specific choice is fit. Paired R25 phase readings separately
// distinguish the common high-region correction grouping below. Remaining
// low-seed and forward discrepancies are counted; Excel's source is unknown.
const AMP_J0: &[f64] = &[
    1.0,
    -0.1098628267e-2,
    0.2734510407e-4,
    -0.2073370639e-5,
    0.2093887211e-6,
];
const AMP_J1: &[f64] = &[AMP1[0], AMP1[1], AMP1[2], AMP1[2], AMP1[3], AMP1[4]];
const PHASE_J0: &[f64] = &[
    -0.1562499995e-1,
    0.1430488765e-3,
    -0.6911147651e-5,
    0.7621095161e-6,
    -0.934935152e-7,
];

fn j_large(x: f64, offset: f64, amplitude: &[f64], correction: &[f64]) -> f64 {
    let square = x * x;
    let phase = x - offset;
    let reduction = 64.0 / square;
    let amplitude = polynomial(reduction, amplitude);
    let correction = polynomial(reduction, correction);
    let leading = phase.cos() * amplitude;
    let trailing = ((8.0 / x) * phase.sin()) * correction;
    let scale = (W / x).sqrt();
    scale * (leading - trailing)
}

fn j0_large(x: f64) -> f64 {
    j_large(x, PHASE_ORDER_ZERO, AMP_J0, PHASE_J0)
}

fn j1_large(x: f64) -> f64 {
    j_large(x, PHASE_ORDER_ONE, AMP_J1, PHASE1)
}

fn y0_large(x: f64) -> f64 {
    let square = x * x;
    let phase = x - PHASE_ORDER_ZERO;
    let reduction = 64.0 / square;
    let amplitude = polynomial(reduction, AMP0);
    let correction = polynomial(reduction, PHASE_Y0);
    let leading = phase.sin() * amplitude;
    let trailing = ((8.0 / x) * phase.cos()) * correction;
    let scale = (W / x).sqrt();
    scale * (leading + trailing)
}

const I0_SMALL: [f64; 7] = [
    1.0, 3.5156229, 3.0899424, 1.2067492, 0.2659732, 0.0360768, 0.0045813,
];
const I0_LARGE: [f64; 9] = [
    0.39894228,
    0.01328592,
    0.00225319,
    -0.00157565,
    0.00916281,
    -0.02057706,
    0.02635537,
    -0.01647633,
    0.00392377,
];
const I1_SMALL: [f64; 7] = [
    0.5, 0.87890594, 0.51498869, 0.15084934, 0.02658733, 0.00301532, 0.00032411,
];
const I1_LARGE: [f64; 9] = [
    0.39894228,
    -0.03988024,
    -0.00362018,
    0.00163801,
    -0.01031555,
    0.02282967,
    -0.02895312,
    0.01787654,
    -0.00420059,
];
#[allow(clippy::approx_constant)] // Keep the published coefficient precision.
const K0_SMALL: [f64; 7] = [
    -0.57721566,
    0.42278420,
    0.23069756,
    0.03488590,
    0.00262698,
    0.00010750,
    0.00000740,
];
const K0_LARGE: [f64; 7] = [
    1.25331414,
    -0.07832358,
    0.02189568,
    -0.01062446,
    0.00587872,
    -0.00251540,
    0.00053208,
];
const K1_SMALL: [f64; 7] = [
    1.0,
    0.15443144,
    -0.67278579,
    -0.18156897,
    -0.01919402,
    -0.00110404,
    -0.00004686,
];
const K1_LARGE: [f64; 7] = [
    1.25331414,
    0.23498619,
    -0.03655620,
    0.01504268,
    -0.00780353,
    0.00325614,
    -0.00068245,
];

fn i0(x: f64) -> f64 {
    if x < 3.75 {
        polynomial((x / 3.75).powi(2), &I0_SMALL)
    } else {
        x.exp() / x.sqrt() * polynomial(3.75 / x, &I0_LARGE)
    }
}
fn i1(x: f64) -> f64 {
    if x < 3.75 {
        x * polynomial((x / 3.75).powi(2), &I1_SMALL)
    } else {
        x.exp() / x.sqrt() * polynomial(3.75 / x, &I1_LARGE)
    }
}
fn k0(x: f64) -> f64 {
    if x <= 2.0 {
        -(x / 2.0).ln() * i0(x) + polynomial(x * x / 4.0, &K0_SMALL)
    } else {
        (-x).exp() / x.sqrt() * polynomial(2.0 / x, &K0_LARGE)
    }
}
fn k1(x: f64) -> f64 {
    if x <= 2.0 {
        (x / 2.0).ln() * i1(x) + polynomial(x * x / 4.0, &K1_SMALL) / x
    } else {
        (-x).exp() / x.sqrt() * polynomial(2.0 / x, &K1_LARGE)
    }
}
// Normalize the backward recurrence with I0 at the same argument.
fn i_n(order: u32, x: f64) -> f64 {
    if x == 0.0 {
        return 0.0;
    }
    let factor = 2.0 / x;
    let start = 2 * (order + (40.0 * f64::from(order)).sqrt() as u32);
    let mut next = 0.0;
    let mut current = 1.0;
    let mut result = 0.0;
    for index in (1..=start).rev() {
        let previous = next + f64::from(index) * factor * current;
        next = current;
        current = previous;
        if current.abs() > 1e10 {
            result *= 1e-10;
            current *= 1e-10;
            next *= 1e-10;
        }
        if index == order {
            result = next;
        }
    }
    result * (i0(x) / current)
}
fn forward(x: f64, order: u32, mut previous: f64, mut current: f64, modified: bool) -> f64 {
    if order == 0 {
        return previous;
    }
    let sign = if modified { 1.0 } else { -1.0 };
    for index in 1..order {
        (previous, current) = (
            current,
            2.0 * f64::from(index) / x * current + sign * previous,
        );
    }
    current
}
fn seed(x: f64, small: fn(f64) -> f64, large: fn(f64) -> f64) -> f64 {
    if x < 8.0 { small(x) } else { large(x) }
}
fn calculate(kind: BesselKind, x: f64, order: u32) -> f64 {
    let a = x.abs();
    let value = match kind {
        BesselKind::I => match order {
            0 => i0(a),
            1 => i1(a),
            _ => i_n(order, a),
        },
        BesselKind::J if order == 0 => seed(a, j0, j0_large),
        BesselKind::J if order == 1 => seed(a, j1, j1_large),
        BesselKind::J if a <= f64::from(order) => jn(order, a),
        BesselKind::J => forward(
            a,
            order,
            seed(a, j0, j0_large),
            seed(a, j1, j1_large),
            false,
        ),
        BesselKind::Y => forward(
            x,
            order,
            seed(x, y0, y0_large),
            seed(x, y1, y1_large),
            false,
        ),
        BesselKind::K => forward(x, order, k0(x), k1(x), true),
    };
    if x.is_sign_negative() && !order.is_multiple_of(2) {
        -value
    } else {
        value
    }
}
