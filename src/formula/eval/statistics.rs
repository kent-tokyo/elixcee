//! Statistical distributions and regression.

use super::*;

// ── Statistical: CORREL / COVARIANCE / NORM.DIST / NORM.INV / T.DIST ─────────

/// Collect paired numeric values from two equal-length range arguments.
pub(super) fn collect_paired(
    args: &[FormulaExpr],
    cells: &CellMap,
    fname: &str,
) -> Result<(Vec<f64>, Vec<f64>), String> {
    if args.len() != 2 {
        return Err(format!("{fname} requires 2 arguments"));
    }
    let values = |arg: &FormulaExpr| -> Result<Vec<Variant>, String> {
        Ok(flatten_values(collect_values(arg, cells)?))
    };
    let left = values(&args[0])?;
    let right = values(&args[1])?;
    if left.len() != right.len() {
        return Err(format!("{fname}: arrays must have equal length"));
    }
    // A pair is left out whole if either side is not a number.
    let (a, b): (Vec<f64>, Vec<f64>) = left
        .iter()
        .zip(&right)
        .filter_map(|(a, b)| Some((as_f64(a)?, as_f64(b)?)))
        .unzip();
    if a.is_empty() {
        return Err(format!("{fname}: {NO_PAIRS}"));
    }
    Ok((a, b))
}

pub(super) const NO_PAIRS: &str = "no numeric pairs";

pub(super) fn func_correl(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    let (a, b) = collect_paired(args, cells, "CORREL")?;
    let n = a.len() as f64;
    let ma = a.iter().sum::<f64>() / n;
    let mb = b.iter().sum::<f64>() / n;
    let cov: f64 = a
        .iter()
        .zip(b.iter())
        .map(|(x, y)| (x - ma) * (y - mb))
        .sum();
    let sa: f64 = a.iter().map(|x| (x - ma).powi(2)).sum::<f64>().sqrt();
    let sb: f64 = b.iter().map(|y| (y - mb).powi(2)).sum::<f64>().sqrt();
    if sa == 0.0 || sb == 0.0 {
        return Ok(Variant::Error(ExcelError::DivZero));
    }
    Ok(Variant::Float(cov / (sa * sb)))
}

pub(super) fn regression_slope(a: &[f64], b: &[f64]) -> Result<f64, String> {
    if a.len() < 2 || a.len() != b.len() {
        return Err("regression requires two equal arrays with at least 2 values".into());
    }
    let ma = a.iter().sum::<f64>() / a.len() as f64;
    let mb = b.iter().sum::<f64>() / b.len() as f64;
    let denominator = b.iter().map(|x| (x - mb).powi(2)).sum::<f64>();
    if denominator == 0.0 {
        return Err("regression: known_x values must vary".into());
    }
    Ok(a.iter()
        .zip(b)
        .map(|(y, x)| (x - mb) * (y - ma))
        .sum::<f64>()
        / denominator)
}

pub(super) fn func_slope(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    let (known_y, known_x) = collect_paired(args, cells, "SLOPE")?;
    if known_x.iter().all(|x| *x == known_x[0]) {
        return Ok(Variant::Error(ExcelError::DivZero));
    }
    regression_slope(&known_y, &known_x).map(Variant::Float)
}

pub(super) fn func_intercept(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    let (known_y, known_x) = collect_paired(args, cells, "INTERCEPT")?;
    if known_x.iter().all(|x| *x == known_x[0]) {
        return Ok(Variant::Error(ExcelError::DivZero));
    }
    let slope = regression_slope(&known_y, &known_x)?;
    let my = known_y.iter().sum::<f64>() / known_y.len() as f64;
    let mx = known_x.iter().sum::<f64>() / known_x.len() as f64;
    Ok(Variant::Float(my - slope * mx))
}

pub(super) fn func_rsq(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    let (known_y, known_x) = collect_paired(args, cells, "RSQ")?;
    let slope = regression_slope(&known_y, &known_x)?;
    let my = known_y.iter().sum::<f64>() / known_y.len() as f64;
    let mx = known_x.iter().sum::<f64>() / known_x.len() as f64;
    let ss_tot = known_y.iter().map(|y| (y - my).powi(2)).sum::<f64>();
    if ss_tot == 0.0 {
        return Ok(Variant::Error(ExcelError::DivZero));
    }
    let intercept = my - slope * mx;
    let ss_res = known_y
        .iter()
        .zip(&known_x)
        .map(|(y, x)| (y - (slope * x + intercept)).powi(2))
        .sum::<f64>();
    Ok(Variant::Float(1.0 - ss_res / ss_tot))
}

pub(super) fn func_forecast_linear(
    args: &[FormulaExpr],
    cells: &CellMap,
) -> Result<Variant, String> {
    if args.len() != 3 {
        return Err("FORECAST.LINEAR requires 3 arguments".into());
    }
    let x = to_float(&evaluate(&args[0], cells)?)?;
    let (known_y, known_x) = collect_paired(&args[1..], cells, "FORECAST.LINEAR")?;
    let slope = regression_slope(&known_y, &known_x)?;
    let my = known_y.iter().sum::<f64>() / known_y.len() as f64;
    let mx = known_x.iter().sum::<f64>() / known_x.len() as f64;
    Ok(Variant::Float(my + slope * (x - mx)))
}

pub(super) fn forecast_ets_series(
    values_expr: &FormulaExpr,
    timeline_expr: &FormulaExpr,
    cells: &CellMap,
    name: &str,
) -> Result<(Vec<f64>, Vec<f64>), String> {
    let values: Vec<f64> = collect_values(values_expr, cells)?
        .iter()
        .filter_map(as_f64)
        .collect();
    let timeline: Vec<f64> = collect_values(timeline_expr, cells)?
        .iter()
        .filter_map(as_f64)
        .collect();
    if values.len() != timeline.len() || values.len() < 2 {
        return Err(format!(
            "{name}: values and timeline must have equal length >= 2"
        ));
    }
    let mut pairs: Vec<(f64, f64)> = timeline.into_iter().zip(values).collect();
    if pairs
        .iter()
        .any(|(time, value)| !time.is_finite() || !value.is_finite())
    {
        return Err(format!("{name}: values and timeline must be finite"));
    }
    pairs.sort_by(|left, right| left.0.partial_cmp(&right.0).unwrap_or(Ordering::Equal));
    if pairs.windows(2).any(|window| window[0].0 == window[1].0) {
        return Err(format!("{name}: timeline cannot contain duplicates"));
    }
    let step = pairs[1].0 - pairs[0].0;
    if step <= 0.0
        || pairs.windows(2).any(|window| {
            let current = window[1].0 - window[0].0;
            (current - step).abs() > step.abs().max(1.0) * 1e-9
        })
    {
        return Err(format!(
            "{name}: timeline must have a constant positive step"
        ));
    }
    Ok((
        pairs.iter().map(|(_, value)| *value).collect(),
        pairs.iter().map(|(time, _)| *time).collect(),
    ))
}

pub(super) fn forecast_ets_seasonality(values: &[f64]) -> usize {
    if values.len() < 4 {
        return 1;
    }
    // A series with a constant nonzero slope has no seasonal cycle.
    let slope = values[1] - values[0];
    if slope != 0.0 && values.windows(2).all(|pair| pair[1] - pair[0] == slope) {
        return 0;
    }
    let mean = values.iter().sum::<f64>() / values.len() as f64;
    let variance = values
        .iter()
        .map(|value| (value - mean).powi(2))
        .sum::<f64>();
    if variance == 0.0 {
        return 1;
    }
    let max_lag = (values.len() / 2).min(24);
    let mut best = (1, f64::INFINITY);
    for lag in 2..=max_lag {
        let error = values
            .iter()
            .skip(lag)
            .zip(values.iter())
            .map(|(current, prior)| (current - prior).powi(2))
            .sum::<f64>();
        if error < best.1 {
            best = (lag, error);
        }
    }
    if best.1 <= variance * 0.2 { best.0 } else { 1 }
}

pub(super) fn forecast_ets_optional(
    args: &[FormulaExpr],
    cells: &CellMap,
) -> Result<usize, String> {
    let seasonality = if let Some(arg) = args.get(3) {
        let value = to_float(&evaluate(arg, cells)?)?;
        if !value.is_finite() || value.fract() != 0.0 || !(0.0..=8760.0).contains(&value) {
            return Err("FORECAST.ETS: seasonality must be 0 or a positive integer <= 8760".into());
        }
        value as usize
    } else {
        1
    };
    if let Some(arg) = args.get(4) {
        let value = to_float(&evaluate(arg, cells)?)?;
        if !value.is_finite() || value.fract() != 0.0 || !(0.0..=1.0).contains(&value) {
            return Err("FORECAST.ETS: data_completion must be 0 or 1".into());
        }
    }
    if let Some(arg) = args.get(5) {
        let value = to_float(&evaluate(arg, cells)?)?;
        if !value.is_finite() || value.fract() != 0.0 || !(0.0..=6.0).contains(&value) {
            return Err("FORECAST.ETS: aggregation must be an integer from 0 to 6".into());
        }
    }
    Ok(seasonality)
}

pub(super) fn func_forecast_ets(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if !(3..=6).contains(&args.len()) {
        return Err("FORECAST.ETS requires 3 to 6 arguments".into());
    }
    let target = to_float(&evaluate(&args[0], cells)?)?;
    let (values, timeline) = forecast_ets_series(&args[1], &args[2], cells, "FORECAST.ETS")?;
    let requested = forecast_ets_optional(args, cells)?;
    if requested > values.len() {
        return Ok(Variant::Error(ExcelError::Num));
    }
    let seasonality = if requested == 0 {
        0
    } else if args.len() >= 4 && requested > 1 {
        requested
    } else {
        forecast_ets_seasonality(&values)
    };
    let step = timeline[1] - timeline[0];
    let ahead = (target - timeline[2..].last().copied().unwrap_or(timeline[0])) / step;
    if !target.is_finite() || ahead <= 0.0 || (ahead - ahead.round()).abs() > 1e-8 {
        return Ok(Variant::Error(ExcelError::Num));
    }
    let horizon = ahead.round() as usize;
    let result = if seasonality == 0 {
        func_forecast_linear(
            &[
                FormulaExpr::Number(target),
                args[1].clone(),
                args[2].clone(),
            ],
            cells,
        )?
    } else if seasonality == 1 {
        Variant::Float(*values.last().unwrap_or(&0.0))
    } else {
        let index = values.len() - seasonality + (horizon - 1) % seasonality;
        Variant::Float(values[index])
    };
    Ok(result)
}

pub(super) fn func_forecast_ets_seasonality(
    args: &[FormulaExpr],
    cells: &CellMap,
) -> Result<Variant, String> {
    if !(2..=4).contains(&args.len()) {
        return Err("FORECAST.ETS.SEASONALITY requires 2 to 4 arguments".into());
    }
    let (values, _) = forecast_ets_series(&args[0], &args[1], cells, "FORECAST.ETS.SEASONALITY")?;
    if let Some(arg) = args.get(2) {
        let value = to_float(&evaluate(arg, cells)?)?;
        if !value.is_finite() || value.fract() != 0.0 || !(0.0..=1.0).contains(&value) {
            return Err("FORECAST.ETS.SEASONALITY: data_completion must be 0 or 1".into());
        }
    }
    if let Some(arg) = args.get(3) {
        let value = to_float(&evaluate(arg, cells)?)?;
        if !value.is_finite() || value.fract() != 0.0 || !(0.0..=6.0).contains(&value) {
            return Err(
                "FORECAST.ETS.SEASONALITY: aggregation must be an integer from 0 to 6".into(),
            );
        }
    }
    // A period of 1 means no season was found, which Excel reports as 0.
    let period = forecast_ets_seasonality(&values) as i64;
    Ok(Variant::Integer(if period == 1 { 0 } else { period }))
}

pub(super) fn forecast_ets_requested_seasonality(
    requested: usize,
    explicit: bool,
    values: &[f64],
    name: &str,
) -> Result<usize, String> {
    if requested > values.len() {
        return Err(format!("{name}: seasonality exceeds the values length"));
    }
    Ok(if requested == 0 {
        0
    } else if explicit && requested > 1 {
        requested
    } else {
        forecast_ets_seasonality(values)
    })
}

pub(super) fn forecast_ets_point(
    target: f64,
    values: &[f64],
    timeline: &[f64],
    seasonality: usize,
    name: &str,
) -> Result<f64, String> {
    let step = timeline[1] - timeline[0];
    let ahead = (target - *timeline.last().unwrap_or(&timeline[0])) / step;
    if !target.is_finite() || ahead <= 0.0 || (ahead - ahead.round()).abs() > 1e-8 {
        return Err(format!(
            "{name}: target must be a future integral timeline step"
        ));
    }
    let horizon = ahead.round() as usize;
    if seasonality == 0 {
        let known_y = values.to_vec();
        let known_x = timeline.to_vec();
        let slope = regression_slope(&known_y, &known_x)?;
        let my = known_y.iter().sum::<f64>() / known_y.len() as f64;
        let mx = known_x.iter().sum::<f64>() / known_x.len() as f64;
        Ok(my + slope * (target - mx))
    } else if seasonality == 1 {
        Ok(*values.last().unwrap_or(&0.0))
    } else {
        let index = values.len() - seasonality + (horizon - 1) % seasonality;
        Ok(values[index])
    }
}

pub(super) fn forecast_ets_metric_residuals(values: &[f64], seasonality: usize) -> Vec<f64> {
    if seasonality == 0 {
        let x: Vec<f64> = (0..values.len()).map(|i| i as f64).collect();
        let slope = regression_slope(values, &x).unwrap_or(0.0);
        let mean_x = (values.len() - 1) as f64 / 2.0;
        let mean_y = values.iter().sum::<f64>() / values.len() as f64;
        let intercept = mean_y - slope * mean_x;
        values
            .iter()
            .enumerate()
            .map(|(i, value)| value - (intercept + slope * i as f64))
            .collect()
    } else {
        values
            .iter()
            .enumerate()
            .skip(seasonality)
            .map(|(i, value)| value - values[i - seasonality])
            .collect()
    }
}

pub(super) fn forecast_ets_optional_at(
    args: &[FormulaExpr],
    cells: &CellMap,
    seasonality_index: usize,
    completion_index: usize,
    aggregation_index: usize,
    name: &str,
) -> Result<(usize, bool), String> {
    let requested = if let Some(arg) = args.get(seasonality_index) {
        let value = to_float(&evaluate(arg, cells)?)?;
        if !value.is_finite() || value.fract() != 0.0 || !(0.0..=8760.0).contains(&value) {
            return Err(format!(
                "{name}: seasonality must be 0 or a positive integer <= 8760"
            ));
        }
        value as usize
    } else {
        1
    };
    if let Some(arg) = args.get(completion_index) {
        let value = to_float(&evaluate(arg, cells)?)?;
        if !value.is_finite() || value.fract() != 0.0 || !(0.0..=1.0).contains(&value) {
            return Err(format!("{name}: data_completion must be 0 or 1"));
        }
    }
    if let Some(arg) = args.get(aggregation_index) {
        let value = to_float(&evaluate(arg, cells)?)?;
        if !value.is_finite() || value.fract() != 0.0 || !(0.0..=6.0).contains(&value) {
            return Err(format!(
                "{name}: aggregation must be an integer from 0 to 6"
            ));
        }
    }
    Ok((requested, args.len() > seasonality_index))
}

pub(super) fn func_forecast_ets_confint(
    args: &[FormulaExpr],
    cells: &CellMap,
) -> Result<Variant, String> {
    if !(3..=7).contains(&args.len()) {
        return Err("FORECAST.ETS.CONFINT requires 3 to 7 arguments".into());
    }
    let target = to_float(&evaluate(&args[0], cells)?)?;
    let confidence = if let Some(arg) = args.get(3) {
        to_float(&evaluate(arg, cells)?)?
    } else {
        0.95
    };
    if !(0.0..1.0).contains(&confidence) || !confidence.is_finite() {
        return Ok(Variant::Error(ExcelError::Num));
    }
    let (values, timeline) =
        forecast_ets_series(&args[1], &args[2], cells, "FORECAST.ETS.CONFINT")?;
    let (requested, explicit) =
        forecast_ets_optional_at(args, cells, 4, 5, 6, "FORECAST.ETS.CONFINT")?;
    let seasonality =
        forecast_ets_requested_seasonality(requested, explicit, &values, "FORECAST.ETS.CONFINT")?;
    let _point = forecast_ets_point(
        target,
        &values,
        &timeline,
        seasonality,
        "FORECAST.ETS.CONFINT",
    )?;
    let residuals = forecast_ets_metric_residuals(&values, seasonality);
    let rmse =
        (residuals.iter().map(|error| error * error).sum::<f64>() / residuals.len() as f64).sqrt();
    let z = norm_ppf(0.5 + confidence / 2.0);
    Ok(Variant::Float(
        z * rmse * (1.0 + 1.0 / values.len() as f64).sqrt(),
    ))
}

pub(super) fn func_forecast_ets_stat(
    args: &[FormulaExpr],
    cells: &CellMap,
) -> Result<Variant, String> {
    if !(3..=6).contains(&args.len()) {
        return Err("FORECAST.ETS.STAT requires 3 to 6 arguments".into());
    }
    let stat_type = to_float(&evaluate(&args[2], cells)?)?;
    if !stat_type.is_finite() || stat_type.fract() != 0.0 || !(1.0..=8.0).contains(&stat_type) {
        return Ok(Variant::Error(ExcelError::Num));
    }
    let (values, timeline) = forecast_ets_series(&args[0], &args[1], cells, "FORECAST.ETS.STAT")?;
    let (requested, explicit) =
        forecast_ets_optional_at(args, cells, 3, 4, 5, "FORECAST.ETS.STAT")?;
    let seasonality =
        forecast_ets_requested_seasonality(requested, explicit, &values, "FORECAST.ETS.STAT")?;
    let residuals = forecast_ets_metric_residuals(&values, seasonality);
    let mae = residuals.iter().map(|error| error.abs()).sum::<f64>() / residuals.len() as f64;
    let rmse =
        (residuals.iter().map(|error| error * error).sum::<f64>() / residuals.len() as f64).sqrt();
    let result = match stat_type as u8 {
        1 => 1.0,     // bounded model: level smoothing coefficient
        2 | 3 => 0.0, // no trend/seasonal smoothing in this implementation
        4 => {
            let scale = values
                .windows(2)
                .map(|pair| (pair[1] - pair[0]).abs())
                .sum::<f64>()
                / (values.len() - 1) as f64;
            if scale == 0.0 {
                return Ok(Variant::Error(ExcelError::DivZero));
            }
            mae / scale
        }
        5 => {
            residuals
                .iter()
                .enumerate()
                .map(|(i, error)| {
                    let actual = values[i + if seasonality == 0 { 0 } else { seasonality }];
                    let predicted = actual - error;
                    if actual.abs() + predicted.abs() == 0.0 {
                        0.0
                    } else {
                        2.0 * error.abs() / (actual.abs() + predicted.abs())
                    }
                })
                .sum::<f64>()
                / residuals.len() as f64
        }
        6 => mae,
        7 => rmse,
        8 => timeline[1] - timeline[0],
        _ => unreachable!(),
    };
    Ok(Variant::Float(result))
}

pub(super) struct RegressionInputs {
    pub(super) known_y: Vec<f64>,
    pub(super) known_x: Vec<f64>,
    pub(super) known_x_rows: usize,
    pub(super) known_x_cols: usize,
    pub(super) new_x: Vec<f64>,
    pub(super) new_x_rows: usize,
    pub(super) new_x_cols: usize,
    pub(super) constant: bool,
}

pub(super) fn regression_inputs(
    args: &[FormulaExpr],
    cells: &CellMap,
    name: &str,
) -> Result<RegressionInputs, String> {
    if !(1..=4).contains(&args.len()) {
        return Err(format!("{name} requires 1 to 4 arguments"));
    }
    let known_y = collect_values(&args[0], cells)?
        .into_iter()
        .filter_map(|v| as_f64(&v))
        .collect::<Vec<_>>();
    if known_y.is_empty() {
        return Err(format!("{name}: known_y must have non-zero length"));
    }
    // An omitted known_x is {1, 2, 3, ...}, one per known_y.
    let given = |index: usize| {
        args.get(index)
            .filter(|arg| !matches!(arg, FormulaExpr::Omitted))
    };
    let (known_x, mut known_x_rows, mut known_x_cols) = match given(1) {
        Some(arg) => {
            let known_x = collect_values(arg, cells)?
                .into_iter()
                .filter_map(|v| as_f64(&v))
                .collect::<Vec<_>>();
            let (rows, cols) = array_shape_for_expr(arg, cells, known_x.len());
            (known_x, rows, cols)
        }
        None => (
            (1..=known_y.len()).map(|x| x as f64).collect(),
            known_y.len(),
            1,
        ),
    };
    if known_x_rows == 1 && known_x_cols == known_y.len() && known_y.len() > 1 {
        known_x_rows = known_y.len();
        known_x_cols = 1;
    }
    if known_x_rows != known_y.len()
        || known_x_cols == 0
        || known_x_rows.saturating_mul(known_x_cols) != known_x.len()
    {
        return Err(format!(
            "{name}: known arrays must have compatible dimensions"
        ));
    }
    let new_x = if let Some(arg) = given(2) {
        collect_values(arg, cells)?
            .into_iter()
            .filter_map(|v| as_f64(&v))
            .collect::<Vec<_>>()
    } else {
        known_x.clone()
    };
    if new_x.is_empty() {
        return Err(format!("{name}: new_x must not be empty"));
    }
    let (mut new_x_rows, new_x_cols) = if let Some(arg) = given(2) {
        array_shape_for_expr(arg, cells, new_x.len())
    } else {
        (known_x_rows, known_x_cols)
    };
    if new_x_rows == 1 && new_x_cols == known_x_cols && known_x_cols > 1 {
        new_x_rows = 1;
    }
    if new_x_cols == 0
        || new_x_cols != known_x_cols
        || new_x_rows.saturating_mul(new_x_cols) != new_x.len()
    {
        return Err(format!(
            "{name}: new_x must have the same column count as known_x"
        ));
    }
    let constant = match given(3) {
        Some(arg) => is_truthy(&evaluate(arg, cells)?),
        None => true,
    };
    Ok(RegressionInputs {
        known_y,
        known_x,
        known_x_rows,
        known_x_cols,
        new_x,
        new_x_rows,
        new_x_cols,
        constant,
    })
}

pub(super) fn func_trend(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    let inputs = regression_inputs(args, cells, "TREND")?;
    if inputs.known_x_cols > 1 {
        let coefficients = regression_coefficients(
            &inputs.known_y,
            &inputs.known_x,
            inputs.known_x_rows,
            inputs.known_x_cols,
            inputs.constant,
            false,
            "TREND",
        )?;
        let intercept = if inputs.constant {
            coefficients[inputs.known_x_cols]
        } else {
            0.0
        };
        return Ok(Variant::Array(
            (0..inputs.new_x_rows)
                .map(|row| {
                    let value = (0..inputs.known_x_cols)
                        .map(|column| {
                            inputs.new_x[row * inputs.new_x_cols + column] * coefficients[column]
                        })
                        .sum::<f64>()
                        + intercept;
                    as_integer_if_whole(value)
                })
                .collect(),
        ));
    }
    let (slope, intercept) = if inputs.constant {
        let slope = regression_slope(&inputs.known_y, &inputs.known_x)?;
        let mean_y = inputs.known_y.iter().sum::<f64>() / inputs.known_y.len() as f64;
        let mean_x = inputs.known_x.iter().sum::<f64>() / inputs.known_x.len() as f64;
        (slope, mean_y - slope * mean_x)
    } else {
        // A line through the origin.
        let pairs = inputs.known_x.iter().zip(&inputs.known_y);
        let xy: f64 = pairs.map(|(x, y)| x * y).sum();
        let xx: f64 = inputs.known_x.iter().map(|x| x * x).sum();
        if xx == 0.0 {
            return Err("TREND: known_x values are all zero".into());
        }
        (xy / xx, 0.0)
    };
    Ok(Variant::Array(
        inputs
            .new_x
            .into_iter()
            .map(|x| as_integer_if_whole(intercept + slope * x))
            .collect(),
    ))
}

pub(super) fn func_growth(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    let inputs = regression_inputs(args, cells, "GROWTH")?;
    // Only known_y is logged; x values may be zero or negative.
    if inputs.known_y.iter().any(|value| *value <= 0.0) {
        return Err("GROWTH: known_y values must be positive".into());
    }
    if inputs.known_x_cols > 1 {
        let coefficients = regression_coefficients(
            &inputs.known_y,
            &inputs.known_x,
            inputs.known_x_rows,
            inputs.known_x_cols,
            inputs.constant,
            true,
            "GROWTH",
        )?;
        let intercept = if inputs.constant {
            coefficients[inputs.known_x_cols]
        } else {
            0.0
        };
        return Ok(Variant::Array(
            (0..inputs.new_x_rows)
                .map(|row| {
                    let log_value = (0..inputs.known_x_cols)
                        .map(|column| {
                            inputs.new_x[row * inputs.new_x_cols + column] * coefficients[column]
                        })
                        .sum::<f64>()
                        + intercept;
                    as_integer_if_whole(log_value.exp())
                })
                .collect(),
        ));
    }
    let log_y = inputs
        .known_y
        .iter()
        .map(|value| value.ln())
        .collect::<Vec<_>>();
    let slope = regression_slope(&log_y, &inputs.known_x)?;
    let intercept = if inputs.constant {
        let mean_y = log_y.iter().sum::<f64>() / log_y.len() as f64;
        let mean_x = inputs.known_x.iter().sum::<f64>() / inputs.known_x.len() as f64;
        mean_y - slope * mean_x
    } else {
        0.0
    };
    Ok(Variant::Array(
        inputs
            .new_x
            .into_iter()
            .map(|x| as_integer_if_whole((intercept + slope * x).exp()))
            .collect(),
    ))
}

pub(super) fn solve_regression_system(
    mut matrix: Vec<f64>,
    mut rhs: Vec<f64>,
    dimension: usize,
    name: &str,
) -> Result<Vec<f64>, String> {
    for pivot in 0..dimension {
        let Some(row) = (pivot..dimension).max_by(|left, right| {
            matrix[*left * dimension + pivot]
                .abs()
                .total_cmp(&matrix[*right * dimension + pivot].abs())
        }) else {
            return Err(format!("{name}: singular design matrix"));
        };
        let pivot_value = matrix[row * dimension + pivot];
        if !pivot_value.is_finite() || pivot_value.abs() < 1e-12 {
            return Err(format!("{name}: singular design matrix"));
        }
        if row != pivot {
            for column in 0..dimension {
                matrix.swap(pivot * dimension + column, row * dimension + column);
            }
            rhs.swap(pivot, row);
        }
        let diagonal = matrix[pivot * dimension + pivot];
        for column in pivot..dimension {
            matrix[pivot * dimension + column] /= diagonal;
        }
        rhs[pivot] /= diagonal;
        for row in 0..dimension {
            if row == pivot {
                continue;
            }
            let factor = matrix[row * dimension + pivot];
            if factor == 0.0 {
                continue;
            }
            for column in pivot..dimension {
                matrix[row * dimension + column] -= factor * matrix[pivot * dimension + column];
            }
            rhs[row] -= factor * rhs[pivot];
        }
    }
    if rhs.iter().all(|value| value.is_finite()) {
        Ok(rhs)
    } else {
        Err(format!("{name}: non-finite regression result"))
    }
}

#[allow(clippy::too_many_arguments)]
pub(super) fn regression_coefficients(
    known_y: &[f64],
    known_x: &[f64],
    x_rows: usize,
    x_cols: usize,
    constant: bool,
    log_mode: bool,
    name: &str,
) -> Result<Vec<f64>, String> {
    if x_rows != known_y.len() || known_x.len() != x_rows.saturating_mul(x_cols) {
        return Err(format!(
            "{name}: known arrays must have compatible dimensions"
        ));
    }
    let transformed_y = if log_mode {
        if known_y
            .iter()
            .any(|value| *value <= 0.0 || !value.is_finite())
        {
            return Err(format!(
                "{name}: known_y must contain positive finite values"
            ));
        }
        known_y.iter().map(|value| value.ln()).collect::<Vec<_>>()
    } else {
        known_y.to_vec()
    };
    let dimension = x_cols + usize::from(constant);
    check_regression_size(x_rows, dimension, name)?;
    let mut normal = vec![0.0; dimension * dimension];
    let mut rhs = vec![0.0; dimension];
    for row in 0..x_rows {
        let mut design = Vec::with_capacity(dimension);
        design.extend_from_slice(&known_x[row * x_cols..(row + 1) * x_cols]);
        if constant {
            design.push(1.0);
        }
        for left in 0..dimension {
            rhs[left] += design[left] * transformed_y[row];
            for right in 0..dimension {
                normal[left * dimension + right] += design[left] * design[right];
            }
        }
    }
    solve_regression_system(normal, rhs, dimension, name)
}

/// Bounds the normal matrix (`dimension` squared) and the work to fill it.
fn check_regression_size(rows: usize, dimension: usize, name: &str) -> Result<(), String> {
    let cells = dimension.saturating_mul(dimension);
    if dimension > 1024 || rows.saturating_mul(cells) > MAX_PAIR_WORK {
        return Err(format!("{name}: too many x variables"));
    }
    Ok(())
}

#[allow(clippy::too_many_arguments)]
pub(super) fn multivariate_regression(
    known_y: &[f64],
    known_x: &[f64],
    x_rows: usize,
    x_cols: usize,
    constant: bool,
    stats: bool,
    log_mode: bool,
    name: &str,
) -> Result<Variant, String> {
    if x_rows != known_y.len() || known_x.len() != x_rows.saturating_mul(x_cols) {
        return Err(format!(
            "{name}: known arrays must have compatible dimensions"
        ));
    }
    let transformed_y = if log_mode {
        if known_y
            .iter()
            .any(|value| *value <= 0.0 || !value.is_finite())
        {
            return Err(format!(
                "{name}: known_y must contain positive finite values"
            ));
        }
        known_y.iter().map(|value| value.ln()).collect::<Vec<_>>()
    } else {
        known_y.to_vec()
    };
    let dimension = x_cols + usize::from(constant);
    if transformed_y.len() < dimension {
        return Err(format!("{name}: insufficient observations"));
    }
    check_regression_size(x_rows, dimension, name)?;
    // With a constant the columns are centred first: columns far from zero
    // would otherwise lose the fit to rounding.
    let means = (0..x_cols)
        .map(|column| {
            if constant {
                let sum: f64 = (0..x_rows).map(|row| known_x[row * x_cols + column]).sum();
                sum / x_rows as f64
            } else {
                0.0
            }
        })
        .collect::<Vec<_>>();
    let mean_y = transformed_y.iter().sum::<f64>() / transformed_y.len() as f64;
    let offset_y = if constant { mean_y } else { 0.0 };
    let mut normal = vec![0.0; x_cols * x_cols];
    let mut rhs = vec![0.0; x_cols];
    let mut design = vec![0.0; x_cols];
    for row in 0..x_rows {
        for column in 0..x_cols {
            design[column] = known_x[row * x_cols + column] - means[column];
        }
        for left in 0..x_cols {
            rhs[left] += design[left] * (transformed_y[row] - offset_y);
            for right in 0..x_cols {
                normal[left * x_cols + right] += design[left] * design[right];
            }
        }
    }
    let mut coefficients = solve_regression_system(normal.clone(), rhs, x_cols, name)?;
    let dot = |a: &[f64], b: &[f64]| a.iter().zip(b).map(|(a, b)| a * b).sum::<f64>();
    if constant {
        let intercept = mean_y - dot(&means, &coefficients);
        coefficients.push(intercept);
    }
    let predictions = (0..x_rows)
        .map(|row| {
            let mut prediction = (0..x_cols)
                .map(|column| known_x[row * x_cols + column] * coefficients[column])
                .sum::<f64>();
            if constant {
                prediction += coefficients[x_cols];
            }
            prediction
        })
        .collect::<Vec<_>>();
    let residuals = transformed_y
        .iter()
        .zip(&predictions)
        .map(|(value, prediction)| value - prediction)
        .collect::<Vec<_>>();
    let ss_resid = residuals.iter().map(|value| value * value).sum::<f64>();
    let ss_total = if constant {
        transformed_y
            .iter()
            .map(|value| (value - mean_y).powi(2))
            .sum::<f64>()
    } else {
        transformed_y.iter().map(|value| value * value).sum::<f64>()
    };
    let ss_reg = (ss_total - ss_resid).max(0.0);
    let degrees = x_rows as i64 - dimension as i64;
    if stats && degrees <= 0 {
        return Err(format!("{name}: insufficient degrees of freedom"));
    }
    let mut output = Vec::with_capacity(if stats { dimension * 5 } else { dimension });
    for column in (0..x_cols).rev() {
        output.push(as_integer_if_whole(if log_mode {
            coefficients[column].exp()
        } else {
            coefficients[column]
        }));
    }
    if constant {
        output.push(as_integer_if_whole(if log_mode {
            coefficients[x_cols].exp()
        } else {
            coefficients[x_cols]
        }));
    }
    if !stats {
        return Ok(Variant::Array(output.into()));
    }
    let variance = ss_resid / degrees as f64;
    let standard_error = variance.sqrt();
    let mut standard_errors = vec![0.0; x_cols];
    for column in 0..x_cols {
        let mut unit = vec![0.0; x_cols];
        unit[column] = 1.0;
        let inverse_column = solve_regression_system(normal.clone(), unit, x_cols, name)?;
        standard_errors[column] = (variance * inverse_column[column]).max(0.0).sqrt();
    }
    if constant {
        let weights = solve_regression_system(normal, means.clone(), x_cols, name)?;
        let spread = 1.0 / x_rows as f64 + dot(&means, &weights);
        standard_errors.push((variance * spread).max(0.0).sqrt());
    }
    for column in (0..x_cols).rev() {
        output.push(as_integer_if_whole(standard_errors[column]));
    }
    if constant {
        output.push(as_integer_if_whole(standard_errors[x_cols]));
    }
    let r_squared = if ss_total == 0.0 {
        0.0
    } else {
        1.0 - ss_resid / ss_total
    };
    let f_stat = if ss_resid == 0.0 {
        f64::INFINITY
    } else {
        ss_reg / (x_cols as f64 * variance)
    };
    output.push(as_integer_if_whole(r_squared));
    output.push(as_integer_if_whole(standard_error));
    output.extend(std::iter::repeat_n(
        Variant::Error(ExcelError::NA),
        dimension - 2,
    ));
    output.push(as_integer_if_whole(f_stat));
    output.push(as_integer_if_whole(degrees as f64));
    output.extend(std::iter::repeat_n(
        Variant::Error(ExcelError::NA),
        dimension - 2,
    ));
    output.push(as_integer_if_whole(ss_reg));
    output.push(as_integer_if_whole(ss_resid));
    output.extend(std::iter::repeat_n(
        Variant::Error(ExcelError::NA),
        dimension - 2,
    ));
    Ok(Variant::Array(output.into()))
}

pub(super) fn func_linest(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if !(1..=4).contains(&args.len()) {
        return Err("LINEST requires 1 to 4 arguments".into());
    }
    let known_y = collect_values(&args[0], cells)?
        .into_iter()
        .filter_map(|v| as_f64(&v))
        .collect::<Vec<_>>();
    if known_y.len() < 2 {
        return Err("LINEST: known_y must contain at least 2 numeric values".into());
    }
    let known_x = if args.len() >= 2 {
        collect_values(&args[1], cells)?
            .into_iter()
            .filter_map(|v| as_f64(&v))
            .collect::<Vec<_>>()
    } else {
        (1..=known_y.len()).map(|value| value as f64).collect()
    };
    if known_x.len() != known_y.len() {
        let compatible_multivariate = args.get(1).is_some_and(|expr| {
            let (x_rows, x_cols) = array_shape_for_expr(expr, cells, known_x.len());
            x_cols > 1 && x_rows > 1 && x_rows == known_y.len()
        });
        if !compatible_multivariate {
            return Err("LINEST: known arrays must have equal length".into());
        }
    }
    let constant = if args.len() >= 3 {
        is_truthy(&evaluate(&args[2], cells)?)
    } else {
        true
    };
    let stats = if args.len() == 4 {
        is_truthy(&evaluate(&args[3], cells)?)
    } else {
        false
    };
    if args.len() >= 2 {
        let (x_rows, x_cols) = array_shape_for_expr(&args[1], cells, known_x.len());
        if x_cols > 1 && x_rows > 1 {
            return multivariate_regression(
                &known_y, &known_x, x_rows, x_cols, constant, stats, false, "LINEST",
            );
        }
    }
    let n = known_y.len() as f64;
    let mean_y = known_y.iter().sum::<f64>() / n;
    let mean_x = known_x.iter().sum::<f64>() / n;
    let (slope, intercept, x_variation) = if constant {
        let x_variation = known_x.iter().map(|x| (x - mean_x).powi(2)).sum::<f64>();
        if x_variation == 0.0 {
            return Err("LINEST: known_x values must vary".into());
        }
        let slope = known_x
            .iter()
            .zip(&known_y)
            .map(|(x, y)| (x - mean_x) * (y - mean_y))
            .sum::<f64>()
            / x_variation;
        (slope, mean_y - slope * mean_x, x_variation)
    } else {
        let x_variation = known_x.iter().map(|x| x * x).sum::<f64>();
        if x_variation == 0.0 {
            return Err("LINEST: known_x values must not all be zero".into());
        }
        let slope = known_x
            .iter()
            .zip(&known_y)
            .map(|(x, y)| x * y)
            .sum::<f64>()
            / x_variation;
        (slope, 0.0, x_variation)
    };
    if !stats {
        return Ok(Variant::Array(
            vec![as_integer_if_whole(slope), as_integer_if_whole(intercept)].into(),
        ));
    }
    let residuals = known_x
        .iter()
        .zip(&known_y)
        .map(|(x, y)| y - (slope * x + intercept))
        .collect::<Vec<_>>();
    let ss_resid = residuals.iter().map(|value| value * value).sum::<f64>();
    let degrees = known_y.len() as i64 - if constant { 2 } else { 1 };
    if degrees <= 0 {
        return Err("LINEST: insufficient degrees of freedom".into());
    }
    let standard_error = (ss_resid / degrees as f64).sqrt();
    let slope_se = standard_error / x_variation.sqrt();
    let intercept_se = if constant {
        standard_error * (1.0 / n + mean_x.powi(2) / x_variation).sqrt()
    } else {
        0.0
    };
    let ss_total = if constant {
        known_y.iter().map(|y| (y - mean_y).powi(2)).sum::<f64>()
    } else {
        known_y.iter().map(|y| y * y).sum::<f64>()
    };
    let ss_reg = (ss_total - ss_resid).max(0.0);
    let r_squared = if ss_total == 0.0 {
        0.0
    } else {
        1.0 - ss_resid / ss_total
    };
    let f_stat = if ss_resid == 0.0 {
        f64::INFINITY
    } else {
        ss_reg / (ss_resid / degrees as f64)
    };
    Ok(Variant::Array(
        [
            slope,
            intercept,
            slope_se,
            intercept_se,
            r_squared,
            standard_error,
            f_stat,
            degrees as f64,
            ss_reg,
            ss_resid,
        ]
        .into_iter()
        .enumerate()
        .map(|(position, value)| match position {
            // Without a constant there is no intercept to have an error.
            3 if !constant => Variant::Error(ExcelError::NA),
            _ => as_integer_if_whole(value),
        })
        .collect::<Vec<_>>()
        .into(),
    ))
}

pub(super) fn func_logest(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if !(1..=4).contains(&args.len()) {
        return Err("LOGEST requires 1 to 4 arguments".into());
    }
    let known_y = collect_values(&args[0], cells)?
        .into_iter()
        .filter_map(|v| as_f64(&v))
        .collect::<Vec<_>>();
    if known_y.len() < 2 || known_y.iter().any(|value| *value <= 0.0) {
        return Err("LOGEST: known_y must contain at least 2 positive values".into());
    }
    let known_x = if args.len() >= 2 {
        collect_values(&args[1], cells)?
            .into_iter()
            .filter_map(|v| as_f64(&v))
            .collect::<Vec<_>>()
    } else {
        (1..=known_y.len()).map(|value| value as f64).collect()
    };
    let compatible_multivariate = args.get(1).is_some_and(|expr| {
        let (x_rows, x_cols) = array_shape_for_expr(expr, cells, known_x.len());
        x_cols > 1 && x_rows > 1 && x_rows == known_y.len()
    });
    if (known_x.len() != known_y.len() && !compatible_multivariate)
        || known_x.iter().any(|value| !value.is_finite())
    {
        return Err("LOGEST: known arrays must have equal length".into());
    }
    let constant = if args.len() >= 3 {
        is_truthy(&evaluate(&args[2], cells)?)
    } else {
        true
    };
    let stats = if args.len() == 4 {
        is_truthy(&evaluate(&args[3], cells)?)
    } else {
        false
    };
    if args.len() >= 2 {
        let (x_rows, x_cols) = array_shape_for_expr(&args[1], cells, known_x.len());
        if x_cols > 1 && x_rows > 1 {
            return multivariate_regression(
                &known_y, &known_x, x_rows, x_cols, constant, stats, true, "LOGEST",
            );
        }
    }
    let log_y = known_y.iter().map(|value| value.ln()).collect::<Vec<_>>();
    let n = log_y.len() as f64;
    let mean_y = log_y.iter().sum::<f64>() / n;
    let mean_x = known_x.iter().sum::<f64>() / n;
    let (slope, intercept, x_variation) = if constant {
        let variation = known_x.iter().map(|x| (x - mean_x).powi(2)).sum::<f64>();
        if variation == 0.0 {
            return Err("LOGEST: known_x values must vary".into());
        }
        let slope = known_x
            .iter()
            .zip(&log_y)
            .map(|(x, y)| (x - mean_x) * (y - mean_y))
            .sum::<f64>()
            / variation;
        (slope, mean_y - slope * mean_x, variation)
    } else {
        let variation = known_x.iter().map(|x| x * x).sum::<f64>();
        if variation == 0.0 {
            return Err("LOGEST: known_x values must not all be zero".into());
        }
        let slope = known_x.iter().zip(&log_y).map(|(x, y)| x * y).sum::<f64>() / variation;
        (slope, 0.0, variation)
    };
    let mut result = vec![Variant::Float(slope.exp()), Variant::Float(intercept.exp())];
    if !stats {
        return Ok(Variant::Array(result.into()));
    }
    let residuals = known_x
        .iter()
        .zip(&log_y)
        .map(|(x, y)| y - (slope * x + intercept))
        .collect::<Vec<_>>();
    let ss_resid = residuals.iter().map(|value| value * value).sum::<f64>();
    let degrees = log_y.len() as i64 - if constant { 2 } else { 1 };
    if degrees <= 0 {
        return Err("LOGEST: insufficient degrees of freedom".into());
    }
    let standard_error = (ss_resid / degrees as f64).sqrt();
    let slope_se = standard_error / x_variation.sqrt();
    let intercept_se = if constant {
        standard_error * (1.0 / n + mean_x.powi(2) / x_variation).sqrt()
    } else {
        0.0
    };
    let ss_total = if constant {
        log_y.iter().map(|y| (y - mean_y).powi(2)).sum::<f64>()
    } else {
        log_y.iter().map(|y| y * y).sum::<f64>()
    };
    let ss_reg = (ss_total - ss_resid).max(0.0);
    let r_squared = if ss_total == 0.0 {
        0.0
    } else {
        1.0 - ss_resid / ss_total
    };
    let f_stat = if ss_resid == 0.0 {
        f64::INFINITY
    } else {
        ss_reg / (ss_resid / degrees as f64)
    };
    result.extend(
        [
            slope_se,
            intercept_se,
            r_squared,
            standard_error,
            f_stat,
            degrees as f64,
            ss_reg,
            ss_resid,
        ]
        .into_iter()
        .map(as_integer_if_whole),
    );
    Ok(Variant::Array(result.into()))
}

pub(super) fn func_steyx(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    let (known_y, known_x) = collect_paired(args, cells, "STEYX")?;
    if known_y.len() < 3 {
        return Ok(Variant::Error(ExcelError::DivZero));
    }
    let slope = regression_slope(&known_y, &known_x)?;
    let my = known_y.iter().sum::<f64>() / known_y.len() as f64;
    let mx = known_x.iter().sum::<f64>() / known_x.len() as f64;
    let intercept = my - slope * mx;
    let residuals = known_y
        .iter()
        .zip(&known_x)
        .map(|(y, x)| (y - (slope * x + intercept)).powi(2))
        .sum::<f64>();
    Ok(Variant::Float(
        (residuals / (known_y.len() - 2) as f64).sqrt(),
    ))
}

pub(super) fn func_fisher(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 1 {
        return Err("FISHER requires 1 argument".into());
    }
    let value = to_float(&evaluate(&args[0], cells)?)?;
    if !value.is_finite() || value <= -1.0 || value >= 1.0 {
        return Ok(Variant::Error(ExcelError::Num));
    }
    Ok(Variant::Float(0.5 * ((1.0 + value) / (1.0 - value)).ln()))
}

pub(super) fn func_fisherinv(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 1 {
        return Err("FISHERINV requires 1 argument".into());
    }
    let value = to_float(&evaluate(&args[0], cells)?)?;
    if !value.is_finite() {
        return Ok(Variant::Error(ExcelError::Num));
    }
    Ok(Variant::Float(value.tanh()))
}

pub(super) fn func_standardize(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 3 {
        return Err("STANDARDIZE requires 3 arguments".into());
    }
    let value = to_float(&evaluate(&args[0], cells)?)?;
    let mean = to_float(&evaluate(&args[1], cells)?)?;
    let standard_dev = to_float(&evaluate(&args[2], cells)?)?;
    if !value.is_finite() || !mean.is_finite() || !standard_dev.is_finite() || standard_dev <= 0.0 {
        return Ok(Variant::Error(ExcelError::Num));
    }
    Ok(Variant::Float((value - mean) / standard_dev))
}

pub(super) fn func_z_test(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() < 2 || args.len() > 3 {
        return Err("Z.TEST requires 2 or 3 arguments".into());
    }
    let values = collect_nums(&args[..1], cells)?;
    if values.is_empty() {
        return Ok(Variant::Error(ExcelError::DivZero));
    }
    let target = to_float(&evaluate(&args[1], cells)?)?;
    let mean = values.iter().sum::<f64>() / values.len() as f64;
    let standard_dev = if args.len() == 3 {
        to_float(&evaluate(&args[2], cells)?)?
    } else {
        if values.len() < 2 {
            return Ok(Variant::Error(ExcelError::DivZero));
        }
        let variance = values
            .iter()
            .map(|value| (value - mean).powi(2))
            .sum::<f64>()
            / (values.len() - 1) as f64;
        variance.sqrt()
    };
    if !target.is_finite() || !standard_dev.is_finite() || standard_dev <= 0.0 {
        return Ok(Variant::Error(ExcelError::Num));
    }
    let z = (mean - target) / (standard_dev / (values.len() as f64).sqrt());
    Ok(Variant::Float(norm_cdf(-z, 0.0, 1.0)))
}

pub(super) fn func_confidence_norm(
    args: &[FormulaExpr],
    cells: &CellMap,
) -> Result<Variant, String> {
    if args.len() != 3 {
        return Err("CONFIDENCE.NORM requires 3 arguments".into());
    }
    let alpha = to_float(&evaluate(&args[0], cells)?)?;
    let standard_dev = to_float(&evaluate(&args[1], cells)?)?;
    let size = to_float(&evaluate(&args[2], cells)?)?;
    if !alpha.is_finite()
        || !standard_dev.is_finite()
        || !size.is_finite()
        || !(0.0..1.0).contains(&alpha)
        || standard_dev <= 0.0
        || size < 1.0
        || size.fract() != 0.0
    {
        return Ok(Variant::Error(ExcelError::Num));
    }
    let critical = norm_ppf(1.0 - alpha / 2.0);
    Ok(Variant::Float(critical * standard_dev / size.sqrt()))
}

pub(super) fn func_confidence_t(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 3 {
        return Err("CONFIDENCE.T requires 3 arguments".into());
    }
    let alpha = to_float(&evaluate(&args[0], cells)?)?;
    let standard_dev = to_float(&evaluate(&args[1], cells)?)?;
    let size = to_float(&evaluate(&args[2], cells)?)?;
    if !alpha.is_finite()
        || !standard_dev.is_finite()
        || !size.is_finite()
        || !(0.0..1.0).contains(&alpha)
        || standard_dev <= 0.0
        || size < 1.0
        || size.fract() != 0.0
    {
        return Ok(Variant::Error(ExcelError::Num));
    }
    if size < 2.0 {
        return Ok(Variant::Error(ExcelError::DivZero));
    }
    let critical = invert_t_probability(alpha, size - 1.0, true).abs();
    Ok(Variant::Float(critical * standard_dev / size.sqrt()))
}

pub(super) fn func_covariance_s(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    let (a, b) = collect_paired(args, cells, "COVARIANCE.S")?;
    if a.len() < 2 {
        return Ok(Variant::Error(ExcelError::DivZero));
    }
    let n = a.len() as f64;
    let ma = a.iter().sum::<f64>() / n;
    let mb = b.iter().sum::<f64>() / n;
    let cov: f64 = a
        .iter()
        .zip(b.iter())
        .map(|(x, y)| (x - ma) * (y - mb))
        .sum::<f64>()
        / (n - 1.0);
    Ok(Variant::Float(cov))
}

pub(super) fn func_covariance_p(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    let (a, b) = collect_paired(args, cells, "COVARIANCE.P")?;
    let n = a.len() as f64;
    let ma = a.iter().sum::<f64>() / n;
    let mb = b.iter().sum::<f64>() / n;
    let cov: f64 = a
        .iter()
        .zip(b.iter())
        .map(|(x, y)| (x - ma) * (y - mb))
        .sum::<f64>()
        / n;
    Ok(Variant::Float(cov))
}

/// Error function, to full double precision.
pub(super) fn stat_erf(x: f64) -> f64 {
    if x.abs() < 1.5 {
        erf_series(x)
    } else if x > 0.0 {
        1.0 - erfc_fraction(x)
    } else {
        erfc_fraction(-x) - 1.0
    }
}

/// Complementary error function, keeping its precision far into the tail.
pub(super) fn stat_erfc(x: f64) -> f64 {
    if x.abs() < 1.5 {
        1.0 - erf_series(x)
    } else if x > 0.0 {
        erfc_fraction(x)
    } else {
        2.0 - erfc_fraction(-x)
    }
}

/// erf(x) = 2x e^(-x²)/√π · Σ (2x²)ⁿ / (1·3·…·(2n+1))
fn erf_series(x: f64) -> f64 {
    let mut term = 1.0;
    let mut sum = 1.0;
    for n in 1..100 {
        term *= 2.0 * x * x / (2 * n + 1) as f64;
        sum += term;
        if term < sum * 1e-17 {
            break;
        }
    }
    std::f64::consts::FRAC_2_SQRT_PI * x * (-x * x).exp() * sum
}

/// Laplace's continued fraction for erfc, x > 0.
fn erfc_fraction(x: f64) -> f64 {
    let mut tail = 0.0;
    for n in (1..=80).rev() {
        tail = n as f64 / 2.0 / (x + tail);
    }
    (-x * x).exp() / (x + tail) * std::f64::consts::FRAC_2_SQRT_PI / 2.0
}

/// Normal CDF: Φ(x) = 0.5*erfc(-x/√2)
pub(super) fn norm_cdf(x: f64, mean: f64, std: f64) -> f64 {
    0.5 * stat_erfc(-(x - mean) / (std * std::f64::consts::SQRT_2))
}

/// Normal PDF
pub(super) fn norm_pdf(x: f64, mean: f64, std: f64) -> f64 {
    let z = (x - mean) / std;
    (-0.5 * z * z).exp() / (std * (2.0 * std::f64::consts::PI).sqrt())
}

/// Inverse normal CDF: a rational first guess, then Halley's method.
pub(super) fn norm_ppf(p: f64) -> f64 {
    if p <= 0.0 || p >= 1.0 {
        return f64::NAN;
    }
    if p == 0.5 {
        return 0.0;
    }
    // Solve in the lower half, where the CDF keeps its relative precision.
    if p > 0.5 {
        return -norm_ppf(1.0 - p);
    }
    let t = (-2.0 * p.ln()).sqrt();
    let c = [2.515517_f64, 0.802853, 0.010328];
    let d = [1.432788_f64, 0.189269, 0.001308];
    let mut z = (c[0] + t * (c[1] + t * c[2])) / (1.0 + t * (d[0] + t * (d[1] + t * d[2]))) - t;
    for _ in 0..6 {
        let step = (norm_cdf(z, 0.0, 1.0) - p) / norm_pdf(z, 0.0, 1.0);
        let step = step / (1.0 + z * step / 2.0);
        if !step.is_finite() {
            break;
        }
        z -= step;
    }
    z
}

pub(super) fn func_norm_dist(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 4 {
        return Err("NORM.DIST requires 4 arguments".into());
    }
    let x = to_float(&evaluate(&args[0], cells)?)?;
    let mean = to_float(&evaluate(&args[1], cells)?)?;
    let std = to_float(&evaluate(&args[2], cells)?)?;
    let cum = is_truthy(&evaluate(&args[3], cells)?);
    if std <= 0.0 {
        return Ok(Variant::Error(ExcelError::Num));
    }
    Ok(Variant::Float(if cum {
        norm_cdf(x, mean, std)
    } else {
        norm_pdf(x, mean, std)
    }))
}

pub(super) fn func_norm_inv(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 3 {
        return Err("NORM.INV requires 3 arguments".into());
    }
    let p = to_float(&evaluate(&args[0], cells)?)?;
    let mean = to_float(&evaluate(&args[1], cells)?)?;
    let std = to_float(&evaluate(&args[2], cells)?)?;
    if std <= 0.0 || p <= 0.0 || p >= 1.0 {
        return Ok(Variant::Error(ExcelError::Num));
    }
    Ok(Variant::Float(mean + std * norm_ppf(p)))
}

pub(super) fn func_norm_s_dist(
    args: &[FormulaExpr],
    cells: &CellMap,
    legacy: bool,
) -> Result<Variant, String> {
    // NORMSDIST has no cumulative flag.
    if args.len() != if legacy { 1 } else { 2 } {
        return Err("NORM.S.DIST requires 2 arguments".into());
    }
    let x = to_float(&evaluate(&args[0], cells)?)?;
    let cumulative = legacy || is_truthy(&evaluate(&args[1], cells)?);
    Ok(Variant::Float(if cumulative {
        norm_cdf(x, 0.0, 1.0)
    } else {
        norm_pdf(x, 0.0, 1.0)
    }))
}

pub(super) fn func_phi(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 1 {
        return Err("PHI requires 1 argument".into());
    }
    let x = to_float(&evaluate(&args[0], cells)?)?;
    Ok(Variant::Float(norm_pdf(x, 0.0, 1.0)))
}

pub(super) fn func_gauss(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 1 {
        return Err("GAUSS requires 1 argument".into());
    }
    let x = to_float(&evaluate(&args[0], cells)?)?;
    Ok(Variant::Float(0.5 * stat_erf(x / std::f64::consts::SQRT_2)))
}

pub(super) fn func_norm_s_inv(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 1 {
        return Err("NORM.S.INV requires 1 argument".into());
    }
    let p = to_float(&evaluate(&args[0], cells)?)?;
    if p <= 0.0 || p >= 1.0 {
        return Ok(Variant::Error(ExcelError::Num));
    }
    Ok(Variant::Float(norm_ppf(p)))
}

/// Most terms a cumulative distribution adds up.
const MAX_SUM_TERMS: f64 = 100_000.0;

pub(super) fn binom_coeff(n: i64, k: i64) -> f64 {
    if k < 0 || k > n {
        return 0.0;
    }
    let k = k.min(n - k);
    // With `k <= n - k` the product overflows within about a thousand steps,
    // so huge arguments stop there instead of looping `k` times.
    let mut value = 1.0f64;
    for i in 1..=k {
        value = value * (n - k + i) as f64 / i as f64;
        if !value.is_finite() {
            break;
        }
    }
    value
}

pub(super) fn func_binom_dist(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 4 {
        return Err("BINOM.DIST requires 4 arguments".into());
    }
    let x = to_float(&evaluate(&args[0], cells)?)?;
    let n = to_float(&evaluate(&args[1], cells)?)?;
    let p = to_float(&evaluate(&args[2], cells)?)?;
    let cumulative = is_truthy(&evaluate(&args[3], cells)?);
    if !x.is_finite()
        || !n.is_finite()
        || x.fract() != 0.0
        || n.fract() != 0.0
        || x < 0.0
        || n < 0.0
        || x > n
        || !(0.0..=1.0).contains(&p)
    {
        return Ok(Variant::Error(ExcelError::Num));
    }
    if cumulative && x > MAX_SUM_TERMS {
        return Ok(Variant::Error(ExcelError::Num));
    }
    let x = x as i64;
    let n = n as i64;
    let probability = |successes: i64| {
        binom_coeff(n, successes)
            * p.powi(successes as i32)
            * (1.0 - p).powi((n - successes) as i32)
    };
    let result = if cumulative {
        (0..=x).map(probability).sum()
    } else {
        probability(x)
    };
    Ok(Variant::Float(result))
}

pub(super) fn func_binom_dist_range(
    args: &[FormulaExpr],
    cells: &CellMap,
) -> Result<Variant, String> {
    if args.len() < 3 || args.len() > 4 {
        return Err("BINOM.DIST.RANGE requires 3 or 4 arguments".into());
    }
    let trials = to_float(&evaluate(&args[0], cells)?)?;
    let probability = to_float(&evaluate(&args[1], cells)?)?;
    let lower = to_float(&evaluate(&args[2], cells)?)?;
    let upper = if args.len() == 4 {
        to_float(&evaluate(&args[3], cells)?)?
    } else {
        lower
    };
    if !trials.is_finite()
        || !probability.is_finite()
        || !lower.is_finite()
        || !upper.is_finite()
        || trials.fract() != 0.0
        || lower.fract() != 0.0
        || upper.fract() != 0.0
        || trials < 0.0
        || lower < 0.0
        || upper < lower
        || upper > trials
        || !(0.0..=1.0).contains(&probability)
    {
        return Ok(Variant::Error(ExcelError::Num));
    }
    let trials = trials as i64;
    let lower = lower as i64;
    let upper = upper as i64;
    let result = (lower..=upper)
        .map(|successes| {
            binom_coeff(trials, successes)
                * probability.powi(successes as i32)
                * (1.0 - probability).powi((trials - successes) as i32)
        })
        .sum::<f64>();
    Ok(Variant::Float(result))
}

pub(super) fn func_binom_inv(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 3 {
        return Err("BINOM.INV requires 3 arguments".into());
    }
    let trials = to_float(&evaluate(&args[0], cells)?)?;
    let probability = to_float(&evaluate(&args[1], cells)?)?;
    let alpha = to_float(&evaluate(&args[2], cells)?)?;
    if !trials.is_finite()
        || trials.fract() != 0.0
        || trials < 0.0
        || !(0.0..=1.0).contains(&probability)
        || !alpha.is_finite()
        || !(0.0..=1.0).contains(&alpha)
    {
        return Ok(Variant::Error(ExcelError::Num));
    }
    let trials = trials as i64;
    let mass = |successes: i64| {
        binom_coeff(trials, successes)
            * probability.powi(successes as i32)
            * (1.0 - probability).powi((trials - successes) as i32)
    };
    let mut cumulative = 0.0;
    for successes in 0..=trials {
        cumulative += mass(successes);
        if cumulative + 1e-15 >= alpha {
            return Ok(Variant::Integer(successes));
        }
    }
    Ok(Variant::Integer(trials))
}

pub(super) fn func_negbinom_dist(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 4 && args.len() != 3 {
        return Err("NEGBINOM.DIST requires 3 or 4 arguments".into());
    }
    let failures = to_float(&evaluate(&args[0], cells)?)?;
    let successes = to_float(&evaluate(&args[1], cells)?)?;
    let probability = to_float(&evaluate(&args[2], cells)?)?;
    let cumulative = args.len() == 4 && is_truthy(&evaluate(&args[3], cells)?);
    if !failures.is_finite()
        || !successes.is_finite()
        || !probability.is_finite()
        || failures.fract() != 0.0
        || successes.fract() != 0.0
        || failures < 0.0
        || successes < 1.0
        || !(0.0..=1.0).contains(&probability)
    {
        return Ok(Variant::Error(ExcelError::Num));
    }
    if cumulative && failures > MAX_SUM_TERMS {
        return Ok(Variant::Error(ExcelError::Num));
    }
    let failures = failures as i64;
    let successes = successes as i64;
    let pmf = |count: i64| {
        binom_coeff(count + successes - 1, count)
            * probability.powi(successes as i32)
            * (1.0 - probability).powi(count as i32)
    };
    let result = if cumulative {
        (0..=failures).map(pmf).sum()
    } else {
        pmf(failures)
    };
    Ok(Variant::Float(result))
}

pub(super) fn func_hypgeom_dist(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 5 && args.len() != 4 {
        return Err("HYPGEOM.DIST requires 4 or 5 arguments".into());
    }
    let sample_success = to_float(&evaluate(&args[0], cells)?)?;
    let sample_size = to_float(&evaluate(&args[1], cells)?)?;
    let population_success = to_float(&evaluate(&args[2], cells)?)?;
    let population_size = to_float(&evaluate(&args[3], cells)?)?;
    let cumulative = args.len() == 5 && is_truthy(&evaluate(&args[4], cells)?);
    let inputs = [
        sample_success,
        sample_size,
        population_success,
        population_size,
    ];
    if inputs
        .iter()
        .any(|value| !value.is_finite() || value.fract() != 0.0 || *value < 0.0)
        || sample_size > population_size
        || population_success > population_size
    {
        return Ok(Variant::Error(ExcelError::Num));
    }
    let sample_success = sample_success as i64;
    let sample_size = sample_size as i64;
    let population_success = population_success as i64;
    let population_size = population_size as i64;
    let lower = 0.max(sample_size - (population_size - population_success));
    let upper = sample_size.min(population_success);
    if cumulative && (sample_success - lower) as f64 > MAX_SUM_TERMS {
        return Ok(Variant::Error(ExcelError::Num));
    }
    if sample_success > sample_size || sample_success > population_success {
        return if cumulative {
            Ok(Variant::Float(1.0))
        } else {
            Ok(Variant::Error(ExcelError::Num))
        };
    }
    if sample_success < lower {
        return Ok(Variant::Error(ExcelError::Num));
    }
    let sample_success = sample_success.min(upper);
    // In log space when the coefficients themselves overflow.
    let ln_choose = |n: i64, k: i64| {
        lgamma(n as f64 + 1.0) - lgamma(k as f64 + 1.0) - lgamma((n - k) as f64 + 1.0)
    };
    let probability = |successes: i64| {
        let total = binom_coeff(population_size, sample_size);
        if total.is_finite() {
            binom_coeff(population_success, successes)
                * binom_coeff(
                    population_size - population_success,
                    sample_size - successes,
                )
                / total
        } else {
            (ln_choose(population_success, successes)
                + ln_choose(
                    population_size - population_success,
                    sample_size - successes,
                )
                - ln_choose(population_size, sample_size))
            .exp()
        }
    };
    let result = if cumulative {
        (lower..=sample_success).map(probability).sum()
    } else {
        probability(sample_success)
    };
    Ok(Variant::Float(result))
}

pub(super) fn func_poisson_dist(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 3 {
        return Err("POISSON.DIST requires 3 arguments".into());
    }
    let x = to_float(&evaluate(&args[0], cells)?)?;
    let mean = to_float(&evaluate(&args[1], cells)?)?;
    let cumulative = is_truthy(&evaluate(&args[2], cells)?);
    let x = x.trunc();
    if !x.is_finite() || x < 0.0 || !mean.is_finite() || mean < 0.0 {
        return Ok(Variant::Error(ExcelError::Num));
    }
    if cumulative && x > MAX_SUM_TERMS {
        return Ok(Variant::Error(ExcelError::Num));
    }
    let x = x as i64;
    // In log space: mean^k and k! overflow long before k reaches the
    // thousands, which made large inputs NaN (and the old running product
    // made the cumulative sum quadratic).
    let probability = |k: i64| {
        if mean == 0.0 {
            return if k == 0 { 1.0 } else { 0.0 };
        }
        (k as f64 * mean.ln() - mean - lgamma(k as f64 + 1.0)).exp()
    };
    let result = if cumulative {
        (0..=x).map(probability).sum()
    } else {
        probability(x)
    };
    Ok(Variant::Float(result))
}

pub(super) fn func_gamma(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 1 {
        return Err("GAMMA requires 1 argument".into());
    }
    let x = to_float(&evaluate(&args[0], cells)?)?;
    let value = lgamma(x).exp();
    if !value.is_finite() {
        return Ok(Variant::Error(ExcelError::Num));
    }
    Ok(Variant::Float(value))
}

pub(super) fn func_gammaln(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 1 {
        return Err("GAMMALN requires 1 argument".into());
    }
    let x = to_float(&evaluate(&args[0], cells)?)?;
    if x <= 0.0 || !x.is_finite() {
        return Ok(Variant::Error(ExcelError::Num));
    }
    // Gamma is exactly 1 at 1 and 2.
    if x == 1.0 || x == 2.0 {
        return Ok(Variant::Integer(0));
    }
    Ok(Variant::Float(lgamma(x)))
}

/// Regularized lower incomplete gamma P(a, x).
pub(super) fn reg_inc_gamma(a: f64, x: f64) -> f64 {
    if x <= 0.0 || a <= 0.0 {
        return 0.0;
    }
    if x < a + 1.0 {
        gamma_series(a, x)
    } else {
        1.0 - gamma_fraction(a, x)
    }
}

/// Regularized upper incomplete gamma Q(a, x) = 1 - P(a, x), keeping its
/// precision when it is small.
pub(super) fn reg_inc_gamma_q(a: f64, x: f64) -> f64 {
    if x <= 0.0 || a <= 0.0 {
        return 1.0;
    }
    if x < a + 1.0 {
        1.0 - gamma_series(a, x)
    } else {
        gamma_fraction(a, x)
    }
}

fn gamma_series(a: f64, x: f64) -> f64 {
    let mut sum = 1.0 / a;
    let mut term = sum;
    for n in 1..=500 {
        term *= x / (a + n as f64);
        sum += term;
        if term.abs() < sum.abs() * 1e-17 {
            break;
        }
    }
    sum * (-x + a * x.ln() - lgamma(a)).exp()
}

fn gamma_fraction(a: f64, x: f64) -> f64 {
    let mut b = x + 1.0 - a;
    let mut c = 1e300;
    let mut d = 1.0 / b;
    let mut h = d;
    for i in 1..=500 {
        let fi = i as f64;
        let an = -fi * (fi - a);
        b += 2.0;
        d = an * d + b;
        if d.abs() < 1e-300 {
            d = 1e-300;
        }
        c = b + an / c;
        if c.abs() < 1e-300 {
            c = 1e-300;
        }
        d = 1.0 / d;
        let delta = d * c;
        h *= delta;
        if (delta - 1.0).abs() < 4e-16 {
            break;
        }
    }
    (-x + a * x.ln() - lgamma(a)).exp() * h
}

pub(super) fn func_beta_dist(
    args: &[FormulaExpr],
    cells: &CellMap,
    legacy: bool,
) -> Result<Variant, String> {
    // BETADIST has no cumulative flag.
    let bounds = if legacy { 3 } else { 4 };
    if args.len() < bounds || args.len() > bounds + 2 {
        return Err("BETA.DIST requires 4 to 6 arguments".into());
    }
    let x = to_float(&evaluate(&args[0], cells)?)?;
    let alpha = to_float(&evaluate(&args[1], cells)?)?;
    let beta = to_float(&evaluate(&args[2], cells)?)?;
    let cumulative = legacy || is_truthy(&evaluate(&args[3], cells)?);
    let lower = if args.len() > bounds {
        to_float(&evaluate(&args[bounds], cells)?)?
    } else {
        0.0
    };
    let upper = if args.len() == bounds + 2 {
        to_float(&evaluate(&args[bounds + 1], cells)?)?
    } else {
        1.0
    };
    if alpha <= 0.0 || beta <= 0.0 || lower >= upper || x < lower || x > upper {
        return Ok(Variant::Error(ExcelError::Num));
    }
    let z = (x - lower) / (upper - lower);
    let result = if cumulative {
        reg_inc_beta(z, alpha, beta)
    } else {
        ((alpha - 1.0) * z.ln() + (beta - 1.0) * (1.0 - z).ln() - lgamma(alpha) - lgamma(beta)
            + lgamma(alpha + beta))
        .exp()
            / (upper - lower)
    };
    Ok(Variant::Float(result))
}

pub(super) fn func_beta_inv(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() < 3 || args.len() > 5 {
        return Err("BETA.INV requires 3 to 5 arguments".into());
    }
    let probability = to_float(&evaluate(&args[0], cells)?)?;
    let alpha = to_float(&evaluate(&args[1], cells)?)?;
    let beta = to_float(&evaluate(&args[2], cells)?)?;
    let lower = if args.len() >= 4 {
        to_float(&evaluate(&args[3], cells)?)?
    } else {
        0.0
    };
    let upper = if args.len() == 5 {
        to_float(&evaluate(&args[4], cells)?)?
    } else {
        1.0
    };
    if !(0.0..=1.0).contains(&probability) || alpha <= 0.0 || beta <= 0.0 || lower >= upper {
        return Ok(Variant::Error(ExcelError::Num));
    }
    let mut lo = 0.0;
    let mut hi = 1.0;
    for _ in 0..80 {
        let mid = (lo + hi) / 2.0;
        if reg_inc_beta(mid, alpha, beta) < probability {
            lo = mid;
        } else {
            hi = mid;
        }
    }
    Ok(Variant::Float(lower + (upper - lower) * (lo + hi) / 2.0))
}

pub(super) fn func_chisq_dist(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 3 {
        return Err("CHISQ.DIST requires 3 arguments".into());
    }
    let x = to_float(&evaluate(&args[0], cells)?)?;
    let df = to_float(&evaluate(&args[1], cells)?)?.trunc();
    let cumulative = is_truthy(&evaluate(&args[2], cells)?);
    if x < 0.0 || df < 1.0 || !x.is_finite() || !df.is_finite() {
        return Ok(Variant::Error(ExcelError::Num));
    }
    let a = df / 2.0;
    let result = if cumulative {
        reg_inc_gamma(a, x / 2.0)
    } else if x == 0.0 && a == 1.0 {
        0.5
    } else {
        ((a - 1.0) * x.ln() - x / 2.0 - a * 2.0_f64.ln() - lgamma(a)).exp()
    };
    Ok(Variant::Float(result))
}

pub(super) fn func_f_dist(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 4 {
        return Err("F.DIST requires 4 arguments".into());
    }
    let x = to_float(&evaluate(&args[0], cells)?)?;
    let df1 = to_float(&evaluate(&args[1], cells)?)?;
    let df2 = to_float(&evaluate(&args[2], cells)?)?;
    let cumulative = is_truthy(&evaluate(&args[3], cells)?);
    if x < 0.0 || !x.is_finite() || df1 < 1.0 || df2 < 1.0 || !df1.is_finite() || !df2.is_finite() {
        return Ok(Variant::Error(ExcelError::Num));
    }
    let (df1, df2) = (df1.trunc(), df2.trunc());
    let result = if cumulative {
        let z = 1.0 / (1.0 + (df2 / df1) / x);
        reg_inc_beta(z, df1 / 2.0, df2 / 2.0)
    } else if x == 0.0 {
        if df1 < 2.0 {
            return Ok(Variant::Error(ExcelError::Num));
        }
        if df1 == 2.0 { 1.0 } else { 0.0 }
    } else {
        let a = df1 / 2.0;
        let b = df2 / 2.0;
        (a * (df1 / df2).ln() + (a - 1.0) * x.ln() - (a + b) * ((df1 / df2) * x).ln_1p()
            + lgamma(a + b)
            - lgamma(a)
            - lgamma(b))
        .exp()
    };
    Ok(Variant::Float(result))
}

pub(super) fn gamma_pdf(x: f64, shape: f64, scale: f64) -> f64 {
    if x < 0.0 || shape <= 0.0 || scale <= 0.0 {
        return f64::NAN;
    }
    if x == 0.0 && shape < 1.0 {
        return f64::INFINITY;
    }
    ((shape - 1.0) * x.max(f64::MIN_POSITIVE).ln() - x / scale - lgamma(shape) - shape * scale.ln())
        .exp()
}

pub(super) fn gamma_cdf(x: f64, shape: f64, scale: f64) -> f64 {
    if x < 0.0 || shape <= 0.0 || scale <= 0.0 {
        return f64::NAN;
    }
    reg_inc_gamma(shape, x / scale)
}

pub(super) fn inverse_cdf<F>(probability: f64, cdf: F) -> f64
where
    F: Fn(f64) -> f64,
{
    let mut hi = 1.0;
    while cdf(hi) < probability && hi < 1.0e12 {
        hi *= 2.0;
    }
    let mut lo = 0.0;
    for _ in 0..100 {
        let mid = (lo + hi) / 2.0;
        if cdf(mid) < probability {
            lo = mid;
        } else {
            hi = mid;
        }
    }
    (lo + hi) / 2.0
}

pub(super) fn func_gamma_dist(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 4 {
        return Err("GAMMA.DIST requires 4 arguments".into());
    }
    let x = to_float(&evaluate(&args[0], cells)?)?;
    let alpha = to_float(&evaluate(&args[1], cells)?)?;
    let beta = to_float(&evaluate(&args[2], cells)?)?;
    let cumulative = is_truthy(&evaluate(&args[3], cells)?);
    if !x.is_finite()
        || !alpha.is_finite()
        || !beta.is_finite()
        || x < 0.0
        || alpha <= 0.0
        || beta <= 0.0
    {
        return Ok(Variant::Error(ExcelError::Num));
    }
    let result = if cumulative {
        gamma_cdf(x, alpha, beta)
    } else {
        gamma_pdf(x, alpha, beta)
    };
    if !result.is_finite() {
        return Ok(Variant::Error(ExcelError::Num));
    }
    Ok(Variant::Float(result))
}

pub(super) fn func_gamma_inv(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 3 {
        return Err("GAMMA.INV requires 3 arguments".into());
    }
    let probability = to_float(&evaluate(&args[0], cells)?)?;
    let alpha = to_float(&evaluate(&args[1], cells)?)?;
    let beta = to_float(&evaluate(&args[2], cells)?)?;
    if !probability.is_finite()
        || !alpha.is_finite()
        || !beta.is_finite()
        || !(0.0..1.0).contains(&probability)
        || alpha <= 0.0
        || beta <= 0.0
    {
        return Ok(Variant::Error(ExcelError::Num));
    }
    Ok(Variant::Float(inverse_cdf(probability, |x| {
        gamma_cdf(x, alpha, beta)
    })))
}

pub(super) fn chisq_cdf(x: f64, df: f64) -> f64 {
    reg_inc_gamma(df / 2.0, x / 2.0)
}

pub(super) fn func_chisq_dist_rt(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 2 {
        return Err("CHISQ.DIST.RT requires 2 arguments".into());
    }
    let x = to_float(&evaluate(&args[0], cells)?)?;
    let df = to_float(&evaluate(&args[1], cells)?)?.trunc();
    if !x.is_finite() || !df.is_finite() || x < 0.0 || df < 1.0 {
        return Ok(Variant::Error(ExcelError::Num));
    }
    Ok(Variant::Float(reg_inc_gamma_q(df / 2.0, x / 2.0)))
}

pub(super) fn chisq_inverse(probability: f64, df: f64, right_tail: bool) -> f64 {
    if right_tail && probability < 0.5 {
        return invert_tail(probability, |x| reg_inc_gamma_q(df / 2.0, x / 2.0));
    }
    let lower_probability = if right_tail {
        1.0 - probability
    } else {
        probability
    };
    inverse_cdf(lower_probability, |x| chisq_cdf(x, df))
}

pub(super) fn func_chisq_inv(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 2 {
        return Err("CHISQ.INV requires 2 arguments".into());
    }
    let probability = to_float(&evaluate(&args[0], cells)?)?;
    let df = to_float(&evaluate(&args[1], cells)?)?;
    if !probability.is_finite()
        || !df.is_finite()
        || !(0.0..1.0).contains(&probability)
        || df <= 0.0
    {
        return Ok(Variant::Error(ExcelError::Num));
    }
    Ok(Variant::Float(chisq_inverse(probability, df, false)))
}

pub(super) fn func_chisq_inv_rt(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 2 {
        return Err("CHISQ.INV.RT requires 2 arguments".into());
    }
    let probability = to_float(&evaluate(&args[0], cells)?)?;
    let df = to_float(&evaluate(&args[1], cells)?)?;
    if !probability.is_finite()
        || !df.is_finite()
        || !(0.0..1.0).contains(&probability)
        || df <= 0.0
    {
        return Ok(Variant::Error(ExcelError::Num));
    }
    Ok(Variant::Float(chisq_inverse(probability, df, true)))
}

pub(super) fn f_cdf(x: f64, df1: f64, df2: f64) -> f64 {
    if x <= 0.0 {
        return 0.0;
    }
    let z = df1 * x / (df1 * x + df2);
    reg_inc_beta(z, df1 / 2.0, df2 / 2.0)
}

pub(super) fn f_cdf_rt(x: f64, df1: f64, df2: f64) -> f64 {
    if x <= 0.0 {
        return 1.0;
    }
    reg_inc_beta(df2 / (df1 * x + df2), df2 / 2.0, df1 / 2.0)
}

pub(super) fn func_f_dist_rt(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 3 {
        return Err("F.DIST.RT requires 3 arguments".into());
    }
    let x = to_float(&evaluate(&args[0], cells)?)?;
    let df1 = to_float(&evaluate(&args[1], cells)?)?;
    let df2 = to_float(&evaluate(&args[2], cells)?)?;
    if !x.is_finite() || !df1.is_finite() || !df2.is_finite() || x < 0.0 || df1 <= 0.0 || df2 <= 0.0
    {
        return Ok(Variant::Error(ExcelError::Num));
    }
    Ok(Variant::Float(f_cdf_rt(x, df1, df2)))
}

pub(super) fn func_f_dist_2t(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 3 {
        return Err("F.DIST.2T requires 3 arguments".into());
    }
    let x = to_float(&evaluate(&args[0], cells)?)?;
    let df1 = to_float(&evaluate(&args[1], cells)?)?;
    let df2 = to_float(&evaluate(&args[2], cells)?)?;
    if !x.is_finite() || !df1.is_finite() || !df2.is_finite() || x < 0.0 || df1 <= 0.0 || df2 <= 0.0
    {
        return Ok(Variant::Error(ExcelError::Num));
    }
    Ok(Variant::Float((2.0 * f_cdf_rt(x, df1, df2)).min(1.0)))
}

pub(super) fn f_inverse(probability: f64, df1: f64, df2: f64, right_tail: bool) -> f64 {
    let lower_probability = if right_tail {
        1.0 - probability
    } else {
        probability
    };
    inverse_cdf(lower_probability, |x| f_cdf(x, df1, df2))
}

pub(super) fn func_f_inv(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 3 {
        return Err("F.INV requires 3 arguments".into());
    }
    let probability = to_float(&evaluate(&args[0], cells)?)?;
    let df1 = to_float(&evaluate(&args[1], cells)?)?;
    let df2 = to_float(&evaluate(&args[2], cells)?)?;
    if !probability.is_finite()
        || !df1.is_finite()
        || !df2.is_finite()
        || !(0.0..1.0).contains(&probability)
        || df1 <= 0.0
        || df2 <= 0.0
    {
        return Ok(Variant::Error(ExcelError::Num));
    }
    Ok(Variant::Float(f_inverse(probability, df1, df2, false)))
}

pub(super) fn func_f_inv_rt(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 3 {
        return Err("F.INV.RT requires 3 arguments".into());
    }
    let probability = to_float(&evaluate(&args[0], cells)?)?;
    let df1 = to_float(&evaluate(&args[1], cells)?)?;
    let df2 = to_float(&evaluate(&args[2], cells)?)?;
    if !probability.is_finite()
        || !df1.is_finite()
        || !df2.is_finite()
        || !(0.0..1.0).contains(&probability)
        || df1 <= 0.0
        || df2 <= 0.0
    {
        return Ok(Variant::Error(ExcelError::Num));
    }
    Ok(Variant::Float(f_inverse(probability, df1, df2, true)))
}

pub(super) fn func_weibull_dist(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 4 {
        return Err("WEIBULL.DIST requires 4 arguments".into());
    }
    let x = to_float(&evaluate(&args[0], cells)?)?;
    let alpha = to_float(&evaluate(&args[1], cells)?)?;
    let beta = to_float(&evaluate(&args[2], cells)?)?;
    let cumulative = is_truthy(&evaluate(&args[3], cells)?);
    if !x.is_finite()
        || !alpha.is_finite()
        || !beta.is_finite()
        || x < 0.0
        || alpha <= 0.0
        || beta <= 0.0
    {
        return Ok(Variant::Error(ExcelError::Num));
    }
    let ratio = x / beta;
    let result = if cumulative {
        -(-ratio.powf(alpha)).exp_m1()
    } else if x == 0.0 {
        0.0
    } else {
        alpha / beta * ratio.powf(alpha - 1.0) * (-ratio.powf(alpha)).exp()
    };
    if !result.is_finite() {
        return Ok(Variant::Error(ExcelError::Num));
    }
    Ok(Variant::Float(result))
}

pub(super) fn func_expon_dist(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 3 {
        return Err("EXPON.DIST requires 3 arguments".into());
    }
    let x = to_float(&evaluate(&args[0], cells)?)?;
    let lambda = to_float(&evaluate(&args[1], cells)?)?;
    let cumulative = is_truthy(&evaluate(&args[2], cells)?);
    if !x.is_finite() || !lambda.is_finite() || x < 0.0 || lambda <= 0.0 {
        return Ok(Variant::Error(ExcelError::Num));
    }
    let result = if cumulative {
        -(-lambda * x).exp_m1()
    } else {
        lambda * (-lambda * x).exp()
    };
    Ok(Variant::Float(result))
}

pub(super) fn func_lognorm_dist(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 4 && args.len() != 3 {
        return Err("LOGNORM.DIST requires 3 or 4 arguments".into());
    }
    let x = to_float(&evaluate(&args[0], cells)?)?;
    let mean = to_float(&evaluate(&args[1], cells)?)?;
    let std = to_float(&evaluate(&args[2], cells)?)?;
    let cumulative = args.len() == 3 || is_truthy(&evaluate(&args[3], cells)?);
    if !x.is_finite() || !mean.is_finite() || !std.is_finite() || x <= 0.0 || std <= 0.0 {
        return Ok(Variant::Error(ExcelError::Num));
    }
    let log_x = x.ln();
    let result = if cumulative {
        norm_cdf(log_x, mean, std)
    } else {
        norm_pdf(log_x, mean, std) / x
    };
    Ok(Variant::Float(result))
}

pub(super) fn func_lognorm_inv(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 3 {
        return Err("LOGNORM.INV requires 3 arguments".into());
    }
    let probability = to_float(&evaluate(&args[0], cells)?)?;
    let mean = to_float(&evaluate(&args[1], cells)?)?;
    let std = to_float(&evaluate(&args[2], cells)?)?;
    if !probability.is_finite()
        || !mean.is_finite()
        || !std.is_finite()
        || !(0.0..1.0).contains(&probability)
        || std <= 0.0
    {
        return Ok(Variant::Error(ExcelError::Num));
    }
    Ok(Variant::Float((mean + std * norm_ppf(probability)).exp()))
}

/// Natural log of gamma function.
/// Uses the reflection formula for x < 0.5, recurrence to shift x ≥ 7,
/// then the Stirling series for large x.
pub(super) fn lgamma(x: f64) -> f64 {
    use std::f64::consts::PI;
    if x < 0.5 {
        PI.ln() - (PI * x).sin().ln() - lgamma(1.0 - x)
    } else {
        let mut y = x;
        let mut shifted = 1.0;
        while y < 15.0 {
            shifted *= y;
            y += 1.0;
        }
        (y - 0.5) * y.ln() - y + 0.5 * (2.0 * PI).ln() + 1.0 / (12.0 * y)
            - 1.0 / (360.0 * y.powi(3))
            + 1.0 / (1260.0 * y.powi(5))
            - 1.0 / (1680.0 * y.powi(7))
            + 1.0 / (1188.0 * y.powi(9))
            - f64::ln(shifted)
    }
}

/// Regularized incomplete beta function I_x(a, b) via Lentz continued fraction
pub(super) fn reg_inc_beta(x: f64, a: f64, b: f64) -> f64 {
    if x <= 0.0 {
        return 0.0;
    }
    if x >= 1.0 {
        return 1.0;
    }
    if x > (a + 1.0) / (a + b + 2.0) {
        return 1.0 - reg_inc_beta(1.0 - x, b, a);
    }
    let bt = (a * x.ln() + b * (1.0 - x).ln() + lgamma(a + b) - lgamma(a) - lgamma(b)).exp();
    const EPS: f64 = 4e-16;
    const FPMIN: f64 = 1e-300;
    let (qab, qap, qam) = (a + b, a + 1.0, a - 1.0);
    let (mut c, mut d) = (1.0, 1.0 - qab * x / qap);
    if d.abs() < FPMIN {
        d = FPMIN;
    }
    d = 1.0 / d;
    let mut h = d;
    for m in 1usize..=500 {
        let mf = m as f64;
        let m2 = 2.0 * mf;
        let aa = mf * (b - mf) * x / ((qam + m2) * (a + m2));
        d = 1.0 + aa * d;
        if d.abs() < FPMIN {
            d = FPMIN;
        }
        c = 1.0 + aa / c;
        if c.abs() < FPMIN {
            c = FPMIN;
        }
        d = 1.0 / d;
        h *= d * c;
        let aa = -(a + mf) * (qab + mf) * x / ((a + m2) * (qap + m2));
        d = 1.0 + aa * d;
        if d.abs() < FPMIN {
            d = FPMIN;
        }
        c = 1.0 + aa / c;
        if c.abs() < FPMIN {
            c = FPMIN;
        }
        d = 1.0 / d;
        let delta = d * c;
        h *= delta;
        if (delta - 1.0).abs() < EPS {
            break;
        }
    }
    bt * h / a
}

pub(super) fn func_t_dist(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 3 {
        return Err("T.DIST requires 3 arguments".into());
    }
    let t = to_float(&evaluate(&args[0], cells)?)?;
    let v = to_float(&evaluate(&args[1], cells)?)?;
    let cum = is_truthy(&evaluate(&args[2], cells)?);
    if !t.is_finite() || !v.is_finite() || v < 1.0 {
        return Ok(Variant::Error(ExcelError::Num));
    }
    Ok(Variant::Float(t_dist_value(t, v.trunc(), cum)))
}

pub(super) fn func_tdist_legacy(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 3 {
        return Err("TDIST requires 3 arguments".into());
    }
    let x = to_float(&evaluate(&args[0], cells)?)?;
    let degrees = to_float(&evaluate(&args[1], cells)?)?;
    let tails = to_float(&evaluate(&args[2], cells)?)?;
    if !x.is_finite()
        || !degrees.is_finite()
        || !tails.is_finite()
        || x < 0.0
        || degrees < 1.0
        || tails.fract() != 0.0
        || !(tails == 1.0 || tails == 2.0)
    {
        return Ok(Variant::Error(ExcelError::Num));
    }
    let right_tail = t_right_tail(x, degrees.trunc());
    Ok(Variant::Float(if tails == 1.0 {
        right_tail
    } else {
        (2.0 * right_tail).min(1.0)
    }))
}

/// P(T > t), computed directly so small tails keep their precision.
fn t_right_tail(t: f64, v: f64) -> f64 {
    let tail = 0.5 * reg_inc_beta(v / (v + t * t), v / 2.0, 0.5);
    if t >= 0.0 { tail } else { 1.0 - tail }
}

pub(super) fn t_dist_value(t: f64, v: f64, cumulative: bool) -> f64 {
    if cumulative {
        let x = v / (v + t * t);
        let p = 0.5 * reg_inc_beta(x, v / 2.0, 0.5);
        if t >= 0.0 { 1.0 - p } else { p }
    } else {
        // PDF: Γ((v+1)/2) / (√(vπ) Γ(v/2)) * (1 + t²/v)^(-(v+1)/2)
        ((lgamma((v + 1.0) / 2.0) - lgamma(v / 2.0)).exp()) / (v * std::f64::consts::PI).sqrt()
            * (1.0 + t * t / v).powf(-(v + 1.0) / 2.0)
    }
}

pub(super) fn func_t_dist_2t(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 2 {
        return Err("T.DIST.2T requires 2 arguments".into());
    }
    let t = to_float(&evaluate(&args[0], cells)?)?;
    let v = to_float(&evaluate(&args[1], cells)?)?;
    if !t.is_finite() || !v.is_finite() || v < 1.0 {
        return Ok(Variant::Error(ExcelError::Num));
    }
    let v = v.trunc();
    Ok(Variant::Float(reg_inc_beta(v / (v + t * t), v / 2.0, 0.5)))
}

pub(super) fn func_t_dist_rt(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 2 {
        return Err("T.DIST.RT requires 2 arguments".into());
    }
    let t = to_float(&evaluate(&args[0], cells)?)?;
    let v = to_float(&evaluate(&args[1], cells)?)?;
    if !t.is_finite() || !v.is_finite() || v < 1.0 {
        return Ok(Variant::Error(ExcelError::Num));
    }
    Ok(Variant::Float(t_right_tail(t, v.trunc())))
}

pub(super) fn func_ttest(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 4 {
        return Err("TTEST requires 4 arguments".into());
    }
    let first = collect_nums(std::slice::from_ref(&args[0]), cells)?;
    let second = collect_nums(std::slice::from_ref(&args[1]), cells)?;
    let tails = to_float(&evaluate(&args[2], cells)?)?;
    let test_type = to_float(&evaluate(&args[3], cells)?)?;
    if !tails.is_finite()
        || !test_type.is_finite()
        || tails.fract() != 0.0
        || test_type.fract() != 0.0
        || !(tails == 1.0 || tails == 2.0)
        || !(1.0..=3.0).contains(&test_type)
    {
        return Ok(Variant::Error(ExcelError::Num));
    }
    if first.len() < 2 || second.len() < 2 {
        return Ok(Variant::Error(ExcelError::DivZero));
    }
    let mean = |values: &[f64]| values.iter().sum::<f64>() / values.len() as f64;
    let variance = |values: &[f64]| {
        let average = mean(values);
        values
            .iter()
            .map(|value| (value - average).powi(2))
            .sum::<f64>()
            / (values.len() - 1) as f64
    };
    let (t, df) = match test_type as u8 {
        1 => {
            if first.len() != second.len() {
                return Ok(Variant::Error(ExcelError::NA));
            }
            let differences: Vec<f64> = first
                .iter()
                .zip(second.iter())
                .map(|(left, right)| left - right)
                .collect();
            let difference_mean = mean(&differences);
            let difference_variance = variance(&differences);
            if difference_variance <= 0.0 {
                return Ok(Variant::Error(ExcelError::DivZero));
            }
            (
                difference_mean / (difference_variance / differences.len() as f64).sqrt(),
                (differences.len() - 1) as f64,
            )
        }
        2 => {
            let first_variance = variance(&first);
            let second_variance = variance(&second);
            let df = (first.len() + second.len() - 2) as f64;
            let pooled = ((first.len() - 1) as f64 * first_variance
                + (second.len() - 1) as f64 * second_variance)
                / df;
            if pooled <= 0.0 {
                return Ok(Variant::Error(ExcelError::DivZero));
            }
            (
                (mean(&first) - mean(&second))
                    / (pooled * (1.0 / first.len() as f64 + 1.0 / second.len() as f64)).sqrt(),
                df,
            )
        }
        3 => {
            let first_variance = variance(&first);
            let second_variance = variance(&second);
            let first_term = first_variance / first.len() as f64;
            let second_term = second_variance / second.len() as f64;
            let denominator = (first_term * first_term) / (first.len() - 1) as f64
                + (second_term * second_term) / (second.len() - 1) as f64;
            if first_term + second_term <= 0.0 || denominator <= 0.0 {
                return Ok(Variant::Error(ExcelError::DivZero));
            }
            (
                (mean(&first) - mean(&second)) / (first_term + second_term).sqrt(),
                (first_term + second_term).powi(2) / denominator,
            )
        }
        _ => unreachable!(),
    };
    let p = if tails == 1.0 {
        1.0 - t_dist_value(t.abs(), df, true)
    } else {
        2.0 * (1.0 - t_dist_value(t.abs(), df, true))
    };
    Ok(Variant::Float(p.min(1.0)))
}

pub(super) fn invert_t_probability(probability: f64, v: f64, two_tailed: bool) -> f64 {
    // Solve for the smaller tail, which keeps its precision.
    let (tail, sign) = if two_tailed {
        (probability / 2.0, 1.0)
    } else if probability > 0.5 {
        (1.0 - probability, 1.0)
    } else {
        (probability, -1.0)
    };
    if tail >= 0.5 {
        return 0.0;
    }
    sign * invert_tail(tail, |t| t_right_tail(t, v))
}

/// The `x >= 0` at which the decreasing `right_tail` equals `tail`.
fn invert_tail(tail: f64, right_tail: impl Fn(f64) -> f64) -> f64 {
    let mut hi = 1.0;
    while right_tail(hi) > tail && hi < 1e300 {
        hi *= 2.0;
    }
    let mut lo = 0.0;
    for _ in 0..2000 {
        let mid = lo + (hi - lo) / 2.0;
        if mid <= lo || mid >= hi {
            break;
        }
        if right_tail(mid) > tail {
            lo = mid;
        } else {
            hi = mid;
        }
    }
    lo + (hi - lo) / 2.0
}

pub(super) fn func_t_inv(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 2 {
        return Err("T.INV requires 2 arguments".into());
    }
    let p = to_float(&evaluate(&args[0], cells)?)?;
    let v = to_float(&evaluate(&args[1], cells)?)?;
    if !(0.0..1.0).contains(&p) || !v.is_finite() || v < 1.0 {
        return Ok(Variant::Error(ExcelError::Num));
    }
    Ok(Variant::Float(invert_t_probability(p, v, false)))
}

pub(super) fn func_t_inv_2t(args: &[FormulaExpr], cells: &CellMap) -> Result<Variant, String> {
    if args.len() != 2 {
        return Err("T.INV.2T requires 2 arguments".into());
    }
    let p = to_float(&evaluate(&args[0], cells)?)?;
    let v = to_float(&evaluate(&args[1], cells)?)?;
    if !(0.0..=1.0).contains(&p) || p == 0.0 || !v.is_finite() || v < 1.0 {
        return Ok(Variant::Error(ExcelError::Num));
    }
    Ok(Variant::Float(invert_t_probability(p, v, true).abs()))
}
