//! Chart, pivot and drawing edits.

use super::*;

impl Vm {
    /// Queue a bounded edit to an existing chart series. This changes only
    /// the category/value formula elements in the named chart part; chart
    /// drawing geometry, caches, and relationships remain untouched.
    pub fn set_chart_series_formulas(
        &mut self,
        chart_part: &str,
        series_index: usize,
        categories: Option<&str>,
        values: Option<&str>,
    ) -> Result<(), String> {
        if self.loaded_workbook_path.is_none() {
            return Err("chart series edits require a loaded XLSX/XLSM workbook".to_string());
        }
        if !(chart_part.starts_with("xl/charts/") && chart_part.ends_with(".xml")) {
            return Err("chart_part must be an xl/charts/*.xml path".to_string());
        }
        if categories.is_none() && values.is_none() {
            return Err("at least one chart series formula is required".to_string());
        }
        for (kind, formula) in [("categories", categories), ("values", values)] {
            if let Some(formula) = formula {
                if formula.is_empty() || formula.len() > 16 * 1024 {
                    return Err(format!("chart {kind} formula must be 1..=16384 bytes"));
                }
                if formula.chars().any(|c| c.is_control()) {
                    return Err(format!("chart {kind} formula contains a control character"));
                }
            }
        }
        let edit = self
            .chart_series_edits
            .entry(chart_part.to_string())
            .or_default()
            .entry(series_index)
            .or_insert_with(|| ChartSeriesEdit {
                name: None,
                categories: None,
                values: None,
                marker_symbol: None,
                marker_size: None,
                smooth: None,
                invert_if_negative: None,
                deleted: None,
                category_cache: None,
                value_cache: None,
            });
        edit.categories = categories.map(ToOwned::to_owned);
        edit.values = values.map(ToOwned::to_owned);
        Ok(())
    }

    /// Queue a new chart for an existing worksheet Drawing part.
    /// Coordinates are 1-based cells; the chart part and relationship id are
    /// assigned during save. Formula text uses chart XML spelling and does not
    /// require a leading `=`.
    #[allow(clippy::too_many_arguments)]
    pub fn add_chart(
        &mut self,
        drawing_part: &str,
        chart_type: &str,
        categories: &str,
        values: &str,
        title: Option<&str>,
        from_row: u32,
        from_col: u32,
        to_row: u32,
        to_col: u32,
    ) -> Result<String, String> {
        if self.loaded_workbook_path.is_none() {
            return Err("chart creation requires a loaded XLSX/XLSM workbook".to_string());
        }
        if !(drawing_part.starts_with("xl/drawings/") && drawing_part.ends_with(".xml")) {
            return Err("drawing_part must be an xl/drawings/*.xml path".to_string());
        }
        let chart_type = chart_type.to_ascii_lowercase();
        if !matches!(chart_type.as_str(), "line" | "bar" | "area" | "pie") {
            return Err("chart_type must be line, bar, area, or pie".to_string());
        }
        for (kind, formula) in [("categories", categories), ("values", values)] {
            if formula.is_empty() || formula.len() > 16 * 1024 {
                return Err(format!("chart {kind} formula must be 1..=16384 bytes"));
            }
            if formula.chars().any(|c| c.is_control()) {
                return Err(format!("chart {kind} formula contains a control character"));
            }
        }
        if from_row == 0 || from_col == 0 || to_row < from_row || to_col < from_col {
            return Err("chart anchor must be positive and ordered".to_string());
        }
        if to_row - from_row > 1_000 || to_col - from_col > 1_000 {
            return Err("chart anchor span is too large".to_string());
        }
        let title = title.map(str::to_owned);
        if let Some(text) = &title
            && (text.is_empty() || text.len() > 16 * 1024 || text.chars().any(|c| c.is_control()))
        {
            return Err(
                "chart title must be 1..=16384 bytes without control characters".to_string(),
            );
        }
        let index = self.chart_creations.len() + 1;
        self.chart_creations.push(ChartCreation {
            drawing_part: drawing_part.to_string(),
            chart_type,
            categories: categories.to_string(),
            values: values.to_string(),
            category_cache: self.chart_cache_values(categories),
            value_cache: self.chart_cache_values(values),
            additional_series: Vec::new(),
            title,
            from_row,
            from_col,
            to_row,
            to_col,
            first_title: None,
            first_sizes: String::new(),
            first_size_cache: Vec::new(),
            first_style: SeriesStyle::default(),
            options: ChartOptions::default(),
        });
        Ok(format!("xl/charts/chart-new-{index}.xml"))
    }

    /// Queue a new chart on sheet `key`, anchored at 1-based `(row, col)`.
    /// The sheet needs no existing Drawing part, and the workbook need not
    /// have been loaded from a file. Formula text uses chart XML spelling
    /// (`'My Sheet'!$A$1:$A$3`).
    pub fn add_chart_on_sheet(
        &mut self,
        key: &str,
        chart_type: &str,
        series: Vec<SheetChartSeries>,
        anchor: (u32, u32),
        title: Option<String>,
        options: ChartOptions,
    ) -> Result<(), String> {
        let chart_type = chart_type.to_ascii_lowercase();
        if !matches!(
            chart_type.as_str(),
            "line"
                | "bar"
                | "area"
                | "pie"
                | "doughnut"
                | "scatter"
                | "radar"
                | "bar3d"
                | "line3d"
                | "area3d"
                | "pie3d"
                | "bubble"
                | "surface"
                | "stock"
                | "ofpie"
        ) {
            return Err(
                "chart_type must be line, bar, area, pie, doughnut, scatter, radar, bar3d, \
                 line3d, area3d, pie3d, bubble, surface, stock, or ofpie"
                    .to_string(),
            );
        }
        if chart_type == "stock" && !(3..=4).contains(&series.len()) {
            return Err("a stock chart needs 3 series (high, low, close) or 4 (open first)".into());
        }
        for item in &series {
            let style = &item.style;
            let hex = |c: &str| c.len() == 6 && c.bytes().all(|b| b.is_ascii_hexdigit());
            let colors = style
                .fill
                .iter()
                .chain(&style.line)
                .chain(style.points.iter().map(|(_, color)| color));
            if colors.into_iter().any(|color| !hex(color)) {
                return Err("chart colors must be RRGGBB".to_string());
            }
            if !matches!(
                style.marker.as_deref(),
                None | Some(
                    "circle"
                        | "dash"
                        | "diamond"
                        | "dot"
                        | "none"
                        | "plus"
                        | "square"
                        | "star"
                        | "triangle"
                        | "x"
                        | "auto"
                )
            ) {
                return Err("unknown marker symbol".to_string());
            }
            if !matches!(
                style.trendline.as_deref(),
                None | Some("exp" | "linear" | "log" | "movingAvg" | "poly" | "power")
            ) {
                return Err("unknown trendline type".to_string());
            }
            if let Some(kind) = &style.kind
                && (!matches!(kind.as_str(), "bar" | "line" | "area")
                    || !matches!(chart_type.as_str(), "bar" | "line" | "area"))
            {
                return Err("only bar, line and area charts can be combined".to_string());
            }
            if style.secondary && !matches!(chart_type.as_str(), "bar" | "line" | "area") {
                return Err("only bar, line and area charts have a second axis".to_string());
            }
            if item.sizes.len() > 16 * 1024 || item.sizes.chars().any(|c| c.is_control()) {
                return Err("chart series formulas must be 1..=16384 bytes".to_string());
            }
        }
        for axis in [&options.x_axis, &options.y_axis] {
            if [axis.min, axis.max]
                .iter()
                .flatten()
                .any(|v| !v.is_finite())
            {
                return Err("axis limits must be finite numbers".to_string());
            }
            if axis
                .number_format
                .as_deref()
                .is_some_and(|f| f.len() > 255 || f.chars().any(|c| c.is_control()))
            {
                return Err("axis number format is too long".to_string());
            }
        }
        if anchor.0 == 0 || anchor.1 == 0 {
            return Err("chart anchor must be positive".to_string());
        }
        if !matches!(
            options.grouping.as_deref(),
            None | Some("stacked" | "percentStacked")
        ) {
            return Err("grouping must be stacked or percentStacked".to_string());
        }
        if !matches!(
            options.legend.as_deref(),
            None | Some("b" | "tr" | "r" | "l" | "t")
        ) {
            return Err("legend position must be b, tr, r, l, or t".to_string());
        }
        if series.is_empty() || series.len() > 255 {
            return Err("a chart needs 1..=255 series".to_string());
        }
        let bad_text = |text: &str| text.len() > 16 * 1024 || text.chars().any(|c| c.is_control());
        for item in &series {
            if item.values.is_empty() || bad_text(&item.values) || bad_text(&item.categories) {
                return Err("chart series formulas must be 1..=16384 bytes".to_string());
            }
        }
        let texts = [&title, &options.x_title, &options.y_title]
            .into_iter()
            .chain(series.iter().map(|item| &item.title));
        if texts.flatten().any(|text| bad_text(text)) {
            return Err("chart titles must be at most 16384 bytes of text".to_string());
        }
        let mut built = series.into_iter().map(|item| ChartCreationSeries {
            category_cache: self.chart_cache_values(&item.categories),
            value_cache: self.chart_cache_values(&item.values),
            size_cache: self.chart_cache_values(&item.sizes),
            categories: item.categories,
            values: item.values,
            title: item.title,
            sizes: item.sizes,
            style: item.style,
        });
        let first = built.next().ok_or("a chart needs at least one series")?;
        let chart = ChartCreation {
            drawing_part: String::new(),
            chart_type,
            categories: first.categories,
            values: first.values,
            category_cache: first.category_cache,
            value_cache: first.value_cache,
            additional_series: built.collect(),
            title,
            from_row: anchor.0,
            from_col: anchor.1,
            to_row: anchor.0,
            to_col: anchor.1,
            first_title: first.title,
            first_sizes: first.sizes,
            first_size_cache: first.size_cache,
            first_style: first.style,
            options,
        };
        self.new_charts
            .entry(key.to_string())
            .or_default()
            .push(chart);
        Ok(())
    }

    /// Queue another category/value pair for a chart created by `add_chart`.
    /// The chart part uses one-based creation order (`chart-new-1.xml`).
    pub fn add_chart_series(
        &mut self,
        chart_part: &str,
        categories: &str,
        values: &str,
        title: Option<&str>,
    ) -> Result<(), String> {
        let Some(index_text) = chart_part
            .strip_prefix("xl/charts/chart-new-")
            .and_then(|part| part.strip_suffix(".xml"))
        else {
            return Err("chart_part must be an xl/charts/chart-new-N.xml path".to_string());
        };
        let index = index_text
            .parse::<usize>()
            .ok()
            .and_then(|value| value.checked_sub(1))
            .ok_or_else(|| "chart_part creation index must be positive".to_string())?;
        let category_cache = self.chart_cache_values(categories);
        let value_cache = self.chart_cache_values(values);
        let chart = self
            .chart_creations
            .get_mut(index)
            .ok_or_else(|| format!("created chart does not exist: {chart_part}"))?;
        if categories.is_empty() || values.is_empty() {
            return Err("created chart series formulas must not be empty".to_string());
        }
        if categories.len() > 16 * 1024 || values.len() > 16 * 1024 {
            return Err("created chart series formulas must be 1..=16384 bytes".to_string());
        }
        if categories.chars().any(|c| c.is_control()) || values.chars().any(|c| c.is_control()) {
            return Err("created chart series formulas contain a control character".to_string());
        }
        let title = title.map(str::to_owned);
        if let Some(text) = &title
            && (text.is_empty() || text.len() > 16 * 1024 || text.chars().any(|c| c.is_control()))
        {
            return Err("created chart series title is invalid".to_string());
        }
        if chart.additional_series.len() >= 64 {
            return Err("created chart supports at most 65 series".to_string());
        }
        chart.additional_series.push(ChartCreationSeries {
            categories: categories.to_string(),
            values: values.to_string(),
            category_cache,
            value_cache,
            title,
            sizes: String::new(),
            size_cache: Vec::new(),
            style: SeriesStyle::default(),
        });
        Ok(())
    }

    /// Queue a bounded edit to an existing chart series name formula.
    pub fn set_chart_series_name_formula(
        &mut self,
        chart_part: &str,
        series_index: usize,
        name_formula: &str,
    ) -> Result<(), String> {
        if self.loaded_workbook_path.is_none() {
            return Err("chart series edits require a loaded XLSX/XLSM workbook".to_string());
        }
        if !(chart_part.starts_with("xl/charts/") && chart_part.ends_with(".xml")) {
            return Err("chart_part must be an xl/charts/*.xml path".to_string());
        }
        if name_formula.is_empty() || name_formula.len() > 16 * 1024 {
            return Err("chart series name formula must be 1..=16384 bytes".to_string());
        }
        if name_formula.chars().any(|c| c.is_control()) {
            return Err("chart series name formula contains a control character".to_string());
        }
        let edit = self
            .chart_series_edits
            .entry(chart_part.to_string())
            .or_default()
            .entry(series_index)
            .or_insert_with(|| ChartSeriesEdit {
                name: None,
                categories: None,
                values: None,
                marker_symbol: None,
                marker_size: None,
                smooth: None,
                invert_if_negative: None,
                deleted: None,
                category_cache: None,
                value_cache: None,
            });
        edit.name = Some(name_formula.to_string());
        Ok(())
    }

    /// Queue a bounded edit to an existing chart series marker symbol.
    pub fn set_chart_series_marker_symbol(
        &mut self,
        chart_part: &str,
        series_index: usize,
        symbol: &str,
    ) -> Result<(), String> {
        if self.loaded_workbook_path.is_none() {
            return Err(
                "chart series marker edits require a loaded XLSX/XLSM workbook".to_string(),
            );
        }
        if !(chart_part.starts_with("xl/charts/") && chart_part.ends_with(".xml")) {
            return Err("chart_part must be an xl/charts/*.xml path".to_string());
        }
        if !matches!(
            symbol,
            "circle"
                | "dash"
                | "diamond"
                | "dot"
                | "none"
                | "picture"
                | "plus"
                | "square"
                | "star"
                | "triangle"
                | "x"
        ) {
            return Err("chart marker symbol is not a supported DrawingML value".to_string());
        }
        let edit = self
            .chart_series_edits
            .entry(chart_part.to_string())
            .or_default()
            .entry(series_index)
            .or_insert_with(|| ChartSeriesEdit {
                name: None,
                categories: None,
                values: None,
                marker_symbol: None,
                marker_size: None,
                smooth: None,
                invert_if_negative: None,
                deleted: None,
                category_cache: None,
                value_cache: None,
            });
        edit.marker_symbol = Some(symbol.to_string());
        Ok(())
    }

    /// Queue a bounded edit to an existing chart series marker size.
    pub fn set_chart_series_marker_size(
        &mut self,
        chart_part: &str,
        series_index: usize,
        size: u32,
    ) -> Result<(), String> {
        if self.loaded_workbook_path.is_none() {
            return Err(
                "chart series marker edits require a loaded XLSX/XLSM workbook".to_string(),
            );
        }
        if !(chart_part.starts_with("xl/charts/") && chart_part.ends_with(".xml")) {
            return Err("chart_part must be an xl/charts/*.xml path".to_string());
        }
        if !(2..=72).contains(&size) {
            return Err("chart marker size must be in the range 2..=72".to_string());
        }
        let edit = self
            .chart_series_edits
            .entry(chart_part.to_string())
            .or_default()
            .entry(series_index)
            .or_insert_with(|| ChartSeriesEdit {
                name: None,
                categories: None,
                values: None,
                marker_symbol: None,
                marker_size: None,
                smooth: None,
                invert_if_negative: None,
                deleted: None,
                category_cache: None,
                value_cache: None,
            });
        edit.marker_size = Some(size);
        Ok(())
    }

    /// Queue a bounded edit to an existing chart series smooth flag.
    pub fn set_chart_series_smooth(
        &mut self,
        chart_part: &str,
        series_index: usize,
        smooth: bool,
    ) -> Result<(), String> {
        if self.loaded_workbook_path.is_none() {
            return Err("chart series edits require a loaded XLSX/XLSM workbook".to_string());
        }
        if !(chart_part.starts_with("xl/charts/") && chart_part.ends_with(".xml")) {
            return Err("chart_part must be an xl/charts/*.xml path".to_string());
        }
        let edit = self
            .chart_series_edits
            .entry(chart_part.to_string())
            .or_default()
            .entry(series_index)
            .or_insert_with(|| ChartSeriesEdit {
                name: None,
                categories: None,
                values: None,
                marker_symbol: None,
                marker_size: None,
                smooth: None,
                invert_if_negative: None,
                deleted: None,
                category_cache: None,
                value_cache: None,
            });
        edit.smooth = Some(smooth);
        Ok(())
    }

    /// Queue a bounded edit to an existing chart series invert-if-negative flag.
    pub fn set_chart_series_invert_if_negative(
        &mut self,
        chart_part: &str,
        series_index: usize,
        enabled: bool,
    ) -> Result<(), String> {
        if self.loaded_workbook_path.is_none() {
            return Err("chart series edits require a loaded XLSX/XLSM workbook".to_string());
        }
        if !(chart_part.starts_with("xl/charts/") && chart_part.ends_with(".xml")) {
            return Err("chart_part must be an xl/charts/*.xml path".to_string());
        }
        let edit = self
            .chart_series_edits
            .entry(chart_part.to_string())
            .or_default()
            .entry(series_index)
            .or_insert_with(|| ChartSeriesEdit {
                name: None,
                categories: None,
                values: None,
                marker_symbol: None,
                marker_size: None,
                smooth: None,
                invert_if_negative: None,
                deleted: None,
                category_cache: None,
                value_cache: None,
            });
        edit.invert_if_negative = Some(enabled);
        Ok(())
    }

    /// Queue a bounded edit to an existing chart series deletion flag.
    pub fn set_chart_series_deleted(
        &mut self,
        chart_part: &str,
        series_index: usize,
        deleted: bool,
    ) -> Result<(), String> {
        if self.loaded_workbook_path.is_none() {
            return Err("chart series edits require a loaded XLSX/XLSM workbook".to_string());
        }
        if !(chart_part.starts_with("xl/charts/") && chart_part.ends_with(".xml")) {
            return Err("chart_part must be an xl/charts/*.xml path".to_string());
        }
        let edit = self
            .chart_series_edits
            .entry(chart_part.to_string())
            .or_default()
            .entry(series_index)
            .or_insert_with(|| ChartSeriesEdit {
                name: None,
                categories: None,
                values: None,
                marker_symbol: None,
                marker_size: None,
                smooth: None,
                invert_if_negative: None,
                deleted: None,
                category_cache: None,
                value_cache: None,
            });
        edit.deleted = Some(deleted);
        Ok(())
    }

    /// Queue a bounded update to the cached category/value points of an
    /// existing chart series. When the formula reference has no cached value,
    /// the matching `strCache`/`numCache` element is created; the series
    /// formula itself is never changed.
    pub fn set_chart_series_cache(
        &mut self,
        chart_part: &str,
        series_index: usize,
        categories: Option<Vec<String>>,
        values: Option<Vec<String>>,
    ) -> Result<(), String> {
        if self.loaded_workbook_path.is_none() {
            return Err("chart series cache edits require a loaded XLSX/XLSM workbook".to_string());
        }
        if !(chart_part.starts_with("xl/charts/") && chart_part.ends_with(".xml")) {
            return Err("chart_part must be an xl/charts/*.xml path".to_string());
        }
        if categories.is_none() && values.is_none() {
            return Err("at least one chart series cache is required".to_string());
        }
        for (kind, entries) in [
            ("category", categories.as_ref()),
            ("value", values.as_ref()),
        ] {
            if let Some(entries) = entries {
                if entries.len() > 16 * 1024 {
                    return Err(format!("chart {kind} cache has too many points"));
                }
                for entry in entries {
                    if entry.len() > 16 * 1024 || entry.chars().any(|c| c.is_control()) {
                        return Err(format!("chart {kind} cache contains an invalid point"));
                    }
                    if kind == "value"
                        && entry
                            .parse::<f64>()
                            .map_or(true, |value| !value.is_finite())
                    {
                        return Err("chart value cache points must be finite numbers".to_string());
                    }
                }
            }
        }
        let edit = self
            .chart_series_edits
            .entry(chart_part.to_string())
            .or_default()
            .entry(series_index)
            .or_insert_with(|| ChartSeriesEdit {
                name: None,
                categories: None,
                values: None,
                marker_symbol: None,
                marker_size: None,
                smooth: None,
                invert_if_negative: None,
                deleted: None,
                category_cache: None,
                value_cache: None,
            });
        edit.category_cache = categories;
        edit.value_cache = values;
        Ok(())
    }

    /// Queue a bounded update to the existing solid RGB line color of one
    /// chart series. Theme colors, gradients, and missing line properties are
    /// rejected rather than guessed or synthesized.
    pub fn set_chart_series_line_color(
        &mut self,
        chart_part: &str,
        series_index: usize,
        color: &str,
    ) -> Result<(), String> {
        if self.loaded_workbook_path.is_none() {
            return Err("chart series edits require a loaded XLSX/XLSM workbook".to_string());
        }
        if !(chart_part.starts_with("xl/charts/") && chart_part.ends_with(".xml")) {
            return Err("chart_part must be an xl/charts/*.xml path".to_string());
        }
        let color = color.strip_prefix('#').unwrap_or(color);
        if color.len() != 6 || !color.bytes().all(|byte| byte.is_ascii_hexdigit()) {
            return Err("chart series line color must be a 6-digit RGB hex string".to_string());
        }
        self.chart_series_line_color_edits
            .entry(chart_part.to_string())
            .or_default()
            .insert(series_index, color.to_ascii_uppercase());
        Ok(())
    }

    /// Queue a bounded update to the existing solid RGB fill color of one
    /// chart series. Theme colors, gradients, and missing fill properties are
    /// rejected rather than guessed or synthesized.
    pub fn set_chart_series_fill_color(
        &mut self,
        chart_part: &str,
        series_index: usize,
        color: &str,
    ) -> Result<(), String> {
        if self.loaded_workbook_path.is_none() {
            return Err("chart series edits require a loaded XLSX/XLSM workbook".to_string());
        }
        if !(chart_part.starts_with("xl/charts/") && chart_part.ends_with(".xml")) {
            return Err("chart_part must be an xl/charts/*.xml path".to_string());
        }
        let color = color.strip_prefix('#').unwrap_or(color);
        if color.len() != 6 || !color.bytes().all(|byte| byte.is_ascii_hexdigit()) {
            return Err("chart series fill color must be a 6-digit RGB hex string".to_string());
        }
        self.chart_series_fill_color_edits
            .entry(chart_part.to_string())
            .or_default()
            .insert(series_index, color.to_ascii_uppercase());
        Ok(())
    }

    /// Queue a bounded edit to the first text run in an existing chart title.
    /// The chart XML outside that title text, including drawing geometry and
    /// relationships, remains opaque and is preserved.
    pub fn set_chart_title(&mut self, chart_part: &str, text: &str) -> Result<(), String> {
        if self.loaded_workbook_path.is_none() {
            return Err("chart title edits require a loaded XLSX/XLSM workbook".to_string());
        }
        if !(chart_part.starts_with("xl/charts/") && chart_part.ends_with(".xml")) {
            return Err("chart_part must be an xl/charts/*.xml path".to_string());
        }
        if text.len() > 16 * 1024 {
            return Err("chart title must be at most 16384 bytes".to_string());
        }
        if text.chars().any(|c| c.is_control()) {
            return Err("chart title contains a control character".to_string());
        }
        self.chart_title_edits.insert(
            chart_part.to_string(),
            ChartTitleEdit {
                text: text.to_string(),
            },
        );
        Ok(())
    }

    /// Queue a bounded update to an existing chart legend position.
    pub fn set_chart_legend_position(
        &mut self,
        chart_part: &str,
        position: &str,
    ) -> Result<(), String> {
        if self.loaded_workbook_path.is_none() {
            return Err(
                "chart legend position edits require a loaded XLSX/XLSM workbook".to_string(),
            );
        }
        if !(chart_part.starts_with("xl/charts/") && chart_part.ends_with(".xml")) {
            return Err("chart_part must be an xl/charts/*.xml path".to_string());
        }
        if !matches!(position, "b" | "tr" | "r" | "l" | "t") {
            return Err("chart legend position must be one of b, tr, r, l, t".to_string());
        }
        self.chart_legend_position_edits.insert(
            chart_part.to_string(),
            ChartLegendPositionEdit {
                position: position.to_string(),
            },
        );
        Ok(())
    }

    /// Queue a bounded edit to an existing chart style. Excel chart styles are
    /// numbered 1 through 48; this does not alter chart series or theme data.
    pub fn set_chart_style(&mut self, chart_part: &str, style: u32) -> Result<(), String> {
        if self.loaded_workbook_path.is_none() {
            return Err("chart style edits require a loaded XLSX/XLSM workbook".to_string());
        }
        if !(chart_part.starts_with("xl/charts/") && chart_part.ends_with(".xml")) {
            return Err("chart_part must be an xl/charts/*.xml path".to_string());
        }
        if !(1..=48).contains(&style) {
            return Err("chart style must be in the range 1..=48".to_string());
        }
        self.chart_style_edits
            .insert(chart_part.to_string(), ChartStyleEdit { style });
        Ok(())
    }

    /// Queue a bounded edit to an existing chart-axis title. The axis index is
    /// zero-based in document order across cat/val/date/ser axes.
    pub fn set_chart_axis_title(
        &mut self,
        chart_part: &str,
        axis_index: usize,
        text: &str,
    ) -> Result<(), String> {
        if self.loaded_workbook_path.is_none() {
            return Err("chart axis title edits require a loaded XLSX/XLSM workbook".to_string());
        }
        if !(chart_part.starts_with("xl/charts/") && chart_part.ends_with(".xml")) {
            return Err("chart_part must be an xl/charts/*.xml path".to_string());
        }
        if text.len() > 16 * 1024 || text.chars().any(|c| c.is_control()) {
            return Err(
                "chart axis title must be at most 16KiB and contain no control characters"
                    .to_string(),
            );
        }
        self.chart_axis_title_edits
            .entry(chart_part.to_string())
            .or_default()
            .insert(axis_index, text.to_string());
        Ok(())
    }

    /// Queue a bounded edit to the chart legend overlay flag.
    pub fn set_chart_legend_overlay(
        &mut self,
        chart_part: &str,
        overlay: bool,
    ) -> Result<(), String> {
        if self.loaded_workbook_path.is_none() {
            return Err(
                "chart legend overlay edits require a loaded XLSX/XLSM workbook".to_string(),
            );
        }
        if !(chart_part.starts_with("xl/charts/") && chart_part.ends_with(".xml")) {
            return Err("chart_part must be an xl/charts/*.xml path".to_string());
        }
        self.chart_legend_overlay_edits
            .insert(chart_part.to_string(), ChartLegendOverlayEdit { overlay });
        Ok(())
    }

    /// Queue an edit to the first existing chart data-labels `showVal` flag.
    pub fn set_chart_data_labels_show_value(
        &mut self,
        chart_part: &str,
        show_value: bool,
    ) -> Result<(), String> {
        if self.loaded_workbook_path.is_none() {
            return Err("chart data-label edits require a loaded XLSX/XLSM workbook".to_string());
        }
        if !(chart_part.starts_with("xl/charts/") && chart_part.ends_with(".xml")) {
            return Err("chart_part must be an xl/charts/*.xml path".to_string());
        }
        self.chart_data_labels_edits
            .entry(chart_part.to_string())
            .and_modify(|edit| edit.show_value = Some(show_value))
            .or_insert(ChartDataLabelsEdit {
                show_value: Some(show_value),
                show_category: None,
                show_series_name: None,
                show_percent: None,
                show_leader_lines: None,
                show_bubble_size: None,
                show_legend_key: None,
                position: None,
                number_format: None,
                separator: None,
            });
        Ok(())
    }

    /// Queue a bounded edit to the first chart data-labels `showCat` flag.
    pub fn set_chart_data_labels_show_category(
        &mut self,
        chart_part: &str,
        show_category: bool,
    ) -> Result<(), String> {
        if self.loaded_workbook_path.is_none() {
            return Err("chart data-label edits require a loaded XLSX/XLSM workbook".to_string());
        }
        if !(chart_part.starts_with("xl/charts/") && chart_part.ends_with(".xml")) {
            return Err("chart_part must be an xl/charts/*.xml path".to_string());
        }
        self.chart_data_labels_edits
            .entry(chart_part.to_string())
            .and_modify(|edit| edit.show_category = Some(show_category))
            .or_insert(ChartDataLabelsEdit {
                show_value: None,
                show_category: Some(show_category),
                show_series_name: None,
                show_percent: None,
                show_leader_lines: None,
                show_bubble_size: None,
                show_legend_key: None,
                position: None,
                number_format: None,
                separator: None,
            });
        Ok(())
    }

    /// Queue a bounded edit to the first chart data-labels `showPercent` flag.
    pub fn set_chart_data_labels_show_percent(
        &mut self,
        chart_part: &str,
        show_percent: bool,
    ) -> Result<(), String> {
        if self.loaded_workbook_path.is_none() {
            return Err("chart data-label edits require a loaded XLSX/XLSM workbook".to_string());
        }
        if !(chart_part.starts_with("xl/charts/") && chart_part.ends_with(".xml")) {
            return Err("chart_part must be an xl/charts/*.xml path".to_string());
        }
        self.chart_data_labels_edits
            .entry(chart_part.to_string())
            .and_modify(|edit| edit.show_percent = Some(show_percent))
            .or_insert(ChartDataLabelsEdit {
                show_value: None,
                show_category: None,
                show_series_name: None,
                show_percent: Some(show_percent),
                show_leader_lines: None,
                show_bubble_size: None,
                show_legend_key: None,
                position: None,
                number_format: None,
                separator: None,
            });
        Ok(())
    }

    /// Queue a bounded edit to the first chart data-labels `showSerName` flag.
    pub fn set_chart_data_labels_show_series_name(
        &mut self,
        chart_part: &str,
        show_series_name: bool,
    ) -> Result<(), String> {
        if self.loaded_workbook_path.is_none() {
            return Err("chart data-label edits require a loaded XLSX/XLSM workbook".to_string());
        }
        if !(chart_part.starts_with("xl/charts/") && chart_part.ends_with(".xml")) {
            return Err("chart_part must be an xl/charts/*.xml path".to_string());
        }
        self.chart_data_labels_edits
            .entry(chart_part.to_string())
            .and_modify(|edit| edit.show_series_name = Some(show_series_name))
            .or_insert(ChartDataLabelsEdit {
                show_value: None,
                show_category: None,
                show_series_name: Some(show_series_name),
                show_percent: None,
                show_leader_lines: None,
                show_bubble_size: None,
                show_legend_key: None,
                position: None,
                number_format: None,
                separator: None,
            });
        Ok(())
    }

    /// Queue a bounded edit to the first chart data-labels `showLeaderLines` flag.
    pub fn set_chart_data_labels_show_leader_lines(
        &mut self,
        chart_part: &str,
        show_leader_lines: bool,
    ) -> Result<(), String> {
        if self.loaded_workbook_path.is_none() {
            return Err("chart data-label edits require a loaded XLSX/XLSM workbook".to_string());
        }
        if !(chart_part.starts_with("xl/charts/") && chart_part.ends_with(".xml")) {
            return Err("chart_part must be an xl/charts/*.xml path".to_string());
        }
        self.chart_data_labels_edits
            .entry(chart_part.to_string())
            .and_modify(|edit| edit.show_leader_lines = Some(show_leader_lines))
            .or_insert(ChartDataLabelsEdit {
                show_value: None,
                show_category: None,
                show_series_name: None,
                show_percent: None,
                show_leader_lines: Some(show_leader_lines),
                show_bubble_size: None,
                show_legend_key: None,
                position: None,
                number_format: None,
                separator: None,
            });
        Ok(())
    }

    /// Queue a bounded edit to the first chart data-labels `showBubbleSize` flag.
    pub fn set_chart_data_labels_show_bubble_size(
        &mut self,
        chart_part: &str,
        show_bubble_size: bool,
    ) -> Result<(), String> {
        if self.loaded_workbook_path.is_none() {
            return Err("chart data-label edits require a loaded XLSX/XLSM workbook".to_string());
        }
        if !(chart_part.starts_with("xl/charts/") && chart_part.ends_with(".xml")) {
            return Err("chart_part must be an xl/charts/*.xml path".to_string());
        }
        self.chart_data_labels_edits
            .entry(chart_part.to_string())
            .and_modify(|edit| edit.show_bubble_size = Some(show_bubble_size))
            .or_insert(ChartDataLabelsEdit {
                show_value: None,
                show_category: None,
                show_series_name: None,
                show_percent: None,
                show_leader_lines: None,
                show_bubble_size: Some(show_bubble_size),
                show_legend_key: None,
                position: None,
                number_format: None,
                separator: None,
            });
        Ok(())
    }

    /// Queue a bounded edit to the first chart data-labels `showLegendKey` flag.
    pub fn set_chart_data_labels_show_legend_key(
        &mut self,
        chart_part: &str,
        show_legend_key: bool,
    ) -> Result<(), String> {
        if self.loaded_workbook_path.is_none() {
            return Err("chart data-label edits require a loaded XLSX/XLSM workbook".to_string());
        }
        if !(chart_part.starts_with("xl/charts/") && chart_part.ends_with(".xml")) {
            return Err("chart_part must be an xl/charts/*.xml path".to_string());
        }
        self.chart_data_labels_edits
            .entry(chart_part.to_string())
            .and_modify(|edit| edit.show_legend_key = Some(show_legend_key))
            .or_insert(ChartDataLabelsEdit {
                show_value: None,
                show_category: None,
                show_series_name: None,
                show_percent: None,
                show_leader_lines: None,
                show_bubble_size: None,
                show_legend_key: Some(show_legend_key),
                position: None,
                number_format: None,
                separator: None,
            });
        Ok(())
    }

    /// Queue a bounded edit to the first chart data-label position.
    /// Only the OOXML-defined position vocabulary is accepted.
    pub fn set_chart_data_labels_position(
        &mut self,
        chart_part: &str,
        position: &str,
    ) -> Result<(), String> {
        if self.loaded_workbook_path.is_none() {
            return Err("chart data-label edits require a loaded XLSX/XLSM workbook".to_string());
        }
        if !(chart_part.starts_with("xl/charts/") && chart_part.ends_with(".xml")) {
            return Err("chart_part must be an xl/charts/*.xml path".to_string());
        }
        let position = position.trim().to_string();
        if !matches!(
            position.as_str(),
            "bestFit" | "b" | "ctr" | "inBase" | "inEnd" | "l" | "outEnd" | "r" | "t"
        ) {
            return Err(
                "chart data-label position must be one of bestFit, b, ctr, inBase, inEnd, l, outEnd, r, t"
                    .to_string(),
            );
        }
        self.chart_data_labels_edits
            .entry(chart_part.to_string())
            .and_modify(|edit| edit.position = Some(position.clone()))
            .or_insert(ChartDataLabelsEdit {
                show_value: None,
                show_category: None,
                show_series_name: None,
                show_percent: None,
                show_leader_lines: None,
                show_bubble_size: None,
                show_legend_key: None,
                position: Some(position),
                number_format: None,
                separator: None,
            });
        Ok(())
    }

    /// Queue a bounded edit to the first chart data-label number format.
    pub fn set_chart_data_labels_number_format(
        &mut self,
        chart_part: &str,
        number_format: &str,
    ) -> Result<(), String> {
        if self.loaded_workbook_path.is_none() {
            return Err("chart data-label edits require a loaded XLSX/XLSM workbook".to_string());
        }
        if !(chart_part.starts_with("xl/charts/") && chart_part.ends_with(".xml")) {
            return Err("chart_part must be an xl/charts/*.xml path".to_string());
        }
        let number_format = number_format.trim().to_string();
        if number_format.is_empty()
            || number_format.len() > 4096
            || number_format.chars().any(|c| c.is_control())
        {
            return Err(
                "chart data-label number format must be 1..=4096 bytes without control characters"
                    .to_string(),
            );
        }
        self.chart_data_labels_edits
            .entry(chart_part.to_string())
            .and_modify(|edit| edit.number_format = Some(number_format.clone()))
            .or_insert(ChartDataLabelsEdit {
                show_value: None,
                show_category: None,
                show_series_name: None,
                show_percent: None,
                show_leader_lines: None,
                show_bubble_size: None,
                show_legend_key: None,
                position: None,
                number_format: Some(number_format),
                separator: None,
            });
        Ok(())
    }

    /// Queue a bounded edit to the first chart data-label separator.
    pub fn set_chart_data_labels_separator(
        &mut self,
        chart_part: &str,
        separator: &str,
    ) -> Result<(), String> {
        if self.loaded_workbook_path.is_none() {
            return Err("chart data-label edits require a loaded XLSX/XLSM workbook".to_string());
        }
        if !(chart_part.starts_with("xl/charts/") && chart_part.ends_with(".xml")) {
            return Err("chart_part must be an xl/charts/*.xml path".to_string());
        }
        if separator.is_empty()
            || separator.len() > 1024
            || separator.chars().any(|c| c.is_control())
        {
            return Err(
                "chart data-label separator must be 1..=1024 bytes without control characters"
                    .to_string(),
            );
        }
        let separator = separator.to_string();
        self.chart_data_labels_edits
            .entry(chart_part.to_string())
            .and_modify(|edit| edit.separator = Some(separator.clone()))
            .or_insert(ChartDataLabelsEdit {
                show_value: None,
                show_category: None,
                show_series_name: None,
                show_percent: None,
                show_leader_lines: None,
                show_bubble_size: None,
                show_legend_key: None,
                position: None,
                number_format: None,
                separator: Some(separator),
            });
        Ok(())
    }

    /// Queue a bounded edit to an existing worksheet-backed Pivot cache source.
    /// The cache records and PivotTable layout are intentionally left opaque.
    pub fn set_pivot_worksheet_source(
        &mut self,
        cache_part: &str,
        sheet: Option<&str>,
        reference: Option<&str>,
    ) -> Result<(), String> {
        if self.loaded_workbook_path.is_none() {
            return Err("Pivot source edits require a loaded XLSX/XLSM workbook".to_string());
        }
        if !(cache_part.starts_with("xl/pivotCache/") && cache_part.ends_with(".xml")) {
            return Err("cache_part must be an xl/pivotCache/*.xml path".to_string());
        }
        if sheet.is_none() && reference.is_none() {
            return Err("at least one Pivot worksheet source field is required".to_string());
        }
        if let Some(sheet) = sheet {
            if sheet.trim().is_empty() || sheet.len() > 31 {
                return Err("Pivot worksheet source sheet must be 1..=31 bytes".to_string());
            }
            if sheet.chars().any(|c| c.is_control()) {
                return Err("Pivot worksheet source sheet contains a control character".to_string());
            }
            if !self.sheets.contains_key(&sheet.to_lowercase()) {
                return Err(format!(
                    "Pivot worksheet source sheet '{}' not found",
                    sheet
                ));
            }
        }
        if let Some(reference) = reference
            && (reference.is_empty()
                || reference.len() > 16 * 1024
                || reference.chars().any(|c| c.is_control())
                || parse_range_addr(reference).is_none())
        {
            return Err("Pivot worksheet source ref must be a valid A1 range".to_string());
        }
        self.pivot_source_edits.insert(
            cache_part.to_string(),
            PivotWorksheetSourceEdit {
                sheet: sheet.map(ToOwned::to_owned),
                reference: reference.map(ToOwned::to_owned),
                refresh_on_load: None,
                field_captions: HashMap::new(),
            },
        );
        Ok(())
    }

    /// Queue a bounded edit to the existing Pivot cache refresh policy.
    /// This only changes the OOXML `refreshOnLoad` flag; it never fetches an
    /// external source or recalculates cache records in the headless runtime.
    pub fn set_pivot_cache_refresh_on_load(
        &mut self,
        cache_part: &str,
        enabled: bool,
    ) -> Result<(), String> {
        if self.loaded_workbook_path.is_none() {
            return Err("Pivot cache edits require a loaded XLSX/XLSM workbook".to_string());
        }
        if !(cache_part.starts_with("xl/pivotCache/") && cache_part.ends_with(".xml")) {
            return Err("cache_part must be an xl/pivotCache/*.xml path".to_string());
        }
        let edit = self
            .pivot_source_edits
            .entry(cache_part.to_string())
            .or_insert_with(|| PivotWorksheetSourceEdit {
                sheet: None,
                reference: None,
                refresh_on_load: None,
                field_captions: HashMap::new(),
            });
        edit.refresh_on_load = Some(enabled);
        Ok(())
    }

    /// Queue a bounded update to one existing Pivot cache field caption.
    /// Records and PivotTable layout are left unchanged.
    pub fn set_pivot_cache_field_caption(
        &mut self,
        cache_part: &str,
        field_index: usize,
        caption: &str,
    ) -> Result<(), String> {
        if self.loaded_workbook_path.is_none() {
            return Err("Pivot cache edits require a loaded XLSX/XLSM workbook".to_string());
        }
        if !(cache_part.starts_with("xl/pivotCache/") && cache_part.ends_with(".xml")) {
            return Err("cache_part must be an xl/pivotCache/*.xml path".to_string());
        }
        if caption.is_empty()
            || caption.len() > 16 * 1024
            || caption.chars().any(|c| c.is_control())
        {
            return Err(
                "Pivot cache field caption must be 1..=16KiB and contain no control characters"
                    .to_string(),
            );
        }
        let edit = self
            .pivot_source_edits
            .entry(cache_part.to_string())
            .or_insert_with(|| PivotWorksheetSourceEdit {
                sheet: None,
                reference: None,
                refresh_on_load: None,
                field_captions: HashMap::new(),
            });
        edit.field_captions.insert(field_index, caption.to_string());
        Ok(())
    }

    /// Queue a bounded edit to an existing two-cell drawing anchor. Cell
    /// coordinates are 1-based, matching the rest of the public worksheet
    /// API. One-cell anchors and unsupported drawing shapes are rejected at
    /// save time rather than silently changing a different geometry model.
    pub fn set_drawing_anchor(
        &mut self,
        drawing_part: &str,
        anchor_index: usize,
        from_row: u32,
        from_col: u32,
        to_row: u32,
        to_col: u32,
    ) -> Result<(), String> {
        if self.loaded_workbook_path.is_none() {
            return Err("drawing anchor edits require a loaded XLSX/XLSM workbook".to_string());
        }
        if !(drawing_part.starts_with("xl/drawings/") && drawing_part.ends_with(".xml"))
            || drawing_part.contains("/_rels/")
        {
            return Err("drawing_part must be an xl/drawings/*.xml path".to_string());
        }
        if from_row == 0 || from_col == 0 || to_row == 0 || to_col == 0 {
            return Err("drawing anchor cells must be 1-based and non-zero".to_string());
        }
        if to_row < from_row || to_col < from_col {
            return Err("drawing anchor end cell must not precede start cell".to_string());
        }
        self.drawing_anchor_edits
            .entry(drawing_part.to_string())
            .or_default()
            .insert(
                anchor_index,
                DrawingAnchorEdit {
                    from_row,
                    from_col,
                    to_row,
                    to_col,
                },
            );
        Ok(())
    }

    /// Queue a bounded edit to the non-visual shape name of an existing
    /// drawing anchor. Geometry, shape content, and relationships remain
    /// unchanged.
    pub fn set_drawing_shape_name(
        &mut self,
        drawing_part: &str,
        anchor_index: usize,
        name: &str,
    ) -> Result<(), String> {
        if self.loaded_workbook_path.is_none() {
            return Err("drawing shape edits require a loaded XLSX/XLSM workbook".to_string());
        }
        if !(drawing_part.starts_with("xl/drawings/") && drawing_part.ends_with(".xml"))
            || drawing_part.contains("/_rels/")
        {
            return Err("drawing_part must be an xl/drawings/*.xml path".to_string());
        }
        if name.is_empty() || name.len() > 16 * 1024 || name.chars().any(|c| c.is_control()) {
            return Err(
                "drawing shape name must be 1..=16KiB and contain no control characters"
                    .to_string(),
            );
        }
        self.drawing_shape_name_edits
            .entry(drawing_part.to_string())
            .or_default()
            .insert(anchor_index, name.to_string());
        Ok(())
    }

    /// Queue a bounded edit to an existing drawing anchor's alternative-text
    /// description. Geometry, shape content, and relationships remain
    /// unchanged.
    pub fn set_drawing_shape_description(
        &mut self,
        drawing_part: &str,
        anchor_index: usize,
        description: &str,
    ) -> Result<(), String> {
        if self.loaded_workbook_path.is_none() {
            return Err("drawing shape edits require a loaded XLSX/XLSM workbook".to_string());
        }
        if !(drawing_part.starts_with("xl/drawings/") && drawing_part.ends_with(".xml"))
            || drawing_part.contains("/_rels/")
        {
            return Err("drawing_part must be an xl/drawings/*.xml path".to_string());
        }
        if description.len() > 16 * 1024 || description.chars().any(|c| c.is_control()) {
            return Err(
                "drawing shape description must be at most 16KiB and contain no control characters"
                    .to_string(),
            );
        }
        self.drawing_shape_description_edits
            .entry(drawing_part.to_string())
            .or_default()
            .insert(anchor_index, description.to_string());
        Ok(())
    }

    /// Queue a bounded edit to an existing drawing anchor's title metadata.
    pub fn set_drawing_shape_title(
        &mut self,
        drawing_part: &str,
        anchor_index: usize,
        title: &str,
    ) -> Result<(), String> {
        if self.loaded_workbook_path.is_none() {
            return Err("drawing shape edits require a loaded XLSX/XLSM workbook".to_string());
        }
        if !(drawing_part.starts_with("xl/drawings/") && drawing_part.ends_with(".xml"))
            || drawing_part.contains("/_rels/")
        {
            return Err("drawing_part must be an xl/drawings/*.xml path".to_string());
        }
        if title.len() > 16 * 1024 || title.chars().any(|c| c.is_control()) {
            return Err(
                "drawing shape title must be at most 16KiB and contain no control characters"
                    .to_string(),
            );
        }
        self.drawing_shape_title_edits
            .entry(drawing_part.to_string())
            .or_default()
            .insert(anchor_index, title.to_string());
        Ok(())
    }

    /// Queue a bounded edit to the first text run of an existing drawing
    /// shape. The text body and its surrounding DrawingML are preserved; a
    /// missing text run is rejected rather than guessed into existence.
    pub fn set_drawing_shape_text(
        &mut self,
        drawing_part: &str,
        anchor_index: usize,
        text: &str,
    ) -> Result<(), String> {
        if self.loaded_workbook_path.is_none() {
            return Err("drawing shape edits require a loaded XLSX/XLSM workbook".to_string());
        }
        if !(drawing_part.starts_with("xl/drawings/") && drawing_part.ends_with(".xml"))
            || drawing_part.contains("/_rels/")
        {
            return Err("drawing_part must be an xl/drawings/*.xml path".to_string());
        }
        if text.len() > 16 * 1024 || text.chars().any(|c| c.is_control()) {
            return Err(
                "drawing shape text must be at most 16KiB and contain no control characters"
                    .to_string(),
            );
        }
        self.drawing_shape_text_edits
            .entry(drawing_part.to_string())
            .or_default()
            .insert(anchor_index, text.to_string());
        Ok(())
    }

    /// Queue a bounded edit to an existing DrawingML text run in a shape.
    /// The run index is zero-based within the selected anchor and missing
    /// runs are rejected by the save-time XML rewriter rather than guessed.
    pub fn set_drawing_shape_text_run(
        &mut self,
        drawing_part: &str,
        anchor_index: usize,
        run_index: usize,
        text: &str,
    ) -> Result<(), String> {
        if self.loaded_workbook_path.is_none() {
            return Err("drawing shape edits require a loaded XLSX/XLSM workbook".to_string());
        }
        if !(drawing_part.starts_with("xl/drawings/") && drawing_part.ends_with(".xml"))
            || drawing_part.contains("/_rels/")
        {
            return Err("drawing_part must be an xl/drawings/*.xml path".to_string());
        }
        if text.len() > 16 * 1024 || text.chars().any(|c| c.is_control()) {
            return Err(
                "drawing shape text must be at most 16KiB and contain no control characters"
                    .to_string(),
            );
        }
        self.drawing_shape_text_run_edits
            .entry(drawing_part.to_string())
            .or_default()
            .insert((anchor_index, run_index), text.to_string());
        Ok(())
    }

    /// Queue a bounded edit to an existing drawing anchor's hidden metadata.
    pub fn set_drawing_shape_hidden(
        &mut self,
        drawing_part: &str,
        anchor_index: usize,
        hidden: bool,
    ) -> Result<(), String> {
        if self.loaded_workbook_path.is_none() {
            return Err("drawing shape edits require a loaded XLSX/XLSM workbook".to_string());
        }
        if !(drawing_part.starts_with("xl/drawings/") && drawing_part.ends_with(".xml"))
            || drawing_part.contains("/_rels/")
        {
            return Err("drawing_part must be an xl/drawings/*.xml path".to_string());
        }
        self.drawing_shape_hidden_edits
            .entry(drawing_part.to_string())
            .or_default()
            .insert(anchor_index, hidden);
        Ok(())
    }

    /// Queue a bounded update to an existing drawing shape's rotation.
    /// Rotation is expressed in integer degrees in the inclusive range
    /// `0..=359`; the writer converts it to DrawingML's 1/60000-degree unit.
    /// Only an existing `<a:xfrm rot=...>` is changed, so geometry is never
    /// guessed or synthesized.
    pub fn set_drawing_shape_rotation(
        &mut self,
        drawing_part: &str,
        anchor_index: usize,
        degrees: i32,
    ) -> Result<(), String> {
        if self.loaded_workbook_path.is_none() {
            return Err("drawing shape edits require a loaded XLSX/XLSM workbook".to_string());
        }
        if !(drawing_part.starts_with("xl/drawings/") && drawing_part.ends_with(".xml"))
            || drawing_part.contains("/_rels/")
        {
            return Err("drawing_part must be an xl/drawings/*.xml path".to_string());
        }
        if !(0..=359).contains(&degrees) {
            return Err("drawing shape rotation must be an integer in 0..=359 degrees".to_string());
        }
        self.drawing_shape_rotation_edits
            .entry(drawing_part.to_string())
            .or_default()
            .insert(anchor_index, degrees);
        Ok(())
    }

    /// Queue a bounded update to an existing drawing shape's horizontal or
    /// vertical flip state. At least one component must be supplied.
    pub fn set_drawing_shape_flip(
        &mut self,
        drawing_part: &str,
        anchor_index: usize,
        flip_horizontal: Option<bool>,
        flip_vertical: Option<bool>,
    ) -> Result<(), String> {
        if self.loaded_workbook_path.is_none() {
            return Err("drawing shape edits require a loaded XLSX/XLSM workbook".to_string());
        }
        if !(drawing_part.starts_with("xl/drawings/") && drawing_part.ends_with(".xml"))
            || drawing_part.contains("/_rels/")
        {
            return Err("drawing_part must be an xl/drawings/*.xml path".to_string());
        }
        if flip_horizontal.is_none() && flip_vertical.is_none() {
            return Err("at least one drawing shape flip value is required".to_string());
        }
        self.drawing_shape_flip_edits
            .entry(drawing_part.to_string())
            .or_default()
            .insert(anchor_index, (flip_horizontal, flip_vertical));
        Ok(())
    }

    /// Queue a bounded update to an existing drawing shape's solid RGB fill.
    /// The accepted value is six-digit RGB or eight-digit ARGB hex.
    pub fn set_drawing_shape_fill(
        &mut self,
        drawing_part: &str,
        anchor_index: usize,
        color: &str,
    ) -> Result<(), String> {
        if self.loaded_workbook_path.is_none() {
            return Err("drawing shape edits require a loaded XLSX/XLSM workbook".to_string());
        }
        if !(drawing_part.starts_with("xl/drawings/") && drawing_part.ends_with(".xml"))
            || drawing_part.contains("/_rels/")
        {
            return Err("drawing_part must be an xl/drawings/*.xml path".to_string());
        }
        let color = color.strip_prefix('#').unwrap_or(color);
        if !(color.len() == 6 || color.len() == 8)
            || !color.bytes().all(|byte| byte.is_ascii_hexdigit())
        {
            return Err(
                "drawing shape fill must be a 6-digit RGB or 8-digit ARGB hex string".to_string(),
            );
        }
        let color = if color.len() == 6 {
            format!("FF{color}")
        } else {
            color.to_ascii_uppercase()
        };
        self.drawing_shape_fill_edits
            .entry(drawing_part.to_string())
            .or_default()
            .insert(anchor_index, color);
        Ok(())
    }

    /// Queue a bounded update to an existing drawing shape's line solid RGB
    /// color. The shape must already contain an `<a:ln>` and solid fill.
    pub fn set_drawing_shape_line_color(
        &mut self,
        drawing_part: &str,
        anchor_index: usize,
        color: &str,
    ) -> Result<(), String> {
        if self.loaded_workbook_path.is_none() {
            return Err("drawing shape edits require a loaded XLSX/XLSM workbook".to_string());
        }
        if !(drawing_part.starts_with("xl/drawings/") && drawing_part.ends_with(".xml"))
            || drawing_part.contains("/_rels/")
        {
            return Err("drawing_part must be an xl/drawings/*.xml path".to_string());
        }
        let color = color.strip_prefix('#').unwrap_or(color);
        if !(color.len() == 6 || color.len() == 8)
            || !color.bytes().all(|byte| byte.is_ascii_hexdigit())
        {
            return Err(
                "drawing shape line color must be a 6-digit RGB or 8-digit ARGB hex string"
                    .to_string(),
            );
        }
        let color = if color.len() == 6 {
            format!("FF{color}")
        } else {
            color.to_ascii_uppercase()
        };
        self.drawing_shape_line_edits
            .entry(drawing_part.to_string())
            .or_default()
            .insert(anchor_index, color);
        Ok(())
    }

    /// Queue a bounded update to an existing drawing shape's line width in
    /// points. The accepted range is 0 through 1584 points.
    pub fn set_drawing_shape_line_width(
        &mut self,
        drawing_part: &str,
        anchor_index: usize,
        width_points: f64,
    ) -> Result<(), String> {
        if self.loaded_workbook_path.is_none() {
            return Err("drawing shape edits require a loaded XLSX/XLSM workbook".to_string());
        }
        if !(drawing_part.starts_with("xl/drawings/") && drawing_part.ends_with(".xml"))
            || drawing_part.contains("/_rels/")
        {
            return Err("drawing_part must be an xl/drawings/*.xml path".to_string());
        }
        if !width_points.is_finite() || !(0.0..=1584.0).contains(&width_points) {
            return Err(
                "drawing shape line width must be finite and in 0..=1584 points".to_string(),
            );
        }
        let width_emu = (width_points * 12_700.0).round() as u32;
        self.drawing_shape_line_width_edits
            .entry(drawing_part.to_string())
            .or_default()
            .insert(anchor_index, width_emu);
        Ok(())
    }

    /// Queue a bounded update to an existing drawing shape's preset line dash.
    /// Only DrawingML `ST_PresetLineDashVal` values are accepted.
    pub fn set_drawing_shape_line_dash(
        &mut self,
        drawing_part: &str,
        anchor_index: usize,
        dash: &str,
    ) -> Result<(), String> {
        if self.loaded_workbook_path.is_none() {
            return Err("drawing shape edits require a loaded XLSX/XLSM workbook".to_string());
        }
        if !(drawing_part.starts_with("xl/drawings/") && drawing_part.ends_with(".xml"))
            || drawing_part.contains("/_rels/")
        {
            return Err("drawing_part must be an xl/drawings/*.xml path".to_string());
        }
        let dash = dash.trim();
        const ALLOWED: &[&str] = &[
            "solid",
            "dot",
            "dash",
            "lgDash",
            "dashDot",
            "lgDashDot",
            "lgDashDotDot",
            "sysDash",
            "sysDot",
            "sysDashDot",
            "sysDashDotDot",
        ];
        let Some(value) = ALLOWED
            .iter()
            .find(|candidate| candidate.eq_ignore_ascii_case(dash))
        else {
            return Err("drawing shape line dash is not a valid DrawingML preset dash".to_string());
        };
        self.drawing_shape_line_dash_edits
            .entry(drawing_part.to_string())
            .or_default()
            .insert(anchor_index, (*value).to_string());
        Ok(())
    }

    /// Queue a bounded update to an existing DrawingML preset geometry.
    /// Custom geometry and absent `<a:prstGeom>` elements are rejected.
    pub fn set_drawing_shape_geometry(
        &mut self,
        drawing_part: &str,
        anchor_index: usize,
        preset: &str,
    ) -> Result<(), String> {
        if self.loaded_workbook_path.is_none() {
            return Err("drawing shape edits require a loaded XLSX/XLSM workbook".to_string());
        }
        if !(drawing_part.starts_with("xl/drawings/") && drawing_part.ends_with(".xml"))
            || drawing_part.contains("/_rels/")
        {
            return Err("drawing_part must be an xl/drawings/*.xml path".to_string());
        }
        let preset = preset.trim();
        const ALLOWED: &[&str] = &[
            "accentBorderCallout1",
            "accentBorderCallout2",
            "accentBorderCallout3",
            "accentCallout1",
            "accentCallout2",
            "accentCallout3",
            "actionButtonBackPrevious",
            "actionButtonBeginning",
            "actionButtonBlank",
            "actionButtonDocument",
            "actionButtonEnd",
            "actionButtonForwardNext",
            "actionButtonHelp",
            "actionButtonHome",
            "actionButtonInformation",
            "actionButtonMovie",
            "actionButtonReturn",
            "actionButtonSound",
            "arc",
            "bevel",
            "blockArc",
            "bracePair",
            "bracketPair",
            "can",
            "chartPlus",
            "chartStar",
            "chartX",
            "chevron",
            "chord",
            "cloud",
            "cloudCallout",
            "corner",
            "cornerTabs",
            "cube",
            "curvedDownArrow",
            "curvedLeftArrow",
            "curvedRightArrow",
            "curvedUpArrow",
            "decagon",
            "diagStripe",
            "diamond",
            "donut",
            "doubleWave",
            "downArrow",
            "downArrowCallout",
            "ellipse",
            "ellipseRibbon",
            "ellipseRibbon2",
            "flowChartAlternateProcess",
            "flowChartDecision",
            "flowChartDocument",
            "flowChartInputOutput",
            "flowChartMagneticDisk",
            "flowChartMultidocument",
            "flowChartOffpageConnector",
            "flowChartOnlineStorage",
            "flowChartPredefinedProcess",
            "flowChartPreparation",
            "flowChartProcess",
            "flowChartPunchedCard",
            "flowChartPunchedTape",
            "flowChartSort",
            "flowChartSummingJunction",
            "flowChartTerminator",
            "foldedCorner",
            "frame",
            "funnel",
            "gear6",
            "gear9",
            "halfFrame",
            "heart",
            "heptagon",
            "hexagon",
            "homePlate",
            "horizontalScroll",
            "irregularSeal1",
            "irregularSeal2",
            "leftArrow",
            "leftArrowCallout",
            "leftBrace",
            "leftBracket",
            "leftRightArrow",
            "leftRightArrowCallout",
            "leftRightUpArrow",
            "leftUpArrow",
            "lightningBolt",
            "line",
            "lineInv",
            "mathDivide",
            "mathEqual",
            "mathMinus",
            "mathMultiply",
            "mathNotEqual",
            "mathPlus",
            "moon",
            "nonIsoscelesTrapezoid",
            "notchedRightArrow",
            "noSmoking",
            "octagon",
            "parallelogram",
            "pentagon",
            "pie",
            "pieWedge",
            "plaque",
            "plus",
            "quadArrow",
            "quadArrowCallout",
            "rect",
            "ribbon",
            "ribbon2",
            "rightArrow",
            "rightArrowCallout",
            "rightBrace",
            "rightBracket",
            "rightTriangle",
            "round1Rect",
            "round2DiagRect",
            "round2SameRect",
            "roundRect",
            "rtTriangle",
            "snip1Rect",
            "snip2DiagRect",
            "snip2SameRect",
            "snipRoundRect",
            "squareTabs",
            "star10",
            "star12",
            "star16",
            "star24",
            "star32",
            "star4",
            "star5",
            "star6",
            "star7",
            "star8",
            "stripedRightArrow",
            "sun",
            "swooshArrow",
            "teardrop",
            "trapezoid",
            "triangle",
            "upArrow",
            "upArrowCallout",
            "upDownArrow",
            "upDownArrowCallout",
            "uturnArrow",
            "verticalScroll",
            "wave",
            "wedgeEllipseCallout",
            "wedgeRectCallout",
            "wedgeRoundRectCallout",
            "whisker",
            "wedgeRoundRectCallout",
        ];
        let Some(value) = ALLOWED
            .iter()
            .find(|candidate| candidate.eq_ignore_ascii_case(preset))
        else {
            return Err("drawing shape geometry is not a supported preset".to_string());
        };
        self.drawing_shape_geometry_edits
            .entry(drawing_part.to_string())
            .or_default()
            .insert(anchor_index, (*value).to_string());
        Ok(())
    }
}
