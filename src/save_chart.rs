//! Chart XML creation and rewriting.

use super::*;

/// Rewrites sheet-qualified references in chart `<c:f>` formula elements while
/// leaving every other chart XML byte untouched. An unparseable formula is
/// rejected rather than text-spliced heuristically.
pub(super) fn rewrite_chart_sheet_refs(
    xml: &str,
    renames: &std::collections::HashMap<String, String>,
) -> Result<String, String> {
    if renames.is_empty() {
        return Ok(xml.to_string());
    }
    let mut out = String::with_capacity(xml.len());
    let mut cursor = 0;
    while let Some(open_rel) = xml[cursor..].find("<c:f>") {
        let open = cursor + open_rel;
        out.push_str(&xml[cursor..open + "<c:f>".len()]);
        let content_start = open + "<c:f>".len();
        let close_rel = xml[content_start..]
            .find("</c:f>")
            .ok_or_else(|| "chart formula element is unterminated".to_string())?;
        let close = content_start + close_rel;
        let mut formula = xml[content_start..close].to_string();
        for (old_key, new_name) in renames {
            if let Some(rewritten) =
                crate::formula::rename_sheet_references(&format!("={formula}"), old_key, new_name)?
            {
                formula = rewritten;
            }
        }
        out.push_str(&formula);
        out.push_str("</c:f>");
        cursor = close + "</c:f>".len();
    }
    out.push_str(&xml[cursor..]);
    Ok(out)
}

pub(super) fn render_chart_title(text: &str) -> String {
    format!(
        "<c:title><c:tx><c:rich><a:bodyPr/><a:p><a:pPr><a:defRPr/></a:pPr><a:r><a:t>{}</a:t></a:r></a:p></c:rich></c:tx></c:title>",
        xml_escape(text)
    )
}

pub(super) fn chart_cache_value(value: &Variant) -> String {
    match value {
        Variant::Integer(value) => value.to_string(),
        Variant::Float(value) => value.to_string(),
        Variant::Str(value) => value.clone().into(),
        Variant::Boolean(value) => value.to_string(),
        Variant::Date(value) => value.to_string(),
        Variant::Error(value) => value.as_str().to_string(),
        Variant::Empty | Variant::Null => String::new(),
        Variant::Array(_) | Variant::VbaArray(_) | Variant::Record(_) => String::new(),
    }
}

pub(super) fn chart_numeric_cache_value(value: &Variant) -> String {
    match value {
        Variant::Integer(value) => value.to_string(),
        Variant::Float(value) => value.to_string(),
        Variant::Boolean(value) => if *value { "1" } else { "0" }.to_string(),
        Variant::Date(value) => value.to_string(),
        Variant::Str(_)
        | Variant::Error(_)
        | Variant::Empty
        | Variant::Null
        | Variant::Array(_)
        | Variant::VbaArray(_)
        | Variant::Record(_) => String::new(),
    }
}

pub(super) fn render_chart_cache(values: &[Variant], numeric: bool) -> String {
    let points = values
        .iter()
        .enumerate()
        .filter_map(|(index, value)| {
            let rendered = if numeric {
                chart_numeric_cache_value(value)
            } else {
                chart_cache_value(value)
            };
            // Excel omits a point for a blank (or, in a number cache, non-numeric)
            // cell; an empty `<c:v/>` in a numCache makes Excel repair the file.
            if rendered.is_empty() {
                return None;
            }
            Some(format!(
                "<c:pt idx=\"{index}\"><c:v>{}</c:v></c:pt>",
                xml_escape(&rendered)
            ))
        })
        .collect::<String>();
    let body = format!("<c:ptCount val=\"{}\"/>{points}", values.len());
    if numeric {
        format!("<c:numCache><c:formatCode>General</c:formatCode>{body}</c:numCache>")
    } else {
        format!("<c:strCache>{body}</c:strCache>")
    }
}

pub(super) fn render_chart_reference(formula: &str, values: &[Variant], numeric: bool) -> String {
    let cache = render_chart_cache(values, numeric);
    if numeric {
        format!(
            "<c:numRef><c:f>{}</c:f>{cache}</c:numRef>",
            xml_escape(formula)
        )
    } else {
        format!(
            "<c:strRef><c:f>{}</c:f>{cache}</c:strRef>",
            xml_escape(formula)
        )
    }
}

pub(super) fn render_created_chart_xml(chart: &vm::ChartCreation, chart_index: usize) -> String {
    let title = chart
        .title
        .as_deref()
        .map(render_chart_title)
        .unwrap_or_else(|| "<c:autoTitleDeleted val=\"1\"/>".to_string());
    let kind = chart.chart_type.as_str();
    let options = &chart.options;
    let scatter = kind == "scatter" || kind == "bubble";

    let series: Vec<PlotSeries> = std::iter::once(PlotSeries {
        categories: &chart.categories,
        values: &chart.values,
        name: chart.first_title.as_deref(),
        sizes: &chart.first_sizes,
        category_cache: &chart.category_cache,
        value_cache: &chart.value_cache,
        size_cache: &chart.first_size_cache,
        style: &chart.first_style,
    })
    .chain(chart.additional_series.iter().map(|extra| PlotSeries {
        categories: &extra.categories,
        values: &extra.values,
        name: extra.title.as_deref(),
        sizes: &extra.sizes,
        category_cache: &extra.category_cache,
        value_cache: &extra.value_cache,
        size_cache: &extra.size_cache,
        style: &extra.style,
    }))
    .collect();

    // Series grouped into the plot elements that draw them: (type, second
    // axis, series), the main type first.
    let mut plots: Vec<Plot<'_, '_>> = vec![(kind, false, Vec::new())];
    for (index, item) in series.iter().enumerate() {
        let own = item.style.kind.as_deref().unwrap_or(kind);
        let secondary = item.style.secondary;
        match plots
            .iter_mut()
            .find(|(k, s, _)| *k == own && *s == secondary)
        {
            Some((_, _, list)) => list.push((index, item)),
            None => plots.push((own, secondary, vec![(index, item)])),
        }
    }
    plots.retain(|(_, _, list)| !list.is_empty());

    let category_axis_id = 10_000 + chart_index * 2;
    let value_axis_id = category_axis_id + 1;
    let second_category_id = 100_000 + chart_index * 2;
    let second_value_id = second_category_id + 1;
    // A surface chart and a 3-D line chart draw along a third, series axis.
    let series_axis_id = 500_000 + chart_index;

    let plot_xml: String = plots
        .iter()
        .map(|(plot_kind, secondary, list)| {
            let body: String = list
                .iter()
                .map(|(index, item)| render_series(plot_kind, *index, item))
                .collect();
            let (cat, val) = if *secondary {
                (second_category_id, second_value_id)
            } else {
                (category_axis_id, value_axis_id)
            };
            let mut ids = format!("<c:axId val=\"{cat}\"/><c:axId val=\"{val}\"/>");
            if matches!(*plot_kind, "surface" | "line3d") {
                ids.push_str(&format!("<c:axId val=\"{series_axis_id}\"/>"));
            }
            render_plot(plot_kind, options, &body, &ids)
        })
        .collect();

    let scaling = |style: &vm::AxisStyle| {
        let max = style
            .max
            .map(|v| format!("<c:max val=\"{v}\"/>"))
            .unwrap_or_default();
        let min = style
            .min
            .map(|v| format!("<c:min val=\"{v}\"/>"))
            .unwrap_or_default();
        format!("<c:scaling><c:orientation val=\"minMax\"/>{max}{min}</c:scaling>")
    };
    let axis = |tag: &str,
                id: usize,
                cross: usize,
                position: &str,
                title: Option<&str>,
                style: &vm::AxisStyle,
                gridlines: bool,
                crosses: &str| {
        let title = title.map(render_chart_title).unwrap_or_default();
        let gridlines = if gridlines && !style.hide_gridlines {
            "<c:majorGridlines/>"
        } else {
            ""
        };
        let format = style
            .number_format
            .as_deref()
            .map(|code| {
                format!(
                    "<c:numFmt formatCode=\"{}\" sourceLinked=\"0\"/>",
                    xml_escape(code)
                )
            })
            .unwrap_or_default();
        let deleted = u8::from(style.hidden);
        format!(
            "<c:{tag}><c:axId val=\"{id}\"/>{}<c:delete val=\"{deleted}\"/><c:axPos val=\"{position}\"/>{gridlines}{title}{format}<c:tickLblPos val=\"nextTo\"/><c:crossAx val=\"{cross}\"/><c:crosses val=\"{crosses}\"/></c:{tag}>",
            scaling(style)
        )
    };
    let axes = if matches!(kind, "pie" | "doughnut" | "pie3d" | "ofpie") {
        String::new()
    } else {
        let (x_position, y_position) = if options.horizontal {
            ("l", "b")
        } else {
            ("b", "l")
        };
        let mut axes = axis(
            if scatter { "valAx" } else { "catAx" },
            category_axis_id,
            value_axis_id,
            x_position,
            options.x_title.as_deref(),
            &options.x_axis,
            false,
            "autoZero",
        ) + &axis(
            "valAx",
            value_axis_id,
            category_axis_id,
            y_position,
            options.y_title.as_deref(),
            &options.y_axis,
            true,
            "autoZero",
        );
        if plots.iter().any(|(_, secondary, _)| *secondary) {
            let hidden = vm::AxisStyle {
                hidden: true,
                ..Default::default()
            };
            axes += &axis(
                "catAx",
                second_category_id,
                second_value_id,
                "b",
                None,
                &hidden,
                false,
                "autoZero",
            );
            axes += &axis(
                "valAx",
                second_value_id,
                second_category_id,
                "r",
                None,
                &vm::AxisStyle::default(),
                false,
                "max",
            );
        }
        if matches!(kind, "surface" | "line3d") {
            axes += &format!(
                "<c:serAx><c:axId val=\"{series_axis_id}\"/><c:scaling><c:orientation val=\"minMax\"/></c:scaling><c:delete val=\"0\"/><c:axPos val=\"b\"/><c:crossAx val=\"{value_axis_id}\"/></c:serAx>"
            );
        }
        axes
    };
    let view_3d = match kind {
        "bar3d" | "line3d" | "area3d" => {
            "<c:view3D><c:rotX val=\"15\"/><c:rotY val=\"20\"/><c:rAngAx val=\"1\"/></c:view3D>"
        }
        "pie3d" => "<c:view3D><c:rotX val=\"30\"/><c:rotY val=\"0\"/></c:view3D>",
        _ => "",
    };
    let legend = options
        .legend
        .as_deref()
        .map(|position| {
            format!("<c:legend><c:legendPos val=\"{position}\"/><c:overlay val=\"0\"/></c:legend>")
        })
        .unwrap_or_default();
    format!(
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><c:chartSpace xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"><c:chart>{title}{view_3d}<c:plotArea><c:layout/>{plot_xml}{axes}</c:plotArea>{legend}<c:plotVisOnly val=\"1\"/><c:dispBlanksAs val=\"gap\"/></c:chart></c:chartSpace>"
    )
}

/// (chart type, on the second axis, series with their index).
type Plot<'a, 'b> = (&'a str, bool, Vec<(usize, &'b PlotSeries<'a>)>);

struct PlotSeries<'a> {
    categories: &'a str,
    values: &'a str,
    name: Option<&'a str>,
    sizes: &'a str,
    category_cache: &'a [Variant],
    value_cache: &'a [Variant],
    size_cache: &'a [Variant],
    style: &'a vm::SeriesStyle,
}

/// One `<c:ser>`; child order follows each chart type's schema.
fn render_series(kind: &str, index: usize, item: &PlotSeries<'_>) -> String {
    let series_name = match item.name {
        Some(text) if text.starts_with('=') => format!(
            "<c:tx><c:strRef><c:f>{}</c:f></c:strRef></c:tx>",
            xml_escape(&text[1..])
        ),
        Some(text) => format!("<c:tx><c:v>{}</c:v></c:tx>", xml_escape(text)),
        None => "<c:tx><c:v>Series 1</c:v></c:tx>".to_string(),
    };
    let style = item.style;
    // Literal colors: a workbook created here has no theme part.
    let auto = ["4472C4", "ED7D31", "A5A5A5", "FFC000", "5B9BD5", "70AD47"][index % 6];
    let solid = |color: &str| format!("<a:solidFill><a:srgbClr val=\"{color}\"/></a:solidFill>");
    let width = style.line_width.map(|w| format!(" w=\"{w}\""));
    let line = |default: &str| match (&style.line, &width) {
        (None, None) => default.to_string(),
        (color, width) => format!(
            "<a:ln{}>{}</a:ln>",
            width.as_deref().unwrap_or_default(),
            solid(color.as_deref().unwrap_or(auto))
        ),
    };
    let fill = solid(style.fill.as_deref().unwrap_or(auto));
    let pie = matches!(kind, "pie" | "doughnut" | "pie3d" | "ofpie");
    let shape = match kind {
        "bar" | "bar3d" | "area" | "area3d" | "bubble" | "surface" => {
            format!(
                "<c:spPr>{fill}{}</c:spPr>",
                line("<a:ln><a:noFill/></a:ln>")
            )
        }
        // Markers only, as openpyxl's default scatter chart looks in Excel.
        "scatter" | "stock" => format!("<c:spPr>{}</c:spPr>", line("<a:ln><a:noFill/></a:ln>")),
        "line" | "line3d" | "radar" => {
            let default = format!(
                "<a:ln w=\"28575\">{}</a:ln>",
                solid(style.fill.as_deref().unwrap_or(auto))
            );
            format!("<c:spPr>{}</c:spPr>", line(&default))
        }
        _ => match &style.fill {
            Some(_) => format!("<c:spPr>{fill}</c:spPr>"),
            None => String::new(),
        },
    };
    let marker = if matches!(kind, "line" | "line3d" | "scatter" | "radar" | "stock") {
        let symbol = style.marker.as_deref().unwrap_or(match kind {
            "scatter" => "circle",
            _ => "none",
        });
        match symbol {
            "none" => "<c:marker><c:symbol val=\"none\"/></c:marker>".to_string(),
            "auto" => String::new(),
            _ => {
                format!("<c:marker><c:symbol val=\"{symbol}\"/><c:spPr>{fill}</c:spPr></c:marker>")
            }
        }
    } else {
        String::new()
    };
    let invert = if matches!(kind, "bar" | "bar3d" | "bubble") {
        "<c:invertIfNegative val=\"0\"/>"
    } else {
        ""
    };
    let points: String = style
        .points
        .iter()
        .map(|(at, color)| {
            let invert = if invert.is_empty() {
                ""
            } else {
                "<c:invertIfNegative val=\"0\"/>"
            };
            format!(
                "<c:dPt><c:idx val=\"{at}\"/>{invert}<c:bubble3D val=\"0\"/><c:spPr>{}</c:spPr></c:dPt>",
                solid(color)
            )
        })
        .collect();
    let points = if kind == "surface" {
        String::new()
    } else {
        points
    };
    let trendline = match &style.trendline {
        Some(t) if !pie && !matches!(kind, "radar" | "surface" | "stock") => {
            let extra = match t.as_str() {
                "poly" => "<c:order val=\"2\"/>",
                "movingAvg" => "<c:period val=\"2\"/>",
                _ => "",
            };
            format!(
                "<c:trendline><c:trendlineType val=\"{t}\"/>{extra}<c:dispRSqr val=\"0\"/><c:dispEq val=\"0\"/></c:trendline>"
            )
        }
        _ => String::new(),
    };
    let value_ref = render_chart_reference(item.values, item.value_cache, true);
    let data = if matches!(kind, "scatter" | "bubble") {
        let x = if item.categories.is_empty() {
            String::new()
        } else {
            format!(
                "<c:xVal>{}</c:xVal>",
                render_chart_reference(item.categories, item.category_cache, true)
            )
        };
        let size = if kind == "bubble" && !item.sizes.is_empty() {
            format!(
                "<c:bubbleSize>{}</c:bubbleSize>",
                render_chart_reference(item.sizes, item.size_cache, true)
            )
        } else {
            String::new()
        };
        format!("{x}<c:yVal>{value_ref}</c:yVal>{size}")
    } else if item.categories.is_empty() {
        format!("<c:val>{value_ref}</c:val>")
    } else {
        format!(
            "<c:cat>{}</c:cat><c:val>{value_ref}</c:val>",
            render_chart_reference(item.categories, item.category_cache, false)
        )
    };
    let smooth = if style.smooth && matches!(kind, "line" | "line3d" | "scatter" | "stock") {
        "<c:smooth val=\"1\"/>"
    } else {
        ""
    };
    // `invertIfNegative` comes right after the shape for bar and bubble
    // series; markers only exist on the other types.
    format!(
        "<c:ser><c:idx val=\"{index}\"/><c:order val=\"{index}\"/>{series_name}{shape}{invert}{marker}{points}{trendline}{data}{smooth}</c:ser>"
    )
}

/// The plot element of one chart type around its series.
fn render_plot(kind: &str, options: &vm::ChartOptions, series: &str, ids: &str) -> String {
    let labels = options
        .labels
        .map(|l| {
            let flag = |on: bool| u8::from(on);
            format!(
                "<c:dLbls><c:showLegendKey val=\"0\"/><c:showVal val=\"{}\"/><c:showCatName val=\"{}\"/><c:showSerName val=\"{}\"/><c:showPercent val=\"{}\"/><c:showBubbleSize val=\"0\"/></c:dLbls>",
                flag(l.value),
                flag(l.category),
                flag(l.series_name),
                flag(l.percent),
            )
        })
        .unwrap_or_default();
    let grouping = options.grouping.as_deref();
    let overlap = if grouping.is_some() { 100 } else { 0 };
    let direction = if options.horizontal { "bar" } else { "col" };
    let standard = grouping.unwrap_or("standard");
    match kind {
        "bar" => format!(
            "<c:barChart><c:barDir val=\"{direction}\"/><c:grouping val=\"{}\"/><c:varyColors val=\"0\"/>{series}{labels}<c:gapWidth val=\"150\"/><c:overlap val=\"{overlap}\"/>{ids}</c:barChart>",
            grouping.unwrap_or("clustered"),
        ),
        "bar3d" => format!(
            "<c:bar3DChart><c:barDir val=\"{direction}\"/><c:grouping val=\"{}\"/><c:varyColors val=\"0\"/>{series}{labels}<c:gapWidth val=\"150\"/>{ids}</c:bar3DChart>",
            grouping.unwrap_or("clustered"),
        ),
        "area" => format!(
            "<c:areaChart><c:grouping val=\"{standard}\"/>{series}{labels}{ids}</c:areaChart>"
        ),
        "area3d" => format!(
            "<c:area3DChart><c:grouping val=\"{standard}\"/>{series}{labels}{ids}</c:area3DChart>"
        ),
        "pie" => format!("<c:pieChart><c:varyColors val=\"1\"/>{series}{labels}</c:pieChart>"),
        "pie3d" => {
            format!("<c:pie3DChart><c:varyColors val=\"1\"/>{series}{labels}</c:pie3DChart>")
        }
        "ofpie" => format!(
            "<c:ofPieChart><c:ofPieType val=\"pie\"/><c:varyColors val=\"1\"/>{series}{labels}<c:gapWidth val=\"150\"/><c:secondPieSize val=\"75\"/><c:serLines/></c:ofPieChart>"
        ),
        "doughnut" => format!(
            "<c:doughnutChart><c:varyColors val=\"1\"/>{series}{labels}<c:firstSliceAng val=\"0\"/><c:holeSize val=\"50\"/></c:doughnutChart>"
        ),
        "scatter" => format!(
            "<c:scatterChart><c:scatterStyle val=\"lineMarker\"/><c:varyColors val=\"0\"/>{series}{labels}{ids}</c:scatterChart>"
        ),
        "bubble" => format!(
            "<c:bubbleChart><c:varyColors val=\"0\"/>{series}{labels}<c:bubbleScale val=\"100\"/><c:showNegBubbles val=\"0\"/>{ids}</c:bubbleChart>"
        ),
        "radar" => format!(
            "<c:radarChart><c:radarStyle val=\"marker\"/><c:varyColors val=\"0\"/>{series}{labels}{ids}</c:radarChart>"
        ),
        "surface" => {
            format!("<c:surfaceChart><c:wireframe val=\"0\"/>{series}{ids}</c:surfaceChart>")
        }
        "stock" => format!(
            "<c:stockChart>{series}{labels}<c:hiLowLines/>{}{ids}</c:stockChart>",
            // Four series are open, high, low, close: draw the up/down bars.
            if series.matches("<c:ser>").count() == 4 {
                "<c:upDownBars><c:gapWidth val=\"150\"/><c:upBars/><c:downBars/></c:upDownBars>"
            } else {
                ""
            }
        ),
        "line3d" => format!(
            "<c:line3DChart><c:grouping val=\"{standard}\"/><c:varyColors val=\"0\"/>{series}{labels}{ids}</c:line3DChart>"
        ),
        _ => format!(
            "<c:lineChart><c:grouping val=\"{standard}\"/><c:varyColors val=\"0\"/>{series}{labels}{ids}</c:lineChart>"
        ),
    }
}

/// A `oneCellAnchor` graphic frame for a chart added by sheet.
pub(super) fn sheet_chart_anchor_xml(chart: &vm::ChartCreation, shape_id: u32, rid: u32) -> String {
    let (cx, cy) = chart.options.size_emu;
    format!(
        concat!(
            "<xdr:oneCellAnchor xmlns:xdr=\"http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing\" ",
            "xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" ",
            "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">",
            "<xdr:from><xdr:col>{col}</xdr:col><xdr:colOff>0</xdr:colOff>",
            "<xdr:row>{row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>",
            "<xdr:ext cx=\"{cx}\" cy=\"{cy}\"/>",
            "<xdr:graphicFrame macro=\"\"><xdr:nvGraphicFramePr>",
            "<xdr:cNvPr id=\"{id}\" name=\"Chart {id}\"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>",
            "<xdr:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"0\" cy=\"0\"/></xdr:xfrm>",
            "<a:graphic><a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/chart\">",
            "<c:chart xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\" r:id=\"rId{rid}\"/>",
            "</a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:oneCellAnchor>"
        ),
        col = chart.from_col - 1,
        row = chart.from_row - 1,
        cx = cx,
        cy = cy,
        id = shape_id,
        rid = rid,
    )
}

pub(super) fn append_created_chart_to_drawing(
    xml: &str,
    relationship_id: &str,
    chart_part: &str,
    chart: &vm::ChartCreation,
    chart_index: usize,
) -> Result<String, String> {
    let from_row = chart.from_row - 1;
    let from_col = chart.from_col - 1;
    let to_row = chart.to_row;
    let to_col = chart.to_col;
    let name = format!("elixcee chart {chart_part}");
    let anchor = format!(
        "<xdr:twoCellAnchor><xdr:from><xdr:col>{from_col}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>{from_row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>{to_col}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>{to_row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:graphicFrame macro=\"\"><xdr:nvGraphicFramePr><xdr:cNvPr id=\"{}\" name=\"{}\"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"0\" cy=\"0\"/></xdr:xfrm><a:graphic><a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/chart\"><c:chart xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" r:id=\"{}\"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>",
        10_000 + chart_index,
        xml_escape(&name),
        xml_escape(relationship_id),
    );
    let pos = xml
        .rfind("</xdr:wsDr>")
        .ok_or_else(|| "drawing part is missing </xdr:wsDr>".to_string())?;
    let mut output = xml.to_string();
    output.insert_str(pos, &anchor);
    Ok(output)
}

pub(super) fn append_created_chart_relationship(
    xml: &str,
    relationship_id: &str,
    chart_part: &str,
) -> Result<String, String> {
    if reader::relationship_ids(xml)
        .iter()
        .any(|id| id == relationship_id)
    {
        return Err(format!(
            "drawing relationship id already exists: {relationship_id}"
        ));
    }
    if xml.contains(&format!(
        "Target=\"../{}\"",
        chart_part.strip_prefix("xl/").unwrap_or(chart_part)
    )) {
        return Err(format!(
            "drawing relationship target already exists: {chart_part}"
        ));
    }
    let target = chart_part.strip_prefix("xl/").unwrap_or(chart_part);
    let rel = format!(
        "<Relationship Id=\"{}\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart\" Target=\"../{}\"/>",
        xml_escape(relationship_id),
        xml_escape(target),
    );
    let pos = xml
        .rfind("</Relationships>")
        .ok_or_else(|| "drawing relationships are missing </Relationships>".to_string())?;
    let mut output = xml.to_string();
    output.insert_str(pos, &rel);
    Ok(output)
}

/// A created chart uses no chart style or color parts. It used to point at
/// `style1.xml`/`colors1.xml`, which a workbook without an Excel-authored
/// chart does not have, and which belong to another chart when it does.
pub(super) fn render_created_chart_relationships() -> String {
    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"/>".to_string()
}

/// Rewrite one or more existing chart series' category/value formulas without
/// touching the surrounding chart XML. Series indexes are zero-based and are
/// counted by `<c:ser>` order. Missing series or missing references are hard
/// errors; silently adding a partial series would produce a misleading chart.
pub(super) fn rewrite_chart_series_formulas(
    xml: &str,
    edits: &std::collections::HashMap<usize, vm::ChartSeriesEdit>,
) -> Result<String, String> {
    fn next_series_open(xml: &str, cursor: usize) -> Option<usize> {
        let exact = xml[cursor..].find("<c:ser>").map(|offset| cursor + offset);
        let attributed = xml[cursor..].find("<c:ser ").map(|offset| cursor + offset);
        match (exact, attributed) {
            (Some(left), Some(right)) => Some(left.min(right)),
            (Some(position), None) | (None, Some(position)) => Some(position),
            (None, None) => None,
        }
    }

    fn replace_reference(
        series: &mut String,
        container: &str,
        formula: &str,
    ) -> Result<(), String> {
        let open = series
            .find(container)
            .ok_or_else(|| format!("chart series is missing {container} reference"))?;
        let content_start = open + container.len();
        let closing = match container {
            "<c:tx>" => "</c:tx>",
            "<c:cat>" => "</c:cat>",
            "<c:val>" => "</c:val>",
            _ => return Err(format!("unsupported chart container {container}")),
        };
        let close_rel = series[content_start..]
            .find(closing)
            .ok_or_else(|| format!("chart series {container} reference is unterminated"))?;
        let close = content_start + close_rel;
        let fragment = &series[content_start..close];
        let formula_open = fragment
            .find("<c:f>")
            .ok_or_else(|| format!("chart series {container} reference is missing <c:f>"))?;
        let value_start = content_start + formula_open + "<c:f>".len();
        let value_end_rel = series[value_start..]
            .find("</c:f>")
            .ok_or_else(|| "chart series formula element is unterminated".to_string())?;
        let value_end = value_start + value_end_rel;
        series.replace_range(value_start..value_end, &xml_escape(formula));
        Ok(())
    }

    fn replace_marker_attr(
        series: &mut String,
        element: &str,
        value: &str,
        missing_message: &str,
    ) -> Result<(), String> {
        let element_open = series
            .find(element)
            .ok_or_else(|| "chart series marker is missing".to_string())?;
        let tag_end = series[element_open..]
            .find('>')
            .map(|offset| element_open + offset)
            .ok_or_else(|| "chart series marker symbol is unterminated".to_string())?;
        let tag = &series[element_open..=tag_end];
        let value_start = tag
            .find("val=\"")
            .map(|offset| element_open + offset + "val=\"".len())
            .ok_or_else(|| missing_message.to_string())?;
        let value_end = series[value_start..]
            .find('\"')
            .map(|offset| value_start + offset)
            .ok_or_else(|| "chart series marker symbol is unterminated".to_string())?;
        series.replace_range(value_start..value_end, value);
        Ok(())
    }

    let mut out = xml.to_string();
    for (&series_index, edit) in edits {
        let mut cursor = 0;
        let mut selected = None;
        for current in 0..=series_index {
            let open = next_series_open(&out, cursor)
                .ok_or_else(|| format!("chart series index {series_index} is out of range"))?;
            let close_rel = out[open..]
                .find("</c:ser>")
                .ok_or_else(|| "chart series element is unterminated".to_string())?;
            let close = open + close_rel + "</c:ser>".len();
            if current == series_index {
                selected = Some((open, close));
                break;
            }
            cursor = close;
        }
        let (open, close) = selected.expect("series selection loop always selects its index");
        let mut series = out[open..close].to_string();
        if let Some(formula) = edit.name.as_deref() {
            replace_reference(&mut series, "<c:tx>", formula)?;
        }
        if let Some(formula) = edit.categories.as_deref() {
            replace_reference(&mut series, "<c:cat>", formula)?;
        }
        if let Some(formula) = edit.values.as_deref() {
            replace_reference(&mut series, "<c:val>", formula)?;
        }
        if let Some(symbol) = edit.marker_symbol.as_deref() {
            replace_marker_attr(
                &mut series,
                "<c:symbol",
                symbol,
                "chart marker symbol is missing val",
            )?;
        }
        if let Some(size) = edit.marker_size {
            replace_marker_attr(
                &mut series,
                "<c:size",
                &size.to_string(),
                "chart marker size is missing val",
            )?;
        }
        if let Some(smooth) = edit.smooth {
            replace_marker_attr(
                &mut series,
                "<c:smooth",
                if smooth { "1" } else { "0" },
                "chart series smooth is missing val",
            )?;
        }
        if let Some(enabled) = edit.invert_if_negative {
            replace_marker_attr(
                &mut series,
                "<c:invertIfNegative",
                if enabled { "1" } else { "0" },
                "chart series invert-if-negative is missing val",
            )?;
        }
        if let Some(deleted) = edit.deleted {
            replace_marker_attr(
                &mut series,
                "<c:delete",
                if deleted { "1" } else { "0" },
                "chart series delete is missing val",
            )?;
        }
        out.replace_range(open..close, &series);
    }
    Ok(out)
}

/// Rewrite the existing solid RGB line color for selected chart series. The
/// series and its `<c:spPr>/<a:ln>/<a:solidFill>/<a:srgbClr>` chain must exist;
/// theme, gradient, and missing style data are rejected to avoid silently
/// changing chart appearance in an unsupported way.
pub(super) fn rewrite_chart_series_line_colors(
    xml: &str,
    edits: &std::collections::HashMap<usize, String>,
) -> Result<String, String> {
    fn next_series_open(xml: &str, cursor: usize) -> Option<usize> {
        let exact = xml[cursor..].find("<c:ser>").map(|offset| cursor + offset);
        let attributed = xml[cursor..].find("<c:ser ").map(|offset| cursor + offset);
        match (exact, attributed) {
            (Some(left), Some(right)) => Some(left.min(right)),
            (Some(position), None) | (None, Some(position)) => Some(position),
            (None, None) => None,
        }
    }

    let mut ordered: Vec<_> = edits.iter().collect();
    ordered.sort_by_key(|(index, _)| std::cmp::Reverse(**index));
    let mut out = xml.to_string();
    for (&series_index, color) in ordered {
        let mut cursor = 0;
        let mut selected = None;
        for current in 0..=series_index {
            let open = next_series_open(&out, cursor)
                .ok_or_else(|| format!("chart series index {series_index} is out of range"))?;
            let close_rel = out[open..]
                .find("</c:ser>")
                .ok_or_else(|| "chart series element is unterminated".to_string())?;
            let close = open + close_rel + "</c:ser>".len();
            if current == series_index {
                selected = Some((open, close));
                break;
            }
            cursor = close;
        }
        let (open, close) = selected.expect("series selection loop always selects its index");
        let series = &out[open..close];
        let sp_pr = series
            .find("<c:spPr")
            .ok_or_else(|| "chart series is missing <c:spPr>".to_string())?;
        let sp_pr_end = sp_pr
            + series[sp_pr..]
                .find('>')
                .ok_or_else(|| "chart series <c:spPr> is unterminated".to_string())?;
        let sp_pr_close = series[sp_pr_end..]
            .find("</c:spPr>")
            .map(|offset| sp_pr_end + offset)
            .ok_or_else(|| "chart series <c:spPr> is unterminated".to_string())?;
        let sp_pr_body = &series[sp_pr_end..sp_pr_close];
        let line = sp_pr_body
            .find("<a:ln")
            .ok_or_else(|| "chart series is missing <a:ln>".to_string())?;
        let line_end = line
            + sp_pr_body[line..]
                .find("</a:ln>")
                .ok_or_else(|| "chart series <a:ln> is unterminated".to_string())?;
        let line_body = &sp_pr_body[line..line_end];
        let solid = line_body
            .find("<a:solidFill")
            .ok_or_else(|| "chart series line is missing <a:solidFill>".to_string())?;
        let color_rel = line_body[solid..]
            .find("<a:srgbClr")
            .ok_or_else(|| "chart series line is missing <a:srgbClr>".to_string())?;
        let color_start = sp_pr_end + line + solid + color_rel;
        let tag_end = color_start
            + series[color_start..]
                .find('>')
                .ok_or_else(|| "chart series RGB color is unterminated".to_string())?;
        let tag = &series[color_start..=tag_end];
        let attr_rel = tag
            .find("val=")
            .ok_or_else(|| "chart series RGB color is missing val".to_string())?;
        let value_start = open + color_start + attr_rel + "val=".len();
        let quote = out.as_bytes()[value_start];
        if quote != b'"' && quote != b'\'' {
            return Err("chart series RGB color val attribute is malformed".to_string());
        }
        let value_end = out[value_start + 1..]
            .find(quote as char)
            .map(|rel| value_start + 1 + rel)
            .ok_or_else(|| "chart series RGB color val attribute is unterminated".to_string())?;
        out.replace_range(value_start + 1..value_end, color);
    }
    Ok(out)
}

/// Rewrite the existing solid RGB fill color for selected chart series. Only
/// literal RGB fills are accepted; theme and gradient fills remain opaque.
pub(super) fn rewrite_chart_series_fill_colors(
    xml: &str,
    edits: &std::collections::HashMap<usize, String>,
) -> Result<String, String> {
    fn next_series_open(xml: &str, cursor: usize) -> Option<usize> {
        let exact = xml[cursor..].find("<c:ser>").map(|offset| cursor + offset);
        let attributed = xml[cursor..].find("<c:ser ").map(|offset| cursor + offset);
        match (exact, attributed) {
            (Some(left), Some(right)) => Some(left.min(right)),
            (Some(position), None) | (None, Some(position)) => Some(position),
            (None, None) => None,
        }
    }

    let mut ordered: Vec<_> = edits.iter().collect();
    ordered.sort_by_key(|(index, _)| std::cmp::Reverse(**index));
    let mut out = xml.to_string();
    for (&series_index, color) in ordered {
        let mut cursor = 0;
        let mut selected = None;
        for current in 0..=series_index {
            let open = next_series_open(&out, cursor)
                .ok_or_else(|| format!("chart series index {series_index} is out of range"))?;
            let close_rel = out[open..]
                .find("</c:ser>")
                .ok_or_else(|| "chart series element is unterminated".to_string())?;
            let close = open + close_rel + "</c:ser>".len();
            if current == series_index {
                selected = Some((open, close));
                break;
            }
            cursor = close;
        }
        let (open, close) = selected.expect("series selection loop always selects its index");
        let series = &out[open..close];
        let sp_pr = series
            .find("<c:spPr")
            .ok_or_else(|| "chart series is missing <c:spPr>".to_string())?;
        let sp_pr_end = sp_pr
            + series[sp_pr..]
                .find('>')
                .ok_or_else(|| "chart series <c:spPr> is unterminated".to_string())?;
        let sp_pr_close = series[sp_pr_end..]
            .find("</c:spPr>")
            .map(|offset| sp_pr_end + offset)
            .ok_or_else(|| "chart series <c:spPr> is unterminated".to_string())?;
        let body = &series[sp_pr_end..sp_pr_close];
        let color_start = sp_pr_end
            + body
                .find("<a:solidFill")
                .ok_or_else(|| "chart series fill is missing <a:solidFill>".to_string())?;
        let color_start = color_start
            + series[color_start..]
                .find("<a:srgbClr")
                .ok_or_else(|| "chart series fill is missing <a:srgbClr>".to_string())?;
        let tag_end = color_start
            + series[color_start..]
                .find('>')
                .ok_or_else(|| "chart series fill RGB color is unterminated".to_string())?;
        let tag = &series[color_start..=tag_end];
        let attr_rel = tag
            .find("val=")
            .ok_or_else(|| "chart series fill RGB color is missing val".to_string())?;
        let value_start = open + color_start + attr_rel + "val=".len();
        let quote = out.as_bytes()[value_start];
        if quote != b'"' && quote != b'\'' {
            return Err("chart series fill RGB color val attribute is malformed".to_string());
        }
        let value_end = out[value_start + 1..]
            .find(quote as char)
            .map(|rel| value_start + 1 + rel)
            .ok_or_else(|| {
                "chart series fill RGB color val attribute is unterminated".to_string()
            })?;
        out.replace_range(value_start + 1..value_end, color);
    }
    Ok(out)
}

/// Rewrite cached points for selected chart series. The existing cache kind
/// (`strCache` or `numCache`) is preserved; when absent, it is inferred from
/// the reference kind. Only point count and values change, keeping formula
/// references and all surrounding chart XML opaque.
pub(super) fn rewrite_chart_series_caches(
    xml: &str,
    edits: &std::collections::HashMap<usize, vm::ChartSeriesEdit>,
) -> Result<String, String> {
    fn next_series_open(xml: &str, cursor: usize) -> Option<usize> {
        let exact = xml[cursor..].find("<c:ser>").map(|offset| cursor + offset);
        let attributed = xml[cursor..].find("<c:ser ").map(|offset| cursor + offset);
        match (exact, attributed) {
            (Some(left), Some(right)) => Some(left.min(right)),
            (Some(position), None) | (None, Some(position)) => Some(position),
            (None, None) => None,
        }
    }

    fn replace_cache(series: &str, container: &str, values: &[String]) -> Result<String, String> {
        let container_open = series
            .find(container)
            .ok_or_else(|| format!("chart series is missing {container} reference"))?;
        let body_start = container_open + container.len();
        let container_close = series[body_start..]
            .find("</c:cat>")
            .or_else(|| series[body_start..].find("</c:val>"))
            .map(|offset| body_start + offset)
            .ok_or_else(|| "chart series cache container is unterminated".to_string())?;
        let body = &series[body_start..container_close];
        let cache_kind = if body.contains("<c:strCache") {
            Some(("<c:strCache", "strCache", "</c:strRef>"))
        } else if body.contains("<c:numCache") {
            Some(("<c:numCache", "numCache", "</c:numRef>"))
        } else if body.contains("<c:strRef") {
            Some(("<c:strCache", "strCache", "</c:strRef>"))
        } else if body.contains("<c:numRef") {
            Some(("<c:numCache", "numCache", "</c:numRef>"))
        } else {
            None
        };
        let (cache_open, cache_name, ref_close_tag) = cache_kind
            .ok_or_else(|| "chart series reference is missing a cacheable formula".to_string())?;
        let point_values = || {
            values
                .iter()
                .enumerate()
                // a blank (or, in a number cache, non-numeric) cell has no point,
                // as in Excel's own caches
                .filter(|(_, value)| {
                    !value.is_empty()
                        && (cache_name != "numCache" || value.trim().parse::<f64>().is_ok())
                })
                .map(|(index, value)| {
                    format!(
                        "<c:pt idx=\"{index}\"><c:v>{}</c:v></c:pt>",
                        xml_escape(value)
                    )
                })
                .collect::<String>()
        };
        if !body.contains(cache_open) {
            let insert_at = body
                .find(ref_close_tag)
                .ok_or_else(|| "chart series reference is unterminated".to_string())?;
            let cache = format!(
                "<c:{cache_name}><c:ptCount val=\"{}\"/>{}</c:{cache_name}>",
                values.len(),
                point_values()
            );
            let mut new_body = String::with_capacity(body.len() + cache.len());
            new_body.push_str(&body[..insert_at]);
            new_body.push_str(&cache);
            new_body.push_str(&body[insert_at..]);
            let mut out = String::with_capacity(series.len() + cache.len());
            out.push_str(&series[..body_start]);
            out.push_str(&new_body);
            out.push_str(&series[container_close..]);
            return Ok(out);
        }
        let (cache_open, cache_close_tag) = if body.contains("<c:strCache") {
            ("<c:strCache", "</c:strCache>")
        } else if body.contains("<c:numCache") {
            ("<c:numCache", "</c:numCache>")
        } else {
            return Err(format!("chart series {container} is missing a cache"));
        };
        let cache_start = body
            .find(cache_open)
            .ok_or_else(|| format!("chart series {container} cache is missing"))?;
        let cache_tag_end = body[cache_start..]
            .find('>')
            .map(|offset| cache_start + offset + 1)
            .ok_or_else(|| "chart series cache is unterminated".to_string())?;
        let cache_tag = &body[cache_start..cache_tag_end];
        if cache_tag.trim_end().ends_with("/>") {
            let opening_tag = cache_tag
                .trim_end()
                .strip_suffix("/>")
                .expect("checked self-closing cache tag")
                .to_string()
                + ">";
            let expanded = format!(
                "{opening_tag}<c:ptCount val=\"{}\"/>{}</c:{cache_name}>",
                values.len(),
                point_values()
            );
            let mut new_body = String::with_capacity(body.len() + expanded.len());
            new_body.push_str(&body[..cache_start]);
            new_body.push_str(&expanded);
            new_body.push_str(&body[cache_tag_end..]);
            let mut out = String::with_capacity(series.len() + expanded.len());
            out.push_str(&series[..body_start]);
            out.push_str(&new_body);
            out.push_str(&series[container_close..]);
            return Ok(out);
        }
        let cache_end = body[cache_tag_end..]
            .find(cache_close_tag)
            .map(|offset| cache_tag_end + offset)
            .ok_or_else(|| "chart series cache is unterminated".to_string())?;
        let cache_body = &body[cache_tag_end..cache_end];
        let (count_start, count_end, count_tag) =
            if let Some(count_start) = cache_body.find("<c:ptCount") {
                let count_end = cache_body[count_start..]
                    .find('>')
                    .map(|offset| count_start + offset + 1)
                    .ok_or_else(|| "chart series ptCount is unterminated".to_string())?;
                (
                    count_start,
                    count_end,
                    reader::with_attr(
                        &cache_body[count_start..count_end],
                        "val",
                        &values.len().to_string(),
                    ),
                )
            } else {
                (0, 0, format!("<c:ptCount val=\"{}\"/>", values.len()))
            };
        let points = point_values();
        let mut new_cache_body = String::with_capacity(cache_body.len() + points.len());
        new_cache_body.push_str(&cache_body[..count_start]);
        new_cache_body.push_str(&count_tag);
        new_cache_body.push_str(&points);
        new_cache_body.push_str(if count_end == 0 {
            cache_body
        } else {
            &cache_body[count_end..]
        });

        let mut new_body = String::with_capacity(body.len() + points.len());
        new_body.push_str(&body[..cache_tag_end]);
        new_body.push_str(&new_cache_body);
        new_body.push_str(&body[cache_end..]);

        let mut out = String::with_capacity(series.len() + points.len());
        out.push_str(&series[..body_start]);
        out.push_str(&new_body);
        out.push_str(&series[container_close..]);
        Ok(out)
    }

    fn selected_series(xml: &str, series_index: usize) -> Result<(usize, usize), String> {
        let mut cursor = 0;
        for current in 0..=series_index {
            let open = next_series_open(xml, cursor)
                .ok_or_else(|| format!("chart series index {series_index} is out of range"))?;
            let close_rel = xml[open..]
                .find("</c:ser>")
                .ok_or_else(|| "chart series element is unterminated".to_string())?;
            let close = open + close_rel + "</c:ser>".len();
            if current == series_index {
                return Ok((open, close));
            }
            cursor = close;
        }
        unreachable!()
    }

    let mut ordered: Vec<_> = edits.iter().collect();
    ordered.sort_by_key(|(index, _)| std::cmp::Reverse(**index));
    let mut out = xml.to_string();
    for (&series_index, edit) in ordered {
        let (open, close) = selected_series(&out, series_index)?;
        let mut series = out[open..close].to_string();
        if let Some(values) = edit.category_cache.as_ref() {
            series = replace_cache(&series, "<c:cat>", values)?;
        }
        if let Some(values) = edit.value_cache.as_ref() {
            series = replace_cache(&series, "<c:val>", values)?;
        }
        out.replace_range(open..close, &series);
    }
    Ok(out)
}

/// Rewrites only the first text run in the first `<c:title>` element. The
/// surrounding title formatting and all chart XML outside that text node are
/// kept byte-for-byte unchanged.
pub(super) fn rewrite_chart_title(xml: &str, text: &str) -> Result<String, String> {
    let title_start = xml.find("<c:title").filter(|&position| {
        xml.as_bytes()
            .get(position + b"<c:title".len())
            .is_some_and(|byte| *byte == b'>' || byte.is_ascii_whitespace())
    });
    let Some(title_start) = title_start else {
        let plot_area = xml
            .find("<c:plotArea")
            .filter(|&position| {
                xml.as_bytes()
                    .get(position + b"<c:plotArea".len())
                    .is_some_and(|byte| *byte == b'>' || byte.is_ascii_whitespace())
            })
            .ok_or_else(|| {
                "chart title element is missing and plotArea is unavailable".to_string()
            })?;
        let title = render_chart_title(text);
        let mut out = String::with_capacity(xml.len() + title.len());
        out.push_str(&xml[..plot_area]);
        out.push_str(&title);
        out.push_str(&xml[plot_area..]);
        return Ok(out);
    };
    let title_open_end = xml[title_start..]
        .find('>')
        .map(|offset| title_start + offset + 1)
        .ok_or_else(|| "chart title element is unterminated".to_string())?;
    let title_end = xml[title_open_end..]
        .find("</c:title>")
        .map(|offset| title_open_end + offset)
        .ok_or_else(|| "chart title element is unterminated".to_string())?;
    let body = &xml[title_open_end..title_end];
    let text_open = body
        .find("<a:t>")
        .ok_or_else(|| "chart title text element is missing".to_string())?;
    let text_start = text_open + "<a:t>".len();
    let text_end = body[text_start..]
        .find("</a:t>")
        .map(|offset| text_start + offset)
        .ok_or_else(|| "chart title text element is unterminated".to_string())?;
    let mut out = String::with_capacity(xml.len() + text.len());
    out.push_str(&xml[..title_open_end]);
    out.push_str(&body[..text_start]);
    out.push_str(&xml_escape(text));
    out.push_str(&body[text_end..]);
    out.push_str(&xml[title_end..]);
    Ok(out)
}

/// Rewrite the required `val` attribute of the first chart legend-position
/// element, preserving the remainder of the chart XML.
pub(super) fn rewrite_chart_legend_position(xml: &str, position: &str) -> Result<String, String> {
    let open = xml.find("<c:legendPos").filter(|&position| {
        xml.as_bytes()
            .get(position + b"<c:legendPos".len())
            .is_some_and(|byte| *byte == b'>' || byte.is_ascii_whitespace())
    });
    let Some(open) = open else {
        let plot_area = xml
            .find("<c:plotArea")
            .filter(|&position| {
                xml.as_bytes()
                    .get(position + b"<c:plotArea".len())
                    .is_some_and(|byte| *byte == b'>' || byte.is_ascii_whitespace())
            })
            .ok_or_else(|| {
                "chart legend position element is missing and plotArea is unavailable".to_string()
            })?;
        let legend = format!("<c:legend><c:legendPos val=\"{position}\"/><c:layout/></c:legend>");
        let mut out = String::with_capacity(xml.len() + legend.len());
        out.push_str(&xml[..plot_area]);
        out.push_str(&legend);
        out.push_str(&xml[plot_area..]);
        return Ok(out);
    };
    let end = xml[open..]
        .find('>')
        .map(|offset| open + offset + 1)
        .ok_or_else(|| "chart legend position element is unterminated".to_string())?;
    let tag = &xml[open..end];
    let val = "val=";
    let attr = tag
        .find(val)
        .ok_or_else(|| "chart legend position is missing val attribute".to_string())?;
    let value_start = attr + val.len();
    let quote = tag.as_bytes()[value_start];
    if quote != b'"' && quote != b'\'' {
        return Err("chart legend position val attribute is malformed".to_string());
    }
    let value_end = tag[value_start + 1..]
        .find(quote as char)
        .map(|offset| value_start + 1 + offset)
        .ok_or_else(|| "chart legend position val attribute is unterminated".to_string())?;
    let mut replacement = tag.to_string();
    replacement.replace_range(value_start + 1..value_end, position);
    let mut out = String::with_capacity(xml.len());
    out.push_str(&xml[..open]);
    out.push_str(&replacement);
    out.push_str(&xml[end..]);
    Ok(out)
}

/// Rewrites or adds the first legend's `overlay` flag, preserving its other
/// children and the rest of the chart XML.
pub(super) fn rewrite_chart_legend_overlay(xml: &str, overlay: bool) -> Result<String, String> {
    let legend_open = xml.find("<c:legend").filter(|&position| {
        xml.as_bytes()
            .get(position + b"<c:legend".len())
            .is_some_and(|byte| *byte == b'>' || byte.is_ascii_whitespace())
    });
    let Some(legend_open) = legend_open else {
        return Err("chart legend overlay requires an existing legend".to_string());
    };
    let legend_end = legend_open
        + xml[legend_open..]
            .find("</c:legend>")
            .ok_or_else(|| "chart legend element is unterminated".to_string())?
        + "</c:legend>".len();
    let fragment = &xml[legend_open..legend_end];
    let value = if overlay { "1" } else { "0" };
    let rewritten = if let Some(open_rel) = fragment.find("<c:overlay") {
        let open = open_rel;
        let end = open
            + fragment[open..]
                .find('>')
                .ok_or_else(|| "chart legend overlay element is unterminated".to_string())?
            + 1;
        let tag = &fragment[open..end];
        let attr = tag
            .find("val=")
            .ok_or_else(|| "chart legend overlay is missing val attribute".to_string())?;
        let value_start = attr + "val=".len();
        let quote = tag.as_bytes()[value_start];
        if quote != b'"' && quote != b'\'' {
            return Err("chart legend overlay val attribute is malformed".to_string());
        }
        let value_end = tag[value_start + 1..]
            .find(quote as char)
            .map(|offset| value_start + 1 + offset)
            .ok_or_else(|| "chart legend overlay val attribute is unterminated".to_string())?;
        let mut replacement = tag.to_string();
        replacement.replace_range(value_start + 1..value_end, value);
        let mut out = fragment.to_string();
        out.replace_range(open..end, &replacement);
        out
    } else {
        let close = fragment
            .rfind("</c:legend>")
            .ok_or_else(|| "chart legend element is malformed".to_string())?;
        let tag = format!("<c:overlay val=\"{value}\"/>");
        let mut out = String::with_capacity(fragment.len() + tag.len());
        out.push_str(&fragment[..close]);
        out.push_str(&tag);
        out.push_str(&fragment[close..]);
        out
    };
    let mut out = xml.to_string();
    out.replace_range(legend_open..legend_end, &rewritten);
    Ok(out)
}

/// Schema order of the `Group_DLbls` children of `CT_DLbls` (ECMA-376
/// Part 1, 21.2.2.49). Excel validates chart parts strictly, so a child
/// inserted out of order -- or written as an attribute, which `CT_DLbls`
/// does not define -- is either ignored or triggers repair on open.
pub(super) const DLBLS_CHILD_ORDER: [&str; 13] = [
    "numFmt",
    "spPr",
    "txPr",
    "dLblPos",
    "showLegendKey",
    "showVal",
    "showCatName",
    "showSerName",
    "showPercent",
    "showBubbleSize",
    "separator",
    "showLeaderLines",
    "leaderLines",
];

/// Finds `<c:{name}` in `body` at or after `from`, requiring a tag boundary
/// so `<c:dLbl` never matches `<c:dLbls` and `<c:showVal` never matches a
/// longer name.
pub(super) fn find_chart_child(body: &str, from: usize, name: &str) -> Option<usize> {
    let needle = format!("<c:{name}");
    let mut cursor = from;
    while let Some(rel) = body[cursor..].find(&needle) {
        let open = cursor + rel;
        if body
            .as_bytes()
            .get(open + needle.len())
            .is_some_and(|byte| matches!(byte, b'>' | b'/') || byte.is_ascii_whitespace())
        {
            return Some(open);
        }
        cursor = open + needle.len();
    }
    None
}

/// Replaces (or inserts in schema order) one `Group_DLbls` child of the first
/// `<c:dLbls>` element. Per-point `<c:dLbl>` overrides precede the group and
/// carry their own copies of the same child names, so the search starts after
/// the last of them and they are preserved untouched.
pub(super) fn set_chart_data_labels_child(
    xml: &str,
    name: &str,
    element: &str,
) -> Result<String, String> {
    let open = find_chart_child(xml, 0, "dLbls")
        .ok_or_else(|| "chart data-labels element is missing".to_string())?;
    let open_end = xml[open..]
        .find('>')
        .map(|offset| open + offset + 1)
        .ok_or_else(|| "chart data-labels element is unterminated".to_string())?;
    if xml[..open_end].ends_with("/>") {
        let mut out = xml.to_string();
        out.replace_range(open_end - 2..open_end, &format!(">{element}</c:dLbls>"));
        return Ok(out);
    }
    let close = xml[open_end..]
        .find("</c:dLbls>")
        .map(|offset| open_end + offset)
        .ok_or_else(|| "chart data-labels element is malformed".to_string())?;
    let body = &xml[open_end..close];
    let group_start = body
        .rfind("</c:dLbl>")
        .map_or(0, |at| at + "</c:dLbl>".len());

    let mut rewritten = body.to_string();
    if let Some(child) = find_chart_child(body, group_start, name) {
        let tag_end = body[child..]
            .find('>')
            .map(|offset| child + offset + 1)
            .ok_or_else(|| format!("chart data-label {name} is unterminated"))?;
        let child_end = if body[..tag_end].ends_with("/>") {
            tag_end
        } else {
            let closing = format!("</c:{name}>");
            body[tag_end..]
                .find(&closing)
                .map(|offset| tag_end + offset + closing.len())
                .ok_or_else(|| format!("chart data-label {name} is unterminated"))?
        };
        rewritten.replace_range(child..child_end, element);
    } else {
        let rank = DLBLS_CHILD_ORDER
            .iter()
            .position(|candidate| *candidate == name)
            .ok_or_else(|| format!("{name} is not a chart data-labels child"))?;
        let insert_at = DLBLS_CHILD_ORDER[rank + 1..]
            .iter()
            .chain(std::iter::once(&"extLst"))
            .filter_map(|later| find_chart_child(body, group_start, later))
            .min()
            .unwrap_or(body.len());
        rewritten.insert_str(insert_at, element);
    }
    let mut out = xml.to_string();
    out.replace_range(open_end..close, &rewritten);
    Ok(out)
}

/// Sets one boolean `Group_DLbls` child (`showVal`, `showCatName`, ...) of
/// the first chart data-labels element.
pub(super) fn rewrite_chart_data_labels_flag(
    xml: &str,
    attribute: &str,
    enabled: bool,
) -> Result<String, String> {
    let value = if enabled { "1" } else { "0" };
    set_chart_data_labels_child(xml, attribute, &format!("<c:{attribute} val=\"{value}\"/>"))
}

pub(super) fn rewrite_chart_data_labels_show_value(
    xml: &str,
    show_value: bool,
) -> Result<String, String> {
    rewrite_chart_data_labels_flag(xml, "showVal", show_value)
}

/// Rewrites or adds the first chart data-labels position element.
pub(super) fn rewrite_chart_data_labels_position(
    xml: &str,
    position: &str,
) -> Result<String, String> {
    if !matches!(
        position,
        "bestFit" | "b" | "ctr" | "inBase" | "inEnd" | "l" | "outEnd" | "r" | "t"
    ) {
        return Err("chart data-label position is outside the OOXML vocabulary".to_string());
    }
    set_chart_data_labels_child(xml, "dLblPos", &format!("<c:dLblPos val=\"{position}\"/>"))
}

/// Rewrites or adds the first chart data-label number format. The format is
/// written with `sourceLinked="0"`, since an explicit format is by definition
/// no longer linked to the source cells.
pub(super) fn rewrite_chart_data_labels_number_format(
    xml: &str,
    number_format: &str,
) -> Result<String, String> {
    if number_format.is_empty()
        || number_format.len() > 4096
        || number_format.chars().any(|c| c.is_control())
    {
        return Err("chart data-label number format is invalid".to_string());
    }
    set_chart_data_labels_child(
        xml,
        "numFmt",
        &format!(
            "<c:numFmt formatCode=\"{}\" sourceLinked=\"0\"/>",
            xml_escape(number_format)
        ),
    )
}

/// Rewrites or adds the first chart data-label separator. `c:separator` is an
/// `xsd:string` element, so the text is element content, not a `val`.
pub(super) fn rewrite_chart_data_labels_separator(
    xml: &str,
    separator: &str,
) -> Result<String, String> {
    if separator.is_empty() || separator.len() > 1024 || separator.chars().any(|c| c.is_control()) {
        return Err("chart data-label separator is invalid".to_string());
    }
    set_chart_data_labels_child(
        xml,
        "separator",
        &format!("<c:separator>{}</c:separator>", xml_escape(separator)),
    )
}

/// Rewrites or adds the chart-space style number while preserving all other
/// chart XML, including series, titles, legends, and extension content.
pub(super) fn rewrite_chart_style(xml: &str, style: u32) -> Result<String, String> {
    if !(1..=48).contains(&style) {
        return Err("chart style must be in the range 1..=48".to_string());
    }
    let open = xml.find("<c:style").filter(|&position| {
        xml.as_bytes()
            .get(position + b"<c:style".len())
            .is_some_and(|byte| *byte == b'>' || byte.is_ascii_whitespace())
    });
    if let Some(open) = open {
        let end = xml[open..]
            .find('>')
            .map(|offset| open + offset + 1)
            .ok_or_else(|| "chart style element is unterminated".to_string())?;
        let tag = &xml[open..end];
        let attr = tag
            .find("val=")
            .ok_or_else(|| "chart style is missing val attribute".to_string())?;
        let value_start = attr + "val=".len();
        let quote = tag.as_bytes()[value_start];
        if quote != b'"' && quote != b'\'' {
            return Err("chart style val attribute is malformed".to_string());
        }
        let value_end = tag[value_start + 1..]
            .find(quote as char)
            .map(|offset| value_start + 1 + offset)
            .ok_or_else(|| "chart style val attribute is unterminated".to_string())?;
        let mut replacement = tag.to_string();
        replacement.replace_range(value_start + 1..value_end, &style.to_string());
        let mut out = String::with_capacity(xml.len());
        out.push_str(&xml[..open]);
        out.push_str(&replacement);
        out.push_str(&xml[end..]);
        return Ok(out);
    }
    let chart = [xml.find("<c:chart>"), xml.find("<c:chart ")]
        .into_iter()
        .flatten()
        .min()
        .ok_or_else(|| "chart style element is missing and chart is unavailable".to_string())?;
    let style_tag = format!("<c:style val=\"{style}\"/>");
    let mut out = String::with_capacity(xml.len() + style_tag.len());
    out.push_str(&xml[..chart]);
    out.push_str(&style_tag);
    out.push_str(&xml[chart..]);
    Ok(out)
}

/// Rewrites the first text run of one existing chart axis title. Axis index is
/// zero-based across the chart's cat/val/date/ser axes in document order.
pub(super) fn rewrite_chart_axis_titles(
    xml: &str,
    edits: &std::collections::HashMap<usize, String>,
) -> Result<String, String> {
    let axis_names = ["catAx", "valAx", "dateAx", "serAx"];
    let mut axes = Vec::new();
    for name in axis_names {
        let mut cursor = 0;
        let open_tag = format!("<c:{name}");
        let close_tag = format!("</c:{name}>");
        while let Some(rel) = xml[cursor..].find(&open_tag) {
            let open = cursor + rel;
            if xml
                .as_bytes()
                .get(open + open_tag.len())
                .is_some_and(|byte| *byte == b'>' || byte.is_ascii_whitespace())
            {
                let close = open
                    + xml[open..]
                        .find(&close_tag)
                        .ok_or_else(|| format!("chart {name} element is unterminated"))?
                    + close_tag.len();
                axes.push((open, close));
            }
            cursor = open + open_tag.len();
        }
    }
    axes.sort_by_key(|(open, _)| *open);
    let mut ordered: Vec<_> = edits.iter().collect();
    ordered.sort_by_key(|(index, _)| std::cmp::Reverse(**index));
    let mut out = xml.to_string();
    for (&axis_index, text) in ordered {
        let (open, close) = axes
            .get(axis_index)
            .copied()
            .ok_or_else(|| format!("chart axis index {axis_index} is out of range"))?;
        let fragment = &out[open..close];
        let rewritten = if fragment.contains("<c:title") {
            rewrite_chart_title(fragment, text)?
        } else {
            let title = render_chart_title(text);
            let insertion = [
                fragment.find("<c:numFmt"),
                fragment.find("<c:majorTickMark"),
                fragment.find("<c:minorTickMark"),
                fragment.find("<c:tickLblPos"),
                fragment.find("<c:crossAx"),
                fragment.rfind("</c:"),
            ]
            .into_iter()
            .flatten()
            .min()
            .ok_or_else(|| format!("chart axis index {axis_index} is malformed"))?;
            let mut added = String::with_capacity(fragment.len() + title.len());
            added.push_str(&fragment[..insertion]);
            added.push_str(&title);
            added.push_str(&fragment[insertion..]);
            added
        };
        out.replace_range(open..close, &rewritten);
    }
    Ok(out)
}
