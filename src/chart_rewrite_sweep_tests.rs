//! Every chart-part rewrite against complete, partial and malformed chart XML:
//! edits land on the right series, and broken markup is refused.

use super::*;
use std::collections::HashMap;

fn series(index: usize, body: &str) -> String {
    format!(
        "<c:ser><c:idx val=\"{index}\"/><c:order val=\"{index}\"/>\
<c:tx><c:strRef><c:f>Sheet1!$B$1</c:f><c:strCache><c:ptCount val=\"1\"/><c:pt idx=\"0\"><c:v>S</c:v></c:pt></c:strCache></c:strRef></c:tx>\
{body}\
<c:cat><c:strRef><c:f>Sheet1!$A$2:$A$3</c:f><c:strCache><c:ptCount val=\"2\"/><c:pt idx=\"0\"><c:v>a</c:v></c:pt><c:pt idx=\"1\"><c:v>b</c:v></c:pt></c:strCache></c:strRef></c:cat>\
<c:val><c:numRef><c:f>Sheet1!$B$2:$B$3</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val=\"2\"/><c:pt idx=\"0\"><c:v>1</c:v></c:pt><c:pt idx=\"1\"><c:v>2</c:v></c:pt></c:numCache></c:numRef></c:val>\
</c:ser>"
    )
}

fn chart(plot: &str, extra: &str) -> String {
    format!(
        "<c:chartSpace><c:style val=\"2\"/><c:chart><c:title><c:tx><c:rich><a:p><a:r><a:t>Old</a:t></a:r></a:p></c:rich></c:tx></c:title>\
<c:plotArea><c:barChart>{plot}<c:axId val=\"1\"/></c:barChart>\
<c:catAx><c:axId val=\"1\"/></c:catAx><c:valAx><c:axId val=\"2\"/><c:title><c:tx><c:rich><a:p><a:r><a:t>V</a:t></a:r></a:p></c:rich></c:tx></c:title></c:valAx></c:plotArea>\
{extra}</c:chart></c:chartSpace>"
    )
}

fn charts() -> Vec<(&'static str, String)> {
    let styled = "<c:spPr><a:solidFill><a:srgbClr val=\"FF0000\"/></a:solidFill><a:ln><a:solidFill><a:srgbClr val=\"00FF00\"/></a:solidFill></a:ln></c:spPr>";
    vec![
        (
            "full",
            chart(
                &(series(0, styled) + &series(1, "") + "<c:dLbls><c:showVal val=\"0\"/></c:dLbls>"),
                "<c:legend><c:legendPos val=\"r\"/><c:overlay val=\"0\"/></c:legend>",
            ),
        ),
        (
            "attributed series",
            chart(
                &series(0, "<c:spPr/>").replace("<c:ser>", "<c:ser xmlns:x=\"y\">"),
                "<c:legend/>",
            ),
        ),
        (
            "bare",
            "<c:chartSpace><c:chart><c:plotArea/></c:chart></c:chartSpace>".to_string(),
        ),
        (
            "unterminated series",
            chart(
                "<c:ser><c:idx val=\"0\"/>",
                "<c:legend><c:legendPos val=\"r\"></c:legend>",
            ),
        ),
        (
            "no style or legend pos",
            chart(
                &series(0, ""),
                "<c:legend><c:overlay val=\"1\"/></c:legend>",
            )
            .replace("<c:style val=\"2\"/>", ""),
        ),
    ]
}

fn outcome(result: Result<String, String>, source: &str) -> String {
    match result {
        Ok(out) if out == source => "same".to_string(),
        Ok(out) => format!("ok {:+}", out.len() as i64 - source.len() as i64),
        Err(e) => format!("err {e}"),
    }
}

#[test]
fn chart_rewrites_on_every_chart_shape() {
    let edit = ChartSeriesEditFull::all();
    let mut lines = Vec::new();
    for (label, xml) in charts() {
        for index in [0usize, 1, 5] {
            let color = HashMap::from([(index, "123456".to_string())]);
            let results = [
                (
                    "formulas",
                    rewrite_chart_series_formulas(&xml, &HashMap::from([(index, edit.clone())])),
                ),
                (
                    "line colors",
                    rewrite_chart_series_line_colors(&xml, &color),
                ),
                (
                    "fill colors",
                    rewrite_chart_series_fill_colors(&xml, &color),
                ),
                (
                    "caches",
                    rewrite_chart_series_caches(&xml, &HashMap::from([(index, edit.clone())])),
                ),
                (
                    "axis titles",
                    rewrite_chart_axis_titles(&xml, &HashMap::from([(index, "Axis".to_string())])),
                ),
            ];
            for (name, result) in results {
                lines.push(format!("{label}/{index}/{name}: {}", outcome(result, &xml)));
            }
        }
        let results = [
            ("title", rewrite_chart_title(&xml, "New")),
            ("legend b", rewrite_chart_legend_position(&xml, "b")),
            ("overlay", rewrite_chart_legend_overlay(&xml, true)),
            ("overlay off", rewrite_chart_legend_overlay(&xml, false)),
            (
                "show value",
                rewrite_chart_data_labels_show_value(&xml, true),
            ),
            ("label pos", rewrite_chart_data_labels_position(&xml, "ctr")),
            (
                "label pos bad",
                rewrite_chart_data_labels_position(&xml, "x"),
            ),
            (
                "label format",
                rewrite_chart_data_labels_number_format(&xml, "0.0%"),
            ),
            (
                "label format bad",
                rewrite_chart_data_labels_number_format(&xml, ""),
            ),
            ("separator", rewrite_chart_data_labels_separator(&xml, "; ")),
            (
                "separator bad",
                rewrite_chart_data_labels_separator(&xml, ""),
            ),
            ("style", rewrite_chart_style(&xml, 12)),
            ("style bad", rewrite_chart_style(&xml, 99)),
        ];
        for (name, result) in results {
            lines.push(format!("{label}/{name}: {}", outcome(result, &xml)));
        }
    }
    let expected: Vec<&str> = include_str!("chart_rewrite_sweep_expected.txt")
        .lines()
        .collect();
    assert_eq!(lines, expected);
}

struct ChartSeriesEditFull;

impl ChartSeriesEditFull {
    fn all() -> vm::ChartSeriesEdit {
        vm::ChartSeriesEdit {
            name: Some("Sheet1!$C$1".into()),
            categories: Some("Sheet1!$A$2:$A$4".into()),
            values: Some("Sheet1!$C$2:$C$4".into()),
            marker_symbol: Some("circle".into()),
            marker_size: Some(7),
            smooth: Some(true),
            invert_if_negative: Some(false),
            deleted: Some(false),
            category_cache: Some(vec!["x".into(), "y".into(), "z".into()]),
            value_cache: Some(vec!["1".into(), "2".into(), "3".into()]),
        }
    }
}
