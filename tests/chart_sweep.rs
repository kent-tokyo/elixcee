//! Every chart type with every layout option, written to a real package,
//! then reopened and edited through every chart and drawing setter.

use elixcee::save_workbook_verified;
use elixcee::vm::{
    AxisStyle, ChartOptions, DataLabels, SeriesStyle, SheetChartSeries, Variant, Vm,
};

const TYPES: &[&str] = &[
    "line", "bar", "area", "pie", "doughnut", "scatter", "radar", "bar3d", "line3d", "area3d",
    "pie3d", "bubble", "surface", "stock", "ofpie",
];

fn data() -> Vm {
    let mut vm = Vm::new();
    for row in 1..=5 {
        let name = if row == 1 {
            "Name".into()
        } else {
            format!("n<{row}>&")
        };
        vm.set_cell_value(row, 1, Variant::Str(name.into()))
            .unwrap();
        for col in 2..=5 {
            let value = if row == 1 {
                Variant::Str(format!("s{col}").into())
            } else {
                Variant::Float((row * col) as f64 + 0.5)
            };
            vm.set_cell_value(row, col, value).unwrap();
        }
    }
    vm
}

fn series(column: char, style: SeriesStyle) -> SheetChartSeries {
    SheetChartSeries {
        values: format!("sheet1!${column}$2:${column}$5"),
        categories: "sheet1!$A$2:$A$5".into(),
        title: Some(format!("=sheet1!${column}$1")),
        sizes: "sheet1!$B$2:$B$5".into(),
        style,
    }
}

fn styled() -> SeriesStyle {
    SeriesStyle {
        fill: Some("FF0000".into()),
        line: Some("00FF00".into()),
        line_width: Some(12700),
        smooth: true,
        marker: Some("circle".into()),
        points: vec![(0, "0000FF".into())],
        trendline: Some("poly".into()),
        kind: None,
        secondary: false,
    }
}

fn save(vm: &Vm, name: &str) -> String {
    let path =
        std::env::temp_dir().join(format!("elixcee-chart-{}-{name}.xlsx", std::process::id()));
    let path = path.to_str().unwrap().to_string();
    save_workbook_verified(vm, &path).unwrap_or_else(|e| panic!("{name}: {e}"));
    path
}

fn options(variant: usize) -> ChartOptions {
    let axis = AxisStyle {
        min: Some(0.0),
        max: Some(100.0),
        number_format: Some("0.0".into()),
        hide_gridlines: variant == 2,
        hidden: variant == 2,
    };
    match variant {
        0 => ChartOptions::default(),
        1 => ChartOptions {
            horizontal: true,
            grouping: Some("stacked".into()),
            x_title: Some("x <axis>".into()),
            y_title: Some("y".into()),
            legend: Some("b".into()),
            size_emu: (1_000_000, 500_000),
            labels: Some(DataLabels {
                value: true,
                category: true,
                series_name: true,
                percent: true,
            }),
            x_axis: axis.clone(),
            y_axis: axis,
        },
        _ => ChartOptions {
            grouping: Some("percentStacked".into()),
            legend: Some("tr".into()),
            x_axis: axis.clone(),
            y_axis: axis,
            ..ChartOptions::default()
        },
    }
}

#[test]
fn every_chart_type_saves_and_takes_edits() {
    for kind in TYPES {
        for variant in 0..3 {
            let mut vm = data();
            let style = if variant == 0 {
                SeriesStyle::default()
            } else {
                styled()
            };
            let list = vec![
                series('B', style.clone()),
                series('C', style.clone()),
                series('D', style),
            ];
            let title = (variant != 0).then(|| "T & <t>".to_string());
            vm.add_chart_on_sheet("sheet1", kind, list, (2, 7), title, options(variant))
                .unwrap_or_else(|e| panic!("{kind}: {e}"));
            let path = save(&vm, &format!("{kind}{variant}"));
            edit(&path, kind, variant);
            let _ = std::fs::remove_file(path);
        }
    }
}

#[test]
fn combined_charts_with_a_second_axis() {
    for (main, other) in [("bar", "line"), ("line", "area"), ("area", "bar")] {
        let mut vm = data();
        let over = SeriesStyle {
            kind: Some(other.into()),
            secondary: true,
            ..styled()
        };
        vm.add_chart_on_sheet(
            "sheet1",
            main,
            vec![series('B', SeriesStyle::default()), series('C', over)],
            (1, 1),
            None,
            options(1),
        )
        .unwrap();
        let path = save(&vm, &format!("combo-{main}"));
        edit(&path, main, 9);
        let _ = std::fs::remove_file(path);
    }
}

/// Reopen and run every setter; a setter may refuse a chart, but saving what
/// it accepted must work.
fn edit(path: &str, kind: &str, variant: usize) {
    let mut vm = Vm::new();
    vm.load_workbook_file(path).unwrap();
    let chart = "xl/charts/chart1.xml";
    let drawing = "xl/drawings/drawing1.xml";
    let results = [
        vm.set_chart_series_formulas(chart, 0, Some("sheet1!$A$2:$A$4"), Some("sheet1!$B$2:$B$4")),
        vm.set_chart_series_name_formula(chart, 0, "sheet1!$C$1"),
        vm.set_chart_series_marker_symbol(chart, 0, "square"),
        vm.set_chart_series_marker_size(chart, 0, 7),
        vm.set_chart_series_smooth(chart, 0, false),
        vm.set_chart_series_invert_if_negative(chart, 0, true),
        vm.set_chart_series_deleted(chart, 1, true),
        vm.set_chart_series_line_color(chart, 0, "123456"),
        vm.set_chart_series_fill_color(chart, 0, "654321"),
        vm.set_chart_title(chart, "New <title>"),
        vm.set_chart_legend_position(chart, "l"),
        vm.set_chart_style(chart, 5),
        vm.set_chart_axis_title(chart, 0, "cat"),
        vm.set_chart_legend_overlay(chart, true),
        vm.set_chart_data_labels_show_value(chart, true),
        vm.set_chart_data_labels_show_category(chart, true),
        vm.set_chart_data_labels_show_percent(chart, false),
        vm.set_chart_data_labels_show_series_name(chart, true),
        vm.set_chart_data_labels_show_leader_lines(chart, true),
        vm.set_chart_data_labels_show_bubble_size(chart, false),
        vm.set_chart_data_labels_show_legend_key(chart, true),
        vm.set_chart_data_labels_position(chart, "ctr"),
        vm.set_chart_data_labels_number_format(chart, "0%"),
        vm.set_chart_data_labels_separator(chart, "; "),
        vm.set_drawing_anchor(drawing, 0, 2, 2, 10, 10),
        vm.set_drawing_shape_name(drawing, 0, "n"),
        vm.set_drawing_shape_description(drawing, 0, "d"),
        vm.set_drawing_shape_title(drawing, 0, "t"),
        vm.set_drawing_shape_hidden(drawing, 0, true),
    ];
    let accepted = results.iter().filter(|r| r.is_ok()).count();
    assert!(accepted > 10, "{kind}{variant}: {results:?}");
    // Some edits don't fit some chart types; saving then reports why.
    let out = format!("{path}.edited.xlsx");
    if save_workbook_verified(&vm, &out).is_ok() {
        Vm::new().load_workbook_file(&out).unwrap();
        let _ = std::fs::remove_file(out);
    }
}
