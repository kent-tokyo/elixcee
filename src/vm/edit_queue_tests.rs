//! Argument checks of the queued chart, pivot and drawing edits: each one
//! needs a loaded workbook, a part path of the right kind and a value the
//! OOXML schema accepts, and a valid call is queued without error.

use super::*;

type Edit = Box<dyn Fn(&mut Vm, &str) -> Result<(), String>>;

const CHART: &str = "xl/charts/chart1.xml";
const DRAWING: &str = "xl/drawings/drawing1.xml";
const PIVOT: &str = "xl/pivotCache/pivotCacheDefinition1.xml";

fn loaded() -> Vm {
    let mut vm = Vm::new();
    vm.xl.loaded_workbook_path = Some("book.xlsx".to_string());
    vm
}

/// (name, part the edit targets, valid edit, invalid values of the same edit)
fn edits() -> Vec<(&'static str, &'static str, Edit, Vec<Edit>)> {
    vec![
        (
            "series formulas",
            CHART,
            Box::new(|vm, p| {
                vm.set_chart_series_formulas(
                    p,
                    0,
                    Some("Sheet1!$A$1:$A$3"),
                    Some("Sheet1!$B$1:$B$3"),
                )
            }),
            vec![
                Box::new(|vm, p| vm.set_chart_series_formulas(p, 0, None, None)),
                Box::new(|vm, p| vm.set_chart_series_formulas(p, 0, Some(""), None)),
            ],
        ),
        (
            "series name",
            CHART,
            Box::new(|vm, p| vm.set_chart_series_name_formula(p, 0, "Sheet1!$B$1")),
            vec![Box::new(|vm, p| vm.set_chart_series_name_formula(p, 0, ""))],
        ),
        (
            "marker symbol",
            CHART,
            Box::new(|vm, p| vm.set_chart_series_marker_symbol(p, 0, "diamond")),
            vec![Box::new(|vm, p| {
                vm.set_chart_series_marker_symbol(p, 0, "hexagon")
            })],
        ),
        (
            "marker size",
            CHART,
            Box::new(|vm, p| vm.set_chart_series_marker_size(p, 0, 7)),
            vec![
                Box::new(|vm, p| vm.set_chart_series_marker_size(p, 0, 1)),
                Box::new(|vm, p| vm.set_chart_series_marker_size(p, 0, 73)),
            ],
        ),
        (
            "smooth",
            CHART,
            Box::new(|vm, p| vm.set_chart_series_smooth(p, 1, true)),
            vec![],
        ),
        (
            "invert",
            CHART,
            Box::new(|vm, p| vm.set_chart_series_invert_if_negative(p, 1, true)),
            vec![],
        ),
        (
            "deleted",
            CHART,
            Box::new(|vm, p| vm.set_chart_series_deleted(p, 2, true)),
            vec![],
        ),
        (
            "cache",
            CHART,
            Box::new(|vm, p| {
                vm.set_chart_series_cache(p, 0, Some(vec!["a".into()]), Some(vec!["1".into()]))
            }),
            vec![
                Box::new(|vm, p| vm.set_chart_series_cache(p, 0, None, None)),
                Box::new(|vm, p| vm.set_chart_series_cache(p, 0, None, Some(vec!["x".into()]))),
            ],
        ),
        (
            "line color",
            CHART,
            Box::new(|vm, p| vm.set_chart_series_line_color(p, 0, "FF0000")),
            vec![Box::new(|vm, p| {
                vm.set_chart_series_line_color(p, 0, "red")
            })],
        ),
        (
            "fill color",
            CHART,
            Box::new(|vm, p| vm.set_chart_series_fill_color(p, 0, "00ff00")),
            vec![Box::new(|vm, p| {
                vm.set_chart_series_fill_color(p, 0, "GGGGGG")
            })],
        ),
        (
            "title",
            CHART,
            Box::new(|vm, p| vm.set_chart_title(p, "Sales")),
            vec![],
        ),
        (
            "legend position",
            CHART,
            Box::new(|vm, p| vm.set_chart_legend_position(p, "b")),
            vec![Box::new(|vm, p| vm.set_chart_legend_position(p, "middle"))],
        ),
        (
            "style",
            CHART,
            Box::new(|vm, p| vm.set_chart_style(p, 2)),
            vec![
                Box::new(|vm, p| vm.set_chart_style(p, 0)),
                Box::new(|vm, p| vm.set_chart_style(p, 49)),
            ],
        ),
        (
            "axis title",
            CHART,
            Box::new(|vm, p| vm.set_chart_axis_title(p, 0, "Month")),
            vec![],
        ),
        (
            "legend overlay",
            CHART,
            Box::new(|vm, p| vm.set_chart_legend_overlay(p, true)),
            vec![],
        ),
        (
            "labels value",
            CHART,
            Box::new(|vm, p| vm.set_chart_data_labels_show_value(p, true)),
            vec![],
        ),
        (
            "labels category",
            CHART,
            Box::new(|vm, p| vm.set_chart_data_labels_show_category(p, true)),
            vec![],
        ),
        (
            "labels percent",
            CHART,
            Box::new(|vm, p| vm.set_chart_data_labels_show_percent(p, true)),
            vec![],
        ),
        (
            "labels series",
            CHART,
            Box::new(|vm, p| vm.set_chart_data_labels_show_series_name(p, true)),
            vec![],
        ),
        (
            "labels leader",
            CHART,
            Box::new(|vm, p| vm.set_chart_data_labels_show_leader_lines(p, true)),
            vec![],
        ),
        (
            "labels bubble",
            CHART,
            Box::new(|vm, p| vm.set_chart_data_labels_show_bubble_size(p, true)),
            vec![],
        ),
        (
            "labels key",
            CHART,
            Box::new(|vm, p| vm.set_chart_data_labels_show_legend_key(p, true)),
            vec![],
        ),
        (
            "labels position",
            CHART,
            Box::new(|vm, p| vm.set_chart_data_labels_position(p, "outEnd")),
            vec![Box::new(|vm, p| {
                vm.set_chart_data_labels_position(p, "upstairs")
            })],
        ),
        (
            "labels number format",
            CHART,
            Box::new(|vm, p| vm.set_chart_data_labels_number_format(p, "0.0%")),
            vec![Box::new(|vm, p| {
                vm.set_chart_data_labels_number_format(p, "")
            })],
        ),
        (
            "labels separator",
            CHART,
            Box::new(|vm, p| vm.set_chart_data_labels_separator(p, "; ")),
            vec![],
        ),
        (
            "pivot source",
            PIVOT,
            Box::new(|vm, p| vm.set_pivot_worksheet_source(p, Some("Sheet1"), Some("A1:C9"))),
            vec![
                Box::new(|vm, p| vm.set_pivot_worksheet_source(p, None, None)),
                Box::new(|vm, p| vm.set_pivot_worksheet_source(p, Some(""), Some("A1"))),
                Box::new(|vm, p| vm.set_pivot_worksheet_source(p, Some("Data"), Some("not a ref"))),
            ],
        ),
        (
            "pivot refresh",
            PIVOT,
            Box::new(|vm, p| vm.set_pivot_cache_refresh_on_load(p, true)),
            vec![],
        ),
        (
            "pivot caption",
            PIVOT,
            Box::new(|vm, p| vm.set_pivot_cache_field_caption(p, 0, "Region")),
            vec![Box::new(|vm, p| vm.set_pivot_cache_field_caption(p, 0, ""))],
        ),
        (
            "anchor",
            DRAWING,
            Box::new(|vm, p| vm.set_drawing_anchor(p, 0, 1, 1, 5, 5)),
            vec![Box::new(|vm, p| vm.set_drawing_anchor(p, 0, 5, 5, 1, 1))],
        ),
        (
            "shape name",
            DRAWING,
            Box::new(|vm, p| vm.set_drawing_shape_name(p, 0, "Box")),
            vec![Box::new(|vm, p| vm.set_drawing_shape_name(p, 0, ""))],
        ),
        (
            "shape description",
            DRAWING,
            Box::new(|vm, p| vm.set_drawing_shape_description(p, 0, "d")),
            vec![],
        ),
        (
            "shape title",
            DRAWING,
            Box::new(|vm, p| vm.set_drawing_shape_title(p, 0, "t")),
            vec![],
        ),
        (
            "shape text",
            DRAWING,
            Box::new(|vm, p| vm.set_drawing_shape_text(p, 0, "hello")),
            vec![],
        ),
        (
            "shape text run",
            DRAWING,
            Box::new(|vm, p| vm.set_drawing_shape_text_run(p, 0, 0, "hi")),
            vec![],
        ),
        (
            "shape hidden",
            DRAWING,
            Box::new(|vm, p| vm.set_drawing_shape_hidden(p, 0, true)),
            vec![],
        ),
        (
            "shape rotation",
            DRAWING,
            Box::new(|vm, p| vm.set_drawing_shape_rotation(p, 0, 45)),
            vec![
                Box::new(|vm, p| vm.set_drawing_shape_rotation(p, 0, 400)),
                Box::new(|vm, p| vm.set_drawing_shape_rotation(p, 0, -400)),
            ],
        ),
        (
            "shape flip",
            DRAWING,
            Box::new(|vm, p| vm.set_drawing_shape_flip(p, 0, Some(true), Some(false))),
            vec![Box::new(|vm, p| {
                vm.set_drawing_shape_flip(p, 0, None, None)
            })],
        ),
        (
            "shape fill",
            DRAWING,
            Box::new(|vm, p| vm.set_drawing_shape_fill(p, 0, "336699")),
            vec![Box::new(|vm, p| vm.set_drawing_shape_fill(p, 0, "#zz"))],
        ),
        (
            "shape line color",
            DRAWING,
            Box::new(|vm, p| vm.set_drawing_shape_line_color(p, 0, "000000")),
            vec![Box::new(|vm, p| {
                vm.set_drawing_shape_line_color(p, 0, "black")
            })],
        ),
        (
            "shape line width",
            DRAWING,
            Box::new(|vm, p| vm.set_drawing_shape_line_width(p, 0, 1.5)),
            vec![
                Box::new(|vm, p| vm.set_drawing_shape_line_width(p, 0, -1.0)),
                Box::new(|vm, p| vm.set_drawing_shape_line_width(p, 0, f64::NAN)),
                Box::new(|vm, p| vm.set_drawing_shape_line_width(p, 0, 10_000.0)),
            ],
        ),
        (
            "shape line dash",
            DRAWING,
            Box::new(|vm, p| vm.set_drawing_shape_line_dash(p, 0, "dash")),
            vec![Box::new(|vm, p| {
                vm.set_drawing_shape_line_dash(p, 0, "wiggle")
            })],
        ),
        (
            "shape geometry",
            DRAWING,
            Box::new(|vm, p| vm.set_drawing_shape_geometry(p, 0, "ellipse")),
            vec![Box::new(|vm, p| {
                vm.set_drawing_shape_geometry(p, 0, "blob")
            })],
        ),
    ]
}

#[test]
fn queued_edits_need_a_loaded_workbook() {
    for (name, part, edit, _) in edits() {
        let mut vm = Vm::new();
        let err = edit(&mut vm, part).expect_err(name);
        assert!(err.contains("loaded"), "{name}: {err}");
    }
}

#[test]
fn queued_edits_reject_a_part_of_the_wrong_kind() {
    for (name, _, edit, _) in edits() {
        let mut vm = loaded();
        for bad in [
            "xl/worksheets/sheet1.xml",
            "xl/charts/chart1.bin",
            "",
            "../chart1.xml",
        ] {
            assert!(edit(&mut vm, bad).is_err(), "{name} accepted {bad:?}");
        }
    }
}

#[test]
fn queued_edits_accept_valid_values_and_reject_invalid_ones() {
    for (name, part, edit, invalid) in edits() {
        let mut vm = loaded();
        edit(&mut vm, part).unwrap_or_else(|e| panic!("{name}: {e}"));
        // A second edit to the same target updates the queued entry.
        edit(&mut vm, part).unwrap_or_else(|e| panic!("{name} (again): {e}"));
        for (i, bad) in invalid.iter().enumerate() {
            let mut vm = loaded();
            assert!(
                bad(&mut vm, part).is_err(),
                "{name}: invalid case {i} was accepted"
            );
        }
    }
}

#[test]
fn add_chart_checks_its_arguments() {
    let mut vm = Vm::new();
    assert!(
        vm.add_chart_series("xl/charts/chart1.xml", "Sheet1!$A$1", "Sheet1!$B$1", None)
            .is_err()
    );
    assert!(
        vm.add_chart(
            DRAWING,
            "bar",
            "Sheet1!$A$1:$A$3",
            "Sheet1!$B$1:$B$3",
            None,
            0,
            0,
            5,
            5
        )
        .is_err()
    );
    let mut vm = loaded();
    for (part, kind, cats, vals, from, to) in [
        (
            "xl/charts/chart1.xml",
            "bar",
            "Sheet1!$A$1:$A$3",
            "Sheet1!$B$1:$B$3",
            (0, 0),
            (5, 5),
        ),
        (
            DRAWING,
            "doughnut-ish",
            "Sheet1!$A$1:$A$3",
            "Sheet1!$B$1:$B$3",
            (0, 0),
            (5, 5),
        ),
        (DRAWING, "bar", "", "Sheet1!$B$1:$B$3", (0, 0), (5, 5)),
        (DRAWING, "bar", "Sheet1!$A$1:$A$3", "", (0, 0), (5, 5)),
        (
            DRAWING,
            "bar",
            "Sheet1!$A$1:$A$3",
            "Sheet1!$B$1:$B$3",
            (5, 5),
            (1, 1),
        ),
    ] {
        assert!(
            vm.add_chart(
                part,
                kind,
                cats,
                vals,
                Some("T"),
                from.0,
                from.1,
                to.0,
                to.1
            )
            .is_err(),
            "{part} {kind} {cats} {vals} {from:?} {to:?}"
        );
    }
    for kind in ["bar", "col", "line", "pie", "scatter", "area"] {
        let r = vm.add_chart(
            DRAWING,
            kind,
            "Sheet1!$A$1:$A$3",
            "Sheet1!$B$1:$B$3",
            Some("T"),
            1,
            1,
            5,
            5,
        );
        if kind == "bar" {
            assert!(r.is_ok(), "{r:?}");
        }
        if let Ok(part) = r {
            assert!(part.starts_with("xl/charts/"), "{part}");
            vm.add_chart_series(&part, "Sheet1!$A$1:$A$3", "Sheet1!$C$1:$C$3", Some("C"))
                .unwrap_or_else(|e| panic!("{kind}: {e}"));
            assert!(vm.add_chart_series(&part, "", "", None).is_err());
        }
    }
}
