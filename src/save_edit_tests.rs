//! Saving refuses a queued chart, pivot or drawing edit whose target part is
//! missing from the source workbook, instead of writing a broken package.

use super::*;

type Edit = fn(&mut Vm) -> Result<(), String>;

const EDITS: &[(&str, Edit)] = &[
    ("chart series", |vm| {
        vm.set_chart_series_marker_size("xl/charts/chart9.xml", 0, 5)
    }),
    ("chart title", |vm| {
        vm.set_chart_title("xl/charts/chart9.xml", "T")
    }),
    ("chart labels", |vm| {
        vm.set_chart_data_labels_show_value("xl/charts/chart9.xml", true)
    }),
    ("pivot source", |vm| {
        vm.set_pivot_cache_refresh_on_load("xl/pivotCache/pivotCacheDefinition9.xml", true)
    }),
    ("anchor", |vm| {
        vm.set_drawing_anchor("xl/drawings/drawing9.xml", 0, 1, 1, 4, 4)
    }),
    ("name", |vm| {
        vm.set_drawing_shape_name("xl/drawings/drawing9.xml", 0, "N")
    }),
    ("description", |vm| {
        vm.set_drawing_shape_description("xl/drawings/drawing9.xml", 0, "D")
    }),
    ("title", |vm| {
        vm.set_drawing_shape_title("xl/drawings/drawing9.xml", 0, "T")
    }),
    ("text", |vm| {
        vm.set_drawing_shape_text("xl/drawings/drawing9.xml", 0, "x")
    }),
    ("text run", |vm| {
        vm.set_drawing_shape_text_run("xl/drawings/drawing9.xml", 0, 0, "x")
    }),
    ("hidden", |vm| {
        vm.set_drawing_shape_hidden("xl/drawings/drawing9.xml", 0, true)
    }),
    ("rotation", |vm| {
        vm.set_drawing_shape_rotation("xl/drawings/drawing9.xml", 0, 30)
    }),
    ("flip", |vm| {
        vm.set_drawing_shape_flip("xl/drawings/drawing9.xml", 0, Some(true), None)
    }),
    ("fill", |vm| {
        vm.set_drawing_shape_fill("xl/drawings/drawing9.xml", 0, "112233")
    }),
    ("line color", |vm| {
        vm.set_drawing_shape_line_color("xl/drawings/drawing9.xml", 0, "112233")
    }),
    ("line width", |vm| {
        vm.set_drawing_shape_line_width("xl/drawings/drawing9.xml", 0, 2.0)
    }),
    ("line dash", |vm| {
        vm.set_drawing_shape_line_dash("xl/drawings/drawing9.xml", 0, "dash")
    }),
    ("geometry", |vm| {
        vm.set_drawing_shape_geometry("xl/drawings/drawing9.xml", 0, "ellipse")
    }),
    ("new chart", |vm| {
        vm.add_chart(
            "xl/drawings/drawing9.xml",
            "bar",
            "Sheet1!$A$1:$A$2",
            "Sheet1!$B$1:$B$2",
            None,
            1,
            1,
            4,
            4,
        )
        .map(|_| ())
    }),
];

#[test]
fn saving_rejects_edits_to_parts_the_source_lacks() {
    let dir = std::env::temp_dir().join(format!("elixcee-save-edit-{}", std::process::id()));
    std::fs::create_dir_all(&dir).unwrap();
    let source = dir.join("plain.xlsx");
    let source = source.to_str().unwrap();
    let mut vm = Vm::new();
    vm.set_cell_value(1, 1, Variant::Integer(1)).unwrap();
    save_workbook(&vm, source).unwrap();

    let out = dir.join("out.xlsx");
    let out = out.to_str().unwrap();
    for (name, edit) in EDITS {
        let mut vm = Vm::new();
        vm.load_workbook_file(source).unwrap();
        edit(&mut vm).unwrap_or_else(|e| panic!("{name}: {e}"));
        let err = save_workbook(&vm, out).expect_err(name);
        assert!(err.contains("rejected"), "{name}: {err}");
    }
    let _ = std::fs::remove_dir_all(&dir);
}

fn read_part(path: &str, part: &str) -> String {
    let mut archive = zip::ZipArchive::new(std::fs::File::open(path).unwrap()).unwrap();
    let mut xml = String::new();
    std::io::Read::read_to_string(&mut archive.by_name(part).unwrap(), &mut xml).unwrap();
    xml
}

/// The fixture's chart as Excel writes it: with the `c:` prefix (openpyxl
/// uses a default namespace, which the series rewriter does not address).
fn prefix_chart_namespace(xml: &str) -> String {
    let mut out = String::with_capacity(xml.len() + 1024);
    let mut rest = xml;
    while let Some(i) = rest.find('<') {
        out.push_str(&rest[..i]);
        rest = &rest[i + 1..];
        out.push('<');
        let closing = rest.starts_with('/');
        if closing {
            out.push('/');
            rest = &rest[1..];
        }
        let name_end = rest.find([' ', '>', '/']).unwrap_or(rest.len());
        if !rest[..name_end].contains(':') && !rest.starts_with('?') {
            out.push_str("c:");
        }
    }
    out.push_str(rest);
    out.replace(
        "xmlns=\"http://schemas.openxmlformats.org/drawingml/2006/chart\"",
        "xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\"",
    )
}

fn copy_with_prefixed_chart(source: &str, dest: &std::path::Path) {
    let mut archive = zip::ZipArchive::new(std::fs::File::open(source).unwrap()).unwrap();
    let mut writer = zip::ZipWriter::new(std::fs::File::create(dest).unwrap());
    for i in 0..archive.len() {
        let mut entry = archive.by_index(i).unwrap();
        let name = entry.name().unwrap().to_string();
        let mut bytes = Vec::new();
        std::io::Read::read_to_end(&mut entry, &mut bytes).unwrap();
        if name == "xl/charts/chart1.xml" {
            bytes = prefix_chart_namespace(std::str::from_utf8(&bytes).unwrap()).into_bytes();
        }
        writer
            .start_file(name, zip::write::SimpleFileOptions::default())
            .unwrap();
        std::io::Write::write_all(&mut writer, &bytes).unwrap();
    }
    writer.finish().unwrap();
}

#[test]
fn saving_applies_every_queued_chart_edit_to_a_real_chart() {
    let fixture = concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/crates/elixcee-wasm/tests/fixtures/features.xlsx"
    );
    let dir = std::env::temp_dir().join(format!("elixcee-chart-edit-{}", std::process::id()));
    std::fs::create_dir_all(&dir).unwrap();
    let source = dir.join("source.xlsx");
    copy_with_prefixed_chart(fixture, &source);
    let source = source.to_str().unwrap();
    let out = dir.join("out.xlsx");
    let out = out.to_str().unwrap();
    let chart = "xl/charts/chart1.xml";

    let mut vm = Vm::new();
    vm.load_workbook_file(source).unwrap();
    vm.set_chart_series_name_formula(chart, 0, "Data!$B$1")
        .unwrap();
    vm.set_chart_title(chart, "Edited title").unwrap();
    vm.set_chart_legend_position(chart, "t").unwrap();
    vm.set_chart_legend_overlay(chart, true).unwrap();
    vm.set_chart_style(chart, 7).unwrap();
    vm.set_chart_axis_title(chart, 0, "Axis A").unwrap();
    save_workbook(&vm, out).unwrap();
    let xml = read_part(out, chart);
    for expected in [
        "Edited title",
        "Axis A",
        "Data!$B$1",
        "<c:legendPos val=\"t\"/>",
        "<c:style val=\"7\"/>",
    ] {
        assert!(xml.contains(expected), "{expected} missing from {xml}");
    }

    // Edits whose target element the chart lacks are refused, not invented.
    let refused: &[(Edit, &str)] = &[
        (
            |vm| vm.set_chart_series_invert_if_negative("xl/charts/chart1.xml", 0, true),
            "marker is missing",
        ),
        (
            |vm| vm.set_chart_series_marker_size("xl/charts/chart1.xml", 0, 9),
            "marker is missing",
        ),
        (
            |vm| vm.set_chart_series_line_color("xl/charts/chart1.xml", 0, "FF0000"),
            "solidFill",
        ),
        (
            |vm| vm.set_chart_series_fill_color("xl/charts/chart1.xml", 0, "00FF00"),
            "solidFill",
        ),
        (
            |vm| vm.set_chart_series_smooth("xl/charts/chart1.xml", 3, true),
            "out of range",
        ),
        (
            |vm| vm.set_chart_axis_title("xl/charts/chart1.xml", 5, "x"),
            "out of range",
        ),
        (
            |vm| vm.set_chart_data_labels_show_value("xl/charts/chart1.xml", true),
            "data-labels",
        ),
        (
            |vm| vm.set_chart_data_labels_show_category("xl/charts/chart1.xml", true),
            "data-labels",
        ),
        (
            |vm| vm.set_chart_data_labels_show_percent("xl/charts/chart1.xml", true),
            "data-labels",
        ),
        (
            |vm| vm.set_chart_data_labels_show_series_name("xl/charts/chart1.xml", true),
            "data-labels",
        ),
        (
            |vm| vm.set_chart_data_labels_show_leader_lines("xl/charts/chart1.xml", true),
            "data-labels",
        ),
        (
            |vm| vm.set_chart_data_labels_show_bubble_size("xl/charts/chart1.xml", true),
            "data-labels",
        ),
        (
            |vm| vm.set_chart_data_labels_show_legend_key("xl/charts/chart1.xml", true),
            "data-labels",
        ),
        (
            |vm| vm.set_chart_data_labels_position("xl/charts/chart1.xml", "outEnd"),
            "data-labels",
        ),
        (
            |vm| vm.set_chart_data_labels_number_format("xl/charts/chart1.xml", "0.0"),
            "data-labels",
        ),
        (
            |vm| vm.set_chart_data_labels_separator("xl/charts/chart1.xml", "; "),
            "data-labels",
        ),
        (
            |vm| vm.set_drawing_anchor("xl/drawings/drawing1.xml", 0, 2, 2, 9, 9),
            "out of range",
        ),
    ];
    for (i, (edit, expected)) in refused.iter().enumerate() {
        let mut vm = Vm::new();
        vm.load_workbook_file(source).unwrap();
        edit(&mut vm).unwrap();
        let err = save_workbook(&vm, out).expect_err(&format!("refused case {i}"));
        assert!(err.contains(expected), "case {i}: {err}");
    }
    let _ = std::fs::remove_dir_all(&dir);
}

#[test]
fn every_conditional_format_kind_saves_as_a_valid_package() {
    use vm::ConditionalFormatKind as K;
    let dir = std::env::temp_dir().join(format!("elixcee-cf-{}", std::process::id()));
    std::fs::create_dir_all(&dir).unwrap();
    let out = dir.join("cf.xlsx");
    let out = out.to_str().unwrap();
    let mut vm = Vm::new();
    for r in 1..=5 {
        vm.set_cell_value(r, 1, Variant::Integer(r as i64)).unwrap();
        vm.set_cell_value(r, 2, Variant::Str(format!("item {r}").into()))
            .unwrap();
    }
    let style = Some(crate::reader::ConditionalFormatStyle {
        bold: true,
        italic: true,
        underline: true,
        font_color: Some("FF0000".into()),
        fill_color: Some("FFFF00".into()),
    });
    let kinds = vec![
        K::CellIs {
            operator: "between".into(),
            formula1: "1".into(),
            formula2: Some("3".into()),
        },
        K::CellIs {
            operator: "greaterThan".into(),
            formula1: "\"a&b\"".into(),
            formula2: None,
        },
        K::Expression {
            formula: "=$A1>2".into(),
        },
        K::Text {
            rule_type: "containsText".into(),
            text: "it\"em".into(),
        },
        K::Text {
            rule_type: "notContainsText".into(),
            text: "x".into(),
        },
        K::Text {
            rule_type: "beginsWith".into(),
            text: "it".into(),
        },
        K::Text {
            rule_type: "endsWith".into(),
            text: "5".into(),
        },
        K::DuplicateValues,
        K::UniqueValues,
        K::Top10 {
            rank: 2,
            percent: true,
            bottom: true,
        },
        K::Top10 {
            rank: 3,
            percent: false,
            bottom: false,
        },
        K::AboveAverage {
            above: false,
            equal: true,
        },
        K::AboveAverage {
            above: true,
            equal: false,
        },
        K::ColorScale {
            colors: vec!["FFF8696B".into(), "FF63BE7B".into()],
        },
        K::ColorScale {
            colors: vec!["FFF8696B".into(), "FFFFEB84".into(), "FF63BE7B".into()],
        },
        K::DataBar {
            color: "FF638EC6".into(),
        },
    ];
    for (index, kind) in kinds.into_iter().enumerate() {
        vm.add_conditional_format_on_sheet(
            "sheet1",
            vm::ConditionalFormatRule {
                sqref: vec![((1, 1), (5, 2)), ((7, 1), (7, 1))],
                kind,
                style: if index % 2 == 0 { style.clone() } else { None },
                stop_if_true: index % 3 == 0,
            },
        );
    }
    save_workbook(&vm, out).unwrap();
    let errors: Vec<_> = crate::validate::validate_path(out)
        .unwrap()
        .into_iter()
        .filter(|finding| matches!(finding.severity, crate::validate::Severity::Error))
        .map(|finding| format!("{} {}: {}", finding.part, finding.code, finding.message))
        .collect();
    assert!(errors.is_empty(), "{errors:#?}");
    let sheet = read_part(out, "xl/worksheets/sheet1.xml");
    for expected in [
        "type=\"cellIs\"",
        "type=\"expression\"",
        "type=\"containsText\"",
        "type=\"notContainsText\"",
        "type=\"beginsWith\"",
        "type=\"endsWith\"",
        "type=\"duplicateValues\"",
        "type=\"uniqueValues\"",
        "percent=\"1\" bottom=\"1\" rank=\"2\"",
        "aboveAverage=\"0\" equalAverage=\"1\"",
        "<cfvo type=\"percentile\" val=\"50\"/>",
        "<dataBar>",
        "stopIfTrue=\"1\"",
        "sqref=\"A1:B5 A7\"",
    ] {
        assert!(sheet.contains(expected), "{expected} missing from {sheet}");
    }
    let _ = std::fs::remove_dir_all(&dir);
}

#[test]
fn read_values_handles_ods_sheet_names_and_value_kinds() {
    use crate::reader::{CellValueRef, read_values};
    let dir = std::env::temp_dir().join(format!("elixcee-fast-values-{}", std::process::id()));
    std::fs::create_dir_all(&dir).unwrap();
    let mut vm = Vm::new();
    vm.set_cell_value(1, 1, Variant::Integer(42)).unwrap();
    vm.set_cell_value(1, 2, Variant::Str("hello".into()))
        .unwrap();
    vm.set_cell_value(2, 1, Variant::Boolean(true)).unwrap();
    vm.set_cell_value(2, 2, Variant::Float(1.5)).unwrap();
    vm.set_cell_value(3, 3, Variant::Error(crate::vm::ExcelError::NA))
        .unwrap();
    vm.ensure_sheet("Second");
    for ext in ["ods", "xlsx"] {
        let path = dir.join(format!("values.{ext}"));
        let path = path.to_str().unwrap();
        save_workbook(&vm, path).unwrap();
        let values = read_values(path, None).unwrap();
        assert_eq!((values.rows(), values.cols()), (3, 3), "{ext}");
        assert_eq!(values.len(), 5, "{ext}");
        assert!(!values.is_empty());
        let mut kinds = Vec::new();
        for (_, _, value) in values.iter() {
            kinds.push(match value {
                CellValueRef::Int(_) => "int",
                CellValueRef::Float(_) => "float",
                CellValueRef::Str(_) => "str",
                CellValueRef::Bool(_) => "bool",
                CellValueRef::Error(_) => "error",
            });
        }
        kinds.sort_unstable();
        // The ODS writer stores an error value as its text.
        let expected: &[&str] = if ext == "ods" {
            &["bool", "float", "int", "str", "str"]
        } else {
            &["bool", "error", "float", "int", "str"]
        };
        assert_eq!(kinds, expected, "{ext}");
        assert!(
            read_values(path, Some("SECOND")).unwrap().is_empty(),
            "{ext}"
        );
        assert!(read_values(path, Some("Missing")).is_err(), "{ext}");
    }
    assert!(read_values(dir.join("nope.csv").to_str().unwrap(), None).is_err());
    let _ = std::fs::remove_dir_all(&dir);
}

fn tiny_png() -> Vec<u8> {
    let mut png = b"\x89PNG\r\n\x1a\n\0\0\0\rIHDR".to_vec();
    png.extend_from_slice(&3u32.to_be_bytes());
    png.extend_from_slice(&2u32.to_be_bytes());
    png.extend_from_slice(&[8, 6, 0, 0, 0]);
    png
}

fn image(row: u32, col: u32, description: Option<&str>) -> crate::vm::ImageSpec {
    let data = tiny_png();
    let (format, width_px, height_px) = crate::vm::image_format_and_size(&data).unwrap();
    crate::vm::ImageSpec {
        data: std::sync::Arc::new(data),
        format,
        row,
        col,
        width_px,
        height_px,
        description: description.map(str::to_string),
    }
}

fn part_names(path: &str) -> Vec<String> {
    let archive = zip::ZipArchive::new(std::fs::File::open(path).unwrap()).unwrap();
    archive
        .file_names()
        .map(|n| n.unwrap().into_owned())
        .collect()
}

#[test]
fn saving_adds_pictures_to_new_and_existing_drawings() {
    let fixture = concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/crates/elixcee-wasm/tests/fixtures/features.xlsx"
    );
    let dir = std::env::temp_dir().join(format!("elixcee-images-{}", std::process::id()));
    std::fs::create_dir_all(&dir).unwrap();

    // a sheet with no drawing gets a fresh drawing part
    let plain = dir.join("plain.xlsx");
    let plain = plain.to_str().unwrap();
    let mut vm = Vm::new();
    vm.set_cell_value(1, 1, Variant::Integer(1)).unwrap();
    vm.add_image_on_sheet("sheet1", image(2, 3, Some("logo & \"alt\"")));
    vm.add_image_on_sheet("sheet1", image(5, 1, None));
    save_workbook(&vm, plain).unwrap();
    let names = part_names(plain);
    assert!(
        names.iter().any(|n| n == "xl/media/image1.png"),
        "{names:?}"
    );
    assert!(
        names.iter().any(|n| n == "xl/media/image2.png"),
        "{names:?}"
    );
    let drawing = names
        .iter()
        .find(|n| n.starts_with("xl/drawings/drawing") && n.ends_with(".xml"))
        .expect("a drawing part");
    let xml = read_part(plain, drawing);
    assert_eq!(
        xml.matches("<xdr:pic>").count() + xml.matches("<xdr:pic ").count(),
        2,
        "{xml}"
    );
    assert!(xml.contains("logo &amp; &quot;alt&quot;"), "{xml}");
    let errors = crate::validate::validate_path(plain).unwrap();
    assert!(errors.is_empty(), "{errors:?}");

    // a sheet that already has a drawing keeps its chart and gains the picture
    let out = dir.join("features.xlsx");
    let out = out.to_str().unwrap();
    let mut vm = Vm::new();
    vm.load_workbook_file(fixture).unwrap();
    let sheets: Vec<String> = vm.xl.sheet_order.clone();
    for key in &sheets {
        vm.add_image_on_sheet(key, image(20, 2, Some("added")));
    }
    save_workbook(&vm, out).unwrap();
    let names = part_names(out);
    let media = names.iter().filter(|n| n.starts_with("xl/media/")).count();
    assert!(media >= sheets.len(), "{names:?}");
    let drawings: Vec<String> = names
        .iter()
        .filter(|n| n.starts_with("xl/drawings/drawing") && n.ends_with(".xml"))
        .cloned()
        .collect();
    let all: String = drawings.iter().map(|d| read_part(out, d)).collect();
    assert!(
        all.contains("graphicFrame"),
        "the existing chart anchor is kept"
    );
    assert_eq!(
        all.matches("descr=\"added\"").count(),
        sheets.len(),
        "{all}"
    );
    let _ = std::fs::remove_dir_all(&dir);
}

#[test]
fn large_sheets_are_written_through_the_pipelined_writer() {
    let dir = std::env::temp_dir().join(format!("elixcee-big-{}", std::process::id()));
    std::fs::create_dir_all(&dir).unwrap();
    let out = dir.join("big.xlsx");
    let out = out.to_str().unwrap();
    let mut vm = Vm::new();
    // written column by column so the cells need sorting into row order
    for c in (1..=40u32).rev() {
        for r in (1..=260u32).rev() {
            let value = match (r + c) % 4 {
                0 => Variant::Integer((r * c) as i64),
                1 => Variant::Float(r as f64 / 8.0),
                2 => Variant::Str(format!("r{r}c{c}").into()),
                _ => Variant::Boolean(r % 2 == 0),
            };
            vm.set_cell_value(r, c, value).unwrap();
        }
    }
    vm.set_cell_formula(261, 1, "=SUM(A1:A260)").unwrap();
    save_workbook(&vm, out).unwrap();
    let sheets = reader::read_workbook_with_options(out, &reader::ReadOptions::default()).unwrap();
    let cells = &sheets[0].cells;
    assert!(cells.len() >= 10_400, "{}", cells.len());
    assert_eq!(
        cells.get(&(260, 40)),
        Some(&reader::SheetCell::Integer(10_400))
    );
    assert_eq!(cells.get(&(1, 2)), Some(&reader::SheetCell::Bool(false)));
    assert_eq!(cells.get(&(2, 1)), Some(&reader::SheetCell::Bool(true)));
    assert_eq!(
        cells.get(&(1, 1)),
        Some(&reader::SheetCell::Str("r1c1".into()))
    );
    // Loading it back into a VM takes the bucket-ordered path (4,096+ cells).
    let mut back = Vm::new();
    back.load_workbook_file(out).unwrap();
    assert_eq!(back.get_cell(260, 40), Variant::Integer(10_400));
    assert_eq!(back.get_cell(1, 1), Variant::Str("r1c1".into()));
    assert_eq!(back.get_cell(2, 1), Variant::Boolean(true));
    let _ = std::fs::remove_dir_all(&dir);
}

/// Rewrites `source` into `dest` with `edit` applied to the first worksheet.
fn copy_with_sheet_edit(source: &str, dest: &str, edit: impl Fn(&str) -> String) {
    let mut archive = zip::ZipArchive::new(std::fs::File::open(source).unwrap()).unwrap();
    let mut parts = Vec::new();
    for i in 0..archive.len() {
        let mut entry = archive.by_index(i).unwrap();
        let name = entry.name().unwrap().to_string();
        let mut bytes = Vec::new();
        std::io::Read::read_to_end(&mut entry, &mut bytes).unwrap();
        if name == "xl/worksheets/sheet1.xml" {
            bytes = edit(std::str::from_utf8(&bytes).unwrap()).into_bytes();
        }
        parts.push((name, bytes));
    }
    drop(archive);
    let mut writer = zip::ZipWriter::new(std::fs::File::create(dest).unwrap());
    for (name, bytes) in parts {
        writer
            .start_file(name, zip::write::SimpleFileOptions::default())
            .unwrap();
        std::io::Write::write_all(&mut writer, &bytes).unwrap();
    }
    writer.finish().unwrap();
}

#[test]
fn a_large_sheet_saves_the_same_with_or_without_the_shell_kept_at_load() {
    let dir = std::env::temp_dir().join(format!("elixcee-shell-{}", std::process::id()));
    std::fs::create_dir_all(&dir).unwrap();
    let path = |name: &str| dir.join(name).to_str().unwrap().to_string();
    let mut vm = Vm::new();
    for r in 1..=300u32 {
        for c in 1..=200u32 {
            vm.set_cell_value(r, c, Variant::Str(format!("r{r}c{c}").into()))
                .unwrap();
        }
    }
    save_workbook(&vm, &path("plain.xlsx")).unwrap();
    // Elements on both sides of <sheetData>, and attributes on it.
    let with_protection = |xml: &str| {
        xml.replacen("<sheetData>", "<sheetData x=\"1\">", 1)
            .replacen(
                "</sheetData>",
                "</sheetData><printOptions gridLines=\"1\"/>",
                1,
            )
    };
    copy_with_sheet_edit(&path("plain.xlsx"), &path("source.xlsx"), with_protection);

    let save_edited = |keep_shell: bool, out: &str| {
        let mut vm = Vm::new();
        vm.load_workbook_file(&path("source.xlsx")).unwrap();
        assert!(
            vm.xl
                .loaded_sheet_shells
                .contains_key("xl/worksheets/sheet1.xml"),
            "a sheet over 1 MiB keeps its shell"
        );
        if !keep_shell {
            vm.xl.loaded_sheet_shells.clear();
        }
        vm.set_cell_value(1, 1, Variant::Str("edited".into()))
            .unwrap();
        save_workbook(&vm, out).unwrap();
        read_part(out, "xl/worksheets/sheet1.xml")
    };
    let kept = save_edited(true, &path("kept.xlsx"));
    let reread = save_edited(false, &path("reread.xlsx"));
    assert_eq!(kept, reread);
    assert!(
        kept.contains("<printOptions gridLines=\"1\"/>"),
        "{}",
        &kept[..400]
    );

    // The source changing after load: the shell no longer matches the
    // entry, and the save reads the part as it is now.
    let mut vm = Vm::new();
    vm.load_workbook_file(&path("source.xlsx")).unwrap();
    copy_with_sheet_edit(&path("plain.xlsx"), &path("source.xlsx"), |xml| {
        xml.replacen(
            "</sheetData>",
            "</sheetData><printOptions headings=\"1\"/>",
            1,
        )
    });
    save_workbook(&vm, &path("changed.xlsx")).unwrap();
    let changed = read_part(&path("changed.xlsx"), "xl/worksheets/sheet1.xml");
    assert!(changed.contains("<printOptions headings=\"1\"/>"));
    let _ = std::fs::remove_dir_all(&dir);
}
