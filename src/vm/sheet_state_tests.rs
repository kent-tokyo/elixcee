//! Copying and renaming a sheet carries every kind of per-sheet state.

use super::*;
use crate::reader::DataValidationSpec;

fn image() -> ImageSpec {
    let mut png = b"\x89PNG\r\n\x1a\n\0\0\0\rIHDR".to_vec();
    png.extend_from_slice(&3u32.to_be_bytes());
    png.extend_from_slice(&2u32.to_be_bytes());
    ImageSpec {
        data: std::sync::Arc::new(png),
        format: "png",
        row: 2,
        col: 2,
        width_px: 3,
        height_px: 2,
        description: Some("pic".into()),
    }
}

fn busy_sheet() -> Vm {
    let mut vm = Vm::new();
    let key = "sheet1";
    vm.set_cell_value(1, 1, Variant::Integer(1)).unwrap();
    vm.set_cell_formula(2, 1, "=A1*2").unwrap();
    vm.set_number_format_on_sheet(key, 1, 1, 2, 1, "0.00");
    vm.set_style_on_sheet(key, 1, 1, 1, 1, &StyleAttrEdit::default());
    vm.set_row_style_on_sheet(key, 3, &StyleAttrEdit::default());
    vm.set_column_style_on_sheet(key, 3, &StyleAttrEdit::default());
    vm.add_data_validation_on_sheet(
        key,
        vec![((1, 1), (5, 1))],
        DataValidationSpec {
            validation_type: "whole".into(),
            operator: Some("between".into()),
            formula1: Some("1".into()),
            formula2: Some("9".into()),
            allow_blank: true,
            show_input_message: false,
            prompt_title: None,
            prompt: None,
            show_error_message: true,
            error_style: None,
            error_title: None,
            error: None,
        },
    );
    vm.add_autofilter_on_sheet(key, ((1, 1), (5, 2)));
    vm.set_row_height_on_sheet(key, 1, Some(20.0));
    vm.set_column_width_on_sheet(key, 1, 2, Some(12.0));
    vm.set_hyperlink_on_sheet(
        key,
        1,
        2,
        Some(HyperlinkSpec {
            target: HyperlinkTarget::Url("https://example.com".into()),
            tooltip: Some("tip".into()),
            display: None,
        }),
    );
    vm.add_conditional_format_on_sheet(
        key,
        ConditionalFormatRule {
            sqref: vec![((1, 1), (5, 1))],
            kind: ConditionalFormatKind::DuplicateValues,
            style: None,
            stop_if_true: false,
        },
    );
    vm.add_image_on_sheet(key, image());
    vm.set_comment_on_sheet(
        key,
        1,
        1,
        Some(CommentSpec {
            text: "note".into(),
            author: "me".into(),
        }),
    );
    vm.set_freeze_panes_on_sheet(key, Some((2, 2)));
    vm.set_row_hidden_on_sheet(key, 4, true);
    vm.set_column_hidden_on_sheet(key, 4, true);
    vm.set_sheet_named_range("Sheet1", "Local", "A1:A3")
        .unwrap();
    vm
}

#[test]
fn copy_sheet_carries_every_per_sheet_map() {
    let mut vm = busy_sheet();
    vm.copy_sheet("Sheet1", "Copy").unwrap();
    for (name, present) in [
        ("cells", vm.xl.sheets.contains_key("copy")),
        ("freeze", vm.xl.freeze_panes.contains_key("copy")),
        ("hyperlinks", vm.xl.hyperlink_edits.contains_key("copy")),
        ("images", vm.xl.new_images.contains_key("copy")),
        (
            "conditional formats",
            vm.xl.new_conditional_formats.contains_key("copy"),
        ),
        ("comments", vm.xl.comment_edits.contains_key("copy")),
        (
            "pending row styles",
            vm.xl.pending_row_styles.contains_key("copy"),
        ),
        (
            "pending column styles",
            vm.xl.pending_column_styles.contains_key("copy"),
        ),
    ] {
        assert!(present, "{name} not copied");
    }
    assert_eq!(vm.xl.sheet_order, ["sheet1", "copy"]);
    assert!(vm.copy_sheet("Nope", "X").is_err());
    assert!(vm.copy_sheet("Sheet1", "copy").is_err());
}

#[test]
fn rename_sheet_rekeys_every_per_sheet_map() {
    let mut vm = busy_sheet();
    vm.ensure_sheet("Other");
    vm.rename_sheet("Sheet1", "Renamed").unwrap();
    assert!(!vm.xl.sheets.contains_key("sheet1"));
    for (name, present) in [
        ("cells", vm.xl.sheets.contains_key("renamed")),
        ("freeze", vm.xl.freeze_panes.contains_key("renamed")),
        ("hyperlinks", vm.xl.hyperlink_edits.contains_key("renamed")),
        ("images", vm.xl.new_images.contains_key("renamed")),
        (
            "pending column styles",
            vm.xl.pending_column_styles.contains_key("renamed"),
        ),
    ] {
        assert!(present, "{name} not re-keyed");
    }
    assert_eq!(vm.active_sheet, "renamed");
    assert!(vm.rename_sheet("Renamed", "Other").is_err());
}

#[test]
fn renaming_through_vba_retargets_live_object_references() {
    let src = "Sub T()\n\
        Set ws = Worksheets(\"Sheet1\")\n\
        Set r = ws.Range(\"B2\")\n\
        Dim c As New Collection\n\
        Set rr = ws.Range(\"D4\")\n\
        c.Add rr\n\
        Dim arr(1) As Range\n\
        Set arr(0) = ws.Range(\"C3\")\n\
        Range(\"A1\").Select\n\
        With ws\n\
            .Name = \"Renamed\"\n\
            .Range(\"A2\").Value = .Name\n\
        End With\n\
        r.Value = 1\n\
        Set y = c(1)\n\
        y.Value = 2\n\
        Set z = arr(0)\n\
        z.Value = 3\n\
    End Sub\n";
    let program = crate::parser::parse(src).unwrap();
    let mut vm = Vm::new();
    vm.run_sub(&program, "T").unwrap();
    let cell = |r, c| {
        vm.get_sheet_cells("renamed")
            .unwrap()
            .get(&(r, c))
            .map(|cell| cell.value.clone())
    };
    assert_eq!(cell(2, 1), Some(Variant::Str("Renamed".into())));
    assert_eq!(cell(2, 2), Some(Variant::Integer(1)));
    assert_eq!(cell(4, 4), Some(Variant::Integer(2)));
    assert_eq!(cell(3, 3), Some(Variant::Integer(3)));
}

#[test]
fn image_headers_give_format_and_size() {
    let png = image().data;
    assert_eq!(image_format_and_size(&png), Ok(("png", 3, 2)));
    let mut gif = b"GIF89a".to_vec();
    gif.extend_from_slice(&[5, 0, 7, 0]);
    assert_eq!(image_format_and_size(&gif), Ok(("gif", 5, 7)));
    // JPEG: an APP0 segment, padding 0xFF bytes, a DHT (skipped) and SOF2.
    let mut jpeg = vec![
        0xFF, 0xD8, 0xFF, 0xE0, 0x00, 0x04, 0x00, 0x00, 0x12, 0xFF, 0xFF,
    ];
    jpeg.extend_from_slice(&[0xC4, 0x00, 0x03, 0x00]);
    jpeg.extend_from_slice(&[
        0xFF, 0xC2, 0x00, 0x11, 0x08, 0x00, 0x20, 0x00, 0x40, 0x03, 0, 0,
    ]);
    assert_eq!(image_format_and_size(&jpeg), Ok(("jpeg", 64, 32)));
    assert!(
        image_format_and_size(&[0xFF, 0xD8, 0xFF, 0xE0, 0, 2, 0, 0, 0, 0, 0, 0])
            .unwrap_err()
            .contains("no frame header")
    );
    assert!(
        image_format_and_size(b"BM....")
            .unwrap_err()
            .contains("PNG, JPEG or GIF")
    );
    assert!(image_format_and_size(b"\x89PNG\r\n\x1a\n").is_err());
}

#[test]
fn row_and_column_edits_move_pictures_formats_and_notes() {
    let mut vm = busy_sheet();
    let key = "sheet1";
    vm.xl.conditional_format_ranges.insert(
        key.into(),
        vec![vec![((1, 1), (3, 1))], vec![((2, 3), (4, 3))]],
    );
    vm.xl
        .comment_cells
        .insert(key.into(), HashSet::from([(1, 1), (5, 3)]));
    vm.insert_rows_on_sheet(key, 1, 2).unwrap();
    assert_eq!(vm.xl.new_images[key][0].row, 4);
    assert_eq!(
        vm.xl.new_conditional_formats[key][0].sqref,
        vec![((3, 1), (7, 1))]
    );
    assert_eq!(
        vm.xl.conditional_format_ranges[key],
        vec![vec![((3, 1), (5, 1))], vec![((4, 3), (6, 3))]]
    );
    assert_eq!(vm.xl.comment_cells[key], HashSet::from([(3, 1), (7, 3)]));

    // deleting column A drops what lived only there and slides the rest left
    vm.delete_cols_on_sheet(key, 1, 1).unwrap();
    assert_eq!(vm.xl.new_images[key][0].col, 1);
    assert!(vm.xl.new_conditional_formats[key].is_empty());
    assert_eq!(
        vm.xl.conditional_format_ranges[key],
        vec![vec![((4, 2), (6, 2))]]
    );
    assert_eq!(vm.xl.comment_cells[key], HashSet::from([(7, 2)]));

    // a picture over deleted rows moves to the first surviving row
    vm.delete_rows_on_sheet(key, 1, 5).unwrap();
    assert_eq!(vm.xl.new_images[key][0].row, 1);
    vm.insert_cols_on_sheet(key, 1, 3).unwrap();
    assert_eq!(vm.xl.new_images[key][0].col, 4);
}
