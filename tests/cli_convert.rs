//! `elixcee convert`: CSV/TSV to .xlsx and back.

use std::process::Command;

fn run(args: &[&str]) -> std::process::Output {
    Command::new(env!("CARGO_BIN_EXE_elixcee"))
        .arg("convert")
        .args(args)
        .output()
        .expect("run elixcee")
}

#[test]
fn tsv_round_trips_through_xlsx() {
    let directory =
        std::env::temp_dir().join(format!("elixcee-cli-convert-{}", std::process::id()));
    std::fs::create_dir_all(&directory).unwrap();
    let path = |name: &str| directory.join(name).to_string_lossy().into_owned();
    let tsv = "code\tname\tqty\r\n007\tpear, green\t3\r\n\t\"a\tb\"\t=1+1\r\n";
    std::fs::write(path("in.tsv"), format!("\u{feff}{tsv}")).unwrap();

    let out = run(&[&path("in.tsv"), &path("out.xlsx")]);
    assert!(
        out.status.success(),
        "{}",
        String::from_utf8_lossy(&out.stderr)
    );

    // The workbook holds numbers as numbers, codes and "=" cells as text.
    let sheets = elixcee::reader::read_workbook(&path("out.xlsx")).unwrap();
    use elixcee::reader::SheetCell;
    let cells = &sheets[0].cells;
    assert!(matches!(cells.get(&(2, 1)), Some(SheetCell::Str(s)) if s == "007"));
    assert!(matches!(
        cells.get(&(2, 3)),
        Some(SheetCell::Integer(3)) | Some(SheetCell::Float(3.0))
    ));
    assert!(matches!(cells.get(&(3, 3)), Some(SheetCell::Str(s)) if s == "=1+1"));

    let out = run(&[&path("out.xlsx"), &path("back.tsv")]);
    assert!(
        out.status.success(),
        "{}",
        String::from_utf8_lossy(&out.stderr)
    );
    assert_eq!(std::fs::read_to_string(path("back.tsv")).unwrap(), tsv);

    let out = run(&[&path("out.xlsx"), &path("back.csv")]);
    assert!(out.status.success());
    assert_eq!(
        std::fs::read_to_string(path("back.csv")).unwrap(),
        "code,name,qty\r\n007,\"pear, green\",3\r\n,a\tb,=1+1\r\n"
    );

    let out = run(&[&path("out.xlsx"), &path("x.csv"), "--sheet", "Missing"]);
    assert!(!out.status.success());
    let _ = std::fs::remove_dir_all(&directory);
}

#[test]
fn european_decimal_comma_round_trips() {
    let directory =
        std::env::temp_dir().join(format!("elixcee-cli-convert-eu-{}", std::process::id()));
    std::fs::create_dir_all(&directory).unwrap();
    let path = |name: &str| directory.join(name).to_string_lossy().into_owned();
    // German/Hungarian Excel CSV: ';' delimiter, decimal comma, '.' grouping.
    std::fs::write(path("in.csv"), "Név;Összeg\r\nŐrs;1.234,5\r\nkód;1.23\r\n").unwrap();
    let out = run(&[
        &path("in.csv"),
        &path("out.xlsx"),
        "--decimal",
        ",",
        "--thousands",
        ".",
    ]);
    assert!(
        out.status.success(),
        "{}",
        String::from_utf8_lossy(&out.stderr)
    );
    use elixcee::reader::SheetCell;
    let sheets = elixcee::reader::read_workbook(&path("out.xlsx")).unwrap();
    let cells = &sheets[0].cells;
    assert!(matches!(cells.get(&(2, 2)), Some(SheetCell::Float(v)) if *v == 1234.5));
    assert!(matches!(cells.get(&(3, 2)), Some(SheetCell::Str(s)) if s == "1.23"));

    let out = run(&[&path("out.xlsx"), &path("back.csv"), "--decimal", "comma"]);
    assert!(out.status.success());
    assert_eq!(
        std::fs::read_to_string(path("back.csv")).unwrap(),
        "Név;Összeg\r\nŐrs;1234,5\r\nkód;1.23\r\n"
    );
    assert!(
        !run(&[&path("in.csv"), &path("x.xlsx"), "--decimal", ";"])
            .status
            .success()
    );
    let _ = std::fs::remove_dir_all(&directory);
}

#[test]
fn every_text_output_reads_back_with_the_same_values() {
    use elixcee::reader::{SheetCell, read_workbook};
    let directory =
        std::env::temp_dir().join(format!("elixcee-cli-convert-all-{}", std::process::id()));
    std::fs::create_dir_all(&directory).unwrap();
    let path = |name: &str| directory.join(name).to_string_lossy().into_owned();
    std::fs::write(
        path("in.csv"),
        "name,qty,code\r\n\"  two  spaces\n<b> & \"\"q\"\"\",1.5,007\r\n",
    )
    .unwrap();
    let source = read_workbook(&path("in.csv")).unwrap();
    for name in [
        "o.csv", "o.tsv", "o.html", "o.xml", "o.ods", "o.fods", "o.xlsx", "o.xlsb", "o.xls",
        "o.json", "o.md", "o.jsonl", "o.xlt",
    ] {
        let out = run(&[&path("in.csv"), &path(name)]);
        assert!(
            out.status.success(),
            "{name}: {}",
            String::from_utf8_lossy(&out.stderr)
        );
        let sheets = read_workbook(&path(name)).unwrap();
        assert_eq!(sheets[0].cells, source[0].cells, "{name}");
    }
    assert_eq!(source[0].cells[&(2, 3)], SheetCell::Str("007".into()));
    let out = run(&[&path("in.csv"), &path("o.pdf")]);
    assert!(!out.status.success());
    let _ = std::fs::remove_dir_all(&directory);
}

#[test]
fn table_formats_keep_types_and_non_ascii_text() {
    use elixcee::reader::{SheetCell, read_workbook};
    let directory =
        std::env::temp_dir().join(format!("elixcee-cli-convert-tables-{}", std::process::id()));
    std::fs::create_dir_all(&directory).unwrap();
    let path = |name: &str| directory.join(name).to_string_lossy().into_owned();
    std::fs::write(
        path("in.csv"),
        "name,qty,ok,day,a long heading,a long heading\r\n\"品;\"\"名\"\"\",1.5,TRUE,2026-01-02,x,1\r\nb,-20,FALSE,2026-12-31,,2\r\n",
    )
    .unwrap();
    let source = read_workbook(&path("in.csv")).unwrap();
    for name in ["o.dbf", "o.slk", "o.dif"] {
        let out = run(&[&path("in.csv"), &path(name)]);
        assert!(
            out.status.success(),
            "{name}: {}",
            String::from_utf8_lossy(&out.stderr)
        );
        let cells = read_workbook(&path(name)).unwrap().remove(0).cells;
        for position in [(2, 1), (2, 2), (2, 3), (3, 2), (3, 6)] {
            assert_eq!(cells[&position], source[0].cells[&position], "{name}");
        }
        if name == "o.dbf" {
            // Field names are cut to 10 bytes and kept distinct.
            assert_eq!(cells[&(1, 6)], SheetCell::Str("a long h_2".into()));
        }
        if name != "o.dif" {
            assert_eq!(cells[&(2, 4)], source[0].cells[&(2, 4)], "{name}");
        }
    }
    let _ = std::fs::remove_dir_all(&directory);
}
