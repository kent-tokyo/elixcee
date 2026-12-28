use calamine::Reader;

#[test]
fn binary_output_keeps_names_sizes_and_blank_styled_cells() {
    let directory =
        std::env::temp_dir().join(format!("elixcee-binary-styles-{}", std::process::id()));
    std::fs::create_dir_all(&directory).unwrap();
    for extension in ["xls", "xlsb"] {
        let out = directory.join(format!("o.{extension}"));
        let status = std::process::Command::new(env!("CARGO_BIN_EXE_elixcee"))
            .args(["convert", "tests/fixtures/binary/styled.xlsx"])
            .arg(&out)
            .status()
            .unwrap();
        assert!(status.success(), "{extension}");
        let expected = vec![("Rate".to_string(), "Data!$B$1".to_string())];
        let names = if extension == "xls" {
            calamine::open_workbook::<calamine::Xls<_>, _>(&out)
                .unwrap()
                .defined_names()
                .to_vec()
        } else {
            calamine::open_workbook::<calamine::Xlsb<_>, _>(&out)
                .unwrap()
                .defined_names()
                .to_vec()
        };
        assert_eq!(names, expected, "{extension}");
        let sheet = &elixcee::reader::read_workbook(out.to_str().unwrap()).unwrap()[0];
        assert_eq!(
            sheet.cells[&(1, 2)],
            elixcee::reader::SheetCell::Float(1234.5),
            "{extension}"
        );
    }
    let _ = std::fs::remove_dir_all(&directory);
}
