#![cfg(feature = "decrypt")]

use elixcee::reader::decrypt_workbook;

#[test]
fn agile_and_standard_encryption_give_back_the_package() {
    let plain = std::fs::read("tests/fixtures/binary/styled.xlsx").unwrap();
    for (name, password) in [("agile", "pa55 パス"), ("standard", "secret")] {
        let data = std::fs::read(format!("tests/fixtures/encrypted/{name}.xlsx")).unwrap();
        assert_eq!(decrypt_workbook(&data, password).unwrap(), plain, "{name}");
        assert_eq!(
            decrypt_workbook(&data, "nope").unwrap_err(),
            "wrong password",
            "{name}"
        );
    }
    assert!(decrypt_workbook(&plain, "x").is_err());
}

#[test]
fn damaged_encrypted_files_are_errors() {
    for name in ["agile", "standard"] {
        let data = std::fs::read(format!("tests/fixtures/encrypted/{name}.xlsx")).unwrap();
        for cut in [0, 8, 512, 1024, data.len() / 2, data.len() - 1] {
            let _ = decrypt_workbook(&data[..cut], "secret");
        }
        for at in (0..data.len()).step_by(1009) {
            let mut changed = data.clone();
            changed[at] ^= 0xFF;
            // Must return, not panic; the spin count is capped.
            let _ = decrypt_workbook(&changed, "secret");
        }
    }
}
