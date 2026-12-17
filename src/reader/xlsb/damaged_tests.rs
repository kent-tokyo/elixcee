//! Every binary part of the `.xlsb` fixtures cut short and with single bytes
//! overwritten, and every formula token on its own: a damaged file must be
//! refused or read partially, never panic.

use super::*;
use std::hint::black_box;

fn parts(path: &str) -> Vec<(String, Vec<u8>)> {
    let file = std::fs::File::open(path).unwrap();
    let mut archive = ZipArchive::new(file).unwrap();
    let mut out = Vec::new();
    for index in 0..archive.len() {
        let mut entry = archive.by_index(index).unwrap();
        let name = entry.name().unwrap().to_string();
        if name.ends_with(".bin") {
            let mut bytes = Vec::new();
            entry.read_to_end(&mut bytes).unwrap();
            out.push((name, bytes));
        }
    }
    out
}

/// `bytes` cut short (at every byte near the start, then every 7th) and with
/// one byte set to 0x00 or 0xFF (every 3rd position).
fn damaged(bytes: &[u8]) -> Vec<Vec<u8>> {
    let mut out: Vec<Vec<u8>> = (0..bytes.len())
        .filter(|&cut| cut < 512 || cut % 7 == 0)
        .map(|cut| bytes[..cut].to_vec())
        .collect();
    for at in (0..bytes.len()).step_by(3) {
        for value in [0x00, 0xFF] {
            let mut copy = bytes.to_vec();
            copy[at] = value;
            out.push(copy);
        }
    }
    out
}

#[test]
fn binary_parts_never_panic_when_damaged() {
    let dir = concat!(env!("CARGO_MANIFEST_DIR"), "/tests/fixtures/xlsb");
    let mut runs = 0usize;
    for fixture in std::fs::read_dir(dir).unwrap() {
        let path = fixture.unwrap().path();
        if path.extension().and_then(|e| e.to_str()) != Some("xlsb") {
            continue;
        }
        let parts = parts(path.to_str().unwrap());
        let workbook = parts
            .iter()
            .find(|(name, _)| name == "xl/workbook.bin")
            .and_then(|(_, bytes)| parse_workbook(bytes).ok())
            .expect("fixture workbook parses");
        let strings = parts
            .iter()
            .find(|(name, _)| name == "xl/sharedStrings.bin")
            .and_then(|(_, bytes)| parse_shared_strings(bytes).ok())
            .unwrap_or_default();
        let context = FormulaContext {
            dialect: Dialect::Xlsb,
            sheets: &workbook.extern_sheets,
            names: &workbook.names,
            extern_names: &[],
            biff5_sheets: &[],
            codepage: 0,
        };
        for (name, bytes) in &parts {
            let parsed = name == "xl/workbook.bin"
                || name == "xl/sharedStrings.bin"
                || name == "xl/styles.bin"
                || name.starts_with("xl/worksheets/sheet");
            if !parsed {
                continue;
            }
            // the first 4 KB of a large sheet covers its record kinds
            for broken in damaged(&bytes[..bytes.len().min(4096)]) {
                match name.as_str() {
                    "xl/workbook.bin" => {
                        black_box(parse_workbook(&broken).is_ok());
                    }
                    "xl/sharedStrings.bin" => {
                        black_box(parse_shared_strings(&broken).is_ok());
                    }
                    "xl/styles.bin" => {
                        black_box(parse_styles(&broken).is_ok());
                    }
                    other if other.starts_with("xl/worksheets/") => {
                        black_box(parse_worksheet(&broken, &strings, &context).is_ok());
                    }
                    _ => {}
                }
                runs += 1;
            }
        }
    }
    assert!(runs > 1000, "runs {runs}");
}

#[test]
fn every_formula_token_decodes_or_is_refused() {
    let sheets = [
        Some("Sheet1".to_string()),
        None,
        Some("My Sheet".to_string()),
    ];
    let names = ["Rate".to_string()];
    for dialect in [Dialect::Xlsb, Dialect::Biff8] {
        let context = FormulaContext {
            dialect,
            sheets: &sheets,
            names: &names,
            extern_names: &[],
            biff5_sheets: &[],
            codepage: 0,
        };
        // two plain numbers first, so binary operators and calls have operands
        let operands = [0x1E, 1, 0, 0x1E, 2, 0];
        let tails: [&[u8]; 4] = [
            &[0; 16],
            &[1, 0, 0, 0, 2, 0, 0, 0, 3, 0, 0xC0, 4, 0, 0xC0, 0, 0],
            &[0xFF; 16],
            &[2, 0, 1, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0],
        ];
        let mut decoded = 0usize;
        for ptg in 0..=255u8 {
            for tail in tails {
                for prefix in [&operands[..], &[]] {
                    let mut rgce = prefix.to_vec();
                    rgce.push(ptg);
                    rgce.extend_from_slice(tail);
                    for len in [prefix.len() + 1, rgce.len()] {
                        for cell in [(0, 0), (5, 3)] {
                            if ptg::decode(&rgce[..len], cell, &context).is_some() {
                                decoded += 1;
                            }
                        }
                    }
                }
            }
        }
        assert!(decoded > 50, "decoded {decoded}");
    }
}
