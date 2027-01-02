//! Downstream coverage for https://github.com/zip-rs/zip2/issues/1436.
//! cargo test -p elixcee --test zip64_xlsx -- --include-ignored
use elixcee::reader::{SheetCell, read_workbook_from_bytes};
use std::io::{Cursor, Read, Write};
use zip::{ZipArchive, ZipWriter, write::SimpleFileOptions};

fn workbook(name_len: usize) -> Vec<u8> {
    let source = include_bytes!("fixtures/e2e/source.xlsx");
    let mut input = ZipArchive::new(Cursor::new(source)).unwrap();
    let mut out = ZipWriter::new(Cursor::new(Vec::new()));
    let options = SimpleFileOptions::default().compression_method(zip::CompressionMethod::Deflated);
    let old = "xl/worksheets/sheet1.xml";
    let new = old.replace('1', &"1".repeat(name_len - old.len() + 1));
    assert_eq!(new.len(), name_len);
    out.start_file(&new, options).unwrap();
    std::io::copy(&mut input.by_name(old).unwrap(), &mut out).unwrap();
    for i in 0..input.len() {
        let mut part = input.by_index(i).unwrap();
        let name = part.name().unwrap();
        if name == old {
            continue;
        }
        out.start_file(name.as_ref(), options).unwrap();
        if matches!(
            name.as_ref(),
            "[Content_Types].xml" | "xl/_rels/workbook.xml.rels"
        ) {
            let mut xml = String::new();
            part.read_to_string(&mut xml).unwrap();
            out.write_all(
                xml.replace("sheet1.xml", new.rsplit('/').next().unwrap())
                    .as_bytes(),
            )
            .unwrap();
        } else {
            std::io::copy(&mut part, &mut out).unwrap();
        }
    }
    out.finish().unwrap().into_inner()
}

// Insert a 56-byte ZIP64 end record and 20-byte locator. Keep the ordinary
// end record's actual counts, size and offset (no sentinel values).
fn add_zip64(bytes: &mut Vec<u8>, name_len: usize) {
    let offset = bytes.len() - 22;
    let end = bytes.split_off(offset);
    assert_eq!(&end[..4], b"PK\x05\x06");
    let count = u16::from_le_bytes(end[10..12].try_into().unwrap());
    let size = u32::from_le_bytes(end[12..16].try_into().unwrap());
    let start = u32::from_le_bytes(end[16..20].try_into().unwrap());
    // Only the 30-byte case puts the second header exactly 76 bytes in.
    let second = start as usize + 46 + name_len;
    assert_eq!(&bytes[second..second + 4], b"PK\x01\x02");
    bytes.extend_from_slice(b"PK\x06\x06");
    bytes.extend(44u64.to_le_bytes());
    bytes.extend([45, 0, 45, 0]);
    bytes.extend([0; 8]);
    for value in [
        u64::from(count),
        u64::from(count),
        u64::from(size),
        u64::from(start),
    ] {
        bytes.extend(value.to_le_bytes());
    }
    bytes.extend_from_slice(b"PK\x06\x07");
    bytes.extend(0u32.to_le_bytes());
    bytes.extend((offset as u64).to_le_bytes());
    bytes.extend(1u32.to_le_bytes());
    assert_eq!(bytes.len(), offset + 76);
    bytes.extend(end);
}

fn check(name_len: usize, zip64: bool) {
    let mut bytes = workbook(name_len);
    if zip64 {
        add_zip64(&mut bytes, name_len);
    }
    let book = read_workbook_from_bytes(&bytes)
        .unwrap_or_else(|e| panic!("name_len={name_len}, zip64={zip64}: {e}"));
    assert!(
        matches!(book.sheets[0].sheet.cells.get(&(1,1)), Some(SheetCell::Str(s)) if s.as_str() == "Name")
    );
}

#[test]
fn ordinary_zip_and_neighboring_zip64_lengths() {
    for len in 29..=31 {
        check(len, false);
    }
    for len in [29, 31] {
        check(len, true);
    }
}

#[test]
#[ignore = "zip-rs/zip2#1436: enable once the locked zip includes #1437"]
fn zip64_first_directory_entry_is_76_bytes() {
    check(30, true);
}
