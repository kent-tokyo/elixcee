use super::{copy_raw_zip_entry, read_raw_zip_entries, read_raw_zip_entry_if_present};
use std::io::{Cursor, Write};
use zip::write::SimpleFileOptions;

struct ShortWriter {
    bytes: Vec<u8>,
    limit: usize,
}

impl Write for ShortWriter {
    fn write(&mut self, input: &[u8]) -> std::io::Result<usize> {
        let count = input.len().min(self.limit.saturating_sub(self.bytes.len()));
        self.bytes.extend_from_slice(&input[..count]);
        Ok(count)
    }

    fn flush(&mut self) -> std::io::Result<()> {
        Ok(())
    }
}

fn archive_bytes() -> Vec<u8> {
    let mut writer = zip::ZipWriter::new(Cursor::new(Vec::new()));
    writer
        .start_file("xl/media/image1.bin", SimpleFileOptions::default())
        .unwrap();
    writer.write_all(b"payload").unwrap();
    writer.finish().unwrap().into_inner()
}

#[test]
fn read_index_keeps_deferred_payloads_out_of_memory() {
    let mut writer = zip::ZipWriter::new(Cursor::new(Vec::new()));
    writer
        .start_file("xl/worksheets/sheet1.xml", SimpleFileOptions::default())
        .unwrap();
    writer.write_all(b"<worksheet/>").unwrap();
    writer
        .start_file("xl/media/image1.bin", SimpleFileOptions::default())
        .unwrap();
    let payload: Vec<u8> = (0..1024 * 1024).map(|i| (i % 251) as u8).collect();
    writer.write_all(&payload).unwrap();
    let bytes = writer.finish().unwrap().into_inner();

    let path = std::env::temp_dir().join(format!(
        "elixcee-raw-zip-{}-{}.xlsx",
        std::process::id(),
        std::thread::current().name().unwrap_or("test")
    ));
    std::fs::write(&path, bytes).unwrap();
    let entries = read_raw_zip_entries(path.to_str().unwrap()).unwrap();
    std::fs::remove_file(&path).unwrap();

    assert_eq!(
        entries.get("xl/worksheets/sheet1.xml").unwrap(),
        b"<worksheet/>"
    );
    assert!(entries.get("xl/media/image1.bin").unwrap().is_empty());
}

#[test]
fn copies_deferred_entry_without_changing_payload() {
    let mut archive = zip::ZipArchive::new(Cursor::new(archive_bytes())).unwrap();
    let mut output = Vec::new();
    copy_raw_zip_entry(&mut archive, "xl/media/image1.bin", &mut output).unwrap();
    assert_eq!(output, b"payload");
}

#[test]
fn reads_only_the_requested_entry() {
    let mut writer = zip::ZipWriter::new(Cursor::new(Vec::new()));
    writer
        .start_file("xl/workbook.xml", SimpleFileOptions::default())
        .unwrap();
    writer.write_all(b"<workbook/>").unwrap();
    writer
        .start_file("xl/worksheets/sheet1.xml", SimpleFileOptions::default())
        .unwrap();
    let payload: Vec<u8> = (0..1024 * 1024).map(|i| (i % 251) as u8).collect();
    writer.write_all(&payload).unwrap();
    let bytes = writer.finish().unwrap().into_inner();
    let path = std::env::temp_dir().join(format!(
        "elixcee-raw-entry-{}-{}.xlsx",
        std::process::id(),
        std::thread::current().name().unwrap_or("test")
    ));
    std::fs::write(&path, bytes).unwrap();

    let workbook = read_raw_zip_entry_if_present(path.to_str().unwrap(), "xl/workbook.xml")
        .unwrap()
        .unwrap();

    std::fs::remove_file(&path).unwrap();
    assert_eq!(workbook, b"<workbook/>");
}

#[test]
fn rejects_a_destination_that_cannot_accept_the_full_payload() {
    let mut archive = zip::ZipArchive::new(Cursor::new(archive_bytes())).unwrap();
    let mut output = ShortWriter {
        bytes: Vec::new(),
        limit: 3,
    };
    let error = copy_raw_zip_entry(&mut archive, "xl/media/image1.bin", &mut output);
    assert!(error.is_err());
    assert_eq!(output.bytes, b"pay");
}
