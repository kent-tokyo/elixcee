//! `elixcee report` over a small workbook with a hand-built VBA project.

use elixcee::reader::{VbaModuleKind, read_vba_modules};
use elixcee::report::{
    VerifyOptions, assess, assess_directory, directory_json, migration_report, to_html,
};
use std::io::Write;
use std::path::{Path, PathBuf};

/// MS-OVBA compression using literals only.
fn compress(data: &[u8]) -> Vec<u8> {
    let mut out = vec![1];
    for chunk in data.chunks(3000) {
        let mut body = Vec::new();
        for group in chunk.chunks(8) {
            body.push(0);
            body.extend_from_slice(group);
        }
        let header = 0xB000 | (body.len() as u16 + 2 - 3);
        out.extend_from_slice(&header.to_le_bytes());
        out.extend(body);
    }
    out
}

fn record(out: &mut Vec<u8>, id: u16, data: &[u8]) {
    out.extend_from_slice(&id.to_le_bytes());
    out.extend_from_slice(&(data.len() as u32).to_le_bytes());
    out.extend_from_slice(data);
}

/// A compound file: `PROJECT` in the root, `dir` and the modules under
/// `VBA`. No mini stream (the cutoff is 0).
fn vba_project(modules: &[(&str, &str, &str)]) -> Vec<u8> {
    let mut dir = Vec::new();
    record(&mut dir, 0x0003, &65001u16.to_le_bytes());
    let mut project = String::new();
    for (name, key, _) in modules {
        project.push_str(&format!("{key}={name}\r\n"));
        record(&mut dir, 0x0019, name.as_bytes());
        record(&mut dir, 0x001A, name.as_bytes());
        record(&mut dir, 0x0031, &0u32.to_le_bytes());
        record(&mut dir, 0x002B, &[]);
    }
    let mut streams = vec![
        ("PROJECT".to_string(), project.into_bytes()),
        ("dir".to_string(), compress(&dir)),
    ];
    for (name, _, source) in modules {
        streams.push((name.to_string(), compress(source.as_bytes())));
    }

    const SECTOR: usize = 512;
    const NONE: u32 = 0xFFFF_FFFF;
    const END: u32 = 0xFFFF_FFFE;
    let entries = streams.len() + 2; // root and the VBA storage
    let dir_sectors = entries.div_ceil(4);
    let mut fat = vec![0xFFFF_FFFDu32];
    let chain = |fat: &mut Vec<u32>, count: usize| {
        let start = fat.len() as u32;
        for i in 0..count {
            fat.push(if i + 1 == count {
                END
            } else {
                start + i as u32 + 1
            });
        }
        start
    };
    let dir_start = chain(&mut fat, dir_sectors);
    let starts: Vec<u32> = streams
        .iter()
        .map(|(_, data)| chain(&mut fat, data.len().div_ceil(SECTOR)))
        .collect();

    // Entry order: root, VBA, then the streams. Siblings chain to the right.
    let entry = |name: &str, kind: u8, right: u32, child: u32, start: u32, size: usize| {
        let mut e = vec![0u8; 128];
        let units: Vec<u8> = name.encode_utf16().flat_map(u16::to_le_bytes).collect();
        e[..units.len()].copy_from_slice(&units);
        e[64..66].copy_from_slice(&(units.len() as u16 + 2).to_le_bytes());
        e[66] = kind;
        e[68..72].copy_from_slice(&NONE.to_le_bytes());
        e[72..76].copy_from_slice(&right.to_le_bytes());
        e[76..80].copy_from_slice(&child.to_le_bytes());
        e[116..120].copy_from_slice(&start.to_le_bytes());
        e[120..128].copy_from_slice(&(size as u64).to_le_bytes());
        e
    };
    let mut directory = entry("Root Entry", 5, NONE, 1, END, 0);
    // VBA is entry 1, PROJECT entry 2 (its sibling), the rest are under VBA.
    directory.extend(entry("VBA", 1, 2, 3, END, 0));
    for (i, (name, data)) in streams.iter().enumerate() {
        let id = i as u32 + 2;
        let right = if i == 0 || i + 1 == streams.len() {
            NONE
        } else {
            id + 1
        };
        directory.extend(entry(name, 2, right, NONE, starts[i], data.len()));
    }

    let mut out = vec![0u8; SECTOR];
    out[..8].copy_from_slice(&[0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1]);
    out[0x1A..0x1C].copy_from_slice(&3u16.to_le_bytes());
    out[0x1E..0x20].copy_from_slice(&9u16.to_le_bytes());
    out[0x20..0x22].copy_from_slice(&6u16.to_le_bytes());
    out[0x30..0x34].copy_from_slice(&dir_start.to_le_bytes());
    out[0x3C..0x40].copy_from_slice(&END.to_le_bytes());
    out[0x44..0x48].copy_from_slice(&END.to_le_bytes());
    for i in 0..109 {
        let value: u32 = if i == 0 { 0 } else { NONE };
        out[0x4C + i * 4..0x50 + i * 4].copy_from_slice(&value.to_le_bytes());
    }
    fat.resize(SECTOR / 4, NONE);
    out.extend(fat.iter().flat_map(|v| v.to_le_bytes()));
    for data in std::iter::once(&directory).chain(streams.iter().map(|(_, d)| d)) {
        out.extend_from_slice(data);
        out.resize(out.len().next_multiple_of(SECTOR), 0);
    }
    out
}

fn workbook(name: &str, formula: &str, vba: Option<&[u8]>) -> PathBuf {
    let path =
        std::env::temp_dir().join(format!("elixcee-report-{name}-{}.xlsm", std::process::id()));
    let mut vm = elixcee::vm::Vm::new();
    vm.set_cell_formula(1, 1, formula).unwrap();
    let plain = path.with_extension("xlsx");
    elixcee::save_workbook(&vm, plain.to_str().unwrap()).unwrap();
    add_part(&plain, &path, vba);
    let _ = std::fs::remove_file(plain);
    path
}

fn add_part(from: &Path, to: &Path, vba: Option<&[u8]>) {
    let mut source = zip::ZipArchive::new(std::fs::File::open(from).unwrap()).unwrap();
    let mut out = zip::ZipWriter::new(std::fs::File::create(to).unwrap());
    for i in 0..source.len() {
        out.raw_copy_file(source.by_index_raw(i).unwrap()).unwrap();
    }
    if let Some(vba) = vba {
        out.start_file(
            "xl/vbaProject.bin",
            zip::write::SimpleFileOptions::default(),
        )
        .unwrap();
        out.write_all(vba).unwrap();
    }
    out.finish().unwrap();
}

#[test]
fn a_workbook_with_nothing_in_the_way_is_ready() {
    let path = workbook("ready", "=SUM(1,2)", None);
    let report = migration_report(path.to_str().unwrap()).unwrap();
    assert_eq!(report.verdict(), "ready", "{}", report.to_plain_text());
    assert_eq!((report.formulas, report.modules), (1, 0));
    let _ = std::fs::remove_file(path);
}

#[test]
fn macros_are_read_and_their_obstacles_reported() {
    let long = "' filler\r\n".repeat(700);
    let main = format!(
        "Attribute VB_Name = \"Module1\"\r\n{long}Sub Main()\r\n  Set x = CreateObject(\"Excel.Application\")\r\n  MsgBox \"hi\"\r\nEnd Sub\r\nFunction Twice(a)\r\n  Twice = a * 2\r\nEnd Function\r\n"
    );
    let vba = vba_project(&[
        ("Module1", "Module", &main),
        (
            "UserForm1",
            "BaseClass",
            "Attribute VB_Name = \"UserForm1\"\r\n",
        ),
    ]);
    let path = workbook("macros", "=Twice(2)+NOSUCHFN(1)", Some(&vba));
    let file = path.to_str().unwrap();

    let modules = read_vba_modules(file).unwrap();
    assert_eq!(modules.len(), 2);
    assert_eq!(modules[0].source, main);
    assert_eq!(modules[1].kind, VbaModuleKind::Form);

    let report = migration_report(file).unwrap();
    let codes: Vec<&str> = report.items.iter().map(|item| item.code).collect();
    assert_eq!(report.verdict(), "blocked");
    assert_eq!(
        codes,
        [
            "external_object",
            "userform",
            "interactive_call",
            "unsupported_function",
            "vba_error",
            "vba_function_in_formula",
        ],
        "{}",
        report.to_plain_text()
    );
    let json: serde_json::Value = serde_json::from_str(&report.to_json()).unwrap();
    assert_eq!(json["verdict"], "blocked");
    assert_eq!(json["procedures"], 2);
    let _ = std::fs::remove_file(path);
}

/// Copy `path` with `from` replaced by `to` in the first worksheet.
fn edit_sheet(path: &Path, from: &str, to: &str) {
    use std::io::Read;
    let copy = path.with_extension("tmp");
    let mut source = zip::ZipArchive::new(std::fs::File::open(path).unwrap()).unwrap();
    let mut out = zip::ZipWriter::new(std::fs::File::create(&copy).unwrap());
    for i in 0..source.len() {
        let mut part = source.by_index(i).unwrap();
        let name = part.name().unwrap().into_owned();
        let mut data = Vec::new();
        part.read_to_end(&mut data).unwrap();
        if name == "xl/worksheets/sheet1.xml" {
            let text = String::from_utf8(data).unwrap();
            assert!(text.contains(from), "{text}");
            data = text.replace(from, to).into_bytes();
        }
        out.start_file(name, zip::write::SimpleFileOptions::default())
            .unwrap();
        out.write_all(&data).unwrap();
    }
    out.finish().unwrap();
    std::fs::rename(copy, path).unwrap();
}

#[test]
fn verify_compares_with_the_saved_values() {
    let path = workbook("verified", "=SUM(1,2)", None);
    let file = path.to_str().unwrap();
    let options = VerifyOptions::default();
    let checked = assess(file, Some(&options)).unwrap();
    assert_eq!(checked.verdict(), "verified", "{}", checked.to_plain_text());
    assert_eq!(assess(file, None).unwrap().verdict(), "ready");

    edit_sheet(&path, "<v>3</v>", "<v>4</v>");
    let checked = assess(file, Some(&options)).unwrap();
    assert_eq!(checked.verdict(), "needs_changes");
    let v = checked.verification.as_ref().unwrap();
    assert_eq!((v.compared, v.mismatched), (1, 1));
    assert_eq!(
        (
            v.mismatches[0].saved.as_str(),
            v.mismatches[0].calculated.as_str()
        ),
        ("4", "3")
    );
    let json: serde_json::Value = serde_json::from_str(&checked.to_json()).unwrap();
    assert_eq!(json["verification"]["mismatched"], 1);
    assert_eq!(json["verdict"], "needs_changes");
    let _ = std::fs::remove_file(path);
}

#[test]
fn verify_runs_the_named_macros() {
    let main = "Attribute VB_Name = \"Module1\"\r\nSub Good()\r\n  Cells(2, 1).Value = 1\r\nEnd Sub\r\nSub Bad()\r\n  Err.Raise 5\r\nEnd Sub\r\n";
    let vba = vba_project(&[("Module1", "Module", main)]);
    let path = workbook("macro-run", "=SUM(1,2)", Some(&vba));
    let file = path.to_str().unwrap();
    let before = std::fs::read(&path).unwrap();

    // Macros that were not run leave the workbook unverified.
    let checked = assess(file, Some(&VerifyOptions::default())).unwrap();
    assert_eq!(checked.verdict(), "ready");

    let mut options = VerifyOptions {
        macros: vec!["Good".to_string()],
        ..Default::default()
    };
    assert_eq!(assess(file, Some(&options)).unwrap().verdict(), "verified");

    options.macros.push("Bad".to_string());
    let checked = assess(file, Some(&options)).unwrap();
    assert_eq!(
        checked.verdict(),
        "needs_changes",
        "{}",
        checked.to_plain_text()
    );
    assert_eq!(checked.report.items[0].code, "macro_failed");
    assert_eq!(std::fs::read(&path).unwrap(), before);
    let _ = std::fs::remove_file(path);
}

#[test]
fn comments_strings_and_events_are_told_apart() {
    let main = "Attribute VB_Name = \"ThisWorkbook\"\r\nPrivate Sub Workbook_SheetActivate(ByVal Sh As Object)\r\n  s = \"CreateObject(\"\"x\"\") SendKeys\"  ' Declare SendKeys\r\nEnd Sub\r\n";
    let vba = vba_project(&[("ThisWorkbook", "Document", main)]);
    let path = workbook("events", "=SUM(1,2)", Some(&vba));
    let report = migration_report(path.to_str().unwrap()).unwrap();
    let codes: Vec<&str> = report.items.iter().map(|item| item.code).collect();
    assert_eq!(codes, ["event_handler"], "{}", report.to_plain_text());
    let _ = std::fs::remove_file(path);
}

#[test]
fn a_folder_is_reported_past_unreadable_files() {
    let dir = std::env::temp_dir().join(format!("elixcee-report-dir-{}", std::process::id()));
    std::fs::create_dir_all(dir.join("sub")).unwrap();
    let good = workbook("in-dir", "=SUM(1,2)", None);
    std::fs::rename(good, dir.join("sub/good.xlsm")).unwrap();
    std::fs::write(dir.join("bad<name>.xlsx"), b"PK\x03\x04 not a workbook").unwrap();
    std::fs::write(dir.join("notes.txt"), b"ignored").unwrap();

    let entries = assess_directory(dir.to_str().unwrap(), None).unwrap();
    let verdicts: Vec<&str> = entries.iter().map(|e| e.verdict()).collect();
    assert_eq!(verdicts, ["unreadable", "ready"]);
    let json: serde_json::Value = serde_json::from_str(&directory_json(&entries)).unwrap();
    assert_eq!(json["summary"]["ready"], 1);
    let html = to_html(&entries);
    assert!(html.contains("bad&lt;name&gt;.xlsx"), "{html}");
    assert!(!html.contains("<name>"));
    let _ = std::fs::remove_dir_all(dir);
}
