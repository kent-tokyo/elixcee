//! Native Rust XLSX benchmark worker: elixcee vs calamine, rust_xlsxwriter and
//! umya-spreadsheet.
//!
//!     elixcee-rust-native-bench <op> <library> <rows> <repeat> <input.xlsx> <out-dir>
//!
//! One `<op>/<library>` per process, so allocator state and peak RSS belong to
//! that library alone. Prints one JSON line. Every timed result is checked:
//! readers must return the exact values the generator wrote, writers' files are
//! read back with calamine and checked the same way, and the edit case checks
//! the edited cell and the untouched data. Timings include everything the
//! caller waits for (building values, parsing, zip, file I/O) but no fsync.
use std::path::Path;
use std::time::Instant;

const COLUMNS: u32 = 10;

/// Same shape as compat/benchmarks/python_libraries.py: a header row, then
/// N rows of int, float and short (repeating) string columns in rotation.
#[derive(Clone, Debug, PartialEq)]
enum V {
    I(i64),
    F(f64),
    S(String),
}

fn cell(row: u32, col: u32) -> V {
    // row 0 is the header, data rows are 1..=N, col 0-based.
    if row == 0 {
        return V::S(format!("h{col}"));
    }
    let r = (row - 1) as i64;
    match col % 3 {
        0 => V::I(r * COLUMNS as i64 + col as i64),
        1 => V::F((r + col as i64) as f64 / 8.0),
        _ => V::S(format!("s{}-{col}", r % 1000)),
    }
}

/// Order-independent digest of a sheet: (cells, sum of numbers, total string
/// bytes, position-weighted hash). Ints and floats both count as numbers since
/// XLSX stores every number as a double.
#[derive(Debug, Default, PartialEq)]
struct Digest {
    cells: u64,
    number_sum: f64,
    string_bytes: u64,
    hash: u64,
}

impl Digest {
    fn add_num(&mut self, row: u32, col: u32, n: f64) {
        self.cells += 1;
        self.number_sum += n;
        self.hash = self.hash.wrapping_add(mix(row, col) ^ n.to_bits());
    }
    fn add_str(&mut self, row: u32, col: u32, s: &str) {
        self.cells += 1;
        self.string_bytes += s.len() as u64;
        let mut h: u64 = 0xcbf29ce484222325;
        for b in s.bytes() {
            h = (h ^ b as u64).wrapping_mul(0x100000001b3);
        }
        self.hash = self.hash.wrapping_add(mix(row, col) ^ h);
    }
}

fn mix(row: u32, col: u32) -> u64 {
    ((row as u64) << 20 | col as u64).wrapping_mul(0x9E3779B97F4A7C15)
}

/// 0-based row/col digest of the generated data.
fn expected(rows: u32) -> Digest {
    let mut d = Digest::default();
    for r in 0..=rows {
        for c in 0..COLUMNS {
            match cell(r, c) {
                V::I(n) => d.add_num(r, c, n as f64),
                V::F(f) => d.add_num(r, c, f),
                V::S(s) => d.add_str(r, c, &s),
            }
        }
    }
    d
}

fn calamine_digest(path: &Path) -> Digest {
    use calamine::{Data, Reader, Xlsx, open_workbook};
    let mut wb: Xlsx<_> = open_workbook(path).expect("calamine open");
    let name = wb.sheet_names()[0].clone();
    let range = wb.worksheet_range(&name).expect("calamine range");
    let (r0, c0) = range.start().unwrap_or((0, 0));
    let mut d = Digest::default();
    for (r, row) in range.rows().enumerate() {
        for (c, v) in row.iter().enumerate() {
            let (r, c) = (r as u32 + r0, c as u32 + c0);
            match v {
                Data::Int(n) => d.add_num(r, c, *n as f64),
                Data::Float(f) => d.add_num(r, c, *f),
                Data::String(s) => d.add_str(r, c, s),
                Data::Empty => {}
                other => panic!("unexpected calamine value {other:?}"),
            }
        }
    }
    d
}

fn elixcee_values_digest(path: &Path) -> Digest {
    use elixcee::reader::{CellValueRef, read_values};
    let values = read_values(path.to_str().unwrap(), None).expect("elixcee read_values");
    let mut d = Digest::default();
    for (r, c, v) in values.iter() {
        let (r, c) = (r - 1, c - 1);
        match v {
            CellValueRef::Int(n) => d.add_num(r, c, n as f64),
            CellValueRef::Float(f) => d.add_num(r, c, f),
            CellValueRef::Str(s) => d.add_str(r, c, s),
            other => panic!("unexpected elixcee value {other:?}"),
        }
    }
    d
}

fn variant_digest(d: &mut Digest, r: u32, c: u32, v: &elixcee::types::Variant) {
    use elixcee::types::Variant;
    match v {
        Variant::Integer(n) => d.add_num(r, c, *n as f64),
        Variant::Float(f) => d.add_num(r, c, *f),
        Variant::Str(s) => d.add_str(r, c, s),
        Variant::Empty => {}
        other => panic!("unexpected elixcee value {other:?}"),
    }
}

fn elixcee_workbook_digest(path: &Path) -> Digest {
    use elixcee::reader::{SheetCell, read_workbook};
    let sheets = read_workbook(path.to_str().unwrap()).expect("elixcee read_workbook");
    let mut d = Digest::default();
    for ((r, c), v) in &sheets[0].cells {
        let (r, c) = (r - 1, c - 1);
        match v {
            SheetCell::Integer(n) => d.add_num(r, c, *n as f64),
            SheetCell::Float(f) => d.add_num(r, c, *f),
            SheetCell::Str(s) => d.add_str(r, c, s),
            _ => panic!("unexpected elixcee value"),
        }
    }
    d
}

fn elixcee_vm_digest(vm: &elixcee::vm::Vm, rows: u32) -> Digest {
    let sheet = vm.sheet_names()[0].clone();
    let grid = vm.read_rect(&sheet, 1, 1, rows + 1, COLUMNS);
    let mut d = Digest::default();
    for (r, row) in grid.iter().enumerate() {
        for (c, v) in row.iter().enumerate() {
            variant_digest(&mut d, r as u32, c as u32, v);
        }
    }
    d
}

fn umya_digest(book: &umya_spreadsheet::Workbook) -> Digest {
    let sheet = book.sheet(0).expect("umya sheet");
    let mut d = Digest::default();
    for cell in sheet.cells() {
        let coord = cell.coordinate();
        let (r, c) = (coord.row_num() - 1, coord.col_num() - 1);
        let raw = cell.value();
        if cell.data_type() == "s" || cell.data_type() == "str" || cell.data_type() == "inlineStr" {
            d.add_str(r, c, &raw);
        } else {
            d.add_num(r, c, raw.parse::<f64>().expect("umya number"));
        }
    }
    d
}

// ── writers ─────────────────────────────────────────────────────────────────

fn write_elixcee(rows: u32, out: &Path) {
    use elixcee::types::Variant;
    let grid: Vec<Vec<Variant>> = (0..=rows)
        .map(|r| {
            (0..COLUMNS)
                .map(|c| match cell(r, c) {
                    V::I(n) => Variant::Integer(n),
                    V::F(f) => Variant::Float(f),
                    V::S(s) => Variant::Str(s.into()),
                })
                .collect()
        })
        .collect();
    let mut vm = elixcee::vm::Vm::new();
    let sheet = vm.sheet_names()[0].clone();
    vm.write_rect(&sheet, (1, 1), &grid);
    drop(grid);
    elixcee::save_workbook_fast(&vm, out.to_str().unwrap()).expect("elixcee save");
}

fn write_elixcee_stream(rows: u32, out: &Path) {
    use elixcee::types::Variant;
    let mut writer = elixcee::stream_writer::XlsxStreamWriter::create(out.to_str().unwrap())
        .expect("elixcee stream create");
    let mut row_values = Vec::with_capacity(COLUMNS as usize);
    for r in 0..=rows {
        row_values.clear();
        row_values.extend((0..COLUMNS).map(|c| match cell(r, c) {
            V::I(n) => Variant::Integer(n),
            V::F(f) => Variant::Float(f),
            V::S(s) => Variant::Str(s.into()),
        }));
        writer
            .append_row(&row_values)
            .expect("elixcee stream append");
    }
    writer.finish_fast().expect("elixcee stream finish");
}

fn write_rust_xlsxwriter(rows: u32, out: &Path, mode: &str) {
    let mut wb = rust_xlsxwriter::Workbook::new();
    let ws = match mode {
        "constant_memory" => wb.add_worksheet_with_constant_memory().unwrap(),
        "low_memory" => wb.add_worksheet_with_low_memory().unwrap(),
        _ => wb.add_worksheet(),
    };
    for r in 0..=rows {
        for c in 0..COLUMNS {
            match cell(r, c) {
                V::I(n) => ws.write_number(r, c as u16, n as f64).map(|_| ()),
                V::F(f) => ws.write_number(r, c as u16, f).map(|_| ()),
                V::S(s) => ws.write_string(r, c as u16, s).map(|_| ()),
            }
            .expect("rust_xlsxwriter write");
        }
    }
    wb.save(out).expect("rust_xlsxwriter save");
}

fn write_umya(rows: u32, out: &Path) {
    let mut book = umya_spreadsheet::new_file();
    let ws = book.sheet_mut(0).expect("umya sheet");
    for r in 0..=rows {
        for c in 0..COLUMNS {
            let target = ws.cell_mut((c + 1, r + 1));
            match cell(r, c) {
                V::I(n) => target.set_value_number(n as f64),
                V::F(f) => target.set_value_number(f),
                V::S(s) => target.set_value_string(s),
            };
        }
    }
    umya_spreadsheet::writer::xlsx::write(&book, out).expect("umya write");
}

// ── one timed run ───────────────────────────────────────────────────────────

/// Runs `op/lib` once and returns the digest it must match.
fn run(op: &str, lib: &str, rows: u32, input: &Path, out: &Path) -> Digest {
    match (op, lib) {
        ("write", "elixcee") => {
            write_elixcee(rows, out);
            Digest::default()
        }
        ("write", "elixcee-stream") => {
            write_elixcee_stream(rows, out);
            Digest::default()
        }
        ("write", "rust_xlsxwriter") => {
            write_rust_xlsxwriter(rows, out, "default");
            Digest::default()
        }
        ("write", "rust_xlsxwriter-constant_memory") => {
            write_rust_xlsxwriter(rows, out, "constant_memory");
            Digest::default()
        }
        ("write", "rust_xlsxwriter-low_memory") => {
            write_rust_xlsxwriter(rows, out, "low_memory");
            Digest::default()
        }
        ("write", "umya-spreadsheet") => {
            write_umya(rows, out);
            Digest::default()
        }
        ("read", "calamine") => calamine_digest(input),
        ("read", "elixcee-read_values") => elixcee_values_digest(input),
        ("read", "elixcee-read_workbook") => elixcee_workbook_digest(input),
        ("read", "elixcee-load_workbook") => {
            let mut vm = elixcee::vm::Vm::new();
            vm.load_workbook_file(input.to_str().unwrap())
                .expect("elixcee load");
            elixcee_vm_digest(&vm, rows)
        }
        ("read", "umya-spreadsheet") => {
            umya_digest(&umya_spreadsheet::reader::xlsx::read(input).expect("umya read"))
        }
        // Open, change one cell, save: the round trip only full-model libraries offer.
        ("edit", "elixcee") => {
            let mut vm = elixcee::vm::Vm::new();
            vm.load_workbook_file(input.to_str().unwrap())
                .expect("elixcee load");
            let sheet = vm.sheet_names()[0].clone();
            vm.set_active_sheet(&sheet).unwrap();
            vm.set_cell_value(1, 1, elixcee::types::Variant::Str("edited".into()))
                .unwrap();
            elixcee::save_workbook_fast(&vm, out.to_str().unwrap()).expect("elixcee save");
            Digest::default()
        }
        ("edit", "umya-spreadsheet") => {
            let mut book = umya_spreadsheet::reader::xlsx::read(input).expect("umya read");
            book.sheet_mut(0)
                .unwrap()
                .cell_mut((1, 1))
                .set_value_string("edited");
            umya_spreadsheet::writer::xlsx::write(&book, out).expect("umya write");
            Digest::default()
        }
        _ => panic!("unknown op/library {op}/{lib}"),
    }
}

fn verify(op: &str, rows: u32, got: Digest, out: &Path) {
    match op {
        "read" => assert_eq!(got, expected(rows), "reader returned wrong values"),
        "write" => assert_eq!(
            calamine_digest(out),
            expected(rows),
            "writer wrote wrong values"
        ),
        "edit" => {
            let mut want = expected(rows);
            // A1 ("h0") became "edited".
            want.string_bytes = want.string_bytes - 2 + 6;
            let mut fix = Digest::default();
            fix.add_str(0, 0, "h0");
            want.hash = want.hash.wrapping_sub(fix.hash);
            let mut fix = Digest::default();
            fix.add_str(0, 0, "edited");
            want.hash = want.hash.wrapping_add(fix.hash);
            assert_eq!(calamine_digest(out), want, "edit lost or changed data");
        }
        _ => unreachable!(),
    }
}

fn peak_rss_kib() -> i64 {
    let mut usage: libc::rusage = unsafe { std::mem::zeroed() };
    unsafe { libc::getrusage(libc::RUSAGE_SELF, &mut usage) };
    // macOS reports ru_maxrss in bytes, Linux in KiB.
    if cfg!(target_os = "macos") {
        usage.ru_maxrss / 1024
    } else {
        usage.ru_maxrss
    }
}

fn main() {
    let args: Vec<String> = std::env::args().collect();
    if args.len() == 3 && args[1] == "make-input" {
        // The shared reader/editor input, written once by rust_xlsxwriter
        // (shared strings, the layout Excel itself writes).
        let rows: u32 = args[2].parse().unwrap();
        let out = format!("input-{rows}.xlsx");
        write_rust_xlsxwriter(rows, Path::new(&out), "default");
        println!("{out}");
        return;
    }
    if args.len() == 4 && args[1] == "verify-file" {
        // Check a file written by another worker (e.g. the JVM one).
        let rows: u32 = args[2].parse().unwrap();
        verify("write", rows, Digest::default(), Path::new(&args[3]));
        println!("ok");
        return;
    }
    assert_eq!(
        args.len(),
        7,
        "usage: <op> <library> <rows> <repeat> <input.xlsx> <out-dir>"
    );
    let (op, lib) = (args[1].as_str(), args[2].as_str());
    let rows: u32 = args[3].parse().unwrap();
    let repeat: usize = args[4].parse().unwrap();
    let input = Path::new(&args[5]);
    let out = Path::new(&args[6]).join(format!("{op}-{lib}-{rows}.xlsx"));
    let mut samples = Vec::with_capacity(repeat);
    let mut digests = Vec::with_capacity(repeat);
    for _ in 0..repeat {
        let _ = std::fs::remove_file(&out);
        let start = Instant::now();
        digests.push(run(op, lib, rows, input, &out));
        samples.push(start.elapsed().as_secs_f64());
    }
    // Peak RSS of the timed runs only: verification reads files back below.
    let peak_rss = peak_rss_kib();
    // Every reader result is checked; the (deterministic) output of the last
    // write/edit run is read back.
    for (index, digest) in digests.into_iter().enumerate() {
        if op == "read" || index == 0 {
            verify(op, rows, digest, &out);
        }
    }
    let size = std::fs::metadata(&out).map(|m| m.len()).unwrap_or(0);
    let _ = std::fs::remove_file(&out);
    let list: Vec<String> = samples.iter().map(|s| format!("{s:.6}")).collect();
    println!(
        "{{\"op\":\"{op}\",\"library\":\"{lib}\",\"rows\":{rows},\"cells\":{},\"samples_s\":[{}],\"peak_rss_kib\":{},\"output_bytes\":{size}}}",
        (rows + 1) * COLUMNS,
        list.join(","),
        peak_rss
    );
}
