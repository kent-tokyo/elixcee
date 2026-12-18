//! Checks one real-world workbook end to end and prints one JSON line.
//!
//! Driven by `compat/realworld/run.py`, which runs this once per file in its
//! own process (so a panic, abort or hang affects only that file).
//!
//! Stages, each reported separately:
//! 1. `read`   – `reader::read_workbook` (values + formulas as saved by the producer)
//! 2. `load`   – `Vm::load_workbook_file`
//! 3. `recalc` – `recalculate_all`, then every formula cell is compared with the
//!    cached value the producing application stored in the file
//! 4. `save`   – a fresh load is saved (no edits) and read back; values and
//!    formulas must survive the round trip
use elixcee::{reader, save_workbook, types::Variant, vm::Vm};
use std::collections::BTreeMap;
use std::time::Instant;

#[derive(Debug, Clone, PartialEq)]
enum V {
    Num(f64),
    Str(String),
    Bool(bool),
    Err(String),
    Empty,
    Other(String),
}

fn from_cell(c: &reader::SheetCell) -> V {
    match c {
        reader::SheetCell::Integer(n) => V::Num(*n as f64),
        reader::SheetCell::Float(n) => V::Num(*n),
        reader::SheetCell::Str(s) => V::Str(s.clone().into()),
        reader::SheetCell::Bool(b) => V::Bool(*b),
        reader::SheetCell::Error(e) => V::Err(format!("{e:?}")),
    }
}

fn from_variant(v: &Variant) -> V {
    match v {
        Variant::Integer(n) => V::Num(*n as f64),
        Variant::Float(n) => V::Num(*n),
        Variant::Date(n) => V::Num(*n as f64),
        Variant::Str(s) => V::Str(s.clone().into()),
        Variant::Boolean(b) => V::Bool(*b),
        Variant::Error(e) => V::Err(format!("{e:?}")),
        Variant::Empty => V::Empty,
        other => V::Other(format!("{other:?}")),
    }
}

fn same(a: &V, b: &V) -> bool {
    match (a, b) {
        (V::Num(x), V::Num(y)) => x == y || (x - y).abs() <= 1e-9 * x.abs().max(y.abs()).max(1.0),
        // An empty string and an empty cell are the same thing on screen.
        (V::Str(s), V::Empty) | (V::Empty, V::Str(s)) => s.is_empty(),
        // A formula returning 0 from an empty reference is often cached as "".
        _ => a == b,
    }
}

fn esc(s: &str) -> String {
    let mut out = String::with_capacity(s.len() + 2);
    out.push('"');
    for ch in s.chars() {
        match ch {
            '"' => out.push_str("\\\""),
            '\\' => out.push_str("\\\\"),
            '\n' => out.push_str("\\n"),
            '\r' => out.push_str("\\r"),
            '\t' => out.push_str("\\t"),
            c if (c as u32) < 0x20 => out.push_str(&format!("\\u{:04x}", c as u32)),
            c => out.push(c),
        }
    }
    out.push('"');
    out
}

fn short(v: &V) -> String {
    let s = format!("{v:?}");
    if s.chars().count() > 80 {
        s.chars().take(80).collect::<String>() + "…"
    } else {
        s
    }
}

fn col_name(mut c: u32) -> String {
    let mut s = Vec::new();
    while c > 0 {
        let r = (c - 1) % 26;
        s.push((b'A' + r as u8) as char);
        c = (c - 1) / 26;
    }
    s.iter().rev().collect()
}

struct Out(BTreeMap<&'static str, String>);
impl Out {
    fn s(&mut self, k: &'static str, v: &str) {
        self.0.insert(k, esc(v));
    }
    fn n(&mut self, k: &'static str, v: impl ToString) {
        self.0.insert(k, v.to_string());
    }
    fn raw(&mut self, k: &'static str, v: String) {
        self.0.insert(k, v);
    }
    fn print(&self) {
        let body: Vec<String> = self.0.iter().map(|(k, v)| format!("\"{k}\":{v}")).collect();
        println!("{{{}}}", body.join(","));
    }
}

fn main() {
    let args: Vec<String> = std::env::args().collect();
    let path = &args[1];
    let out_path = &args[2];
    let mut out = Out(BTreeMap::new());
    out.s("file", path);

    // 1. read
    let t = Instant::now();
    let original = match reader::read_workbook(path) {
        Ok(s) => s,
        Err(e) => {
            out.s("read_error", &e);
            out.print();
            return;
        }
    };
    out.n("read_ms", t.elapsed().as_millis());
    out.n("sheets", original.len());
    out.n(
        "cells",
        original.iter().map(|s| s.cells.len()).sum::<usize>(),
    );
    out.n(
        "formulas",
        original.iter().map(|s| s.formulas.len()).sum::<usize>(),
    );
    let has_cjk = original.iter().any(|s| {
        s.name.chars().any(is_cjk)
            || s.cells.values().any(|c| match c {
                reader::SheetCell::Str(t) => t.chars().any(is_cjk),
                _ => false,
            })
    });
    out.n("cjk", has_cjk);

    // 2. load
    let t = Instant::now();
    let mut vm = Vm::new();
    if let Err(e) = vm.load_workbook_file(path) {
        out.s("load_error", &e);
        out.print();
        return;
    }
    out.n("load_ms", t.elapsed().as_millis());

    // 3. recalc vs cached values
    let t = Instant::now();
    match vm.recalculate_all() {
        Err(e) => out.s("recalc_error", &e),
        Ok(()) => {
            out.n("recalc_ms", t.elapsed().as_millis());
            let (mut checked, mut matched) = (0usize, 0usize);
            let mut samples = Vec::new();
            let mut funcs: BTreeMap<String, usize> = BTreeMap::new();
            for sheet in &original {
                let Some(cells) = vm.get_sheet_cells(&sheet.name) else {
                    continue;
                };
                for (pos, formula) in &sheet.formulas {
                    // Only cells whose cached value was saved; formulas with no
                    // cached value (never calculated by the producer) are skipped.
                    let Some(cached) = sheet.cells.get(pos) else {
                        continue;
                    };
                    let cached = from_cell(cached);
                    // A spilled or array result is compared at its anchor cell,
                    // which is what the producer cached there.
                    let got = match cells.get(pos).map(|c| &c.value) {
                        Some(Variant::Array(items)) => {
                            items.first().map(from_variant).unwrap_or(V::Empty)
                        }
                        Some(v) => from_variant(v),
                        None => V::Empty,
                    };
                    checked += 1;
                    if same(&cached, &got) {
                        matched += 1;
                    } else {
                        for f in formula_functions(formula) {
                            *funcs.entry(f).or_default() += 1;
                        }
                        if samples.len() < 8 {
                            samples.push(format!(
                                "{{\"cell\":{},\"formula\":{},\"cached\":{},\"got\":{}}}",
                                esc(&format!("{}!{}{}", sheet.name, col_name(pos.1), pos.0)),
                                esc(&formula.chars().take(160).collect::<String>()),
                                esc(&short(&cached)),
                                esc(&short(&got))
                            ));
                        }
                    }
                }
            }
            out.n("recalc_checked", checked);
            out.n("recalc_matched", matched);
            out.raw("recalc_samples", format!("[{}]", samples.join(",")));
            let f: Vec<String> = funcs
                .iter()
                .map(|(k, v)| format!("{}:{v}", esc(k)))
                .collect();
            out.raw("mismatch_functions", format!("{{{}}}", f.join(",")));
        }
    }

    // 4. save a fresh load (no recalculation, no edits) and read it back
    let mut vm = Vm::new();
    if vm.load_workbook_file(path).is_err() {
        out.print();
        return;
    }
    let t = Instant::now();
    if let Err(e) = save_workbook(&vm, out_path) {
        out.s("save_error", &e);
        out.print();
        return;
    }
    out.n("save_ms", t.elapsed().as_millis());
    let back = match reader::read_workbook(out_path) {
        Ok(b) => b,
        Err(e) => {
            out.s("reread_error", &e);
            out.print();
            return;
        }
    };
    let mut lost = Vec::new();
    let (mut value_diffs, mut formula_diffs) = (0usize, 0usize);
    if back.len() != original.len() {
        lost.push(format!(
            "{{\"what\":\"sheet count\",\"before\":{},\"after\":{}}}",
            original.len(),
            back.len()
        ));
    }
    for before in &original {
        let Some(after) = back.iter().find(|s| s.name == before.name) else {
            lost.push(format!(
                "{{\"what\":\"sheet missing\",\"sheet\":{}}}",
                esc(&before.name)
            ));
            continue;
        };
        for (pos, v) in &before.cells {
            let a = from_cell(v);
            let b = after.cells.get(pos).map(from_cell).unwrap_or(V::Empty);
            if !same(&a, &b) {
                value_diffs += 1;
                if lost.len() < 8 {
                    lost.push(format!(
                        "{{\"what\":\"value\",\"cell\":{},\"before\":{},\"after\":{}}}",
                        esc(&format!("{}!{}{}", before.name, col_name(pos.1), pos.0)),
                        esc(&short(&a)),
                        esc(&short(&b))
                    ));
                }
            }
        }
        for (pos, f) in &before.formulas {
            let g = after.formulas.get(pos);
            let norm = |s: &str| s.trim_start_matches('=').to_string();
            if g.map(|g| norm(g)) != Some(norm(f)) {
                formula_diffs += 1;
                if lost.len() < 8 {
                    lost.push(format!(
                        "{{\"what\":\"formula\",\"cell\":{},\"before\":{},\"after\":{}}}",
                        esc(&format!("{}!{}{}", before.name, col_name(pos.1), pos.0)),
                        esc(&f.chars().take(120).collect::<String>()),
                        esc(&g
                            .map(|g| g.chars().take(120).collect::<String>())
                            .unwrap_or_else(|| "<none>".into()))
                    ));
                }
            }
        }
    }
    out.n("roundtrip_value_diffs", value_diffs);
    out.n("roundtrip_formula_diffs", formula_diffs);
    out.raw("roundtrip_samples", format!("[{}]", lost.join(",")));
    out.print();
}

fn is_cjk(c: char) -> bool {
    matches!(c as u32,
        0x3040..=0x30FF | 0x3400..=0x4DBF | 0x4E00..=0x9FFF | 0xAC00..=0xD7AF | 0xFF00..=0xFFEF)
}

/// Upper-case function names used in a formula, e.g. `SUM(`, `_xlfn.XLOOKUP(`.
fn formula_functions(f: &str) -> Vec<String> {
    let mut names = Vec::new();
    let chars: Vec<char> = f.chars().collect();
    let mut in_str = false;
    let mut i = 0;
    while i < chars.len() {
        let c = chars[i];
        if c == '"' {
            in_str = !in_str;
        } else if !in_str && (c.is_ascii_alphabetic() || c == '_') {
            let start = i;
            while i < chars.len()
                && (chars[i].is_ascii_alphanumeric() || matches!(chars[i], '_' | '.'))
            {
                i += 1;
            }
            if i < chars.len() && chars[i] == '(' {
                let name: String = chars[start..i]
                    .iter()
                    .collect::<String>()
                    .to_ascii_uppercase();
                let name = name
                    .trim_start_matches("_XLFN.")
                    .trim_start_matches("_XLWS.")
                    .to_string();
                if !names.contains(&name) {
                    names.push(name);
                }
            }
            continue;
        }
        i += 1;
    }
    if names.is_empty() {
        names.push("(no function)".into());
    }
    names
}
