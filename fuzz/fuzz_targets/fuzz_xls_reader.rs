#![no_main]

//! The native `.xls` (BIFF5/BIFF8) reader. Seeds: `tests/fixtures/xls`.

mod common;

libfuzzer_sys::fuzz_target!(|data: &[u8]| common::read(data, "xls"));
