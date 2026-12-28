#![no_main]

//! The native `.xls` (BIFF5/BIFF8) reader, and the HTML and XML Spreadsheet
//! 2003 readers for `.xls` files that are really text. Seeds:
//! `tests/fixtures/xls` and `fuzz/seeds/xls`.

mod common;

libfuzzer_sys::fuzz_target!(|data: &[u8]| common::read(data, "xls"));
