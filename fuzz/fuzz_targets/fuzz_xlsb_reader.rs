#![no_main]

//! The native `.xlsb` (BIFF12) reader. Seeds: `tests/fixtures/xlsb`.

mod common;

use elixcee::reader::rows::RowReader;

libfuzzer_sys::fuzz_target!(|data: &[u8]| {
    common::read(data, "xlsb");
    if let Ok(rows) = RowReader::open_bytes(data.to_vec(), None, Default::default()) {
        rows.for_each(drop);
    }
});

libfuzzer_sys::fuzz_mutator!(|data: &mut [u8], size: usize, max_size: usize, seed: u32| {
    common::mutate_package(data, size, max_size, seed)
});
