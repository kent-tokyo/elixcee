#![no_main]

//! The native `.xlsb` (BIFF12) reader. Seeds: `tests/fixtures/xlsb`.

mod common;

libfuzzer_sys::fuzz_target!(|data: &[u8]| common::read(data, "xlsb"));

libfuzzer_sys::fuzz_mutator!(|data: &mut [u8], size: usize, max_size: usize, seed: u32| {
    common::mutate_package(data, size, max_size, seed)
});
