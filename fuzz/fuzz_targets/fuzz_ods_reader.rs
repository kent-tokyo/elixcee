#![no_main]

//! The `.ods` reader. Seeds: `tests/fixtures/e2e/source.ods`.

mod common;

libfuzzer_sys::fuzz_target!(|data: &[u8]| common::read(data, "ods"));

libfuzzer_sys::fuzz_mutator!(|data: &mut [u8], size: usize, max_size: usize, seed: u32| {
    common::mutate_package(data, size, max_size, seed)
});
