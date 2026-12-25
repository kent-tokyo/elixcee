//! VBA programs grouped by object-model area (sorting, borders, charts, ...).
//! Each one's messages or error are pinned in `area_sweep/<area>.txt`;
//! `UPDATE_EXPECT=1` rewrites them.

use super::stmt_sweep_tests::run_one;

/// Snippets are separated by a line holding only `---`.
fn check(area: &str, source: &str) {
    let got: String = source
        .split("\n---\n")
        .enumerate()
        .map(|(i, body)| format!("{i}: {}\n", run_one(body.trim())))
        .collect();
    let path = format!(
        "{}/src/vm/area_sweep/{area}.txt",
        env!("CARGO_MANIFEST_DIR")
    );
    if std::env::var_os("UPDATE_EXPECT").is_some() {
        std::fs::write(path, got).unwrap();
        return;
    }
    let want = std::fs::read_to_string(path).unwrap().replace("\r\n", "\n");
    assert_eq!(got, want, "{area}");
}

macro_rules! areas {
    ($($name:ident),* $(,)?) => {$(
        #[test]
        fn $name() {
            check(stringify!($name), include_str!(concat!("area_sweep/", stringify!($name), ".bas")));
        }
    )*};
}

areas!(sort, borders, object, format, filters, rules, tables);
