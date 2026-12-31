//! VBA programs run through the public API, grouped by area. Each one's
//! messages or error are pinned in `vba_programs/<area>.txt`;
//! `UPDATE_EXPECT=1` rewrites them.
//!
//! Programs in a `.bas` file are separated by a line holding only `---`. Text
//! before a line holding only `||` is module-level code, and every program can
//! use the class module in `vba_programs/thing.cls`.

use elixcee::parser;
use elixcee::vm::Vm;

const CLASS: &str = include_str!("vba_programs/thing.cls");

fn run_one(source: &str) -> String {
    let (module, body) = source.split_once("||").unwrap_or(("", source));
    let main_src = format!("Attribute VB_Name = \"Main\"\n{module}\nSub T()\n{body}\nEnd Sub\n");
    let main = match parser::parse(&main_src) {
        Ok(program) => program,
        Err(error) => return format!("PARSE {error}"),
    };
    let class = parser::parse(CLASS).expect("class module parses");
    let mut vm = Vm::new();
    vm.print_msgbox = false;
    let result = vm.run_sub_multi(
        &[("main".to_string(), main), ("thing".to_string(), class)],
        "T",
    );
    let messages = vm.take_messages().join(" | ");
    match result {
        Ok(()) => format!("OK {messages}"),
        Err(error) => format!("ERR {error} [{messages}]"),
    }
}

fn check(area: &str, source: &str) {
    let source = source.replace("\r\n", "\n");
    let got: String = source
        .split("\n---\n")
        .enumerate()
        .map(|(index, program)| format!("{index}: {}\n", run_one(program.trim())))
        .collect();
    let path = format!(
        "{}/tests/vba_programs/{area}.txt",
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
            check(stringify!($name), include_str!(concat!("vba_programs/", stringify!($name), ".bas")));
        }
    )*};
}

areas!(
    arrayargs, calls, failures, fixes, classes, members, objects, sheetcopy, values, sheets
);
