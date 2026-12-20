use std::{env, fs, path::PathBuf};

fn main() {
    for name in ["jsonl.pyi", "parquet.pyi"] {
        let source = PathBuf::from("src/python").join(name);
        println!("cargo:rerun-if-changed={}", source.display());
        if env::var_os("CARGO_FEATURE_PYTHON").is_some() {
            let destination = PathBuf::from(env::var_os("OUT_DIR").unwrap()).join(name);
            fs::copy(source, destination).expect("copy Python type stub to build output");
        }
    }
}
