# Third-party notices

`@elixcee/xlsx` is MIT licensed (see `LICENSE` in this package), except for the code
derived from the packages below, which stays under the Apache License 2.0 (see
`LICENSE-APACHE-2.0`). Neither package ships a `NOTICE` file.

---

## ssf

- **Version used:** 0.11.2
- **Package:** https://www.npmjs.com/package/ssf
- **License:** Apache License 2.0
- **Copyright:** Copyright (C) 2013-present SheetJS LLC
- **Used for:** `crates/elixcee-wasm/src/ssf.rs`, the number formatter compiled into the WASM module, is a Rust
  port of this package, changed as the file describes.

## frac

- **Version used:** 1.1.2
- **Package:** https://www.npmjs.com/package/frac
- **License:** Apache License 2.0
- **Copyright:** Copyright (C) 2012-present SheetJS
- **Used for:** the fraction approximation in the same file, also a Rust port.

---

For the full
elixcee project's licensing policy (including the `xlsx`/SheetJS packages used only by
the development-time differential-testing harness, never shipped here), see
<https://github.com/kent-tokyo/elixcee/blob/main/docs/licensing.md>.
