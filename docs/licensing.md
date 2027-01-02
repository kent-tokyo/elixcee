# Licensing

## elixcee's license

elixcee (this repository, including any future `@elixcee/xlsx` package) is **MIT**
licensed as declared in [Cargo.toml](../Cargo.toml) and [pyproject.toml](../pyproject.toml).
The JS package carries the [MIT license text](../packages/xlsx/LICENSE).

## The compat target's license chain

The fixed `hyperformula@3.4.0` package is a development-only oracle. The probe
uses its `gpl-v3` license-key mode and does not bundle, import, or expose it from
elixcee's runtime. Do not copy HyperFormula code into the MIT-licensed product.

The private compatibility harness installs the official SheetJS 0.20.3 tarball
from `cdn.sheetjs.com`. The resolved package is **Apache-2.0** and declares no
runtime dependencies:

| Package | Version resolved | License |
|---|---|---|
| `xlsx` | 0.20.3 | Apache-2.0 |

This is a development-only dependency record, not legal advice. Recheck the
resolved package contents and notices before distribution.

## Obligation if code or text is ever ported

Apache-2.0 is permissive but not license-free: Apache License 2.0 §4(b) requires that any
modified files carry a prominent notice stating they were changed, and §4(d) requires
preserving a readable copy of any NOTICE-file attribution content in redistributed works.
If a future phase ever copies actual logic, algorithms, or text from `xlsx` or any of its
dependencies (as opposed to independently reimplementing equivalent behavior from
observed input/output pairs), that specific code must retain its Apache-2.0 license and
attribution — it cannot simply become MIT by virtue of living in this repository.

## Current status

**One file is ported from SheetJS code.** `crates/elixcee-wasm/src/ssf.rs`, the
number formatter behind `format_cell`, `sheet_to_csv`, `sheet_to_txt`, `SSF` and the
displayed text `read()` returns, is a Rust port of `ssf@0.11.2` and the fraction routine
of its dependency `frac@1.1.2`, both Apache-2.0. Until then `@elixcee/xlsx` took `ssf` as
an npm dependency. The port stays under Apache-2.0:

- The file names its origin and states that it was changed (§4(b)).
- `elixcee-wasm` and `@elixcee/xlsx` declare `MIT AND Apache-2.0` and ship
  `LICENSE-APACHE-2.0` next to the MIT license (§4(a)).
- Neither `ssf` nor `frac` ships a `NOTICE` file (checked in the published packages), so
  §4(d) asks for nothing more; both are still recorded in
  [`THIRD_PARTY_NOTICES.md`](../THIRD_PARTY_NOTICES.md).

Everything else in `packages/xlsx` and `crates/elixcee-wasm` is elixcee's own code under
MIT. [`compat/oracle`](../compat/oracle) installs and runs the real `xlsx` package from
SheetJS's official CDN as a `devDependency` for introspection and differential testing.
It is not included in elixcee runtime packages.

If a later phase ever vendors a tarball or CDN copy for install-time redistribution
(rather than an ordinary `npm install`/`dependencies` declaration), that **does** trigger
full redistribution obligations and this document must be expanded — with a complete
per-package NOTICE inventory — before doing so.


## Rust Bessel kernels

The Bessel kernels include adapted MIT and Apache-2.0 numerical
approximations. The source identifies the adapted portions and their
provenance. The Rust source package, Python wheel, and CLI release distribute
[third-party notices](../THIRD_PARTY_NOTICES.md) and the
[Apache 2.0 license text](../LICENSE-APACHE-2.0).
