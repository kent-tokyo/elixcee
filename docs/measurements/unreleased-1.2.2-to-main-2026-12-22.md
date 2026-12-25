# elixcee 1.2.2 → unreleased `main`, 2026-12-22

> **Later:** this change shipped in 1.3.0. Current results are in the
> [1.3.2 report](../benchmarks/release-1.3.2-2026-12-26.md).

This run measures the performance change merged after 1.2.2
([#185](https://github.com/kent-tokyo/elixcee/pull/185), listed under
`[Unreleased]` in the [changelog](../../CHANGELOG.md)). **No published elixcee
version contains it.** Results for the published version are in the
[1.2.2 report](../benchmarks/release-1.2.2-2026-12-21.md).

## Builds

| Name | Source | Build profile | Who gets it |
|---|---|---|---|
| `v1.2.2` | `d0023cf` | Cargo's default `release` | 1.2.2 users |
| `main` | `21ed694` | Cargo's default `release` | Rust crates that depend on elixcee; Cargo uses their profile, not elixcee's |
| `main-lto` | `21ed694` | full LTO, one codegen unit | CLI, MCP server and Python wheels, from the next release |

## Result

Same workload as the 1.2.2 report: one sheet, 100,000 data rows × 10 columns
plus a header (1,000,010 cells). The table shows the median of 42 timed calls
per build, from two runs of 7 rounds × 3 calls. The last two columns give the
change from `v1.2.2` to `main-lto` in each run separately.

| Operation | `v1.2.2` (s) | `main` (s) | `main-lto` (s) | Run 1 | Run 2 |
|---|---:|---:|---:|---:|---:|
| `reader::read_values` | 0.101 | 0.096 | 0.089 | −16% | −7% |
| `Vm::load_workbook_file` + `read_rect` | 0.216 | 0.214 | 0.194 | −7% | −13% |
| Open, edit `A1`, save | 0.299 | 0.279 | 0.255 | −16% | −13% |
| Write through `Vm` | 0.224 | 0.218 | 0.215 | −16% | +5% |
| `XlsxStreamWriter` | 0.081 | 0.068 | 0.079 | −20% | +3% |

- Reading, loading and editing were faster with `main-lto` in both runs.
- The two write rows changed sign between runs, so this measurement shows no
  reliable change for writing.
- Without LTO, the code changes alone made reading values and editing
  3–12% faster; loading stayed within ±3%.
- Peak memory was the same for every operation to within 3 MiB
  (`read_values` 74, load 106, edit 111, `Vm` write 141, stream write 17 MiB).
- The geometric mean over the five rows is 9% less time for `main-lto`.

The change's own measurement, on another VM of the same size, reported larger
gains: about 20% for loading and editing, 6–9% for `read_values` and `Vm`
writes, none for stream writes (11% overall). Its raw samples were not kept.

VBA is not reported here. The `vm_bench` loop benchmarks varied by up to 37%
between two runs of the same binary on this host, more than the roughly 20%
gain the change reported.

## Host and limits

Shared cloud VM: Linux x86_64, 4 vCPUs (Intel Xeon @ 2.30 GHz), rustc 1.97.0.
Do not compare these times with the Apple M4 times in the 1.2.2 report, or
multiply the ratios with speedups from other reports.
Every read was checked against the expected cell values, and the last write
or edit of each process was read back with calamine.

[Raw samples of both runs](unreleased-1.2.2-to-main-2026-12-22.json)

## Reproduce

Build the worker in a checkout of each revision, then compare the binaries:

```sh
# in each checkout
cd compat/benchmarks/rust-native && cargo build --release
# main-lto: the worker is a standalone crate, so set elixcee's profile by hand
CARGO_PROFILE_RELEASE_LTO=fat CARGO_PROFILE_RELEASE_CODEGEN_UNITS=1 \
    CARGO_TARGET_DIR=target-lto cargo build --release

python3 -I compat/benchmarks/rust-native/compare_builds.py --rounds 7 --json builds.json \
    v1.2.2=PATH/TO/WORKER main=PATH/TO/WORKER main-lto=PATH/TO/WORKER
```

The worker binary is `elixcee-rust-native-bench` in the target directory.
