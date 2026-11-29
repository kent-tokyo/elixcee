# Release speed, v1.0.12 to v1.0.15 — 2026-11-28

## Question

Did any release from v1.0.12 to v1.0.15 make the equal-workbook path slower
or use more memory? This is the P1-E check from the post-1.0.14 evaluation.

## Protocol

The [equal-workbook benchmark](v8-equal-workbook-2026-09-12.md) protocol,
with every release in the same run:

`load → mutate A1/B1 → durable save → reload → value/formula verification`

Each release tag was checked out into its own worktree and its
`examples/bench_workbook` was built in release mode with the same compiler.
All four binaries and openpyxl run as arms of one invocation, so they see the
same fixtures, the same host load and a rotating arm order per round.

```sh
python3 -B compat/benchmarks/equal_workbook_speed.py \
  --binary v1.0.12=bench-v1.0.12 --binary v1.0.13=bench-v1.0.13 \
  --binary v1.0.14=bench-v1.0.14 --binary v1.0.15=bench-v1.0.15 \
  --rounds 3 --iterations 5 --output run1.json
```

The same command was run twice (run 1 and run 2).

Host: a Linux x86_64 cloud container (kernel 6.18, glibc 2.39), Python
3.13.18, openpyxl 3.1.5 without lxml, rustc 1.97.0. It is a shared machine, so
other tenants affect the timings. Raw results:
[run 1](release-speed-1.0.12-1.0.15-2026-11-28-run1.json),
[run 2](release-speed-1.0.12-1.0.15-2026-11-28-run2.json). The JSON records
each binary's SHA-256.

Peak RSS is the largest `ru_maxrss` of each binary's measuring processes. Each
process is forked from a minimal interpreter, so the parent's memory is not
counted. The floor for this method (an empty `true` process) was 4.8 MiB, and
values near it say nothing.

## Results

Total time p50 in ms (load + mutate + save + reload), run 1 / run 2:

| Fixture | v1.0.12 | v1.0.13 | v1.0.14 | v1.0.15 | openpyxl |
|---|---:|---:|---:|---:|---:|
| small (6 KB) | 2.99 / 3.05 | 3.33 / 3.28 | 3.38 / 2.84 | 3.12 / 2.88 | 15.0 / 15.1 |
| numeric 1000×10 (36 KB) | 20.3 / 20.4 | 23.0 / 32.3 | 24.0 / 23.3 | 21.7 / 24.4 | 167 / 208 |
| numeric 10000×10 (323 KB) | 227.8 / 227.6 | 221.5 / 242.1 | 229.8 / 211.5 | 237.4 / 220.4 | 2453 / 2235 |

Peak RSS in MiB, run 1 / run 2:

| Fixture | v1.0.12 | v1.0.13 | v1.0.14 | v1.0.15 |
|---|---:|---:|---:|---:|
| small | 7.2 / 7.3 | 7.6 / 7.6 | 7.7 / 7.7 | 7.9 / 7.8 |
| numeric 1000×10 | 13.2 / 13.2 | 13.7 / 13.6 | 13.6 / 13.7 | 13.3 / 13.4 |
| numeric 10000×10 | 58.1 / 58.1 | 58.6 / 58.5 | 58.6 / 58.6 | 56.8 / 56.9 |

All outputs passed the openpyxl value and formula check.

## Reading

- 10000×10: no release is consistently slower. Each of v1.0.13 to v1.0.15 is
  faster than v1.0.12 in one run and slower in the other, within ±7%.
- 1000×10: v1.0.12 had the lowest p50 in both runs (20.3 ms), and the later
  releases were 7% to 59% higher. But the same binary moved by up to 40%
  between runs (v1.0.13: 23.0 then 32.3 ms), so this host cannot separate a
  real difference of about 10% from noise. It is the one result worth
  repeating on a quiet machine.
- small: differences are under 0.5 ms and change order between runs.
- Memory: v1.0.15 is 1.6 to 1.8 MiB lower than v1.0.13 and v1.0.14 (and 1.2 MiB lower than v1.0.12) on
  10000×10 in both runs. Small-fixture RSS rises by under 1 MiB across the
  releases.
- elixcee stays 5x to 11x faster than openpyxl in every cell of the table.

The `regressions_vs_first_arm` list in each JSON flags arms more than 5%
slower than v1.0.12 by p50. The two runs flag different arms, which is why
this report does not call any of them a regression.

## Limits

This is a noisy Linux container, not the macOS arm64 host of the 2026-09-12
benchmark, and the two hosts' numbers are not comparable. A run on a quiet
Mac with the same command is the definitive check, especially for 1000×10.
Only three generated fixtures are covered; there is no formula evaluation,
VBA, or large-sheet streaming case here.
