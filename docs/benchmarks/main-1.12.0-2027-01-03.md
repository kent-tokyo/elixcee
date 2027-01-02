# 1.12.0 (main) on Apple M4, 2027-01-03

A check for regressions, not a new comparison report. "main" is commit
`4919491`, four commits after the v1.12.0 tag. Hardware, tool versions, source
hashes and every command are in `raw-1.12.0/env-1.12.0.txt`; the other files in
that folder are the raw samples. The libraries compared against are not updated
here: use the [1.11.0 report](release-1.11.0-2027-01-02.md) for those.

| Operation | 1.11.0 | main |
|---|---:|---:|
| Read 1,000,000 cells (`read_values`) | 23 ms | 23 ms |
| Write 1,000,000 cells (`Vm`) | 97 ms | 96 ms |
| Recalculate 44,000 formulas | 29.4 ms | 29.8 ms |
| `Range.Copy` ×10 | 48.8 ms | 46.3 ms |
| Write 5,000 formulas and calculate | 8.5 ms | 8.4 ms |

No slowdown found. The print-settings VBA workflow has a higher median (51.8 ms
against 44.8 ms), but both versions' samples fall in the same two groups, near
44 ms and 52 ms, so this is not read as a change.
