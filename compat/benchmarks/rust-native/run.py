"""Run the native Rust XLSX benchmark and print a Markdown table.

    python3 -I compat/benchmarks/rust-native/run.py --rows 100000 --rounds 5 \
        --json docs/benchmarks/rust-native-<date>.json

Builds the worker (`cargo build --release`), writes the shared input once
with rust_xlsxwriter, then runs every operation/library pair in its own
process, `--rounds` times, interleaving the libraries within each round so
that host noise hits every library alike. Each worker process does
`--repeat` timed runs and checks every result (see src/main.rs). The table
reports the median and the best of all timed runs.
"""

from __future__ import annotations

import argparse
import json
import platform
import statistics
import subprocess
import sys
import tempfile
from pathlib import Path

HERE = Path(__file__).resolve().parent

CASES = [
    ("read", "elixcee-read_values"),
    ("read", "calamine"),
    ("read", "elixcee-read_workbook"),
    ("read", "elixcee-load_workbook"),
    ("read", "umya-spreadsheet"),
    ("write", "elixcee-stream"),
    ("write", "elixcee"),
    ("write", "rust_xlsxwriter"),
    ("write", "rust_xlsxwriter-constant_memory"),
    ("write", "rust_xlsxwriter-low_memory"),
    ("write", "umya-spreadsheet"),
    ("edit", "elixcee"),
    ("edit", "umya-spreadsheet"),
]

# Optional JVM libraries (compat/benchmarks/jvm, `mvn package` first).
JVM_CASES = [
    ("read", "fastexcel-reader"),
    ("read", "poi-event"),
    ("read", "poi-xssf"),
    ("write", "fastexcel"),
    ("write", "poi-sxssf"),
    ("write", "poi-xssf"),
]
JVM_DIR = HERE.parent / "jvm" / "target"

# Optional JavaScript libraries (compat/benchmarks/js, `npm install` first).
JS_CASES = [
    ("read", "sheetjs"),
    ("read", "exceljs-stream"),
    ("write", "exceljs-stream"),
    ("write", "sheetjs"),
]
JS_WORKER = HERE.parent / "js" / "bench.mjs"

# Optional .NET libraries (compat/benchmarks/dotnet, `dotnet build -c Release` first).
DOTNET_CASES = [
    ("read", "sylvan"),
    ("read", "miniexcel"),
    ("read", "epplus"),
    ("read", "closedxml"),
    ("write", "spreadcheetah"),
    ("write", "miniexcel"),
    ("write", "epplus"),
    ("write", "closedxml"),
]
DOTNET_DLL = HERE.parent / "dotnet" / "bin" / "Release" / "net10.0" / "DotnetBench.dll"


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("--rows", type=int, default=100_000)
    parser.add_argument("--rounds", type=int, default=5)
    parser.add_argument("--repeat", type=int, default=3)
    parser.add_argument("--skip", nargs="*", default=[], help="library names to skip")
    parser.add_argument("--jvm", action="store_true",
                        help="also run Apache POI and FastExcel (needs `mvn package` in ../jvm)")
    parser.add_argument("--dotnet", default=None, metavar="DOTNET",
                        help="also run .NET libraries with this dotnet executable "
                             "(needs `dotnet build -c Release` in ../dotnet)")
    parser.add_argument("--js", action="store_true",
                        help="also run SheetJS and ExcelJS (needs `npm install` in ../js)")
    parser.add_argument("--json", type=Path)
    args = parser.parse_args()

    subprocess.run(["cargo", "build", "--release", "--quiet"], cwd=HERE, check=True)
    worker = HERE / "target" / "release" / "elixcee-rust-native-bench"
    cases = [("rust", *c) for c in CASES if c[1] not in args.skip]
    if args.jvm:
        cases += [("jvm", *c) for c in JVM_CASES if c[1] not in args.skip]
    if args.js:
        cases += [("js", *c) for c in JS_CASES if c[1] not in args.skip]
    if args.dotnet:
        cases += [("dotnet", *c) for c in DOTNET_CASES if c[1] not in args.skip]
    classpath = f"{JVM_DIR / 'jvm-bench-0.jar'}:{JVM_DIR / 'lib'}/*"
    results: dict[tuple[str, str], dict] = {}
    with tempfile.TemporaryDirectory() as tmp:
        made = subprocess.run(
            [str(worker), "make-input", str(args.rows)], cwd=tmp, check=True,
            capture_output=True, text=True,
        )
        source = Path(tmp) / made.stdout.strip()
        for round_index in range(args.rounds):
            for runtime, op, lib in cases:
                command = {
                    "rust": [str(worker)],
                    "jvm": ["java", "-Xmx8g", "-cp", classpath, "bench.Bench"],
                    "js": ["node", "--max-old-space-size=8192", "--expose-gc", str(JS_WORKER)],
                    "dotnet": [str(args.dotnet), str(DOTNET_DLL)],
                }[runtime]
                done = subprocess.run(
                    command + [op, lib, str(args.rows), str(args.repeat), str(source), tmp],
                    check=True, capture_output=True, text=True,
                )
                sample = json.loads(done.stdout.strip().splitlines()[-1])
                if runtime != "rust":
                    # JVM/V8/.NET heap sizing makes RSS incomparable; check the
                    # file with the Rust worker's calamine reader.
                    sample["peak_rss_kib"] = 0
                    if op == "write":
                        subprocess.run([str(worker), "verify-file", str(args.rows), sample["output"]],
                                       check=True, capture_output=True)
                    Path(sample.pop("output")).unlink(missing_ok=True)
                entry = results.setdefault((op, lib), {**sample, "samples_s": [], "peak_rss_kib": 0})
                entry["samples_s"] += sample["samples_s"]
                entry["peak_rss_kib"] = max(entry["peak_rss_kib"], sample["peak_rss_kib"])
                print(f"round {round_index + 1} {op:<5} {lib:<32} "
                      f"{statistics.median(sample['samples_s']):.3f} s", file=sys.stderr, flush=True)

    rustc = subprocess.run(["rustc", "--version"], capture_output=True, text=True).stdout.strip()
    lock = (HERE / "Cargo.lock").read_text()
    versions = {}
    for name in ("calamine", "rust_xlsxwriter", "umya-spreadsheet", "zip", "zlib-rs"):
        marker = f'name = "{name}"\nversion = "'
        found = [part.split('"', 1)[0] for part in lock.split(marker)[1:]]
        versions[name] = ", ".join(found)
    report = {
        "platform": platform.platform(),
        "processor": platform.processor() or platform.machine(),
        "rustc": rustc,
        "versions": versions,
        "rows": args.rows,
        "rounds": args.rounds,
        "repeat": args.repeat,
        "results": list(results.values()),
        "jvm": (
            subprocess.run(["java", "-version"], capture_output=True, text=True)
            .stderr.strip().splitlines()[-1] if args.jvm else None
        ),
        "dotnet": (
            subprocess.run([str(args.dotnet), "--version"], capture_output=True, text=True).stdout.strip()
            if args.dotnet else None
        ),
        "node": (
            subprocess.run(["node", "--version"], capture_output=True, text=True).stdout.strip()
            if args.js else None
        ),
    }
    for entry in report["results"]:
        entry["median_s"] = statistics.median(entry["samples_s"])
        entry["best_s"] = min(entry["samples_s"])
    if args.json:
        args.json.write_text(json.dumps(report, indent=2) + "\n")

    print(f"| Operation | Library | Median (s) | Best (s) | Peak RSS (MiB) | Output (MB) |")
    print("|---|---|---:|---:|---:|---:|")
    for entry in report["results"]:
        size = f"{entry['output_bytes'] / 1e6:.2f}" if entry["output_bytes"] else ""
        print(f"| {entry['op']} | {entry['library']} | {entry['median_s']:.3f} | "
              f"{entry['best_s']:.3f} | {entry['peak_rss_kib'] / 1024:.0f} | {size} |"
              .replace("| 0 |", "| n/a |"))


if __name__ == "__main__":
    main()
