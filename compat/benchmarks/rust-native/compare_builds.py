"""Compare several elixcee builds of the native benchmark worker.

    python3 -I compat/benchmarks/rust-native/compare_builds.py --rows 100000 \
        --rounds 7 --json builds.json \
        v1.2.2=/path/to/v1.2.2/worker main=/path/to/main/worker

Each NAME=WORKER is an `elixcee-rust-native-bench` binary built from another
checkout or with another build profile. All builds use the same input file.
Every build runs in its own process, and the build order rotates each round so
that host noise and position hit every build alike. Only elixcee's own
operations run; use run.py to compare elixcee with other libraries.
"""

from __future__ import annotations

import argparse
import hashlib
import json
import platform
import statistics
import subprocess
import sys
import tempfile
from pathlib import Path

CASES = [
    ("read", "elixcee-read_values"),
    ("read", "elixcee-load_workbook"),
    ("write", "elixcee"),
    ("write", "elixcee-stream"),
    ("edit", "elixcee"),
]


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("builds", nargs="+", metavar="NAME=WORKER")
    parser.add_argument("--rows", type=int, default=100_000)
    parser.add_argument("--rounds", type=int, default=7)
    parser.add_argument("--repeat", type=int, default=3)
    parser.add_argument("--json", type=Path)
    args = parser.parse_args()

    builds: dict[str, Path] = {}
    for item in args.builds:
        name, separator, worker = item.partition("=")
        if not separator or not name or name in builds:
            parser.error(f"expected a unique NAME=WORKER, got {item!r}")
        builds[name] = Path(worker).resolve(strict=True)
    names = list(builds)

    results: dict[tuple[str, str, str], dict] = {}
    with tempfile.TemporaryDirectory() as tmp:
        made = subprocess.run(
            [str(builds[names[0]]), "make-input", str(args.rows)], cwd=tmp,
            check=True, capture_output=True, text=True,
        )
        source = Path(tmp) / made.stdout.strip()
        for round_index in range(args.rounds):
            shift = round_index % len(names)
            for op, lib in CASES:
                for name in names[shift:] + names[:shift]:
                    done = subprocess.run(
                        [str(builds[name]), op, lib, str(args.rows), str(args.repeat),
                         str(source), tmp],
                        check=True, capture_output=True, text=True,
                    )
                    sample = json.loads(done.stdout.strip().splitlines()[-1])
                    entry = results.setdefault(
                        (op, lib, name),
                        {**sample, "build": name, "samples_s": [], "peak_rss_kib": 0},
                    )
                    entry["samples_s"] += sample["samples_s"]
                    entry["peak_rss_kib"] = max(entry["peak_rss_kib"], sample["peak_rss_kib"])
            print(f"round {round_index + 1}/{args.rounds} done", file=sys.stderr, flush=True)

    for entry in results.values():
        entry["median_s"] = statistics.median(entry["samples_s"])
        entry["best_s"] = min(entry["samples_s"])
    report = {
        "platform": platform.platform(),
        "processor": platform.processor() or platform.machine(),
        "rows": args.rows,
        "rounds": args.rounds,
        "repeat": args.repeat,
        "builds": {
            name: {"worker_sha256": hashlib.sha256(worker.read_bytes()).hexdigest()}
            for name, worker in builds.items()
        },
        "results": list(results.values()),
    }
    if args.json:
        args.json.write_text(json.dumps(report, indent=2) + "\n")

    print("| Operation | " + " | ".join(f"{name} (s)" for name in names) + " |")
    print("|---|" + "---:|" * len(names))
    for op, lib in CASES:
        medians = [f"{results[op, lib, name]['median_s']:.3f}" for name in names]
        print(f"| {op} {lib} | " + " | ".join(medians) + " |")


if __name__ == "__main__":
    main()
