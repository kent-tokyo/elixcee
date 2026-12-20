#!/usr/bin/env python3
"""Measure Parquet export in isolated processes against a list baseline."""

import argparse
import json
import platform
import resource
import statistics
import subprocess
import sys
import tempfile
import time
from pathlib import Path

import elixcee


def worker(mode, source, output, count):
    import pyarrow as pa
    import pyarrow.parquet as pq
    from elixcee.jsonl import _workbook_rows
    from elixcee.parquet import xlsx_to_parquet

    columns = {"id": "string", "group": "string", "a": "int64", "b": "int64",
               "c": "int64", "d": "int64", "e": "int64", "f": "int64"}
    area = f"A1:H{count + 1}"
    start = time.perf_counter()
    if mode in ("batch", "recalculate"):
        xlsx_to_parquet(source, output, sheet="Data", cell_range=area, schema=columns,
                        recalculate=mode == "recalculate")
    else:
        headers, rows, _, _ = _workbook_rows(source, "Data", area, False)
        values = list(rows)
        schema = pa.schema([(name, pa.string() if kind == "string" else pa.int64())
                            for name, kind in columns.items()])
        arrays = [pa.array([row[index] for row in values], type=schema.field(index).type)
                  for index in range(len(headers))]
        pq.write_table(pa.Table.from_arrays(arrays, schema=schema), output)
    elapsed = time.perf_counter() - start
    rss = resource.getrusage(resource.RUSAGE_SELF).ru_maxrss
    if sys.platform != "darwin":
        rss *= 1024
    print(json.dumps({"seconds": elapsed, "peak_rss_bytes": rss}))


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--worker", choices=["batch", "list", "recalculate"])
    parser.add_argument("--source")
    parser.add_argument("--output")
    parser.add_argument("--count", type=int)
    parser.add_argument("--runs", type=int, default=20)
    parser.add_argument("--modes", nargs="+", choices=["batch", "list", "recalculate"],
                        default=["list", "batch"])
    args = parser.parse_args()
    if args.worker:
        worker(args.worker, args.source, args.output, args.count)
        return
    results = {"platform": platform.platform(), "python": sys.version, "runs": args.runs, "cases": {}}
    with tempfile.TemporaryDirectory(prefix="elixcee-tabular-bench-") as directory:
        for count in (10000, 100000):
            source = Path(directory) / "input.xlsx"
            output = Path(directory) / "output.parquet"
            with elixcee.create_stream_bounded(str(source), sheet_name="Data") as writer:
                writer.append(["id", "group", "a", "b", "c", "d", "e", "f"])
                for row in range(count):
                    writer.append([f"{row:08d}", None if row % 10 == 0 else f"group-{row % 100}",
                                   row, row % 1000, row % 7, row % 13, row % 97, row % 37])
            case = {}
            for mode in args.modes:
                samples = []
                for iteration in range(args.runs + 1):
                    command = [sys.executable, __file__, "--worker", mode, "--source", str(source),
                               "--output", str(output), "--count", str(count)]
                    result = subprocess.run(command, capture_output=True, text=True, check=True)
                    if iteration:
                        samples.append(json.loads(result.stdout))
                times = sorted(sample["seconds"] for sample in samples)
                case[mode] = {"median_seconds": statistics.median(times),
                              "p95_seconds": times[(95 * len(times) + 99) // 100 - 1],
                              "peak_rss_bytes": max(sample["peak_rss_bytes"] for sample in samples),
                              "samples": samples}
                print(f"{count} {mode} complete", file=sys.stderr, flush=True)
            results["cases"][str(count)] = case
    print(json.dumps(results, indent=2))


if __name__ == "__main__":
    main()
