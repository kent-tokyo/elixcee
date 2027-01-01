"""Time elixcee.pandas against pandas with openpyxl, for the table in docs/pandas.md.

    python -I compat/benchmarks/pandas_speed.py [--rows 40000 100000] [--repeat 5]
        [--json OUT.json]

The frame has 10 float columns and one text column. Libraries alternate within
each round, and every read is compared with the frame that was written.
"""

import argparse
import json
import platform
import statistics
import tempfile
import time
from pathlib import Path

import elixcee
import elixcee.pandas as xp
import openpyxl
import pandas as pd


def frame(rows):
    data = {f"n{c}": [(r * 31 + c * 17) % 100_003 / 8 for r in range(rows)] for c in range(10)}
    data["text"] = [f"item {r % 997}" for r in range(rows)]
    return pd.DataFrame(data)


def main():
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("--rows", type=int, nargs="+", default=[40_000, 100_000])
    parser.add_argument("--repeat", type=int, default=5)
    parser.add_argument("--json", type=Path)
    args = parser.parse_args()
    results = []
    with tempfile.TemporaryDirectory() as directory:
        for rows in args.rows:
            df = frame(rows)
            source = Path(directory) / "source.xlsx"
            out = Path(directory) / "out.xlsx"
            df.to_excel(source, index=False, engine="openpyxl")
            cases = {
                ("write", "elixcee.pandas"): lambda: xp.to_excel(df, str(out), index=False),
                ("write", "pandas + openpyxl"):
                    lambda: df.to_excel(out, index=False, engine="openpyxl"),
                ("read", "elixcee.pandas"): lambda: xp.read_excel(str(source)),
                ("read", "pandas + openpyxl"): lambda: pd.read_excel(source, engine="openpyxl"),
            }
            samples = {case: [] for case in cases}
            for _ in range(args.repeat):
                for case, run in cases.items():
                    start = time.perf_counter()
                    got = run()
                    samples[case].append(time.perf_counter() - start)
                    if case[0] == "write":
                        got = xp.read_excel(str(out))
                        out.unlink()
                    pd.testing.assert_frame_equal(got, df, check_dtype=False)
            for (op, library), times in samples.items():
                results.append({"rows": rows, "op": op, "library": library,
                                "median_s": statistics.median(times), "samples_s": times})
                print(f"{rows:>7} {op:5} {library:18} {statistics.median(times):.3f} s", flush=True)
    if args.json:
        args.json.write_text(json.dumps({
            "platform": platform.platform(), "python": platform.python_version(),
            "versions": {"elixcee": elixcee.__version__ if hasattr(elixcee, "__version__") else None,
                         "pandas": pd.__version__, "openpyxl": openpyxl.__version__},
            "repeat": args.repeat, "results": results}, indent=2) + "\n")


if __name__ == "__main__":
    main()
