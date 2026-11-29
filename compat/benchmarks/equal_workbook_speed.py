"""Paired durable XLSX benchmark. Generated outputs are verified, never published."""
import argparse
import hashlib
import json
import math
import os
import platform
import shutil
import statistics
import subprocess
import sys
import tempfile
import time
from pathlib import Path

import openpyxl


def durable_sync(file):
    # Match this Rust toolchain's std::fs::File::sync_all implementation.
    # On macOS os.fsync alone does NOT match F_FULLFSYNC's durability barrier.
    if sys.platform == 'darwin':
        import fcntl
        fcntl.fcntl(file.fileno(), fcntl.F_FULLFSYNC)
    else:
        os.fsync(file.fileno())


def digest(path):
    return hashlib.sha256(path.read_bytes()).hexdigest()


def logical(path):
    wb = openpyxl.load_workbook(path, data_only=False)
    result = {ws.title: {cell.coordinate: cell.value for row in ws for cell in row
                         if cell.value is not None} for ws in wb}
    wb.close()
    return result


def check(path, expected):
    assert logical(path) == expected, f"value/formula mismatch: {path}"


def py_batch(fixture, output, iterations, expected):
    samples = []
    for _ in range(iterations):
        start = time.perf_counter()
        wb = openpyxl.load_workbook(fixture, data_only=False)
        loaded = (time.perf_counter() - start) * 1000
        ws = wb.worksheets[0]
        ws['A1'] = 123
        ws['B1'] = '=1+2'
        mutated = (time.perf_counter() - start) * 1000
        # Same filesystem and publication order as elixcee: create beside output,
        # finish ZIP, sync_all-equivalent barrier, close, then rename.
        # Neither syncs the directory.
        with tempfile.NamedTemporaryFile(dir=output.parent, suffix='.xlsx', delete=False) as f:
            temporary = Path(f.name)
            wb.save(f)
            f.flush()
            durable_sync(f)
        os.replace(temporary, output)
        saved = (time.perf_counter() - start) * 1000
        reread = openpyxl.load_workbook(output, data_only=False)
        elapsed = (time.perf_counter() - start) * 1000
        values = {ws.title: {c.coordinate: c.value for row in ws for c in row
                            if c.value is not None} for ws in reread}
        assert values == expected
        reread.close()
        wb.close()
        samples.append(dict(load_ms=loaded, mutate_ms=mutated-loaded,
                            save_ms=saved-mutated, reload_ms=elapsed-saved, total_ms=elapsed))
    return samples


def parse_binaries(before, after, specs):
    """Ordered {label: path} from --before/--after and repeatable --binary LABEL=PATH."""
    binaries = {}
    if before:
        binaries['before'] = before.resolve()
    if after:
        binaries['after'] = after.resolve()
    for spec in specs or []:
        label, sep, path = spec.partition('=')
        if not sep or not label or not path:
            raise SystemExit(f'--binary expects LABEL=PATH, got {spec!r}')
        if label in binaries or label == 'openpyxl':
            raise SystemExit(f'duplicate or reserved arm label: {label}')
        binaries[label] = Path(path).resolve()
    if not binaries:
        raise SystemExit('give --after or at least one --binary LABEL=PATH')
    return binaries


def peak_rss_bytes(ru_maxrss):
    # ru_maxrss is kilobytes on Linux and bytes on macOS.
    return int(ru_maxrss) if sys.platform == 'darwin' else int(ru_maxrss) * 1024


# A child's ru_maxrss also counts the memory of the process it was forked from,
# before exec. Forking the worker straight from this process would report this
# Python's own (openpyxl-inflated) RSS for every arm. A minimal interpreter
# forks the worker instead, so the floor is that small interpreter, which
# rss_floor_bytes() measures and the output records.
SPAWN = r"""
import os, sys
pid = os.fork()
if pid == 0:
    os.execv(sys.argv[1], sys.argv[1:])
_, status, usage = os.wait4(pid, 0)
sys.stderr.write("\nELIXCEE_BENCH_MAXRSS=%d\n" % usage.ru_maxrss)
sys.exit(os.waitstatus_to_exitcode(status))
"""


def spawn_measured(argv, timeout=180):
    proc = subprocess.run([sys.executable, '-I', '-S', '-c', SPAWN, *map(str, argv)],
                          capture_output=True, text=True, timeout=timeout)
    lines = proc.stderr.rstrip().splitlines()
    marker = lines[-1] if lines else ''
    if not marker.startswith('ELIXCEE_BENCH_MAXRSS='):
        raise RuntimeError(f'{argv[0]} produced no rusage: {proc.stderr.strip()}')
    if proc.returncode != 0:
        raise RuntimeError(f'{argv[0]} failed ({proc.returncode}): {proc.stderr.strip()}')
    return proc.stdout, peak_rss_bytes(int(marker.split('=', 1)[1]))


def rss_floor_bytes():
    """Peak RSS the spawner reports for a do-nothing child: the measurement floor."""
    return spawn_measured([shutil.which('true') or '/usr/bin/true'])[1]


def run_worker(binary, fixture, output, count):
    """Run one worker batch; return its JSON payload and the worker's peak RSS."""
    stdout, rss = spawn_measured([binary, fixture, output, count])
    return json.loads(stdout), rss


def regressions(results, baseline, threshold=0.05):
    """Pairs whose total_ms p50 is more than `threshold` slower than `baseline`."""
    flagged = []
    for result in results:
        base = result['summaries'][baseline]['total_ms']['p50']
        for label, summary in result['summaries'].items():
            if label in (baseline, 'openpyxl'):
                continue
            ratio = summary['total_ms']['p50'] / base
            if ratio > 1 + threshold:
                flagged.append(dict(fixture=result['fixture'], arm=label, baseline=baseline,
                                    p50_ratio=round(ratio, 4)))
    return flagged


def main():
    p = argparse.ArgumentParser()
    p.add_argument('--before', type=Path, help='optional pre-change binary for causal comparison')
    p.add_argument('--after', type=Path)
    p.add_argument('--binary', action='append', metavar='LABEL=PATH',
                   help='additional bench_workbook binary, e.g. v1.0.12=/tmp/bench-v1.0.12 (repeatable)')
    p.add_argument('--no-openpyxl', action='store_true', help='compare elixcee binaries only')
    p.add_argument('--elixcee-label', default='working-tree',
                   help='free-text description of the elixcee builds, recorded in the output')
    p.add_argument('--output', type=Path, required=True)
    p.add_argument('--rounds', type=int, default=3)
    p.add_argument('--iterations', type=int, default=10)
    args = p.parse_args()
    assert args.rounds >= 3 and args.iterations >= 5
    binaries = parse_binaries(args.before, args.after, args.binary)
    repo = Path(__file__).resolve().parents[2]
    with tempfile.TemporaryDirectory(prefix='elixcee-equal-bench-') as directory:
        directory = Path(directory)
        fixtures = [('small', repo/'tests/fixtures/e2e/source.xlsx')]
        for rows in (1000, 10000):
            path = directory/f'numeric-{rows}x10.xlsx'
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = 'Sheet1'
            for row in range(1, rows+1):
                ws.append([row * 10 + col for col in range(1, 11)])
            wb.save(path)
            wb.close()
            fixtures.append((f'numeric-{rows}x10', path))
        results = []
        for name, fixture in fixtures:
            expected = logical(fixture)
            assert len(expected) == 1
            sheet = next(iter(expected.values()))
            sheet.update(A1=123, B1='=1+2')
            output = directory/'result.xlsx'
            arms = (*binaries, *(() if args.no_openpyxl else ('openpyxl',)))
            observations = {key: [] for key in arms}
            sizes = {}
            peak_rss = {key: 0 for key in binaries}
            def run(key, count):
                if key == 'openpyxl':
                    samples = py_batch(fixture, output, count, expected)
                else:
                    payload, rss = run_worker(binaries[key], fixture, output, count)
                    peak_rss[key] = max(peak_rss[key], rss)
                    samples = payload['samples']
                check(output, expected)
                sizes[key] = output.stat().st_size
                return samples
            for key in observations:
                run(key, 2)  # Explicitly excluded warmup; OS cache is warm for all.
            orders = []
            for round_no in range(args.rounds):
                keys = list(observations)
                offset = round_no % len(keys)
                keys = keys[offset:] + keys[:offset]
                orders.append(keys)
                for key in keys:
                    samples = run(key, args.iterations)
                    observations[key].extend(dict(round=round_no+1, **s) for s in samples)
            summaries = {}
            for key, samples in observations.items():
                summaries[key] = {}
                for metric in ('load_ms','mutate_ms','save_ms','reload_ms','total_ms'):
                    values = sorted(s[metric] for s in samples)
                    summaries[key][metric] = dict(p50=statistics.median(values),
                        p95=values[math.ceil(.95*len(values))-1])
            result = dict(fixture=name, fixture_sha256=digest(fixture),
                          input_bytes=fixture.stat().st_size, output_bytes=sizes,
                          peak_rss_bytes=peak_rss,
                          verified=True, order=orders, summaries=summaries, samples=observations)
            results.append(result)
            print(name, json.dumps(summaries), flush=True)
        payload = dict(schema_version=1, date=time.strftime('%Y-%m-%d'),
            platform=platform.platform(), machine=platform.machine(), python=platform.python_version(),
            openpyxl=openpyxl.__version__, elixcee=args.elixcee_label,
            arms=list(binaries) + ([] if args.no_openpyxl else ['openpyxl']),
            openpyxl_lxml=openpyxl.LXML,
            rustc=subprocess.check_output(['rustc','--version'],text=True).strip(),
            head=subprocess.check_output(['git','rev-parse','HEAD'],cwd=repo,text=True).strip(),
            binary_sha256={k:digest(v) for k,v in binaries.items()},
            source_sha256={p:digest(repo/p) for p in (
                'src/lib.rs', 'src/reader.rs', 'src/vm/mod.rs', 'Cargo.lock',
                'examples/bench_workbook.rs', 'compat/benchmarks/equal_workbook_speed.py')},
            rounds=args.rounds, iterations_per_round=args.iterations,
            timing='load + mutate A1/B1 + save + sync_all-equivalent file barrier + atomic rename + reload; startup and validation excluded',
            file_sync='F_FULLFSYNC' if sys.platform == 'darwin' else 'fsync',
            validation='all cell values and formula strings via openpyxl; no formula evaluation or full OOXML equivalence claim',
            peak_rss='max ru_maxrss of each binary arm across its warmup and measured batches (one process per batch), forked from a minimal interpreter; values at or near rss_floor_bytes are not informative',
            rss_floor_bytes=rss_floor_bytes(),
            fixtures=results,
            regressions_vs_first_arm=regressions(results, next(iter(binaries))))
        args.output.parent.mkdir(parents=True, exist_ok=True)
        args.output.write_text(json.dumps(payload, indent=2)+'\n')


if __name__ == '__main__':
    main()
