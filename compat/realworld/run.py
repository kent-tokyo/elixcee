#!/usr/bin/env python3
"""Run elixcee over a directory of real-world workbooks.

Each file is checked in its own process (examples/realworld_check.rs) with a
timeout, so panics, aborts and hangs are recorded per file. Saved copies are
then checked with `elixcee validate` and reopened with openpyxl (an independent
reader) when it is installed.

    cargo build --release --features legacy-formats \
        --example realworld_check --bin elixcee
    python3 compat/realworld/run.py CORPUS_DIR results.jsonl [--jobs 4]

The downloaded workbooks are untrusted input. Nothing here runs their macros.
"""
import argparse
import concurrent.futures as cf
import hashlib
import json
import os
import re
import subprocess
import sys
import tempfile
import time
import zipfile

EXTS = (".xlsx", ".xlsm", ".xltx", ".xltm", ".xls", ".xlsb")
ROOT = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
CHECK = os.environ.get("ELIXCEE_REALWORLD_CHECK") or os.path.join(ROOT, "target", "release", "examples", "realworld_check")
CLI = os.environ.get("ELIXCEE_CLI") or os.path.join(ROOT, "target", "release", "elixcee")


def files_under(root):
    seen = set()
    for dirpath, dirnames, filenames in os.walk(root):
        dirnames[:] = sorted(d for d in dirnames if d != ".git")
        for name in sorted(filenames):
            if not name.lower().endswith(EXTS) or name.startswith("~$"):
                continue
            path = os.path.join(dirpath, name)
            with open(path, "rb") as fh:
                digest = hashlib.sha256(fh.read()).hexdigest()
            if digest in seen:
                continue
            seen.add(digest)
            yield path, digest


def saved_ext(path):
    ext = os.path.splitext(path)[1].lower()
    return ".xlsm" if ext in (".xlsm", ".xltm") else ".xlsx"


def openpyxl_reopen(path, timeout):
    code = (
        "import sys, warnings, openpyxl\n"
        "warnings.simplefilter('ignore')\n"
        "wb = openpyxl.load_workbook(sys.argv[1])\n"
        "print(sum(ws.max_row for ws in wb.worksheets))\n"
    )
    try:
        p = subprocess.run(
            [sys.executable, "-I", "-c", code, path],
            capture_output=True, text=True, timeout=timeout,
        )
    except subprocess.TimeoutExpired:
        return "timeout"
    if p.returncode == 0:
        return None
    return (p.stderr.strip().splitlines() or ["exit %d" % p.returncode])[-1][:300]


def producer(path):
    """The application named in docProps/app.xml, or None."""
    try:
        with zipfile.ZipFile(path) as zf:
            xml = zf.read("docProps/app.xml").decode("utf-8", "replace")
    except Exception:  # noqa: BLE001 - not a zip, or no app.xml
        return None
    m = re.search(r"<(?:\w+:)?Application>([^<]*)<", xml)
    return m.group(1).strip() if m else None


def validate_errors(path, timeout):
    try:
        v = subprocess.run([CLI, "validate", path, "--json"], capture_output=True,
                           text=True, timeout=timeout)
        verdict = json.loads(v.stdout)
    except Exception as exc:  # noqa: BLE001 - record and continue
        return ["validate failed: %s" % exc]
    return [
        "%s: %s" % (f.get("code"), f.get("message", "")[:200])
        for f in verdict.get("findings", [])
        if f.get("severity") == "error"
    ]


def check(path, digest, timeout, have_openpyxl):
    rec = {"file": path, "sha256": digest, "bytes": os.path.getsize(path)}
    app = producer(path)
    if app:
        rec["producer"] = app
    with tempfile.TemporaryDirectory() as tmp:
        out = os.path.join(tmp, "saved" + saved_ext(path))
        start = time.time()
        try:
            p = subprocess.run(
                [CHECK, path, out], capture_output=True, text=True, timeout=timeout,
                errors="replace",
            )
        except subprocess.TimeoutExpired:
            rec["crash"] = "timeout after %ss" % timeout
            return rec
        rec["wall_ms"] = int((time.time() - start) * 1000)
        line = p.stdout.strip().splitlines()[-1] if p.stdout.strip() else ""
        try:
            rec.update(json.loads(line))
        except ValueError:
            pass
        if p.returncode != 0:
            tail = [l for l in p.stderr.splitlines() if l.strip()]
            panic = [l for l in tail if "panicked at" in l]
            rec["crash"] = (panic[-1] if panic else (tail[-1] if tail else "exit %d" % p.returncode))[:400]
            rec["exit"] = p.returncode
            return rec
        if os.path.exists(out) and "save_ms" in rec:
            # Only errors the source file did not already have count against
            # elixcee's writer.
            before = set()
            if path.lower().endswith((".xlsx", ".xlsm", ".xltx", ".xltm")):
                before = set(validate_errors(path, timeout))
            added = [e for e in validate_errors(out, timeout) if e not in before]
            if added:
                rec["validate_errors"] = added[:5]
            if have_openpyxl:
                err = openpyxl_reopen(out, timeout)
                # Only a failure on the saved copy of a source openpyxl can
                # open counts against elixcee.
                source_is_ooxml = path.lower().endswith((".xlsx", ".xlsm"))
                if err and not (source_is_ooxml and openpyxl_reopen(path, timeout)):
                    rec["openpyxl_reopen_error"] = err
    return rec


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("corpus")
    ap.add_argument("results")
    ap.add_argument("--jobs", type=int, default=os.cpu_count() or 2)
    ap.add_argument("--timeout", type=int, default=60)
    args = ap.parse_args()
    for exe in (CHECK, CLI):
        if not os.path.exists(exe):
            sys.exit("missing %s; build it first (see the docstring)" % exe)
    try:
        import openpyxl  # noqa: F401
        have_openpyxl = True
    except ImportError:
        have_openpyxl = False
    files = list(files_under(args.corpus))
    print("%d unique files" % len(files), file=sys.stderr)
    done = 0
    with open(args.results, "w") as fh, cf.ThreadPoolExecutor(args.jobs) as pool:
        futs = [pool.submit(check, p, d, args.timeout, have_openpyxl) for p, d in files]
        for fut in cf.as_completed(futs):
            rec = fut.result()
            rec["file"] = os.path.relpath(rec["file"], args.corpus)
            fh.write(json.dumps(rec, ensure_ascii=False) + "\n")
            done += 1
            if done % 200 == 0:
                print("%d/%d" % (done, len(files)), file=sys.stderr)


if __name__ == "__main__":
    main()
