#!/usr/bin/env python3
"""Extract VBA source from real-world workbooks and run `elixcee check` on it.

Source is extracted with oletools (`pip install oletools`); nothing is executed.
Each workbook's modules are checked together as one project.

    python3 compat/realworld/vba_check.py CORPUS_DIR vba-results.jsonl
"""
import argparse
import hashlib
import json
import os
import subprocess
import sys
import tempfile

ROOT = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
CLI = os.environ.get("ELIXCEE_CLI") or os.path.join(ROOT, "target", "release", "elixcee")
EXTS = (".xlsm", ".xltm", ".xls", ".xlsb", ".xla", ".xlam")


def safe_name(name, used):
    base = "".join(c if c.isalnum() or c in "._-" else "_" for c in name) or "Module"
    if not base.lower().endswith((".bas", ".cls", ".frm")):
        base += ".bas"
    stem, ext = os.path.splitext(base)
    n, out = 1, base
    while out.lower() in used:
        n += 1
        out = "%s_%d%s" % (stem, n, ext)
    used.add(out.lower())
    return out


def main():
    try:
        from oletools.olevba import VBA_Parser
    except ImportError:
        sys.exit("pip install oletools")
    ap = argparse.ArgumentParser()
    ap.add_argument("corpus")
    ap.add_argument("results")
    args = ap.parse_args()
    seen = set()
    with open(args.results, "w") as fh:
        for dirpath, dirnames, filenames in os.walk(args.corpus):
            dirnames[:] = sorted(d for d in dirnames if d != ".git")
            for name in sorted(filenames):
                if not name.lower().endswith(EXTS):
                    continue
                path = os.path.join(dirpath, name)
                rec = {"file": os.path.relpath(path, args.corpus)}
                try:
                    parser = VBA_Parser(path)
                    if not parser.detect_vba_macros():
                        continue
                    modules = [
                        (vba_name, code)
                        for (_f, _s, vba_name, code) in parser.extract_macros()
                        if code and code.strip()
                    ]
                except Exception as exc:  # noqa: BLE001
                    rec["extract_error"] = str(exc)[:200]
                    fh.write(json.dumps(rec, ensure_ascii=False) + "\n")
                    continue
                # Only modules with code beyond the Attribute header.
                modules = [
                    (n, c) for n, c in modules
                    if any(l.strip() and not l.lstrip().startswith("Attribute ")
                           for l in c.splitlines())
                ]
                if not modules:
                    continue
                key = hashlib.sha256("\0".join(c for _, c in modules).encode()).hexdigest()
                if key in seen:
                    continue
                seen.add(key)
                rec["modules"] = len(modules)
                rec["lines"] = sum(c.count("\n") + 1 for _, c in modules)
                with tempfile.TemporaryDirectory() as tmp:
                    used, paths = set(), []
                    for vba_name, code in modules:
                        p = os.path.join(tmp, safe_name(vba_name, used))
                        with open(p, "w", encoding="utf-8") as out:
                            out.write(code)
                        paths.append(p)
                    try:
                        r = subprocess.run([CLI, "check", *paths, "--json"],
                                           capture_output=True, text=True, timeout=60)
                    except subprocess.TimeoutExpired:
                        rec["crash"] = "timeout"
                        fh.write(json.dumps(rec, ensure_ascii=False) + "\n")
                        continue
                    try:
                        verdict = json.loads(r.stdout)
                    except ValueError:
                        rec["crash"] = (r.stderr.strip().splitlines() or ["exit %d" % r.returncode])[-1][:300]
                        fh.write(json.dumps(rec, ensure_ascii=False) + "\n")
                        continue
                    diags = verdict.get("diagnostics", [])
                    rec["ok"] = verdict.get("ok")
                    rec["diagnostics"] = []
                    for d in diags[:20]:
                        loc = d.get("location") or {}
                        item = {k: d.get(k) for k in ("severity", "code", "message")}
                        if loc.get("file"):
                            item["module"] = os.path.basename(loc["file"])
                            item["line"] = loc.get("line")
                            src = open(loc["file"], encoding="utf-8").read().splitlines()
                            if item["line"] and 0 < item["line"] <= len(src):
                                item["source"] = src[item["line"] - 1].strip()[:200]
                        rec["diagnostics"].append(item)
                rec["sha256"] = key
                fh.write(json.dumps(rec, ensure_ascii=False) + "\n")


if __name__ == "__main__":
    main()
