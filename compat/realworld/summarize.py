#!/usr/bin/env python3
"""Summarize run.py results as Markdown.

    python3 compat/realworld/summarize.py results.jsonl [vba-results.jsonl]

Recalculation is only compared for files whose docProps/app.xml names
Microsoft Excel, and for .xls/.xlsb files: other writers (XlsxWriter, exceljs,
ClosedXML...) often store placeholder cached values such as 0.
"""
import collections
import json
import sys

STAGES = ("crash", "read_error", "load_error", "recalc_error", "save_error", "reread_error")


def stage(rec):
    for key in STAGES:
        if key in rec:
            return key
    return "ok"


def excel_cached(rec):
    name = rec["file"].lower()
    if name.endswith((".xls", ".xlsb")):
        return True
    return "microsoft excel" in (rec.get("producer") or "").lower()


def main():
    recs = [json.loads(line) for line in open(sys.argv[1], encoding="utf-8")]
    print("## File-level results (%d unique files)\n" % len(recs))
    by_ext = collections.defaultdict(collections.Counter)
    for rec in recs:
        by_ext[rec["file"].rsplit(".", 1)[-1].lower()][stage(rec)] += 1
    cols = ("ok",) + STAGES
    print("| ext | files | " + " | ".join(cols) + " |")
    print("|---|---:|" + "---:|" * len(cols))
    for ext in sorted(by_ext):
        c = by_ext[ext]
        print("| %s | %d | %s |" % (ext, sum(c.values()), " | ".join(str(c[k]) for k in cols)))

    print("\n## Save → reopen\n")
    saved = [r for r in recs if "save_ms" in r]
    rt = [r for r in saved if r.get("roundtrip_value_diffs") or r.get("roundtrip_formula_diffs")]
    val = [r for r in saved if r.get("validate_errors")]
    opx = [r for r in saved if r.get("openpyxl_reopen_error")]
    print("- saved: %d" % len(saved))
    print("- value/formula changed after reload: %d" % len(rt))
    print("- new `elixcee validate` errors (not in the source): %d" % len(val))
    print("- openpyxl cannot open the saved copy (but opens the source): %d" % len(opx))

    excel = [r for r in recs if excel_cached(r) and r.get("recalc_checked")]
    checked = sum(r["recalc_checked"] for r in excel)
    matched = sum(r["recalc_matched"] for r in excel)
    print("\n## Recalculation vs Excel's cached values\n")
    print("- files saved by Excel with formulas: %d" % len(excel))
    if checked:
        print("- formula cells: %d, same value: %d (%.1f%%)" % (checked, matched, 100.0 * matched / checked))
    print("- files with every formula matching: %d" % sum(
        1 for r in excel if r["recalc_checked"] == r["recalc_matched"]))
    funcs = collections.Counter()
    for r in excel:
        for name in r.get("mismatch_functions", {}):
            funcs[name] += 1
    if funcs:
        print("- functions in mismatching formulas (files): " + ", ".join(
            "%s %d" % kv for kv in funcs.most_common(15)))

    cjk = [r for r in recs if r.get("cjk")]
    if cjk:
        print("\n## Files with Japanese/Chinese/Korean text\n")
        print("- %d files, %d opened, %d cells" % (
            len(cjk), sum(1 for r in cjk if stage(r) == "ok"), sum(r.get("cells", 0) for r in cjk)))

    if len(sys.argv) > 2:
        vba = [json.loads(line) for line in open(sys.argv[2], encoding="utf-8")]
        checked = [r for r in vba if "ok" in r]
        print("\n## VBA projects (`elixcee check`)\n")
        print("- projects with code: %d, clean: %d, with errors: %d, extract failures: %d" % (
            len(checked), sum(1 for r in checked if r["ok"]),
            sum(1 for r in checked if not r["ok"]), sum(1 for r in vba if "extract_error" in r)))
        lines = sum(r.get("lines", 0) for r in checked)
        print("- source lines: %d" % lines)
        msgs = collections.Counter()
        for r in checked:
            for d in r.get("diagnostics", []):
                if d.get("severity") == "error":
                    msgs[d["message"][:80]] += 1
        for msg, n in msgs.most_common(15):
            print("  - %d × %s" % (n, msg))


if __name__ == "__main__":
    main()
