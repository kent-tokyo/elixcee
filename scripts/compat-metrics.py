#!/usr/bin/env python3
"""Summarize elixcee's compatibility evidence as four published rates.

Reads only committed or freshly generated result files; runs nothing:

* compat/corpus/results/elixcee-results.json and
  compat/vba-semantics/results/elixcee-results.json (written by
  `npm run corpus:run` / `npm run semantics:run`) for parse success, run
  completion and runs that skipped an unmodeled statement;
* their classified outcomes (`corpus:outcomes`, `semantics:report`) for
  agreement with elixcee's declared behavior;
* the newest Excel for Mac oracle files in compat/oracle-excel-mac/results/
  for agreement with Microsoft Excel and for Excel reopening saved files;
* the numbers CI enforces on every pull request against recorded Excel results:
  the known differences listed in compat/oracle-excel-mac/vba_business.py and
  the --min-matches floors of tests/python/test_formula_parity.py in ci.yml;
* the real-workbook totals in compat/realworld/RESULTS.md.

Usage: python3 -B scripts/compat-metrics.py [--markdown OUT.md] [--json OUT.json]
Without options it prints the Markdown report.
"""

from __future__ import annotations

import argparse
import ast
import json
import re
import sys
from collections import Counter
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
COMPAT = ROOT / "compat"
ORACLE = COMPAT / "oracle-excel-mac" / "results"


def load(path: Path):
    with path.open(encoding="utf-8") as stream:
        return json.load(stream)


def pct(numerator: int, denominator: int) -> str:
    if denominator == 0:
        return "n/a"
    return f"{100.0 * numerator / denominator:.1f}%"


def run_rates(results: list[dict]) -> dict:
    total = len(results)
    parse_errors = sum(1 for r in results if r.get("termination_class") == "parse_error")
    completed = sum(1 for r in results if r.get("ok") is True)
    with_skips = sum(1 for r in results if r.get("ok") is True and r.get("skipped"))
    reports_skips = any("skipped" in r for r in results if r.get("ok") is True)
    return {
        "total": total,
        "parsed": total - parse_errors,
        "completed": completed,
        "completed_with_skips": with_skips if reports_skips else None,
        "terminations": dict(Counter(r.get("termination_class", "?") for r in results)),
    }


def newest(kind_prefix: str, suffix: str = "json") -> Path | None:
    candidates = sorted(ORACLE.glob(f"{kind_prefix}-*.{suffix}"))
    return candidates[-1] if candidates else None


def oracle_summary(path: Path | None) -> dict | None:
    if path is None:
        return None
    data = load(path)
    summary = data.get("summary", {})
    env = data.get("environment", {})
    date = re.search(r"(\d{4}-\d{2}-\d{2})", path.name)
    return {
        "file": str(path.relative_to(ROOT)),
        "date": date.group(1) if date else None,
        "excel_version": env.get("excel_version"),
        "elixcee_commit": (env.get("elixcee_commit") or "")[:7] or None,
        "summary": summary,
    }


def enforced_excel_matches() -> dict:
    """Case counts that CI fails on, read from the checks themselves."""
    known: dict[str, set] = {"KNOWN": set(), "DEFAULT_ONLY": set()}
    total = None
    source = (ORACLE.parent / "vba_business.py").read_text(encoding="utf-8")
    for node in ast.parse(source).body:
        target = node.targets[0] if isinstance(node, ast.Assign) else getattr(node, "target", None)
        name = getattr(target, "id", None)
        if name in known:
            known[name] |= set(ast.literal_eval(node.value))
        elif name == "EXPECTED_CASES":
            total = sum(n.value for n in ast.walk(node.value) if isinstance(n, ast.Constant))
    both = total - len(known["KNOWN"])
    parity = (ROOT / "tests/python/test_formula_parity.py").read_text(encoding="utf-8")
    formulas = int(re.search(r"len\(cases\) != (\d+)", parity).group(1))
    workflow = (ROOT / ".github/workflows/ci.yml").read_text(encoding="utf-8")
    floors = {
        locale or "en-US": int(count)
        for locale, count in re.findall(
            r"test_formula_parity\.py(?: --locale (\S+))? --min-matches (\d+)", workflow
        )
    }
    return {
        "vba_business": {
            "total": total,
            "excel_compat": both,
            "default": both - len(known["DEFAULT_ONLY"]),
        },
        "formulas": {"total": formulas, "floors": floors},
    }


def real_workbooks() -> dict | None:
    text = (COMPAT / "realworld" / "RESULTS.md").read_text(encoding="utf-8")
    found = re.search(
        r"## Formulas that differ from Excel's saved value \((\S+)\)\s+"
        r"`report --verify` over the ([\d,]+) public files: ([\d,]+) formulas compared, "
        r"([\d,]+)\s+differ \([^;]*; ([\d,]+) not compared",
        text,
    )
    if found is None:
        print("compat/realworld/RESULTS.md: formula totals not found", file=sys.stderr)
        return None
    date, *numbers = found.groups()
    files, compared, differ, skipped = (int(n.replace(",", "")) for n in numbers)
    return {"date": date, "files": files, "compared": compared, "differ": differ,
            "not_compared": skipped}


def public_reopen() -> dict | None:
    path = newest("public-reopen", "jsonl")
    if path is None:
        return None
    with path.open(encoding="utf-8") as stream:
        head = json.loads(stream.readline())
    return {"date": head["environment"]["run_at"][:10],
            "excel_version": head["environment"]["excel_version"],
            "elixcee_commit": head["environment"]["elixcee_commit"][:7],
            "summary": head["summary"]}


def match_rate(summary: dict) -> tuple[int, int]:
    match = summary.get("MATCH", 0)
    return match, match + summary.get("MISMATCH", 0)


def collect() -> dict:
    corpus = load(COMPAT / "corpus" / "results" / "elixcee-results.json")
    semantics = load(COMPAT / "vba-semantics" / "results" / "elixcee-results.json")
    corpus_outcomes = load(COMPAT / "corpus" / "results" / "elixcee-outcomes-classified.json")
    semantics_report = load(COMPAT / "vba-semantics" / "results" / "report.json")
    return {
        "corpus": {**run_rates(corpus), "outcomes": corpus_outcomes.get("counts", {})},
        "vba_semantics": {
            **run_rates(semantics),
            "outcomes": semantics_report.get("counts", {}),
        },
        "excel": {
            "vba_semantics": oracle_summary(newest("vba-semantics")),
            "vba_extra": oracle_summary(newest("vba-extra")),
            "formula": oracle_summary(newest("formula-baseline")),
            "reopen": oracle_summary(newest("reopen")),
            "public_reopen": public_reopen(),
            "enforced": enforced_excel_matches(),
        },
        "real_workbooks": real_workbooks(),
    }


def markdown(m: dict) -> str:
    lines = [
        "# Compatibility metrics",
        "",
        "Generated by `scripts/compat-metrics.py` from the result files in",
        "`compat/`. Rates count cases, not lines of real-world VBA: the corpora",
        "are synthetic scenarios built around one feature each.",
        "",
        "## 1. Parse and 2. run completion",
        "",
        "| Corpus | Cases | Parsed | Ran to completion | Completed but skipped a statement |",
        "|---|---:|---:|---:|---:|",
    ]
    for label, key in (("VBA scenario corpus", "corpus"), ("VBA semantics cases", "vba_semantics")):
        r = m[key]
        skips = r["completed_with_skips"]
        skip_cell = "not recorded" if skips is None else f"{skips} ({pct(skips, r['completed'])})"
        lines.append(
            f"| {label} | {r['total']} | {r['parsed']} ({pct(r['parsed'], r['total'])}) "
            f"| {r['completed']} ({pct(r['completed'], r['total'])}) | {skip_cell} |"
        )
    lines += [
        "",
        "Cases that do not complete are mostly deliberate: runtime errors the case",
        "expects (division by zero, a missing sheet, a blocked `Shell`). Agreement",
        "with each corpus's declared outcome:",
        "",
    ]
    for label, key in (("VBA scenario corpus", "corpus"), ("VBA semantics cases", "vba_semantics")):
        counts = ", ".join(f"{k} {v}" for k, v in m[key]["outcomes"].items())
        lines.append(f"- {label}: {counts}")
    enforced = m["excel"]["enforced"]
    business, formulas = enforced["vba_business"], enforced["formulas"]
    real = m["real_workbooks"]
    lines += [
        "",
        "## 3. Same result as Microsoft Excel",
        "",
        "### Checked on every pull request",
        "",
        "Results recorded once in Excel for Mac 16.108 and replayed against each",
        "build. CI fails if fewer cases match.",
        "",
        "| Cases | Mode | Match |",
        "|---|---|---:|",
    ]
    for label, key in (("`--excel-compat`", "excel_compat"), ("defaults", "default")):
        lines.append(
            f"| VBA business scenarios | {label} | {business[key]}/{business['total']} "
            f"({pct(business[key], business['total'])}) |"
        )
    for locale, floor in sorted(formulas["floors"].items()):
        lines.append(
            f"| Formula cells | locale {locale} | {floor}/{formulas['total']} "
            f"({100.0 * floor / formulas['total']:.2f}%) |"
        )
    lines += [
        "",
        "The defaults keep elixcee's 1.x behavior where it differs from Excel, for",
        "example a cell that keeps assigned text as text; compat mode is planned to be",
        "the default in 2.0. The remaining scenarios are listed with their reasons in",
        "`compat/oracle-excel-mac/vba_business.py`. One formula case per locale is a known",
        "platform difference and is counted as not matching.",
        "",
    ]
    if real is not None:
        matched = real["compared"] - real["differ"]
        candidates = real["compared"] + real["not_compared"]
        lines += [
            "### Public workbooks",
            "",
            f"{matched:,} of {real['compared']:,} formulas "
            f"({100.0 * matched / real['compared']:.2f}%) in {real['files']:,} public files recalculate",
            f"to the value saved in the file ({real['date']}). {real['not_compared']:,} more "
            f"({pct(real['not_compared'], candidates)} of all) were not",
            "compared, mostly because they follow `TODAY`, `NOW` or `RAND`. Causes of the",
            "differences: [results](../compat/realworld/RESULTS.md).",
            "",
        ]
    lines += [
        "### Earlier probe runs",
        "",
        "Excel for Mac ran the same cases (`compat/oracle-excel-mac`) at the commit",
        "shown, so these do not describe the current version. The rate is",
        "MATCH / (MATCH + MISMATCH); cases Excel itself could not run",
        "(ORACLE_FAILURE, UNSUPPORTED) are left out and listed.",
        "",
        "| Probe set | Run on | Excel | elixcee commit | Match rate | Not compared |",
        "|---|---|---|---|---:|---|",
    ]
    for label, key in (
        ("VBA semantics", "vba_semantics"),
        ("VBA extra probes", "vba_extra"),
        ("Formulas", "formula"),
    ):
        o = m["excel"][key]
        if o is None:
            lines.append(f"| {label} | — | — | — | n/a | no result file |")
            continue
        match, compared = match_rate(o["summary"])
        rest = {k: v for k, v in o["summary"].items() if k not in ("MATCH", "MISMATCH")}
        rest_text = ", ".join(f"{k} {v}" for k, v in rest.items()) or "—"
        lines.append(
            f"| {label} | {o['date']} | {o['excel_version']} | {o['elixcee_commit']} "
            f"| {match}/{compared} ({pct(match, compared)}) | {rest_text} |"
        )
    reopen = m["excel"]["reopen"]
    lines += ["", "## 4. Excel reopens saved files", ""]
    if reopen is None:
        lines.append("No reopen result file.")
    else:
        clean = reopen["summary"].get("CLEAN_REOPEN", 0)
        total = sum(reopen["summary"].values())
        lines.append(
            f"{clean}/{total} ({pct(clean, total)}) workbooks saved by elixcee reopened "
            f"in Excel {reopen['excel_version']} without a repair prompt "
            f"({reopen['date']}, elixcee {reopen['elixcee_commit']})."
        )
    public = m["excel"]["public_reopen"]
    if public is not None:
        counts = dict(public["summary"])
        clean = counts.pop("CLEAN_REOPEN", 0)
        inherited = counts.pop("REOPEN_WITH_INHERITED_SOURCE_DEFECT", 0)
        excluded = counts.pop("ACTIVE_CONTENT_EXCLUDED", 0)
        failed = sum(counts.values())
        lines += [
            "",
            f"{clean + inherited}/{clean + inherited + failed} public UK government workbooks, saved without edits, reopened",
            f"in Excel {public['excel_version']} ({public['date']}, elixcee {public['elixcee_commit']}). "
            f"{inherited} of them carry structural",
            "problems that were already in the original file, and "
            f"{excluded} more files with active",
            "content were left out.",
        ]
    lines += [
        "",
        "Excel results are only as recent as the last Mac oracle run; rerun it",
        "(see `compat/oracle-excel-mac/README.md`) before quoting them for a release.",
        "",
    ]
    return "\n".join(lines)


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("--markdown", type=Path)
    parser.add_argument("--json", type=Path)
    args = parser.parse_args()
    metrics = collect()
    text = markdown(metrics)
    if args.markdown:
        args.markdown.write_text(text, encoding="utf-8")
    if args.json:
        args.json.write_text(json.dumps(metrics, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")
    if not args.markdown and not args.json:
        sys.stdout.write(text)
    return 0


if __name__ == "__main__":
    sys.exit(main())
