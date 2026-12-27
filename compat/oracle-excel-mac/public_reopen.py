"""Save public, passive XLSX workbooks and reopen them in Excel for Mac."""

import argparse
import collections
import hashlib
import json
import re
import tempfile
import warnings
import zipfile
from copy import copy
from pathlib import Path
from xml.etree import ElementTree

import elixcee
import openpyxl
import runner

MAX_PART_BYTES = 35_000_000
MAX_PACKAGE_BYTES = 160_000_000


def check_passive(path):
    with zipfile.ZipFile(path) as archive:
        size = 0
        for item in archive.infolist():
            name = item.filename.lower()
            size += item.file_size
            if item.file_size > MAX_PART_BYTES or size > MAX_PACKAGE_BYTES:
                return "expanded package exceeds processing limit"
            if re.search(
                r"vbaproject|macrosheets|activex|embeddings|externallinks|connections|querytables", name
            ):
                return f"active part {item.filename}"
            if name.endswith(".rels"):
                for rel in ElementTree.fromstring(archive.read(item)):
                    if rel.get("TargetMode") == "External" and not rel.get("Type", "").endswith("/hyperlink"):
                        return f"external data relationship in {item.filename}"
            if name == "[content_types].xml":
                types = archive.read(item).lower()
                if b"macroenabled" in types or b"macrosheet" in types:
                    return "macro-capable content type"
            if name.startswith("xl/worksheets/") and name.endswith(".xml"):
                if re.search(rb"WEBSERVICE\s*\(|RTD\s*\(|DDE\s*\(", archive.read(item), re.I):
                    return f"external formula in {item.filename}"
    return None


def canonical_value(cell):
    value = cell.value
    if cell.data_type == "f" and not isinstance(value, str):
        value = (dict(value), getattr(value, "text", None))
    return cell.data_type, value


def comparison(source, output):
    mismatches = collections.Counter()
    first = {}
    inspected = 0

    def mismatch(key, where):
        mismatches[key] += 1
        first.setdefault(key, where)

    for cached in (False, True):
        with warnings.catch_warnings():
            warnings.simplefilter("ignore", UserWarning)
            before = openpyxl.load_workbook(source, data_only=cached, rich_text=True)
            after = openpyxl.load_workbook(output, data_only=cached, rich_text=True)
        try:
            if before.sheetnames != after.sheetnames:
                mismatch("sheet_names", "workbook")
            style_seen = set()
            for name in before.sheetnames:
                if (
                    name not in after
                    or not hasattr(before[name], "_cells")
                    or not hasattr(after[name], "_cells")
                ):
                    continue
                a, b = before[name], after[name]
                for key in a._cells.keys() | b._cells.keys():
                    ca, cb = a._cells.get(key), b._cells.get(key)
                    va = canonical_value(ca) if ca is not None else ("n", None)
                    vb = canonical_value(cb) if cb is not None else ("n", None)
                    if va != vb and not (va[1] is None and vb[1] is None):
                        mismatch("cached_value" if cached else "source_value_or_formula", f"{name}!{key}")
                    if cached:
                        continue
                    sa = ca.style_id if ca is not None else 0
                    sb = cb.style_id if cb is not None else 0
                    if (sa, sb) not in style_seen:
                        if ca is None:
                            ca = a.cell(*key)
                        if cb is None:
                            cb = b.cell(*key)
                        if (
                            any(
                                getattr(ca, prop) != copy(getattr(cb, prop))
                                for prop in (
                                    "font",
                                    "fill",
                                    "border",
                                    "alignment",
                                    "protection",
                                )
                            )
                            or ca.number_format != cb.number_format
                        ):
                            mismatch("style", f"{name}!{key}")
                        style_seen.add((sa, sb))
                    inspected += 1
        finally:
            before.close()
            after.close()
    return {"cells": inspected, "mismatch_counts": dict(mismatches), "first_mismatches": first}


def measure(record, source, folder, osa, open_wait):
    filename = record["file"]
    if Path(filename).name != filename or not filename.lower().endswith(".xlsx"):
        raise ValueError(f"invalid workbook filename: {filename!r}")
    src = source / filename
    dst = folder / f"elixcee-public-{record['sha256'][:16]}.xlsx"
    try:
        if hashlib.sha256(src.read_bytes()).hexdigest() != record["sha256"]:
            return {"verdict": "INPUT_NOT_VERIFIED"}
        blocked = check_passive(src)
        if blocked:
            return {"verdict": "ACTIVE_CONTENT_EXCLUDED", "reason": blocked}
        vm = elixcee.load_workbook(str(src))
        vm.save_workbook(str(dst))
        blocked = check_passive(dst)
        if blocked:
            return {"verdict": "OUTPUT_ACTIVE_CONTENT", "reason": blocked}
        cmp = comparison(src, dst)
        mechanical = runner.mechanical(src, dst)
    except Exception as exc:
        return {"verdict": "SAVE_OR_INSPECTION_ERROR", "error": f"{type(exc).__name__}: {exc}"}
    response = osa.run(runner.OPEN_SCRIPT, [str(dst), dst.name, str(open_wait)], timeout_s=open_wait + 10)
    state, _, detail = response.stdout.strip().partition(runner.FIELD_SEP)
    if response.status != "DONE" or state != "OPENED":
        verdict = (
            "EXCEL_REPAIR_REQUIRED"
            if state == "DIALOG" and runner.is_repair_prompt(detail)
            else "ORACLE_FAILURE"
        )
        clear = osa.run('on run argv\n tell application "Microsoft Excel" to count workbooks\nend run')
        return {
            "verdict": verdict,
            "status": response.status,
            "open_state": state,
            "detail": detail or response.stderr,
            "stop": clear.status != "DONE" or clear.stdout.strip() != "0",
            "comparison": cmp,
            "mechanical": mechanical,
        }
    names = osa.run(runner.READBACK_SCRIPT, [dst.name])
    closed = osa.run(runner.CLOSE_SCRIPT, [dst.name])
    if names.status != "DONE" or closed.status != "DONE":
        return {
            "verdict": "ORACLE_FAILURE",
            "status": names.status,
            "stop": True,
            "detail": names.stderr or closed.stderr,
        }
    state = "CLEAN_REOPEN"
    if runner.is_repair_prompt(detail):
        state = "EXCEL_REPAIR_REQUIRED"
    elif cmp["mismatch_counts"]:
        state = "PRESERVATION_MISMATCH"
    elif not mechanical["ok"]:
        # Compare the same strict checker on both archives. An unchanged
        # source defect may coexist with a clean, unchanged Excel reopen.
        from mechanical_check import check_roundtrip

        original = sorted(check_roundtrip(src, src)["violations"])
        saved = sorted(check_roundtrip(src, dst)["violations"])
        structural_only = all(
            verdict == "CLEAN" for check, verdict in mechanical["verdicts"].items() if check != "structural"
        )
        if structural_only and original and original == saved:
            state = "REOPEN_WITH_INHERITED_SOURCE_DEFECT"
            mechanical["inherited_violations"] = original
        else:
            state = "PRESERVATION_MISMATCH"
            mechanical["original_violations"] = original
            mechanical["saved_violations"] = saved
    return {"verdict": state, "comparison": cmp, "mechanical": mechanical, "excel_opened": True}


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--manifest", required=True, type=Path)
    parser.add_argument(
        "--source", required=True, type=Path, help="directory containing the verified workbooks"
    )
    parser.add_argument("--out", required=True, type=Path)
    parser.add_argument("--open-wait", type=int, default=22)
    parser.add_argument("--only", action="append", help="restrict to a SHA-256 value (repeatable)")
    args = parser.parse_args()
    if args.open_wait < 1:
        parser.error("--open-wait must be positive")
    records = json.loads(args.manifest.read_text(encoding="utf-8"))
    if args.only:
        selected = set(args.only)
        records = [record for record in records if record["sha256"] in selected]
        missing = selected - {record["sha256"] for record in records}
        if missing:
            parser.error(f"no manifest entries for {sorted(missing)}")
    hashes = {record["sha256"] for record in records}
    if (
        len(hashes) != len(records)
        or not hashes
        or any(not re.fullmatch(r"[0-9a-f]{64}", digest) for digest in hashes)
    ):
        parser.error("manifest requires unique SHA-256 digests")
    base = runner.default_workdir()
    base.mkdir(exist_ok=True)
    osa = runner.Osascript(timeout_s=20, recover=None)
    environment = runner.environment(osa)
    if not environment["ui_scripting"] or not environment["excel_version"]:
        parser.error("Excel and accessibility access are required")
    completed = set()
    if args.out.exists():
        previous = [json.loads(line) for line in args.out.read_text(encoding="utf-8").splitlines()]
        keys = ("elixcee_commit", "elixcee_worktree_dirty", "excel_version", "excel_build")
        if not previous or any(previous[0]["environment"][key] != environment[key] for key in keys):
            parser.error("existing report has a different environment")
        completed = {row["sha256"] for row in previous[1:]}
    counts = collections.Counter()
    with args.out.open("a", encoding="utf-8") as out:
        if not completed and out.tell() == 0:
            print(json.dumps({"environment": environment}), file=out, flush=True)
        for record in records:
            if record["sha256"] in completed:
                continue
            with tempfile.TemporaryDirectory(prefix="public-reopen-", dir=base) as workdir:
                result = measure(record, args.source, Path(workdir), osa, args.open_wait)
            print(json.dumps({**record, **result}, ensure_ascii=False), file=out, flush=True)
            counts[result["verdict"]] += 1
            if result.get("stop"):
                break
    print(json.dumps(counts, sort_keys=True))


if __name__ == "__main__":
    main()
