#!/usr/bin/env python3
"""Drive Microsoft Excel for Mac as an oracle for elixcee.

This is the shared runner from P1-A of the 1.0.15+ plan. Every Excel call goes
through ``Osascript.run``. That method runs ``osascript`` as a child process
with a per-call deadline. When a call exceeds its deadline, the runner kills
Excel, relaunches it, records the case as ``TIMEOUT`` and moves on, so one hung
case cannot stop a run.

Subcommands:

* ``env``     Print the environment record (Excel version/build, macOS, locale,
              elixcee commit) without running any case.
* ``formula`` Evaluate the formula probes in a probe file in both Excel and
              elixcee, then write one result file (see RESULTS.md).
* ``reopen``  Edit each fixture in a reopen manifest with elixcee, reopen the
              output in Excel, detect a repair prompt and read values back.
* ``vba``     Run VBA scenarios in Excel (through a host workbook that injects
              them, see vba_oracle.py) and in elixcee, and compare outcomes.

Both the formula and reopen commands accept ``--osascript`` so the self-test
(``test_runner.py``) can substitute a fake Excel. Results are only evidence
when ``oracle`` is ``microsoft_excel`` and the run used the real ``osascript``.
The self-test results are never written under ``results/``.
"""

from __future__ import annotations

import argparse
import datetime as _dt
import json
import math
import os
import platform
import re
import shutil
import subprocess
import sys
import tempfile
import time
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Callable

HERE = Path(__file__).resolve().parent
REPO = HERE.parent.parent
if str(HERE) not in sys.path:  # vba_oracle.py sits beside this file, also under `python -I`
    sys.path.insert(0, str(HERE))
SCHEMA_VERSION = 1
STATUSES = ("DONE", "TIMEOUT", "ERROR", "NO_OUTPUT")
FORMULA_VERDICTS = ("MATCH", "MISMATCH", "ELIXCEE_ERROR", "ORACLE_FAILURE", "UNSUPPORTED")
REOPEN_VERDICTS = (
    "CLEAN_REOPEN",
    "EXCEL_REPAIR_REQUIRED",
    "READBACK_MISMATCH",
    "ELIXCEE_ERROR",
    "MECHANICAL_CHECK_FAILED",
    "ORACLE_FAILURE",
)
EXCEL_APP = "Microsoft Excel"
FIELD_SEP = "\x1f"  # unit separator: never appears in probe values
ROW_SEP = "\x1e"  # record separator


# ── osascript with a deadline ───────────────────────────────────────────────


@dataclass
class CallResult:
    status: str  # one of STATUSES
    stdout: str = ""
    stderr: str = ""
    elapsed_s: float = 0.0


def recover_excel() -> None:
    """Kill Excel and relaunch it in the background after a hung call."""
    subprocess.run(["pkill", "-9", "-x", EXCEL_APP], check=False)
    time.sleep(2.0)
    subprocess.run(["open", "-g", "-a", EXCEL_APP], check=False)
    time.sleep(8.0)


class Osascript:
    def __init__(
        self,
        timeout_s: float = 60.0,
        executable: str = "osascript",
        recover: Callable[[], None] | None = recover_excel,
    ) -> None:
        self.timeout_s = timeout_s
        self.executable = executable
        self.recover = recover
        self.timeouts = 0

    def run(self, script: str, args: list[str] | None = None, timeout_s: float | None = None) -> CallResult:
        """Run an AppleScript; script arguments arrive as ``argv`` in ``on run``.

        Passing data as arguments (never by splicing it into the source) means
        formulas and paths need no AppleScript escaping.
        """
        deadline = self.timeout_s if timeout_s is None else timeout_s
        start = time.monotonic()
        try:
            proc = subprocess.Popen(
                [self.executable, "-", *(args or [])],
                stdin=subprocess.PIPE,
                stdout=subprocess.PIPE,
                stderr=subprocess.PIPE,
                text=True,
                encoding="utf-8",
            )
        except OSError as exc:
            return CallResult("ERROR", "", f"cannot start {self.executable}: {exc}")
        try:
            out, err = proc.communicate(script, timeout=deadline)
        except subprocess.TimeoutExpired:
            proc.kill()
            proc.communicate()
            self.timeouts += 1
            if self.recover is not None:
                self.recover()
            return CallResult("TIMEOUT", "", f"no response within {deadline:g}s", time.monotonic() - start)
        elapsed = time.monotonic() - start
        if proc.returncode != 0:
            return CallResult("ERROR", out, err.strip(), elapsed)
        if not out.strip():
            return CallResult("NO_OUTPUT", out, err.strip(), elapsed)
        return CallResult("DONE", out, err.strip(), elapsed)


# ── environment record ─────────────────────────────────────────────────────

ENV_SCRIPT = f"""
on run argv
  tell application "{EXCEL_APP}"
    set v to version as text
    set b to ""
    try
      set b to (build as text)
    end try
  end tell
  return v & "{FIELD_SEP}" & b
end run
"""


def _cmd(args: list[str]) -> str:
    try:
        return subprocess.run(args, capture_output=True, text=True, check=False, timeout=10).stdout.strip()
    except (OSError, subprocess.TimeoutExpired):
        return ""


def environment(osa: Osascript) -> dict[str, Any]:
    excel_version, excel_build = "", ""
    result = osa.run(ENV_SCRIPT, timeout_s=30)
    if result.status == "DONE":
        parts = result.stdout.strip().split(FIELD_SEP)
        excel_version = parts[0]
        excel_build = parts[1] if len(parts) > 1 else ""
    commit = _cmd(["git", "-C", str(REPO), "rev-parse", "HEAD"])
    dirty = bool(_cmd(["git", "-C", str(REPO), "status", "--porcelain", "--untracked-files=no"]))
    try:
        import elixcee  # noqa: PLC0415

        elixcee_file = getattr(elixcee, "__file__", "") or ""
    except ImportError:
        elixcee_file = ""
    ui = osa.run(UI_SCRIPTING_SCRIPT, timeout_s=15)
    return {
        "oracle": "microsoft_excel" if osa.executable == "osascript" else "simulated",
        # System Events UI scripting (Accessibility permission). Without it the
        # repair-prompt check in `reopen` cannot see dialogs at all.
        "ui_scripting": ui.status == "DONE" and ui.stdout.strip().lower() == "true",
        "excel_version": excel_version,
        "excel_build": excel_build,
        "macos_version": _cmd(["sw_vers", "-productVersion"]) or platform.platform(),
        "locale": _cmd(["defaults", "read", "-g", "AppleLocale"]) or os.environ.get("LANG", ""),
        "elixcee_commit": commit,
        "elixcee_worktree_dirty": dirty,
        "elixcee_module": elixcee_file,
        "python": platform.python_version(),
        "run_at": _dt.datetime.now(_dt.timezone.utc).replace(microsecond=0).isoformat(),
    }


# ── value normalization shared by both sides ────────────────────────────────

EXCEL_ERROR_TYPES = {1: "#NULL!", 2: "#DIV/0!", 3: "#VALUE!", 4: "#REF!", 5: "#NAME?", 6: "#NUM!", 7: "#N/A", 8: "#GETTING_DATA"}
EPOCH_1900 = _dt.date(1899, 12, 30)


def date_serial(value: _dt.date | _dt.datetime) -> float:
    """Excel 1900-system serial; serials before 1900-03-01 count the phantom 1900-02-29."""
    if isinstance(value, _dt.datetime):
        base = _dt.datetime.combine(EPOCH_1900, _dt.time())
        serial = (value - base).total_seconds() / 86400.0
        day = value.date()
    else:
        serial = float((value - EPOCH_1900).days)
        day = value
    if day < _dt.date(1900, 3, 1):
        serial -= 1
    return serial


def normalize_elixcee(value: Any) -> dict[str, Any]:
    if value is None:
        return {"type": "blank", "value": None}
    code = getattr(value, "code", None)
    if isinstance(code, str):
        return {"type": "error", "value": code}
    if isinstance(value, bool):
        return {"type": "boolean", "value": value}
    if isinstance(value, (int, float)):
        return {"type": "number", "value": float(value)}
    if isinstance(value, (_dt.date, _dt.datetime)):
        return {"type": "number", "value": date_serial(value)}
    if value == "1900-02-29":
        # serial 60: datetime.date cannot hold Excel's fictitious leap day, so the
        # Python API returns it as text
        return {"type": "number", "value": 60.0}
    if isinstance(value, str):
        return {"type": "string", "value": value}
    if isinstance(value, list):
        return {"type": "array", "value": None}
    return {"type": "unknown", "value": repr(value)}


def parse_excel_field(field: str) -> Any:
    """Decode one ``<tag>:<text>`` field produced by the AppleScript encoder."""
    tag, _, text = field.partition(":")
    if tag == "n":
        return float(text.replace(",", "."))
    if tag == "b":
        return text.strip().lower() == "true"
    if tag == "s":
        return text
    if tag == "e":  # empty
        return None
    if tag == "d":  # AppleScript date: year-month-day-seconds since midnight
        year, month, day, seconds = (int(float(x)) for x in text.split("-"))
        base = _dt.datetime(year, month, day) + _dt.timedelta(seconds=seconds)
        return date_serial(base) if seconds else date_serial(base.date())
    return text


def normalize_excel(value: Any, type_code: Any, error_type: Any) -> dict[str, Any]:
    """Combine a cell value with its ``TYPE()`` and ``ERROR.TYPE()`` helper cells."""
    try:
        kind = int(float(type_code)) if type_code is not None else None
    except (TypeError, ValueError):
        kind = None
    if kind == 16:
        try:
            return {"type": "error", "value": EXCEL_ERROR_TYPES.get(int(float(error_type)), f"#ERR{error_type}")}
        except (TypeError, ValueError):
            return {"type": "error", "value": "#UNKNOWN"}
    if kind == 64:
        return {"type": "array", "value": None}
    if kind == 4 or isinstance(value, bool):
        return {"type": "boolean", "value": bool(value)}
    if kind == 1:
        if value is None or value == "":
            return {"type": "blank", "value": None}
        return {"type": "number", "value": float(value)}
    if kind == 2:
        return {"type": "string", "value": "" if value is None else str(value)}
    return {"type": "unknown", "value": value}


def decode_helper_row(fields: list[Any]) -> dict[str, Any]:
    """Decode FORMULA_SCRIPT's helper cells: TYPE, ERROR.TYPE, number, text, logical."""
    fields = (list(fields) + [None] * 5)[:5]
    kind_raw, error_type, number, text, logical = fields
    try:
        kind = int(float(kind_raw))
    except (TypeError, ValueError):
        return {"type": "unknown", "value": kind_raw}
    if kind == 16:
        try:
            return {"type": "error", "value": EXCEL_ERROR_TYPES.get(int(float(error_type)), f"#ERR{error_type}")}
        except (TypeError, ValueError):
            return {"type": "error", "value": "#UNKNOWN"}
    if kind == 64:
        return {"type": "array", "value": None}
    if kind == 4:
        return {"type": "boolean", "value": float(logical or 0) == 1}
    if kind == 1:
        return {"type": "number", "value": float(number or 0)}
    if kind == 2:
        return {"type": "string", "value": "" if text is None else str(text)}
    return {"type": "unknown", "value": kind}


def values_match(excel: dict[str, Any], ours: dict[str, Any], rel_tol: float = 1e-9) -> bool:
    if excel["type"] != ours["type"]:
        # Excel's TYPE() reports a blank reference result as number 0.
        if excel["type"] == "number" and ours["type"] == "blank":
            return excel["value"] == 0
        return False
    if excel["type"] == "number":
        a, b = excel["value"], ours["value"]
        return math.isclose(a, b, rel_tol=rel_tol, abs_tol=1e-12)
    return excel["value"] == ours["value"]


# ── formula oracle ───────────────────────────────────────────────────────────

# argv: <first data row> <setup count> (<address> <input>)* (<formula>)*
# Probes go to column Z from the first data row down. Column Z itself is never
# read back: reading a range that holds an error value can break the Apple
# Event connection (-609 on Excel 16.108). Helper columns hold only plain
# numbers and text: AA TYPE(), AB ERROR.TYPE(), AC the number, AD the text and
# AE the logical value (1/0, -1 when not logical). They are formatted General
# so a date result comes back as its serial instead of a date object.
ENC_HANDLER = """
on enc(v)
  set c to class of v
  if c is real or c is integer then return "n:" & (v as text)
  if c is boolean then return "b:" & (v as text)
  if c is date then return "d:" & (year of v) & "-" & ((month of v) as integer) & "-" & (day of v) & "-" & (time of v)
  if c is text or c is string then
    if v is "" then return "e:"
    return "s:" & v
  end if
  if v is missing value then return "e:"
  return "?:" & (v as text)
end enc
"""

FORMULA_SCRIPT = ENC_HANDLER + f"""
on run argv
  set firstRow to (item 1 of argv) as integer
  set setupCount to (item 2 of argv) as integer
  tell application "{EXCEL_APP}"
    set wb to make new workbook
    try
      set ws to worksheet 1 of wb
      repeat with i from 0 to setupCount - 1
        set formula of range (item (3 + i * 2) of argv) of ws to (item (4 + i * 2) of argv)
      end repeat
      set formulaStart to 3 + setupCount * 2
      set n to (count of argv) - formulaStart + 1
      set lastRow to firstRow + n - 1
      repeat with i from 0 to n - 1
        set r to firstRow + i
        set formula of range ("Z" & r) of ws to (item (formulaStart + i) of argv)
        set formula of range ("AA" & r) of ws to "=TYPE(Z" & r & ")"
        set formula of range ("AB" & r) of ws to "=IFERROR(ERROR.TYPE(Z" & r & "),0)"
        set formula of range ("AC" & r) of ws to "=IF(ISNUMBER(Z" & r & "),Z" & r & ",0)"
        set formula of range ("AD" & r) of ws to "=IF(ISTEXT(Z" & r & "),Z" & r & ",\\"\\")"
        set formula of range ("AE" & r) of ws to "=IF(ISLOGICAL(Z" & r & "),IF(Z" & r & ",1,0),-1)"
      end repeat
      set number format of range ("AA" & firstRow & ":AE" & lastRow) of ws to "General"
      calculate
      set rowsOut to value of range ("AA" & firstRow & ":AE" & lastRow) of ws
    on error errMsg number errNum
      try
        close wb saving no
      end try
      error errMsg number errNum
    end try
    close wb saving no
  end tell
  set out to ""
  repeat with rowItem in rowsOut
    set lineOut to ""
    repeat with v in rowItem
      set lineOut to lineOut & my enc(contents of v) & "{FIELD_SEP}"
    end repeat
    set out to out & lineOut & "{ROW_SEP}"
  end repeat
  return out
end run
"""


def excel_input_text(value: Any) -> str:
    """Text for Excel's ``formula`` property that stores ``value`` as a constant."""
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, (int, float)):
        return repr(value)
    text = str(value)
    if text.startswith("="):
        return text
    try:
        float(text)
        return "'" + text
    except ValueError:
        pass
    if text.upper() in ("TRUE", "FALSE"):
        return "'" + text
    return text


def a1_to_rc(address: str) -> tuple[int, int]:
    letters = "".join(ch for ch in address if ch.isalpha()).upper()
    digits = "".join(ch for ch in address if ch.isdigit())
    col = 0
    for ch in letters:
        col = col * 26 + (ord(ch) - 64)
    return int(digits), col


def load_probe_file(path: Path) -> dict[str, Any]:
    doc = json.loads(path.read_text(encoding="utf-8"))
    errors = validate_probe_file(doc)
    if errors:
        raise SystemExit("\n".join(f"{path}: {e}" for e in errors))
    return doc


def validate_probe_file(doc: Any) -> list[str]:
    errors: list[str] = []
    if not isinstance(doc, dict) or doc.get("schema_version") != SCHEMA_VERSION:
        return ["schema_version must be 1"]
    groups = doc.get("groups")
    if not isinstance(groups, list) or not groups:
        return ["groups must be a non-empty list"]
    seen: set[str] = set()
    for gi, group in enumerate(groups):
        setup = group.get("setup", {})
        if not isinstance(setup, dict):
            errors.append(f"groups[{gi}].setup must be an object of address -> value")
        for address in setup:
            row, col = a1_to_rc(address)
            if col >= 26:
                errors.append(f"groups[{gi}].setup {address}: columns Z and beyond are reserved for probes")
        probes = group.get("probes")
        if not isinstance(probes, list) or not probes:
            errors.append(f"groups[{gi}].probes must be a non-empty list")
            continue
        for pi, probe in enumerate(probes):
            pid = probe.get("id")
            if not isinstance(pid, str) or not pid:
                errors.append(f"groups[{gi}].probes[{pi}].id must be a non-empty string")
            elif pid in seen:
                errors.append(f"duplicate probe id: {pid}")
            else:
                seen.add(pid)
            formula = probe.get("formula")
            if not isinstance(formula, str) or not formula.startswith("="):
                errors.append(f"probe {pid}: formula must start with '='")
    return errors


def evaluate_elixcee(group: dict[str, Any]) -> list[dict[str, Any]]:
    import elixcee  # noqa: PLC0415

    out = []
    for index, probe in enumerate(group["probes"]):
        row = 1 + index  # the same cell Excel uses, so ROW()/relative refs agree
        try:
            vm = elixcee.Vm()
            for address, value in group.get("setup", {}).items():
                srow, scol = a1_to_rc(address)
                if isinstance(value, str) and value.startswith("="):
                    vm.set_cell_formula(srow, scol, value)
                else:
                    vm.set_cell(srow, scol, value)
            vm.set_cell_formula(row, 26, probe["formula"])
            vm.recalculate()
            out.append(normalize_elixcee(vm.get_cell(row, 26)))
        except Exception as exc:  # noqa: BLE001 - every failure is recorded per probe
            out.append({"type": "elixcee_error", "value": f"{type(exc).__name__}: {exc}"})
    return out


def evaluate_excel(
    osa: Osascript, group: dict[str, Any], timeout_s: float, first_row: int = 1
) -> tuple[CallResult, list[dict[str, Any]]]:
    args = [str(first_row), str(len(group.get("setup", {})))]
    for address, value in group.get("setup", {}).items():
        args += [address, excel_input_text(value)]
    args += [p["formula"] for p in group["probes"]]
    result = osa.run(FORMULA_SCRIPT, args, timeout_s=timeout_s)
    if result.status != "DONE":
        return result, []
    rows = [r for r in result.stdout.rstrip("\n").split(ROW_SEP) if r != ""]
    decoded = []
    for row in rows:
        try:
            fields = [parse_excel_field(f) for f in row.split(FIELD_SEP) if f != ""]
        except ValueError as exc:
            result.status = "ERROR"
            result.stderr = f"undecodable Excel value {row!r}: {exc}"
            return result, []
        decoded.append(decode_helper_row(fields))
    if len(decoded) != len(group["probes"]):
        result.status = "NO_OUTPUT"
        result.stderr = f"expected {len(group['probes'])} rows, got {len(decoded)}"
        return result, []
    return result, decoded


def excel_per_probe(osa: Osascript, group: dict[str, Any], timeout_s: float) -> list[tuple[CallResult, dict[str, Any] | None]]:
    """Evaluate a group in one workbook; if that call fails, retry each probe alone.

    A probe keeps its row in the retry, so ROW() and relative references agree
    with the elixcee side. One probe that breaks the Excel call then fails alone
    instead of taking its whole group with it.
    """
    call, values = evaluate_excel(osa, group, timeout_s)
    if call.status == "DONE":
        return [(call, value) for value in values]
    results = []
    for index, probe in enumerate(group["probes"]):
        single = {**group, "probes": [probe]}
        one_call, one = evaluate_excel(osa, single, timeout_s, first_row=index + 1)
        one_call.stderr = (one_call.stderr + f" (group call failed first: {call.status} {call.stderr})").strip()
        results.append((one_call, one[0] if one else None))
    return results


def formula_verdict(call: CallResult, excel: dict[str, Any] | None, mine: dict[str, Any]) -> tuple[str, str | None]:
    if call.status != "DONE" or excel is None:
        return "ORACLE_FAILURE", call.stderr
    if mine["type"] == "elixcee_error":
        return "ELIXCEE_ERROR", None
    if excel == {"type": "error", "value": "#NAME?"} and mine != excel:
        # Excel 16.108's AppleScript `formula` setter leaves some newer functions
        # (MAXIFS, XMATCH, TEXTJOIN, ...) unrecognized; that is not Excel's answer.
        return "ORACLE_FAILURE", "Excel returned #NAME? for a function elixcee evaluates; AppleScript formula entry did not register it"
    if "array" in (excel["type"], mine["type"]) or excel["type"] == "unknown":
        return "UNSUPPORTED", None
    return ("MATCH" if values_match(excel, mine) else "MISMATCH"), None


# Functions that Excel 16.108's AppleScript `formula` setter leaves as #NAME?
# (observed on 2026-11-28). A probe that uses one is not Excel's answer even when
# the #NAME? is hidden, e.g. COUNT(SEQUENCE(3)) counts the error as 0.
APPLESCRIPT_UNREGISTERED = frozenset({"MAXIFS", "MINIFS", "XMATCH", "TEXTJOIN", "IFS", "SEQUENCE"})


def function_names(formula: str) -> set[str]:
    """Upper-case names called in a formula, ignoring string literals."""
    code = re.sub(r'"(?:[^"]|"")*"', '""', formula)
    return {name.upper().removeprefix("_XLFN.") for name in re.findall(r"([A-Za-z_][A-Za-z0-9_.]*)\s*\(", code)}


def unregistered_dependency(formula: str, unregistered: set[str]) -> str | None:
    hits = sorted(function_names(formula) & unregistered)
    return ", ".join(hits) or None


def run_formula(osa: Osascript, probe_path: Path, timeout_s: float, file_entry: bool = True) -> dict[str, Any]:
    doc = load_probe_file(probe_path)
    cases = []
    unregistered = set(APPLESCRIPT_UNREGISTERED)
    for group in doc["groups"]:
        ours = evaluate_elixcee(group)
        theirs = excel_per_probe(osa, group, timeout_s)
        for probe, mine, (call, excel) in zip(group["probes"], ours, theirs):
            verdict, error = formula_verdict(call, excel, mine)
            names = function_names(probe["formula"])
            if verdict == "ORACLE_FAILURE" and excel == {"type": "error", "value": "#NAME?"} and len(names) == 1:
                unregistered |= names  # learn only when the culprit is unambiguous
            cases.append({
                "id": probe["id"],
                "group": group.get("id", ""),
                "formula": probe["formula"],
                "status": call.status,
                "excel": excel,
                "elixcee": mine,
                "verdict": verdict,
                "error": error,
            })
    # second pass: a probe that depends on an unregistered function cannot be compared
    for case in cases:
        if case["verdict"] in ("MATCH", "MISMATCH"):
            names = unregistered_dependency(case["formula"], unregistered)
            if names:
                case["verdict"] = "ORACLE_FAILURE"
                case["error"] = f"uses {names}, which Excel's AppleScript formula entry leaves as #NAME?"
        case["entry"] = "applescript"
    if file_entry:
        retry_through_file(osa, doc, cases, unregistered)
    return {"kind": "formula", "probe_file": _rel(probe_path), "cases": cases}


def needs_file_entry(case: dict[str, Any], unregistered: set[str]) -> bool:
    if case["verdict"] != "ORACLE_FAILURE":
        return False
    return case["excel"] == {"type": "error", "value": "#NAME?"} or bool(unregistered_dependency(case["formula"], unregistered))


def retry_through_file(osa: Osascript, doc: dict[str, Any], cases: list[dict[str, Any]], unregistered: set[str]) -> None:
    """Re-run AppleScript-entry failures caused by unregistered functions through an XLSX file."""
    base = default_workdir()
    base.mkdir(exist_ok=True)
    retried: list[dict[str, Any]] = []
    with tempfile.TemporaryDirectory(prefix="formula-", dir=base) as tmp:
        for group in doc["groups"]:
            targets = []
            for index, probe in enumerate(group["probes"]):
                case = next(c for c in cases if c["id"] == probe["id"] and c["group"] == group.get("id", ""))
                if needs_file_entry(case, unregistered):
                    targets.append((index + 1, case))
            if not targets:
                continue
            call, by_row = evaluate_excel_file(osa, group, [(row, c["formula"]) for row, c in targets], Path(tmp))
            for row, case in targets:
                excel = by_row.get(row)
                verdict, error = formula_verdict(call, excel, case["elixcee"])
                if verdict == "ORACLE_FAILURE" and excel == {"type": "error", "value": "#NAME?"}:
                    error = "Excel returned #NAME? for the probe in an XLSX file too"
                case.update(entry="xlsx_file", status=call.status, excel=excel, verdict=verdict, error=error,
                            applescript_error=case.get("error"))
                retried.append(case)
    # Same rule as the AppleScript pass: a function that is #NAME? in the file
    # too poisons every probe that calls it, e.g. COUNT(SEQUENCE(3)) counts the
    # error as 0. Learn only from single-function probes.
    still_unknown: set[str] = set()
    for case in retried:
        names = function_names(case["formula"])
        if case["excel"] == {"type": "error", "value": "#NAME?"} and len(names) == 1:
            still_unknown |= names
    for case in retried:
        if case["verdict"] in ("MATCH", "MISMATCH"):
            names = unregistered_dependency(case["formula"], still_unknown)
            if names:
                case["verdict"] = "ORACLE_FAILURE"
                case["error"] = f"uses {names}, which Excel returned as #NAME? in an XLSX file too"


# ── formula entry through an XLSX file ───────────────────────────────────────
#
# Excel 16.108's AppleScript `formula` setter leaves some newer functions as
# #NAME?. A probe that hit that is retried by writing it into a minimal XLSX
# file (stored with the `_xlfn.` prefixes Excel itself writes), which Excel
# recalculates on open. The probe is a single-cell array formula, so array
# arguments are evaluated the way a dynamic-array Excel does for a scalar
# result. The same helper columns as FORMULA_SCRIPT are read back.

XLFN_FUNCTIONS = frozenset({
    "MAXIFS", "MINIFS", "XMATCH", "XLOOKUP", "TEXTJOIN", "CONCAT", "IFS", "SWITCH", "SEQUENCE",
    "FILTER", "SORT", "SORTBY", "UNIQUE", "RANDARRAY", "LET", "LAMBDA", "VSTACK", "HSTACK",
    "TAKE", "DROP", "CHOOSEROWS", "CHOOSECOLS", "TOCOL", "TOROW", "WRAPROWS", "WRAPCOLS",
    "TEXTBEFORE", "TEXTAFTER", "TEXTSPLIT", "EXPAND", "ARRAYTOTEXT", "VALUETOTEXT",
})
HELPER_FORMULAS = (
    ("AA", "TYPE(Z{r})"),
    ("AB", "IFERROR(ERROR.TYPE(Z{r}),0)"),
    ("AC", "IF(ISNUMBER(Z{r}),Z{r},0)"),
    ("AD", 'IF(ISTEXT(Z{r}),Z{r},"")'),
    ("AE", "IF(ISLOGICAL(Z{r}),IF(Z{r},1,0),-1)"),
)


def file_formula_text(formula: str) -> str:
    """A formula as stored in sheet XML: no leading '=', newer names prefixed."""
    body = formula[1:] if formula.startswith("=") else formula
    out, i = [], 0
    for m in re.finditer(r'"(?:[^"]|"")*"|([A-Za-z_][A-Za-z0-9_.]*)(?=\s*\()', body):
        out.append(body[i:m.start()])
        name = m.group(1)
        if name and name.upper() in XLFN_FUNCTIONS:
            out.append("_xlfn." + name)
        else:
            out.append(m.group(0))
        i = m.end()
    out.append(body[i:])
    return "".join(out)


def _xml_escape(text: str) -> str:
    return text.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;").replace('"', "&quot;")


def _setup_cell_xml(address: str, value: Any) -> str:
    if isinstance(value, bool):
        return f'<c r="{address}" t="b"><v>{int(value)}</v></c>'
    if isinstance(value, (int, float)):
        return f'<c r="{address}"><v>{value!r}</v></c>'
    text = str(value)
    if text.startswith("="):
        return f'<c r="{address}"><f>{_xml_escape(file_formula_text(text))}</f></c>'
    return f'<c r="{address}" t="inlineStr"><is><t>{_xml_escape(text)}</t></is></c>'


def build_probe_workbook(group: dict[str, Any], rows: list[tuple[int, str]], path: Path) -> None:
    """Write `group`'s setup cells and each (row, formula) probe into a new XLSX."""
    import zipfile  # noqa: PLC0415

    cells: dict[int, list[tuple[int, str]]] = {}
    for address, value in group.get("setup", {}).items():
        row, col = a1_to_rc(address)
        cells.setdefault(row, []).append((col, _setup_cell_xml(address, value)))
    for row, formula in rows:
        cells.setdefault(row, []).append(
            (26, f'<c r="Z{row}"><f t="array" ref="Z{row}">{_xml_escape(file_formula_text(formula))}</f></c>'))
        for offset, (column, helper) in enumerate(HELPER_FORMULAS):
            cells[row].append((27 + offset, f'<c r="{column}{row}"><f>{_xml_escape(helper.format(r=row))}</f></c>'))
    sheet_rows = "".join(
        f'<row r="{row}">' + "".join(xml for _, xml in sorted(cells[row])) + "</row>" for row in sorted(cells))
    ns = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"'
    rel_ns = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
    parts = {
        "[Content_Types].xml": (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/>'
            '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
            '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
            '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
            "</Types>"),
        "_rels/.rels": (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
            "</Relationships>"),
        "xl/workbook.xml": (
            f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook {ns} {rel_ns}>'
            '<sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>'
            '<calcPr calcId="191029" fullCalcOnLoad="1"/></workbook>'),
        "xl/_rels/workbook.xml.rels": (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>'
            '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
            "</Relationships>"),
        # the minimum Excel expects: one font, the two required fills, one border, General
        "xl/styles.xml": (
            f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet {ns}>'
            '<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>'
            '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>'
            '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'
            '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
            '<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>'
            '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>'
            "</styleSheet>"),
        "xl/worksheets/sheet1.xml": (
            f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet {ns}>'
            f"<sheetData>{sheet_rows}</sheetData></worksheet>"),
    }
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zf:
        for name, xml in parts.items():
            zf.writestr(name, xml)


# argv: <workbook name> <first row> <last row> <posix path, for logs>
# The workbook is already open (OPEN_SCRIPT).
FILE_FORMULA_READ_SCRIPT = ENC_HANDLER + f"""
-- file-entry readback
on run argv
  set wbName to item 1 of argv
  set firstRow to (item 2 of argv) as integer
  set lastRow to (item 3 of argv) as integer
  tell application "{EXCEL_APP}"
    set wb to workbook wbName
    try
      calculate
      set rowsOut to value of range ("AA" & firstRow & ":AE" & lastRow) of worksheet 1 of wb
    on error errMsg number errNum
      try
        close wb saving no
      end try
      error errMsg number errNum
    end try
    close wb saving no
  end tell
  set out to ""
  repeat with rowItem in rowsOut
    set lineOut to ""
    repeat with v in rowItem
      set lineOut to lineOut & my enc(contents of v) & "{FIELD_SEP}"
    end repeat
    set out to out & lineOut & "{ROW_SEP}"
  end repeat
  return out
end run
"""


def evaluate_excel_file(
    osa: Osascript, group: dict[str, Any], rows: list[tuple[int, str]], workdir: Path, open_wait_s: int = 45
) -> tuple[CallResult, dict[int, dict[str, Any]]]:
    """Evaluate (row, formula) probes through an XLSX file; return values by row."""
    path = workdir / f"formula-{group.get('id', 'group')}.xlsx"
    build_probe_workbook(group, rows, path)
    opened = osa.run(OPEN_SCRIPT, [str(path), path.name, str(open_wait_s)], timeout_s=open_wait_s + osa.timeout_s / 2)
    state = opened.stdout.strip().partition(FIELD_SEP)[0] if opened.status == "DONE" else ""
    if state != "OPENED":
        if opened.status == "DONE":
            opened.status = "ERROR"
            opened.stderr = f"probe workbook did not open cleanly: {opened.stdout.strip()!r}"
        if osa.recover is not None and opened.status != "TIMEOUT":
            osa.recover()
        return opened, {}
    first, last = min(r for r, _ in rows), max(r for r, _ in rows)
    result = osa.run(FILE_FORMULA_READ_SCRIPT, [path.name, str(first), str(last), str(path)])
    if result.status != "DONE":
        return result, {}
    lines = [line for line in result.stdout.rstrip("\n").split(ROW_SEP) if line != ""]
    by_row: dict[int, dict[str, Any]] = {}
    try:
        wanted = {row for row, _ in rows}
        for offset, line in enumerate(lines):
            if first + offset not in wanted:  # rows between probes are empty
                continue
            fields = [parse_excel_field(f) for f in line.split(FIELD_SEP) if f != ""]
            by_row[first + offset] = decode_helper_row(fields)
    except ValueError as exc:
        result.status = "ERROR"
        result.stderr = f"undecodable Excel value: {exc}"
        return result, {}
    return result, by_row


# ── reopen oracle ────────────────────────────────────────────────────────────

# argv: <posix path> <workbook name> <seconds to wait>
# Opens without waiting for Excel (a repair prompt would block a normal open),
# then polls System Events for a dialog and Excel for the workbook.
OPEN_SCRIPT = f"""
on run argv
  set p to item 1 of argv
  set wbName to item 2 of argv
  set waitSeconds to (item 3 of argv) as integer
  tell application "{EXCEL_APP}"
    activate
    -- a workbook left open by an earlier failed case would block this open
    try
      if exists workbook wbName then close workbook wbName saving no
    end try
  end tell
  -- `open -a` goes through Launch Services, which grants Excel's sandbox access
  -- to the file; an Apple Event open shows a "grant file access" panel instead
  do shell script "/usr/bin/open -a " & quoted form of "{EXCEL_APP}" & " " & quoted form of p
  set seenDialog to 0
  repeat with i from 1 to (waitSeconds * 2)
    delay 0.5
    try
      tell application "System Events" to tell process "{EXCEL_APP}"
        set dialogs to (every window whose subrole is "AXDialog" or subrole is "AXSystemDialog")
        repeat with w in windows
          if (count of sheets of w) > 0 then set end of dialogs to (sheet 1 of w)
        end repeat
        if (count of dialogs) > 0 then
          set seenDialog to seenDialog + 1
          set d to item 1 of dialogs
          set txt to ""
          try
            set dName to name of d
            if dName is not missing value then set txt to dName as text
          end try
          try
            repeat with el in (entire contents of d)
              try
                if (role of el) is "AXStaticText" then set txt to txt & " " & ((value of el) as text)
              end try
            end repeat
          end try
          -- the dialog's text can lag its window; give it up to 5 s before deciding
          if (count of words of txt) > 1 or seenDialog > 10 then
            -- dismiss it: a modal dialog also blocks quitting Excel
            try
              set frontmost to true
              key code 53
            end try
            return "DIALOG{FIELD_SEP}" & txt
          end if
        end if
      end tell
    end try
    try
      tell application "{EXCEL_APP}"
        if exists workbook wbName then
          set title to ""
          try
            set title to (name of active window) as text
          end try
          return "OPENED{FIELD_SEP}" & title
        end if
      end tell
    end try
  end repeat
  return "WAITING{FIELD_SEP}"
end run
"""

# argv: <workbook name> (<sheet> <address>)*
READBACK_SCRIPT = f"""
on enc(v)
  set c to class of v
  if c is real or c is integer then return "n:" & (v as text)
  if c is boolean then return "b:" & (v as text)
  if c is date then return "d:" & (year of v) & "-" & ((month of v) as integer) & "-" & (day of v) & "-" & (time of v)
  if c is text or c is string then
    if v is "" then return "e:"
    return "s:" & v
  end if
  if v is missing value then return "e:"
  return "?:" & (v as text)
end enc

on run argv
  set wbName to item 1 of argv
  tell application "{EXCEL_APP}"
    set wb to workbook wbName
    try
      set sheetNames to ""
      -- `repeat with s in worksheets of wb` fails with -50 on Excel 16.108
      repeat with k from 1 to (count of worksheets of wb)
        set sheetNames to sheetNames & (name of worksheet k of wb) & "{FIELD_SEP}"
      end repeat
      set nameCount to 0
      try
        set nameCount to count of names of wb
      end try
      set cellsOut to ""
      repeat with i from 2 to (count of argv) by 2
        set v to value of range (item (i + 1) of argv) of worksheet (item i of argv) of wb
        set cellsOut to cellsOut & my enc(v) & "{FIELD_SEP}"
      end repeat
    on error errMsg number errNum
      try
        close wb saving no
      end try
      error errMsg number errNum
    end try
    close wb saving no
  end tell
  return sheetNames & "{ROW_SEP}" & nameCount & "{ROW_SEP}" & cellsOut
end run
"""


# argv: <workbook name>
CLOSE_SCRIPT = f"""
on run argv
  tell application "{EXCEL_APP}"
    try
      if exists workbook (item 1 of argv) then close workbook (item 1 of argv) saving no
    end try
  end tell
  return "CLOSED"
end run
"""

UI_SCRIPTING_SCRIPT = """
on run argv
  tell application "System Events" to return (UI elements enabled) as text
end run
"""


def load_reopen_manifest(path: Path) -> dict[str, Any]:
    doc = json.loads(path.read_text(encoding="utf-8"))
    errors = validate_reopen_manifest(doc, REPO)
    if errors:
        raise SystemExit("\n".join(f"{path}: {e}" for e in errors))
    return doc


def validate_reopen_manifest(doc: Any, root: Path) -> list[str]:
    if not isinstance(doc, dict) or doc.get("schema_version") != SCHEMA_VERSION:
        return ["schema_version must be 1"]
    cases = doc.get("cases")
    if not isinstance(cases, list) or not cases:
        return ["cases must be a non-empty list"]
    errors: list[str] = []
    seen: set[str] = set()
    for ci, case in enumerate(cases):
        cid = case.get("id")
        if not isinstance(cid, str) or not cid or cid in seen:
            errors.append(f"cases[{ci}].id must be a unique non-empty string")
        seen.add(cid)
        fixture = case.get("fixture")
        if not isinstance(fixture, str) or not (root / fixture).is_file():
            errors.append(f"case {cid}: fixture does not exist: {fixture}")
        if not isinstance(case.get("features"), list):
            errors.append(f"case {cid}: features must be a list of matrix feature ids")
        edits = case.get("edits")
        if not isinstance(edits, list):
            errors.append(f"case {cid}: edits must be a list")
            continue
        for edit in edits:
            if edit.get("op") == "vm_call":
                if edit.get("method") not in VM_CALL_METHODS:
                    errors.append(f"case {cid}: vm_call method must be one of {sorted(VM_CALL_METHODS)}")
            elif edit.get("op") == "add_chart":
                if not {"drawing_part", "chart_type", "categories", "values"} <= set(edit):
                    errors.append(f"case {cid}: add_chart needs drawing_part, chart_type, categories, values")
                series = edit.get("series", [])
                if not isinstance(series, list) or not all(
                        isinstance(x, dict) and {"categories", "values"} <= set(x) for x in series):
                    errors.append(f"case {cid}: add_chart series must be a list of {{categories, values, title?}}")
            elif not {"sheet", "cell"} <= set(edit) or ("value" in edit) == ("formula" in edit):
                errors.append(f"case {cid}: each cell edit needs sheet, cell and exactly one of value/formula")
    return errors


# Vm methods a reopen case may call through `{"op": "vm_call", ...}`: the
# authoring APIs whose output Excel has to accept.
VM_CALL_METHODS = frozenset({
    "set_freeze_panes", "set_row_height", "set_column_width",
    "set_hyperlink", "remove_hyperlink", "set_comment", "remove_comment",
})


def apply_edits(src: Path, dst: Path, case: dict[str, Any]) -> list[dict[str, Any]]:
    """Edit ``src`` with elixcee, save to ``dst``; return the cells to read back."""
    import elixcee  # noqa: PLC0415

    vm = elixcee.load_workbook(str(src))
    expected = []
    sheets = set(vm.sheet_names())
    cell_edits = [e for e in case["edits"] if e.get("op", "cell") == "cell"]
    for edit in cell_edits:
        if edit["sheet"] not in sheets:  # set_sheet would silently create it
            raise ValueError(f"sheet {edit['sheet']!r} not in workbook (has {sorted(sheets)})")
    for edit in case["edits"]:
        if edit.get("op") == "vm_call":
            if edit["method"] not in VM_CALL_METHODS:
                raise ValueError(f"vm_call method {edit['method']!r} is not one of {sorted(VM_CALL_METHODS)}")
            getattr(vm, edit["method"])(*edit.get("args", []), **edit.get("kwargs", {}))
            continue
        if edit.get("op") == "add_chart":
            chart_part = vm.add_chart(
                edit["drawing_part"],
                edit["chart_type"],
                edit["categories"],
                edit["values"],
                edit.get("title"),
                *edit.get("anchor", [2, 2, 12, 10]),
            )
            for series in edit.get("series", []):
                vm.add_chart_series(chart_part, series["categories"], series["values"], series.get("title"))
            continue
        vm.set_sheet(edit["sheet"])
        row, col = a1_to_rc(edit["cell"])
        if "formula" in edit:
            vm.set_cell_formula(row, col, edit["formula"])
        else:
            vm.set_cell(row, col, edit["value"])
    vm.recalculate()
    for edit in cell_edits:
        vm.set_sheet(edit["sheet"])
        row, col = a1_to_rc(edit["cell"])
        expected.append({
            "sheet": edit["sheet"],
            "cell": edit["cell"],
            "elixcee": normalize_elixcee(vm.get_cell(row, col)),
        })
    vm.save_workbook(str(dst))
    return expected


def expected_edited_parts(case: dict[str, Any]) -> set[str]:
    """Parts a case's own OOXML edits are expected to rewrite, beyond the writer-owned set."""
    parts: set[str] = set()
    for edit in case.get("edits", []):
        if edit.get("op") == "add_chart":
            drawing = edit["drawing_part"]
            folder, _, name = drawing.rpartition("/")
            parts |= {drawing, f"{folder}/_rels/{name}.rels"}
        if edit.get("op") == "vm_call":
            parts |= set(edit.get("edited_parts", []))
    return parts


def mechanical(src: Path, dst: Path, case: dict[str, Any] | None = None) -> dict[str, Any]:
    sys.path.insert(0, str(REPO / "compat" / "oracle-excel-com"))
    import mechanical_check as mc  # noqa: PLC0415

    extra = expected_edited_parts(case or {})

    def structural(original: str, output: str) -> dict[str, Any]:
        if not extra:
            return mc.check_roundtrip(original, output)
        entries = mc._read_zip_entries(original)  # noqa: SLF001 - same module family
        return mc.check_roundtrip(original, output, edited_parts=mc.default_edited_parts(entries) | extra)

    checks = {
        "structural": ("structural_verdict", "STRUCTURALLY_CLEAN", structural),
        "formulas": ("formula_verdict", "CLEAN", mc.check_formula_preservation),
        "source_references": ("source_reference_verdict", "CLEAN", mc.check_source_references),
        "inline_elements": ("inline_element_verdict", "CLEAN", mc.check_inline_worksheet_elements),
        "workbook_elements": ("workbook_element_verdict", "CLEAN", mc.check_workbook_elements),
        "defined_names": ("defined_names_verdict", "CLEAN", mc.check_defined_names),
    }
    verdicts = {}
    notes: list[str] = []
    for name, (key, clean, fn) in checks.items():
        try:
            report = fn(str(src), str(dst))
            verdicts[name] = report.get(key, "MISSING")
        except Exception as exc:  # noqa: BLE001
            verdicts[name] = f"CHECK_ERROR: {exc}"
            continue
        if name == "source_references" and verdicts[name] != clean:
            # mechanical_check.py refuses any changed worksheet .rels, because the
            # writer never used to touch one. A case that declares the .rels as
            # edited (hyperlink/comment creation) gets a superset check instead.
            violations = report.get("violations", [])
            declared = [v for v in violations if any(f"'{part}'" in v and part.endswith(".rels") for part in extra)]
            if violations and len(declared) == len(violations):
                rels_errors = [e for part in sorted(p for p in extra if p.endswith(".rels"))
                               for e in rels_superset_errors(src, dst, part)]
                if not rels_errors:
                    verdicts[name] = clean
                    notes.append("declared worksheet .rels edits keep every original relationship")
                else:
                    notes.extend(rels_errors)
    ok = all(verdicts[n] == checks[n][1] for n in checks)
    result: dict[str, Any] = {"ok": ok, "verdicts": verdicts}
    if notes:
        result["notes"] = notes
    return result


def rels_superset_errors(src: Path, dst: Path, part: str) -> list[str]:
    """A rewritten .rels must keep every original relationship unchanged, and every
    new internal relationship must point at a part that exists."""
    import posixpath  # noqa: PLC0415
    import xml.etree.ElementTree as ET  # noqa: PLC0415
    import zipfile  # noqa: PLC0415

    def rels(zf: zipfile.ZipFile) -> dict[str, tuple[str, str, str]]:
        if part not in zf.namelist():
            return {}
        root = ET.fromstring(zf.read(part))
        return {r.get("Id"): (r.get("Type", ""), r.get("Target", ""), r.get("TargetMode", "Internal")) for r in root}

    with zipfile.ZipFile(src) as a, zipfile.ZipFile(dst) as b:
        before, after, names = rels(a), rels(b), set(b.namelist())
    errors = [f"{part}: relationship {rid} changed or was dropped" for rid, rel in before.items() if after.get(rid) != rel]
    base = posixpath.dirname(posixpath.dirname(part))  # xl/worksheets/_rels/x.rels -> xl/worksheets
    for rid, (_, target, mode) in after.items():
        if rid in before or mode == "External":
            continue
        resolved = target.lstrip("/") if target.startswith("/") else posixpath.normpath(posixpath.join(base, target))
        if resolved not in names:
            errors.append(f"{part}: new relationship {rid} points at missing part {resolved}")
    return errors


def excel_cell(field: str) -> dict[str, Any]:
    value = parse_excel_field(field)
    if value is None:
        return {"type": "blank", "value": None}
    if isinstance(value, bool):
        return {"type": "boolean", "value": value}
    if isinstance(value, float):
        return {"type": "number", "value": value}
    return {"type": "string", "value": value}


REPAIR_PROMPT_WORDS = ("修復", "問題が見つかりました", "回復", "repair", "found a problem", "recover")


def is_repair_prompt(text: str) -> bool:
    """True when a dialog's text reads as Excel's repair prompt. An empty or other
    dialog (a sandbox file-access panel, a sign-in sheet) says nothing about the file."""
    lowered = text.lower()
    return any(word in lowered for word in REPAIR_PROMPT_WORDS)


def default_workdir() -> Path:
    """Reopen copies live under the checkout: Excel's sandbox asks for file access
    (a modal panel) when it opens a file from a temporary directory."""
    return Path(__file__).resolve().parent / ".work"


def run_reopen_case(osa: Osascript, case: dict[str, Any], workdir: Path, open_wait_s: int) -> dict[str, Any]:
    src = REPO / case["fixture"]
    suffix = Path(case.get("output_suffix") or src.suffix).suffix or src.suffix
    dst = workdir / f"{case['id']}{suffix}"
    record: dict[str, Any] = {"id": case["id"], "fixture": case["fixture"], "features": case["features"]}
    try:
        expected = apply_edits(src, dst, case)
    except Exception as exc:  # noqa: BLE001
        record.update(status="DONE", verdict="ELIXCEE_ERROR", error=f"{type(exc).__name__}: {exc}")
        return record
    record["mechanical_check"] = mechanical(src, dst, case)

    opened = osa.run(OPEN_SCRIPT, [str(dst), dst.name, str(open_wait_s)], timeout_s=open_wait_s + osa.timeout_s / 2)
    record["status"] = opened.status
    if opened.status != "DONE":
        record.update(verdict="ORACLE_FAILURE", error=opened.stderr)
        return record
    state, _, detail = opened.stdout.strip().partition(FIELD_SEP)
    if state == "DIALOG":
        text = detail.strip()
        if is_repair_prompt(text):
            record.update(verdict="EXCEL_REPAIR_REQUIRED", dialog_text=text)
        else:
            # e.g. the sandbox "grant file access" panel: Excel never judged the file
            record.update(verdict="ORACLE_FAILURE", dialog_text=text, error="unexpected dialog, not a repair prompt")
        if osa.recover is not None:
            osa.recover()  # the prompt is modal; a fresh Excel is the only safe state
        return record
    if state != "OPENED":
        record.update(status="TIMEOUT", verdict="ORACLE_FAILURE", error=f"workbook did not open within {open_wait_s}s")
        if osa.recover is not None:
            osa.recover()
        return record
    record["window_title"] = detail.strip()
    repaired_title = any(word in detail for word in ("[修復済み]", "[Repaired]", "修復"))

    args = [dst.name]
    for item in expected:
        args += [item["sheet"], item["cell"]]
    back = osa.run(READBACK_SCRIPT, args)
    if back.status != "DONE":
        record.update(status=back.status, verdict="ORACLE_FAILURE", error=back.stderr)
        if back.status != "TIMEOUT":  # a timeout already restarted Excel
            osa.run(CLOSE_SCRIPT, [dst.name], timeout_s=30)
        return record
    sheets_part, names_part, cells_part = (back.stdout.strip().split(ROW_SEP) + ["", "", ""])[:3]
    record["excel_sheet_names"] = [s for s in sheets_part.split(FIELD_SEP) if s]
    record["excel_defined_name_count"] = int(names_part or 0)
    fields = [f for f in cells_part.split(FIELD_SEP) if f != ""]
    mismatches = []
    for item, field in zip(expected, fields):
        item["excel"] = excel_cell(field)
        if not values_match(item["excel"], item["elixcee"]):
            mismatches.append(f"{item['sheet']}!{item['cell']}")
    record["cells"] = expected
    if repaired_title:
        record["verdict"] = "EXCEL_REPAIR_REQUIRED"
    elif len(fields) != len(expected) or mismatches:
        record["verdict"] = "READBACK_MISMATCH"
        record["error"] = f"mismatched cells: {', '.join(mismatches) or 'missing readback'}"
    elif not record["mechanical_check"]["ok"]:
        record["verdict"] = "MECHANICAL_CHECK_FAILED"
    else:
        record["verdict"] = "CLEAN_REOPEN"
    return record


def run_reopen(osa: Osascript, manifest_path: Path, open_wait_s: int, only: set[str] | None) -> dict[str, Any]:
    manifest = load_reopen_manifest(manifest_path)
    results = []
    base = default_workdir()
    base.mkdir(exist_ok=True)
    with tempfile.TemporaryDirectory(prefix="reopen-", dir=base) as tmp:
        for case in manifest["cases"]:
            if only and case["id"] not in only:
                continue
            results.append(run_reopen_case(osa, case, Path(tmp), open_wait_s))
    return {"kind": "reopen", "manifest": _rel(manifest_path), "cases": results}


# ── result validation (shared with scripts/check-excel-oracle-results.py) ─────

ENV_FIELDS = ("oracle", "excel_version", "excel_build", "macos_version", "locale", "elixcee_commit", "run_at")


def validate_result_document(doc: Any) -> list[str]:
    """Shape check for a result file; evidence files must come from real Excel."""
    if not isinstance(doc, dict) or doc.get("schema_version") != SCHEMA_VERSION:
        return ["schema_version must be 1"]
    errors: list[str] = []
    env = doc.get("environment")
    if not isinstance(env, dict):
        return ["environment must be an object"]
    for field in ENV_FIELDS:
        if not isinstance(env.get(field), str):
            errors.append(f"environment.{field} must be a string")
    if env.get("oracle") != "microsoft_excel":
        errors.append("environment.oracle must be microsoft_excel")
    if not env.get("excel_version"):
        errors.append("environment.excel_version must record the running Excel version")
    if len(str(env.get("elixcee_commit", ""))) != 40:
        errors.append("environment.elixcee_commit must be a full commit hash")
    kind = doc.get("kind")
    if kind not in ("formula", "reopen", "vba"):
        return errors + ["kind must be formula, reopen or vba"]
    import vba_oracle  # noqa: PLC0415 - imports this module
    verdicts = {"formula": FORMULA_VERDICTS, "reopen": REOPEN_VERDICTS, "vba": vba_oracle.VBA_VERDICTS}[kind]
    if kind == "reopen" and env.get("ui_scripting") is not True:
        errors.append("environment.ui_scripting must be true for reopen results (repair prompts are invisible otherwise)")
    cases = doc.get("cases")
    if not isinstance(cases, list) or not cases:
        return errors + ["cases must be a non-empty list"]
    counts: dict[str, int] = {}
    for index, case in enumerate(cases):
        if not isinstance(case.get("id"), str):
            errors.append(f"cases[{index}].id must be a string")
        if case.get("status") not in STATUSES:
            errors.append(f"cases[{index}].status must be one of {', '.join(STATUSES)}")
        verdict = case.get("verdict")
        if verdict not in verdicts:
            errors.append(f"cases[{index}].verdict must be one of {', '.join(verdicts)}")
        counts[str(verdict)] = counts.get(str(verdict), 0) + 1
        if kind == "reopen" and not isinstance(case.get("features"), list):
            errors.append(f"cases[{index}].features must be a list")
        if kind == "vba" and case.get("excel_vs_expected") not in vba_oracle.EXPECTED_VERDICTS:
            errors.append(f"cases[{index}].excel_vs_expected must be one of {', '.join(vba_oracle.EXPECTED_VERDICTS)}")
    if doc.get("summary") != dict(sorted(counts.items())):
        errors.append("summary does not match the case verdicts")
    if kind == "vba" and doc.get("expected_summary") != vba_oracle.summarize_expected(cases):
        errors.append("expected_summary does not match the cases")
    return errors


# ── CLI ──────────────────────────────────────────────────────────────────────


def _rel(path: Path) -> str:
    try:
        return str(path.resolve().relative_to(REPO))
    except ValueError:
        return str(path)


def summarize(document: dict[str, Any]) -> dict[str, int]:
    counts: dict[str, int] = {}
    for case in document["cases"]:
        counts[case["verdict"]] = counts.get(case["verdict"], 0) + 1
    return dict(sorted(counts.items()))


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("--osascript", default="osascript", help="osascript executable (tests pass a fake)")
    parser.add_argument("--timeout", type=float, default=60.0, help="seconds per Excel call")
    parser.add_argument("--no-recover", action="store_true", help="do not kill/relaunch Excel after a timeout")
    sub = parser.add_subparsers(dest="command", required=True)
    sub.add_parser("env")
    formula = sub.add_parser("formula")
    formula.add_argument("--probes", type=Path, default=HERE / "probes" / "formula-baseline.json")
    formula.add_argument("--out", type=Path, required=True)
    formula.add_argument("--no-file-entry", action="store_true",
                         help="do not retry #NAME? probes through an XLSX file that Excel recalculates on open")
    reopen = sub.add_parser("reopen")
    reopen.add_argument("--manifest", type=Path, default=HERE / "reopen-cases.json")
    reopen.add_argument("--out", type=Path, required=True)
    reopen.add_argument("--open-wait", type=int, default=45, help="seconds to wait for a workbook to open")
    reopen.add_argument("--only", action="append", help="run only this case id (repeatable)")
    vba = sub.add_parser("vba")
    vba.add_argument("--host", type=Path, default=HERE / "vba" / "oracle-host.xlsm",
                     help="host workbook holding vba/OracleBootstrap.bas (README: VBA oracle)")
    vba.add_argument("--cases", type=Path, default=REPO / "compat" / "vba-semantics" / "cases.json")
    vba.add_argument("--expected", type=Path, default=REPO / "compat" / "vba-semantics" / "expected-results.json")
    vba.add_argument("--out", type=Path, required=True)
    vba.add_argument("--open-wait", type=int, default=45, help="seconds to wait for the host workbook to open")
    vba.add_argument("--formula-locale", choices=("en-US", "ja-JP"))
    vba.add_argument("--only", action="append", help="run only this case id (repeatable)")
    args = parser.parse_args(argv)

    if args.osascript == "osascript" and shutil.which("osascript") is None:
        print("osascript not found: run this on macOS with Microsoft Excel installed", file=sys.stderr)
        return 2
    osa = Osascript(args.timeout, args.osascript, None if args.no_recover else recover_excel)
    env = environment(osa)
    if args.command == "env":
        print(json.dumps(env, indent=2, ensure_ascii=False))
        return 0 if env["excel_version"] else 1
    if args.command == "reopen" and not env["ui_scripting"]:
        print(
            "reopen needs Accessibility access for the terminal (System Settings > Privacy & Security >"
            " Accessibility); without it a repair prompt cannot be detected. Check with `env`.",
            file=sys.stderr,
        )
        return 2
    if args.command == "vba" and not args.host.is_file():
        print(f"host workbook not found: {args.host}. Build it once as described in README.md (VBA oracle).",
              file=sys.stderr)
        return 2
    if args.command == "formula":
        body = run_formula(osa, args.probes, args.timeout, file_entry=not args.no_file_entry)
    elif args.command == "vba":
        import vba_oracle  # noqa: PLC0415
        body = vba_oracle.run_vba(osa, args.host, args.cases, args.expected, args.open_wait, args.timeout,
                                  set(args.only) if args.only else None, args.formula_locale)
    else:
        body = run_reopen(osa, args.manifest, args.open_wait, set(args.only) if args.only else None)
    document = {"schema_version": SCHEMA_VERSION, "environment": env, **body}
    document["summary"] = summarize(document)
    if args.command == "vba":
        import vba_oracle  # noqa: PLC0415
        document["expected_summary"] = vba_oracle.summarize_expected(document["cases"])
    args.out.parent.mkdir(parents=True, exist_ok=True)
    args.out.write_text(json.dumps(document, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")
    print(json.dumps({"out": str(args.out), "summary": document["summary"], "timeouts": osa.timeouts}))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
