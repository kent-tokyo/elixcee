"""VBA oracle: run VBA scenarios in Excel for Mac and in elixcee, and compare them.

This is P1-D of the 1.0.15+ plan, driven by ``runner.py vba``. AppleScript has
no way to add VBA code to a workbook, so a host workbook carries
``vba/OracleBootstrap.bas``. ``Bootstrap`` adds each case's source as a new
module, runs it through a harness that traps runtime errors, and packs the
outcome into ``_oracle!A1``. ``runner.py`` reads that cell back. See README.md,
"VBA oracle", for building the host workbook once.

Each case is compared twice:

* ``verdict`` compares Excel with elixcee: MATCH, MISMATCH, ORACLE_FAILURE
  (Excel gave no usable answer) or UNSUPPORTED (the case cannot run unattended,
  for example a MsgBox, or its value is not fixed).
* ``excel_vs_expected`` compares Excel with the documented answer in
  ``compat/vba-semantics/expected-results.json``. That reference suite has no
  live Excel behind it, so a DISAGREES here means the reference is wrong.
"""

from __future__ import annotations

import json
import re
import shutil
from pathlib import Path
from typing import Any

import runner
from runner import EXCEL_APP, FIELD_SEP, ROW_SEP, CallResult, Osascript

VBA_VERDICTS = ("MATCH", "MISMATCH", "ORACLE_FAILURE", "UNSUPPORTED")
EXPECTED_VERDICTS = ("AGREES", "DISAGREES", "NOT_COMPARED")
HOST_NAME = "oracle-host.xlsm"
SEMANTICS = runner.REPO / "compat" / "vba-semantics"

# VBA's own runtime error numbers for the messages elixcee reports. Excel's
# Err.Description is localized (ja_JP here), so outcomes compare by number.
ERROR_NUMBERS = {
    "Invalid procedure call or argument": 5,
    "Overflow": 6,
    "Subscript out of range": 9,
    "Division by zero": 11,
    "Type mismatch": 13,
    "Object variable or With block variable not set": 91,
    "Invalid use of Null": 94,
    "Object required": 424,
}

# Statements that need a person (a modal dialog) or that tear the harness down.
UNATTENDED_BLOCKERS = (
    (re.compile(r"\bMsgBox\b", re.IGNORECASE), "shows a MsgBox, which blocks unattended Excel"),
    (re.compile(r"\bInputBox\b", re.IGNORECASE), "shows an InputBox, which blocks unattended Excel"),
    (re.compile(r"^\s*Stop\s*$", re.IGNORECASE | re.MULTILINE), "Stop breaks into the VBE debugger"),
    (re.compile(r"^\s*End\s*$", re.IGNORECASE | re.MULTILINE), "End resets the project, harness included"),
    (re.compile(r"^\s*Option\s+Explicit\b", re.IGNORECASE | re.MULTILINE),
     "an Option Explicit violation is a compile error, which opens a modal dialog"),
)


def error_number(message: str) -> int | None:
    for text, number in ERROR_NUMBERS.items():
        if message.startswith(text):
            return number
    return None


# ── Excel side ───────────────────────────────────────────────────────────────

# argv: <workbook name> <vba source>
VBA_RUN_SCRIPT = f"""
on run argv
  set wbName to item 1 of argv
  set src to item 2 of argv
  tell application "{EXCEL_APP}"
    activate object workbook wbName
    run VB macro "Bootstrap" arg1 src
    set packed to value of range "A1" of worksheet "_oracle" of workbook wbName
  end tell
  return "R:" & packed
end run
"""

# argv: <workbook name>
VBA_PING_SCRIPT = f"""
on run argv
  set wbName to item 1 of argv
  tell application "{EXCEL_APP}"
    activate object workbook wbName
    run VB macro "PingOracle"
    set v to value of range "A1" of worksheet "_oracle" of workbook wbName
  end tell
  return "R:" & v
end run
"""

# argv: <workbook path> <workbook name> <wait seconds>
# Like runner.OPEN_SCRIPT, but a macro prompt is answered with "enable": the
# host workbook is ours and exists to run macros.
VBA_OPEN_SCRIPT = f"""
on run argv
  set p to item 1 of argv
  set wbName to item 2 of argv
  set waitSeconds to (item 3 of argv) as integer
  tell application "{EXCEL_APP}"
    activate
    try
      if exists workbook wbName then close workbook wbName saving no
    end try
  end tell
  do shell script "/usr/bin/open -a " & quoted form of "{EXCEL_APP}" & " " & quoted form of p
  set answered to ""
  repeat with i from 1 to (waitSeconds * 2)
    delay 0.5
    try
      tell application "System Events" to tell process "{EXCEL_APP}"
        set dialogs to (every window whose subrole is "AXDialog" or subrole is "AXSystemDialog")
        repeat with w in windows
          if (count of sheets of w) > 0 then set end of dialogs to (sheet 1 of w)
        end repeat
        if (count of dialogs) > 0 then
          set d to item 1 of dialogs
          set clicked to false
          repeat with b in (buttons of d)
            set bName to ""
            try
              set bName to (name of b) as text
            end try
            if bName contains "有効" or bName contains "Enable" then
              click b
              set clicked to true
              set answered to bName
              exit repeat
            end if
          end repeat
          if not clicked then
            set txt to ""
            try
              repeat with el in (entire contents of d)
                try
                  if (role of el) is "AXStaticText" then set txt to txt & " " & ((value of el) as text)
                end try
              end repeat
            end try
            if (count of words of txt) > 1 then
              try
                set frontmost to true
                key code 53
              end try
              return "DIALOG{FIELD_SEP}" & txt
            end if
          end if
        end if
      end tell
    end try
    try
      tell application "{EXCEL_APP}"
        if exists workbook wbName then return "OPENED{FIELD_SEP}" & answered
      end tell
    end try
  end repeat
  return "WAITING{FIELD_SEP}"
end run
"""


def decode_packed(text: str) -> dict[str, Any]:
    """Decode Bootstrap's packed ``_oracle!A1``: phase, harness status, error, cells."""
    records = text.split(ROW_SEP)
    head = (records[0].split(FIELD_SEP) + ["", "", "", ""])[:4]
    phase, status, number, description = head
    cells: dict[str, dict[str, Any]] = {}
    for record in records[1:]:
        address, type_name, value = (record.split(FIELD_SEP) + ["", "", ""])[:3]
        cells[address] = excel_vba_value(type_name, value)
    try:
        err = int(float(number)) if number.strip() else None
    except ValueError:
        err = None
    return {"phase": phase, "status": status, "error_number": err, "error_description": description, "cells": cells}


def excel_vba_value(type_name: str, text: str) -> dict[str, Any]:
    if type_name == "Boolean":
        return {"type": "boolean", "value": text == "TRUE"}
    if type_name in ("Double", "Single", "Currency", "Integer", "Long", "Decimal", "Byte", "Date"):
        return {"type": "number", "value": float(text)}
    if type_name == "Error":
        return {"type": "error", "value": text}
    if type_name == "String":
        return {"type": "string", "value": text}
    return {"type": "unknown", "value": f"{type_name}:{text}"}


def excel_outcome(osa: Osascript, host: str, source: str, timeout_s: float) -> tuple[CallResult, dict[str, Any] | None]:
    call = osa.run(VBA_RUN_SCRIPT, [host, source], timeout_s=timeout_s)
    if call.status != "DONE" or not call.stdout.startswith("R:"):
        return call, None
    packed = decode_packed(call.stdout[2:].rstrip("\n"))
    if packed["phase"] != "RAN":
        return call, packed
    return call, packed


# ── elixcee side ─────────────────────────────────────────────────────────────


def a1(row: int, col: int) -> str:
    letters = ""
    while col:
        col, rem = divmod(col - 1, 26)
        letters = chr(65 + rem) + letters
    return f"{letters}{row}"


def elixcee_outcome(
    source: str, entrypoint: str, locale: str | None = None, excel_compat: bool = False
) -> dict[str, Any]:
    import elixcee  # noqa: PLC0415

    vm = elixcee.Vm()
    if locale is not None:
        vm.set_formula_locale(locale)
    if excel_compat:
        vm.set_excel_compat(True)
    try:
        vm.run(source, entrypoint, 10_000)
    except Exception as exc:  # noqa: BLE001 - every elixcee failure is an outcome
        message = str(exc)
        return {"kind": "error", "error_number": error_number(message), "message": message,
                "cells": cells_of(vm)}
    return {"kind": "cells", "cells": cells_of(vm)}


def cells_of(vm: Any) -> dict[str, dict[str, Any]]:
    # The first sheet, as the Excel runner reads it, whatever the macro activated.
    cells = vm.get_sheet(vm.sheet_titles()[0])
    return {a1(row, col): runner.normalize_elixcee(value) for (row, col), value in sorted(cells.items())}


# ── comparison ───────────────────────────────────────────────────────────────


def excel_view(packed: dict[str, Any]) -> dict[str, Any]:
    if packed["status"] == "ERROR":
        return {"kind": "error", "error_number": packed["error_number"], "message": packed["error_description"],
                "cells": packed["cells"]}
    return {"kind": "cells", "cells": packed["cells"]}


def outcomes_match(excel: dict[str, Any], ours: dict[str, Any]) -> tuple[bool, str | None]:
    if excel["kind"] != ours["kind"]:
        return False, f"Excel {excel['kind']}, elixcee {ours['kind']}"
    if excel["kind"] == "error" and excel["error_number"] != ours["error_number"]:
        return False, f"Excel error {excel['error_number']}, elixcee error {ours['error_number']} ({ours.get('message')})"
    # cells written before an error count too
    if set(excel["cells"]) != set(ours["cells"]):
        return False, f"Excel wrote {sorted(excel['cells'])}, elixcee wrote {sorted(ours['cells'])}"
    bad = [addr for addr in excel["cells"] if not runner.values_match(excel["cells"][addr], ours["cells"][addr])]
    if bad:
        return False, "different values at " + ", ".join(bad)
    return True, None


def expected_value(value: Any) -> dict[str, Any]:
    if isinstance(value, bool):
        return {"type": "boolean", "value": value}
    if isinstance(value, (int, float)):
        return {"type": "number", "value": float(value)}
    return {"type": "string", "value": str(value)}


def compare_expected(excel: dict[str, Any], expected: dict[str, Any] | None) -> tuple[str, str | None]:
    if not expected:
        return "NOT_COMPARED", "no documented expectation"
    kind = expected.get("kind")
    if kind == "value":
        cell = excel["cells"].get(expected["address"])
        if excel["kind"] == "cells" and cell is not None and runner.values_match(cell, expected_value(expected["value"])):
            return "AGREES", None
        return "DISAGREES", f"expected {expected['address']} = {expected['value']!r}"
    if kind == "error":
        number = error_number(expected.get("errorMessage", ""))
        if number is None:
            return "NOT_COMPARED", f"no VBA error number for {expected.get('errorMessage')!r}"
        if excel["kind"] == "error" and excel["error_number"] == number:
            return "AGREES", None
        return "DISAGREES", f"expected runtime error {number} ({expected['errorMessage']})"
    if kind == "no_cells":
        if excel["kind"] == "cells" and not excel["cells"]:
            return "AGREES", None
        return "DISAGREES", "expected no cells to be written"
    return "NOT_COMPARED", f"expectation kind {kind!r} is not fixed"


FIXED_ARRAY = re.compile(r"^\s*Dim\s+(\w+)\s*\(\s*[^)\s][^)]*\)", re.IGNORECASE | re.MULTILINE)


def unattended_blocker(source: str) -> str | None:
    for pattern, reason in UNATTENDED_BLOCKERS:
        if pattern.search(source):
            return reason
    for name in FIXED_ARRAY.findall(source):
        # VBA rejects this at compile time ("Array already dimensioned"); Excel
        # shows that as a modal dialog. Observed as a 60 s timeout on 2026-11-28.
        if re.search(rf"^\s*ReDim\s+(Preserve\s+)?{re.escape(name)}\s*\(", source, re.IGNORECASE | re.MULTILINE):
            return f"ReDim of the fixed-size array {name} is a compile error in VBA, which opens a modal dialog"
    return None


def run_case(osa: Osascript, host: str, case: dict[str, Any], expected: dict[str, Any] | None,
             timeout_s: float, locale: str | None = None) -> dict[str, Any]:
    record: dict[str, Any] = {"id": case["id"], "category": case.get("category", ""), "status": "DONE"}
    ours = elixcee_outcome(case["vbaSource"], case["entrypoint"], locale)
    record["elixcee"] = ours
    blocker = unattended_blocker(case["vbaSource"])
    if case["entrypoint"] != "Scenario":
        blocker = blocker or f"entrypoint {case['entrypoint']!r} is not Scenario"
    if expected and expected.get("kind") in ("nondeterministic", "computed"):
        blocker = blocker or "the value is not fixed (clock-dependent)"
    if blocker:
        record.update(verdict="UNSUPPORTED", excel_vs_expected="NOT_COMPARED", error=blocker)
        return record
    call, packed = excel_outcome(osa, host, case["vbaSource"], timeout_s)
    record["status"] = call.status
    if packed is None:
        record.update(verdict="ORACLE_FAILURE", excel_vs_expected="NOT_COMPARED",
                      error=call.stderr or call.stdout.strip() or "no answer from Excel")
        return record
    if packed["phase"] != "RAN":
        record.update(verdict="ORACLE_FAILURE", excel_vs_expected="NOT_COMPARED",
                      error=f"{packed['phase'] or 'no result'}: {packed['error_number']} {packed['error_description']}".strip())
        return record
    if packed["status"] not in ("OK", "ERROR"):
        record.update(verdict="ORACLE_FAILURE", excel_vs_expected="NOT_COMPARED",
                      error="the harness did not finish (End, or a reset of the VBA project)")
        return record
    excel = excel_view(packed)
    record["excel"] = excel
    same, why = outcomes_match(excel, ours)
    record["verdict"] = "MATCH" if same else "MISMATCH"
    record["error"] = why
    record["excel_vs_expected"], record["expected_note"] = compare_expected(excel, expected)
    return record


def load_cases(path: Path) -> list[dict[str, Any]]:
    cases = json.loads(path.read_text(encoding="utf-8"))
    if isinstance(cases, dict):
        cases = cases["cases"]
    return cases


def run_vba(osa: Osascript, host_path: Path, cases_path: Path, expected_path: Path | None,
            open_wait_s: int, timeout_s: float, only: set[str] | None,
            locale: str | None = None) -> dict[str, Any]:
    cases = load_cases(cases_path)
    expected = json.loads(expected_path.read_text(encoding="utf-8")) if expected_path and expected_path.is_file() else {}
    base = runner.default_workdir()
    base.mkdir(exist_ok=True)
    host = base / HOST_NAME

    def open_host() -> str | None:
        # A fresh copy each time: never let a run modify the committed host
        # workbook, and never reuse a copy that a hung case left half-edited.
        shutil.copyfile(host_path, host)
        opened = osa.run(VBA_OPEN_SCRIPT, [str(host), host.name, str(open_wait_s)], timeout_s=open_wait_s + 30)
        state, _, detail = opened.stdout.strip().partition(FIELD_SEP)
        if opened.status != "DONE" or state != "OPENED":
            return f"host workbook did not open: {opened.status} {state} {detail or opened.stderr}".strip()
        ping = osa.run(VBA_PING_SCRIPT, [host.name], timeout_s=30)
        if ping.stdout.strip() != "R:PONG":
            return ("host workbook does not run its macros (enable macros and VBA project access; "
                    f"see README): {ping.status} {ping.stdout.strip() or ping.stderr}")
        return None

    problem = open_host()
    results = []
    for case in cases:
        if only and case["id"] not in only:
            continue
        if problem:
            results.append({"id": case["id"], "category": case.get("category", ""), "status": "ERROR",
                            "verdict": "ORACLE_FAILURE", "excel_vs_expected": "NOT_COMPARED", "error": problem})
            continue
        before = osa.timeouts
        record = run_case(osa, host.name, case, expected.get(case["id"]), timeout_s, locale)
        if osa.timeouts != before:  # Excel was killed and relaunched: reopen the host
            problem = open_host()
        elif record.get("verdict") == "ORACLE_FAILURE" and record.get("status") == "ERROR":
            # An AppleScript error (such as -50 right after a recovery) says
            # nothing about the case: reopen the host and try the case once more.
            osa.run(runner.CLOSE_SCRIPT, [host.name], timeout_s=30)
            problem = open_host()
            if not problem:
                first_error = record.get("error", "")
                record = run_case(osa, host.name, case, expected.get(case["id"]), timeout_s, locale)
                record["retried_after"] = first_error
                if osa.timeouts != before:
                    problem = open_host()
        results.append(record)
    osa.run(runner.CLOSE_SCRIPT, [host.name], timeout_s=30)
    return {"kind": "vba", "cases_file": runner._rel(cases_path),  # noqa: SLF001
            "expected_file": runner._rel(expected_path) if expected_path else None,  # noqa: SLF001
            "host_workbook": runner._rel(host_path), "cases": results}  # noqa: SLF001


def summarize_expected(cases: list[dict[str, Any]]) -> dict[str, int]:
    counts: dict[str, int] = {}
    for case in cases:
        key = case.get("excel_vs_expected", "NOT_COMPARED")
        counts[key] = counts.get(key, 0) + 1
    return dict(sorted(counts.items()))
