#!/usr/bin/env python3
"""A stand-in for ``osascript`` used only by ``test_runner.py``.

It reads the AppleScript from stdin, recognizes which of ``runner.py``'s
scripts it is, and answers from the JSON file named by ``FAKE_EXCEL_ANSWERS``.
It never evaluates a formula: answers are canned, so the self-test checks the
runner's plumbing (deadlines, recovery, decoding, verdicts), not Excel.
"""

import json
import os
import sys
import time

FS, RS = "\x1f", "\x1e"


def main() -> int:
    script = sys.stdin.read()
    args = sys.argv[2:]  # argv[1] is "-"
    answers = json.load(open(os.environ["FAKE_EXCEL_ANSWERS"], encoding="utf-8"))
    log = os.environ.get("FAKE_EXCEL_LOG")
    if log:
        with open(log, "a", encoding="utf-8") as fh:
            fh.write(json.dumps(args) + "\n")

    if "build as text" in script:
        sys.stdout.write(f"16.999{FS}fake-build")
        return 0
    if "UI elements enabled" in script:
        sys.stdout.write("true" if answers.get("ui_scripting", True) else "false")
        return 0
    if "CLOSED" in script and "AXDialog" not in script:
        sys.stdout.write("CLOSED")
        return 0
    if 'run VB macro "PingOracle"' in script:
        sys.stdout.write("R:" + answers.get("vba_ping", "PONG"))
        return 0
    if 'run VB macro "Bootstrap"' in script:
        answer = answers.get("vba", {}).get(args[1])
        if answer == "HANG":
            time.sleep(60)
        if isinstance(answer, dict) and "flaky" in answer:
            # fails once with -50, then answers: a glitch the runner must retry
            marker = os.environ["FAKE_EXCEL_ANSWERS"] + ".flaky"
            if not os.path.exists(marker):
                open(marker, "w").close()
                sys.stderr.write("execution error: fake Excel glitch (-50)")
                return 1
            answer = answer["flaky"]
        if answer is None:
            sys.stderr.write("execution error: no canned VBA answer (-50)")
            return 1
        # [status, error number, description, [[address, TypeName, text], ...]] or a raw phase string
        if isinstance(answer, str):
            sys.stdout.write("R:" + answer)
            return 0
        status, number, description, cells = answer
        packed = FS.join(["RAN", status, str(number), description])
        for cell in cells:
            packed += RS + FS.join(cell)
        sys.stdout.write("R:" + packed + "\n")
        return 0
    if "-- file-entry readback" in script:
        import re  # noqa: PLC0415
        import zipfile  # noqa: PLC0415

        first, last, path = int(args[1]), int(args[2]), args[3]
        sheet = zipfile.ZipFile(path).read("xl/worksheets/sheet1.xml").decode("utf-8")
        by_row = {int(r): f for r, f in re.findall(r'<c r="Z(\d+)"><f t="array" ref="Z\d+">([^<]*)</f>', sheet)}
        rows = []
        for row in range(first, last + 1):
            stored = by_row.get(row)
            answer = answers.get("file_formulas", {}).get(stored) if stored else ["e:", "e:", "e:", "e:", "e:"]
            if answer == "FAIL":
                sys.stderr.write("execution error: fake Excel failure (-50)")
                return 1
            rows.append(FS.join(answer or ["n:16", "n:5", "n:0", "e:", "n:-1"]) + FS)
        sys.stdout.write(RS.join(rows) + RS)
        return 0
    if "ERROR.TYPE" in script:
        setup_count = int(args[1])
        formulas = args[2 + setup_count * 2 :]
        rows = []
        for formula in formulas:
            answer = answers["formulas"].get(formula)
            if answer == "HANG":
                time.sleep(60)
            if answer == "FAIL":
                sys.stderr.write("execution error: fake Excel failure (-50)")
                return 1
            # helper cells: TYPE, ERROR.TYPE, number, text, logical
            rows.append(FS.join(answer or ["n:2", "n:0", "n:0", "s:unexpected", "n:-1"]) + FS)
        sys.stdout.write(RS.join(rows) + RS)
        return 0
    if "AXDialog" in script:
        name = args[1]
        behavior = answers["open"].get(name, "OPENED")
        if behavior == "HANG":
            time.sleep(60)
        if behavior == "DIALOG":
            sys.stdout.write(f"DIALOG{FS}We found a problem with some content in '{name}'.")
        elif behavior == "SANDBOX":
            sys.stdout.write(f"DIALOG{FS}開く")
        elif behavior == "REPAIRED_TITLE":
            sys.stdout.write(f"OPENED{FS}{name} [Repaired]")
        elif behavior == "NEVER":
            sys.stdout.write(f"WAITING{FS}")
        else:
            sys.stdout.write(f"OPENED{FS}{name}")
        return 0
    if "close wb saving no" in script and "nameCount" in script:
        name = args[0]
        cells = answers["readback"].get(name, [])
        sys.stdout.write(f"sheet1{FS}{RS}0{RS}" + "".join(c + FS for c in cells))
        return 0
    sys.stderr.write("fake osascript: unrecognized script")
    return 1


if __name__ == "__main__":
    raise SystemExit(main())
