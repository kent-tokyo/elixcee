#!/usr/bin/env python3
"""Self-test for runner.py against a fake Excel (fake_osascript.py).

Runs anywhere. The end-to-end parts need the ``elixcee`` Python module; without
it they are skipped unless ``--require-elixcee`` is given (CI gives it).
"""

from __future__ import annotations

import datetime as dt
import json
import os
import sys
import tempfile
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))

import runner  # noqa: E402

FAKE = str(HERE / "fake_osascript.py")


def check(condition: bool, message: str) -> None:
    if not condition:
        raise AssertionError(message)


def test_pure_helpers() -> None:
    check(runner.date_serial(dt.date(1900, 1, 1)) == 1, "1900-01-01 is serial 1")
    check(runner.date_serial(dt.date(1900, 2, 28)) == 59, "1900-02-28 is serial 59")
    check(runner.date_serial(dt.date(1900, 3, 1)) == 61, "1900-03-01 is serial 61 (phantom leap day)")
    check(runner.date_serial(dt.datetime(2024, 3, 1, 12)) == 45352.5, "datetime keeps the time fraction")
    check(runner.a1_to_rc("AB12") == (12, 28), "A1 parsing")
    check(runner.excel_input_text(True) == "TRUE", "booleans become TRUE")
    check(runner.excel_input_text("12") == "'12", "numeric text is kept as text")
    check(runner.excel_input_text("true") == "'true", "logical-looking text is kept as text")
    check(runner.excel_input_text('=""') == '=""', "formulas pass through")
    check(runner.parse_excel_field("n:2,5") == 2.5, "comma decimal separator")
    check(runner.parse_excel_field("e:") is None, "empty field")
    check(runner.parse_excel_field("d:1900-1-1-0") == 1, "AppleScript date 1900-01-01 is serial 1")
    check(runner.parse_excel_field("d:2024-3-1-43200") == 45352.5, "AppleScript date with time")
    check(runner.decode_helper_row([16.0, 7.0, 0.0, None, -1.0]) == {"type": "error", "value": "#N/A"}, "helper error")
    check(runner.decode_helper_row([4.0, 0.0, 0.0, None, 0.0]) == {"type": "boolean", "value": False}, "helper logical")
    check(runner.decode_helper_row([2.0, 0.0, 0.0, None, -1.0]) == {"type": "string", "value": ""}, "helper empty text")
    err = runner.normalize_excel(-2146826281.0, 16, 2)
    check(err == {"type": "error", "value": "#DIV/0!"}, f"error decoding: {err}")
    check(runner.normalize_excel(None, 1, 0)["type"] == "blank", "blank number cell")
    check(runner.normalize_excel(True, 4, 0) == {"type": "boolean", "value": True}, "boolean decoding")
    check(runner.normalize_excel(None, 64, 0)["type"] == "array", "array result")
    num = {"type": "number", "value": 0.1 + 0.2}
    check(runner.values_match({"type": "number", "value": 0.3}, num), "relative tolerance")
    check(not runner.values_match({"type": "number", "value": 1.0}, {"type": "string", "value": "1"}), "type mismatch")
    check(runner.values_match({"type": "number", "value": 0.0}, {"type": "blank", "value": None}), "blank reads as 0")


def applescript_string_errors(script: str) -> list[str]:
    """Lines whose AppleScript string literals do not close (an unescaped quote)."""
    errors = []
    for number, line in enumerate(script.split("\n"), 1):  # not splitlines(), which also splits at ROW_SEP
        in_string, i = False, 0
        while i < len(line):
            ch = line[i]
            if in_string and ch == "\\":
                i += 2
                continue
            if ch == '"':
                in_string = not in_string
            elif not in_string and line.startswith("--", i):
                break
            i += 1
        if in_string:
            errors.append(f"{number}: {line.strip()}")
    return errors


def test_applescript_literals() -> None:
    # Python f-string escaping once produced `,"")` here, which osascript rejects (-2741)
    for name in ("ENV_SCRIPT", "FORMULA_SCRIPT", "OPEN_SCRIPT", "READBACK_SCRIPT", "CLOSE_SCRIPT", "UI_SCRIPTING_SCRIPT", "FILE_FORMULA_READ_SCRIPT"):
        errors = applescript_string_errors(getattr(runner, name))
        check(errors == [], f"{name} has an unclosed string literal: {errors}")
    import vba_oracle  # noqa: PLC0415
    for name in ("VBA_RUN_SCRIPT", "VBA_PING_SCRIPT", "VBA_OPEN_SCRIPT"):
        errors = applescript_string_errors(getattr(vba_oracle, name))
        check(errors == [], f"{name} has an unclosed string literal: {errors}")
    packed = vba_oracle.decode_packed("RAN\x1fERROR\x1f11\x1fdiv\x1eA1\x1fDouble\x1f.5\x1eB2\x1fBoolean\x1fTRUE")
    check(packed["error_number"] == 11 and packed["cells"] == {
        "A1": {"type": "number", "value": 0.5}, "B2": {"type": "boolean", "value": True}}, f"packed decode: {packed}")
    check(vba_oracle.error_number("Division by zero") == 11 and vba_oracle.error_number("nope") is None, "error numbers")
    check(vba_oracle.unattended_blocker("Sub Scenario()\n  End\nEnd Sub") is not None, "End is a blocker")
    check(vba_oracle.unattended_blocker("Sub Scenario()\n  Exit Sub\nEnd Sub") is None, "End Sub is not")
    check(vba_oracle.unattended_blocker("Sub Scenario()\n  Dim a(3)\n  ReDim Preserve a(5)\nEnd Sub") is not None,
          "ReDim of a fixed array is a compile error")
    check(vba_oracle.unattended_blocker("Sub Scenario()\n  Dim a()\n  ReDim a(5)\nEnd Sub") is None,
          "ReDim of a dynamic array is fine")
    check(applescript_string_errors('set x to "a" & ",""")"') != [], "the checker catches the old bug")
    check(runner.is_repair_prompt("We found a problem with some content in 'a.xlsx'."), "English repair prompt")
    check(runner.is_repair_prompt("ブック内容の一部に問題が見つかりました。可能な限り内容を回復しますか?"), "Japanese repair prompt")
    check(not runner.is_repair_prompt("開く"), "sandbox file-access panel is not a repair prompt")
    check(not runner.is_repair_prompt(""), "an empty dialog is not a repair prompt")
    check(runner.function_names('=IF(A1="X(",_xlfn.XMATCH(1,A1:A3),0)') == {"IF", "XMATCH"}, "function names skip strings")
    check(runner.normalize_elixcee("1900-02-29") == {"type": "number", "value": 60.0}, "fictitious leap day")


def test_shipped_inputs_validate() -> None:
    import vba_oracle  # noqa: PLC0415

    for path in (HERE / "probes" / "vba-extra.json", vba_oracle.SEMANTICS / "cases.json"):
        cases = vba_oracle.load_cases(path)
        ids = [c["id"] for c in cases]
        check(len(ids) == len(set(ids)), f"{path.name}: case ids are unique")
        check(all(c["vbaSource"].strip() and c["entrypoint"] for c in cases), f"{path.name}: every case has source")
    check((HERE / "vba" / "OracleBootstrap.bas").read_text(encoding="utf-8").count("Public Sub Bootstrap(") == 1,
          "the host module defines Bootstrap")
    probes = json.loads((HERE / "probes" / "formula-baseline.json").read_text(encoding="utf-8"))
    check(runner.validate_probe_file(probes) == [], f"probe file: {runner.validate_probe_file(probes)}")
    count = sum(len(g["probes"]) for g in probes["groups"])
    check(count >= 14, f"the baseline must keep at least the 14 published probes, has {count}")
    manifest = json.loads((HERE / "reopen-cases.json").read_text(encoding="utf-8"))
    errors = runner.validate_reopen_manifest(manifest, runner.REPO)
    check(errors == [], f"reopen manifest: {errors}")
    bad = {"schema_version": 1, "groups": [{"setup": {"Z1": 1}, "probes": [{"id": "a", "formula": "1"}]}]}
    errors = runner.validate_probe_file(bad)
    check(any("reserved" in e for e in errors) and any("must start" in e for e in errors), f"bad probe file: {errors}")


def num(value: float) -> list[str]:
    return ["n:1", "n:0", f"n:{value}", "e:", "n:-1"]


def text(value: str) -> list[str]:
    return ["n:2", "n:0", "n:0", f"s:{value}", "n:-1"]


def error(code: int) -> list[str]:
    return ["n:16", f"n:{code}", "n:0", "e:", "n:-1"]


def fake_env(tmp: Path, answers: dict) -> None:
    path = tmp / "answers.json"
    path.write_text(json.dumps(answers), encoding="utf-8")
    os.environ["FAKE_EXCEL_ANSWERS"] = str(path)


class Recoveries:
    def __init__(self) -> None:
        self.count = 0

    def __call__(self) -> None:
        self.count += 1


def test_timeout_recovers_and_continues(tmp: Path) -> None:
    fake_env(tmp, {"formulas": {"=HANG()": "HANG", "=1+1": num(2)}, "open": {}, "readback": {}})
    recoveries = Recoveries()
    osa = runner.Osascript(timeout_s=2, executable=FAKE, recover=recoveries)
    hung = runner.evaluate_excel(osa, {"probes": [{"id": "h", "formula": "=HANG()"}]}, 2)[0]
    check(hung.status == "TIMEOUT", f"hung call must time out, got {hung.status}")
    check(recoveries.count == 1 and osa.timeouts == 1, "a timeout must trigger exactly one recovery")
    call, values = runner.evaluate_excel(osa, {"probes": [{"id": "ok", "formula": "=1+1"}]}, 2)
    check(call.status == "DONE" and values == [{"type": "number", "value": 2.0}], f"next call must run: {call}, {values}")


def test_formula_end_to_end(tmp: Path) -> None:
    fake_env(tmp, {
        "formulas": {
            "=1+1": num(2),
            '="a"': text("b"),
            "=1/0": error(2),
            "=DATE(1900,3,1)": num(61),
            "=DATE(1900,2,29)": num(60),
            "=COUNT(SEQUENCE(3))": num(0),
            "=SEQUENCE(2)": ["n:64", "n:0", "n:0", "e:", "n:-1"],
            "=ISBLANK(C1)": ["n:4", "n:0", "n:0", "e:", "n:1"],
            "=MAXIFS(A1:A1,A1:A1,\">0\")": error(5),
            '=TEXTJOIN(",",TRUE,"a")': error(5),
            '=COUNTA(TEXTJOIN(",",TRUE,"a"))': num(1),
            "=FAIL()": "FAIL",
            "=2+2": num(4),
        },
        # the XLSX-file entry: formulas as stored in sheet XML (escaped, `_xlfn.` names)
        "file_formulas": {
            "_xlfn.MAXIFS(A1:A1,A1:A1,&quot;&gt;0&quot;)": num(1),
            "COUNT(_xlfn.SEQUENCE(3))": num(3),
            "_xlfn.TEXTJOIN(&quot;,&quot;,TRUE,&quot;a&quot;)": error(5),
            "COUNTA(_xlfn.TEXTJOIN(&quot;,&quot;,TRUE,&quot;a&quot;))": num(1),
        },
        "open": {}, "readback": {},
    })
    probes = {"schema_version": 1, "groups": [
        {"id": "g1", "setup": {"A1": 1}, "probes": [
            {"id": "add", "formula": "=1+1"},
            {"id": "text", "formula": '="a"'},
            {"id": "div0", "formula": "=1/0"},
            {"id": "date", "formula": "=DATE(1900,3,1)"},
            {"id": "leap_day", "formula": "=DATE(1900,2,29)"},
            {"id": "hidden_name", "formula": "=COUNT(SEQUENCE(3))"},
            {"id": "spill", "formula": "=SEQUENCE(2)"},
            {"id": "logical", "formula": "=ISBLANK(C1)"},
            {"id": "name_entry", "formula": '=MAXIFS(A1:A1,A1:A1,">0")'},
            {"id": "name_everywhere", "formula": '=TEXTJOIN(",",TRUE,"a")'},
            {"id": "hidden_everywhere", "formula": '=COUNTA(TEXTJOIN(",",TRUE,"a"))'},
        ]},
        {"id": "g2", "probes": [{"id": "broken", "formula": "=FAIL()"}, {"id": "survivor", "formula": "=2+2"}]},
    ]}
    probe_path = tmp / "probes.json"
    probe_path.write_text(json.dumps(probes), encoding="utf-8")
    osa = runner.Osascript(timeout_s=10, executable=FAKE, recover=None)
    body = runner.run_formula(osa, probe_path, 10, file_entry=False)
    verdicts = {c["id"]: c["verdict"] for c in body["cases"]}
    expected = {
        "add": "MATCH", "text": "MISMATCH", "div0": "MATCH", "date": "MATCH", "spill": "UNSUPPORTED",
        "logical": "MATCH", "name_entry": "ORACLE_FAILURE", "name_everywhere": "ORACLE_FAILURE",
        "hidden_everywhere": "ORACLE_FAILURE",
        # Excel's fictitious 1900-02-29 is serial 60 on both sides
        "leap_day": "MATCH",
        # Excel counts SEQUENCE's #NAME? as 0; that is not its answer to the formula
        "hidden_name": "ORACLE_FAILURE",
        # one failing probe no longer takes its group down: the retry runs each alone
        "broken": "ORACLE_FAILURE", "survivor": "MATCH",
    }
    check(verdicts == expected, f"formula verdicts: {verdicts}")
    survivor = next(c for c in body["cases"] if c["id"] == "survivor")
    check("group call failed first" in (survivor["error"] or "") or survivor["error"] is None, "retry is recorded")
    doc = with_real_env({"schema_version": 1, "kind": "formula", **body})
    check(runner.validate_result_document(doc) == [], f"result shape: {runner.validate_result_document(doc)}")

    # with the XLSX-file entry, #NAME? probes get a second chance
    body = runner.run_formula(osa, probe_path, 10)
    by_id = {c["id"]: c for c in body["cases"]}
    verdicts = {k: c["verdict"] for k, c in by_id.items()}
    check(verdicts == {**expected, "name_entry": "MATCH", "hidden_name": "MATCH"}, f"file-entry verdicts: {verdicts}")
    check(by_id["name_entry"]["entry"] == "xlsx_file" and by_id["add"]["entry"] == "applescript", "entry is recorded")
    check("XLSX file too" in (by_id["name_everywhere"]["error"] or ""), "a #NAME? in the file stays an oracle failure")
    # COUNTA counts the file's #NAME? as 1: still not Excel's answer
    check(by_id["hidden_everywhere"]["entry"] == "xlsx_file"
          and "TEXTJOIN" in (by_id["hidden_everywhere"]["error"] or ""), "hidden #NAME? in the file is caught")
    check(not any(runner.default_workdir().glob("formula-*")), "probe workbooks are removed")
    doc = with_real_env({"schema_version": 1, "kind": "formula", **body})
    check(runner.validate_result_document(doc) == [], f"result shape: {runner.validate_result_document(doc)}")


def test_file_entry_workbook(tmp: Path) -> None:
    import zipfile  # noqa: PLC0415

    check(runner.file_formula_text('=SUM(SEQUENCE(2,3))') == "SUM(_xlfn.SEQUENCE(2,3))", "xlfn prefix")
    check(runner.file_formula_text('=IF(A1="XMATCH(",xmatch(1,A1:A3),0)') == 'IF(A1="XMATCH(",_xlfn.xmatch(1,A1:A3),0)',
          "names inside strings are left alone")
    path = tmp / "probe.xlsx"
    runner.build_probe_workbook({"setup": {"A1": 1, "B2": "x", "C3": True, "D4": "=A1+1"}}, [(2, '=TEXTJOIN(",",TRUE,"a")')], path)
    with zipfile.ZipFile(path) as zf:
        sheet = zf.read("xl/worksheets/sheet1.xml").decode()
        workbook = zf.read("xl/workbook.xml").decode()
    check('fullCalcOnLoad="1"' in workbook, "Excel recalculates on open")
    check('<f t="array" ref="Z2">_xlfn.TEXTJOIN(&quot;,&quot;,TRUE,&quot;a&quot;)</f>' in sheet, f"probe cell: {sheet}")
    check('<c r="AB2"><f>IFERROR(ERROR.TYPE(Z2),0)</f></c>' in sheet, "helper cells")
    check('<c r="B2" t="inlineStr"><is><t>x</t></is></c>' in sheet and '<c r="C3" t="b"><v>1</v></c>' in sheet, "setup cells")
    # cells in a row must be in column order: B2 (col 2) before Z2 (col 26)
    check(sheet.index('r="B2"') < sheet.index('r="Z2"') < sheet.index('r="AA2"'), "column order")


def test_rels_superset(tmp: Path) -> None:
    import zipfile  # noqa: PLC0415

    part = "xl/worksheets/_rels/sheet1.xml.rels"
    head = '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    old = '<Relationship Id="rId1" Type="t/comments" Target="../comments1.xml"/>'

    def package(name: str, rels: str, extra: tuple[str, ...] = ()) -> Path:
        path = tmp / name
        with zipfile.ZipFile(path, "w") as zf:
            zf.writestr(part, head + rels + "</Relationships>")
            for other in ("xl/comments1.xml", *extra):
                zf.writestr(other, "<x/>")
        return path

    src = package("a.xlsx", old)
    added = package("b.xlsx", old + '<Relationship Id="rId2" Type="t/hyperlink" Target="https://x" TargetMode="External"/>')
    check(runner.rels_superset_errors(src, added, part) == [], "an added external link is fine")
    dropped = package("c.xlsx", '<Relationship Id="rId2" Type="t/hyperlink" Target="https://x" TargetMode="External"/>')
    check(runner.rels_superset_errors(src, dropped, part) != [], "a dropped relationship is caught")
    dangling = package("d.xlsx", old + '<Relationship Id="rId3" Type="t/vml" Target="../drawings/vmlDrawing9.vml"/>')
    check(runner.rels_superset_errors(src, dangling, part) != [], "a new relationship to a missing part is caught")
    present = package("e.xlsx", old + '<Relationship Id="rId3" Type="t/vml" Target="../drawings/vmlDrawing9.vml"/>',
                      ("xl/drawings/vmlDrawing9.vml",))
    check(runner.rels_superset_errors(src, present, part) == [], "a new relationship to an existing part is fine")
    bad = {"schema_version": 1, "cases": [{"id": "x", "fixture": "README.md", "features": [],
                                           "edits": [{"op": "vm_call", "method": "save_workbook"}]}]}
    check(any("vm_call" in e for e in runner.validate_reopen_manifest(bad, runner.HERE)), "vm_call is allow-listed")
    bad["cases"][0]["edits"] = [{"op": "add_chart", "drawing_part": "d", "chart_type": "line", "categories": "c",
                                 "values": "v", "series": [{"values": "v"}]}]
    check(any("series" in e for e in runner.validate_reopen_manifest(bad, runner.HERE)), "add_chart series are checked")


def test_vba_end_to_end(tmp: Path) -> None:
    import vba_oracle  # noqa: PLC0415

    src = {
        "ok": 'Sub Scenario()\n  Range("A1").Value = Int(-3.5)\n  Range("B1").Value = "x"\nEnd Sub\n',
        "err": 'Sub Scenario()\n  Range("A1").Value = 1 / 0\nEnd Sub\n',
        "wrong": 'Sub Scenario()\n  Range("A1").Value = CInt(2.5)\nEnd Sub\n',
        "msgbox": 'Sub Scenario()\n  MsgBox "hi"\nEnd Sub\n',
        "hang": 'Sub Scenario()\n  Range("A1").Value = 2\nEnd Sub\n',
        "after": 'Sub Scenario()\n  Range("A1").Value = True\nEnd Sub\n',
        "inject": 'Sub Scenario()\n  Range("A1").Value = 3\nEnd Sub\n',
        "flaky": 'Sub Scenario()\n  Range("A1").Value = 4\nEnd Sub\n',
    }
    fake_env(tmp, {"open": {}, "readback": {}, "vba": {
        src["ok"]: ["OK", "", "", [["A1", "Double", "-4"], ["B1", "String", "x"]]],
        src["err"]: ["ERROR", 11, "0 で除算しました。", []],
        src["wrong"]: ["OK", "", "", [["A1", "Double", "3"]]],  # a canned wrong answer
        src["hang"]: "HANG",
        src["after"]: ["OK", "", "", [["A1", "Boolean", "TRUE"]]],
        src["inject"]: "INJECT_FAILED\x1f\x1f1004\x1fアクセスが拒否されました",
        src["flaky"]: {"flaky": ["OK", "", "", [["A1", "Double", "4"]]]},
    }})
    cases = [{"id": k, "category": "t", "vbaSource": v, "entrypoint": "Scenario"} for k, v in src.items()]
    cases_path = tmp / "vba-cases.json"
    cases_path.write_text(json.dumps(cases), encoding="utf-8")
    expected_path = tmp / "vba-expected.json"
    expected_path.write_text(json.dumps({
        "ok": {"kind": "value", "address": "A1", "value": -4},
        "err": {"kind": "error", "errorMessage": "Division by zero"},
        "wrong": {"kind": "value", "address": "A1", "value": 2},
    }), encoding="utf-8")
    host = tmp / "host.xlsm"
    host.write_bytes(b"not a real workbook: the fake Excel never reads it")
    recoveries = Recoveries()
    osa = runner.Osascript(timeout_s=3, executable=FAKE, recover=recoveries)
    body = vba_oracle.run_vba(osa, host, cases_path, expected_path, 5, 3, None)
    by_id = {c["id"]: c for c in body["cases"]}
    verdicts = {k: c["verdict"] for k, c in by_id.items()}
    check(verdicts == {"ok": "MATCH", "err": "MATCH", "wrong": "MISMATCH", "msgbox": "UNSUPPORTED",
                       "hang": "ORACLE_FAILURE", "after": "MATCH", "inject": "ORACLE_FAILURE",
                       "flaky": "MATCH"}, f"vba verdicts: {verdicts}")
    check("-50" in by_id["flaky"].get("retried_after", ""), "an AppleScript error is retried once on a fresh host")
    check(by_id["ok"]["excel_vs_expected"] == "AGREES" and by_id["err"]["excel_vs_expected"] == "AGREES",
          "Excel is checked against the documented answer")
    check(by_id["wrong"]["excel_vs_expected"] == "DISAGREES", "a disagreement with the documented answer is kept")
    check(recoveries.count == 1 and by_id["after"]["verdict"] == "MATCH", "a hung case recovers and the run continues")
    check("1004" in by_id["inject"]["error"], "an injection failure is reported")
    doc = with_real_env({"schema_version": 1, "kind": "vba", **body})
    doc["expected_summary"] = vba_oracle.summarize_expected(doc["cases"])
    check(runner.validate_result_document(doc) == [], f"vba result shape: {runner.validate_result_document(doc)}")

    # a host workbook whose macros do not run fails every case clearly
    fake_env(tmp, {"open": {}, "readback": {}, "vba_ping": "", "vba": {}})
    body = vba_oracle.run_vba(osa, host, cases_path, expected_path, 5, 3, {"ok"})
    check(body["cases"][0]["verdict"] == "ORACLE_FAILURE" and "README" in body["cases"][0]["error"],
          "a host without working macros is reported")


def with_real_env(doc: dict) -> dict:
    doc["environment"] = {
        "oracle": "microsoft_excel", "excel_version": "16.999", "excel_build": "fake", "macos_version": "26.0",
        "locale": "ja_JP", "elixcee_commit": "0" * 40, "run_at": "2026-11-28T00:00:00+00:00", "ui_scripting": True,
    }
    doc["summary"] = runner.summarize(doc)
    return doc


def test_reopen_end_to_end(tmp: Path) -> None:
    fixture = "compat/oracle-excel-com/fixtures/pristine/fixture1_values_styles_merge_hidden.xlsm"
    edit = [{"sheet": "sheet1", "cell": "D2", "value": 123}]
    cases = [
        {"id": "clean", "fixture": fixture, "features": [], "edits": edit},
        {"id": "repair", "fixture": fixture, "features": ["charts"], "edits": edit},
        {"id": "sandbox", "fixture": fixture, "features": [], "edits": edit},
        {"id": "repaired_title", "fixture": fixture, "features": [], "edits": edit},
        {"id": "hang", "fixture": fixture, "features": [], "edits": edit},
        {"id": "never_opens", "fixture": fixture, "features": [], "edits": edit},
        {"id": "wrong_value", "fixture": fixture, "features": [], "edits": edit},
        {"id": "bad_sheet", "fixture": fixture, "features": [], "edits": [{"sheet": "nope", "cell": "A1", "value": 1}]},
    ]
    manifest = tmp / "manifest.json"
    manifest.write_text(json.dumps({"schema_version": 1, "cases": cases}), encoding="utf-8")
    fake_env(tmp, {
        "formulas": {},
        "open": {"repair.xlsm": "DIALOG", "sandbox.xlsm": "SANDBOX", "repaired_title.xlsm": "REPAIRED_TITLE", "hang.xlsm": "HANG", "never_opens.xlsm": "NEVER"},
        "readback": {"clean.xlsm": ["n:123"], "repaired_title.xlsm": ["n:123"], "wrong_value.xlsm": ["n:124"]},
    })
    recoveries = Recoveries()
    osa = runner.Osascript(timeout_s=5, executable=FAKE, recover=recoveries)
    body = runner.run_reopen(osa, manifest, open_wait_s=1, only=None)
    verdicts = {c["id"]: c["verdict"] for c in body["cases"]}
    expected = {
        "clean": "CLEAN_REOPEN",
        "repair": "EXCEL_REPAIR_REQUIRED",
        "sandbox": "ORACLE_FAILURE",
        "repaired_title": "EXCEL_REPAIR_REQUIRED",
        "hang": "ORACLE_FAILURE",
        "never_opens": "ORACLE_FAILURE",
        "wrong_value": "READBACK_MISMATCH",
        "bad_sheet": "ELIXCEE_ERROR",
    }
    check(verdicts == expected, f"reopen verdicts: {verdicts}")
    statuses = {c["id"]: c["status"] for c in body["cases"]}
    check(statuses["hang"] == "TIMEOUT" and statuses["never_opens"] == "TIMEOUT", f"statuses: {statuses}")
    # each dialog, the hang (deadline) and never-opened leave Excel in a state that needs a restart
    check(recoveries.count == 4, f"expected 4 recoveries, got {recoveries.count}")
    check(not any(runner.default_workdir().glob("reopen-*")), "per-run reopen copies are removed")
    clean = next(c for c in body["cases"] if c["id"] == "clean")
    check(clean["mechanical_check"]["ok"], f"fixture1 edit must be mechanically clean: {clean['mechanical_check']}")
    doc = with_real_env({"schema_version": 1, "kind": "reopen", **body})
    check(runner.validate_result_document(doc) == [], f"result shape: {runner.validate_result_document(doc)}")
    doc["environment"]["ui_scripting"] = False
    check(any("ui_scripting" in e for e in runner.validate_result_document(doc)), "reopen without UI scripting is not evidence")
    doc["environment"]["ui_scripting"] = True
    doc["environment"]["oracle"] = "simulated"
    check(any("microsoft_excel" in e for e in runner.validate_result_document(doc)), "simulated results are not evidence")


def test_matrix_evidence(tmp: Path) -> None:
    import importlib.util  # noqa: PLC0415

    spec = importlib.util.spec_from_file_location("matrix_check", runner.REPO / "scripts" / "check-ooxml-feature-matrix.py")
    matrix = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(matrix)
    case = {"id": "c1", "status": "DONE", "verdict": "CLEAN_REOPEN", "features": ["charts"]}
    doc = with_real_env({"schema_version": 1, "kind": "reopen", "cases": [case]})
    (tmp / "r.json").write_text(json.dumps(doc), encoding="utf-8")
    ref = "r.json#c1"

    def errors(status, evidence):
        row = {"excel_reopen": status}
        if evidence is not None:
            row["excel_reopen_evidence"] = evidence
        return matrix.validate_reopen_evidence("f", "charts", row, tmp)

    check(errors("unverified", None) == [], "unverified needs no evidence")
    check(errors("supported", None) != [], "supported needs evidence")
    check(errors("supported", [ref]) == [], f"clean evidence supports: {errors('supported', [ref])}")
    check(errors("supported", ["r.json#missing"]) != [], "unknown case id is rejected")
    check(errors("unverified", [ref]) != [], "evidence must update the status")
    case["verdict"] = "EXCEL_REPAIR_REQUIRED"
    doc = with_real_env({"schema_version": 1, "kind": "reopen", "cases": [case]})
    (tmp / "r.json").write_text(json.dumps(doc), encoding="utf-8")
    check(errors("supported", [ref]) != [], "a repair verdict cannot support")
    check(errors("warned", [ref]) == [], "a repair verdict can back warned")
    case["features"] = ["drawings"]
    doc = with_real_env({"schema_version": 1, "kind": "reopen", "cases": [case]})
    (tmp / "r.json").write_text(json.dumps(doc), encoding="utf-8")
    check(errors("warned", [ref]) != [], "a case must list the feature it backs")


def main() -> int:
    require = "--require-elixcee" in sys.argv
    try:
        import elixcee  # noqa: F401, PLC0415

        have_elixcee = True
    except ImportError:
        have_elixcee = False
    if require and not have_elixcee:
        print("test_runner: elixcee is not importable", file=sys.stderr)
        return 1
    test_pure_helpers()
    test_shipped_inputs_validate()
    test_applescript_literals()
    with tempfile.TemporaryDirectory() as raw:
        tmp = Path(raw)
        test_timeout_recovers_and_continues(tmp)
        test_matrix_evidence(tmp)
        test_file_entry_workbook(tmp)
        test_rels_superset(tmp)
        if have_elixcee:
            test_formula_end_to_end(tmp)
            test_reopen_end_to_end(tmp)
            test_vba_end_to_end(tmp)
    skipped = "" if have_elixcee else " (end-to-end skipped: elixcee not importable)"
    print(f"test_runner: OK{skipped}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
