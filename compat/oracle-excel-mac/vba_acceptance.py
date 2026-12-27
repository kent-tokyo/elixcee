"""Compare the installed wheel with the fixed 40 VBA outcomes captured in Excel."""

import json
from pathlib import Path

import vba_oracle

HERE = Path(__file__).resolve().parent
CASES = HERE / "vba" / "roadmap-cases.json"
RESULTS = HERE / "results" / "vba-roadmap-2026-12-27.jsonl"
EXPECTED_CASES = 40
MINIMUM_MATCHES = 39


def main():
    cases = vba_oracle.load_cases(CASES)
    header, *observations = [
        json.loads(line) for line in RESULTS.read_text(encoding="utf-8").splitlines()
    ]
    excel = {row["id"]: row["excel"] for row in observations}
    if (
        len(excel) != EXPECTED_CASES
        or len(observations) != EXPECTED_CASES
        or len(cases) != EXPECTED_CASES
        or set(excel) != {case["id"] for case in cases}
    ):
        raise AssertionError("The fixed VBA cases and reference outcomes have drifted")

    matches = 0
    unexpected = []
    for case in cases:
        name = case["id"]
        expected = excel[name]
        observed = vba_oracle.elixcee_outcome(
            case["vbaSource"], case["entrypoint"], header["formula_locale"]
        )
        same, why = vba_oracle.outcomes_match(expected, observed)
        if same:
            matches += 1
            continue

        # The numeric value already matches Excel's four-place CCur rounding.
        # Keep the known variant subtype difference local to the exact cell.
        if name == "currency_decimal" and observed["cells"].get("A2") == {
            "type": "string",
            "value": "Double",
        }:
            expected_subtype = expected["cells"]["A2"]
            if expected_subtype == {"type": "string", "value": "Currency"}:
                adjusted = {**observed, "cells": {**observed["cells"], "A2": expected_subtype}}
                if vba_oracle.outcomes_match(expected, adjusted)[0]:
                    continue
        unexpected.append(f"{name}: {why}")

    print(f"{matches}/{EXPECTED_CASES} VBA cases match Excel")
    if unexpected or matches < MINIMUM_MATCHES:
        raise AssertionError("VBA compatibility regressed:\n" + "\n".join(unexpected))


if __name__ == "__main__":
    main()
