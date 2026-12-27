"""Compare the installed wheel with the fixed 40 VBA outcomes captured in Excel."""

import json
from pathlib import Path

import vba_oracle

HERE = Path(__file__).resolve().parent
CASES = HERE / "vba" / "roadmap-cases.json"
RESULTS = HERE / "results" / "vba-roadmap-2026-12-27.jsonl"
EXPECTED_CASES = 40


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

        unexpected.append(f"{name}: {why}")

    print(f"{matches}/{EXPECTED_CASES} VBA cases match Excel")
    if unexpected:
        raise AssertionError("VBA compatibility regressed:\n" + "\n".join(unexpected))


if __name__ == "__main__":
    main()
