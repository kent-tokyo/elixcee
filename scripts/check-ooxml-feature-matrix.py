#!/usr/bin/env python3
"""Validate the machine-readable OOXML compatibility matrix."""

from __future__ import annotations

import json
import sys
from pathlib import Path

ORACLE_DIR = Path(__file__).resolve().parent.parent / "compat" / "oracle-excel-mac"
sys.path.insert(0, str(ORACLE_DIR))
import runner as excel_oracle  # noqa: E402


STATUSES = {"supported", "preserved", "warned", "rejected", "unverified"}
AXES = ("read", "preserve", "edit", "recalculate", "excel_reopen")
FEATURES = {"charts", "pivot_tables", "drawings", "external_links"}


def validate(document: dict, root: Path) -> list[str]:
    errors: list[str] = []
    if document.get("schema_version") != 1:
        errors.append("schema_version must be 1")
    if set(document.get("statuses", [])) != STATUSES:
        errors.append("statuses must list the supported matrix vocabulary exactly")
    rows = document.get("features")
    if not isinstance(rows, list):
        return errors + ["features must be a list"]
    seen: set[str] = set()
    for index, row in enumerate(rows):
        prefix = f"features[{index}]"
        feature = row.get("id")
        if feature not in FEATURES:
            errors.append(f"{prefix}.id is not a known OOXML feature")
        if feature in seen:
            errors.append(f"duplicate feature: {feature}")
        seen.add(feature)
        for axis in AXES:
            if row.get(axis) not in STATUSES:
                errors.append(f"{prefix}.{axis} has an invalid status")
        fixture = row.get("fixture")
        if fixture is not None and not isinstance(fixture, str):
            errors.append(f"{prefix}.fixture must be a path or null")
        elif isinstance(fixture, str) and not (root / fixture).is_file():
            errors.append(f"{prefix}.fixture does not exist: {fixture}")
        if not isinstance(row.get("notes"), str) or not row["notes"].strip():
            errors.append(f"{prefix}.notes must be non-empty")
        errors.extend(validate_reopen_evidence(prefix, feature, row, root))
    missing = FEATURES - seen
    errors.extend(f"missing feature: {feature}" for feature in sorted(missing))
    return errors


def validate_reopen_evidence(prefix: str, feature: str, row: dict, root: Path) -> list[str]:
    """``excel_reopen`` other than unverified/rejected must cite real-Excel reopen results.

    Each ``excel_reopen_evidence`` entry is ``<result json path>#<case id>``. The cited
    case must be a Microsoft Excel reopen result that lists this feature. ``supported``
    needs every cited case to be CLEAN_REOPEN; ``warned`` needs at least one cited case.
    """
    status = row.get("excel_reopen")
    evidence = row.get("excel_reopen_evidence")
    if evidence is None:
        if status in ("supported", "warned", "preserved"):
            return [f"{prefix}.excel_reopen={status} needs excel_reopen_evidence"]
        return []
    if not isinstance(evidence, list) or not evidence or not all(isinstance(e, str) for e in evidence):
        return [f"{prefix}.excel_reopen_evidence must be a non-empty list of 'path#case' strings"]
    errors: list[str] = []
    verdicts = []
    for ref in evidence:
        path_text, _, case_id = ref.partition("#")
        path = root / path_text
        if not case_id or not path.is_file():
            errors.append(f"{prefix}.excel_reopen_evidence: missing result or case id: {ref}")
            continue
        try:
            doc = json.loads(path.read_text(encoding="utf-8"))
        except (OSError, json.JSONDecodeError) as exc:
            errors.append(f"{prefix}.excel_reopen_evidence: {ref}: {exc}")
            continue
        shape = excel_oracle.validate_result_document(doc)
        if shape or doc.get("kind") != "reopen":
            errors.append(f"{prefix}.excel_reopen_evidence: {path_text} is not a valid Excel reopen result")
            continue
        case = next((c for c in doc["cases"] if c.get("id") == case_id), None)
        if case is None or feature not in case.get("features", []):
            errors.append(f"{prefix}.excel_reopen_evidence: {ref} is not a case for {feature}")
            continue
        verdicts.append(case["verdict"])
    if errors:
        return errors
    if status == "supported" and any(v != "CLEAN_REOPEN" for v in verdicts):
        errors.append(f"{prefix}.excel_reopen=supported but cited cases are {sorted(set(verdicts))}")
    if status == "unverified":
        errors.append(f"{prefix}.excel_reopen is unverified but cites evidence; set it from the results")
    return errors


def main() -> int:
    path = Path(sys.argv[1]) if len(sys.argv) == 2 else Path("compat/ooxml-feature-matrix.json")
    try:
        document = json.loads(path.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError) as exc:
        print(f"OOXML feature matrix: {exc}", file=sys.stderr)
        return 1
    errors = validate(document, Path.cwd())
    if errors:
        print("\n".join(f"OOXML feature matrix: {error}" for error in errors), file=sys.stderr)
        return 1
    print(f"OOXML feature matrix: ok ({len(document['features'])} features)")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
