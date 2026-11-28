#!/usr/bin/env python3
"""Validate committed Excel for Mac oracle results (compat/oracle-excel-mac/results/*.json).

CI never runs Excel. It checks that every committed result file has the shape
runner.py writes, names the real Excel/macOS/elixcee versions it came from, and
has a summary that matches its cases.
"""

from __future__ import annotations

import json
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
ORACLE_DIR = ROOT / "compat" / "oracle-excel-mac"
sys.path.insert(0, str(ORACLE_DIR))
import runner  # noqa: E402


def main() -> int:
    files = sorted((ORACLE_DIR / "results").glob("*.json"))
    failures = []
    for path in files:
        try:
            doc = json.loads(path.read_text(encoding="utf-8"))
        except (OSError, json.JSONDecodeError) as exc:
            failures.append(f"{path.relative_to(ROOT)}: {exc}")
            continue
        failures.extend(f"{path.relative_to(ROOT)}: {e}" for e in runner.validate_result_document(doc))
    if failures:
        print("\n".join(failures), file=sys.stderr)
        return 1
    print(f"Excel oracle results: ok ({len(files)} files)")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
