#!/usr/bin/env python3
"""Check that release metadata agrees locally and with the public registries.

Subcommands:

  local              Compare version claims inside the repository. No network.
                     The root Cargo.toml version is the source of truth; every
                     README, docs, matrix, and packaging reference must name it.
                     The independently versioned @elixcee/xlsx package must
                     agree with its own lockfile and appear in CHANGELOG.md.
  remote core        After a v* tag: GitHub Release assets, PyPI files, and
                     (optionally) crates.io for the root Cargo.toml version.
  remote xlsx        After an xlsx-v* tag: npm for packages/xlsx/package.json.
  --self-test        Exercise the local and remote validators on synthetic data.

Remote checks poll until ``--wait-minutes`` elapses because the publishing
workflows run in parallel with this one. Pure stdlib; no third-party packages.
"""

from __future__ import annotations

import argparse
import json
import os
import re
import sys
import tempfile
import time
import urllib.error
import urllib.request
from pathlib import Path
from typing import Callable

ROOT = Path(__file__).resolve().parent.parent
REPO = "kent-tokyo/elixcee"
USER_AGENT = "elixcee-release-check (https://github.com/kent-tokyo/elixcee)"


# ---------------------------------------------------------------------------
# local


def _read(root: Path, rel: str) -> str:
    return (root / rel).read_text(encoding="utf-8")


def _first(pattern: str, text: str) -> str | None:
    match = re.search(pattern, text, re.MULTILINE)
    return match.group(1) if match else None


def cargo_version(root: Path) -> str:
    version = _first(r'^version = "([^"]+)"', _read(root, "Cargo.toml"))
    if not version:
        raise ValueError("Cargo.toml: no package version line")
    return version


def xlsx_version(root: Path) -> str:
    return json.loads(_read(root, "packages/xlsx/package.json"))["version"]


# (file, description, regex whose group(1) must equal the core version).
# A regex with no match is itself an error: a renamed sentence must be
# updated here rather than silently dropping out of the check.
CORE_CLAIMS: list[tuple[str, str, str]] = [
    ("pyproject.toml", "project version", r'^version = "([^"]+)"'),
    ("pyproject.toml", "Documentation URL tag", r"/tree/v([^/]+)/docs"),
    ("pyproject.toml", "Changelog URL tag", r"/blob/v([^/]+)/CHANGELOG\.md"),
    ("crates/elixcee-wasm/Cargo.toml", "elixcee dependency", r'^elixcee = \{[^}]*version = "([^"]+)"'),
    ("compat/ooxml-feature-matrix.json", "elixcee_version", r'"elixcee_version":\s*"([^"]+)"'),
    ("ROADMAP.md", "target version", r"対象versionは \*\*([^*]+)\*\*"),
    ("docs/README.md", "documentation version", r"Documentation version: \*\*([^*]+)\*\*"),
]
for _readme, _sentence in (
    ("README.md", r"The current release is `([^`]+)`"),
    ("README_ja.md", r"現行リリースは`([^`]+)`"),
    ("README_zh.md", r"当前版本为 `([^`]+)`"),
):
    CORE_CLAIMS += [
        (_readme, "docs.rs badge", r"docs\.rs/elixcee/([^/]+)/elixcee/"),
        (_readme, "version badge", r"badge/version-([0-9][^-]*)-"),
        (_readme, "release link", r"releases/tag/v([^)\s]+)\)"),
        (_readme, "current-release sentence", _sentence),
    ]


def check_local(root: Path) -> list[str]:
    errors: list[str] = []
    try:
        core = cargo_version(root)
    except (OSError, ValueError) as error:
        return [str(error)]

    for rel, label, pattern in CORE_CLAIMS:
        try:
            text = _read(root, rel)
        except OSError as error:
            errors.append(f"{rel}: cannot read ({error})")
            continue
        found = _first(pattern, text)
        if found is None:
            errors.append(f"{rel}: {label} not found (pattern {pattern!r})")
        elif found != core:
            errors.append(f"{rel}: {label} says {found}, Cargo.toml says {core}")

    changelog = _read(root, "CHANGELOG.md")
    if f"## [{core}]" not in changelog:
        errors.append(f"CHANGELOG.md: no '## [{core}]' section for the Cargo.toml version")

    try:
        xlsx = xlsx_version(root)
        lock = json.loads(_read(root, "packages/xlsx/package-lock.json"))
    except (OSError, ValueError, KeyError) as error:
        errors.append(f"packages/xlsx: cannot read version ({error})")
    else:
        for label, value in (
            ("package-lock.json version", lock.get("version")),
            ('package-lock.json packages[""].version', lock.get("packages", {}).get("", {}).get("version")),
        ):
            if value != xlsx:
                errors.append(f"packages/xlsx/{label} says {value}, package.json says {xlsx}")
        if f"`@elixcee/xlsx` {xlsx}" not in changelog:
            errors.append(f"CHANGELOG.md: no entry mentioning `@elixcee/xlsx` {xlsx}")
    return errors


# ---------------------------------------------------------------------------
# remote

Fetch = Callable[[str], "dict | None"]


def http_json(url: str) -> dict | None:
    """GET a JSON document; None on 404, raise on other failures."""
    headers = {"User-Agent": USER_AGENT, "Accept": "application/json"}
    token = os.environ.get("GITHUB_TOKEN")
    if token and url.startswith("https://api.github.com/"):
        headers["Authorization"] = f"Bearer {token}"
    request = urllib.request.Request(url, headers=headers)
    try:
        with urllib.request.urlopen(request, timeout=30) as response:
            return json.load(response)
    except urllib.error.HTTPError as error:
        if error.code == 404:
            return None
        raise


def release_assets(root: Path) -> list[str]:
    """Asset names the CLI release workflow uploads, read from its matrix."""
    text = _read(root, ".github/workflows/release.yml")
    names = re.findall(r"^\s+(?:-\s+)?artifact:\s*(\S+)\s*$", text, re.MULTILINE)
    if not names:
        raise ValueError(".github/workflows/release.yml: no matrix artifact names")
    if "SHA256SUMS" in text:
        names.append("SHA256SUMS")
    return names


def check_github_release(version: str, expected: list[str], fetch: Fetch) -> list[str]:
    release = fetch(f"https://api.github.com/repos/{REPO}/releases/tags/v{version}")
    if release is None:
        return [f"GitHub Release v{version} not found"]
    errors = []
    if release.get("draft"):
        errors.append(f"GitHub Release v{version} is still a draft")
    present = {asset.get("name") for asset in release.get("assets", [])}
    missing = sorted(set(expected) - present)
    if missing:
        errors.append(f"GitHub Release v{version} is missing assets: {', '.join(missing)}")
    return errors


# Every PyPI release must carry an sdist and wheels for these platforms.
PYPI_PLATFORMS = {
    "linux": "manylinux",
    "linux riscv64": "riscv64",
    "windows": "win_amd64",
    "macos": "macosx",
}


def check_pypi(version: str, fetch: Fetch) -> list[str]:
    document = fetch(f"https://pypi.org/pypi/elixcee/{version}/json")
    if document is None:
        return [f"PyPI elixcee {version} not found"]
    files = [entry.get("filename", "") for entry in document.get("urls", [])]
    errors = []
    if not any(name.endswith(".tar.gz") for name in files):
        errors.append(f"PyPI elixcee {version} has no sdist")
    for label, marker in PYPI_PLATFORMS.items():
        if not any(name.endswith(".whl") and marker in name for name in files):
            errors.append(f"PyPI elixcee {version} has no {label} wheel")
    return errors


def check_crates(version: str, fetch: Fetch) -> list[str]:
    if fetch(f"https://crates.io/api/v1/crates/elixcee/{version}") is None:
        return [f"crates.io elixcee {version} not found"]
    return []


def check_npm(version: str, fetch: Fetch) -> list[str]:
    if fetch(f"https://registry.npmjs.org/@elixcee%2Fxlsx/{version}") is None:
        return [f"npm @elixcee/xlsx {version} not found"]
    return []


def poll(check: Callable[[], list[str]], wait_minutes: float, interval: float = 60.0) -> list[str]:
    deadline = time.monotonic() + wait_minutes * 60
    while True:
        try:
            errors = check()
        except (urllib.error.URLError, TimeoutError, ValueError) as error:
            errors = [f"request failed: {error}"]
        if not errors or time.monotonic() >= deadline:
            return errors
        print("not yet consistent, retrying:\n  " + "\n  ".join(errors), file=sys.stderr)
        time.sleep(interval)


def check_remote(target: str, root: Path, version: str | None, with_crates: bool, fetch: Fetch) -> list[str]:
    if target == "core":
        version = version or cargo_version(root)
        expected = release_assets(root)
        errors = check_github_release(version, expected, fetch) + check_pypi(version, fetch)
        if with_crates:
            errors += check_crates(version, fetch)
        return errors
    version = version or xlsx_version(root)
    return check_npm(version, fetch)


# ---------------------------------------------------------------------------
# self-test


def _write_fixture(root: Path, core: str, xlsx: str) -> None:
    files = {
        "Cargo.toml": f'[package]\nname = "elixcee"\nversion = "{core}"\n',
        "pyproject.toml": (
            f'[project]\nversion = "{core}"\n'
            f'Documentation = "https://github.com/{REPO}/tree/v{core}/docs"\n'
            f'Changelog = "https://github.com/{REPO}/blob/v{core}/CHANGELOG.md"\n'
        ),
        "crates/elixcee-wasm/Cargo.toml": f'elixcee = {{ path = "../..", version = "{core}" }}\n',
        "compat/ooxml-feature-matrix.json": json.dumps({"elixcee_version": core}),
        "ROADMAP.md": f"対象versionは **{core}** です。\n",
        "docs/README.md": f"Documentation version: **{core}**.\n",
        "CHANGELOG.md": f"## [Unreleased]\n\n- `@elixcee/xlsx` {xlsx} ...\n\n## [{core}] - 2026-01-01\n",
        "packages/xlsx/package.json": json.dumps({"version": xlsx}),
        "packages/xlsx/package-lock.json": json.dumps({"version": xlsx, "packages": {"": {"version": xlsx}}}),
        ".github/workflows/release.yml": "    include:\n      - artifact: elixcee-a\n      - artifact: elixcee-b.exe\n",
    }
    for readme, sentence in (
        ("README.md", f"The current release is `{core}`."),
        ("README_ja.md", f"現行リリースは`{core}`です。"),
        ("README_zh.md", f"当前版本为 `{core}`。"),
    ):
        files[readme] = (
            f"[![Docs](https://docs.rs/elixcee/badge.svg)](https://docs.rs/elixcee/{core}/elixcee/)\n"
            f"[![Version](https://img.shields.io/badge/version-{core}-blue.svg)]"
            f"(https://github.com/{REPO}/releases/tag/v{core})\n\n{sentence}\n"
        )
    for rel, content in files.items():
        path = root / rel
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_text(content, encoding="utf-8")


def _expect(condition: bool, message: str) -> None:
    if not condition:
        raise AssertionError(message)


def self_test() -> None:
    with tempfile.TemporaryDirectory() as tmp:
        root = Path(tmp)
        _write_fixture(root, "2.0.0", "0.3.0")
        _expect(check_local(root) == [], f"clean fixture rejected: {check_local(root)}")

        # Each drift must be reported, naming the file.
        drifts = [
            ("README_ja.md", "現行リリースは`2.0.0`", "現行リリースは`1.9.9`"),
            ("README.md", "badge/version-2.0.0-", "badge/version-1.9.9-"),
            ("pyproject.toml", "tree/v2.0.0/docs", "tree/v1.9.9/docs"),
            ("compat/ooxml-feature-matrix.json", '"2.0.0"', '"1.9.9"'),
            ("packages/xlsx/package-lock.json", '{"version": "0.3.0"', '{"version": "0.2.9"'),
            ("CHANGELOG.md", "`@elixcee/xlsx` 0.3.0", "`@elixcee/xlsx` 0.2.9"),
            ("CHANGELOG.md", "## [2.0.0]", "## [1.9.9]"),
            ("docs/README.md", "Documentation version", "Docs version"),
        ]
        for rel, old, new in drifts:
            path = root / rel
            original = path.read_text(encoding="utf-8")
            _expect(old in original, f"self-test fixture lacks {old!r} in {rel}")
            path.write_text(original.replace(old, new), encoding="utf-8")
            errors = check_local(root)
            _expect(any(rel in error for error in errors), f"drift in {rel} ({new!r}) not reported: {errors}")
            path.write_text(original, encoding="utf-8")

        _expect(release_assets(root) == ["elixcee-a", "elixcee-b.exe"], "release asset parsing")
        release_yml = root / ".github/workflows/release.yml"
        original_yml = release_yml.read_text(encoding="utf-8")
        release_yml.write_text(original_yml + "      run: sha256sum elixcee-* > SHA256SUMS\n", encoding="utf-8")
        _expect(release_assets(root)[-1] == "SHA256SUMS", "SHA256SUMS not expected when the workflow writes it")
        release_yml.write_text(original_yml, encoding="utf-8")

        good: dict[str, dict] = {
            f"https://api.github.com/repos/{REPO}/releases/tags/v2.0.0": {
                "draft": False,
                "assets": [{"name": "elixcee-a"}, {"name": "elixcee-b.exe"}],
            },
            "https://pypi.org/pypi/elixcee/2.0.0/json": {
                "urls": [
                    {"filename": "elixcee-2.0.0.tar.gz"},
                    {"filename": "elixcee-2.0.0-cp312-cp312-manylinux_2_17_x86_64.whl"},
                    {"filename": "elixcee-2.0.0-cp312-cp312-manylinux_2_31_riscv64.whl"},
                    {"filename": "elixcee-2.0.0-cp312-cp312-win_amd64.whl"},
                    {"filename": "elixcee-2.0.0-cp312-cp312-macosx_11_0_arm64.whl"},
                ]
            },
            "https://crates.io/api/v1/crates/elixcee/2.0.0": {"version": {"num": "2.0.0"}},
            "https://registry.npmjs.org/@elixcee%2Fxlsx/0.3.0": {"version": "0.3.0"},
        }
        fetch = good.get
        _expect(check_remote("core", root, None, True, fetch) == [], "consistent core release rejected")
        _expect(check_remote("xlsx", root, None, False, fetch) == [], "consistent npm release rejected")

        partial = dict(good)
        partial[f"https://api.github.com/repos/{REPO}/releases/tags/v2.0.0"] = {
            "draft": False,
            "assets": [{"name": "elixcee-a"}],
        }
        partial["https://pypi.org/pypi/elixcee/2.0.0/json"] = {
            "urls": [{"filename": "elixcee-2.0.0-cp312-cp312-manylinux_2_17_x86_64.whl"}]
        }
        errors = check_remote("core", root, None, False, partial.get)
        for needle in ("elixcee-b.exe", "no sdist", "no windows wheel", "no macos wheel"):
            _expect(any(needle in error for error in errors), f"missing {needle!r} in {errors}")

        empty: dict[str, dict] = {}
        _expect(len(check_remote("core", root, None, True, empty.get)) == 3, "unpublished core not reported")
        _expect(len(check_remote("xlsx", root, None, False, empty.get)) == 1, "unpublished npm not reported")
    print("check-published self-test: OK")


# ---------------------------------------------------------------------------


def main(argv: list[str]) -> int:
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("--self-test", action="store_true")
    sub = parser.add_subparsers(dest="command")
    sub.add_parser("local")
    remote = sub.add_parser("remote")
    remote.add_argument("target", choices=["core", "xlsx"])
    remote.add_argument("--version", help="defaults to the version in the checked-out tree")
    remote.add_argument("--with-crates", action="store_true", help="also require crates.io (core only)")
    remote.add_argument("--wait-minutes", type=float, default=0.0)
    args = parser.parse_args(argv)

    if args.self_test:
        self_test()
        return 0
    if args.command == "local":
        errors = check_local(ROOT)
    elif args.command == "remote":
        errors = poll(
            lambda: check_remote(args.target, ROOT, args.version, args.with_crates, http_json),
            args.wait_minutes,
        )
    else:
        parser.print_usage(sys.stderr)
        return 2
    if errors:
        print("check-published: inconsistent\n  " + "\n  ".join(errors), file=sys.stderr)
        return 1
    print(f"check-published {args.command}: OK")
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
