#!/usr/bin/env bash
# Fails (non-zero exit) if the root Cargo.toml package version and
# pyproject.toml project version disagree — the two are versioned
# independently (maturin builds the Python wheel from pyproject.toml,
# cargo/crates.io from Cargo.toml), so nothing else catches this drift.
set -euo pipefail

cd "$(dirname "$0")/.."

cargo_version=$(grep -m1 '^version = "' Cargo.toml | sed -E 's/^version = "(.*)"$/\1/')
pyproject_version=$(grep -m1 '^version = "' pyproject.toml | sed -E 's/^version = "(.*)"$/\1/')

if [[ -z "$cargo_version" ]]; then
  echo "check-versions: could not find a version = \"...\" line in Cargo.toml" >&2
  exit 1
fi
if [[ -z "$pyproject_version" ]]; then
  echo "check-versions: could not find a version = \"...\" line in pyproject.toml" >&2
  exit 1
fi

if [[ "$cargo_version" != "$pyproject_version" ]]; then
  echo "check-versions: version mismatch — Cargo.toml version=$cargo_version, pyproject.toml version=$pyproject_version" >&2
  exit 1
fi

# The shared types crate is published independently. Keep the root's registry
# dependency requirement aligned with the workspace member so cargo publish
# cannot silently resolve a different public version from the one tested here.
types_toml="crates/elixcee-types/Cargo.toml"
if [[ -f "$types_toml" ]]; then
  types_version=$(grep -m1 '^version = "' "$types_toml" | sed -E 's/^version = "(.*)"$/\1/')
  pinned_types_version=$(grep -m1 'elixcee-types = ' Cargo.toml | sed -E 's/.*version = "([^"]*)".*/\1/')

  if [[ -n "$pinned_types_version" && "$types_version" != "$pinned_types_version" ]]; then
    echo "check-versions: elixcee-types version mismatch — crates/elixcee-types/Cargo.toml version=$types_version, root Cargo.toml pins version=$pinned_types_version" >&2
    exit 1
  fi
fi

vba_toml="crates/elixcee-vba/Cargo.toml"
if [[ -f "$vba_toml" ]]; then
  vba_version=$(grep -m1 '^version = "' "$vba_toml" | sed -E 's/^version = "(.*)"$/\1/')
  pinned_vba_version=$(grep -m1 '^elixcee-vba = ' Cargo.toml | sed -E 's/.*version = "([^"]*)".*/\1/')

  if [[ -n "$pinned_vba_version" && "$vba_version" != "$pinned_vba_version" ]]; then
    echo "check-versions: elixcee-vba version mismatch — crates/elixcee-vba/Cargo.toml version=$vba_version, root Cargo.toml pins version=$pinned_vba_version" >&2
    exit 1
  fi
fi

# Crates that build on elixcee pin the root release they were tested with;
# a release bump that misses one would publish it against an older elixcee.
for member in crates/elixcee-wasm/Cargo.toml crates/elixcee-mcp/Cargo.toml; do
  if [[ -f "$member" ]]; then
    pinned=$(grep -m1 '^elixcee = ' "$member" | sed -E 's/.*version = "([^"]*)".*/\1/')
    if [[ -n "$pinned" && "$pinned" != "$cargo_version" ]]; then
      echo "check-versions: $member pins elixcee $pinned, but the root crate is $cargo_version" >&2
      exit 1
    fi
  fi
done

# @elixcee/xlsx versions independently of the root crate (see ROADMAP.md), so this
# doesn't cross-check its version against Cargo.toml/pyproject.toml — it only guards
# the one concrete drift this project has actually hit: "private" flipped to false
# (publish-ready) while "version" is still the 0.0.0-development placeholder nobody
# meant to actually publish.
xlsx_pkg="packages/xlsx/package.json"
if [[ -f "$xlsx_pkg" ]]; then
  xlsx_version=$(grep -m1 '"version":' "$xlsx_pkg" | sed -E 's/.*"version": *"([^"]*)".*/\1/')
  xlsx_private=$(grep -m1 '"private":' "$xlsx_pkg" | sed -E 's/.*"private": *([a-z]+).*/\1/')

  if [[ "$xlsx_private" == "false" && "$xlsx_version" == "0.0.0-development" ]]; then
    echo "check-versions: packages/xlsx/package.json has \"private\": false but \"version\" is still the 0.0.0-development placeholder — set a real version before publishing" >&2
    exit 1
  fi
fi

echo "check-versions: OK ($cargo_version)"
