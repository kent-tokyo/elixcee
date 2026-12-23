# Security policy

## Reporting a vulnerability

Please report security problems privately through GitHub:
[Report a vulnerability](https://github.com/kent-tokyo/elixcee/security/advisories/new).
Do not open a public issue for a vulnerability that has not been fixed.

Include the version, the platform and, where you can, a workbook, macro or
formula that reproduces the problem.

## Supported versions

Only the latest release receives fixes.

## Scope

Workbooks, VBA source and formulas are treated as untrusted input. Crashes,
hangs or unbounded memory use they can cause, and any way for them to reach
files, the network or other programs, are in scope. See the
[security model](docs/xlsx-security-model.md) and the
[resource limits](docs/limits.md).
