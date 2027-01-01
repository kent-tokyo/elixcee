---
title: Excel MCP server that works without Excel
description: elixcee-mcp lets Claude and other AI agents open, edit and recalculate Excel workbooks and run VBA over the Model Context Protocol, with no Excel installed.
lang: en
---
# Let AI agents work with Excel files

`elixcee-mcp` is a [Model Context Protocol](https://modelcontextprotocol.io)
server. An assistant such as Claude can open workbooks, read and write cells and
formulas, recalculate, check and run VBA, and save, on a machine with no Excel.
It is listed in the MCP Registry as `io.github.kent-tokyo/elixcee`.

## Install

With [uv](https://docs.astral.sh/uv/), no installation step is needed:

```bash
claude mcp add elixcee -- uvx elixcee-mcp --root ~/Documents/Spreadsheets
```

In Claude Desktop, open `elixcee-mcp.mcpb` from the newest
[`mcp-v` release](https://github.com/kent-tokyo/elixcee/releases?q=mcp-v).
With Rust, `cargo install elixcee-mcp` builds the server from source.

## What it can do

Besides reading and writing cells, the tools format ranges, add charts,
PivotTables and validation rules, total a table without reading every row, run
VBA, and check the result: `audit_workbook` finds likely formula mistakes,
`create_checkpoint` and `rollback` undo a series of edits, and `diff_workbook`
shows what changed. See the
[comparison with excel-mcp-server](https://github.com/kent-tokyo/elixcee/blob/main/docs/mcp-comparison.md).

## Safety

The server reads and writes only inside the `--root` folders. VBA runs in
elixcee's own VM with no shell, network, file writes or COM. `--read-only`
turns saving off. Tools and options are listed in the
[server README](https://github.com/kent-tokyo/elixcee/blob/main/crates/elixcee-mcp/README.md).

## Agents without MCP

Coding agents can call the CLI with `--json`; the output format is a
[documented contract](../agent-contract.md).
