# elixcee-mcp

A [Model Context Protocol](https://modelcontextprotocol.io) (MCP) server for
[elixcee](https://github.com/kent-tokyo/elixcee). It lets an AI assistant such
as Claude open Excel workbooks, read and write cells and formulas,
recalculate, run or check VBA, and save the result — headless, without
Microsoft Excel.

It speaks MCP over stdio and is a single native binary, written in pure Rust
with no C or C++ libraries built or bundled.

- MCP Registry name: `mcp-name: io.github.kent-tokyo/elixcee`

## Install

**Without Rust:** download `elixcee-mcp.mcpb` from the newest
[`mcp-v…` release](https://github.com/kent-tokyo/elixcee/releases?q=mcp-v)
and open it with Claude Desktop or another client that supports
[MCP Bundles](https://github.com/modelcontextprotocol/mcpb). It asks for the
folder with your workbooks. Saving is off until you turn off "Read only". The
bundle holds servers for macOS (Apple silicon and Intel), Windows x64 and
Linux x64; they are not code-signed.

**With uv or pip** (no Rust needed):

```bash
uvx elixcee-mcp --root ~/Documents/Spreadsheets
# or: pip install elixcee-mcp
```

**With Rust:**

```bash
cargo install elixcee-mcp
# with legacy .xls input as well:
cargo install elixcee-mcp --features legacy-formats
```

Prebuilt binaries (`elixcee-mcp-<platform>`) are attached to each
[GitHub Release](https://github.com/kent-tokyo/elixcee/releases) from v1.1.0.

## Connect it to a client

**Claude Code**

```bash
claude mcp add elixcee -- elixcee-mcp --root ~/Documents/Spreadsheets
```

**Claude Desktop** (`claude_desktop_config.json`)

```json
{
  "mcpServers": {
    "elixcee": {
      "command": "elixcee-mcp",
      "args": ["--root", "/Users/me/Documents/Spreadsheets"]
    }
  }
}
```

**Codex CLI**

```bash
codex mcp add elixcee -- elixcee-mcp --root ~/Documents/Spreadsheets
```

**VS Code** (`.vscode/mcp.json`)

```json
{
  "servers": {
    "elixcee": {
      "type": "stdio",
      "command": "elixcee-mcp",
      "args": ["--root", "${workspaceFolder}"]
    }
  }
}
```

**Cursor** (`~/.cursor/mcp.json`) takes the same `mcpServers` block as Claude
Desktop.

Other MCP clients use the same command and arguments. The MCP Registry
manifest installs `elixcee-mcp` from crates.io and launches it with a required
`--root` directory and `--read-only`, which disables saving but does not
prevent in-memory workbook edits or macro execution. Choose a narrow directory
containing only workbooks you intend to expose. To enable saving, configure
the client manually without `--read-only`.

## Maintainers: MCP Registry publication

Keep the versions in `server.json` and `mcpb/manifest.json` in sync with this crate's
Cargo.toml (not the root `elixcee` crate). Publish the exact `elixcee-mcp`
version to crates.io using the existing manual crates.io workflow first.
Then run **Publish to MCP Registry** from `main` with `publish` enabled.
The workflow defaults to validation only; it checks the released package's
rendered README for the ownership marker and smoke-tests an exact-version
Cargo installation. It then builds the MCP Bundle, publishes it as the GitHub
Release `mcp-v<version>`, adds its URL and SHA-256 to the registry entry, and
publishes that entry in the separate OIDC job.

## Tools

| Tool | What it does |
| --- | --- |
| `open_workbook` | Open `.xlsx`, `.xlsm`, `.xls`, `.xlsb`, `.ods`, `.csv` and the other readable formats into memory; returns a `workbook_id` and each sheet's used range |
| `create_workbook` | Start a new empty workbook, optionally with named sheets |
| `list_workbooks` | Workbooks held open, with sheets and used ranges |
| `read_range` | Values of a range (or the used range) as rows; optionally the formulas too |
| `write_range` | Write a block of values; strings starting with `=` are formulas, `'` keeps text as is, `null` clears. Recalculates afterwards |
| `recalculate` | Recalculate every formula, including dynamic-array spills |
| `run_vba` | Run a VBA Sub against a workbook in elixcee's sandboxed VM; returns messages, skipped statements and changed cells |
| `check_vba` | Static check of VBA source without running it |
| `save_workbook` | Save to `.xlsx`, `.xlsm`, `.xlsb`, `.xls`, `.ods`, `.ots`, `.fods`, `.xlt`, or values only to `.csv`, `.tsv`, `.html`, `.xml`, `.json`, `.jsonl`, `.md`, `.dbf`, `.slk` or `.dif`; refuses to replace a file unless `overwrite` is true |
| `close_workbook` | Forget an open workbook without saving |
| `validate_workbook` | Find the structural problems that make Excel offer to repair a file |
| `create_checkpoint` / `rollback` | Remember the workbook before editing, and return to it |
| `fork_workbook` | Copy a workbook or checkpoint to try an alternative |
| `diff_workbook` | What changed since a checkpoint, the file on disk or another open workbook: values, formulas, types, formats and structure, separately |
| `inspect_workbook` | Tables, headers, totals and fill-down formulas, without reading every cell |
| `trace_cell` | What a cell reads and what reads it |
| `suggest_formula` | Formulas that continue the pattern around a cell, and a compact view of its surroundings |
| `audit_workbook` | Likely formula mistakes |
| `edit_structure` | Insert or delete rows or columns, showing the effect first and refusing risky edits unless asked |
| `verify_workbook` | Check expected values and formulas, error values, and that nothing else changed |
| `manage_sheets` | Add, rename, copy, delete, move, hide or show sheets; tab colors |
| `format_range` | Fonts, fill, borders, alignment, number formats, cell protection, merge and unmerge |
| `set_sheet_layout` | Column widths, row heights, hidden rows and columns, frozen panes, autofilter, view, page setup, sheet protection |
| `edit_range` | Clear, copy, move or sort a block; formula references adjust as in Excel |
| `find_cells` | Find text in values or formulas, and replace it |
| `add_rule` | Data validation (drop-down lists, limits) and conditional formats |
| `set_table` | Turn a range into an Excel table |
| `set_name` | Add or remove defined names |
| `set_note` | Cell comments and hyperlinks (http, https, mailto or in-workbook) |
| `add_chart` | Column, bar, line, area, pie, doughnut, scatter, radar and bubble charts |
| `insert_image` | Put a PNG, JPEG or GIF from an allowed folder into a sheet |
| `read_images` | Show the assistant the pictures in the workbook file, with their sheet and cell |
| `read_vba` | Read the VBA modules stored in the file |
| `summarize_range` | Filter, group and total a table, returning only the result |
| `goal_seek` | Find the input that makes a formula reach a target |
| `create_pivot_table` | PivotTable with one row field and up to 16 totals; added on save to `.xlsx`/`.xlsm`, refreshed by Excel on open |
| `add_sparklines` | Line, column or win/loss sparklines, added on save |

Cells use A1 notation (`B2`, `A1:C5`, `'My Sheet'!A1:B3`). Values come back as
JSON numbers, strings and booleans; dates as `YYYY-MM-DD`; errors as text such
as `#DIV/0!`; empty cells as `null`.

## Safety

- **Files:** the server reads and writes only under the `--root` folders
  (repeatable; the current directory by default). Paths are canonicalized,
  so `..` and symlinks cannot leave a root. Relative paths start at the first
  root.
- **VBA:** macros run in elixcee's VM, not in Excel: no shell, no network, no
  file writes, no COM. `Dir` is off unless `allow_dir` names a folder inside a
  root, and `Workbooks.Open` sees only the files passed in `workbooks`, which
  are never written. A run has a time limit (30 s by default) and the VM's
  instruction budget.
- **Formulas:** writing `WEBSERVICE`, `IMAGE`, `RTD`, `CALL`, DDE links or
  references to other workbooks is refused unless the server is started with
  `--allow-external-formulas`, because text in a cell or web page could talk
  an assistant into writing one.
- **All or nothing:** a macro or a `write_range` works on a copy; the open
  workbook changes only if every step, including the recalculation, succeeds.
- **Saving:** `save_workbook` reads the new file back before it replaces
  anything, never replaces an existing file unless asked, and is not offered
  at all with `--read-only`.

## Options

```text
--root <dir>         Folder the server may read and write (repeatable; --root=<dir> also works)
--read-only          Do not offer save_workbook (--read-only=true / --read-only=false also work)
--max-cells <n>      Most cells one read_range / write_range call may touch (default 10000)
--timeout-ms <n>     Default VBA time limit in milliseconds (default 30000)
--max-workbooks <n>  Most workbooks open at once (default 16)
--tools <a,b,...>    Offer only these tools
--allow-external-formulas
                     Allow formulas that reach outside the workbook
```

`run_vba` takes VBA as text, or, without `code`, runs the standard and
sheet/workbook modules stored in the open `.xlsm`, `.xlsb` or `.xls` file.

## License

MIT
