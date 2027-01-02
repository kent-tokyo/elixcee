# XLSX architecture

## Current implementation

The root `elixcee` crate owns the Rust workbook model, hand-written XML reader,
formula engine, VBA parser/VM, and ZIP-based writer. `elixcee-types` contains
shared value types. The JavaScript package uses `elixcee-wasm` for reading,
writing and number formatting.

Runtime dependencies are intentionally small: `zip` is used for workbook
containers and PyO3 is optional for the Python feature. XML parsing and the VBA
parser are hand-written. This keeps the CLI, Python extension, and WASM build
on the same Rust core for native operations. The JS facade has its own API and writer boundaries.

## Pure Rust

The Rust crates, CLI, MCP server, Python extension and WASM module, with every
feature on, compile and bundle no C, C++ or assembly library: Deflate is
`zlib-rs`, decryption uses the RustCrypto crates, and the XML, `.xls`, `.xlsb`
and VBA readers are in this repository. As with any Rust program, the standard
library still calls the operating system's own C library, and the Python
extension calls the Python interpreter that loads it. `cargo deny check` in CI
enforces this: `deny.toml` rejects crates such as `cc`, `cmake`, `bindgen` and
`pkg-config` for all features and dev-dependencies.

Outside that boundary:

- The Python package includes API layers written in Python (`elixcee.openpyxl`,
  `.pandas`, `.csv`, `.jsonl`, `.parquet`). Parquet needs the optional
  `pyarrow`, which is C++.
- `@elixcee/xlsx` reads, writes, compresses and formats numbers in Rust/WASM.
  The SheetJS-shaped API around it is JavaScript: option handling, and the
  `utils` functions that work on plain JavaScript objects. It has no npm
  dependencies.
- The fuzz targets (libFuzzer) and the cross-library benchmarks build C or C++.
  They are separate workspaces and are never shipped.

## Data flow

Native: workbook → Rust reader → VM/workbook model → Rust writer → file.
CLI and Python wrap that native path.

JavaScript: bytes → Rust/WASM reader → JS workbook object → Rust/WASM writer → bytes.
Node file APIs wrap these byte APIs; browsers use in-memory APIs only.

The VM uses 1-based row and column coordinates at its public boundaries, as
Excel/VBA does. Cell values and formulas are stored separately so formulas can
be recalculated when calculation mode permits. Sheet keys are resolved
case-insensitively for VBA behavior.
Loaded XLSX/XLSM worksheet origins retain the raw source `sheetId` separately
from the lowercase lookup key and tab position. `Vm.sheet_id()` and
`Vm.sheet_name_for_id()` use that identity after rename/reorder; new and ODS
sheets deliberately have no synthetic identity.

## Preservation policy

The writer regenerates the parts it models and passes through many unknown ZIP
parts. It currently models cell values, formulas, styles, merges, hidden
rows/columns, workbook metadata, and selected worksheet objects such as tables,
filters, validations, comments, and a bounded multi-series chart projection. A passthrough part is not enough by itself: its
relationship must also remain connected to the regenerated owner part.
For worksheet drawing and legacy-drawing owners, save now checks the owner
relationship id, the worksheet rels declaration, its normalized internal target,
and target-part survival before restoring the opaque owner fragment. The check
also walks surviving internal part relationships, so Drawing-to-Chart/image
targets are covered without fetching external URLs. Pivot cache owner and
reachable-part validation is also applied; the narrow sheet-rename path updates
only `worksheetSource@sheet` and does not recalculate the cache.

Macro-enabled workbooks preserve `xl/vbaProject.bin` and the macro-enabled
content type on supported save paths. Unmodeled worksheet objects can still be
lost or disconnected, so the README's compatibility warning takes precedence
over any assumption of lossless editing.

The [G0–G6 strengthening plan](../ROADMAP.md) separates connected OOXML
preservation from object editing/recalculation, workbook-wide formula evaluation,
and memory-bounded output. In particular, passing through a Pivot cache or external
link part is not evidence that the object can be edited or recalculated. The
current implementation restores validated Pivot and external-reference owners,
while unsupported structural edits remain fail-closed.
The current per-feature evidence vocabulary is maintained in the
[OOXML feature matrix](../compat/ooxml-feature-matrix.json); a preserved part is
not automatically an editable or recalculable object.

The native VM writer now retains worksheet/workbook/styles/rels XML and only
edited table XML for relationship and structural analysis, while copying other XML and non-XML
passthrough payloads directly from the source ZIP one at a time during output,
without a payload-sized intermediate buffer.
Read-only defined-name loading is narrower still: it validates the source ZIP and
reads only `xl/workbook.xml`, without indexing sibling worksheet or table payloads.
Unedited table parts follow the same deferred path; only a table with a pending
structural edit is read back for patching.
Relationship XML used by worksheet and workbook owner checks shares one analysis
index, avoiding a second string copy for worksheet `.rels` entries.
After analysis, relationship parts are also copied directly from the source ZIP;
only a worksheet `.rels` requiring a new-table patch is materialized for output.
Once connectivity and pruning checks finish, the raw relationship bytes are released;
only the analysis index and entry names remain until output.
Generated worksheets with at least 10,000 populated numeric/date/boolean/empty
cells use ZIP `Stored` to avoid compression CPU; text or mixed-value worksheets
continue to use Deflate level 1. This is a bounded throughput optimization, not
a promise that every workbook becomes smaller or faster, and the output-size
trade-off is measured separately.
Python's
append-only writer already writes each accepted row to ZIP, but materializes one
row and its XML; its cumulative byte counter is not retained-memory telemetry.

Workbook formula evaluation now has two explicit paths: the existing fast
single-sheet evaluator for unqualified references, and a workbook slow path for
qualified references. The latter builds a cross-sheet formula order and maps
each sheet into a separate internal coordinate band before invoking the same
range/function evaluator. Its full-recalculation entry point is also exported
as `calculateWorkbook(bytes)` from the shared WASM bridge for Node/browser
consumers. `diagnoseWorkbook(bytes)` provides a deterministic preflight JSON
summary (sheet/formula counts, qualified formulas, and parse errors). Incremental
JS calculation and worker/async loading contracts remain future work.
The bridge also exposes simple workbook defined names through `Workbook.Names`
and passes global plus worksheet-local names into the shared evaluator; dynamic
and complex defined-name expressions remain outside the browser bridge scope.
The optional `@elixcee/xlsx/runtime` subpath exposes the same shared calculation
functions plus stateful `WorkbookEditor` in Node and browser package conditions.
`WorkbookEditor` exposes bounded typed cell writes (`setNumber`, `setString`, and
`setBoolean`) with worksheet coordinate validation. It does not save files;
`writeWorkbook` does, from a SheetJS-shaped workbook object.
The vendored WASM payload has an intentional baseline and a 10% growth gate in
`scripts/wasm-smoke.mjs`; a baseline update requires a reviewed implementation
change.
G1 tightens admission checks; deferred G5 addresses lazy passthrough, including
unchanged table parts, row/work
budget separation, failure cleanup, and independently measured memory scaling.

## JavaScript/WASM package

`packages/xlsx` provides synchronous `read`/`readFile`/`readFileSync` and
`write`/`writeFile`/`writeFileSync` APIs for XLSX. The browser entry point uses
embedded WASM and is intended for bundled applications. It is published as the
independently versioned `@elixcee/xlsx` package. The reusable Rust runtime is
distributed separately through `elixcee`, while the WASM bridge is published as
`elixcee-wasm`; neither crate is itself a browser UI.

The native Rust and Python readers expose the same cooperative read controls:
the default total work budget is 2 GiB-equivalent units, Python additionally
exposes `timeout_ms` and `ReadCancellation`, and CLI snapshot exposes work-budget/deadline/cancel-file controls.
Run-mode --file uses the default budget with signal cancellation. The WASM `readWorkbook(bytes)` export remains
synchronous and takes only the input buffer; it applies the reader's default
limits but cannot observe a JavaScript cancellation request during the call.
Applications that need hard cancellation should run the synchronous call in a
worker and terminate that worker, treating termination as distinct from the
reader's cooperative `READER_CANCELED` result.

## Security boundaries

Workbook files are untrusted input. The reader enforces per-entry, archive-wide,
XML, and total-work budgets before returning a workbook. The native/Python
cooperative cancellation boundary is checked at ZIP read chunks and parsed-part
boundaries; a blocking filesystem call cannot be forcibly interrupted. The
JavaScript compatibility layer deliberately rejects selected dangerous or
resource-exhausting inputs even when the reference package accepts them. See
[xlsx-security-model.md](xlsx-security-model.md).

## Verification

Rust unit/integration/property tests, compatibility fixtures, and JavaScript
differential tests run in CI. Real Excel-authored fixtures cover selected
round-trip paths. They do not establish complete Excel VBA semantic
compatibility or guarantee that every unmodeled OOXML feature survives a save.
Chart and Pivot XML are not generally edited. As narrow G2d operations, a loaded
workbook may rename a sheet, update selected existing chart-series category/value
`<c:f>` elements, and update an existing worksheet-backed Pivot source's
`worksheetSource@sheet` or A1 `ref`. Row or column structural edits, chart
creation, general object editing, cache regeneration/recalculation, and
unparseable object XML remain fail-closed. Existing Drawing text runs are a
bounded exception and may be updated by zero-based run index. The browser
Playground additionally creates a limited bar/line chart projection with
optional category/value axis titles; this is not a general Chart XML editor.
