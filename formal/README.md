# Formal models

Models of small parts of elixcee where a mistake loses or damages data.
They are development tools only and are not part of any package.

## Lean 4 (`lean/`)

| File | Code | Proves |
|---|---|---|
| `Shift.lean` | `src/formula/rewrite.rs` | Inserting and deleting lines keeps surviving cells in order, nothing passes the end of the sheet, deleting an insert restores every reference, and a range covers exactly its surviving cells. |
| `XString.lean` | `src/xml_util.rs`, `src/reader/sheet.rs` | Any text written with `_xHHHH_` escapes reads back unchanged. |
| `Rect.lean` | `src/vm/range_rules.rs` | Cutting rectangles out of a range leaves exactly the other cells, none twice. |
| `Date.lean` | `serial_to_ymd` (`crates/elixcee-types`), `date_to_serial` (`src/formula/eval/reference.rs`) | Every serial number from 1 reads as a real date (60 as Excel's 1900-02-29) and converts back to itself. |

```sh
cd formal/lean
lean Shift.lean                                            # check the proofs
lean --run Shift.lean > ../../src/formula/shift_table.tsv  # expected values
lean --run XString.lean > ../../src/xstring_table.tsv
lean --run Rect.lean > ../../src/vm/rect_table.tsv
lean --run Date.lean > ../../src/formula/date_table.tsv
```

The proofs are about the models. A Rust test for each
(`..._matches_the_lean_model`) compares the code with the table, so it needs
no Lean. None of the files uses `sorry` or adds an axiom.

## TLA+ (`tla/`)

| Spec | Code | Checks |
|---|---|---|
| `EditHistory.tla` | `src/vm/history.rs` | Abort restores the workbook and both history stacks; redo reverses undo. |
| `ParallelZip.tla` | `src/zip_out.rs` | A save reported as written has every chunk; a save never hangs, even if a compression thread panics. |
| `SafeSave.tla` | `src/save.rs` | A failure or power loss leaves the destination as it was or complete. |
| `RowReader.tla` | `src/reader/rows.rs` | Batches reach the caller in order with none missing, and every thread ends, also when the caller closes early. |
| `Recalc.tla` | `src/vm/sheet_api.rs`, `src/vm/recalc.rs` | A sheet not marked for recalculation shows current results, also after a canceled recalculation. |
| `RangeCache.tla` | `src/formula/eval/range_cache.rs` | A range result shared between formulas always equals a fresh one, whatever was written since. |
| `Checkpoint.tla` | `crates/elixcee-mcp/src/safety.rs` | A checkpoint never changes once taken, so rollback restores that state, any number of times. |
| `ChangeLog.tla` | `src/cell_map.rs`, `WorkbookPlan::follow` | A change log that can be replayed names every changed cell. The Rust test `a_change_log_that_answers_has_every_changed_cell` checks the same on the real map. |

Run with [TLC](https://github.com/tlaplus/tlaplus/releases) (`tla2tools.jar`):

```sh
cd formal/tla
java -cp tla2tools.jar tlc2.TLC -config EditHistory.cfg EditHistory.tla
java -cp tla2tools.jar tlc2.TLC -config ParallelZip.cfg ParallelZip.tla
java -cp tla2tools.jar tlc2.TLC -config SafeSave.cfg SafeSave.tla
java -cp tla2tools.jar tlc2.TLC -config ChangeLog.cfg ChangeLog.tla
java -cp tla2tools.jar tlc2.TLC -config RowReader.cfg RowReader.tla
java -cp tla2tools.jar tlc2.TLC -config Recalc.cfg Recalc.tla
java -cp tla2tools.jar tlc2.TLC -config RangeCache.cfg RangeCache.tla
java -cp tla2tools.jar tlc2.TLC -config Checkpoint.cfg Checkpoint.tla
```

Each spec keeps a switch for the behaviour before its fix, to show that the
check can fail: set `UndoInTxn = TRUE` (EditHistory), or `CatchPanic`,
`Atomic`, `SyncFirst`, `StopOnBulk`, `StopWhenFull`, `UseTurn`, `TurnCloses`,
`KeepPending`, `DropPlan`, `Invalidate` or `CopyOnRestore = FALSE` in the `.cfg`.

## Kani (Rust proofs)

Proofs that run on the code itself, in `#[cfg(kani)] mod proofs` next to it.

| Code | Proves |
|---|---|
| `VbaArray::linear_index_for` | A 2-D subscript (up to 5 by 5 elements) is accepted exactly when it is inside the bounds, stays inside the storage, and no two subscripts share an element. |
| `currency_scaled_op` | Currency `+` and `-` are exact or overflow, for every pair; `*` rounds the exact product to four places, ties to even, for factors up to +-3.2767. |
| `scale_currency_float` | Converting any Double to Currency neither panics nor wraps. |
| `coerce_to_scalar_type` | Assigning a whole number or a Double to `Byte`, `Integer` or `Long` keeps or rounds it (ties to even) or overflows; it never wraps. |

```sh
cargo install --locked kani-verifier && cargo kani setup
cargo kani -p elixcee-types
cargo kani -p elixcee-vba
```

CI runs them (and the models) when a proven file or a model changes.

A model is not the code. When the modelled code changes, update the spec.
