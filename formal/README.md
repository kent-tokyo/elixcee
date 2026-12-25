# Formal models

Models of small parts of elixcee where a mistake loses or damages data.
They are development tools only and are not part of any package.

## Lean 4 (`lean/`)

`Shift.lean` models how row and column numbers move when lines are inserted
or deleted (`src/formula/rewrite.rs`) and proves that surviving cells keep
their order, nothing passes the end of the sheet, deleting an insert restores
every reference, and a range covers exactly its surviving cells.

```sh
cd formal/lean
lean Shift.lean                                            # check the proofs
lean --run Shift.lean > ../../src/formula/shift_table.tsv  # expected values
```

The proofs are about the model. The Rust test
`shifting_matches_the_lean_model` compares the code with the table, so it
needs no Lean.

## TLA+ (`tla/`)

| Spec | Code | Checks |
|---|---|---|
| `EditHistory.tla` | `src/vm/history.rs` | Abort restores the workbook and both history stacks; redo reverses undo. |
| `ParallelZip.tla` | `src/zip_out.rs` | A save reported as written has every chunk; a save never hangs, even if a compression thread panics. |

Run with [TLC](https://github.com/tlaplus/tlaplus/releases) (`tla2tools.jar`):

```sh
cd formal/tla
java -cp tla2tools.jar tlc2.TLC -config EditHistory.cfg EditHistory.tla
java -cp tla2tools.jar tlc2.TLC -config ParallelZip.cfg ParallelZip.tla
```

Each spec keeps a switch for the behaviour before its fix, to show that the
check can fail: set `UndoInTxn = TRUE` or `CatchPanic = FALSE` in the `.cfg`.

A model is not the code. When the modelled code changes, update the spec.
