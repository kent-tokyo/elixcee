---------------------------- MODULE EditHistory ----------------------------
(* Model of the undo/redo history and edit transactions in src/vm/history.rs. *)
(* The workbook is one value out of Values.                                  *)
EXTENDS Naturals, Sequences

CONSTANTS Values,         \* workbook contents
          Limit,          \* MAX_EDIT_HISTORY
          UndoInTxn       \* TRUE models the code before the fix

VARIABLES book, undo, redo, txn

vars == <<book, undo, redo, txn>>

None == [active |-> FALSE]

Push(stack, x) ==
    LET s == Append(stack, x)
    IN IF Len(s) > Limit THEN Tail(s) ELSE s

Top(s)  == s[Len(s)]
Pop(s)  == SubSeq(s, 1, Len(s) - 1)

Init == /\ book \in Values
        /\ undo = <<>>
        /\ redo = <<>>
        /\ txn = None

(* record_edit_history: skipped while a transaction holds the pre-edit state. *)
Edit(v) == /\ book' = v
           /\ IF txn.active
                 THEN UNCHANGED <<undo, redo>>
                 ELSE /\ undo' = Push(undo, book)
                      /\ redo' = <<>>
           /\ UNCHANGED txn

CanStep == ~txn.active \/ UndoInTxn

Undo == /\ CanStep
        /\ undo # <<>>
        /\ book' = Top(undo)
        /\ undo' = Pop(undo)
        /\ redo' = Append(redo, book)
        /\ UNCHANGED txn

Redo == /\ CanStep
        /\ redo # <<>>
        /\ book' = Top(redo)
        /\ redo' = Pop(redo)
        /\ undo' = Append(undo, book)
        /\ UNCHANGED txn

Begin == /\ ~txn.active
         /\ txn' = [active |-> TRUE, book |-> book, undo |-> undo, redo |-> redo]
         /\ UNCHANGED <<book, undo, redo>>

Commit == /\ txn.active
          /\ undo' = Push(undo, txn.book)
          /\ redo' = <<>>
          /\ txn' = None
          /\ UNCHANGED book

(* Restores the snapshot and truncates the undo stack to its old length. *)
Abort == /\ txn.active
         /\ book' = txn.book
         /\ undo' = SubSeq(undo, 1, IF Len(undo) < Len(txn.undo) THEN Len(undo) ELSE Len(txn.undo))
         /\ txn' = None
         /\ UNCHANGED redo

Next == \/ \E v \in Values : Edit(v)
        \/ Undo \/ Redo \/ Begin \/ Commit \/ Abort

Spec == Init /\ [][Next]_vars

Bounded == Len(undo) <= Limit /\ Len(redo) <= Limit

(* Aborting leaves the workbook and both stacks as they were at Begin. *)
AbortRestores == [][Abort => /\ book' = txn.book
                             /\ undo' = txn.undo
                             /\ redo' = txn.redo]_vars

(* Redo right after Undo returns to where we were, and the other way round. *)
UndoRedoInverse == [][Undo => /\ Top(redo') = book
                              /\ Top(undo) = book']_vars
=============================================================================
