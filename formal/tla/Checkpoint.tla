------------------------------ MODULE Checkpoint ------------------------------
(* Model of the MCP server's checkpoints and rollback                       *)
(* (crates/elixcee-mcp/src/safety.rs). A checkpoint copies the workbook and *)
(* its pivot extras; edits change the workbook only; rollback makes the     *)
(* workbook a copy of the checkpoint, which stays as it was for the next    *)
(* rollback.                                                                *)
EXTENDS Naturals, FiniteSets

CONSTANTS Names,        \* checkpoint names
          MaxState,     \* edits count up to this
          MaxHeld,      \* most checkpoints kept
          CopyOnRestore \* TRUE: rollback forks; FALSE: it hands out the saved copy

VARIABLES book,         \* the workbook, as <<cells version, extras version>>
          saved,        \* name -> what was saved, or None
          taken,        \* ghost: name -> the state when it was taken
          live          \* the name whose saved copy `book` aliases, or None

vars == <<book, saved, taken, live>>

None == <<>>

Init == /\ book = <<0, 0>>
        /\ saved = [n \in Names |-> None]
        /\ taken = [n \in Names |-> None]
        /\ live = None

Held == {n \in Names : saved[n] # None}

Take(n) == /\ saved[n] = None /\ Cardinality(Held) < MaxHeld
           /\ saved' = [saved EXCEPT ![n] = book]
           /\ taken' = [taken EXCEPT ![n] = book]
           /\ UNCHANGED <<book, live>>

(* An edit changes the cells, or the extras (a pivot table added). *)
Edit(i) == /\ book[i] < MaxState
           /\ book' = [book EXCEPT ![i] = @ + 1]
           /\ saved' = IF live = None THEN saved
                       ELSE [saved EXCEPT ![live] = book']
           /\ UNCHANGED <<taken, live>>

Rollback(n) == /\ saved[n] # None
               /\ book' = saved[n]
               /\ live' = IF CopyOnRestore THEN None ELSE n
               /\ UNCHANGED <<saved, taken>>

Next == \/ \E n \in Names : Take(n) \/ Rollback(n)
        \/ \E i \in {1, 2} : Edit(i)

Spec == Init /\ [][Next]_vars

(* A checkpoint never changes once taken, so rollback restores that state. *)
CheckpointsAreStable == \A n \in Held : saved[n] = taken[n]
=============================================================================
