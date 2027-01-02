------------------------------ MODULE RangeCache ------------------------------
(* Model of the results shared between the formulas of one recalculation     *)
(* (src/formula/eval/range_cache.rs): a range asked for a second time is     *)
(* cached, and every write drops the entries whose range covers the cell     *)
(* (note_write). A cached result must always equal one computed now.         *)
EXTENDS Naturals, FiniteSets

CONSTANTS Cells,       \* the cells of the sheet
          Areas,       \* the ranges formulas read, as sets of cells
          MaxValue,
          Invalidate   \* TRUE: a write drops the entries covering the cell

VARIABLES value,       \* what each cell holds
          seen,        \* areas asked for once or more
          entries      \* cached sums, as a set of <<area, sum>>

vars == <<value, seen, entries>>

RECURSIVE Sum(_)
Sum(S) == IF S = {} THEN 0
          ELSE LET c == CHOOSE c \in S : TRUE IN value[c] + Sum(S \ {c})

Init == /\ value = [c \in Cells |-> 0]
        /\ seen = {} /\ entries = {}

Cached(a) == \E e \in entries : e[1] = a

(* A formula reads a range. Only a second request builds an entry. *)
Read(a) == /\ ~Cached(a)
           /\ IF a \in seen
              THEN entries' = entries \cup {<<a, Sum(a)>>}
              ELSE UNCHANGED entries
           /\ seen' = seen \cup {a}
           /\ UNCHANGED value

(* A formula's result is written to its cell. *)
Write(c, v) == /\ value' = [value EXCEPT ![c] = v]
               /\ entries' = IF Invalidate
                             THEN {e \in entries : c \notin e[1]}
                             ELSE entries
               /\ UNCHANGED seen

Next == \/ \E a \in Areas : Read(a)
        \/ \E c \in Cells, v \in 0..MaxValue : Write(c, v)

Spec == Init /\ [][Next]_vars

NoStaleEntry == \A e \in entries :
    LET RECURSIVE S(_)
        S(X) == IF X = {} THEN 0
                ELSE LET c == CHOOSE c \in X : TRUE IN value[c] + S(X \ {c})
    IN e[2] = S(e[1])
=============================================================================
