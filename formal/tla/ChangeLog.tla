------------------------------ MODULE ChangeLog -----------------------------
(* Model of CellMap's change log (src/cell_map.rs) and the reader that keeps *)
(* its own copy of the cells to recalculate only what changed                *)
(* (WorkbookPlan::follow in src/formula/workbook.rs).                        *)
EXTENDS Naturals, Sequences, FiniteSets

CONSTANTS Cells, Values,
          Limit,          \* LOG_LIMIT
          Logins,         \* bound on start_log calls, to keep the model finite
          StopOnBulk,     \* FALSE models a bulk change that leaves the log on
          StopWhenFull    \* FALSE models a full log that just drops entries

VARIABLES map,      \* the sheet's cells
          token,    \* log in progress, 0 when none
          log,      \* cells noted since start_log
          next,     \* next token
          copy,     \* the reader's copy
          held      \* the reader's token, 0 when it has no copy

vars == <<map, token, log, next, copy, held>>

Init == /\ map \in [Cells -> Values]
        /\ token = 0 /\ log = {} /\ next = 1
        /\ copy = map /\ held = 0

(* The reader takes a full copy and starts following. *)
Watch == /\ next <= Logins
         /\ token' = next /\ held' = next /\ next' = next + 1
         /\ log' = {} /\ copy' = map
         /\ UNCHANGED map

(* insert, remove, get_mut, replace_run: note the cell, then change it. *)
Change(c, v) ==
    /\ map' = [map EXCEPT ![c] = v]
    /\ IF token = 0 THEN UNCHANGED <<token, log>>
       ELSE IF Cardinality(log) < Limit \/ c \in log
            THEN log' = log \cup {c} /\ UNCHANGED token
            ELSE IF StopWhenFull
                 THEN token' = 0 /\ log' = {}
                 ELSE UNCHANGED <<token, log>>
    /\ UNCHANGED <<next, copy, held>>

(* Row insert and delete, retain, bulk load: anything may have changed. *)
Bulk == /\ map' \in [Cells -> Values]
        /\ IF StopOnBulk THEN token' = 0 /\ log' = {}
                         ELSE UNCHANGED <<token, log>>
        /\ UNCHANGED <<next, copy, held>>

Known == held # 0 /\ held = token

(* follow: replay the noted cells onto the copy. *)
Follow == /\ Known
          /\ copy' = [c \in Cells |-> IF c \in log THEN map[c] ELSE copy[c]]
          /\ log' = {}
          /\ UNCHANGED <<map, token, next, held>>

Next == \/ Watch \/ Bulk \/ Follow
        \/ \E c \in Cells, v \in Values : Change(c, v)

Spec == Init /\ [][Next]_vars

(* Whenever the log is usable, every cell that differs from the copy is in it, *)
(* so following leaves the copy equal to the map.                             *)
Complete == Known => \A c \in Cells : c \notin log => copy[c] = map[c]
=============================================================================
