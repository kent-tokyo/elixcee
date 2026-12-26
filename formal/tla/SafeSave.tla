------------------------------ MODULE SafeSave ------------------------------
(* Model of how elixcee replaces an output file: write_output_atomically in  *)
(* src/save.rs, used by workbook save, `repair` and delimited export.        *)
(* The write can fail, or the machine can lose power, between any two steps. *)
EXTENDS Naturals

CONSTANTS Chunks,     \* writes needed for the whole file
          Existed,    \* the destination held a file before
          Atomic,     \* FALSE models writing into the destination directly
          SyncFirst   \* FALSE models renaming before the data is on disk

VARIABLES dest,       \* "absent", "old", "partial" or "new", as programs see it
          temp,       \* chunks in the temporary file
          count,      \* chunks written
          synced,     \* the data is on disk
          state       \* "start", "writing", "done", "failed" or "crashed"

vars == <<dest, temp, count, synced, state>>

Before == IF Existed THEN "old" ELSE "absent"

Init == /\ dest = Before /\ temp = 0 /\ count = 0
        /\ synced = FALSE /\ state = "start"

(* A direct write truncates the destination as it opens it. *)
Open == /\ state = "start"
        /\ state' = "writing"
        /\ dest' = IF Atomic THEN dest ELSE "partial"
        /\ UNCHANGED <<temp, count, synced>>

Write == /\ state = "writing" /\ count < Chunks
         /\ count' = count + 1
         /\ IF Atomic
               THEN temp' = temp + 1 /\ UNCHANGED dest
               ELSE /\ UNCHANGED temp
                    /\ dest' = IF count + 1 = Chunks THEN "new" ELSE "partial"
         /\ UNCHANGED <<synced, state>>

Sync == /\ state = "writing" /\ count = Chunks /\ ~synced /\ SyncFirst
        /\ synced' = TRUE
        /\ UNCHANGED <<dest, temp, count, state>>

Publish == /\ state = "writing" /\ count = Chunks /\ (synced \/ ~SyncFirst)
           /\ dest' = IF Atomic THEN "new" ELSE dest
           /\ state' = "done"
           /\ UNCHANGED <<temp, count, synced>>

(* An error: the temporary file is removed. *)
Fail == /\ state = "writing"
        /\ state' = "failed"
        /\ temp' = 0
        /\ UNCHANGED <<dest, count, synced>>

(* Power loss: what was not synced may be gone. A temporary file may remain. *)
Crash == /\ state \in {"writing", "done"}
         /\ state' = "crashed"
         /\ dest' = IF dest = "new" /\ ~synced THEN "partial" ELSE dest
         /\ UNCHANGED <<temp, count, synced>>

Next == Open \/ Write \/ Sync \/ Publish \/ Fail \/ Crash

Spec == Init /\ [][Next]_vars

(* The destination is as it was, or holds the whole new file. *)
NeverPartial == dest \in {Before, "new"}

(* Success means the new file is there. *)
DoneMeansNew == state = "done" => dest = "new"
=============================================================================
