------------------------------- MODULE Recalc -------------------------------
(* Model of the recalculation a macro read triggers:                        *)
(* refresh_formulas_for_read (src/vm/sheet_api.rs) takes the pending sheets *)
(* and recalculates them one by one, and recalculate_all (src/vm/recalc.rs) *)
(* takes a sheet's dependency plan and dirty cells, evaluates, and puts the *)
(* plan back only on success. A recalculation can be canceled at any step.  *)
(* Each sheet holds one input and the formula chain f1 = input, f2 = f1.    *)
EXTENDS Naturals, FiniteSets

CONSTANTS Sheets,
          MaxInput,       \* inputs count up to this
          KeepPending,    \* TRUE: a cancel marks unfinished sheets pending again
          DropPlan        \* TRUE: a failed recalculation does not keep the plan

VARIABLES input, f1, f2,
          plan,           \* sheets with a dependency plan
          dirty,          \* sheets whose input the plan has yet to apply
          pending,        \* recalc_pending
          todo,           \* sheets taken from pending, not yet finished
          current,        \* the sheet being recalculated, or None
          step,           \* formulas evaluated on it so far
          hadPlan         \* whether `current` was recalculating from a plan

vars == <<input, f1, f2, plan, dirty, pending, todo, current, step, hadPlan>>

None == "none"

Init == /\ input = [s \in Sheets |-> 0]
        /\ f1 = [s \in Sheets |-> 0] /\ f2 = [s \in Sheets |-> 0]
        /\ plan = {} /\ dirty = {} /\ pending = {} /\ todo = {}
        /\ current = None /\ step = 0 /\ hadPlan = FALSE

Idle == current = None /\ todo = {}

(* A value write between reads keeps the plan and marks the input dirty, or *)
(* drops the plan (track_value_edit).                                       *)
Edit(s) == /\ Idle /\ input[s] < MaxInput
           /\ input' = [input EXCEPT ![s] = @ + 1]
           /\ pending' = pending \cup {s}
           /\ \/ s \in plan /\ dirty' = dirty \cup {s} /\ UNCHANGED plan
              \/ plan' = plan \ {s} /\ dirty' = dirty \ {s}
           /\ UNCHANGED <<f1, f2, todo, current, step, hadPlan>>

Drain == /\ Idle /\ pending # {}
         /\ todo' = pending /\ pending' = {}
         /\ UNCHANGED <<input, f1, f2, plan, dirty, current, step, hadPlan>>

(* Take the sheet's plan and dirty cells. A plan with nothing dirty has     *)
(* nothing to do.                                                           *)
Start(s) == /\ current = None /\ s \in todo
            /\ IF s \in plan /\ s \notin dirty
                  THEN /\ todo' = todo \ {s}
                       /\ UNCHANGED <<plan, dirty, current, step, hadPlan>>
                  ELSE /\ current' = s /\ step' = 0
                       /\ hadPlan' = (s \in plan)
                       /\ plan' = plan \ {s} /\ dirty' = dirty \ {s}
                       /\ UNCHANGED todo
            /\ UNCHANGED <<input, f1, f2, pending>>

Evaluate == /\ current # None
            /\ \/ /\ step = 0
                  /\ f1' = [f1 EXCEPT ![current] = input[current]]
                  /\ step' = 1
                  /\ UNCHANGED <<f2, plan, todo, current>>
               \/ /\ step = 1
                  /\ f2' = [f2 EXCEPT ![current] = f1[current]]
                  /\ plan' = plan \cup {current}
                  /\ todo' = todo \ {current}
                  /\ current' = None /\ step' = 0
                  /\ UNCHANGED f1
            /\ UNCHANGED <<input, dirty, pending, hadPlan>>

Cancel == /\ ~Idle
          /\ pending' = IF KeepPending THEN pending \cup todo ELSE pending
          /\ plan' = IF current # None /\ hadPlan /\ ~DropPlan
                        THEN plan \cup {current} ELSE plan
          /\ todo' = {} /\ current' = None /\ step' = 0
          /\ UNCHANGED <<input, f1, f2, dirty, hadPlan>>

Next == \/ Drain \/ Evaluate \/ Cancel
        \/ \E s \in Sheets : Edit(s) \/ Start(s)

Spec == Init /\ [][Next]_vars

(* A sheet not marked for recalculation shows the results of its inputs. *)
NoStaleResult == Idle => \A s \in Sheets \ pending : f2[s] = input[s]
=============================================================================
