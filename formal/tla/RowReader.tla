------------------------------ MODULE RowReader ------------------------------
(* Model of the thread pipeline of RowReader (src/reader/rows.rs): a worker  *)
(* cuts the sheet into batches, up to two scanner threads scan them, and the *)
(* caller receives them. The first batch goes straight to the caller; later  *)
(* events go to the scanners in turn, and a token passed between two         *)
(* scanners keeps them in order. The caller may close the reader any time.   *)
EXTENDS Naturals, Sequences

CONSTANTS Batches,       \* batches of rows in the sheet
          Scanners,      \* 0, 1 or 2
          CanPanic,      \* a scan may panic
          UseTurn,       \* TRUE: two scanners take turns to send
          TurnCloses     \* TRUE: a scanner that ends closes its turn channel

Ids == 1..Scanners
Done == Batches + 1
Failed == Batches + 2

VARIABLES next,          \* next event the worker sends (Done is the last)
          worker,        \* "run" or "ended"
          inbox,         \* each scanner's channel, capacity 1
          pc,            \* "recv", "turn", "send", "pass" or "ended"
          held,          \* the event a scanner holds, 0 when none
          token,         \* scanner i may send (its turn channel has a value)
          closed,        \* nothing more will arrive on i's turn channel
          out,           \* the channel to the caller, capacity 2
          open,          \* the caller still holds the receiver
          got            \* events the caller has received

vars == <<next, worker, inbox, pc, held, token, closed, out, open, got>>

Init == /\ next = 1 /\ worker = "run"
        /\ inbox = [i \in Ids |-> <<>>] /\ pc = [i \in Ids |-> "recv"]
        /\ held = [i \in Ids |-> 0]
        /\ token = [i \in Ids |-> i = 1] /\ closed = [i \in Ids |-> FALSE]
        /\ out = <<>> /\ open = TRUE /\ got = <<>>

Terminal(e) == e = Done \/ e = Failed

(* The worker's send: to the caller, or to the scanners in turn. A send to a *)
(* channel nobody reads any more ends it.                                    *)
Direct == next = 1 \/ Scanners = 0
Dest == ((next - 2) % Scanners) + 1

WorkerSend ==
    /\ worker = "run"
    /\ IF Direct
          THEN IF open
                  THEN /\ Len(out) < 2
                       /\ out' = Append(out, next)
                       /\ UNCHANGED inbox
                       /\ next' = next + 1
                       /\ worker' = IF next = Done THEN "ended" ELSE "run"
                  ELSE /\ worker' = "ended" /\ UNCHANGED <<out, inbox, next>>
          ELSE IF pc[Dest] # "ended"
                  THEN /\ Len(inbox[Dest]) < 1
                       /\ inbox' = [inbox EXCEPT ![Dest] = Append(@, next)]
                       /\ UNCHANGED out
                       /\ next' = next + 1
                       /\ worker' = IF next = Done THEN "ended" ELSE "run"
                  ELSE /\ worker' = "ended" /\ UNCHANGED <<out, inbox, next>>
    /\ UNCHANGED <<pc, held, token, closed, open, got>>

Turns == UseTurn /\ Scanners = 2
Other(i) == 3 - i

(* The scanner's thread returns: its ends of the channels are dropped.       *)
End(i) == /\ pc' = [pc EXCEPT ![i] = "ended"]
          /\ held' = [held EXCEPT ![i] = 0]
          /\ inbox' = [inbox EXCEPT ![i] = <<>>]
          /\ closed' = IF Turns /\ TurnCloses
                          THEN [closed EXCEPT ![Other(i)] = TRUE] ELSE closed

Receive(i) ==
    /\ pc[i] = "recv"
    /\ \/ /\ inbox[i] # <<>>
          /\ \E e \in {Head(inbox[i])} \cup
                       (IF CanPanic /\ Head(inbox[i]) <= Batches THEN {Failed} ELSE {}) :
                held' = [held EXCEPT ![i] = e]
          /\ inbox' = [inbox EXCEPT ![i] = Tail(@)]
          /\ pc' = [pc EXCEPT ![i] = IF Turns THEN "turn" ELSE "send"]
          /\ UNCHANGED closed
       \/ /\ inbox[i] = <<>> /\ worker = "ended"
          /\ End(i)
    /\ UNCHANGED <<next, worker, token, out, open, got>>

AwaitTurn(i) ==
    /\ pc[i] = "turn"
    /\ \/ /\ token[i]
          /\ token' = [token EXCEPT ![i] = FALSE]
          /\ pc' = [pc EXCEPT ![i] = "send"]
          /\ UNCHANGED <<held, inbox, closed>>
       \/ /\ ~token[i] /\ closed[i]
          /\ End(i) /\ UNCHANGED token
    /\ UNCHANGED <<next, worker, out, open, got>>

ScannerSend(i) ==
    /\ pc[i] = "send"
    /\ \/ /\ open /\ Len(out) < 2
          /\ out' = Append(out, held[i])
          /\ IF Terminal(held[i])
                THEN End(i)
                ELSE /\ pc' = [pc EXCEPT ![i] = IF Turns THEN "pass" ELSE "recv"]
                     /\ UNCHANGED <<held, inbox, closed>>
       \/ /\ ~open /\ End(i) /\ UNCHANGED out
    /\ UNCHANGED <<next, worker, token, open, got>>

Pass(i) ==
    /\ pc[i] = "pass"
    /\ IF pc[Other(i)] # "ended"
          THEN /\ token' = [token EXCEPT ![Other(i)] = TRUE]
               /\ pc' = [pc EXCEPT ![i] = "recv"]
               /\ UNCHANGED <<held, inbox, closed>>
          ELSE End(i) /\ UNCHANGED token
    /\ UNCHANGED <<next, worker, out, open, got>>

CallerReceive ==
    /\ open /\ out # <<>>
    /\ got' = Append(got, Head(out))
    /\ IF Terminal(Head(out))
          THEN open' = FALSE /\ out' = <<>>
          ELSE out' = Tail(out) /\ UNCHANGED open
    /\ UNCHANGED <<next, worker, inbox, pc, held, token, closed>>

Close == /\ open /\ open' = FALSE /\ out' = <<>>
         /\ UNCHANGED <<next, worker, inbox, pc, held, token, closed, got>>

Scan(i) == Receive(i) \/ AwaitTurn(i) \/ ScannerSend(i) \/ Pass(i)

Next == WorkerSend \/ CallerReceive \/ Close \/ \E i \in Ids : Scan(i)

(* Closing is the caller's choice, so it gets no fairness.                   *)
Spec == Init /\ [][Next]_vars
        /\ WF_vars(WorkerSend) /\ WF_vars(CallerReceive)
        /\ \A i \in Ids : WF_vars(Scan(i))

(* Batches arrive in order with none missing; only the last event may be a   *)
(* failure, and Done comes after every batch.                                *)
InOrder == \A k \in 1..Len(got) :
              \/ got[k] = k
              \/ k = Len(got) /\ got[k] = Failed

(* Every thread ends, whether the caller reads to the end or closes early.   *)
NoThreadLeft == <>(worker = "ended" /\ \A i \in Ids : pc[i] = "ended")
=============================================================================
