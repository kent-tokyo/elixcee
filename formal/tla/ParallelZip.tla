---------------------------- MODULE ParallelZip ----------------------------
(* Model of ParallelEntry in src/zip_out.rs: one producer, Workers deflate   *)
(* threads and one writer thread that appends chunks in order.               *)
EXTENDS Naturals, Sequences, FiniteSets

CONSTANTS Workers,       \* set of worker threads
          Chunks,        \* number of chunks in the entry
          CanPanic,      \* a worker may panic while compressing
          CatchPanic     \* TRUE: the panic is sent to the writer as an error

MaxInFlight == Cardinality(Workers) * 3

VARIABLES sent,      \* chunks handed to the job channel so far
          jobs,      \* job channel
          holding,   \* chunk each worker compresses, 0 when idle
          dead,      \* workers that exited by panicking
          done,      \* done channel: set of <<index, ok>>
          pending,   \* writer's reorder buffer
          written,   \* chunks appended, always 1..written
          returned,  \* buffers on their way back to the producer
          inFlight,  \* producer's count
          writer,    \* "run", "ok" or "failed"
          result     \* "none", "ok" or "error"

vars == <<sent, jobs, holding, dead, done, pending, written, returned,
          inFlight, writer, result>>

Init == /\ sent = 0 /\ jobs = <<>> /\ holding = [w \in Workers |-> 0]
        /\ dead = {} /\ done = {} /\ pending = {} /\ written = 0
        /\ returned = 0 /\ inFlight = 0 /\ writer = "run" /\ result = "none"

Alive == Workers \ dead

(* Producer: take back a buffer, or queue the next chunk. *)
Reclaim == /\ result = "none" /\ returned > 0
           /\ returned' = returned - 1
           /\ inFlight' = inFlight - 1
           /\ UNCHANGED <<sent, jobs, holding, dead, done, pending, written, writer, result>>

Send == /\ result = "none" /\ sent < Chunks
        /\ inFlight < MaxInFlight
        /\ Len(jobs) < Cardinality(Workers)   \* sync_channel(threads)
        /\ Alive # {}
        /\ jobs' = Append(jobs, sent + 1)
        /\ sent' = sent + 1
        /\ inFlight' = inFlight + 1
        /\ UNCHANGED <<holding, dead, done, pending, written, returned, writer, result>>

(* The producer sees an error once the writer or every worker is gone. *)
SendFails == /\ result = "none" /\ sent < Chunks
             /\ \/ Alive = {}
                \/ writer = "failed" /\ returned = 0 /\ inFlight >= MaxInFlight
             /\ result' = "error"
             /\ UNCHANGED <<sent, jobs, holding, dead, done, pending, written, returned, inFlight, writer>>

Take(w) == /\ w \in Alive /\ holding[w] = 0 /\ jobs # <<>>
           /\ holding' = [holding EXCEPT ![w] = Head(jobs)]
           /\ jobs' = Tail(jobs)
           /\ UNCHANGED <<sent, dead, done, pending, written, returned, inFlight, writer, result>>

Compress(w) == /\ holding[w] # 0
               /\ done' = done \cup {<<holding[w], TRUE>>}
               /\ holding' = [holding EXCEPT ![w] = 0]
               /\ UNCHANGED <<sent, jobs, dead, pending, written, returned, inFlight, writer, result>>

Panic(w) == /\ CanPanic /\ holding[w] # 0
            /\ holding' = [holding EXCEPT ![w] = 0]
            /\ IF CatchPanic
                  THEN /\ done' = done \cup {<<holding[w], FALSE>>}
                       /\ UNCHANGED dead
                  ELSE /\ dead' = dead \cup {w}
                       /\ UNCHANGED done
            /\ UNCHANGED <<sent, jobs, pending, written, returned, inFlight, writer, result>>

Receive == /\ writer = "run" /\ done # {}
           /\ \E m \in done :
                 /\ done' = done \ {m}
                 /\ IF m[2]
                       THEN pending' = pending \cup {m[1]} /\ UNCHANGED writer
                       ELSE writer' = "failed" /\ UNCHANGED pending
           /\ UNCHANGED <<sent, jobs, holding, dead, written, returned, inFlight, result>>

Append_ == /\ writer = "run" /\ (written + 1) \in pending
           /\ pending' = pending \ {written + 1}
           /\ written' = written + 1
           /\ returned' = returned + 1
           /\ UNCHANGED <<sent, jobs, holding, dead, done, inFlight, writer, result>>

(* finish(): close the job channel, join the workers, then join the writer.  *)
(* The writer's loop ends when every worker has dropped its done sender.     *)
Finish == /\ result = "none" /\ sent = Chunks
          /\ jobs = <<>>
          /\ \A w \in Alive : holding[w] = 0
          /\ done = {} \/ writer = "failed"
          /\ writer = "failed" \/ ~((written + 1) \in pending)
          /\ result' = IF writer = "failed" \/ pending # {} THEN "error"
                       ELSE IF CatchPanic /\ written # sent THEN "error"
                       ELSE "ok"
          /\ UNCHANGED <<sent, jobs, holding, dead, done, pending, written, returned, inFlight, writer>>

Next == \/ Reclaim \/ Send \/ SendFails \/ Receive \/ Append_ \/ Finish
        \/ \E w \in Workers : Take(w) \/ Compress(w) \/ Panic(w)

Fairness == /\ WF_vars(Reclaim) /\ WF_vars(Send) /\ WF_vars(SendFails)
            /\ WF_vars(Receive) /\ WF_vars(Append_) /\ WF_vars(Finish)
            /\ \A w \in Workers : WF_vars(Take(w)) /\ WF_vars(Compress(w))

Spec == Init /\ [][Next]_vars /\ Fairness

(* An entry reported as written holds every chunk. *)
NoTruncatedSuccess == result = "ok" => written = Chunks

(* The producer is never left waiting for ever. *)
Terminates == <>(result # "none")
=============================================================================
