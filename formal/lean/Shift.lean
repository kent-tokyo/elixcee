/-!
Model of the reference shifting arithmetic in `src/formula/rewrite.rs`
(`shift_cell_coord`, `shift_bound_low`, `shift_bound_high`): what a row or
column number becomes when lines are inserted or deleted.

Rows and columns count from 1. `limit` is the last one on the sheet.
-/

inductive Edit where
  | insert (at_ count limit : Nat)
  | delete (at_ count : Nat)

/-- One cell reference. `none` is `#REF!`. -/
def shiftCell (idx : Nat) : Edit → Option Nat
  | .insert at_ count limit =>
    if at_ ≤ idx then
      if idx + count ≤ limit then some (idx + count) else none
    else some idx
  | .delete at_ count =>
    if at_ ≤ idx then
      if idx < at_ + count then none else some (idx - count)
    else some idx

/-- The first line of a range. -/
def shiftLow (idx : Nat) : Edit → Nat
  | .insert at_ count _ => if at_ ≤ idx then idx + count else idx
  | .delete at_ count =>
    if idx < at_ then idx else if idx < at_ + count then at_ else idx - count

/-- The last line of a range. Below `shiftLow` the range is `#REF!`. -/
def shiftHigh (idx : Nat) : Edit → Nat
  | .insert at_ count limit => if at_ ≤ idx then min (idx + count) limit else idx
  | .delete at_ count =>
    if idx < at_ then idx else if idx < at_ + count then at_ - 1 else idx - count

/-- Surviving cells keep their order, so no two references can merge. -/
theorem shiftCell_strictMono (e : Edit) {i j i' j' : Nat}
    (h : i < j) (hi : shiftCell i e = some i') (hj : shiftCell j e = some j') :
    i' < j' := by
  cases e <;> simp only [shiftCell] at hi hj <;>
    repeat' split at hi
  all_goals repeat' split at hj
  all_goals simp_all
  all_goals omega

/-- An insert never produces a line past the end of the sheet. -/
theorem shiftCell_insert_le_limit {idx at_ count limit r : Nat}
    (hidx : idx ≤ limit) (h : shiftCell idx (.insert at_ count limit) = some r) :
    r ≤ limit := by
  simp only [shiftCell] at h
  repeat' split at h
  all_goals simp_all
  all_goals omega

/-- Deleting what was just inserted gives every reference back. -/
theorem delete_insert_cancel {idx at_ count limit r : Nat}
    (h : shiftCell idx (.insert at_ count limit) = some r) :
    shiftCell r (.delete at_ count) = some idx := by
  simp only [shiftCell] at h ⊢
  by_cases hat : at_ ≤ idx
  · rw [if_pos hat] at h
    split at h
    · simp only [Option.some.injEq] at h
      subst h
      rw [if_pos (by omega), if_neg (by omega)]
      congr 1
      omega
    · cases h
  · rw [if_neg hat] at h
    simp only [Option.some.injEq] at h
    subst h
    rw [if_neg hat]

/-- After a delete a range covers exactly the cells that survived from it:
none is lost and none from outside joins. It is `#REF!` when none survived. -/
theorem delete_range_exact {a b at_ count x : Nat} (_ha : 1 ≤ a) (hat : 1 ≤ at_) :
    (shiftLow a (.delete at_ count) ≤ x ∧ x ≤ shiftHigh b (.delete at_ count)) ↔
      ∃ y, a ≤ y ∧ y ≤ b ∧ shiftCell y (.delete at_ count) = some x := by
  simp only [shiftLow, shiftHigh, shiftCell]
  constructor
  · intro ⟨hlo, hhi⟩
    by_cases hx : x < at_
    · refine ⟨x, ?_, ?_, ?_⟩
      · repeat' split at hlo
        all_goals omega
      · repeat' split at hhi
        all_goals omega
      · rw [if_neg (by omega)]
    · refine ⟨x + count, ?_, ?_, ?_⟩
      · repeat' split at hlo
        all_goals omega
      · repeat' split at hhi
        all_goals omega
      · rw [if_pos (by omega), if_neg (by omega)]
        congr 1
        omega
  · intro ⟨y, hay, hyb, hy⟩
    repeat' split at hy
    all_goals simp at hy
    all_goals subst hy
    all_goals constructor <;> repeat' split
    all_goals omega

/-- After an insert a range still covers every cell that survived from it. -/
theorem insert_range_keeps {a b y at_ count limit x : Nat}
    (hay : a ≤ y) (hyb : y ≤ b)
    (h : shiftCell y (.insert at_ count limit) = some x) (hy : y ≤ limit) :
    shiftLow a (.insert at_ count limit) ≤ x ∧
      x ≤ shiftHigh b (.insert at_ count limit) := by
  simp only [shiftCell] at h
  repeat' split at h
  all_goals simp at h
  all_goals subst h
  all_goals simp only [shiftLow, shiftHigh]
  all_goals constructor <;> repeat' split
  all_goals omega

/-- A range never ends past the sheet after an insert. -/
theorem shiftHigh_insert_le_limit {b at_ count limit : Nat} (hb : b ≤ limit) :
    shiftHigh b (.insert at_ count limit) ≤ limit := by
  simp only [shiftHigh]
  split <;> omega

/-! ## Table for the Rust test

A sheet of 12 lines, every edit that can touch it, every line. -/

def limit : Nat := 12

def row (kind : String) (at_ count idx : Nat) (e : Edit) : String :=
  let cell := match shiftCell idx e with
    | some r => toString r
    | none => "-"
  s!"{kind}\t{at_}\t{count}\t{idx}\t{cell}\t{shiftLow idx e}\t{shiftHigh idx e}"

def table : List String := Id.run do
  let mut out := []
  for a in List.range' 1 (limit + 1) do
    for c in List.range' 1 limit do
      for i in List.range' 1 limit do
        out := row "insert" a c i (.insert a c limit) :: out
        out := row "delete" a c i (.delete a c) :: out
  return out.reverse

def main : IO Unit := table.forM IO.println
