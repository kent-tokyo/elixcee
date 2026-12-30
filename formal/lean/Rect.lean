/-!
Model of `subtract` and `subtract_all` in `src/vm/range_rules.rs`: what is
left of a rectangle of cells after another is cut out of it, which is how
clearing validation or conditional formats from part of a range works.

Rows and columns count from 1; a rectangle includes both its corners.
-/

structure Rect where
  r1 : Nat
  c1 : Nat
  r2 : Nat
  c2 : Nat
  deriving DecidableEq, Repr

def Rect.ok (a : Rect) : Prop := 1 ≤ a.r1 ∧ a.r1 ≤ a.r2 ∧ 1 ≤ a.c1 ∧ a.c1 ≤ a.c2

def Rect.has (a : Rect) (row col : Nat) : Prop :=
  a.r1 ≤ row ∧ row ≤ a.r2 ∧ a.c1 ≤ col ∧ col ≤ a.c2

def overlaps (a b : Rect) : Bool :=
  decide (a.r1 ≤ b.r2) && decide (b.r1 ≤ a.r2) && decide (a.c1 ≤ b.c2) &&
    decide (b.c1 ≤ a.c2)

/-- `rect` minus `hole`: the parts above, below, left and right of it. -/
def subtract (rect hole : Rect) : List Rect :=
  if overlaps rect hole then
    (if rect.r1 < hole.r1 then [⟨rect.r1, rect.c1, hole.r1 - 1, rect.c2⟩] else []) ++
    (if hole.r2 < rect.r2 then [⟨hole.r2 + 1, rect.c1, rect.r2, rect.c2⟩] else []) ++
    (if rect.c1 < hole.c1 then
      [⟨max rect.r1 hole.r1, rect.c1, min rect.r2 hole.r2, hole.c1 - 1⟩] else []) ++
    (if hole.c2 < rect.c2 then
      [⟨max rect.r1 hole.r1, hole.c2 + 1, min rect.r2 hole.r2, rect.c2⟩] else [])
  else [rect]

def subtractAll (rects holes : List Rect) : List Rect :=
  holes.foldl (fun out hole => out.flatMap (fun r => subtract r hole)) rects

def covered (rects : List Rect) (row col : Nat) : Prop :=
  ∃ a ∈ rects, a.has row col

def Disjoint (a b : Rect) : Prop := ∀ row col, a.has row col → ¬ b.has row col

theorem overlaps_of_shared {a b : Rect} {row col : Nat} (ha : a.has row col)
    (hb : b.has row col) : overlaps a b = true := by
  simp only [Rect.has] at ha hb
  simp only [overlaps, Bool.and_eq_true, decide_eq_true_eq]
  omega

/-- What is left holds exactly the cells of `rect` that are not in `hole`. -/
theorem subtract_covers (rect hole : Rect) (hh : hole.ok) (row col : Nat) :
    covered (subtract rect hole) row col ↔ rect.has row col ∧ ¬ hole.has row col := by
  unfold covered subtract
  split
  · rename_i h
    simp only [overlaps, Bool.and_eq_true, decide_eq_true_eq] at h
    simp only [Rect.ok] at hh
    simp only [List.mem_append, List.mem_ite_nil_right, List.mem_singleton]
    constructor
    · rintro ⟨a, (((⟨c, rfl⟩ | ⟨c, rfl⟩) | ⟨c, rfl⟩) | ⟨c, rfl⟩), ha⟩ <;>
        simp only [Rect.has] at ha ⊢ <;> omega
    · rintro ⟨hr, hn⟩
      simp only [Rect.has] at hr hn
      by_cases above : row < hole.r1
      · refine ⟨_, .inl (.inl (.inl ⟨?_, rfl⟩)), ?_⟩
        · omega
        · simp only [Rect.has]; omega
      by_cases below : hole.r2 < row
      · refine ⟨_, .inl (.inl (.inr ⟨?_, rfl⟩)), ?_⟩
        · omega
        · simp only [Rect.has]; omega
      by_cases left : col < hole.c1
      · refine ⟨_, .inl (.inr ⟨?_, rfl⟩), ?_⟩
        · omega
        · simp only [Rect.has]; omega
      · refine ⟨_, .inr ⟨?_, rfl⟩, ?_⟩
        · omega
        · simp only [Rect.has]; omega
  · rename_i h
    simp only [List.mem_singleton, exists_eq_left]
    exact ⟨fun hr => ⟨hr, fun hb => h (overlaps_of_shared hr hb)⟩, fun hr => hr.1⟩

theorem pairwise_ite (c : Prop) [Decidable c] (x : Rect) :
    (if c then [x] else []).Pairwise Disjoint := by
  split <;> simp

/-- No cell is left twice. -/
theorem subtract_disjoint (rect hole : Rect) (hh : hole.ok) :
    (subtract rect hole).Pairwise Disjoint := by
  unfold subtract
  simp only [Rect.ok] at hh
  split
  · simp only [List.pairwise_append]
    refine ⟨⟨⟨pairwise_ite _ _, pairwise_ite _ _, ?_⟩, pairwise_ite _ _, ?_⟩,
      pairwise_ite _ _, ?_⟩
    all_goals
      intro a ha b hb row col hac hbc
      simp only [List.mem_append, List.mem_ite_nil_right, List.mem_singleton] at ha hb
    · obtain ⟨_, rfl⟩ := ha
      obtain ⟨_, rfl⟩ := hb
      simp only [Rect.has] at hac hbc
      omega
    · obtain ⟨_, rfl⟩ := hb
      rcases ha with ⟨_, rfl⟩ | ⟨_, rfl⟩ <;> simp only [Rect.has] at hac hbc <;> omega
    · obtain ⟨_, rfl⟩ := hb
      rcases ha with (⟨_, rfl⟩ | ⟨_, rfl⟩) | ⟨_, rfl⟩ <;>
        simp only [Rect.has] at hac hbc <;> omega
  · simp

theorem subtract_ok (rect hole : Rect) (hr : rect.ok) (hh : hole.ok) :
    ∀ a ∈ subtract rect hole, a.ok := by
  unfold subtract
  split
  · rename_i h
    simp only [overlaps, Bool.and_eq_true, decide_eq_true_eq] at h
    simp only [Rect.ok] at hr hh
    intro a ha
    simp only [List.mem_append, List.mem_ite_nil_right, List.mem_singleton] at ha
    rcases ha with ((⟨c, rfl⟩ | ⟨c, rfl⟩) | ⟨c, rfl⟩) | ⟨c, rfl⟩ <;>
      simp only [Rect.ok] <;> omega
  · simpa using hr

/-- Each part stays inside what it was cut from. -/
theorem subtract_inside {rect hole a : Rect} (hh : hole.ok) (ha : a ∈ subtract rect hole)
    {row col : Nat} (h : a.has row col) : rect.has row col :=
  ((subtract_covers rect hole hh row col).1 ⟨a, ha, h⟩).1

theorem pairwise_flatMap (rects : List Rect) (hole : Rect) (hh : hole.ok)
    (hp : rects.Pairwise Disjoint) :
    (rects.flatMap (fun r => subtract r hole)).Pairwise Disjoint := by
  induction rects with
  | nil => simp
  | cons x xs ih =>
    rw [List.pairwise_cons] at hp
    rw [List.flatMap_cons, List.pairwise_append]
    refine ⟨subtract_disjoint x hole hh, ih hp.2, fun a ha b hb row col hac hbc => ?_⟩
    obtain ⟨y, hy, hby⟩ := List.mem_flatMap.1 hb
    exact hp.1 y hy row col (subtract_inside hh ha hac) (subtract_inside hh hby hbc)

theorem covered_flatMap (rects : List Rect) (hole : Rect) (hh : hole.ok) (row col : Nat) :
    covered (rects.flatMap (fun r => subtract r hole)) row col ↔
      covered rects row col ∧ ¬ hole.has row col := by
  constructor
  · rintro ⟨a, ha, hac⟩
    obtain ⟨y, hy, hay⟩ := List.mem_flatMap.1 ha
    have := (subtract_covers y hole hh row col).1 ⟨a, hay, hac⟩
    exact ⟨⟨y, hy, this.1⟩, this.2⟩
  · rintro ⟨⟨y, hy, hyc⟩, hn⟩
    obtain ⟨a, ha, hac⟩ := (subtract_covers y hole hh row col).2 ⟨hyc, hn⟩
    exact ⟨a, List.mem_flatMap.2 ⟨y, hy, ha⟩, hac⟩

/-- Cutting out several rectangles leaves exactly the cells that were in the
range and in none of them, and none twice. -/
theorem subtractAll_exact (holes : List Rect) (hh : ∀ h ∈ holes, h.ok) :
    ∀ rects : List Rect, rects.Pairwise Disjoint →
      (subtractAll rects holes).Pairwise Disjoint ∧
      ∀ row col, covered (subtractAll rects holes) row col ↔
        covered rects row col ∧ ∀ h ∈ holes, ¬ h.has row col := by
  induction holes with
  | nil => intro rects hp; simpa [subtractAll] using hp
  | cons x xs ih =>
    intro rects hp
    have hx := hh x (List.mem_cons_self ..)
    have := ih (fun h hm => hh h (List.mem_cons_of_mem _ hm)) _
      (pairwise_flatMap rects x hx hp)
    refine ⟨this.1, fun row col => ?_⟩
    have step : subtractAll rects (x :: xs) =
        subtractAll (rects.flatMap (fun r => subtract r x)) xs := rfl
    rw [step, this.2 row col, covered_flatMap rects x hx row col]
    simp only [List.mem_cons, forall_eq_or_imp, and_assoc]

/-! ## Table for the Rust test

Every rectangle of a 4 by 4 sheet cut by every other. -/

def spans : List (Nat × Nat) :=
  (List.range' 1 4).flatMap fun a => (List.range' a (5 - a)).map fun b => (a, b)

def rects : List Rect :=
  spans.flatMap fun (r1, r2) => spans.map fun (c1, c2) => ⟨r1, c1, r2, c2⟩

def show1 (a : Rect) : String := s!"{a.r1} {a.c1} {a.r2} {a.c2}"

def main : IO Unit := do
  for a in rects do
    for h in rects do
      IO.println s!"{show1 a}\t{show1 h}\t{";".intercalate ((subtract a h).map show1)}"
