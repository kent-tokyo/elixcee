/-!
Model of `serial_to_ymd` in `crates/elixcee-types/src/lib.rs` and
`date_to_serial` in `src/formula/eval/reference.rs`: Excel's 1900 date system,
where 1 is 1900-01-01 and 60 is the 1900-02-29 that never was.
-/

def isLeap (y : Nat) : Bool := (y % 4 == 0 && y % 100 != 0) || y % 400 == 0

def yearLen (y : Nat) : Nat := if isLeap y then 366 else 365

def monthLen (y m : Nat) : Nat :=
  if m = 2 then (if isLeap y then 29 else 28)
  else if m = 4 ∨ m = 6 ∨ m = 9 ∨ m = 11 then 30
  else 31

/-- Days in the `n` years from 1900. -/
def yearsSum : Nat → Nat
  | 0 => 0
  | n + 1 => yearsSum n + yearLen (1900 + n)

/-- Days in the first `n` months of year `y`. -/
def monthsSum (y : Nat) : Nat → Nat
  | 0 => 0
  | n + 1 => monthsSum y n + monthLen y (n + 1)

def toSerial (y m d : Nat) : Nat :=
  1 + yearsSum (y - 1900) + monthsSum y (m - 1) + (d - 1) +
    (if 1900 < y ∨ 2 < m then 1 else 0)

theorem yearLen_pos (y : Nat) : 365 ≤ yearLen y := by
  unfold yearLen; split <;> omega

/-- The year holding day `s` counted from the start of year `y`, and the day
within it. -/
def yearLoop (y s : Nat) : Nat × Nat :=
  if s ≤ yearLen y then (y, s) else yearLoop (y + 1) (s - yearLen y)
termination_by s
decreasing_by have := yearLen_pos y; omega

def monthLoop (y m s : Nat) : Nat × Nat :=
  if s ≤ monthLen y m ∨ 12 ≤ m then (m, s) else monthLoop y (m + 1) (s - monthLen y m)
termination_by 12 - m

def fromSerial (s : Nat) : Nat × Nat × Nat :=
  if s = 60 then (1900, 2, 29)
  else
    let inYear := yearLoop 1900 (if 60 < s then s - 1 else s)
    let inMonth := monthLoop inYear.1 1 inYear.2
    (inYear.1, inMonth.1, inMonth.2)

theorem yearLoop_spec (y s : Nat) (hy : 1900 ≤ y) (hs : 1 ≤ s) :
    y ≤ (yearLoop y s).1 ∧ 1 ≤ (yearLoop y s).2 ∧
      (yearLoop y s).2 ≤ yearLen (yearLoop y s).1 ∧
      yearsSum ((yearLoop y s).1 - 1900) + (yearLoop y s).2 = yearsSum (y - 1900) + s := by
  fun_induction yearLoop y s with
  | case1 y s h => exact ⟨Nat.le_refl _, hs, h, rfl⟩
  | case2 y s h ih =>
    have next : y + 1 - 1900 = (y - 1900) + 1 := by omega
    have same : 1900 + (y - 1900) = y := by omega
    obtain ⟨a, b, c, d⟩ := ih (by omega) (by omega)
    refine ⟨by omega, b, c, ?_⟩
    rw [d, next, yearsSum, same]
    omega

theorem monthsSum_twelve (y : Nat) : monthsSum y 12 = yearLen y := by
  simp only [monthsSum, monthLen, yearLen]
  cases isLeap y <;> simp

theorem monthLoop_spec (y m s : Nat) (hm : 1 ≤ m) (hm' : m ≤ 12) (hs : 1 ≤ s)
    (hfit : monthsSum y (m - 1) + s ≤ yearLen y) :
    1 ≤ (monthLoop y m s).1 ∧ (monthLoop y m s).1 ≤ 12 ∧ 1 ≤ (monthLoop y m s).2 ∧
      (monthLoop y m s).2 ≤ monthLen y (monthLoop y m s).1 ∧
      monthsSum y ((monthLoop y m s).1 - 1) + (monthLoop y m s).2 = monthsSum y (m - 1) + s := by
  fun_induction monthLoop y m s with
  | case1 m s h =>
    refine ⟨hm, hm', hs, ?_, rfl⟩
    rcases h with h | h
    · exact h
    · have : m = 12 := by omega
      subst this
      have twelve := monthsSum_twelve y
      rw [monthsSum] at twelve
      simp only [show (12 : Nat) - 1 = 11 from rfl, show (11 : Nat) + 1 = 12 from rfl] at *
      omega
  | case2 m s h ih =>
    have step : monthsSum y m = monthsSum y (m - 1) + monthLen y m := by
      have : m = (m - 1) + 1 := by omega
      conv => lhs; rw [this, monthsSum]
      rw [← this]
    have back : m + 1 - 1 = m := by omega
    obtain ⟨a, b, c, d, e⟩ := ih (by omega) (by omega) (by omega) (by rw [back]; omega)
    refine ⟨a, b, c, d, ?_⟩
    rw [e, back]
    omega

theorem yearsSum_mono {a b : Nat} (h : a ≤ b) : yearsSum a ≤ yearsSum b := by
  induction h with
  | refl => exact Nat.le_refl _
  | step _ ih => rw [yearsSum]; omega

theorem monthsSum_mono (y : Nat) {a b : Nat} (h : a ≤ b) : monthsSum y a ≤ monthsSum y b := by
  induction h with
  | refl => exact Nat.le_refl _
  | step _ ih => rw [monthsSum]; omega

/-- Reading a serial number as a date and converting it back gives the same
number, for every serial from 1 on. -/
theorem roundtrip (s : Nat) (hs : 1 ≤ s) :
    toSerial (fromSerial s).1 (fromSerial s).2.1 (fromSerial s).2.2 = s ∧
      1900 ≤ (fromSerial s).1 ∧ 1 ≤ (fromSerial s).2.1 ∧ (fromSerial s).2.1 ≤ 12 ∧
      1 ≤ (fromSerial s).2.2 ∧
      (s ≠ 60 → (fromSerial s).2.2 ≤ monthLen (fromSerial s).1 (fromSerial s).2.1) := by
  unfold fromSerial
  split
  · rename_i h
    subst h
    refine ⟨by decide, by decide, by decide, by decide, by decide, fun h => absurd rfl h⟩
  · rename_i h60
    generalize ht : (if 60 < s then s - 1 else s) = t
    have ht1 : 1 ≤ t := by split at ht <;> omega
    obtain ⟨y1, d1, dle, ysum⟩ := yearLoop_spec 1900 t (by omega) ht1
    generalize hy : yearLoop 1900 t = inYear at *
    obtain ⟨y, r⟩ := inYear
    simp only [show (1900 : Nat) - 1900 = 0 from rfl, yearsSum] at *
    obtain ⟨m1, m12, e1, ele, msum⟩ :=
      monthLoop_spec y 1 r (by omega) (by omega) d1 (by simp [monthsSum]; omega)
    generalize hm : monthLoop y 1 r = inMonth at *
    obtain ⟨m, d⟩ := inMonth
    simp only [show (1 : Nat) - 1 = 0 from rfl, monthsSum] at *
    refine ⟨?_, y1, m1, m12, e1, fun _ => ele⟩
    -- Whether the leap day that never was lies before the date.
    have after : (1900 < y ∨ 2 < m) ↔ 60 < s := by
      have jan : monthLen 1900 1 = 31 := by decide
      have feb : monthLen 1900 2 = 28 := by decide
      have whole : yearLen 1900 = 365 := by decide
      constructor
      · intro late
        rcases late with late | late
        · have := yearsSum_mono (a := 1) (b := y - 1900) (by omega)
          simp [yearsSum, whole] at this
          split at ht <;> omega
        · have := monthsSum_mono y (a := 2) (b := m - 1) (by omega)
          have two : 59 ≤ monthsSum y 2 := by
            simp only [monthsSum, monthLen]
            cases isLeap y <;> simp
          split at ht <;> omega
      · intro late
        by_cases hy' : 1900 < y
        · exact Or.inl hy'
        · refine Or.inr (Nat.lt_of_not_le fun early => ?_)
          have : y = 1900 := by omega
          subst this
          simp only [Nat.sub_self, yearsSum] at ysum
          have : m = 1 ∨ m = 2 := by omega
          rcases this with rfl | rfl
          · simp only [show (1 : Nat) - 1 = 0 from rfl, monthsSum] at msum
            split at ht <;> omega
          · simp only [show (2 : Nat) - 1 = 1 from rfl, monthsSum,
              show (0 : Nat) + 1 = 1 from rfl] at msum
            split at ht <;> omega
    unfold toSerial
    simp only [after]
    split at ht <;> rename_i h <;> simp [h] <;> omega

/-- The table the Rust test reads: every day of the first two years, then
days spread to the end of 9999. -/
def main : IO Unit := do
  let spread := (List.range 3000).map (fun i => 801 + i * 986)
  for s in (List.range 800).map (· + 1) ++ spread.filter (· ≤ 2958465) do
    let (y, m, d) := fromSerial s
    IO.println s!"{s}\t{y}\t{m}\t{d}"
