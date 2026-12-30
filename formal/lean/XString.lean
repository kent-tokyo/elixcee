/-!
Model of OOXML's `_xHHHH_` text escapes: `encode_xstring` in `src/xml_util.rs`
and `decode_xstring` in `src/reader/sheet.rs`.

A carriage return is written as `&#13;`, which the XML layer turns back into
a carriage return before the text is decoded, so the model keeps it as is.
-/

/-- Characters XML 1.0 cannot carry, written as escapes. -/
def needsEscape (c : Char) : Bool :=
  (c.toNat < 0x20 && c != '\t' && c != '\n' && c != '\r') ||
    c.toNat == 0xFFFE || c.toNat == 0xFFFF

def isHex (c : Char) : Bool :=
  ('0' ≤ c && c ≤ '9') || ('a' ≤ c && c ≤ 'f') || ('A' ≤ c && c ≤ 'F')

def hexValue (c : Char) : Nat :=
  if '0' ≤ c ∧ c ≤ '9' then c.toNat - '0'.toNat
  else if 'a' ≤ c ∧ c ≤ 'f' then c.toNat - 'a'.toNat + 10
  else c.toNat - 'A'.toNat + 10

def hexDigit (d : Nat) : Char :=
  if d < 10 then Char.ofNat ('0'.toNat + d) else Char.ofNat ('A'.toNat + (d - 10))

/-- Whether a `_` in front of `rest` has to be protected: written out, the
text would start with `_xHHHH_`. The seventh character is a `_` either as it
stands or because it is itself about to be written as an escape. -/
def looksLikeEscape : List Char → Bool
  | 'x' :: a :: b :: c :: d :: e :: _ =>
    isHex a && isHex b && isHex c && isHex d && (e == '_' || needsEscape e)
  | _ => false

def escapeOf (n : Nat) : List Char :=
  ['_', 'x', hexDigit (n / 4096 % 16), hexDigit (n / 256 % 16),
    hexDigit (n / 16 % 16), hexDigit (n % 16), '_']

def encode : List Char → List Char
  | [] => []
  | c :: rest =>
    if needsEscape c then escapeOf c.toNat ++ encode rest
    else if c == '_' && looksLikeEscape rest then escapeOf 0x5F ++ encode rest
    else c :: encode rest

def decode : List Char → List Char
  | '_' :: 'x' :: a :: b :: c :: d :: '_' :: rest =>
    let n := ((hexValue a * 16 + hexValue b) * 16 + hexValue c) * 16 + hexValue d
    if isHex a && isHex b && isHex c && isHex d && decide n.isValidChar then
      Char.ofNat n :: decode rest
    else '_' :: decode ('x' :: a :: b :: c :: d :: '_' :: rest)
  | c :: rest => c :: decode rest
  | [] => []

theorem hexDigit_spec : ∀ d : Fin 16,
    isHex (hexDigit d.val) = true ∧ hexValue (hexDigit d.val) = d.val := by
  decide

theorem isHex_hexDigit (n : Nat) : isHex (hexDigit (n % 16)) = true :=
  (hexDigit_spec ⟨n % 16, Nat.mod_lt _ (by decide)⟩).1

theorem hexValue_hexDigit (n : Nat) : hexValue (hexDigit (n % 16)) = n % 16 :=
  (hexDigit_spec ⟨n % 16, Nat.mod_lt _ (by decide)⟩).2

/-- An escape decodes back to the character it stands for. -/
theorem decode_escapeOf (n : Nat) (hn : n < 65536) (hv : n.isValidChar)
    (t : List Char) : decode (escapeOf n ++ t) = Char.ofNat n :: decode t := by
  have sum : ((n / 4096 % 16 * 16 + n / 256 % 16) * 16 + n / 16 % 16) * 16 + n % 16 = n := by
    omega
  simp only [escapeOf, List.cons_append, List.nil_append, decode, isHex_hexDigit,
    hexValue_hexDigit, sum]
  simp [hv]

/-- Only a character the text already holds can start the output with
something other than `_`. -/
theorem encode_eq_cons {s t : List Char} {ch : Char} (hch : ch ≠ '_')
    (h : encode s = ch :: t) : ∃ s', s = ch :: s' ∧ t = encode s' := by
  cases s with
  | nil => simp [encode] at h
  | cons c rest =>
    simp only [encode] at h
    split at h
    · simp only [escapeOf, List.cons_append, List.cons.injEq] at h
      exact absurd h.1.symm hch
    · split at h
      · simp only [escapeOf, List.cons_append, List.cons.injEq] at h
        exact absurd h.1.symm hch
      · simp only [List.cons.injEq] at h
        exact ⟨rest, by rw [h.1], h.2.symm⟩

/-- Output that starts with `_` comes from a `_` or from an escape. -/
theorem encode_eq_underscore {s t : List Char} (h : encode s = '_' :: t) :
    ∃ e s', s = e :: s' ∧ (e == '_' || needsEscape e) = true := by
  cases s with
  | nil => simp [encode] at h
  | cons c rest =>
    refine ⟨c, rest, rfl, ?_⟩
    simp only [encode] at h
    split at h
    · rename_i hc
      simp [hc]
    · split at h
      · rename_i hc
        simp only [Bool.and_eq_true] at hc
        simp [hc.1]
      · simp only [List.cons.injEq] at h
        simp [h.1]

theorem isHex_ne_underscore {c : Char} (h : isHex c = true) : c ≠ '_' := by
  intro hc
  subst hc
  exact absurd h (by decide)

/-- A `_` that was left alone is read back as a `_`. -/
theorem decode_underscore (rest : List Char) (h : looksLikeEscape rest = false) :
    decode ('_' :: encode rest) = '_' :: decode (encode rest) := by
  rw [decode.eq_def]
  split
  · rename_i a b c d tail heq
    simp only [List.cons.injEq, true_and] at heq
    dsimp only
    split
    · rename_i hgood
      simp only [Bool.and_eq_true] at hgood
      obtain ⟨⟨⟨⟨ha, hb⟩, hc⟩, hd⟩, _⟩ := hgood
      obtain ⟨s1, e1, t1⟩ := encode_eq_cons (by decide : 'x' ≠ '_') heq
      obtain ⟨s2, e2, t2⟩ := encode_eq_cons (isHex_ne_underscore ha) t1.symm
      obtain ⟨s3, e3, t3⟩ := encode_eq_cons (isHex_ne_underscore hb) t2.symm
      obtain ⟨s4, e4, t4⟩ := encode_eq_cons (isHex_ne_underscore hc) t3.symm
      obtain ⟨s5, e5, t5⟩ := encode_eq_cons (isHex_ne_underscore hd) t4.symm
      obtain ⟨e, s6, e6, he⟩ := encode_eq_underscore t5.symm
      subst e1 e2 e3 e4 e5 e6
      simp [looksLikeEscape, ha, hb, hc, hd, he] at h
    · rw [heq]
  · rename_i c r _ heq
    simp only [List.cons.injEq] at heq
    obtain ⟨h1, h2⟩ := heq
    subst h1 h2
    rfl
  · rename_i heq
    simp at heq

theorem decode_plain (c : Char) (t : List Char) (h : c ≠ '_') :
    decode (c :: t) = c :: decode t := by
  rw [decode.eq_def]
  split
  · rename_i heq
    simp only [List.cons.injEq] at heq
    exact absurd heq.1 h
  · rename_i c' r _ heq
    simp only [List.cons.injEq] at heq
    obtain ⟨h1, h2⟩ := heq
    subst h1 h2
    rfl
  · rename_i heq
    simp at heq

theorem needsEscape_small {c : Char} (h : needsEscape c = true) : c.toNat < 65536 := by
  simp only [needsEscape, Bool.or_eq_true, Bool.and_eq_true, decide_eq_true_eq,
    beq_iff_eq] at h
  omega

/-- Saving a text and reading it back gives the same text, whatever it is. -/
theorem decode_encode (s : List Char) : decode (encode s) = s := by
  induction s with
  | nil => simp [encode, decode]
  | cons c rest ih =>
    simp only [encode]
    split
    · rename_i hc
      rw [decode_escapeOf _ (needsEscape_small hc) c.valid, ih, Char.ofNat_toNat]
    · split
      · rename_i hc
        simp only [Bool.and_eq_true, beq_iff_eq] at hc
        rw [decode_escapeOf 0x5F (by decide) (by decide), ih, hc.1]
        try rfl
      · rename_i hc
        by_cases h : c = '_'
        · subst h
          simp only [beq_self_eq_true, Bool.true_and, Bool.not_eq_true] at hc
          rw [decode_underscore rest hc, ih]
        · rw [decode_plain c _ h, ih]

/-! ## Table for the Rust test

Texts built around something that looks like an escape, with their encoding,
as code points. -/

def heads : List String := ["", "_", "_x0041", "a"]
def bodies : List String := ["0041", "005F", "00g1", "004", "D800"]
def terminators : List String := ["_", "\x01", "\uFFFE", "\r", "\t", "a", ""]
def tails : List String := ["", "_x0041_", "x0041_", "\x01"]

def points (s : List Char) : String :=
  " ".intercalate (s.map fun c => toString c.toNat)

def main : IO Unit := do
  for h in heads do
    for b in bodies do
      for t in terminators do
        for l in tails do
          let text := (h ++ "_x" ++ b ++ t ++ l).toList
          IO.println s!"{points text}\t{points (encode text)}"
