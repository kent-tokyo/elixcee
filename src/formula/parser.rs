use super::ast::{BinOpKind, FormulaExpr, SheetQualifier};

const MAX_FORMULA_BYTES: usize = 1024 * 1024;
const MAX_FORMULA_REFS: usize = 100_000;
const MAX_FORMULA_NODES: usize = 200_000;
const MAX_FORMULA_DEPTH: usize = 256;
/// Excel caps a formula at 8,192 characters, so it never holds more operands.
const MAX_FORMULA_OPERANDS: usize = 4096;

/// One cell/range reference as it literally appears in formula text, with its
/// exact char-offset span (relative to the normalized input `parse_with_refs`
/// was called on -- see that function's doc comment). Used by the reference
/// rewriter (`super::rewrite`) to patch only the substring that actually
/// changed on a structural edit, leaving everything else in the formula --
/// operators, function names, number/string literals, whitespace -- byte-for-
/// byte untouched. `span`/`c1_span`/`c2_span` cover the *coordinate* text only
/// (e.g. `A1` or `A1:B10`) -- never the `Sheet2!` qualifier, which the
/// rewriter never touches and which is recorded separately in `sheet`.
#[derive(Debug, Clone, PartialEq)]
pub enum RefOccurrence {
    Cell {
        span: (usize, usize),
        col: u32,
        row: u32,
        abs_col: bool,
        abs_row: bool,
        sheet: Option<SheetQualifier>,
    },
    Range {
        /// Span of the whole reference, e.g. all of `A1:B10` including the `:`.
        span: (usize, usize),
        c1: u32,
        r1: u32,
        abs_c1: bool,
        abs_r1: bool,
        c1_span: (usize, usize),
        c2: u32,
        r2: u32,
        abs_c2: bool,
        abs_r2: bool,
        c2_span: (usize, usize),
        sheet: Option<SheetQualifier>,
    },
}

pub struct FormulaParser {
    chars: Vec<char>,
    pos: usize,
    refs: Vec<RefOccurrence>,
    depth: usize,
    /// Operands parsed so far (`wrap_operand`).
    operands: usize,
}

impl FormulaParser {
    fn new(input: &str) -> Self {
        FormulaParser {
            chars: input.chars().collect(),
            pos: 0,
            refs: Vec::new(),
            depth: 0,
            operands: 0,
        }
    }

    fn parse_nested_expr(&mut self) -> Result<FormulaExpr, String> {
        if self.depth >= MAX_FORMULA_DEPTH {
            return Err(format!(
                "Formula nesting exceeds the maximum depth of {}",
                MAX_FORMULA_DEPTH
            ));
        }
        self.depth += 1;
        // `parse_expr` inlined by hand (one frame less per nesting level).
        self.skip_ws();
        let result = self.parse_comparison();
        self.depth -= 1;
        result
    }

    fn peek(&self) -> Option<char> {
        self.chars.get(self.pos).copied()
    }

    fn advance(&mut self) -> Option<char> {
        let c = self.chars.get(self.pos).copied();
        if c.is_some() {
            self.pos += 1;
        }
        c
    }

    fn skip_ws(&mut self) {
        while matches!(self.peek(), Some(' ') | Some('\t')) {
            self.pos += 1;
        }
    }

    fn consume(&mut self, c: char) -> bool {
        if self.peek() == Some(c) {
            self.pos += 1;
            true
        } else {
            false
        }
    }

    pub fn parse_expr(&mut self) -> Result<FormulaExpr, String> {
        self.skip_ws();
        self.parse_comparison()
    }

    fn parse_comparison(&mut self) -> Result<FormulaExpr, String> {
        let mut lhs = self.parse_concat()?;
        loop {
            self.skip_ws();
            let op = match self.peek() {
                Some('<') => {
                    self.advance();
                    if self.consume('>') {
                        BinOpKind::Ne
                    } else if self.consume('=') {
                        BinOpKind::Le
                    } else {
                        BinOpKind::Lt
                    }
                }
                Some('>') => {
                    self.advance();
                    if self.consume('=') {
                        BinOpKind::Ge
                    } else {
                        BinOpKind::Gt
                    }
                }
                Some('=') => {
                    self.advance();
                    BinOpKind::Eq
                }
                _ => break,
            };
            self.skip_ws();
            let rhs = self.parse_concat()?;
            lhs = FormulaExpr::BinOp {
                op,
                lhs: Box::new(lhs),
                rhs: Box::new(rhs),
            };
        }
        Ok(lhs)
    }

    fn parse_concat(&mut self) -> Result<FormulaExpr, String> {
        let mut lhs = self.parse_additive()?;
        loop {
            self.skip_ws();
            if self.peek() == Some('&') {
                self.advance();
                self.skip_ws();
                let rhs = self.parse_additive()?;
                lhs = FormulaExpr::BinOp {
                    op: BinOpKind::Concat,
                    lhs: Box::new(lhs),
                    rhs: Box::new(rhs),
                };
            } else {
                break;
            }
        }
        Ok(lhs)
    }

    fn parse_additive(&mut self) -> Result<FormulaExpr, String> {
        let mut lhs = self.parse_multiplicative()?;
        loop {
            self.skip_ws();
            let op = match self.peek() {
                Some('+') => {
                    self.advance();
                    BinOpKind::Add
                }
                Some('-') => {
                    self.advance();
                    BinOpKind::Sub
                }
                _ => break,
            };
            self.skip_ws();
            let rhs = self.parse_multiplicative()?;
            lhs = FormulaExpr::BinOp {
                op,
                lhs: Box::new(lhs),
                rhs: Box::new(rhs),
            };
        }
        Ok(lhs)
    }

    /// `*` and `/` over `^`-chains (see `power_tail`).
    fn parse_multiplicative(&mut self) -> Result<FormulaExpr, String> {
        let first = self.parse_operand()?;
        let mut lhs = self.power_tail(first)?;
        loop {
            self.skip_ws();
            let op = match self.peek() {
                Some('*') => BinOpKind::Mul,
                Some('/') => BinOpKind::Div,
                _ => break,
            };
            self.advance();
            lhs = self.multiplicative_rhs(op, lhs)?;
        }
        Ok(lhs)
    }

    /// The right operand of one `*`/`/` (an operand plus its `^`-chain),
    /// combined with `lhs`. Out of line for the same frame-size reason as
    /// `power_tail`.
    #[inline(never)]
    fn multiplicative_rhs(
        &mut self,
        op: BinOpKind,
        lhs: FormulaExpr,
    ) -> Result<FormulaExpr, String> {
        self.skip_ws();
        let operand = self.parse_operand()?;
        let rhs = self.power_tail(operand)?;
        Ok(FormulaExpr::BinOp {
            op,
            lhs: Box::new(lhs),
            rhs: Box::new(rhs),
        })
    }

    /// `base ^ e1 ^ e2 ...`: left-associative like Excel (`2^3^2` is 64),
    /// binding tighter than `*`/`/` and looser than unary minus (`-2^2` is
    /// 4). Represented as `POWER(a, b)` so the public AST enums keep their
    /// existing variants. Out of line to keep `parse_multiplicative`'s frame
    /// -- on the recursion path of every nested parenthesis -- small.
    #[inline(never)]
    fn power_tail(&mut self, mut base: FormulaExpr) -> Result<FormulaExpr, String> {
        loop {
            let save = self.pos;
            self.skip_ws();
            if !self.consume('^') {
                self.pos = save;
                return Ok(base);
            }
            let rhs = self.parse_operand()?;
            base = FormulaExpr::FuncCall {
                name: "POWER".into(),
                args: vec![base, rhs],
            };
        }
    }

    /// Any run of prefix `-`/`+` (`--A1` is a common coercion idiom), then a
    /// primary with optional postfix `%` (each `%` divides by 100). Signs are
    /// counted in a loop rather than parsed by recursion, and the wrapping is
    /// done out of line, to keep this recursion-path frame small.
    fn parse_operand(&mut self) -> Result<FormulaExpr, String> {
        let negations = self.scan_prefix_signs()?;
        let expr = self.parse_primary()?;
        self.wrap_operand(expr, negations)
    }

    #[inline(never)]
    fn scan_prefix_signs(&mut self) -> Result<usize, String> {
        let mut negations = 0usize;
        loop {
            self.skip_ws();
            match self.peek() {
                Some('-') => negations += 1,
                Some('+') => {}
                _ => return Ok(negations),
            }
            self.advance();
            if negations > MAX_FORMULA_DEPTH {
                return Err(format!(
                    "Formula nesting exceeds the maximum depth of {}",
                    MAX_FORMULA_DEPTH
                ));
            }
        }
    }

    /// Also counts operands: a long operator chain (`A1+A1+...`) nests the
    /// tree one level per link, and one of 100,000 links overflowed the
    /// stack when the tree was dropped, so too many operands are refused
    /// while parsing.
    #[inline(never)]
    fn wrap_operand(
        &mut self,
        mut expr: FormulaExpr,
        negations: usize,
    ) -> Result<FormulaExpr, String> {
        self.operands += 1;
        if self.operands > MAX_FORMULA_OPERANDS {
            return Err(format!(
                "Formula has too many operands (maximum is {})",
                MAX_FORMULA_OPERANDS
            ));
        }
        // `A1#`: the spill range anchored at A1 (Excel's `ANCHORARRAY(A1)`).
        if matches!(expr, FormulaExpr::CellRef { .. })
            && self.peek() == Some('#')
            && !matches!(self.chars.get(self.pos + 1), Some(c) if c.is_ascii_alphanumeric() || *c == '/')
        {
            self.advance();
            expr = FormulaExpr::FuncCall {
                name: "ANCHORARRAY".into(),
                args: vec![expr],
            };
        }
        loop {
            let save = self.pos;
            self.skip_ws();
            if self.consume('%') {
                expr = FormulaExpr::BinOp {
                    op: BinOpKind::Div,
                    lhs: Box::new(expr),
                    rhs: Box::new(FormulaExpr::Number(100.0)),
                };
            } else {
                self.pos = save;
                break;
            }
        }
        for _ in 0..negations {
            expr = FormulaExpr::UnaryMinus(Box::new(expr));
        }
        Ok(expr)
    }

    /// `#N/A`, `#DIV/0!`, ... -- represented as a zero-argument call whose
    /// name starts with `#` (no identifier can), evaluated to the error value.
    #[inline(never)]
    fn parse_error_literal(&mut self) -> Result<FormulaExpr, String> {
        let rest: String = self.chars[self.pos..].iter().take(8).collect::<String>();
        let upper = rest.to_ascii_uppercase();
        for lit in ERROR_LITERALS {
            if upper.starts_with(lit) {
                self.pos += lit.chars().count();
                return Ok(FormulaExpr::FuncCall {
                    name: (*lit).to_string(),
                    args: vec![],
                });
            }
        }
        Err(format!("Unknown error literal: '{}'", rest))
    }

    /// `{1,2;3,4}`: `,` separates columns and `;` rows. Elements must be
    /// constants (numbers, optionally signed; strings; TRUE/FALSE; error
    /// literals), and every row must have the same length. Represented as a
    /// call named `ARRAY_LITERAL_FN` whose arguments are one `ARRAY_ROW_FN`
    /// call per row -- names no formula text can produce.
    #[inline(never)]
    fn parse_array_constant(&mut self) -> Result<FormulaExpr, String> {
        self.advance(); // '{'
        let mut rows: Vec<FormulaExpr> = Vec::new();
        let mut row: Vec<FormulaExpr> = Vec::new();
        let mut width: Option<usize> = None;
        loop {
            self.skip_ws();
            row.push(self.parse_array_element()?);
            self.skip_ws();
            match self.advance() {
                Some(',') => continue,
                Some(c @ (';' | '}')) => {
                    if *width.get_or_insert(row.len()) != row.len() {
                        return Err("Array constant rows must all have the same length".into());
                    }
                    rows.push(FormulaExpr::FuncCall {
                        name: ARRAY_ROW_FN.into(),
                        args: std::mem::take(&mut row),
                    });
                    if c == '}' {
                        break;
                    }
                }
                Some(c) => return Err(format!("Unexpected '{}' in array constant", c)),
                None => return Err("Unterminated array constant (missing '}')".into()),
            }
        }
        Ok(FormulaExpr::FuncCall {
            name: ARRAY_LITERAL_FN.into(),
            args: rows,
        })
    }

    #[inline(never)]
    fn parse_array_element(&mut self) -> Result<FormulaExpr, String> {
        match self.peek() {
            Some('"') => self.parse_string(),
            Some('#') => self.parse_error_literal(),
            Some('-') | Some('+') => {
                let negative = self.advance() == Some('-');
                self.skip_ws();
                match self.parse_number()? {
                    FormulaExpr::Number(n) if negative => Ok(FormulaExpr::Number(-n)),
                    other => Ok(other),
                }
            }
            Some(c) if c.is_ascii_digit() || c == '.' => self.parse_number(),
            Some(c) if c.is_ascii_alphabetic() => {
                let start = self.pos;
                while matches!(self.peek(), Some(c) if c.is_ascii_alphabetic()) {
                    self.advance();
                }
                let word: String = self.chars[start..self.pos].iter().collect();
                match word.to_ascii_uppercase().as_str() {
                    "TRUE" => Ok(FormulaExpr::Bool(true)),
                    "FALSE" => Ok(FormulaExpr::Bool(false)),
                    _ => Err(format!(
                        "Array constants may only contain constants, got '{}'",
                        word
                    )),
                }
            }
            Some(c) => Err(format!("Unexpected '{}' in array constant", c)),
            None => Err("Unterminated array constant (missing '}')".into()),
        }
    }

    fn parse_primary(&mut self) -> Result<FormulaExpr, String> {
        self.skip_ws();
        match self.peek() {
            Some('(') => {
                self.advance();
                let expr = self.parse_nested_expr();
                self.finish_group(expr)
            }
            Some(_) => self.parse_atom_with_operators(),
            None => Err("Unexpected end of formula".into()),
        }
    }

    /// Every non-parenthesised primary. Kept out of `parse_primary` (which
    /// is on the recursion path of every nested parenthesis) so its many
    /// result temporaries don't inflate that frame in debug builds.
    #[inline(never)]
    fn parse_atom(&mut self) -> Result<FormulaExpr, String> {
        match self.peek() {
            Some('"') => self.parse_string(),
            Some('#') => self.parse_error_literal(),
            Some('{') => self.parse_array_constant(),
            Some('@') => self.parse_implicit_intersection(),
            Some(c) if c.is_ascii_alphanumeric() || c == '$' => {
                if let Some(expr) = self.try_parse_whole_lines(None)? {
                    return Ok(expr);
                }
                if matches!(self.peek(), Some(c) if c.is_ascii_digit()) {
                    self.parse_number()
                } else {
                    self.parse_ident_or_ref()
                }
            }
            Some('.') => self.parse_number(),
            Some('_') => self.parse_ident_or_ref(),
            // Defined names, LET/LAMBDA parameters and table names may be
            // written in any script: `=SUM(売上合計)`, `=LET(税率, 0.1, ...)`.
            Some(c) if is_unicode_name_char(c) => {
                let start = self.pos;
                self.parse_unicode_name(start)
            }
            Some(c) => Err(format!("Unexpected character: '{}'", c)),
            None => Err("Unexpected end of formula".into()),
        }
    }

    /// Closes a parenthesised group, which may be a reference union. Kept
    /// out of `parse_primary` for the same reason as `parse_atom`.
    #[inline(never)]
    fn finish_group(&mut self, inner: Result<FormulaExpr, String>) -> Result<FormulaExpr, String> {
        let mut expr = inner?;
        self.skip_ws();
        if self.peek() == Some(',') && is_reference(&expr) {
            expr = self.parse_union(expr)?;
        }
        if !self.consume(')') {
            return Err("Expected ')'".into());
        }
        self.parse_reference_operators(expr)
    }

    // Keep the sheet qualifier and reference temporaries out of the frame
    // used for every nested parenthesized expression.
    #[inline(never)]
    fn parse_atom_with_operators(&mut self) -> Result<FormulaExpr, String> {
        let reference = if let Some(qualifier) = self.try_parse_sheet_qualifier()? {
            self.parse_qualified_ref(qualifier)?
        } else {
            self.parse_atom()?
        };
        self.parse_reference_operators(reference)
    }

    /// The rest of a reference union, `(A1:A3,B1:B3)`, after its first area.
    #[inline(never)]
    fn parse_union(&mut self, first: FormulaExpr) -> Result<FormulaExpr, String> {
        let mut args = vec![first];
        while self.consume(',') {
            args.push(self.parse_nested_expr()?);
            self.skip_ws();
        }
        Ok(FormulaExpr::FuncCall {
            name: UNION_FN.into(),
            args,
        })
    }

    /// The reference operators that may follow a reference: a space
    /// (intersection, `A1:B5 B3:C10`) and a further `:` (the range spanning
    /// both sides, `A1:A3:B5`). Both are resolved here.
    #[inline(never)]
    fn parse_reference_operators(&mut self, mut expr: FormulaExpr) -> Result<FormulaExpr, String> {
        loop {
            // `INDEX(...)` is a reference too, but only the start of a range
            // that another `INDEX` ends.
            let left = area(&expr);
            let index = matches!(&expr, FormulaExpr::FuncCall { name, .. } if name == "INDEX");
            if left.is_none() && !index {
                break;
            }
            let (start, refs) = (self.pos, self.refs.len());
            self.skip_ws();
            let spanning = self.consume(':');
            self.skip_ws();
            let spaced = self.pos > start;
            let reference_follows = matches!(
                self.peek(),
                Some(c) if c.is_ascii_alphabetic() || c == '$' || c == '('
            );
            if !(spanning || spaced && reference_follows) {
                self.pos = start;
                break;
            }
            // An atom, not `parse_primary`, which would come back here and
            // recurse once per operator in `A1:A1:A1:...`.
            let next = if self.peek() == Some('(') {
                self.parse_primary()
            } else {
                self.parse_atom()
            };
            if spanning
                && let Ok(FormulaExpr::FuncCall { name, .. }) = &next
                && name == "INDEX"
            {
                return Ok(FormulaExpr::FuncCall {
                    name: INDEX_RANGE_FN.into(),
                    args: vec![expr, next?],
                });
            }
            let (Some(left), Some(right)) = (left, next.as_ref().ok().and_then(area)) else {
                self.pos = start;
                self.refs.truncate(refs);
                if spanning {
                    return Err("Expected a reference after ':'".into());
                }
                break;
            };
            if right.4.is_some() && right.4 != left.4 {
                return Err("References on different sheets cannot be combined".into());
            }
            let (c1, r1, c2, r2) = if spanning {
                (
                    left.0.min(right.0),
                    left.1.min(right.1),
                    left.2.max(right.2),
                    left.3.max(right.3),
                )
            } else {
                (
                    left.0.max(right.0),
                    left.1.max(right.1),
                    left.2.min(right.2),
                    left.3.min(right.3),
                )
            };
            expr = if c1 > c2 || r1 > r2 {
                FormulaExpr::FuncCall {
                    name: "#NULL!".into(),
                    args: Vec::new(),
                }
            } else if (c1, r1) == (c2, r2) {
                FormulaExpr::CellRef {
                    col: c1,
                    row: r1,
                    abs_col: false,
                    abs_row: false,
                    sheet: left.4.cloned(),
                }
            } else {
                FormulaExpr::Range {
                    c1,
                    r1,
                    c2,
                    r2,
                    abs_c1: false,
                    abs_r1: false,
                    abs_c2: false,
                    abs_r2: false,
                    sheet: left.4.cloned(),
                }
            };
        }
        Ok(expr)
    }

    /// `@expr` (implicit intersection) is Excel's `SINGLE(expr)`.
    #[inline(never)]
    fn parse_implicit_intersection(&mut self) -> Result<FormulaExpr, String> {
        self.advance(); // @
        self.skip_ws();
        let inner = self.parse_atom()?;
        Ok(FormulaExpr::FuncCall {
            name: "SINGLE".into(),
            args: vec![inner],
        })
    }

    #[inline(never)]
    fn parse_string(&mut self) -> Result<FormulaExpr, String> {
        self.advance(); // opening "
        let mut s = String::new();
        loop {
            match self.peek() {
                Some('"') => {
                    self.advance();
                    if self.peek() == Some('"') {
                        self.advance();
                        s.push('"');
                    } else {
                        break;
                    }
                }
                Some(c) => {
                    s.push(c);
                    self.advance();
                }
                None => return Err("Unterminated string literal".into()),
            }
        }
        Ok(FormulaExpr::Str(s))
    }

    #[inline(never)]
    fn parse_number(&mut self) -> Result<FormulaExpr, String> {
        let mut s = String::new();
        while matches!(self.peek(), Some(c) if c.is_ascii_digit()) {
            s.push(self.advance().unwrap());
        }
        if self.peek() == Some('.') {
            s.push(self.advance().unwrap());
            while matches!(self.peek(), Some(c) if c.is_ascii_digit()) {
                s.push(self.advance().unwrap());
            }
        }
        // Scientific notation (`1E3`, `2.5e-4`), as Excel stores large/small
        // literals. Only taken when digits really follow the exponent marker.
        if matches!(self.peek(), Some('e' | 'E')) {
            let mut look = self.pos + 1;
            if matches!(self.chars.get(look), Some('+' | '-')) {
                look += 1;
            }
            if matches!(self.chars.get(look), Some(c) if c.is_ascii_digit()) {
                while self.pos < look {
                    s.push(self.advance().unwrap());
                }
                while matches!(self.peek(), Some(c) if c.is_ascii_digit()) {
                    s.push(self.advance().unwrap());
                }
            }
        }
        if s.starts_with('.') {
            s.insert(0, '0');
        }
        // Excel keeps 15 significant digits of a literal and drops the rest.
        keep_15_digits(&s)
            .parse::<f64>()
            .map(FormulaExpr::Number)
            .map_err(|e| e.to_string())
    }

    /// Parse one side of a range (`[$]COL[$]ROW`), e.g. the `B10` in `A1:B10`
    /// or the `$B$10` in `A1:$B$10`. Always a cell reference — a range corner
    /// is never a function name. Returns the corner's own span alongside its
    /// coordinates so the caller can record it in a `RefOccurrence::Range`.
    fn parse_ref_corner(&mut self) -> Result<(u32, u32, bool, bool, usize, usize), String> {
        let start = self.pos;
        let abs_col = self.consume('$');
        let mut name = String::new();
        while matches!(self.peek(), Some(c) if c.is_ascii_alphabetic()) {
            name.push(self.advance().unwrap().to_ascii_uppercase());
        }
        if name.is_empty() {
            return Err("Expected column letters in range".into());
        }
        let abs_row = self.consume('$');
        let mut row_s = String::new();
        while matches!(self.peek(), Some(c) if c.is_ascii_digit()) {
            row_s.push(self.advance().unwrap());
        }
        if row_s.is_empty() {
            return Err(format!("Expected row number after '{}' in range", name));
        }
        let end = self.pos;
        let col = col_letters_to_num(&name);
        let row: u32 = row_s
            .parse()
            .map_err(|e: std::num::ParseIntError| e.to_string())?;
        Ok((col, row, abs_col, abs_row, start, end))
    }

    /// Shared tail for the `$`-flagged, bare-reference, and sheet-qualified
    /// parse paths: given the already-parsed first corner (and an optional
    /// sheet qualifier already consumed by the caller), check for a trailing
    /// `:SECOND` range and record a `RefOccurrence` (`Cell` or `Range`) for
    /// whichever this turns out to be, alongside building the `FormulaExpr`.
    /// `corner1` is `(col, row, abs_col, abs_row, start, end)` -- the same
    /// shape `parse_ref_corner` returns -- where `start`/`end` cover the
    /// coordinate only, never `sheet`'s own span (see `RefOccurrence`'s doc
    /// comment). Bundled into one tuple rather than 6 separate parameters to
    /// keep this under clippy's too-many-arguments threshold.
    fn finish_ref(
        &mut self,
        corner1: (u32, u32, bool, bool, usize, usize),
        sheet: Option<SheetQualifier>,
    ) -> Result<FormulaExpr, String> {
        let (col, row, abs_col, abs_row, corner1_start, corner1_end) = corner1;
        self.skip_ws();
        let after_corner = self.pos;
        let second_corner = if self.consume(':') {
            self.skip_ws();
            self.parse_ref_corner().ok()
        } else {
            None
        };
        if let Some((c2, r2, abs_c2, abs_r2, c2_start, c2_end)) = second_corner {
            if self.refs.len() >= MAX_FORMULA_REFS {
                return Err(format!(
                    "Formula has too many references (maximum is {})",
                    MAX_FORMULA_REFS
                ));
            }
            self.refs.push(RefOccurrence::Range {
                span: (corner1_start, c2_end),
                c1: col,
                r1: row,
                abs_c1: abs_col,
                abs_r1: abs_row,
                c1_span: (corner1_start, corner1_end),
                c2,
                r2,
                abs_c2,
                abs_r2,
                c2_span: (c2_start, c2_end),
                sheet: sheet.clone(),
            });
            return Ok(FormulaExpr::Range {
                c1: col,
                r1: row,
                c2,
                r2,
                abs_c1: abs_col,
                abs_r1: abs_row,
                abs_c2,
                abs_r2,
                sheet,
            });
        }
        if self.refs.len() >= MAX_FORMULA_REFS {
            return Err(format!(
                "Formula has too many references (maximum is {})",
                MAX_FORMULA_REFS
            ));
        }
        self.pos = after_corner;
        self.refs.push(RefOccurrence::Cell {
            span: (corner1_start, corner1_end),
            col,
            row,
            abs_col,
            abs_row,
            sheet: sheet.clone(),
        });
        Ok(FormulaExpr::CellRef {
            col,
            row,
            abs_col,
            abs_row,
            sheet,
        })
    }

    /// Tentatively parses a `Sheet2!`/`'Sales 2026'!`/`'Bob''s Data'!` prefix.
    /// `!` never appears anywhere else in this grammar, so seeing it right
    /// after a candidate name is an unambiguous signal -- no other identifier
    /// (function name, boolean, bare name-reference) is ever legally followed
    /// by `!`. If no `!` follows, this was NOT a qualifier (just an identifier
    /// that happens to start where one could have): position is fully restored
    /// so the normal dispatch in `parse_primary` sees exactly what it would
    /// have without this check ever running.
    #[inline(never)]
    fn try_parse_sheet_qualifier(&mut self) -> Result<Option<SheetQualifier>, String> {
        let start = self.pos;
        if self.peek() == Some('\'') {
            self.advance();
            let mut raw = String::from("'");
            let mut normalized = String::new();
            loop {
                match self.peek() {
                    Some('\'') => {
                        self.advance();
                        raw.push('\'');
                        if self.peek() == Some('\'') {
                            // '' inside a quoted name -> a literal single quote.
                            self.advance();
                            raw.push('\'');
                            normalized.push('\'');
                        } else {
                            break; // the closing quote
                        }
                    }
                    Some(c) => {
                        self.advance();
                        raw.push(c);
                        normalized.push(c);
                    }
                    None => {
                        // An opened quote that's never closed isn't valid
                        // formula syntax under any interpretation -- report it
                        // rather than silently backtracking into more confusion.
                        return Err("Unterminated sheet name (missing closing ')".into());
                    }
                }
            }
            if self.peek() == Some('!') {
                let qualifier_end = self.pos;
                self.advance(); // consume '!'
                return Ok(Some(SheetQualifier {
                    raw_span: (start, qualifier_end),
                    raw_text: raw,
                    normalized_name: normalized,
                }));
            }
            // A quoted name not followed by '!' isn't valid formula syntax
            // either way (Excel formulas have no single-quoted string type) --
            // restore position and let normal dispatch produce its own error.
            self.pos = start;
            return Ok(None);
        }

        // Unicode-aware, unlike the rest of this parser's identifier grammar
        // (function/cell-ref letters are deliberately ASCII-only, since Excel
        // columns and function names always are) -- a plain non-ASCII sheet
        // name (e.g. Japanese) doesn't require quoting in real Excel, only
        // names with spaces or other special characters do.
        if matches!(self.peek(), Some(c) if c.is_alphabetic() || c == '_') {
            while matches!(self.peek(), Some(c) if c.is_alphanumeric() || c == '_') {
                self.advance();
            }
            // A 3D span `Sheet1:Sheet3!` (quoted spans `'Jan 1:Mar 3'!` are
            // handled above: a sheet name can't contain `:`).
            if self.peek() == Some(':') {
                let colon = self.pos;
                self.advance();
                if matches!(self.peek(), Some(c) if c.is_alphabetic() || c == '_') {
                    while matches!(self.peek(), Some(c) if c.is_alphanumeric() || c == '_') {
                        self.advance();
                    }
                    if self.peek() != Some('!') {
                        self.pos = colon;
                    }
                } else {
                    self.pos = colon;
                }
            }
            if self.peek() == Some('!') {
                let qualifier_end = self.pos;
                self.advance(); // consume '!'
                let raw: String = self.chars[start..qualifier_end].iter().collect();
                return Ok(Some(SheetQualifier {
                    raw_span: (start, qualifier_end),
                    raw_text: raw.clone(),
                    normalized_name: raw,
                }));
            }
            self.pos = start;
            return Ok(None);
        }

        Ok(None)
    }

    /// A whole-column (`A:C`, `$B:$B`) or whole-row (`2:5`, `$1:$1`) range,
    /// parsed into an ordinary `Range` spanning the full grid on the other
    /// axis (rows 1..=1,048,576 or columns 1..=16,384). Position is restored
    /// and `None` returned when the text isn't one.
    #[inline(never)]
    fn try_parse_whole_lines(
        &mut self,
        sheet: Option<SheetQualifier>,
    ) -> Result<Option<FormulaExpr>, String> {
        const MAX_ROW: u32 = 1_048_576;
        const MAX_COL: u32 = 16_384;
        let start = self.pos;
        // (is_column, absolute, index, span start, span end)
        let part = |p: &mut Self| -> Option<(bool, bool, u32, usize, usize)> {
            let s = p.pos;
            let abs = p.consume('$');
            let mut letters = String::new();
            while matches!(p.peek(), Some(c) if c.is_ascii_alphabetic()) {
                letters.push(p.advance().unwrap().to_ascii_uppercase());
            }
            let mut digits = String::new();
            while matches!(p.peek(), Some(c) if c.is_ascii_digit()) {
                digits.push(p.advance().unwrap());
            }
            match (letters.is_empty(), digits.is_empty()) {
                (false, true) if letters.len() <= 3 => {
                    let col = col_letters_to_num(&letters);
                    (1..=MAX_COL)
                        .contains(&col)
                        .then_some((true, abs, col, s, p.pos))
                }
                (true, false) => {
                    let row: u32 = digits.parse().ok()?;
                    (1..=MAX_ROW)
                        .contains(&row)
                        .then_some((false, abs, row, s, p.pos))
                }
                _ => None,
            }
        };
        let Some(first) = part(self) else {
            self.pos = start;
            return Ok(None);
        };
        if !self.consume(':') {
            self.pos = start;
            return Ok(None);
        }
        let Some(second) = part(self) else {
            self.pos = start;
            return Ok(None);
        };
        // `A:A(`, `A:AB1`, `1:2.5` etc. are not whole-line references.
        if first.0 != second.0
            || matches!(self.peek(), Some(c) if c.is_ascii_alphanumeric() || matches!(c, '(' | '_' | '.' | '$'))
        {
            self.pos = start;
            return Ok(None);
        }
        if self.refs.len() >= MAX_FORMULA_REFS {
            return Err(format!(
                "Formula has too many references (maximum is {})",
                MAX_FORMULA_REFS
            ));
        }
        let (lo, hi) = (first.2.min(second.2), first.2.max(second.2));
        let (c1, r1, c2, r2, abs_c1, abs_r1, abs_c2, abs_r2) = if first.0 {
            (lo, 1, hi, MAX_ROW, first.1, false, second.1, false)
        } else {
            (1, lo, MAX_COL, hi, false, first.1, false, second.1)
        };
        self.refs.push(RefOccurrence::Range {
            span: (first.3, second.4),
            c1,
            r1,
            abs_c1,
            abs_r1,
            c1_span: (first.3, first.4),
            c2,
            r2,
            abs_c2,
            abs_r2,
            c2_span: (second.3, second.4),
            sheet: sheet.clone(),
        });
        Ok(Some(FormulaExpr::Range {
            c1,
            r1,
            c2,
            r2,
            abs_c1,
            abs_r1,
            abs_c2,
            abs_r2,
            sheet,
        }))
    }

    /// Parses the `A1`/`A1:B10`/`$A$1:B$10` reference that must follow a
    /// sheet qualifier `try_parse_sheet_qualifier` already consumed -- always
    /// a cell/range reference, same as a range's second corner, so this reuses
    /// `parse_ref_corner` rather than the full identifier/function dispatch.
    fn parse_qualified_ref(&mut self, qualifier: SheetQualifier) -> Result<FormulaExpr, String> {
        if let Some(expr) = self.try_parse_whole_lines(Some(qualifier.clone()))? {
            return Ok(expr);
        }
        let corner1 = self.parse_ref_corner()?;
        self.finish_ref(corner1, Some(qualifier))
    }

    #[inline(never)]
    fn parse_ident_or_ref(&mut self) -> Result<FormulaExpr, String> {
        // Excel stores newer functions with a compatibility prefix in the
        // file (`_xlfn.XLOOKUP`, `_xlfn._xlws.FILTER`, `_xlpm.x` for LAMBDA
        // parameters); they mean the same function/name without it.
        loop {
            let rest: String = self.chars[self.pos..].iter().take(6).collect();
            let upper = rest.to_ascii_uppercase();
            if let Some(prefix) = ["_XLFN.", "_XLWS.", "_XLPM."]
                .iter()
                .find(|p| upper.starts_with(**p))
            {
                self.pos += prefix.len();
            } else {
                break;
            }
        }
        if self.peek() == Some('_') {
            return Err("Unexpected character: '_'".into());
        }
        let tok_start = self.pos;
        let abs_col = self.consume('$');
        let mut name = String::new();
        while matches!(self.peek(), Some(c) if c.is_ascii_alphabetic()) {
            name.push(self.advance().unwrap().to_ascii_uppercase());
        }
        // `Tax税率`: a name that starts in ASCII and continues in another script.
        if !abs_col && matches!(self.peek(), Some(c) if is_unicode_name_char(c)) {
            return self.parse_unicode_name(tok_start);
        }
        if abs_col && name.is_empty() {
            return Err("Expected column letters after '$'".into());
        }

        // A leading '$' can only start a cell reference, never a function name,
        // so dot-separated function names (MODE.MULT) don't apply here.
        if !abs_col {
            // Support dot-separated function names (e.g. MODE.MULT, NETWORKDAYS.INTL)
            while self.peek() == Some('.')
                && matches!(self.chars.get(self.pos + 1), Some(c) if c.is_ascii_alphanumeric())
            {
                name.push(self.advance().unwrap()); // consume '.'
                while matches!(self.peek(), Some(c) if c.is_ascii_alphanumeric()) {
                    name.push(self.advance().unwrap().to_ascii_uppercase());
                }
            }
        }

        let abs_row = self.consume('$');

        // Collect trailing digits: could be cell-ref row (A1) or part of function name (LOG10, ATAN2)
        let mut trailing_digits = String::new();
        while matches!(self.peek(), Some(c) if c.is_ascii_digit()) {
            trailing_digits.push(self.advance().unwrap());
        }

        // Some Excel function names contain digits in the middle of the name
        // (for example SUMX2MY2 and SUMX2PY2), unlike a cell reference whose
        // digits are its row suffix.  If the complete alphanumeric token is
        // followed by `(`, treat the suffix as part of the function name;
        // otherwise restore the position so A1-style references keep their
        // normal interpretation.
        if !abs_col && !trailing_digits.is_empty() {
            let continuation_start = self.pos;
            while matches!(self.peek(), Some(c) if c.is_ascii_alphanumeric() || c == '_') {
                self.advance();
            }
            let continuation_end = self.pos;
            let mut lookahead = self.pos;
            while matches!(self.chars.get(lookahead), Some(' ' | '\t')) {
                lookahead += 1;
            }
            if self.chars.get(lookahead) == Some(&'(') {
                name.push_str(&trailing_digits);
                name.extend(
                    self.chars[continuation_start..continuation_end]
                        .iter()
                        .map(|c| c.to_ascii_uppercase()),
                );
                trailing_digits.clear();
            } else {
                self.pos = continuation_start;
            }
        }

        if abs_col || abs_row {
            // A '$' was seen anywhere in this token: it can only be a cell
            // reference, never a function name (Excel identifiers never
            // contain '$').
            if trailing_digits.is_empty() {
                return Err(format!("Expected row number after '{}'", name));
            }
            let col = col_letters_to_num(&name);
            let row: u32 = trailing_digits
                .parse()
                .map_err(|e: std::num::ParseIntError| e.to_string())?;
            let corner1_end = self.pos;
            return self.finish_ref((col, row, abs_col, abs_row, tok_start, corner1_end), None);
        }

        if !trailing_digits.is_empty() {
            // Look ahead past whitespace: if '(' follows, the digits belong to the function name
            let mut tmp = self.pos;
            while tmp < self.chars.len() && matches!(self.chars[tmp], ' ' | '\t') {
                tmp += 1;
            }
            // A dot-qualified name (e.g. "A.A0") is always a function, never a cell ref.
            let is_dotted = name.contains('.');
            if is_dotted || self.chars.get(tmp) == Some(&'(') {
                // Function name includes trailing digits (e.g. LOG10, ATAN2, MODE.MULT)
                name.push_str(&trailing_digits);
                // Fall through to function-call handling below
            } else if col_letters_to_num(&name) > 16_384 {
                // `title1`: past the last column, so a defined name.
                name.push_str(&trailing_digits);
            } else {
                // Cell reference: name = column letters, trailing_digits = row number
                let col = col_letters_to_num(&name);
                let row: u32 = trailing_digits
                    .parse()
                    .map_err(|e: std::num::ParseIntError| e.to_string())?;
                let corner1_end = self.pos;
                return self.finish_ref((col, row, false, false, tok_start, corner1_end), None);
            }
        }

        // Function call: IDENT(...)
        self.skip_ws();
        if self.peek() == Some('(') {
            self.advance();
            let args = self.parse_argument_list()?;
            let function = FormulaExpr::FuncCall {
                name: name.clone(),
                args,
            };
            self.skip_ws();
            if name.eq_ignore_ascii_case("LAMBDA") && self.consume('(') {
                let call_args = self.parse_argument_list()?;
                return Ok(FormulaExpr::Call {
                    callee: Box::new(function),
                    args: call_args,
                });
            }
            return Ok(function);
        }

        // Boolean literals
        match name.as_str() {
            "TRUE" => return Ok(FormulaExpr::Bool(true)),
            "FALSE" => return Ok(FormulaExpr::Bool(false)),
            _ => {}
        }

        // Bare identifier not matching any known pattern → name reference for LET/LAMBDA
        Ok(FormulaExpr::FuncCall { name, args: vec![] })
    }

    /// A name that contains non-ASCII letters (Japanese, Chinese, Korean,
    /// accented Latin, ...). It can't be a cell reference or a built-in
    /// function, so it is a defined name, a LET/LAMBDA parameter, or a call
    /// of a LAMBDA bound to such a name.
    fn parse_unicode_name(&mut self, start: usize) -> Result<FormulaExpr, String> {
        self.pos = start;
        let mut name = String::new();
        while let Some(c) = self.peek() {
            if c.is_ascii_alphanumeric()
                || matches!(c, '_' | '.' | '\\' | '?')
                || is_unicode_name_char(c)
            {
                name.push(c.to_ascii_uppercase());
                self.advance();
            } else {
                break;
            }
        }
        self.skip_ws();
        if self.peek() == Some('(') {
            self.advance();
            let args = self.parse_argument_list()?;
            return Ok(FormulaExpr::FuncCall { name, args });
        }
        Ok(FormulaExpr::FuncCall { name, args: vec![] })
    }

    fn parse_argument_list(&mut self) -> Result<Vec<FormulaExpr>, String> {
        let mut args = vec![];
        let mut needs_argument = false;
        self.skip_ws();
        loop {
            self.skip_ws();
            if self.peek() == Some(')') {
                if needs_argument {
                    args.push(FormulaExpr::Omitted);
                }
                self.advance();
                return Ok(args);
            }
            if self.peek() == Some(',') {
                args.push(FormulaExpr::Omitted);
                self.advance();
                needs_argument = true;
                self.skip_ws();
                continue;
            }
            args.push(self.parse_nested_expr()?);
            self.skip_ws();
            if self.consume(',') {
                needs_argument = true;
                self.skip_ws();
            } else {
                if !self.consume(')') {
                    return Err("Expected ')' after arguments".into());
                }
                return Ok(args);
            }
        }
    }
}

/// The internal name of a reference union, `(A1,B1)`: no identifier starts
/// with `{`.
pub const UNION_FN: &str = "{UNION";

/// Parser representation of a range ending at an INDEX reference.
pub(crate) const INDEX_RANGE_FN: &str = "{INDEX_RANGE";

/// Name of the zero-row-call wrapper an array constant parses into; see
/// `FormulaParser::parse_array_constant`.
pub(crate) const ARRAY_LITERAL_FN: &str = "{ARRAY}";
/// Name of one array-constant row; see `ARRAY_LITERAL_FN`.
pub(crate) const ARRAY_ROW_FN: &str = "{ROW}";

/// Error literals accepted in formulas, longest first where one is a prefix.
pub(crate) const ERROR_LITERALS: [&str; 7] = [
    "#DIV/0!", "#VALUE!", "#NAME?", "#NULL!", "#NUM!", "#REF!", "#N/A",
];

/// A letter outside ASCII, which Excel allows anywhere in a defined name.
fn is_unicode_name_char(c: char) -> bool {
    !c.is_ascii() && c.is_alphanumeric()
}

fn col_letters_to_num(s: &str) -> u32 {
    s.chars().fold(0u32, |acc, c| {
        let digit = (c as u32).saturating_sub('A' as u32).saturating_add(1);
        acc.saturating_mul(26).saturating_add(digit)
    })
}

/// Parse an Excel formula string (with or without a leading `=`).
pub fn parse(formula: &str) -> Result<FormulaExpr, String> {
    parse_with_refs(formula).map(|(expr, _)| expr)
}

/// Parse an Excel formula string, also returning every cell/range reference
/// literally present in it (`RefOccurrence`), each with its exact char-offset
/// span. Spans are relative to `formula.trim().trim_start_matches('=')` --
/// the same normalization `parse` applies -- not to `formula` as passed in.
/// `CellContent::formula` doesn't consistently carry a leading `=` (an XLSX-
/// loaded formula never does; a VBA/Python-set one often does -- see
/// `xlsx_cell_xml`'s defensive `.trim().trim_start_matches('=')` in
/// `src/lib.rs`), so a caller that needs to splice a rewritten span back into
/// the original stored string must apply the same normalization first.
pub fn parse_with_refs(formula: &str) -> Result<(FormulaExpr, Vec<RefOccurrence>), String> {
    let input = formula.trim().trim_start_matches('=');
    if input.len() > MAX_FORMULA_BYTES {
        return Err(format!(
            "Formula is too long ({} bytes; maximum is {})",
            input.len(),
            MAX_FORMULA_BYTES
        ));
    }
    let mut p = FormulaParser::new(input);
    let expr = p.parse_expr()?;
    p.skip_ws();
    if p.pos < p.chars.len() {
        Err(format!(
            "Unexpected input at position {}: '{}'",
            p.pos,
            p.chars[p.pos..].iter().collect::<String>()
        ))
    } else {
        let mut nodes = 0usize;
        validate_expr_shape(&expr, 0, &mut nodes)?;
        Ok((expr, p.refs))
    }
}

fn validate_expr_shape(expr: &FormulaExpr, depth: usize, nodes: &mut usize) -> Result<(), String> {
    *nodes = (*nodes)
        .checked_add(1)
        .ok_or_else(|| "Formula AST node count overflows usize".to_string())?;
    if *nodes > MAX_FORMULA_NODES {
        return Err(format!(
            "Formula AST is too large (maximum is {} nodes)",
            MAX_FORMULA_NODES
        ));
    }
    if depth > MAX_FORMULA_DEPTH {
        return Err(format!(
            "Formula AST exceeds the maximum depth of {}",
            MAX_FORMULA_DEPTH
        ));
    }
    match expr {
        FormulaExpr::BinOp { lhs, rhs, .. } => {
            validate_expr_shape(lhs, depth + 1, nodes)?;
            validate_expr_shape(rhs, depth + 1, nodes)?;
        }
        FormulaExpr::UnaryMinus(inner) => validate_expr_shape(inner, depth + 1, nodes)?,
        FormulaExpr::FuncCall { args, .. } => {
            for arg in args {
                validate_expr_shape(arg, depth + 1, nodes)?;
            }
        }
        FormulaExpr::Call { callee, args } => {
            validate_expr_shape(callee, depth + 1, nodes)?;
            for arg in args {
                validate_expr_shape(arg, depth + 1, nodes)?;
            }
        }
        FormulaExpr::Number(_)
        | FormulaExpr::Str(_)
        | FormulaExpr::Bool(_)
        | FormulaExpr::Omitted
        | FormulaExpr::CellRef { .. }
        | FormulaExpr::Range { .. } => {}
    }
    Ok(())
}

/// `text`, a number literal, with every significant digit past the 15th
/// turned into 0.
fn keep_15_digits(text: &str) -> std::borrow::Cow<'_, str> {
    let mantissa = text.find(['e', 'E']).unwrap_or(text.len());
    let significant = text[..mantissa]
        .bytes()
        .filter(u8::is_ascii_digit)
        .skip_while(|&d| d == b'0')
        .count();
    if significant <= 15 {
        return text.into();
    }
    let mut seen = 0;
    text.char_indices()
        .map(|(i, c)| {
            if i < mantissa && c.is_ascii_digit() && (seen > 0 || c != '0') {
                seen += 1;
                if seen > 15 {
                    return '0';
                }
            }
            c
        })
        .collect::<String>()
        .into()
}

/// The cells a plain reference covers, as `(c1, r1, c2, r2, sheet)`.
fn area(expr: &FormulaExpr) -> Option<(u32, u32, u32, u32, Option<&SheetQualifier>)> {
    match expr {
        FormulaExpr::CellRef {
            col, row, sheet, ..
        } => Some((*col, *row, *col, *row, sheet.as_ref())),
        FormulaExpr::Range {
            c1,
            r1,
            c2,
            r2,
            sheet,
            ..
        } => Some((
            *c1.min(c2),
            *r1.min(r2),
            *c1.max(c2),
            *r1.max(r2),
            sheet.as_ref(),
        )),
        _ => None,
    }
}

/// Bounds every potential cell read by a range with an INDEX endpoint.
pub(crate) fn index_range_envelope(name: &str, args: &[FormulaExpr]) -> Option<FormulaExpr> {
    if name != INDEX_RANGE_FN {
        return None;
    }
    let [left, FormulaExpr::FuncCall { args: index, .. }] = args else {
        return None;
    };
    let left = area(left)?;
    let right = area(index.first()?)?;
    let sheet_name = |qualifier: Option<&SheetQualifier>| {
        qualifier.map(|sheet| sheet.normalized_name.to_lowercase())
    };
    if sheet_name(left.4) != sheet_name(right.4) {
        return None;
    }
    Some(FormulaExpr::Range {
        c1: left.0.min(right.0),
        r1: left.1.min(right.1),
        c2: left.2.max(right.2),
        r2: left.3.max(right.3),
        abs_c1: false,
        abs_r1: false,
        abs_c2: false,
        abs_r2: false,
        sheet: left.4.cloned(),
    })
}

fn is_reference(expr: &FormulaExpr) -> bool {
    area(expr).is_some()
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    // 3.14 is an arbitrary decimal test value for number-literal parsing, not π.
    #[allow(clippy::approx_constant)]
    fn test_number() {
        assert_eq!(parse("=42").unwrap(), FormulaExpr::Number(42.0));
        assert_eq!(parse("3.14").unwrap(), FormulaExpr::Number(3.14));
    }

    #[test]
    fn power_percent_and_unary_precedence() {
        // -2^2 is (-2)^2 in Excel; ^ is left-associative.
        assert_eq!(
            parse("=-2^2").unwrap(),
            FormulaExpr::FuncCall {
                name: "POWER".into(),
                args: vec![
                    FormulaExpr::UnaryMinus(Box::new(FormulaExpr::Number(2.0))),
                    FormulaExpr::Number(2.0),
                ],
            }
        );
        assert!(parse("=2^3^2").is_ok());
        assert!(parse("=--A1%").is_ok());
        assert!(parse("=A1 %").is_ok());
    }

    #[test]
    fn error_literals_array_constants_and_file_prefixes() {
        for ok in [
            "=#N/A",
            "=IFERROR(#DIV/0!,#VALUE!)",
            "=ISREF(#REF!)+ISERR(#NAME?)+ISERR(#NUM!)+ISERR(#NULL!)",
            "={1,-2.5;\"a\",TRUE}",
            "={#N/A,1}",
            "=_xlfn.XLOOKUP(1,A1:A2,B1:B2)",
            "=_xlfn._xlws.FILTER(A1:A3,A1:A3>1)",
            "=_xlfn.LAMBDA(_xlpm.x,_xlpm.x+1)(2)",
        ] {
            assert!(parse(ok).is_ok(), "{ok}: {:?}", parse(ok));
        }
        for bad in ["={1,2;3}", "={A1}", "={1,2", "=#BOGUS!", "=_foo(1)"] {
            assert!(parse(bad).is_err(), "{bad} should not parse");
        }
    }

    #[test]
    fn whole_column_and_row_ranges() {
        let FormulaExpr::FuncCall { args, .. } = parse("=SUM(B:$D)").unwrap() else {
            panic!("expected SUM")
        };
        assert!(matches!(
            args[0],
            FormulaExpr::Range {
                c1: 2,
                r1: 1,
                c2: 4,
                r2: 1_048_576,
                abs_c2: true,
                ..
            }
        ));
        let FormulaExpr::FuncCall { args, .. } = parse("=SUM(3:$5)").unwrap() else {
            panic!("expected SUM")
        };
        assert!(matches!(
            args[0],
            FormulaExpr::Range {
                c1: 1,
                r1: 3,
                c2: 16_384,
                r2: 5,
                abs_r2: true,
                ..
            }
        ));
        assert!(matches!(
            parse("='My Sheet'!A:A").unwrap(),
            FormulaExpr::Range {
                sheet: Some(_),
                r2: 1_048_576,
                ..
            }
        ));
        // Not whole-line references.
        assert!(parse("=A1:B2").is_ok());
        assert!(parse("=A:1").is_err());
        assert!(parse("=XFE:XFE").is_err());
        assert!(parse("=0:1").is_err());
    }

    #[test]
    fn test_string() {
        assert_eq!(
            parse("=\"hello\"").unwrap(),
            FormulaExpr::Str("hello".into())
        );
    }

    #[test]
    fn test_bool() {
        assert_eq!(parse("=TRUE").unwrap(), FormulaExpr::Bool(true));
        assert_eq!(parse("=FALSE").unwrap(), FormulaExpr::Bool(false));
    }

    #[test]
    fn test_omitted_argument_slots() {
        assert_eq!(
            parse("=CHOOSE(1,,3)").unwrap(),
            FormulaExpr::FuncCall {
                name: "CHOOSE".into(),
                args: vec![
                    FormulaExpr::Number(1.0),
                    FormulaExpr::Omitted,
                    FormulaExpr::Number(3.0),
                ],
            }
        );
        assert_eq!(
            parse("=CHOOSE(,2,)").unwrap(),
            FormulaExpr::FuncCall {
                name: "CHOOSE".into(),
                args: vec![
                    FormulaExpr::Omitted,
                    FormulaExpr::Number(2.0),
                    FormulaExpr::Omitted,
                ],
            }
        );
        assert!(matches!(
            parse("=LAMBDA(x,x+1)(2)").unwrap(),
            FormulaExpr::Call { .. }
        ));
    }

    #[test]
    fn test_cell_ref() {
        assert_eq!(
            parse("=A1").unwrap(),
            FormulaExpr::CellRef {
                col: 1,
                row: 1,
                abs_col: false,
                abs_row: false,
                sheet: None,
            }
        );
        assert_eq!(
            parse("=B3").unwrap(),
            FormulaExpr::CellRef {
                col: 2,
                row: 3,
                abs_col: false,
                abs_row: false,
                sheet: None,
            }
        );
        assert_eq!(
            parse("=AA1").unwrap(),
            FormulaExpr::CellRef {
                col: 27,
                row: 1,
                abs_col: false,
                abs_row: false,
                sheet: None,
            }
        );
    }

    #[test]
    fn test_range() {
        assert_eq!(
            parse("=A1:B10").unwrap(),
            FormulaExpr::Range {
                c1: 1,
                r1: 1,
                c2: 2,
                r2: 10,
                abs_c1: false,
                abs_r1: false,
                abs_c2: false,
                abs_r2: false,
                sheet: None,
            }
        );
    }

    #[test]
    fn test_absolute_cell_ref() {
        assert_eq!(
            parse("=$A$1").unwrap(),
            FormulaExpr::CellRef {
                col: 1,
                row: 1,
                abs_col: true,
                abs_row: true,
                sheet: None,
            }
        );
        assert_eq!(
            parse("=A$1").unwrap(),
            FormulaExpr::CellRef {
                col: 1,
                row: 1,
                abs_col: false,
                abs_row: true,
                sheet: None,
            }
        );
        assert_eq!(
            parse("=$A1").unwrap(),
            FormulaExpr::CellRef {
                col: 1,
                row: 1,
                abs_col: true,
                abs_row: false,
                sheet: None,
            }
        );
    }

    #[test]
    fn test_absolute_range_mixed_corners() {
        assert_eq!(
            parse("=$A1:B$10").unwrap(),
            FormulaExpr::Range {
                c1: 1,
                r1: 1,
                c2: 2,
                r2: 10,
                abs_c1: true,
                abs_r1: false,
                abs_c2: false,
                abs_r2: true,
                sheet: None,
            }
        );
        assert_eq!(
            parse("=$A$1:$B$10").unwrap(),
            FormulaExpr::Range {
                c1: 1,
                r1: 1,
                c2: 2,
                r2: 10,
                abs_c1: true,
                abs_r1: true,
                abs_c2: true,
                abs_r2: true,
                sheet: None,
            }
        );
    }

    #[test]
    fn test_absolute_ref_errors() {
        assert!(parse("=$1").is_err());
        assert!(parse("=$A").is_err());
        assert!(parse("=A1:$B").is_err());
    }

    #[test]
    fn test_refs_single_cell_span() {
        let (_, refs) = parse_with_refs("=A1+1").unwrap();
        assert_eq!(
            refs,
            vec![RefOccurrence::Cell {
                span: (0, 2),
                col: 1,
                row: 1,
                abs_col: false,
                abs_row: false,
                sheet: None,
            }]
        );
        // The span must index exactly "A1" in the normalized (post `=`-strip) text.
        let input = "A1+1";
        let (start, end) = (0, 2);
        assert_eq!(&input[start..end], "A1");
    }

    #[test]
    fn test_refs_absolute_cell_span() {
        let (_, refs) = parse_with_refs("=1+$A$1").unwrap();
        assert_eq!(
            refs,
            vec![RefOccurrence::Cell {
                span: (2, 6),
                col: 1,
                row: 1,
                abs_col: true,
                abs_row: true,
                sheet: None,
            }]
        );
        let input = "1+$A$1";
        assert_eq!(&input[2..6], "$A$1");
    }

    #[test]
    fn test_refs_range_spans() {
        let (_, refs) = parse_with_refs("=SUM($A1:B$10)").unwrap();
        assert_eq!(
            refs,
            vec![RefOccurrence::Range {
                span: (4, 12),
                c1: 1,
                r1: 1,
                abs_c1: true,
                abs_r1: false,
                c1_span: (4, 7),
                c2: 2,
                r2: 10,
                abs_c2: false,
                abs_r2: true,
                c2_span: (8, 12),
                sheet: None,
            }]
        );
        let input = "SUM($A1:B$10)";
        assert_eq!(&input[4..12], "$A1:B$10");
        assert_eq!(&input[4..7], "$A1");
        assert_eq!(&input[8..12], "B$10");
    }

    #[test]
    fn test_refs_multiple_occurrences_in_expression() {
        let (_, refs) = parse_with_refs("=A1+B2*SUM(C1:D2)").unwrap();
        let input = "A1+B2*SUM(C1:D2)";
        let span_of = |r: &RefOccurrence| match r {
            RefOccurrence::Cell { span, .. } => *span,
            RefOccurrence::Range { span, .. } => *span,
        };
        assert_eq!(refs.len(), 3);
        let (s0, e0) = span_of(&refs[0]);
        let (s1, e1) = span_of(&refs[1]);
        let (s2, e2) = span_of(&refs[2]);
        assert_eq!(&input[s0..e0], "A1");
        assert_eq!(&input[s1..e1], "B2");
        assert_eq!(&input[s2..e2], "C1:D2");
    }

    #[test]
    fn test_arithmetic() {
        assert_eq!(
            parse("=1+2*3").unwrap(),
            FormulaExpr::BinOp {
                op: BinOpKind::Add,
                lhs: Box::new(FormulaExpr::Number(1.0)),
                rhs: Box::new(FormulaExpr::BinOp {
                    op: BinOpKind::Mul,
                    lhs: Box::new(FormulaExpr::Number(2.0)),
                    rhs: Box::new(FormulaExpr::Number(3.0)),
                }),
            }
        );
    }

    #[test]
    fn test_function_call() {
        let expr = parse("=SUM(A1:A3)").unwrap();
        assert_eq!(
            expr,
            FormulaExpr::FuncCall {
                name: "SUM".into(),
                args: vec![FormulaExpr::Range {
                    c1: 1,
                    r1: 1,
                    c2: 1,
                    r2: 3,
                    abs_c1: false,
                    abs_r1: false,
                    abs_c2: false,
                    abs_r2: false,
                    sheet: None,
                }],
            }
        );
    }

    #[test]
    fn test_if_function() {
        let expr = parse("=IF(A1>0,B1,0)").unwrap();
        assert!(matches!(expr, FormulaExpr::FuncCall { ref name, .. } if name == "IF"));
    }

    #[test]
    fn test_concat() {
        let expr = parse("=\"A\"&\"B\"").unwrap();
        assert_eq!(
            expr,
            FormulaExpr::BinOp {
                op: BinOpKind::Concat,
                lhs: Box::new(FormulaExpr::Str("A".into())),
                rhs: Box::new(FormulaExpr::Str("B".into())),
            }
        );
    }

    #[test]
    fn test_unary_minus() {
        assert_eq!(
            parse("=-1").unwrap(),
            FormulaExpr::UnaryMinus(Box::new(FormulaExpr::Number(1.0)))
        );
    }

    #[test]
    fn test_parentheses() {
        assert_eq!(
            parse("=(1+2)*3").unwrap(),
            FormulaExpr::BinOp {
                op: BinOpKind::Mul,
                lhs: Box::new(FormulaExpr::BinOp {
                    op: BinOpKind::Add,
                    lhs: Box::new(FormulaExpr::Number(1.0)),
                    rhs: Box::new(FormulaExpr::Number(2.0)),
                }),
                rhs: Box::new(FormulaExpr::Number(3.0)),
            }
        );
    }

    #[test]
    fn test_dot_function_name() {
        let expr = parse("=MODE.MULT(1,2,2)").unwrap();
        assert!(matches!(expr, FormulaExpr::FuncCall { ref name, .. } if name == "MODE.MULT"));

        let expr = parse("=T.DIST.2T(2,10)").unwrap();
        assert!(matches!(expr, FormulaExpr::FuncCall { ref name, .. } if name == "T.DIST.2T"));
    }

    #[test]
    fn test_function_name_with_digits() {
        // LOG10 and ATAN2 have digits in their names; must not be mistaken for cell references
        let expr = parse("=LOG10(100)").unwrap();
        assert!(matches!(expr, FormulaExpr::FuncCall { ref name, .. } if name == "LOG10"));

        let expr = parse("=ATAN2(1,1)").unwrap();
        assert!(matches!(expr, FormulaExpr::FuncCall { ref name, .. } if name == "ATAN2"));

        let expr = parse("=SUMX2MY2(A1:A3,B1:B3)").unwrap();
        assert!(matches!(expr, FormulaExpr::FuncCall { ref name, .. } if name == "SUMX2MY2"));

        // Cell references with the same letter+digit pattern must still work
        assert_eq!(
            parse("=A1").unwrap(),
            FormulaExpr::CellRef {
                col: 1,
                row: 1,
                abs_col: false,
                abs_row: false,
                sheet: None,
            }
        );
        assert_eq!(
            parse("=B10").unwrap(),
            FormulaExpr::CellRef {
                col: 2,
                row: 10,
                abs_col: false,
                abs_row: false,
                sheet: None,
            }
        );
    }

    // ── 0.14.0-A2: sheet-qualified references ────────────────────────────

    #[test]
    fn test_qualified_cell_ref() {
        let expr = parse("=Sheet2!A1").unwrap();
        match expr {
            FormulaExpr::CellRef {
                col,
                row,
                abs_col,
                abs_row,
                sheet,
            } => {
                assert_eq!((col, row, abs_col, abs_row), (1, 1, false, false));
                let q = sheet.expect("expected a sheet qualifier");
                assert_eq!(q.normalized_name, "Sheet2");
                assert_eq!(q.raw_text, "Sheet2");
            }
            other => panic!("expected qualified CellRef, got {other:?}"),
        }
    }

    #[test]
    fn test_qualified_range_ref() {
        let expr = parse("=Sheet2!A1:B10").unwrap();
        match expr {
            FormulaExpr::Range {
                c1,
                r1,
                c2,
                r2,
                sheet,
                ..
            } => {
                assert_eq!((c1, r1, c2, r2), (1, 1, 2, 10));
                assert_eq!(sheet.unwrap().normalized_name, "Sheet2");
            }
            other => panic!("expected qualified Range, got {other:?}"),
        }
    }

    #[test]
    fn test_qualified_ref_with_mixed_dollar_signs() {
        let expr = parse("=Sheet2!$A1:B$10").unwrap();
        match expr {
            FormulaExpr::Range {
                abs_c1,
                abs_r1,
                abs_c2,
                abs_r2,
                sheet,
                ..
            } => {
                assert_eq!((abs_c1, abs_r1, abs_c2, abs_r2), (true, false, false, true));
                assert!(sheet.is_some());
            }
            other => panic!("expected Range, got {other:?}"),
        }
    }

    #[test]
    fn test_quoted_sheet_qualifier() {
        let expr = parse("='Sales 2026'!A1").unwrap();
        match expr {
            FormulaExpr::CellRef { sheet, .. } => {
                let q = sheet.unwrap();
                assert_eq!(q.normalized_name, "Sales 2026");
                assert_eq!(q.raw_text, "'Sales 2026'");
            }
            other => panic!("expected CellRef, got {other:?}"),
        }
    }

    #[test]
    fn test_quoted_sheet_qualifier_with_escaped_apostrophe() {
        let expr = parse("='Bob''s Data'!A1").unwrap();
        match expr {
            FormulaExpr::CellRef { sheet, .. } => {
                let q = sheet.unwrap();
                assert_eq!(q.normalized_name, "Bob's Data");
                assert_eq!(q.raw_text, "'Bob''s Data'");
            }
            other => panic!("expected CellRef, got {other:?}"),
        }
    }

    #[test]
    fn test_multiple_qualified_and_unqualified_refs_in_one_formula() {
        let expr = parse("=Sheet1!A1+A1+Sheet2!B2").unwrap();
        assert!(matches!(expr, FormulaExpr::BinOp { .. }));
    }

    #[test]
    fn test_sheet_qualifier_inside_a_string_literal_is_not_a_reference() {
        let (expr, refs) = parse_with_refs("=\"Sheet2!A1\"").unwrap();
        assert_eq!(expr, FormulaExpr::Str("Sheet2!A1".to_string()));
        assert!(refs.is_empty());
    }

    #[test]
    fn test_qualified_ref_inside_unknown_function_call() {
        let expr = parse("=UNKNOWNFUNC(Sheet2!A1)").unwrap();
        match expr {
            FormulaExpr::FuncCall { name, args } => {
                assert_eq!(name, "UNKNOWNFUNC");
                assert_eq!(args.len(), 1);
                assert!(matches!(
                    &args[0],
                    FormulaExpr::CellRef { sheet: Some(_), .. }
                ));
            }
            other => panic!("expected FuncCall, got {other:?}"),
        }
    }

    #[test]
    fn test_external_workbook_reference_is_a_parse_error() {
        assert!(parse("=[Book2.xlsx]Sheet1!A1").is_err());
    }

    #[test]
    fn test_3d_reference_parses_as_a_span_qualifier() {
        for (src, span) in [
            ("=SUM(Sheet1:Sheet3!A1)", "Sheet1:Sheet3"),
            ("=SUM('Jan 1:Mar 3'!B2:C4)", "Jan 1:Mar 3"),
        ] {
            let FormulaExpr::FuncCall { args, .. } = parse(src).unwrap() else {
                panic!("{src}");
            };
            let (FormulaExpr::CellRef { sheet, .. } | FormulaExpr::Range { sheet, .. }) = &args[0]
            else {
                panic!("{src}");
            };
            assert_eq!(sheet.as_ref().unwrap().normalized_name, span, "{src}");
        }
        // `A1:B2` and a name followed by `:` without `!` are unaffected.
        assert!(matches!(
            parse("=A1:B2").unwrap(),
            FormulaExpr::Range { sheet: None, .. }
        ));
    }

    #[test]
    fn test_qualifier_and_coordinate_spans_are_accurate() {
        let (_, refs) = parse_with_refs("=Sheet2!A1").unwrap();
        match &refs[0] {
            RefOccurrence::Cell { span, sheet, .. } => {
                let q = sheet.as_ref().unwrap();
                let input = "Sheet2!A1";
                assert_eq!(&input[q.raw_span.0..q.raw_span.1], "Sheet2");
                assert_eq!(&input[span.0..span.1], "A1");
            }
            other => panic!("expected Cell occurrence, got {other:?}"),
        }
    }

    #[test]
    fn test_non_ascii_sheet_name_qualifier() {
        let formula = "=売上!A1";
        let (_, refs) = parse_with_refs(formula).unwrap();
        match &refs[0] {
            RefOccurrence::Cell { sheet, .. } => {
                let q = sheet.as_ref().unwrap();
                assert_eq!(q.normalized_name, "売上");
                // Char-based slicing, not byte slicing: a Japanese sheet name
                // is multi-byte in UTF-8, so &str[..] byte-slicing at these
                // char-offsets would panic or mis-slice.
                let chars: Vec<char> = formula.trim_start_matches('=').chars().collect();
                let sliced: String = chars[q.raw_span.0..q.raw_span.1].iter().collect();
                assert_eq!(sliced, "売上");
            }
            other => panic!("expected Cell occurrence, got {other:?}"),
        }
    }

    #[test]
    fn formula_limits_reject_excessive_input_length() {
        let input = "1".repeat(MAX_FORMULA_BYTES + 1);
        let error = parse(&input).unwrap_err();
        assert!(error.contains("too long"));
    }

    #[test]
    fn formula_limits_reject_excessive_nesting_before_stack_growth() {
        let within_limit = format!(
            "{}1{}",
            "(".repeat(MAX_FORMULA_DEPTH),
            ")".repeat(MAX_FORMULA_DEPTH)
        );
        assert!(matches!(parse(&within_limit), Ok(FormulaExpr::Number(1.0))));
        let input = format!(
            "{}1{}",
            "(".repeat(MAX_FORMULA_DEPTH + 1),
            ")".repeat(MAX_FORMULA_DEPTH + 1)
        );
        let error = parse(&input).unwrap_err();
        assert!(error.contains("nesting"));
    }
}
