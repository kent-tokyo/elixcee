pub mod ast;
pub use ast::*;

const MAX_VBA_SOURCE_BYTES: usize = 4 * 1024 * 1024;
const MAX_VBA_IDENTIFIER_CHARS: usize = 1_024;
const MAX_VBA_TOKENS: usize = 1_000_000;

// ── Tokenizer ─────────────────────────────────────────────────────────────────

#[derive(Debug, Clone, PartialEq)]
enum Tok {
    Int(i64),
    Float(f64),
    Str(String),
    DateLit(String), // `#1/2/2020#`, evaluated through CDate
    Ident(String),   // always lowercase
    // Comparison operators
    Eq,
    Ne,
    Lt,
    Le,
    Gt,
    Ge,
    // Arithmetic / string
    Plus,
    Minus,
    Star,
    Slash,
    Amp,
    Backslash, // integer division (`\`)
    Caret,     // exponentiation (`^`)
    // Punctuation
    LParen,
    RParen,
    Comma,
    Dot,
    ColonEq,
    Colon,
    // End of line
    Newline,
    Eof,
}

type TokenizeOutput = (Vec<Tok>, Vec<(u32, u32)>);
type ParsedParams = (Vec<String>, Vec<Option<String>>, Vec<ParamMode>);

fn tokenize(input: &str) -> Result<TokenizeOutput, String> {
    let chars: Vec<char> = input.chars().collect();
    let mut pos = 0;
    let mut toks: Vec<Tok> = Vec::new();
    // Parallel (start, end) char-offset span per token in `toks`.
    let mut spans: Vec<(u32, u32)> = Vec::new();

    macro_rules! ch {
        () => {
            chars[pos]
        };
    }

    while pos < chars.len() {
        let tok_start = pos;
        match chars[pos] {
            ' ' | '\t' => {
                pos += 1;
            }
            '\'' => {
                while pos < chars.len() && chars[pos] != '\n' && chars[pos] != '\r' {
                    pos += 1;
                }
            }
            '\r' => {
                pos += 1;
                if pos < chars.len() && chars[pos] == '\n' {
                    pos += 1;
                }
                push_nl(&mut toks);
            }
            '\n' => {
                pos += 1;
                push_nl(&mut toks);
            }
            '"' => {
                pos += 1;
                let mut s = String::new();
                loop {
                    if pos >= chars.len() {
                        break;
                    }
                    if chars[pos] == '"' {
                        pos += 1;
                        if pos < chars.len() && chars[pos] == '"' {
                            s.push('"');
                            pos += 1;
                        } else {
                            break;
                        }
                    } else {
                        s.push(chars[pos]);
                        pos += 1;
                    }
                }
                toks.push(Tok::Str(s));
            }
            '<' => {
                pos += 1;
                if pos < chars.len() && ch!() == '>' {
                    pos += 1;
                    toks.push(Tok::Ne);
                } else if pos < chars.len() && ch!() == '=' {
                    pos += 1;
                    toks.push(Tok::Le);
                } else {
                    toks.push(Tok::Lt);
                }
            }
            '>' => {
                pos += 1;
                if pos < chars.len() && ch!() == '=' {
                    pos += 1;
                    toks.push(Tok::Ge);
                } else {
                    toks.push(Tok::Gt);
                }
            }
            '=' => {
                pos += 1;
                toks.push(Tok::Eq);
            }
            '+' => {
                pos += 1;
                toks.push(Tok::Plus);
            }
            '-' => {
                pos += 1;
                toks.push(Tok::Minus);
            }
            '*' => {
                pos += 1;
                toks.push(Tok::Star);
            }
            '/' => {
                pos += 1;
                toks.push(Tok::Slash);
            }
            '&' => {
                pos += 1;
                toks.push(Tok::Amp);
            }
            '\\' => {
                pos += 1;
                toks.push(Tok::Backslash);
            }
            '^' => {
                pos += 1;
                toks.push(Tok::Caret);
            }
            '#' if date_literal_end(&chars, pos).is_some() => {
                let end = date_literal_end(&chars, pos).unwrap_or(pos);
                let text: String = chars[pos + 1..end].iter().collect();
                pos = end + 1;
                toks.push(Tok::DateLit(text.trim().to_string()));
            }
            '(' => {
                pos += 1;
                toks.push(Tok::LParen);
            }
            ')' => {
                pos += 1;
                toks.push(Tok::RParen);
            }
            ',' => {
                pos += 1;
                toks.push(Tok::Comma);
            }
            '.' => {
                pos += 1;
                toks.push(Tok::Dot);
            }
            ':' => {
                pos += 1;
                if pos < chars.len() && ch!() == '=' {
                    pos += 1;
                    toks.push(Tok::ColonEq);
                } else {
                    toks.push(Tok::Colon);
                }
            }
            '_' => {
                // Line continuation: _ at end of line
                pos += 1;
                while pos < chars.len() && (chars[pos] == ' ' || chars[pos] == '\t') {
                    pos += 1;
                }
                if pos < chars.len() && (chars[pos] == '\n' || chars[pos] == '\r') {
                    if chars[pos] == '\r' {
                        pos += 1;
                    }
                    if pos < chars.len() && chars[pos] == '\n' {
                        pos += 1;
                    }
                    // continuation: don't emit Newline, keep parsing next line
                }
            }
            c if c.is_ascii_digit() => {
                let start = pos;
                while pos < chars.len() && chars[pos].is_ascii_digit() {
                    pos += 1;
                }
                let mut is_float = false;
                if pos < chars.len()
                    && chars[pos] == '.'
                    && pos + 1 < chars.len()
                    && chars[pos + 1].is_ascii_digit()
                {
                    pos += 1;
                    while pos < chars.len() && chars[pos].is_ascii_digit() {
                        pos += 1;
                    }
                    is_float = true;
                }
                // Scientific notation: `1E3`, `1.5E-2`, `2e+10`.
                if pos < chars.len() && matches!(chars[pos], 'e' | 'E') {
                    let sign = usize::from(matches!(chars.get(pos + 1), Some('+' | '-')));
                    if chars.get(pos + 1 + sign).is_some_and(char::is_ascii_digit) {
                        pos += 1 + sign;
                        while pos < chars.len() && chars[pos].is_ascii_digit() {
                            pos += 1;
                        }
                        is_float = true;
                    }
                }
                if is_float {
                    let s: String = chars[start..pos].iter().collect();
                    let value: f64 = s.parse().unwrap_or(f64::INFINITY);
                    if !value.is_finite() {
                        return Err(format!("Overflow: numeric literal {s} is too large"));
                    }
                    toks.push(Tok::Float(value));
                } else {
                    let s: String = chars[start..pos].iter().collect();
                    // A literal wider than i64 — reuse the existing Float
                    // representation (the branch just above) rather than adding a
                    // new error path. f64::parse on an all-digit string never
                    // errors, so this can't panic the way the previous
                    // unconditional Int unwrap() did (found by fuzz_vba_parser).
                    match s.parse::<i64>() {
                        Ok(n) => toks.push(Tok::Int(n)),
                        Err(_) => toks.push(Tok::Float(s.parse().unwrap())),
                    }
                }
            }
            // VBA identifiers may use any letter of the code page, so Japanese,
            // Chinese, Korean and accented names (`Sub 集計()`, `zamówienia`)
            // are identifiers too.
            c if c.is_alphabetic() => {
                let start = pos;
                while pos < chars.len() && (chars[pos].is_alphanumeric() || chars[pos] == '_') {
                    pos += 1;
                }
                if pos - start > MAX_VBA_IDENTIFIER_CHARS {
                    return Err(format!(
                        "VBA identifier is too long ({} characters; maximum is {})",
                        pos - start,
                        MAX_VBA_IDENTIFIER_CHARS
                    ));
                }
                let s: String = chars[start..pos].iter().collect::<String>().to_lowercase();
                toks.push(Tok::Ident(s));
            }
            _ => {
                pos += 1;
            }
        }
        // The match arm above pushed 0 or 1 tokens (0 for whitespace/comments/
        // line continuations) — record the same (tok_start, pos) span for
        // however many it actually pushed, without touching any arm above.
        while spans.len() < toks.len() {
            spans.push((tok_start as u32, pos as u32));
        }
    }
    toks.push(Tok::Eof);
    spans.push((pos as u32, pos as u32));
    Ok((toks, spans))
}

/// For a `#` at `start`, the index of the `#` that closes a date literal
/// (`#2020-01-02#`, `#1/2/2020 6:00 PM#`, `#18:30#`) on the same line. The
/// body must look like a date or time; anything else (`#1` file numbers) is
/// not a date literal.
fn date_literal_end(chars: &[char], start: usize) -> Option<usize> {
    let mut i = start + 1;
    while i < chars.len() && i - start <= 40 {
        match chars[i] {
            '#' => {
                let body = &chars[start + 1..i];
                let has_digit = body.iter().any(|c| c.is_ascii_digit());
                let has_sep = body.iter().any(|c| matches!(c, '/' | '-' | ':'));
                let allowed = body.iter().all(|c| {
                    c.is_ascii_digit()
                        || matches!(c, '/' | '-' | ':' | ' ' | 'a' | 'A' | 'p' | 'P' | 'm' | 'M')
                });
                return (has_digit && has_sep && allowed).then_some(i);
            }
            '\n' | '\r' => return None,
            _ => i += 1,
        }
    }
    None
}

// Only push Newline if last token isn't already one (collapse runs)
fn push_nl(toks: &mut Vec<Tok>) {
    if !matches!(toks.last(), Some(Tok::Newline)) {
        toks.push(Tok::Newline);
    }
}

// ── Parser ────────────────────────────────────────────────────────────────────

/// The I1002 reason reported for a statement-position name that is not a
/// known procedure (and so is skipped, as before bare calls were modeled).
pub fn bare_statement_reason(name: &str) -> String {
    format!(
        "'{}' as a bare statement (no Call keyword or parentheses) is not supported and was skipped",
        name
    )
}

struct Parser {
    tokens: Vec<Tok>,
    /// Parallel to `tokens`: (start, end) char-offset span of each token.
    spans: Vec<(u32, u32)>,
    pos: usize,
    /// Computed `Range(...)` addresses (`Range("A" & n)`, `Range(addr)`,
    /// `Range(Cells(1, 1), Cells(n, 2))`) collected for the statement or
    /// primary expression currently being parsed. Each one leaves a
    /// `RANGE_ADDR_SLOT` placeholder in the AST's address string; the
    /// enclosing `SpannedStmt::range_addrs`/`Expr::WithRangeAddrs` carries the
    /// expressions so the VM can evaluate them and fill the slots in.
    range_addr_slots: Vec<Expr>,
    /// The workbook qualifier (`ThisWorkbook`, `ActiveWorkbook` or a
    /// Workbook variable, as an `Expr::Var`) just consumed in front of a
    /// `Worksheets(...)`/`Sheets(...)`; the next `parse_sheet_key` wraps its
    /// key in `Expr::WorkbookQualifiedSheet` so the VM looks the sheet up in
    /// that workbook.
    pending_workbook: Option<Expr>,
    // No With-target state lives here any more. `With` targets used to be
    // resolved by a parse-time textual rewrite (a literal `Range("...")`
    // address or a bare UDT variable name substituted into every statement
    // of the body); they are now resolved once at runtime against the VM's
    // own With stack — see `ast::WithTarget` / `ast::WithMember`.
}

impl Parser {
    fn new(tokens: Vec<Tok>, spans: Vec<(u32, u32)>) -> Self {
        Parser {
            tokens,
            spans,
            pos: 0,
            range_addr_slots: Vec::new(),
            pending_workbook: None,
        }
    }

    fn peek(&self) -> &Tok {
        self.tokens.get(self.pos).unwrap_or(&Tok::Eof)
    }

    /// Span of the token at the current position (clamped to the last
    /// recorded span — the EOF sentinel — if past the end).
    fn peek_span(&self) -> SourceSpan {
        let &(start, end) = self.spans.get(self.pos).unwrap_or_else(|| {
            self.spans
                .last()
                .expect("tokenize always emits at least an EOF span")
        });
        SourceSpan { start, end }
    }

    fn peek_at(&self, offset: usize) -> &Tok {
        self.tokens.get(self.pos + offset).unwrap_or(&Tok::Eof)
    }

    fn advance(&mut self) -> Tok {
        let t = self.tokens.get(self.pos).cloned().unwrap_or(Tok::Eof);
        if self.pos < self.tokens.len() {
            self.pos += 1;
        }
        t
    }

    fn is_ident(&self, name: &str) -> bool {
        matches!(self.peek(), Tok::Ident(s) if s == name)
    }

    fn is_ident_at(&self, offset: usize, name: &str) -> bool {
        matches!(self.peek_at(offset), Tok::Ident(s) if s == name)
    }

    fn expect_ident(&mut self, name: &str) -> Result<(), String> {
        match self.peek() {
            Tok::Ident(s) if s == name => {
                self.advance();
                Ok(())
            }
            t => Err(format!("expected '{}', got {:?}", name, t)),
        }
    }

    fn expect_tok(&mut self, expected: Tok) -> Result<(), String> {
        if *self.peek() == expected {
            self.advance();
            Ok(())
        } else {
            Err(format!("expected {:?}, got {:?}", expected, self.peek()))
        }
    }

    fn consume_ident(&mut self) -> Result<String, String> {
        match self.advance() {
            Tok::Ident(s) => Ok(s),
            t => Err(format!("expected identifier, got {:?}", t)),
        }
    }

    /// The address inside `Range(...)`. A lone string literal stays a
    /// literal address, exactly as before. Anything else — `"A" & n`, a
    /// variable, `Cells(r1, c1), Cells(r2, c2)`, `"A1", "B2"` — is parsed as
    /// an expression and stored as a slot; the returned string is the slot's
    /// placeholder (see `range_addr_slot`). Leaves the closing `)` for the
    /// caller, like `consume_str`.
    fn consume_range_addr(&mut self) -> Result<String, String> {
        if matches!(self.peek(), Tok::Str(_)) && *self.peek_at(1) == Tok::RParen {
            return self.consume_str().map(|addr| normalize_range_span(&addr));
        }
        let first = range_addr_part(self.parse_expr()?);
        let addr = if *self.peek() == Tok::Comma {
            self.advance();
            let second = range_addr_part(self.parse_expr()?);
            Expr::BinOp {
                op: VbaBinOp::Concat,
                lhs: Box::new(Expr::BinOp {
                    op: VbaBinOp::Concat,
                    lhs: Box::new(first),
                    rhs: Box::new(Expr::Str(":".to_string())),
                }),
                rhs: Box::new(second),
            }
        } else {
            first
        };
        let index = self.range_addr_slots.len();
        self.range_addr_slots.push(addr);
        Ok(range_addr_slot(index))
    }

    /// Runs `parse` with a fresh slot list and returns its result together
    /// with the computed addresses it registered. Nested statements and
    /// primary expressions open their own lists, so each list holds only
    /// the addresses its own statement or expression owns.
    fn with_addr_slots<T>(
        &mut self,
        parse: impl FnOnce(&mut Self) -> Result<T, String>,
    ) -> Result<(T, Vec<Expr>), String> {
        let outer = std::mem::take(&mut self.range_addr_slots);
        let result = parse(self);
        let slots = std::mem::replace(&mut self.range_addr_slots, outer);
        Ok((result?, slots))
    }

    fn consume_str(&mut self) -> Result<String, String> {
        match self.advance() {
            Tok::Str(s) => Ok(s),
            t => Err(format!("expected string literal, got {:?}", t)),
        }
    }

    fn skip_nl(&mut self) {
        while *self.peek() == Tok::Newline {
            self.advance();
        }
    }

    /// Consumes whatever ends the statement just parsed: a newline, EOF, or
    /// a `:` statement separator (real VBA's multi-statement-per-line form,
    /// `a = 1: b = 2`). A `:` is consumed but *no* newline is — the caller's
    /// own statement loop simply parses the next statement from the same
    /// line, so each one keeps its own `SourceSpan` exactly the way
    /// newline-separated statements already do. `:` reaches here as its own
    /// `Tok::Colon` (the tokenizer never produces one from inside a string
    /// literal, and `:=` is a separate `Tok::ColonEq`), so this can't
    /// misfire on `MsgBox "10:30"` or a `Destination:=` named argument. A
    /// label's own trailing `:` is also consumed here — `parse_ident_stmt`
    /// deliberately leaves it in place so `label1: a = 1` works.
    fn eat_stmt_end(&mut self) -> Result<(), String> {
        match self.peek() {
            Tok::Newline => {
                self.advance();
                Ok(())
            }
            Tok::Eof => Ok(()),
            Tok::Colon => {
                // `a = 1:: b = 2` — an empty statement between two colons is
                // legal VBA and means nothing; collapse a run of them.
                while *self.peek() == Tok::Colon {
                    self.advance();
                }
                Ok(())
            }
            t => Err(format!("expected newline, got {:?}", t)),
        }
    }

    // Consume to end of line (inclusive of the newline token). Deliberately
    // does NOT stop at a `:` — its callers skip a whole *line* (a block
    // header, an `Option` declaration), not one statement.
    fn skip_to_eol(&mut self) {
        loop {
            match self.peek() {
                Tok::Newline => {
                    self.advance();
                    return;
                }
                Tok::Eof => return,
                _ => {
                    self.advance();
                }
            }
        }
    }

    /// Consume up to (not including) whatever ends the current statement —
    /// newline, EOF, or a `:` separator. The `skip_to_eol` sibling for the
    /// "this line isn't recognized, skip it" paths that run *inside*
    /// `parse_simple_stmt_no_eol`, so an unrecognized statement doesn't
    /// swallow the colon-separated statements after it on the same line.
    fn skip_to_stmt_end(&mut self) {
        while !matches!(self.peek(), Tok::Newline | Tok::Eof | Tok::Colon) {
            self.advance();
        }
    }

    fn is_end_kw(&self, kw: &str) -> bool {
        self.is_ident_at(0, "end") && self.is_ident_at(1, kw)
    }

    fn consume_end_kw(&mut self, kw: &str) -> Result<(), String> {
        self.expect_ident("end")?;
        self.expect_ident(kw)
    }

    fn is_elseif(&self) -> bool {
        self.is_ident_at(0, "elseif") || (self.is_ident_at(0, "else") && self.is_ident_at(1, "if"))
    }

    fn consume_elseif(&mut self) {
        if self.is_ident_at(0, "elseif") {
            self.advance();
        } else {
            self.advance(); // else
            self.advance(); // if
        }
    }

    // Parse a body of statements until `at_end` returns true or EOF.
    // Caller is responsible for consuming the terminator.
    fn parse_stmts<F: Fn(&Self) -> bool>(&mut self, at_end: F) -> Result<Vec<SpannedStmt>, String> {
        let mut stmts = vec![];
        loop {
            self.skip_nl();
            if *self.peek() == Tok::Eof || at_end(self) {
                break;
            }
            let start = self.peek_span().start;
            if let (Some(s), range_addrs) = self.with_addr_slots(Self::parse_stmt)? {
                let end = self.peek_span().start;
                stmts.push(SpannedStmt {
                    stmt: s,
                    span: SourceSpan { start, end },
                    range_addrs,
                });
            }
        }
        Ok(stmts)
    }

    // ── Top-level ──────────────────────────────────────────────────────────────

    fn parse_program(&mut self) -> Result<Program, String> {
        self.skip_nl();
        let mut subs = vec![];
        let mut funcs = vec![];
        let mut properties = vec![];
        let mut type_defs = vec![];
        let mut module_diagnostics: Vec<(String, SourceSpan)> = vec![];
        let mut module_name: Option<String> = None;
        let mut option_base: i64 = 0;
        let mut option_explicit = false;
        let mut option_compare = OptionCompare::Legacy;
        let mut is_class_module = false;
        let mut class_fields = Vec::new();
        let mut module_variables = Vec::new();
        let mut module_constants = Vec::new();
        let mut implements = Vec::new();
        while *self.peek() != Tok::Eof {
            let mut access = AccessModifier::Public;
            // Header emitted by VBA when a class module is exported. The
            // following BEGIN/END metadata block contains designer flags,
            // not executable VBA, and is skipped as one unit.
            if self.is_ident("version") && self.is_ident_at(2, "class") {
                is_class_module = true;
                self.skip_to_eol();
                continue;
            }
            if is_class_module && self.is_ident("begin") {
                self.skip_to_eol();
                while *self.peek() != Tok::Eof && !self.is_ident("end") {
                    self.skip_to_eol();
                }
                if self.is_ident("end") {
                    self.skip_to_eol();
                }
                continue;
            }
            // Module-level Option declarations → no-op, except `Option
            // Base <n>` (real VBA only allows a bare 0 or 1 literal here),
            // which sets the default lower bound for array declarators
            // that don't give an explicit `lo To hi`.
            if self.is_ident("option") {
                if self.is_ident_at(1, "base") {
                    self.advance(); // option
                    self.advance(); // base
                    if let Tok::Int(n) = self.peek().clone() {
                        self.advance();
                        option_base = n;
                    }
                } else if self.is_ident_at(1, "explicit") {
                    option_explicit = true;
                } else if self.is_ident_at(1, "compare") {
                    if self.is_ident_at(2, "binary") {
                        option_compare = OptionCompare::Binary;
                    } else if self.is_ident_at(2, "text") {
                        option_compare = OptionCompare::Text;
                    }
                }
                self.skip_to_eol();
                continue;
            }
            // `Attribute VB_Name = "..."` names the module, as real VBA
            // does — captured for multi-module CLI use. Every other
            // Attribute line is still a no-op, same as before.
            if self.is_ident("attribute") {
                if self.is_ident_at(1, "vb_name") && *self.peek_at(2) == Tok::Eq {
                    self.advance(); // attribute
                    self.advance(); // vb_name
                    self.advance(); // =
                    if let Ok(name) = self.consume_str() {
                        module_name = Some(name);
                    }
                }
                self.skip_to_eol();
                continue;
            }
            // Access/scope modifiers before Sub, Function, or Type
            // `Global` is the legacy spelling of `Public` (module variables
            // and constants), still common in older workbooks.
            if self.is_ident("public")
                || self.is_ident("global")
                || self.is_ident("private")
                || self.is_ident("friend")
                || self.is_ident("static")
            {
                access = if self.is_ident("private") {
                    AccessModifier::Private
                } else if self.is_ident("friend") {
                    AccessModifier::Friend
                } else {
                    AccessModifier::Public
                };
                self.advance();
                if self.is_ident("const") {
                    module_constants.push(self.parse_module_const(access)?);
                    continue;
                }
                if !self.is_ident("sub")
                    && !self.is_ident("function")
                    && !self.is_ident("property")
                    && !self.is_ident("type")
                {
                    // A plain `Public x As Long`/`Static y` etc.
                    // is a harmless no-op (no separate module scope exists;
                    // `Vm::variables` is one flat namespace) — same as
                    // plain `Dim` inside a Sub, left unflagged.
                    // A class module's `Private value As Long` / `Public
                    // value As Variant` is instance state. We collect names
                    // for every module because a `.cls` path can mark the
                    // Program only after parsing; standard modules simply
                    // never consume this list.
                    self.parse_module_fields(
                        if is_class_module {
                            &mut class_fields
                        } else {
                            &mut module_variables
                        },
                        access,
                    )?;
                    continue;
                }
            }
            if self.is_ident("sub") {
                subs.push(self.parse_sub(access)?);
            } else if self.is_ident("function") {
                funcs.push(self.parse_func(access)?);
            } else if self.is_ident("property") {
                properties.push(self.parse_property(access)?);
            } else if self.is_ident("type") {
                type_defs.push(self.parse_type_def()?);
            } else if self.is_ident("implements") {
                self.advance();
                implements.push(self.consume_ident()?);
                self.skip_to_eol();
            } else if *self.peek() == Tok::Newline {
                self.advance();
            } else if self.is_ident("const") {
                module_constants.push(self.parse_module_const(AccessModifier::Public)?);
            } else if self.is_ident("dim") {
                self.advance();
                self.parse_module_fields(
                    if is_class_module {
                        &mut class_fields
                    } else {
                        &mut module_variables
                    },
                    AccessModifier::Private,
                )?;
            } else {
                // Unknown module-level line → genuinely unrecognized construct.
                let start = self.peek_span().start;
                let reason = if let Tok::Ident(name) = self.peek().clone() {
                    format!(
                        "Module-level statement starting with '{}' is not recognized and was skipped",
                        name
                    )
                } else {
                    "Module-level statement is not recognized and was skipped".to_string()
                };
                self.skip_to_eol();
                let end = self.peek_span().start;
                module_diagnostics.push((reason, SourceSpan { start, end }));
            }
        }
        Ok(Program {
            subs,
            funcs,
            properties,
            type_defs,
            is_class_module,
            class_fields,
            module_variables,
            module_constants,
            implements,
            module_diagnostics,
            module_name,
            option_base,
            option_explicit,
            option_compare,
        })
    }

    fn parse_module_const(&mut self, access: AccessModifier) -> Result<ConstDef, String> {
        self.expect_ident("const")?;
        let name = self.consume_ident()?.to_lowercase();
        let type_name = if self.is_ident("as") {
            self.advance();
            Some(self.consume_qualified_type_name()?)
        } else {
            None
        };
        self.expect_tok(Tok::Eq)?;
        let value = self.parse_expr()?;
        self.skip_to_eol();
        Ok(ConstDef {
            name,
            type_name,
            value,
            access,
        })
    }

    /// Collect comma-separated module/class field declarations while
    /// deliberately ignoring their static VBA types.
    fn parse_module_fields(
        &mut self,
        fields: &mut Vec<ClassFieldDef>,
        access: AccessModifier,
    ) -> Result<(), String> {
        loop {
            let Tok::Ident(name) = self.peek().clone() else {
                self.skip_to_eol();
                return Ok(());
            };
            self.advance();
            let mut array_dims = Vec::new();
            let mut is_array = false;
            if *self.peek() == Tok::LParen {
                is_array = true;
                self.advance();
                if *self.peek() != Tok::RParen {
                    array_dims.push(self.parse_array_dim()?);
                    while *self.peek() == Tok::Comma {
                        self.advance();
                        array_dims.push(self.parse_array_dim()?);
                    }
                }
                self.expect_tok(Tok::RParen)?;
            }
            let mut type_name = None;
            while !matches!(self.peek(), Tok::Comma | Tok::Newline | Tok::Eof) {
                if self.is_ident("as") {
                    self.advance();
                    if matches!(self.peek(), Tok::Ident(_)) {
                        type_name = Some(self.consume_qualified_type_name()?);
                    }
                } else {
                    self.advance();
                }
            }
            fields.push(ClassFieldDef {
                name,
                type_name,
                access,
                array_dims,
                is_array,
            });
            if *self.peek() != Tok::Comma {
                self.skip_to_eol();
                return Ok(());
            }
            self.advance();
        }
    }

    /// Parse a `Type Name ... End Type` block.
    fn parse_type_def(&mut self) -> Result<TypeDef, String> {
        let start = self.peek_span().start;
        self.expect_ident("type")?;
        let name = self.consume_ident()?.to_lowercase();
        self.eat_stmt_end()?;
        let mut fields = vec![];
        loop {
            self.skip_nl();
            if self.is_end_kw("type") || *self.peek() == Tok::Eof {
                break;
            }
            // Each line: FieldName As TypeName  (or blank/comment)
            if let Tok::Ident(_) = self.peek().clone() {
                let field_name = self.consume_ident()?.to_lowercase();
                let vba_type = if self.is_ident("as") {
                    self.advance();
                    self.consume_qualified_type_name()?
                } else {
                    "variant".into()
                };
                fields.push((field_name, vba_type));
            }
            self.skip_to_eol();
        }
        self.consume_end_kw("type")?;
        let end = self.peek_span().start;
        self.skip_nl();
        Ok(TypeDef {
            name,
            fields,
            span: SourceSpan { start, end },
        })
    }

    /// Consume a case-insensitive VBA type name, including a module-qualified
    /// form such as `Types.Point`. Keeping the dot inside the type token is
    /// important: it lets the VM resolve qualified UDTs without confusing
    /// them with member access in expressions.
    fn consume_qualified_type_name(&mut self) -> Result<String, String> {
        let mut name = self.consume_ident()?.to_lowercase();
        if *self.peek() == Tok::Dot {
            self.advance();
            let member = self.consume_ident()?.to_lowercase();
            name.push('.');
            name.push_str(&member);
        }
        Ok(name)
    }

    fn parse_sub(&mut self, access: AccessModifier) -> Result<SubDef, String> {
        self.expect_ident("sub")?;
        let name = self.consume_ident()?;
        self.expect_tok(Tok::LParen)?;
        let (params, param_types, param_modes) = self.parse_params()?;
        self.expect_tok(Tok::RParen)?;
        self.eat_stmt_end()?;
        let body = self.parse_stmts(|p| p.is_end_kw("sub"))?;
        self.consume_end_kw("sub")?;
        self.skip_nl();
        Ok(SubDef {
            name,
            module_name: None,
            params,
            param_types,
            param_modes,
            access,
            body,
        })
    }

    fn parse_func(&mut self, access: AccessModifier) -> Result<FuncDef, String> {
        self.expect_ident("function")?;
        let name = self.consume_ident()?;
        self.expect_tok(Tok::LParen)?;
        let (params, param_types, param_modes) = self.parse_params()?;
        self.expect_tok(Tok::RParen)?;
        // Optional return-type annotation: `Function f(...) As Integer`.
        // Not enforced anywhere (elixcee is dynamically typed at runtime,
        // same as every parameter's own `As <Type>` — see `parse_params`),
        // just consumed so it doesn't trip `eat_stmt_end()` below. Previously
        // unhandled entirely: `Function f(x As Integer) As Integer` failed
        // with "expected newline, got Ident(\"as\")" right here.
        let return_type = if self.is_ident("as") {
            self.advance();
            Some(self.consume_qualified_type_name()?)
        } else {
            None
        };
        self.eat_stmt_end()?;
        let body = self.parse_stmts(|p| p.is_end_kw("function"))?;
        self.consume_end_kw("function")?;
        self.skip_nl();
        Ok(FuncDef {
            name,
            module_name: None,
            params,
            param_types,
            param_modes,
            return_type,
            access,
            body,
        })
    }

    fn parse_property(&mut self, access: AccessModifier) -> Result<PropertyDef, String> {
        self.expect_ident("property")?;
        let kind = if self.is_ident("get") {
            self.advance();
            PropertyKind::Get
        } else if self.is_ident("let") {
            self.advance();
            PropertyKind::Let
        } else if self.is_ident("set") {
            self.advance();
            PropertyKind::Set
        } else {
            return Err("expected Get, Let, or Set after Property".to_string());
        };
        let name = self.consume_ident()?;
        self.expect_tok(Tok::LParen)?;
        let (params, param_types, param_modes) = self.parse_params()?;
        self.expect_tok(Tok::RParen)?;
        let return_type = if self.is_ident("as") {
            self.advance();
            Some(self.consume_qualified_type_name()?)
        } else {
            None
        };
        self.eat_stmt_end()?;
        let body = self.parse_stmts(|p| p.is_end_kw("property"))?;
        self.consume_end_kw("property")?;
        self.skip_nl();
        Ok(PropertyDef {
            name,
            module_name: None,
            kind,
            params,
            param_types,
            param_modes,
            return_type,
            access,
            body,
        })
    }

    fn parse_params(&mut self) -> Result<ParsedParams, String> {
        let mut params = vec![];
        let mut param_types = vec![];
        let mut param_modes = vec![];
        while !matches!(self.peek(), Tok::RParen | Tok::Eof) {
            // VBA writes `Optional ByVal x`; `ByVal Optional x` is accepted too
            let optional_first = if self.is_ident("optional") {
                self.advance();
                true
            } else {
                false
            };
            let mode = if self.is_ident("byval") {
                self.advance();
                ParamMode::ByVal
            } else if self.is_ident("byref") {
                self.advance();
                ParamMode::ByRef
            } else {
                // VBA defaults to ByRef when no modifier is written.
                ParamMode::DefaultByRef
            };
            let optional = if self.is_ident("optional") {
                self.advance();
                true
            } else {
                optional_first
            };
            let param_array = if self.is_ident("paramarray") {
                self.advance();
                true
            } else {
                false
            };
            let name = self.consume_ident()?;
            params.push(name);
            if param_array {
                self.expect_tok(Tok::LParen)?;
                self.expect_tok(Tok::RParen)?;
            }
            // `arr() As Long`: an array parameter. The element type is not
            // checked; the array is passed like any other variable.
            let array_param =
                !param_array && *self.peek() == Tok::LParen && *self.peek_at(1) == Tok::RParen;
            if array_param {
                self.advance();
                self.advance();
            }
            // optional: As <type>
            let type_name = if self.is_ident("as") {
                self.advance();
                let declared = self.consume_qualified_type_name()?;
                (!array_param).then_some(declared)
            } else {
                None
            };
            param_types.push(type_name);
            let default = if optional && *self.peek() == Tok::Eq {
                self.advance();
                Some(self.parse_expr()?)
            } else {
                None
            };
            let mode = if param_array {
                ParamMode::ParamArray
            } else if optional {
                match mode {
                    ParamMode::ByVal => ParamMode::OptionalByVal(default),
                    _ => ParamMode::OptionalByRef(default),
                }
            } else {
                mode
            };
            param_modes.push(mode);
            if *self.peek() == Tok::Comma {
                self.advance();
            }
        }
        Ok((params, param_types, param_modes))
    }

    // ── Statement dispatch ─────────────────────────────────────────────────────

    fn parse_stmt(&mut self) -> Result<Option<Stmt>, String> {
        // The tok at this point is not a Newline (caller skips those)
        match self.peek() {
            Tok::Eof | Tok::Newline => return Ok(None),
            Tok::Ident(_) => {}
            // A bare `.member` statement inside a With body. Handled here,
            // in the general statement dispatch, so it is valid wherever a
            // statement is — including inside an `If`/`For`/`Do`/`Select
            // Case` nested in the body, which the old With-body-only
            // special case never reached.
            Tok::Dot => {
                let s = self.parse_with_dot_stmt()?;
                self.eat_stmt_end()?;
                return Ok(Some(s));
            }
            _ => {
                return Err(format!(
                    "unexpected token starting statement: {:?}",
                    self.peek()
                ));
            }
        }

        // A bare `name = ...` is always a plain assignment, even when `name`
        // collides with a block-construct keyword below (e.g. `do = 0`,
        // `select = 1`) — no VBA statement keyword's grammar puts `=`
        // immediately after itself, so this check must run before any
        // keyword dispatch, block-construct or not (moving the block-
        // construct checks ahead of this by mistake, during the refactor
        // that added `parse_simple_stmt_no_eol`, broke exactly this case —
        // caught by `prop_vba_assignment_parses` before it shipped).
        if *self.peek_at(1) == Tok::Eq {
            let s = self.parse_ident_stmt()?;
            self.eat_stmt_end()?;
            return Ok(Some(s));
        }

        // `Attribute Macro1.VB_ProcData.VB_Invoke_Func = "q\n14"` and
        // `Attribute Macro1.VB_Description = "..."` sit inside recorded macros
        // in every exported module. They are metadata, not code.
        if self.is_ident("attribute") && matches!(self.peek_at(1), Tok::Ident(_)) {
            self.skip_to_eol();
            return Ok(None);
        }

        // Block constructs self-manage their own terminator (End X / Next /
        // Loop / Wend, each already followed by `skip_nl()`) — they don't
        // go through `parse_simple_stmt_no_eol`/`eat_stmt_end()` at all, and
        // (being blocks, not single statements) don't belong inside a
        // single-line `If`'s Then/Else branch either.
        if self.is_ident("do") {
            return Ok(Some(self.parse_do_loop()?));
        }
        if self.is_ident("select") {
            return Ok(Some(self.parse_select_case()?));
        }
        if self.is_ident("with") {
            return Ok(Some(self.parse_with()?));
        }
        if self.is_ident("for") && self.is_ident_at(1, "each") {
            return Ok(Some(self.parse_for_each()?));
        }
        if self.is_ident("for") {
            return Ok(Some(self.parse_for()?));
        }
        if self.is_ident("if") {
            return Ok(Some(self.parse_if()?));
        }
        if self.is_ident("while") {
            return Ok(Some(self.parse_while_wend()?));
        }

        let s = self.parse_simple_stmt_or_chain()?;
        self.eat_stmt_end()?;
        Ok(Some(s))
    }

    /// Parses one "simple" statement — every statement `parse_stmt` handles
    /// except the block constructs above (Do/Select/With/For/If/While,
    /// which self-manage their own terminator and don't make sense inside
    /// a single-line `If`'s Then/Else branch anyway) — WITHOUT consuming
    /// the trailing newline/terminator. Shared by `parse_stmt` (which calls
    /// `eat_stmt_end()` right after) and `parse_single_line_if_branch` (which
    /// checks for `Else`/newline itself instead) — extracted specifically
    /// so a single-line `If`'s branches get the *same* statement coverage
    /// block-form VBA already has. Before this, `parse_single_line_if_branch`
    /// only recognized identifier-led statements via `parse_ident_stmt`, so
    /// `If cond Then Range("A1").Value = 1` mis-parsed as an array write to
    /// a variable literally named "range" (`parse_ident_stmt`'s own
    /// `name(args) = value` branch) instead of a Range statement — found by
    /// `compat/vba-semantics/` on this exact case, not by source audit.
    fn parse_simple_stmt_no_eol(&mut self) -> Result<Stmt, String> {
        let first = match self.peek() {
            Tok::Ident(s) => s.clone(),
            _ => {
                return Err(format!(
                    "unexpected token starting statement: {:?}",
                    self.peek()
                ));
            }
        };

        // A bare `name = ...` is always a plain assignment, even when `name`
        // collides with one of the statement keywords below (e.g. `do = 0`,
        // `select = 1`) — no VBA statement keyword's grammar puts `=`
        // immediately after itself (Dim/Const/For/etc. all require a name or
        // expression there instead), so this check is safe and general
        // rather than needing a per-keyword lookahead guard (the `"on" if
        // ...`-style fix below only disambiguates `On Error` specifically).
        if *self.peek_at(1) == Tok::Eq {
            return self.parse_ident_stmt();
        }

        match first.as_str() {
            "exit" => self.parse_exit(),
            "on" if self.is_ident_at(1, "error") => self.parse_on_error(),
            "goto" => {
                self.advance();
                let label = self.consume_ident()?;
                Ok(Stmt::GoTo(label))
            }
            "resume" => {
                self.advance();
                let next = if self.is_ident("next") {
                    self.advance();
                    true
                } else {
                    false
                };
                Ok(Stmt::Resume { next })
            }
            "set" => self.parse_set(),
            "dim" => self.parse_dim(),
            "redim" => self.parse_redim(),
            "erase" => self.parse_erase(),
            "const" => self.parse_const(),
            "msgbox" => self.parse_msgbox(),
            "call" => self.parse_call_stmt(),
            "range" => self.parse_range_stmt(),
            "cells" => self.parse_cell_write_stmt(),
            "rows" => self.parse_rows_cols_stmt("rows", Axis::Row),
            "columns" => self.parse_rows_cols_stmt("columns", Axis::Column),
            "application" => self.parse_application_stmt(),
            "worksheetfunction" => self.parse_wsf_call_stmt(None),
            "worksheets" | "sheets" => self.parse_sheets_stmt(),
            "workbooks" => self.parse_workbook_qualified_stmt(),
            // `ActiveSheet.Range(...)`/`.Cells(...)`/`.Delete`/... (Milestone
            // B7c item 6) — same suffix grammar as `Worksheets(...)`, just
            // rooted at `Expr::ActiveSheetRef` instead of a parenthesized key.
            "activesheet" => {
                self.advance();
                self.parse_sheet_property_write(Expr::ActiveSheetRef)
            }
            // `ThisWorkbook.Worksheets(...)` / `ActiveWorkbook.Worksheets(...)`
            // (Milestone B7c item 6) — elixcee only ever has one workbook
            // loaded (see `Expr::WorkbookQualifiedSheet`'s doc), so these
            // are just the bare `Worksheets(...)`/`Sheets(...)` form with an
            // always-true qualifier: skip it and re-enter the same parse.
            "thisworkbook" | "activeworkbook"
                if self.is_ident_at(2, "worksheets") || self.is_ident_at(2, "sheets") =>
            {
                let qualifier = self.consume_ident()?; // 'thisworkbook' | 'activeworkbook'
                self.expect_tok(Tok::Dot)?;
                self.pending_workbook = Some(Expr::Var(qualifier));
                let stmt = self.parse_sheets_stmt();
                self.pending_workbook = None;
                stmt
            }
            // `ThisWorkbook.Activate`, `ActiveWorkbook.Close SaveChanges:=False`
            "thisworkbook" | "activeworkbook"
                if *self.peek_at(1) == Tok::Dot
                    && (self.is_ident_at(2, "close") || self.is_ident_at(2, "activate")) =>
            {
                let qualifier = self.consume_ident()?;
                self.advance(); // '.'
                let method = self.consume_ident()?;
                let args = self.parse_method_call_args()?;
                Ok(Stmt::WorkbookMethod {
                    workbook: ObjectExpr::Var(qualifier),
                    method,
                    args,
                })
            }
            // Access/scope modifiers before Dim/Const inside a sub
            "public" | "private" | "static" | "friend" => {
                let is_static = first == "static";
                self.advance(); // consume modifier
                if self.is_ident("dim") {
                    let declaration = self.parse_dim()?;
                    if is_static {
                        Ok(Stmt::StaticDecl {
                            declaration: Box::new(declaration),
                        })
                    } else {
                        Ok(declaration)
                    }
                } else if is_static {
                    let declaration = self.parse_dim_declarator()?;
                    Ok(Stmt::StaticDecl {
                        declaration: Box::new(declaration),
                    })
                } else if self.is_ident("const") {
                    self.parse_const()
                } else {
                    self.skip_to_stmt_end();
                    Ok(Stmt::Dim)
                }
            }
            // Debug.Print is observable through the VM diagnostic sink;
            // Debug.Assert is retained so the host can choose an explicit
            // ignore-or-error policy without GUI interaction.
            "debug" => {
                self.advance();
                self.expect_tok(Tok::Dot)?;
                if self.is_ident("print") {
                    self.advance();
                    self.parse_debug_print()
                } else if self.is_ident("assert") {
                    self.advance();
                    Ok(Stmt::DebugAssert {
                        condition: self.parse_expr()?,
                    })
                } else {
                    self.skip_to_stmt_end();
                    Ok(Stmt::Unsupported {
                        reason: "unknown Debug member".to_string(),
                    })
                }
            }
            // `Err.Clear` / `Err.Raise ...` — guarded on the exact member
            // name (same precedent as the `thisworkbook`/`activeworkbook`
            // arms above), so a genuine user variable named `err` with an
            // unrelated UDT field (`err.code = 1`) still parses as ordinary
            // assignment/field access, untouched.
            "err" if self.is_ident_at(2, "clear") || self.is_ident_at(2, "raise") => {
                self.parse_err_stmt()
            }
            _ => self.parse_ident_stmt(),
        }
    }

    // ── Control flow ───────────────────────────────────────────────────────────

    fn parse_for(&mut self) -> Result<Stmt, String> {
        self.expect_ident("for")?;
        let var = self.consume_ident()?;
        self.expect_tok(Tok::Eq)?;
        let from = self.parse_expr()?;
        self.expect_ident("to")?;
        let to = self.parse_expr()?;
        let step = if self.is_ident("step") {
            self.advance();
            Some(self.parse_expr()?)
        } else {
            None
        };
        self.eat_stmt_end()?;
        let body = self.parse_stmts(|p| p.is_ident("next"))?;
        self.expect_ident("next")?;
        if matches!(self.peek(), Tok::Ident(_)) {
            self.advance();
        } // optional loop var
        self.skip_nl();
        Ok(Stmt::For {
            var,
            from,
            to,
            step,
            body,
        })
    }

    fn parse_for_each(&mut self) -> Result<Stmt, String> {
        self.expect_ident("for")?;
        self.expect_ident("each")?;
        let var = self.consume_ident()?;
        self.expect_ident("in")?;
        let source = self.parse_for_each_source()?;
        self.eat_stmt_end()?;
        let body = self.parse_stmts(|p| p.is_ident("next"))?;
        self.expect_ident("next")?;
        if matches!(self.peek(), Tok::Ident(_)) {
            self.advance();
        }
        self.skip_nl();
        Ok(Stmt::ForEach { var, source, body })
    }

    /// At `Worksheets`/`Sheets` (or `ThisWorkbook.Worksheets`, ...) used as
    /// a whole collection, ending the `For Each` header.
    fn is_worksheets_collection(&self) -> bool {
        let at = if matches!(self.peek(), Tok::Ident(_)) && *self.peek_at(1) == Tok::Dot {
            2
        } else {
            0
        };
        (self.is_ident_at(at, "worksheets") || self.is_ident_at(at, "sheets"))
            && matches!(self.peek_at(at + 1), Tok::Newline | Tok::Eof | Tok::Colon)
    }

    fn parse_for_each_source(&mut self) -> Result<ForEachSource, String> {
        if self.is_ident("range") {
            let start = self.pos;
            let slots = self.range_addr_slots.len();
            self.advance();
            self.expect_tok(Tok::LParen)?;
            let addr = self.consume_range_addr()?.to_uppercase();
            self.expect_tok(Tok::RParen)?;
            if self.is_stmt_end() {
                return Ok(ForEachSource::Range(addr));
            }
            // `For Each c In Range("A1").Resize(n)`: an object expression.
            self.pos = start;
            self.range_addr_slots.truncate(slots);
            Ok(ForEachSource::Expr(self.parse_expr()?))
        } else if self.is_worksheets_collection() {
            let qualifier = if *self.peek_at(1) == Tok::Dot {
                let name = self.consume_ident()?;
                self.advance(); // '.'
                Some(name)
            } else {
                None
            };
            self.advance(); // 'worksheets' | 'sheets'
            Ok(match qualifier {
                Some(name) => ForEachSource::WorkbookWorksheets(name),
                None => ForEachSource::Worksheets,
            })
        } else if !matches!(self.peek(), Tok::Ident(_)) {
            Ok(ForEachSource::Expr(self.parse_expr()?))
        } else {
            let name = self.consume_ident()?;
            if *self.peek() == Tok::Dot
                && (self.is_ident_at(1, "keys") || self.is_ident_at(1, "items"))
            {
                let member_is_items = self.is_ident_at(1, "items");
                self.advance();
                self.advance();
                Ok(if member_is_items {
                    ForEachSource::DictionaryItems(name)
                } else {
                    ForEachSource::DictionaryKeys(name)
                })
            } else if self.is_stmt_end() {
                Ok(ForEachSource::ObjectVar(name))
            } else if *self.peek() == Tok::Dot
                && TABLE_NAV_MEMBERS
                    .iter()
                    .any(|member| self.is_ident_at(1, member))
            {
                // `For Each lr In lo.ListRows`: an object expression.
                self.pos -= 1;
                let (expr, addrs) = self.with_addr_slots(Self::parse_object_chain_expr)?;
                let expr = expr.ok_or_else(|| "expected a table collection".to_string())?;
                Ok(ForEachSource::Expr(if addrs.is_empty() {
                    expr
                } else {
                    Expr::WithRangeAddrs {
                        addrs,
                        expr: Box::new(expr),
                    }
                }))
            } else {
                // `For Each x In Array(1, 2)` / `In Split(s, ",")` / `In
                // arr(i)`: any other source is an expression evaluated once
                // to an array before the loop starts.
                self.pos -= 1;
                Ok(ForEachSource::Expr(self.parse_expr()?))
            }
        }
    }

    fn parse_if(&mut self) -> Result<Stmt, String> {
        self.expect_ident("if")?;
        let condition = self.parse_expr()?;
        self.expect_ident("then")?;
        // `Tok::Colon` counts as end-of-header, not the start of a
        // single-line branch: `If x Then:` ... `End If` is the block form
        // with an empty statement after `Then`, not a one-liner.
        if !matches!(self.peek(), Tok::Newline | Tok::Eof | Tok::Colon) {
            return self.parse_single_line_if(condition);
        }
        self.eat_stmt_end()?;
        let then_body =
            self.parse_stmts(|p| p.is_elseif() || p.is_ident("else") || p.is_end_kw("if"))?;
        let else_body = if self.is_elseif() {
            self.parse_elseif_chain()?
        } else if self.is_ident("else") {
            self.advance(); // "else"
            self.eat_stmt_end()?;
            self.parse_stmts(|p| p.is_end_kw("if"))?
        } else {
            vec![]
        };
        self.consume_end_kw("if")?;
        self.skip_nl();
        Ok(Stmt::If {
            condition,
            then_body,
            else_body,
        })
    }

    /// `If cond Then stmt [Else stmt]` all on one line, no `End If` — real
    /// VBA grammar only allows a single optional `Else` here, never
    /// `ElseIf`. Entered once `parse_if` sees a non-newline token right
    /// after `Then`.
    fn parse_single_line_if(&mut self, condition: Expr) -> Result<Stmt, String> {
        let then_body = self.parse_single_line_if_branch_list()?;
        let else_body = if self.is_ident("else") {
            self.advance();
            self.parse_single_line_if_branch_list()?
        } else {
            vec![]
        };
        self.eat_stmt_end()?;
        Ok(Stmt::If {
            condition,
            then_body,
            else_body,
        })
    }

    /// One single-line-`If` branch: a `:`-separated *list* of statements, not
    /// just one. Microsoft's own If...Then...Else reference documents
    /// `statements` as "One or more statements separated by colons; executed
    /// if condition is True", with the worked example
    /// `If A > 10 Then A = A + 1 : B = B + A : C = C + B`. The same applies
    /// to `elsestatements` after `Else` — a single-line `If` ends only at
    /// end-of-line, so `If x Then a = 1 Else b = 2: c = 3` puts *both*
    /// `b = 2` and `c = 3` in the Else branch.
    fn parse_single_line_if_branch_list(&mut self) -> Result<Vec<SpannedStmt>, String> {
        let mut out = vec![self.parse_single_line_if_branch()?];
        while *self.peek() == Tok::Colon {
            while *self.peek() == Tok::Colon {
                self.advance();
            }
            if matches!(self.peek(), Tok::Newline | Tok::Eof) || self.is_ident("else") {
                break;
            }
            out.push(self.parse_single_line_if_branch()?);
        }
        Ok(out)
    }

    /// One inline statement for a single-line `If`/`Else` branch — reuses
    /// `parse_simple_stmt_no_eol`, the exact same dispatch block-form VBA's
    /// `parse_stmt` uses for everything except the block constructs (which
    /// don't make sense on a single line anyway), so a single-line `If`'s
    /// branches get full coverage: assignment, `Exit`/`GoTo`, `Set`/`Dim`,
    /// `Range`/`Cells`/`Application`/`Worksheets`/... — not just the
    /// identifier-led subset this used to be limited to. (That subset used
    /// to be this function's entire coverage, which silently mis-parsed
    /// `If cond Then Range("A1").Value = 1` as an array write to a variable
    /// literally named "range" — found by `compat/vba-semantics/`, not by
    /// source audit.) Anything still unrecognized (a token that isn't even
    /// an identifier) degrades to `Stmt::Unsupported` rather than a hard
    /// parse error, same precedent as `parse_set`'s unmodeled-target
    /// fallback.
    fn parse_single_line_if_branch(&mut self) -> Result<SpannedStmt, String> {
        let start = self.peek_span().start;
        let (stmt, range_addrs) = self.with_addr_slots(Self::parse_single_line_if_stmt)?;
        let end = self.peek_span().start;
        Ok(SpannedStmt {
            stmt,
            span: SourceSpan { start, end },
            range_addrs,
        })
    }

    /// The statement of one single-line `If` branch, without its span.
    fn parse_single_line_if_stmt(&mut self) -> Result<Stmt, String> {
        let stmt = if matches!(self.peek(), Tok::Ident(_)) {
            self.parse_simple_stmt_or_chain()?
        } else if *self.peek() == Tok::Dot {
            // A bare `.member` branch, e.g. `With Range("A1"): If x Then .Value = 1`.
            // parse_stmt gained an equivalent Tok::Dot arm when the runtime With stack
            // replaced the old With-body-only special case (see parse_stmt's own comment),
            // but this single-line-If path checked only Tok::Ident and never got the same
            // update -- so `.Value = .Value + 1` inside a single-line If's Then/Else branch
            // silently degraded to Stmt::Unsupported (no error, but the assignment never
            // ran). Found by manual testing while integrating the With-stack work, not by
            // either subagent's own test suite.
            self.parse_with_dot_stmt()?
        } else {
            while !matches!(self.peek(), Tok::Newline | Tok::Eof | Tok::Colon)
                && !self.is_ident("else")
            {
                self.advance();
            }
            Stmt::Unsupported {
                reason: "single-line 'If ... Then ...' branch isn't a recognized statement shape"
                    .to_string(),
            }
        };
        Ok(stmt)
    }

    fn parse_elseif_chain(&mut self) -> Result<Vec<SpannedStmt>, String> {
        let start = self.peek_span().start;
        self.consume_elseif();
        let condition = self.parse_expr()?;
        self.expect_ident("then")?;
        self.eat_stmt_end()?;
        let then_body =
            self.parse_stmts(|p| p.is_elseif() || p.is_ident("else") || p.is_end_kw("if"))?;
        let else_body = if self.is_elseif() {
            self.parse_elseif_chain()?
        } else if self.is_ident("else") {
            self.advance();
            self.eat_stmt_end()?;
            self.parse_stmts(|p| p.is_end_kw("if"))?
        } else {
            vec![]
        };
        let end = self.peek_span().start;
        let stmt = Stmt::If {
            condition,
            then_body,
            else_body,
        };
        Ok(vec![SpannedStmt {
            stmt,
            span: SourceSpan { start, end },
            range_addrs: Vec::new(),
        }])
    }

    fn parse_do_loop(&mut self) -> Result<Stmt, String> {
        self.expect_ident("do")?;
        let pre_cond = if self.is_ident("while") || self.is_ident("until") {
            Some(self.parse_do_cond()?)
        } else {
            None
        };
        self.eat_stmt_end()?;
        let body = self.parse_stmts(|p| p.is_ident("loop"))?;
        self.expect_ident("loop")?;
        let post_cond = if self.is_ident("while") || self.is_ident("until") {
            Some(self.parse_do_cond()?)
        } else {
            None
        };
        self.skip_nl();
        Ok(Stmt::DoLoop {
            pre_cond,
            post_cond,
            body,
        })
    }

    fn parse_do_cond(&mut self) -> Result<(bool, Expr), String> {
        let is_until = self.is_ident("until");
        self.advance(); // while or until
        let expr = self.parse_expr()?;
        Ok((is_until, expr))
    }

    fn parse_while_wend(&mut self) -> Result<Stmt, String> {
        self.expect_ident("while")?;
        let condition = self.parse_expr()?;
        self.eat_stmt_end()?;
        let body = self.parse_stmts(|p| p.is_ident("wend"))?;
        self.expect_ident("wend")?;
        self.skip_nl();
        Ok(Stmt::DoLoop {
            pre_cond: Some((false, condition)),
            post_cond: None,
            body,
        })
    }

    fn parse_select_case(&mut self) -> Result<Stmt, String> {
        self.expect_ident("select")?;
        self.expect_ident("case")?;
        let expr = self.parse_expr()?;
        self.eat_stmt_end()?;
        self.skip_nl();
        let mut cases = vec![];
        let mut else_body = vec![];
        loop {
            if self.is_end_kw("select") || *self.peek() == Tok::Eof {
                break;
            }
            if !self.is_ident("case") {
                return Err(format!(
                    "expected 'Case' in Select Case, got {:?}",
                    self.peek()
                ));
            }
            self.advance(); // "case"
            if self.is_ident("else") {
                self.advance(); // "else"
                self.eat_stmt_end()?;
                else_body = self.parse_stmts(|p| p.is_ident("case") || p.is_end_kw("select"))?;
            } else {
                let matches = self.parse_case_match_list()?;
                self.eat_stmt_end()?;
                let body = self.parse_stmts(|p| p.is_ident("case") || p.is_end_kw("select"))?;
                cases.push((matches, body));
            }
        }
        self.consume_end_kw("select")?;
        self.skip_nl();
        Ok(Stmt::SelectCase {
            expr,
            cases,
            else_body,
        })
    }

    fn parse_case_match_list(&mut self) -> Result<Vec<CaseMatch>, String> {
        let mut matches = vec![];
        matches.push(self.parse_case_match()?);
        while *self.peek() == Tok::Comma {
            self.advance();
            matches.push(self.parse_case_match()?);
        }
        Ok(matches)
    }

    fn parse_case_match(&mut self) -> Result<CaseMatch, String> {
        if self.is_ident("is") {
            self.advance();
            let op = self.parse_cmp_op()?;
            let expr = self.parse_expr()?;
            Ok(CaseMatch::IsOp(op, expr))
        } else {
            let lhs = self.parse_expr()?;
            if self.is_ident("to") {
                self.advance();
                let rhs = self.parse_expr()?;
                Ok(CaseMatch::Range(lhs, rhs))
            } else {
                Ok(CaseMatch::Value(lhs))
            }
        }
    }

    fn parse_cmp_op(&mut self) -> Result<VbaBinOp, String> {
        let op = match self.peek() {
            Tok::Eq => VbaBinOp::Eq,
            Tok::Ne => VbaBinOp::Ne,
            Tok::Lt => VbaBinOp::Lt,
            Tok::Le => VbaBinOp::Le,
            Tok::Gt => VbaBinOp::Gt,
            Tok::Ge => VbaBinOp::Ge,
            t => return Err(format!("expected comparison operator, got {:?}", t)),
        };
        self.advance();
        Ok(op)
    }

    /// `With <target> ... End With`. The target is captured as an
    /// unevaluated `WithTarget` and resolved **once at runtime**, on block
    /// entry — this used to be a parse-time rewrite that substituted a
    /// literal `Range("...")` address or a bare UDT variable name into every
    /// statement of the body, which is why a computed target (`With
    /// Cells(r, c)`) couldn't be expressed at all.
    ///
    /// `With Sheets("name")`/`Worksheets("name")` keeps its own
    /// `Stmt::WithSheet` variant: that path was already runtime-resolved
    /// (the VM swaps `active_sheet` around the body), and it also pushes the
    /// sheet onto the runtime With stack so bare `.member` statements
    /// resolve against it.
    fn parse_with(&mut self) -> Result<Stmt, String> {
        self.expect_ident("with")?;

        // ── <range>.Font / <range>.Interior ───────────────────────────────────
        if let Some(stmt) = self.try_parse_with_format()? {
            return Ok(stmt);
        }

        // ── Sheets/Worksheets("name") ─────────────────────────────────────────
        if self.is_ident("sheets") || self.is_ident("worksheets") {
            // `With Worksheets("x").Range("A1:B2")` / `.Cells(r, c)`: an
            // object on that sheet, not the sheet itself.
            let start = self.pos;
            let slots = self.range_addr_slots.len();
            if let Ok(Some(obj)) = self.parse_object_expr()
                && self.is_stmt_end()
                && !matches!(&obj, ObjectExpr::MethodCall { method, .. }
                    if method == "worksheets" || method == "sheets")
            {
                return self.finish_with(WithTarget::Object(obj));
            }
            self.pos = start;
            self.range_addr_slots.truncate(slots);
            self.pending_workbook = None;
        }
        if (self.is_ident("sheets") || self.is_ident("worksheets"))
            && !self.with_header_continues_after_sheet()
        {
            self.advance();
            if *self.peek() == Tok::LParen {
                self.advance();
                // A literal name, or a computed key (`With Worksheets(i)`)
                // left as a slot for the VM to resolve on block entry.
                let name = if matches!(self.peek(), Tok::Str(_)) && *self.peek_at(1) == Tok::RParen
                {
                    self.consume_str()?.to_lowercase()
                } else {
                    let key = self.parse_expr()?;
                    let index = self.range_addr_slots.len();
                    self.range_addr_slots.push(key);
                    range_addr_slot(index)
                };
                self.expect_tok(Tok::RParen)?;
                self.eat_stmt_end()?;
                let body = self.parse_with_body()?;
                self.consume_end_kw("with")?;
                self.skip_nl();
                return Ok(Stmt::WithSheet {
                    sheet_name: name,
                    body,
                });
            }
            self.skip_to_eol();
            let body = self.parse_with_body()?;
            self.consume_end_kw("with")?;
            self.skip_nl();
            return Ok(Stmt::With {
                target: WithTarget::Unmodeled,
                body,
            });
        }

        // ── Cells(row, col) — a computed single-cell target ──────────────────
        if self.is_ident("cells") && *self.peek_at(1) == Tok::LParen {
            self.advance(); // 'cells'
            self.advance(); // '('
            let row = self.parse_expr()?;
            self.expect_tok(Tok::Comma)?;
            let col = self.parse_expr()?;
            self.expect_tok(Tok::RParen)?;
            return self.finish_with(WithTarget::Cells(row, col));
        }

        // ── Any object expression: Range("addr"), Union(...), <var>.Areas(n) ──
        if self.is_ident("range") || self.is_ident("union") {
            if let Some(obj) = self.parse_object_expr()? {
                return self.finish_with(WithTarget::Object(obj));
            }
            // Unrecognized shape — fall through to the no-op body below,
            // same leniency `parse_set` gives an unmodeled object target.
            self.skip_to_eol();
            let body = self.parse_with_body()?;
            self.consume_end_kw("with")?;
            self.skip_nl();
            return Ok(Stmt::With {
                target: WithTarget::Unmodeled,
                body,
            });
        }

        // ── With <collection>.Item(...) / <collection>(...) ────────────────
        // Collection object items can themselves be With targets without an
        // intermediate Set variable. Runtime evaluation still validates that
        // the selected item is an object.
        if ((*self.peek() == Tok::Dot
            && self.is_ident_at(1, "item")
            && *self.peek_at(2) == Tok::LParen)
            || (matches!(self.peek(), Tok::Ident(_))
                && (*self.peek_at(1) == Tok::LParen
                    || (*self.peek_at(1) == Tok::Dot
                        && self.is_ident_at(2, "item")
                        && *self.peek_at(3) == Tok::LParen))))
            && let Some(obj) = self.parse_object_expr()?
        {
            return self.finish_with(WithTarget::Object(obj));
        }

        // ── With <identifier> ────────────────────────────────────────────────
        // A Set-assigned Range/Worksheet object variable OR a UDT variable.
        // The parser can't tell which; the VM resolves it (see
        // `WithTarget::Var`). A trailing `.something` (e.g.
        // `With ws.Range("A1:B2")`) isn't modeled — skip to the no-op body
        // rather than mis-parsing it as a bare variable target.
        if matches!(self.peek(), Tok::Ident(_))
            && matches!(self.peek_at(1), Tok::Newline | Tok::Eof | Tok::Colon)
        {
            let var = self.consume_ident()?.to_lowercase();
            return self.finish_with(WithTarget::Var(var));
        }

        // ── With <object expression>: `ws.Range("A1:B2")`,
        // `wb.Worksheets("Data")`, `ThisWorkbook.Worksheets(1)` ───────────────
        if matches!(self.peek(), Tok::Ident(_)) && *self.peek_at(1) == Tok::Dot {
            let start = self.pos;
            let slots = self.range_addr_slots.len();
            if let Ok(Some(obj)) = self.parse_object_expr()
                && self.is_stmt_end()
            {
                return self.finish_with(WithTarget::Object(obj));
            }
            self.pos = start;
            self.range_addr_slots.truncate(slots);
            self.pending_workbook = None;
        }

        // ── Generic / Application etc. — no-op body ───────────────────────────
        self.skip_to_eol();
        let body = self.parse_with_body()?;
        self.consume_end_kw("with")?;
        self.skip_nl();
        Ok(Stmt::With {
            target: WithTarget::Unmodeled,
            body,
        })
    }

    /// `With Worksheets(...)` followed by `.Sort` (or another member): the
    /// header is an object expression, not the sheet itself.
    fn with_header_continues_after_sheet(&self) -> bool {
        if *self.peek_at(1) != Tok::LParen {
            return false;
        }
        let mut depth = 0usize;
        let mut i = self.pos + 1;
        while let Some(tok) = self.tokens.get(i) {
            match tok {
                Tok::LParen => depth += 1,
                Tok::RParen => {
                    depth -= 1;
                    if depth == 0 {
                        return matches!(self.tokens.get(i + 1), Some(Tok::Dot))
                            && matches!(self.tokens.get(i + 2), Some(Tok::Ident(m)) if m == "sort");
                    }
                }
                Tok::Newline | Tok::Eof => return false,
                _ => {}
            }
            i += 1;
        }
        false
    }

    /// `With <object>.Font` / `With <object>.Interior` (the header must end
    /// there). Restores the position and returns `None` otherwise.
    fn try_parse_with_format(&mut self) -> Result<Option<Stmt>, String> {
        let start = self.pos;
        let mut end = start;
        while !matches!(
            self.tokens.get(end),
            None | Some(Tok::Newline | Tok::Eof | Tok::Colon)
        ) {
            end += 1;
        }
        let group = match (end >= start + 3).then(|| (&self.tokens[end - 2], &self.tokens[end - 1]))
        {
            Some((Tok::Dot, Tok::Ident(name))) if name == "font" || name == "interior" => {
                name.clone()
            }
            _ => return Ok(None),
        };
        // `With r.Font` on an object variable.
        if end == start + 3
            && let Tok::Ident(name) = self.tokens[start].clone()
        {
            self.pos = end;
            return Ok(Some(self.finish_with(WithTarget::Format {
                object: ObjectExpr::Var(name.to_lowercase()),
                group,
            })?));
        }
        let slots = self.range_addr_slots.len();
        let parsed = self.parse_object_expr();
        match parsed {
            Ok(Some(object)) if self.pos == end - 2 => {
                self.pos = end;
                Ok(Some(
                    self.finish_with(WithTarget::Format { object, group })?,
                ))
            }
            _ => {
                self.pos = start;
                self.range_addr_slots.truncate(slots);
                Ok(None)
            }
        }
    }

    /// Shared tail of every recognized `With` target: eat the header's
    /// terminator, parse the body, consume `End With`.
    fn finish_with(&mut self, target: WithTarget) -> Result<Stmt, String> {
        self.eat_stmt_end()?;
        let body = self.parse_with_body()?;
        self.consume_end_kw("with")?;
        self.skip_nl();
        Ok(Stmt::With { target, body })
    }

    /// A With body is an ordinary statement list — `parse_stmt` recognizes a
    /// leading `.` on its own now, so nothing here special-cases it and a
    /// bare `.member` works at any nesting depth inside the body.
    fn parse_with_body(&mut self) -> Result<Vec<SpannedStmt>, String> {
        self.parse_stmts(|p| p.is_end_kw("with"))
    }

    /// One statement beginning with a bare `.` — `.Value = 1`,
    /// `.Cells(r, c).Value = v`, `.Range("A1").Formula = f`, `.a.b = 2`, or
    /// a read-only `.Method` with no assignment (a no-op). Reached from
    /// `parse_stmt`, so it is valid wherever a statement is, including
    /// inside an `If`/`For`/`Do`/`Select Case` nested in a With body — the
    /// gap the old parse-time rewrite had.
    fn parse_with_dot_stmt(&mut self) -> Result<Stmt, String> {
        // `.Borders(xlEdgeBottom).Weight = xlMedium`, `.PageSetup.Zoom =
        // False`: a sub-object of the With target, then its member.
        if matches!(self.peek_at(1), Tok::Ident(head) if WITH_OBJECT_HEADS.contains(&head.as_str()))
        {
            let start = self.pos;
            let slots = self.range_addr_slots.len();
            if let Ok(Some(stmt)) = self.parse_object_chain_stmt()
                && self.is_stmt_end()
            {
                return Ok(stmt);
            }
            self.pos = start;
            self.range_addr_slots.truncate(slots);
        }
        self.advance(); // consume '.'
        let head = match self.peek() {
            Tok::Ident(s) => s.clone(),
            _ => {
                self.skip_to_stmt_end();
                return Ok(Stmt::Unsupported {
                    reason: "With-block dotted statement is not recognized and was skipped"
                        .to_string(),
                });
            }
        };

        // `.SortFields.Clear` / `.SortFields.Add Key:=...` inside `With ws.Sort`.
        if head == "sortfields" && *self.peek_at(1) == Tok::Dot {
            let start = self.pos;
            let slots = self.range_addr_slots.len();
            self.pos = start - 1; // back to the leading '.'
            if let Ok(Some(stmt)) = self.parse_object_chain_stmt()
                && self.is_stmt_end()
            {
                return Ok(stmt);
            }
            self.pos = start;
            self.range_addr_slots.truncate(slots);
        }

        if head == "add" || head == "remove" {
            let start = self.pos;
            self.advance(); // method name
            let slots = self.range_addr_slots.len();
            match self.parse_collection_method_stmt(CollectionTarget::CurrentWith, &head) {
                Ok(stmt) => return Ok(stmt),
                // `.Add Type:=xlValidateList, Formula1:="a,b"` inside `With
                // r.Validation`: not Collection.Add's arguments.
                Err(_) if head == "add" => {
                    self.pos = start + 1;
                    self.range_addr_slots.truncate(slots);
                    let args = self.parse_method_call_args()?;
                    return Ok(Stmt::ObjectMethodCall {
                        target: ObjectTarget::CurrentWith,
                        method: head,
                        args,
                    });
                }
                Err(err) => return Err(err),
            }
        }

        // `.Cells(r, c)...` / `.Range("addr")...` — a qualified member of the
        // With target, not a field of it. Guarded on an immediate `(` so a
        // genuine UDT field literally named "cells"/"range" still parses as
        // a field (the same caution `parse_ident_stmt` already takes).
        if (head == "cells" || head == "range") && *self.peek_at(1) == Tok::LParen {
            self.advance(); // head
            self.advance(); // '('
            let member = if head == "cells" {
                let row = self.parse_expr()?;
                self.expect_tok(Tok::Comma)?;
                let col = self.parse_expr()?;
                self.expect_tok(Tok::RParen)?;
                let fields = self.parse_dot_field_chain()?;
                WithMember::Cells {
                    row: Box::new(row),
                    col: Box::new(col),
                    fields,
                }
            } else {
                let addr = self.consume_range_addr()?;
                self.expect_tok(Tok::RParen)?;
                let fields = self.parse_dot_field_chain()?;
                WithMember::Range { addr, fields }
            };
            return self.finish_with_dot(member, &head);
        }

        if *self.peek_at(1) != Tok::Eq
            && *self.peek_at(1) != Tok::Dot
            && !matches!(self.peek_at(1), Tok::Newline | Tok::Eof | Tok::Colon)
        {
            self.advance(); // method name
            let args = self.parse_method_call_args()?;
            if *self.peek() == Tok::Eq {
                self.advance();
                let value = self.parse_expr()?;
                return Ok(Stmt::ObjectPropertyLet {
                    target: ObjectTarget::CurrentWith,
                    member: head,
                    args,
                    value,
                });
            }
            return Ok(Stmt::ObjectMethodCall {
                target: ObjectTarget::CurrentWith,
                method: head,
                args,
            });
        }

        let mut fields = vec![self.consume_ident()?.to_lowercase()];
        while *self.peek() == Tok::Dot && matches!(self.peek_at(1), Tok::Ident(_)) {
            self.advance(); // '.'
            fields.push(self.consume_ident()?.to_lowercase());
        }
        if fields.len() == 1 {
            fields[0] = canonical_member_path(&fields[0]);
        }
        // `.Delete`, `.ClearContents`: a method of the With target. Other
        // bare members stay reported as unsupported.
        if fields.len() == 1
            && self.is_stmt_end()
            && matches!(
                fields[0].as_str(),
                "delete" | "clear" | "clearcontents" | "apply"
            )
        {
            return Ok(Stmt::ObjectMethodCall {
                target: ObjectTarget::CurrentWith,
                method: fields.pop().expect("one field"),
                args: Vec::new(),
            });
        }
        // `.Merge`, `.Merge True`, `.Merge Across:=True`, `.UnMerge`.
        if fields.len() == 1
            && matches!(fields[0].as_str(), "merge" | "unmerge")
            && *self.peek() != Tok::Eq
        {
            let args = self.parse_bare_call_args()?;
            return Ok(Stmt::ObjectMethodCall {
                target: ObjectTarget::CurrentWith,
                method: fields.pop().expect("one field"),
                args,
            });
        }
        let described = fields.join(".");
        self.finish_with_dot(WithMember::Fields(fields), &described)
    }

    /// Zero or more `.field` segments after a `.Cells(...)`/`.Range(...)`
    /// qualifier — `.Cells(1, 1).Value` yields `["value"]`.
    fn parse_dot_field_chain(&mut self) -> Result<Vec<String>, String> {
        let mut fields = vec![];
        while *self.peek() == Tok::Dot && matches!(self.peek_at(1), Tok::Ident(_)) {
            self.advance(); // '.'
            fields.push(self.consume_ident()?.to_lowercase());
        }
        Ok(fields)
    }

    /// Requires the `= <expr>` that turns a bare `.member` into a statement.
    /// Without one it's a property/method *read*, which has no effect —
    /// degraded to `Stmt::Unsupported` rather than a parse error, the same
    /// no-op-on-unmodeled-construct precedent used everywhere else here.
    fn finish_with_dot(&mut self, member: WithMember, described: &str) -> Result<Stmt, String> {
        if *self.peek() == Tok::Eq {
            self.advance();
            let value = self.parse_expr()?;
            return Ok(Stmt::WithDot { member, value });
        }
        self.skip_to_stmt_end();
        Ok(Stmt::Unsupported {
            reason: format!(
                "With-block '.{}' read without assignment has no effect",
                described
            ),
        })
    }

    fn parse_exit(&mut self) -> Result<Stmt, String> {
        self.expect_ident("exit")?;
        match self.consume_ident()?.as_str() {
            "for" => Ok(Stmt::ExitFor),
            "do" => Ok(Stmt::ExitDo),
            "sub" => Ok(Stmt::ExitSub),
            "function" => Ok(Stmt::ExitFunction),
            other => Err(format!("unknown exit target: {}", other)),
        }
    }

    fn parse_on_error(&mut self) -> Result<Stmt, String> {
        self.expect_ident("on")?;
        self.expect_ident("error")?;
        if self.is_ident("resume") {
            self.advance();
            self.expect_ident("next")?;
            Ok(Stmt::OnError { resume_next: true })
        } else if self.is_ident("goto") {
            self.advance();
            match self.peek().clone() {
                Tok::Int(0) => {
                    self.advance();
                    Ok(Stmt::OnError { resume_next: false })
                }
                Tok::Ident(_) => {
                    let label = self.consume_ident()?;
                    Ok(Stmt::OnErrorGoTo(label))
                }
                _ => {
                    self.advance();
                    Ok(Stmt::OnError { resume_next: false })
                }
            }
        } else {
            Err(format!("unexpected On Error action: {:?}", self.peek()))
        }
    }

    /// `Err.Clear` / `Err.Raise Number[, Source][, Description][, HelpFile]
    /// [, HelpContext]`. Real VBA's positional slots are (Number, Source,
    /// Description, HelpFile, HelpContext); any of the four after Number
    /// may be skipped with a bare comma (`Err.Raise 513, , "custom text"`
    /// — the idiomatic form for "no custom Source"), so this can't just
    /// split on commas positionally without risking reading a supplied
    /// Description as Source.
    fn parse_err_stmt(&mut self) -> Result<Stmt, String> {
        self.expect_ident("err")?;
        self.expect_tok(Tok::Dot)?;
        if self.is_ident("clear") {
            self.advance();
            return Ok(Stmt::ErrClear);
        }
        self.expect_ident("raise")?;
        let number = self.parse_expr()?;
        // Source, Description, HelpFile, HelpContext, in that fixed order —
        // each slot only advances past its own leading comma, so a bare
        // comma correctly skips exactly one slot.
        let mut rest: [Option<Expr>; 4] = [None, None, None, None];
        for slot in rest.iter_mut() {
            if *self.peek() != Tok::Comma {
                break;
            }
            self.advance();
            if *self.peek() != Tok::Comma && !self.is_stmt_end() {
                *slot = Some(self.parse_expr()?);
            }
        }
        let [source, description, help_file, help_context] = rest;
        Ok(Stmt::ErrRaise {
            number,
            source,
            description,
            help_file,
            help_context,
        })
    }

    fn is_stmt_end(&self) -> bool {
        matches!(self.peek(), Tok::Newline | Tok::Eof | Tok::Colon)
    }

    // ── Simple statements ──────────────────────────────────────────────────────

    /// Known VBA built-in type names that do NOT correspond to a user-defined type.
    fn is_vba_builtin_type(name: &str) -> bool {
        matches!(
            name,
            "integer"
                | "long"
                | "longlong"
                | "single"
                | "double"
                | "currency"
                | "boolean"
                | "string"
                | "date"
                | "object"
                | "variant"
                | "byte"
                | "decimal"
        )
    }

    /// `Dim <decl> [, <decl> ...]` — each declarator is parsed by
    /// `parse_dim_declarator`; a single declarator returns exactly what it
    /// used to (no `DimMulti` wrapper, so existing single-declarator tests
    /// stay byte-for-byte unchanged), two or more wrap into `DimMulti`.
    fn parse_dim(&mut self) -> Result<Stmt, String> {
        self.expect_ident("dim")?;
        let mut decls = vec![self.parse_dim_declarator()?];
        while *self.peek() == Tok::Comma {
            self.advance();
            decls.push(self.parse_dim_declarator()?);
        }
        if decls.len() == 1 {
            Ok(decls.pop().unwrap())
        } else {
            Ok(Stmt::DimMulti(decls))
        }
    }

    /// One `Dim`/`Public`/`Private`/`Static` declarator: `name [(sizes)] [As
    /// TypeName]`. Consumes exactly the declarator's own tokens — trailing
    /// `, nextDecl` is left for the caller's comma loop, and the terminating
    /// newline is left for the statement dispatcher's `eat_stmt_end()`.
    fn parse_dim_declarator(&mut self) -> Result<Stmt, String> {
        // dim_array_decl: ident (
        if matches!(self.peek(), Tok::Ident(_)) && *self.peek_at(1) == Tok::LParen {
            let name = self.consume_ident()?;
            self.advance(); // (
            // `Dim arr()` — empty parens, a dynamic array sized later by
            // `ReDim` — has no dimensions to parse at all.
            let mut sizes = Vec::new();
            if *self.peek() != Tok::RParen {
                sizes.push(self.parse_array_dim()?);
                while *self.peek() == Tok::Comma {
                    self.advance();
                    sizes.push(self.parse_array_dim()?);
                }
            }
            self.expect_tok(Tok::RParen)?;
            if self.is_ident("as") {
                self.advance();
                let type_name = self.consume_qualified_type_name()?;
                if type_name == "object" || !Self::is_vba_builtin_type(&type_name) {
                    return Ok(Stmt::DimArrayRecord {
                        name,
                        sizes,
                        type_name,
                    });
                }
            }
            Ok(Stmt::DimArray { name, sizes })
        } else if matches!(self.peek(), Tok::Ident(_)) {
            // Dim varName [As TypeName]
            let var = self.consume_ident()?;
            if self.is_ident("as") {
                self.advance();
                let instantiate = if self.is_ident("new") {
                    self.advance();
                    true
                } else {
                    false
                };
                let type_name = self.consume_qualified_type_name()?;
                if instantiate && type_name == "collection" {
                    return Ok(Stmt::DimObjectNew {
                        var,
                        type_name,
                        value: ObjectExpr::NewCollection,
                    });
                }
                if instantiate && type_name == "scripting.dictionary" {
                    return Ok(Stmt::DimObjectNew {
                        var,
                        type_name: "scripting.dictionary".to_string(),
                        value: ObjectExpr::NewDictionary,
                    });
                }
                if instantiate {
                    return Ok(Stmt::DimObjectNew {
                        var,
                        value: ObjectExpr::NewClass(type_name.clone()),
                        type_name,
                    });
                }
                // Emit DimRecord only for non-built-in types (user-defined types).
                if type_name == "object" || !Self::is_vba_builtin_type(&type_name) {
                    return Ok(Stmt::DimRecord { var, type_name });
                }
            }
            // Built-in type or bare Dim → no-op. Consume any trailing
            // per-declarator syntax this grammar doesn't model (e.g. `As
            // String * 10`'s fixed-length-string suffix) up to the next
            // declarator-separating comma, so it reaches the outer comma
            // loop instead of hard-failing at `eat_stmt_end()` — the
            // single-declarator form had this same tolerance (bounded by
            // EOL instead of comma) before the comma loop existed.
            while !matches!(
                self.peek(),
                Tok::Comma | Tok::Newline | Tok::Eof | Tok::Colon
            ) {
                self.advance();
            }
            Ok(Stmt::DimBare { var })
        } else {
            // Not even an identifier here (malformed `Dim`) — same
            // permissive no-op the pre-comma-loop parser gave any
            // unparseable `Dim` line, just bounded by comma now so a
            // trailing `, nextDecl` still reaches the outer loop.
            while !matches!(
                self.peek(),
                Tok::Comma | Tok::Newline | Tok::Eof | Tok::Colon
            ) {
                self.advance();
            }
            Ok(Stmt::Dim)
        }
    }

    /// One dimension inside a `Dim`/`ReDim` size list: a bare upper-bound
    /// expression (`5`), or an explicit `lo To hi` pair (`2 To 8`).
    fn parse_array_dim(&mut self) -> Result<ArrayDim, String> {
        let first = self.parse_expr()?;
        if self.is_ident("to") {
            self.advance();
            let upper = self.parse_expr()?;
            Ok(ArrayDim {
                lower: Some(first),
                upper,
            })
        } else {
            Ok(ArrayDim {
                lower: None,
                upper: first,
            })
        }
    }

    // ── Object references (Milestone B7c) ──────────────────────────────────────

    /// `Set <var> = <rhs>` — dispatched from `parse_stmt` like `Dim`/`Const`.
    /// If `<rhs>` isn't a shape `parse_object_expr` recognizes (e.g. `Set d =
    /// CreateObject(...)`, `Set rng = Nothing`, `Set ws = ActiveWorkbook.
    /// Sheets(1)`), the whole statement degrades to `Stmt::Unsupported`
    /// rather than a hard parse error — same precedent as `Stmt::Dim`/the
    /// generic `.Method` no-op in `parse_ident_stmt`: an otherwise-working
    /// macro that happens to use an unmodeled `Set` target should still run.
    fn parse_set(&mut self) -> Result<Stmt, String> {
        self.expect_ident("set")?;
        let current_with_member = if *self.peek() == Tok::Dot {
            self.advance();
            Some(self.consume_ident()?)
        } else {
            None
        };
        let var = if current_with_member.is_none() {
            self.consume_ident()?
        } else {
            String::new()
        };
        if let Some(member) = current_with_member {
            let args = if *self.peek() == Tok::LParen {
                self.advance();
                let args = self.parse_arg_list()?;
                self.expect_tok(Tok::RParen)?;
                args
            } else {
                Vec::new()
            };
            self.expect_tok(Tok::Eq)?;
            let value = self
                .parse_object_expr()?
                .ok_or_else(|| "Property Set requires an object expression".to_string())?;
            return Ok(Stmt::SetObjectMember {
                target: ObjectTarget::CurrentWith,
                member,
                args,
                value,
            });
        }
        if *self.peek() == Tok::LParen {
            self.advance();
            let args = self.parse_arg_list()?;
            self.expect_tok(Tok::RParen)?;
            self.expect_tok(Tok::Eq)?;
            let value = self
                .parse_object_expr()?
                .ok_or_else(|| "object-array Set requires an object expression".to_string())?;
            return Ok(Stmt::SetObjectArray {
                name: var,
                indices: args,
                value,
            });
        }
        if *self.peek() == Tok::Dot {
            self.advance();
            let member = self.consume_ident()?;
            let args = if *self.peek() == Tok::LParen {
                self.advance();
                let args = self.parse_arg_list()?;
                self.expect_tok(Tok::RParen)?;
                args
            } else {
                Vec::new()
            };
            self.expect_tok(Tok::Eq)?;
            let value = self
                .parse_object_expr()?
                .ok_or_else(|| "Property Set requires an object expression".to_string())?;
            return Ok(Stmt::SetObjectMember {
                target: ObjectTarget::Variable(var),
                member,
                args,
                value,
            });
        }
        self.expect_tok(Tok::Eq)?;
        let rhs_name = match self.peek() {
            Tok::Ident(name) => name.clone(),
            _ => "<expression>".to_string(),
        };
        match self.parse_object_expr()? {
            Some(value) => Ok(Stmt::Set { var, value }),
            None => {
                // NOT `skip_to_eol()` — that also consumes the trailing
                // newline, and `parse_stmt`'s "set" dispatch arm already
                // calls `eat_stmt_end()` after this returns (same double-
                // consumption pitfall `parse_ident_stmt`'s "bare ident"
                // no-op branch avoids the same way).
                self.skip_to_stmt_end();
                Ok(Stmt::Unsupported {
                    reason: format!(
                        "'Set {} = {} ...' targets an unmodeled object expression and was skipped",
                        var, rhs_name
                    ),
                })
            }
        }
    }

    /// Parses one reference-typed expression: `Range("...")`, an existing
    /// object variable, or `Union(...)`/`.Areas(n)`/`.SpecialCells(...)`
    /// applied to either of those. Returns `Ok(None)` (not `Err`) for
    /// anything it doesn't recognize — callers must still consume/skip the
    /// remainder of the statement themselves (see `parse_set`); partial
    /// speculative token consumption before bailing is harmless since every
    /// caller falls back to `skip_to_eol` on `None`.
    fn parse_object_expr(&mut self) -> Result<Option<ObjectExpr>, String> {
        match self.peek().clone() {
            Tok::Dot if self.is_ident_at(1, "item") && *self.peek_at(2) == Tok::LParen => {
                self.advance(); // '.'
                self.advance(); // 'item'
                self.advance(); // '('
                let index = self.parse_expr()?;
                self.expect_tok(Tok::RParen)?;
                Ok(Some(ObjectExpr::CollectionItem {
                    target: CollectionTarget::CurrentWith,
                    index: Box::new(index),
                }))
            }
            Tok::Dot if matches!(self.peek_at(1), Tok::Ident(_)) => {
                self.advance();
                let member = self.consume_ident()?;
                if *self.peek() == Tok::LParen {
                    self.advance();
                    let args = self.parse_arg_list()?;
                    self.expect_tok(Tok::RParen)?;
                    let call = ObjectExpr::MethodCall {
                        target: ObjectTarget::CurrentWith,
                        method: member.clone(),
                        args,
                    };
                    // `.Range("A1").Offset(1)`, `.Cells(r, 1).End(xlUp)`
                    if NAV_MEMBERS.contains(&member.as_str()) {
                        self.parse_object_suffix(call)
                    } else {
                        Ok(Some(call))
                    }
                } else {
                    let read = ObjectExpr::Member {
                        target: ObjectTarget::CurrentWith,
                        member: member.clone(),
                    };
                    if NAV_MEMBERS.contains(&member.as_str())
                        && (member != "sort" || self.sort_is_object_at(0))
                    {
                        self.parse_object_suffix(read)
                    } else {
                        Ok(Some(read))
                    }
                }
            }
            Tok::Ident(ref s) if s == "new" => {
                self.advance();
                if self.is_ident("collection") {
                    self.advance();
                    Ok(Some(ObjectExpr::NewCollection))
                } else if self.is_ident("scripting")
                    && *self.peek_at(1) == Tok::Dot
                    && self.is_ident_at(2, "dictionary")
                {
                    self.advance();
                    self.advance();
                    self.advance();
                    Ok(Some(ObjectExpr::NewDictionary))
                } else {
                    Ok(Some(ObjectExpr::NewClass(self.consume_ident()?)))
                }
            }
            // `CreateObject("Scripting.Dictionary")` (late binding, the
            // common form in real macros) is the same pure in-memory
            // dictionary as `New Scripting.Dictionary`. Every other ProgID
            // stays unmodeled, so the run is still stopped as an external
            // effect.
            Tok::Ident(ref s)
                if s == "createobject"
                    && *self.peek_at(1) == Tok::LParen
                    && matches!(self.peek_at(2), Tok::Str(p) if p.eq_ignore_ascii_case("scripting.dictionary"))
                    && *self.peek_at(3) == Tok::RParen =>
            {
                self.pos += 4;
                Ok(Some(ObjectExpr::NewDictionary))
            }
            Tok::Ident(ref s) if s == "range" => {
                self.advance();
                self.expect_tok(Tok::LParen)?;
                let addr = self.consume_range_addr()?.to_uppercase();
                self.expect_tok(Tok::RParen)?;
                self.parse_object_suffix(ObjectExpr::RangeLit(addr))
            }
            // `Cells.Find(...)` / `Columns(1).Find(...)` / `Rows(2).Find(...)`
            // on the active sheet.
            Tok::Ident(ref s)
                if s == "cells"
                    && *self.peek_at(1) == Tok::Dot
                    && matches!(self.peek_at(2), Tok::Ident(_)) =>
            {
                self.advance();
                self.parse_object_suffix(ObjectExpr::RangeLit(WHOLE_SHEET_ADDR.to_string()))
            }
            Tok::Ident(ref s)
                if (s == "columns" || s == "rows") && *self.peek_at(1) == Tok::LParen =>
            {
                let helper = if s == "columns" {
                    "__columns_address"
                } else {
                    "__rows_address"
                };
                self.advance();
                self.advance();
                let index = self.parse_expr()?;
                self.expect_tok(Tok::RParen)?;
                let slot = self.range_addr_slots.len();
                self.range_addr_slots.push(Expr::FuncCall {
                    name: helper.to_string(),
                    args: vec![index],
                });
                self.parse_object_suffix(ObjectExpr::RangeLit(range_addr_slot(slot)))
            }
            Tok::Ident(ref s)
                if matches!(s.as_str(), "worksheets" | "sheets")
                    && *self.peek_at(1) == Tok::Dot
                    && self.is_ident_at(2, "add") =>
            {
                self.pos += 3;
                let args = if *self.peek() == Tok::LParen {
                    self.advance();
                    let args = self.parse_arg_list()?;
                    self.expect_tok(Tok::RParen)?;
                    args
                } else {
                    Vec::new()
                };
                self.parse_object_suffix(ObjectExpr::SheetsAdd(args))
            }
            Tok::Ident(ref s) if matches!(s.as_str(), "worksheets" | "sheets") => {
                let method = self.consume_ident()?;
                self.expect_tok(Tok::LParen)?;
                let sheet = self.parse_sheet_key()?;
                self.expect_tok(Tok::RParen)?;
                self.parse_object_suffix(ObjectExpr::MethodCall {
                    target: ObjectTarget::Variable("thisworkbook".to_string()),
                    method,
                    args: vec![sheet],
                })
            }
            // `Cells(r, c)` / `Rows(n)`-less `Rows` / `ActiveSheet` / the
            // `ThisWorkbook.`/`Application.` qualifiers in object position.
            Tok::Ident(ref s) if s == "cells" && *self.peek_at(1) == Tok::LParen => {
                self.advance();
                self.advance();
                let args = self.parse_arg_list()?;
                self.expect_tok(Tok::RParen)?;
                self.parse_object_suffix(ObjectExpr::Nav {
                    base: Box::new(active_sheet_object()),
                    member: "cells".to_string(),
                    args,
                })
            }
            Tok::Ident(ref s) if s == "activesheet" => {
                self.advance();
                self.parse_object_suffix(active_sheet_object())
            }
            Tok::Ident(ref s)
                if matches!(
                    s.as_str(),
                    "thisworkbook" | "activeworkbook" | "application"
                ) && *self.peek_at(1) == Tok::Dot
                    && (self.is_ident_at(2, "worksheets")
                        || self.is_ident_at(2, "sheets")
                        || self.is_ident_at(2, "activesheet")
                        || self.is_ident_at(2, "union")
                        || self.is_ident_at(2, "intersect")
                        || self.is_ident_at(2, "range")
                        || self.is_ident_at(2, "cells")) =>
            {
                let qualifier = self.consume_ident()?;
                self.advance();
                if self.is_ident("worksheets") || self.is_ident("sheets") {
                    self.pending_workbook = Some(Expr::Var(qualifier));
                }
                let object = self.parse_object_expr();
                self.pending_workbook = None;
                object
            }
            Tok::Ident(ref s) if s == "workbooks" && *self.peek_at(1) == Tok::LParen => {
                self.advance();
                self.advance();
                let item = self.parse_expr()?;
                self.expect_tok(Tok::RParen)?;
                self.parse_object_suffix(ObjectExpr::WorkbooksItem(Box::new(item)))
            }
            Tok::Ident(ref s)
                if s == "workbooks"
                    && *self.peek_at(1) == Tok::Dot
                    && self.is_ident_at(2, "open") =>
            {
                self.pos += 3;
                let args = if *self.peek() == Tok::LParen {
                    self.advance();
                    let args = self.parse_arg_list()?;
                    self.expect_tok(Tok::RParen)?;
                    args
                } else {
                    Vec::new()
                };
                self.parse_object_suffix(ObjectExpr::WorkbooksOpen(args))
            }
            Tok::Ident(ref s) if s == "intersect" => {
                self.advance();
                self.expect_tok(Tok::LParen)?;
                let mut parts = vec![];
                loop {
                    match self.parse_object_expr()? {
                        Some(p) => parts.push(p),
                        None => return Ok(None),
                    }
                    if *self.peek() == Tok::Comma {
                        self.advance();
                    } else {
                        break;
                    }
                }
                self.expect_tok(Tok::RParen)?;
                self.parse_object_suffix(ObjectExpr::Intersect(parts))
            }
            Tok::Ident(ref s) if s == "union" => {
                self.advance();
                self.expect_tok(Tok::LParen)?;
                let mut parts = vec![];
                loop {
                    match self.parse_object_expr()? {
                        Some(p) => parts.push(p),
                        None => return Ok(None),
                    }
                    if *self.peek() == Tok::Comma {
                        self.advance();
                    } else {
                        break;
                    }
                }
                self.expect_tok(Tok::RParen)?;
                self.parse_object_suffix(ObjectExpr::Union(parts))
            }
            Tok::Ident(ref name)
                if matches!(name.as_str(), "createobject" | "getobject")
                    && *self.peek_at(1) == Tok::LParen =>
            {
                // These two built-ins cross elixcee's external-object
                // boundary.  Their call syntax is indistinguishable from a
                // Collection's default `Item` member at this stage, so keep
                // them on the established Unsupported/security path instead
                // of treating them as `collection(index)`.
                Ok(None)
            }
            Tok::Ident(name) => {
                // A bare identifier in object position: an existing object
                // variable (`Set b = a`, `Set b = a.Areas(1)`). A directly
                // following argument list is Collection's default `Item`
                // member (`Set b = items(1)`); known external object
                // factories are excluded above and stay Unsupported.
                self.advance();
                if *self.peek() == Tok::LParen {
                    self.advance();
                    let indices = self.parse_arg_list()?;
                    self.expect_tok(Tok::RParen)?;
                    if indices.len() == 1 {
                        Ok(Some(ObjectExpr::CollectionItem {
                            target: CollectionTarget::Variable(name),
                            index: Box::new(indices.into_iter().next().unwrap()),
                        }))
                    } else {
                        Ok(Some(ObjectExpr::ObjectArrayItem { name, indices }))
                    }
                } else if *self.peek() == Tok::Dot
                    && self.is_ident_at(1, "item")
                    && *self.peek_at(2) == Tok::LParen
                {
                    self.advance(); // '.'
                    self.advance(); // 'item'
                    self.advance(); // '('
                    let args = self.parse_arg_list()?;
                    self.expect_tok(Tok::RParen)?;
                    if args.len() == 1 {
                        Ok(Some(ObjectExpr::CollectionItem {
                            target: CollectionTarget::Variable(name),
                            index: Box::new(args.into_iter().next().unwrap()),
                        }))
                    } else {
                        Ok(Some(ObjectExpr::MethodCall {
                            target: ObjectTarget::Variable(name),
                            method: "item".to_string(),
                            args,
                        }))
                    }
                } else if *self.peek() == Tok::Dot
                    && ["areas", "specialcells", "find", "findnext", "findprevious"]
                        .iter()
                        .any(|member| self.is_ident_at(1, member))
                {
                    self.parse_object_suffix(ObjectExpr::Var(name))
                } else if *self.peek() == Tok::Dot
                    && TABLE_NAV_MEMBERS
                        .iter()
                        .any(|member| self.is_ident_at(1, member))
                {
                    // `lo.ListRows.Add`, `ws.ListObjects("T").DataBodyRange`.
                    self.parse_object_suffix(ObjectExpr::Var(name))
                } else if *self.peek() == Tok::Dot && matches!(self.peek_at(1), Tok::Ident(_)) {
                    self.advance();
                    let member = self.consume_ident()?;
                    let object = if *self.peek() == Tok::LParen {
                        self.advance();
                        let args = self.parse_arg_list()?;
                        self.expect_tok(Tok::RParen)?;
                        ObjectExpr::MethodCall {
                            target: ObjectTarget::Variable(name),
                            method: member,
                            args,
                        }
                    } else if member == "cells" {
                        // `ws.Cells` as a whole: every cell of the sheet.
                        ObjectExpr::MethodCall {
                            target: ObjectTarget::Variable(name),
                            method: "range".to_string(),
                            args: vec![Expr::Str(WHOLE_SHEET_ADDR.to_string())],
                        }
                    } else {
                        ObjectExpr::Member {
                            target: ObjectTarget::Variable(name),
                            member,
                        }
                    };
                    // `ws.Range("A:A").Find(...)`, `ws.Cells.Find(...)`.
                    self.parse_object_suffix(object)
                } else {
                    self.parse_object_suffix(ObjectExpr::Var(name))
                }
            }
            _ => Ok(None),
        }
    }

    /// Chains zero or more `.Areas(n)` / `.SpecialCells(Type[, Value])`
    /// suffixes onto `base`. Any other `.property` (notably `.Value`, which
    /// belongs to a different grammar entirely — see `Stmt::RecordSet`'s
    /// object-variable special case in the VM) is left unconsumed: this
    /// function only ever advances past a `.` it's about to fully parse.
    /// Whether a `.Sort` whose next token is at `offset` is the Sort
    /// *object* (`ws.Sort.SortFields...`, `With ws.Sort`) rather than the
    /// `Range.Sort Key1:=...` method: it is followed by a `.` or ends the
    /// statement.
    fn sort_is_object_at(&self, offset: usize) -> bool {
        matches!(
            self.peek_at(offset),
            Tok::Dot | Tok::Newline | Tok::Eof | Tok::Colon
        )
    }

    fn parse_object_suffix(&mut self, base: ObjectExpr) -> Result<Option<ObjectExpr>, String> {
        let mut cur = base;
        loop {
            if *self.peek() != Tok::Dot {
                break;
            }
            if self.is_ident_at(1, "find") && *self.peek_at(2) == Tok::LParen {
                self.advance(); // '.'
                self.advance(); // 'find'
                cur = self.parse_find_args(cur)?;
                continue;
            }
            if (self.is_ident_at(1, "findnext") || self.is_ident_at(1, "findprevious"))
                && *self.peek_at(2) == Tok::LParen
            {
                self.advance(); // '.'
                let previous = self.consume_ident()? == "findprevious";
                self.advance(); // '('
                if self.is_ident("after") && *self.peek_at(1) == Tok::ColonEq {
                    self.advance();
                    self.advance();
                }
                let after = if *self.peek() == Tok::RParen {
                    None
                } else {
                    Some(Box::new(self.parse_find_after()?))
                };
                self.expect_tok(Tok::RParen)?;
                cur = ObjectExpr::FindNext {
                    base: Box::new(cur),
                    after,
                    previous,
                };
                continue;
            }
            if let Tok::Ident(member) = self.peek_at(1).clone()
                && (member != "sort" || self.sort_is_object_at(2))
                && (NAV_MEMBERS.contains(&member.as_str())
                    || (matches!(member.as_str(), "worksheets" | "sheets")
                        && *self.peek_at(2) == Tok::LParen
                        && matches!(
                            cur,
                            ObjectExpr::WorkbooksItem(_) | ObjectExpr::WorkbooksOpen(_)
                        )))
            {
                self.advance(); // '.'
                self.advance(); // member
                let args = if *self.peek() == Tok::LParen {
                    self.advance();
                    let args = self.parse_arg_list()?;
                    self.expect_tok(Tok::RParen)?;
                    args
                } else {
                    Vec::new()
                };
                cur = ObjectExpr::Nav {
                    base: Box::new(cur),
                    member,
                    args,
                };
                continue;
            }
            // `lo.ListRows.Add` / `ws.ListObjects.Add(...)` / `.ListRows.Item(i)`
            // used as an object: followed by `(`, `.` or the end of the
            // statement (a bare-argument `.Add a, b` stays a method call).
            if let ObjectExpr::Nav { member: list, .. } = &cur
                && matches!(
                    list.as_str(),
                    "listrows" | "listobjects" | "listcolumns" | "formatconditions" | "sortfields"
                )
                && (self.is_ident_at(1, "add")
                    || self.is_ident_at(1, "item")
                    || (list == "sortfields" && self.is_ident_at(1, "add2"))
                    || (list == "formatconditions"
                        && [
                            "adduniquevalues",
                            "addtop10",
                            "addaboveaverage",
                            "adddatabar",
                            "addcolorscale",
                        ]
                        .iter()
                        .any(|m| self.is_ident_at(1, m))))
                && matches!(
                    self.peek_at(2),
                    Tok::LParen | Tok::Dot | Tok::Newline | Tok::Eof | Tok::Colon
                )
            {
                self.advance(); // '.'
                let member = self.consume_ident()?;
                let args = if *self.peek() == Tok::LParen {
                    self.advance();
                    let args = self.parse_arg_list()?;
                    self.expect_tok(Tok::RParen)?;
                    args
                } else {
                    Vec::new()
                };
                cur = ObjectExpr::Nav {
                    base: Box::new(cur),
                    member,
                    args,
                };
                continue;
            }
            let is_areas = self.is_ident_at(1, "areas") && *self.peek_at(2) == Tok::LParen;
            let is_special = self.is_ident_at(1, "specialcells");
            if !is_areas && !is_special {
                break;
            }
            self.advance(); // '.'
            self.advance(); // 'areas' | 'specialcells'
            if is_areas {
                self.expect_tok(Tok::LParen)?;
                let index = self.parse_expr()?;
                self.expect_tok(Tok::RParen)?;
                cur = ObjectExpr::Area(Box::new(cur), Box::new(index));
            } else {
                self.expect_tok(Tok::LParen)?;
                if self.is_ident("type") && *self.peek_at(1) == Tok::ColonEq {
                    self.advance();
                    self.advance();
                }
                let cell_type = self.parse_expr()?;
                let value = if *self.peek() == Tok::Comma {
                    self.advance();
                    if self.is_ident("value") && *self.peek_at(1) == Tok::ColonEq {
                        self.advance();
                        self.advance();
                    }
                    Some(Box::new(self.parse_expr()?))
                } else {
                    None
                };
                self.expect_tok(Tok::RParen)?;
                cur = ObjectExpr::SpecialCells {
                    base: Box::new(cur),
                    cell_type: Box::new(cell_type),
                    value,
                };
            }
        }
        Ok(Some(cur))
    }

    /// The argument list of `.Find(...)`, with `.Find` already consumed.
    fn parse_find_args(&mut self, base: ObjectExpr) -> Result<ObjectExpr, String> {
        const POSITIONS: [&str; 7] = [
            "what",
            "after",
            "lookin",
            "lookat",
            "searchorder",
            "searchdirection",
            "matchcase",
        ];
        self.expect_tok(Tok::LParen)?;
        let mut what = None;
        let mut after = None;
        let mut options = FindOptions::default();
        let mut position = 0;
        while *self.peek() != Tok::RParen {
            let name = if matches!(self.peek(), Tok::Ident(_)) && *self.peek_at(1) == Tok::ColonEq {
                let name = self.consume_ident()?;
                self.advance(); // ':='
                name
            } else {
                POSITIONS.get(position).copied().unwrap_or("").to_string()
            };
            position += 1;
            if *self.peek() == Tok::Comma {
                // An empty positional argument: `.Find("x", , xlValues)`.
                self.advance();
                continue;
            }
            match name.as_str() {
                "after" => after = Some(Box::new(self.parse_find_after()?)),
                other => {
                    let value = Box::new(self.parse_expr()?);
                    match other {
                        "what" => what = Some(value),
                        "lookin" => options.look_in = Some(value),
                        "lookat" => options.look_at = Some(value),
                        "searchorder" => options.search_order = Some(value),
                        "searchdirection" => options.search_direction = Some(value),
                        "matchcase" => options.match_case = Some(value),
                        // MatchByte:=, SearchFormat:= have no effect here.
                        _ => {}
                    }
                }
            }
            if *self.peek() == Tok::Comma {
                self.advance();
            } else {
                break;
            }
        }
        self.expect_tok(Tok::RParen)?;
        let what = what.ok_or_else(|| "Find requires a What argument".to_string())?;
        Ok(ObjectExpr::Find {
            base: Box::new(base),
            what,
            after,
            options,
        })
    }

    /// The `After` cell of `Find`/`FindNext`: a Range object expression.
    fn parse_find_after(&mut self) -> Result<ObjectExpr, String> {
        if self.is_ident("cells") && *self.peek_at(1) == Tok::LParen {
            self.advance();
            self.advance();
            let row = self.parse_expr()?;
            self.expect_tok(Tok::Comma)?;
            let col = self.parse_expr()?;
            self.expect_tok(Tok::RParen)?;
            let index = self.range_addr_slots.len();
            self.range_addr_slots.push(range_addr_part(Expr::CellRead {
                row: Box::new(row),
                col: Box::new(col),
            }));
            return Ok(ObjectExpr::RangeLit(range_addr_slot(index)));
        }
        self.parse_object_expr()?
            .ok_or_else(|| "Find: After must be a Range".to_string())
    }

    /// `Erase <name>` — real VBA's comma-separated `Erase a, b` form isn't
    /// parsed (no case needs it).
    fn parse_erase(&mut self) -> Result<Stmt, String> {
        self.expect_ident("erase")?;
        let name = self.consume_ident()?;
        Ok(Stmt::Erase { name })
    }

    fn parse_redim(&mut self) -> Result<Stmt, String> {
        self.expect_ident("redim")?;
        let preserve = if self.is_ident("preserve") {
            self.advance();
            true
        } else {
            false
        };
        let name = self.consume_ident()?;
        self.expect_tok(Tok::LParen)?;
        let mut sizes = vec![self.parse_array_dim()?];
        while *self.peek() == Tok::Comma {
            self.advance();
            sizes.push(self.parse_array_dim()?);
        }
        self.expect_tok(Tok::RParen)?;
        if self.is_ident("as") {
            self.advance();
            self.consume_ident()?;
        }
        Ok(Stmt::ReDim {
            name,
            sizes,
            preserve,
        })
    }

    fn parse_const(&mut self) -> Result<Stmt, String> {
        self.expect_ident("const")?;
        let var = self.consume_ident()?;
        if self.is_ident("as") {
            self.advance();
            self.consume_ident()?;
        }
        self.expect_tok(Tok::Eq)?;
        let value = self.parse_expr()?;
        Ok(Stmt::Assignment { var, value })
    }

    fn parse_msgbox(&mut self) -> Result<Stmt, String> {
        self.expect_ident("msgbox")?;
        let message = self.parse_expr()?;
        // optional extra args (title, buttons) — ignore
        while *self.peek() == Tok::Comma {
            self.advance();
            self.parse_expr()?;
        }
        Ok(Stmt::MsgBox { message })
    }

    fn parse_call_stmt(&mut self) -> Result<Stmt, String> {
        self.expect_ident("call")?;
        let name = self.consume_ident()?;
        if *self.peek() == Tok::Dot {
            self.advance();
            let method = self.consume_ident()?;
            if method == "add" || method == "remove" {
                return self
                    .parse_collection_method_stmt(CollectionTarget::Variable(name), &method);
            }
            let args = self.parse_method_call_args()?;
            return Ok(Stmt::ObjectMethodCall {
                target: ObjectTarget::Variable(name),
                method,
                args,
            });
        }
        // Real VBA's `Call` grammar is `Call name [(argumentlist)]` — the
        // parens are optional, required only when passing arguments. Found
        // missing (`Call Foo` with no args was a syntax error, while
        // `Call Foo()` and bare `Foo` both already worked) during 0.7.0
        // release verification; unrelated to that round's own changes —
        // this function hasn't been touched since the 2026-06-21
        // hand-written-parser rewrite.
        let args = if *self.peek() == Tok::LParen {
            self.advance();
            let args = self.parse_arg_list()?;
            self.expect_tok(Tok::RParen)?;
            args
        } else {
            Vec::new()
        };
        Ok(Stmt::CallSub { name, args })
    }

    fn parse_method_call_args(&mut self) -> Result<Vec<Expr>, String> {
        if *self.peek() == Tok::LParen {
            self.advance();
            let args = self.parse_arg_list()?;
            self.expect_tok(Tok::RParen)?;
            return Ok(args);
        }
        if self.is_stmt_end() {
            return Ok(Vec::new());
        }
        let mut args = vec![self.parse_call_arg()?];
        while *self.peek() == Tok::Comma {
            self.advance();
            args.push(self.parse_call_arg()?);
        }
        Ok(args)
    }

    // ── Range family ───────────────────────────────────────────────────────────

    fn parse_range_stmt(&mut self) -> Result<Stmt, String> {
        self.expect_ident("range")?;
        self.expect_tok(Tok::LParen)?;
        let addr = self.consume_range_addr()?;
        self.expect_tok(Tok::RParen)?;
        if *self.peek() == Tok::Eq {
            self.advance();
            let value = self.parse_expr()?;
            return Ok(Stmt::RangeWrite {
                addr,
                is_formula: false,
                value,
            });
        }
        self.expect_tok(Tok::Dot)?;

        let prop = self.consume_ident()?;
        match prop.as_str() {
            "value" | "value2" | "formula" => {
                let is_formula = prop == "formula";
                self.expect_tok(Tok::Eq)?;
                let value = self.parse_expr()?;
                Ok(Stmt::RangeWrite {
                    addr,
                    is_formula,
                    value,
                })
            }
            "copy" => {
                // Optional: Destination:=Range("dst") — a bare `.Copy` (no
                // Destination) only populates the clipboard (Milestone B6b).
                let dst = if self.is_ident("destination") {
                    self.advance();
                    self.expect_tok(Tok::ColonEq)?;
                    self.expect_ident("range")?;
                    self.expect_tok(Tok::LParen)?;
                    let d = self.consume_range_addr()?;
                    self.expect_tok(Tok::RParen)?;
                    Some(d)
                } else {
                    None
                };
                Ok(Stmt::RangeCopy { src: addr, dst })
            }
            "paste" => Ok(Stmt::RangePaste {
                dest_addr: addr,
                transpose: None,
            }),
            "pastespecial" => {
                // Optional kwargs; only Transpose:= is modeled (Milestone
                // B6b) — others (Paste:=, Operation:=, SkipBlanks:=, ...)
                // are evaluated and discarded, same convention as
                // `Stmt::SetAppProp` for unmodeled Application properties.
                let mut transpose = None;
                while *self.peek() != Tok::Newline && *self.peek() != Tok::Eof {
                    if !matches!(self.peek(), Tok::Ident(_)) {
                        self.advance();
                        continue;
                    }
                    let kw_name = self.consume_ident()?;
                    if *self.peek() != Tok::ColonEq {
                        continue;
                    }
                    self.advance(); // :=
                    match kw_name.as_str() {
                        "transpose" => {
                            transpose = Some(self.parse_expr()?);
                        }
                        _ => {
                            self.parse_expr()?;
                        }
                    }
                    if *self.peek() == Tok::Comma {
                        self.advance();
                    }
                }
                Ok(Stmt::RangePaste {
                    dest_addr: addr,
                    transpose,
                })
            }
            "sort" => {
                // Key1:=, Order1:=, Key2:=, ..., Header:=, Orientation:=,
                // MatchCase:= -- evaluated by the VM (`vm/range_sort.rs`).
                let args = self.parse_bare_call_args()?;
                Ok(Stmt::RangeSort { addr, args })
            }
            "autofilter" => {
                let args = self.parse_bare_call_args()?;
                Ok(Stmt::RangeAutoFilter { addr, args })
            }
            "advancedfilter" => {
                let args = self.parse_bare_call_args()?;
                Ok(Stmt::ObjectMethod {
                    object: ObjectExpr::RangeLit(addr),
                    method: prop,
                    args,
                })
            }
            // A bare `Range(addr).Delete`/`.Insert` (no `EntireRow`/`EntireColumn`
            // qualifier) shifts by row -- this VM's pre-existing convention, unchanged.
            "delete" => Ok(Stmt::RangeDelete {
                addr,
                axis: Axis::Row,
            }),
            "insert" => {
                // optional kwargs
                while *self.peek() != Tok::Newline && *self.peek() != Tok::Eof {
                    self.advance();
                }
                Ok(Stmt::RangeInsert {
                    addr,
                    axis: Axis::Row,
                })
            }
            "offset" => {
                self.expect_tok(Tok::LParen)?;
                let row_off = self.parse_expr()?;
                self.expect_tok(Tok::Comma)?;
                let col_off = self.parse_expr()?;
                self.expect_tok(Tok::RParen)?;
                self.expect_tok(Tok::Dot)?;
                self.expect_ident("value")?;
                self.expect_tok(Tok::Eq)?;
                let value = self.parse_expr()?;
                Ok(Stmt::RangeOffsetWrite {
                    addr: addr.to_uppercase(),
                    row_off,
                    col_off,
                    value,
                })
            }
            "entirerow" | "entirecolumn" => {
                // `axis` is which dimension `addr`'s Delete/Insert shifts along -- the
                // whole reason #8 (EntireColumn.Delete deleting the row instead) was a
                // bug: Delete/Insert used to ignore which of the two this was.
                let axis = if prop == "entirecolumn" {
                    Axis::Column
                } else {
                    Axis::Row
                };
                self.expect_tok(Tok::Dot)?;
                let method = self.consume_ident()?;
                match method.as_str() {
                    "delete" => Ok(Stmt::RangeDelete { addr, axis }),
                    "insert" => {
                        // optional kwargs (Shift:=, CopyOrigin:=), same convention as
                        // the bare `Range(addr).Insert` arm above.
                        while *self.peek() != Tok::Newline && *self.peek() != Tok::Eof {
                            self.advance();
                        }
                        Ok(Stmt::RangeInsert { addr, axis })
                    }
                    "clearcontents" | "clear" => Ok(Stmt::RangeClear {
                        addr,
                        contents_only: method == "clearcontents",
                    }),
                    _ => {
                        // Leave the trailing newline for the caller's own
                        // `eat_stmt_end()` (the "range" dispatch arm) — unlike
                        // `skip_to_eol()`, which would consume it too and
                        // cause a spurious "expected newline" error when
                        // this is the last statement before End Sub.
                        self.skip_to_stmt_end();
                        Ok(Stmt::Unsupported {
                            reason: format!("EntireRow/EntireColumn.{} is not implemented", method),
                        })
                    }
                }
            }
            "clearcontents" | "clear" => Ok(Stmt::RangeClear {
                addr,
                contents_only: prop == "clearcontents",
            }),
            "name" => {
                self.expect_tok(Tok::Eq)?;
                let name = self.consume_str()?;
                Ok(Stmt::RangeName { addr, name })
            }
            _ => {
                // range_noop_stmt
                self.skip_to_stmt_end();
                Ok(Stmt::Unsupported {
                    reason: format!("Range property/method '{}' is not implemented", prop),
                })
            }
        }
    }

    fn parse_cell_write_stmt(&mut self) -> Result<Stmt, String> {
        self.expect_ident("cells")?;
        self.expect_tok(Tok::LParen)?;
        let row = self.parse_expr()?;
        self.expect_tok(Tok::Comma)?;
        let col = self.parse_expr()?;
        self.expect_tok(Tok::RParen)?;
        if *self.peek() == Tok::Dot {
            self.advance();
            let property = self.consume_ident()?;
            if !matches!(property.as_str(), "value" | "value2") {
                return Err(format!(
                    "unexpected property after Cells(...): {}",
                    property
                ));
            }
        }
        self.expect_tok(Tok::Eq)?;
        let value = self.parse_expr()?;
        Ok(Stmt::CellWrite { row, col, value })
    }

    /// `Rows(index).Insert`/`.Delete` and `Columns(index).Insert`/`.Delete` -- `index`
    /// is an `Expr` (like `Cells(row, col)`'s row/col, not `Range`'s string-literal-only
    /// addressing), since a real macro commonly loops with a variable row/column number.
    fn parse_rows_cols_stmt(&mut self, kw: &str, axis: Axis) -> Result<Stmt, String> {
        self.expect_ident(kw)?;
        self.parse_rows_cols_rest(kw, axis)
    }

    /// `Rows`/`Columns` statement tail, with the keyword itself already consumed
    /// (shared with the sheet-qualified `Sheets(s).Rows(...)` form).
    fn parse_rows_cols_rest(&mut self, kw: &str, axis: Axis) -> Result<Stmt, String> {
        self.expect_tok(Tok::LParen)?;
        let index = self.parse_expr()?;
        self.expect_tok(Tok::RParen)?;
        self.expect_tok(Tok::Dot)?;
        let mut method = self.consume_ident()?;
        // `Rows(n).EntireRow.Delete` / `Columns(n).EntireColumn.Insert` -- the
        // qualifier names the same lines `Rows`/`Columns` already does, so it's a
        // no-op. (It used to fall through to `Unsupported`, a silent no-op.) The
        // cross-axis form (`Rows(n).EntireColumn`) means *every* column and stays
        // unsupported.
        let same_axis_qualifier = match axis {
            Axis::Row => "entirerow",
            Axis::Column => "entirecolumn",
        };
        if method == same_axis_qualifier && *self.peek() == Tok::Dot {
            self.advance();
            method = self.consume_ident()?;
        }
        match method.as_str() {
            "insert" => {
                // optional kwargs (Shift:=, CopyOrigin:=), same convention as
                // Range(addr).Insert.
                while *self.peek() != Tok::Newline && *self.peek() != Tok::Eof {
                    self.advance();
                }
                Ok(Stmt::RowColInsert { axis, index })
            }
            "delete" => Ok(Stmt::RowColDelete { axis, index }),
            _ => {
                self.skip_to_stmt_end();
                Ok(Stmt::Unsupported {
                    reason: format!("{}({{index}}).{} is not implemented", kw, method),
                })
            }
        }
    }

    fn parse_application_stmt(&mut self) -> Result<Stmt, String> {
        self.expect_ident("application")?;
        self.expect_tok(Tok::Dot)?;
        let prop = self.consume_ident()?;
        match prop.as_str() {
            "worksheetfunction" => self.parse_wsf_call_stmt(None),
            "run" => {
                let args = if *self.peek() == Tok::LParen {
                    self.advance();
                    let args = self.parse_arg_list()?;
                    self.expect_tok(Tok::RParen)?;
                    args
                } else {
                    self.parse_bare_call_args()?
                };
                Ok(Stmt::Assignment {
                    var: "_".into(),
                    value: Expr::FuncCall {
                        name: "__application_run".to_string(),
                        args,
                    },
                })
            }
            // `Application.Calculate` / `.CalculateFull`: recalculate now.
            "calculate" | "calculatefull" | "calculatefullrebuild" => Ok(Stmt::Assignment {
                var: "_".into(),
                value: Expr::FuncCall {
                    name: "__application_calculate".to_string(),
                    args: Vec::new(),
                },
            }),
            // Pausing has no effect without a clock to wait on.
            "wait" => {
                self.skip_to_stmt_end();
                Ok(Stmt::Assignment {
                    var: "_".into(),
                    value: Expr::Integer(0),
                })
            }
            "ontime" => {
                let args = if *self.peek() == Tok::LParen {
                    self.advance();
                    let args = self.parse_arg_list()?;
                    self.expect_tok(Tok::RParen)?;
                    args
                } else {
                    self.parse_bare_call_args()?
                };
                Ok(Stmt::Assignment {
                    var: "_".into(),
                    value: Expr::FuncCall {
                        name: "__application_ontime".to_string(),
                        args,
                    },
                })
            }
            "calculation" => {
                self.expect_tok(Tok::Eq)?;
                let val = self.consume_ident()?;
                let mode = if val.to_ascii_lowercase().contains("automatic") {
                    CalcModeValue::Automatic
                } else {
                    CalcModeValue::Manual
                };
                Ok(Stmt::SetCalcMode(mode))
            }
            other => {
                self.expect_tok(Tok::Eq)?;
                let value = self.parse_expr()?;
                Ok(Stmt::SetAppProp {
                    prop: other.to_string(),
                    value,
                })
            }
        }
    }

    fn parse_wsf_call_stmt(&mut self, _prefix: Option<()>) -> Result<Stmt, String> {
        // consume "worksheetfunction" if still present
        if self.is_ident("worksheetfunction") {
            self.advance();
        }
        self.expect_tok(Tok::Dot)?;
        let name = self.consume_ident()?;
        self.expect_tok(Tok::LParen)?;
        let args = self.parse_arg_list()?;
        self.expect_tok(Tok::RParen)?;
        Ok(Stmt::Assignment {
            var: "_".into(),
            value: Expr::FuncCall {
                name: format!("wsf_{}", name),
                args,
            },
        })
    }

    /// A sheet key inside `Sheets(...)`/`Worksheets(...)`: any expression.
    /// A string is a sheet name; a number is a 1-based index in tab order
    /// (`Vm::resolve_sheet_expr`, which also records `diagnose` evidence for
    /// an out-of-range index).
    ///
    /// Unlike the pre-B6a `.Cells(...)` path, a string name is kept in its
    /// as-written case here (not lowercased at parse time) — resolution
    /// (`Vm::resolve_sheet_expr`) lowercases only when it needs a
    /// `self.sheets` lookup key, so `diagnose`'s evidence can still show
    /// the name the macro actually wrote.
    fn parse_sheet_key(&mut self) -> Result<Expr, String> {
        if let Some(workbook) = self.pending_workbook.take() {
            let sheet = self.parse_sheet_key()?;
            return Ok(Expr::WorkbookQualifiedSheet {
                workbook: Box::new(workbook),
                sheet: Box::new(sheet),
            });
        }
        match self.peek().clone() {
            Tok::RParen => Err("expected a sheet name or index, got RParen".to_string()),
            // A literal (`"Data"`, `2`) or a computed key (`Worksheets(i)`,
            // `Worksheets("Data" & n)`), evaluated at run time; a number is
            // a 1-based tab index.
            _ => self.parse_expr(),
        }
    }

    /// Parses the `.Cells(r,c).Value = ...` / `.Range(addr).Value|Formula =
    /// ...` / `.Delete` suffix shared by `Sheets(...)` and
    /// `Workbooks(...).Worksheets(...)` statement forms.
    fn parse_sheet_property_write(&mut self, sheet: Expr) -> Result<Stmt, String> {
        self.expect_tok(Tok::Dot)?;
        let method = self.consume_ident()?;
        match method.as_str() {
            "delete" => Ok(Stmt::SheetsDelete { sheet }),
            "activate" | "select" => Ok(Stmt::SheetActivate { sheet }),
            "name" | "visible" => {
                self.expect_tok(Tok::Eq)?;
                let value = self.parse_expr()?;
                Ok(Stmt::SheetPropertySet {
                    sheet,
                    property: method,
                    value,
                })
            }
            "cells" => {
                self.expect_tok(Tok::LParen)?;
                let row = self.parse_expr()?;
                self.expect_tok(Tok::Comma)?;
                let col = self.parse_expr()?;
                self.expect_tok(Tok::RParen)?;
                if *self.peek() == Tok::Dot {
                    self.advance();
                    let prop = self.consume_ident()?;
                    if !matches!(prop.as_str(), "value" | "value2") {
                        return Err(format!("unexpected property after Cells(...): {}", prop));
                    }
                }
                self.expect_tok(Tok::Eq)?;
                let value = self.parse_expr()?;
                Ok(Stmt::SheetCellWrite {
                    sheet,
                    row,
                    col,
                    value,
                })
            }
            "range" => {
                self.expect_tok(Tok::LParen)?;
                let addr = self.consume_range_addr()?;
                self.expect_tok(Tok::RParen)?;
                let is_formula = if *self.peek() == Tok::Dot {
                    self.advance();
                    let prop = self.consume_ident()?;
                    match prop.as_str() {
                        "entirerow" => {
                            return self.parse_sheet_range_entire_edit(sheet, addr, Axis::Row);
                        }
                        "entirecolumn" => {
                            return self.parse_sheet_range_entire_edit(sheet, addr, Axis::Column);
                        }
                        "value" | "value2" => false,
                        "formula" => true,
                        other => {
                            return Err(format!("unexpected property after Range(...): {}", other));
                        }
                    }
                } else {
                    false
                };
                self.expect_tok(Tok::Eq)?;
                let value = self.parse_expr()?;
                Ok(Stmt::SheetRangeWrite {
                    sheet,
                    addr,
                    is_formula,
                    value,
                })
            }
            "paste" => {
                // Worksheets(sheet).Paste Destination:=Range(addr) — real
                // VBA's Worksheet.Paste has no Transpose:= parameter
                // (Milestone B6b).
                self.expect_ident("destination")?;
                self.expect_tok(Tok::ColonEq)?;
                self.expect_ident("range")?;
                self.expect_tok(Tok::LParen)?;
                let dest_addr = self.consume_range_addr()?;
                self.expect_tok(Tok::RParen)?;
                Ok(Stmt::SheetRangePaste { sheet, dest_addr })
            }
            "protect" | "unprotect" => {
                // Optional kwargs; only UserInterfaceOnly:= is modeled
                // (Milestone B6c) — others (Password:=, DrawingObjects:=,
                // Contents:=, etc.) are evaluated and discarded, same
                // convention as `Stmt::SetAppProp`/`.PasteSpecial`.
                let mut ui_only = None;
                while *self.peek() != Tok::Newline && *self.peek() != Tok::Eof {
                    if !matches!(self.peek(), Tok::Ident(_)) {
                        self.advance();
                        continue;
                    }
                    let kw_name = self.consume_ident()?;
                    if *self.peek() != Tok::ColonEq {
                        continue;
                    }
                    self.advance(); // :=
                    match kw_name.as_str() {
                        "userinterfaceonly" => {
                            ui_only = Some(self.parse_expr()?);
                        }
                        _ => {
                            self.parse_expr()?;
                        }
                    }
                    if *self.peek() == Tok::Comma {
                        self.advance();
                    }
                }
                Ok(Stmt::SheetProtection {
                    sheet,
                    protect: method == "protect",
                    ui_only,
                })
            }
            "rows" | "columns" => {
                let axis = if method == "rows" {
                    Axis::Row
                } else {
                    Axis::Column
                };
                match self.parse_rows_cols_rest(&method, axis)? {
                    Stmt::RowColDelete { axis, index } => Ok(Stmt::SheetRowColEdit {
                        sheet,
                        axis,
                        index,
                        delete: true,
                    }),
                    Stmt::RowColInsert { axis, index } => Ok(Stmt::SheetRowColEdit {
                        sheet,
                        axis,
                        index,
                        delete: false,
                    }),
                    other => Ok(other),
                }
            }
            _ => {
                self.skip_to_stmt_end();
                Ok(Stmt::Unsupported {
                    reason: format!("Sheets(...).{} is not implemented", method),
                })
            }
        }
    }

    /// `Sheets(s).Range(addr).EntireRow/.EntireColumn.Delete/.Insert` -- the
    /// cursor is just past `EntireRow`/`EntireColumn`. `addr` becomes a
    /// `"first:last"` line spec on `axis`; a non-A1 `addr` (a defined name) is
    /// reported as unsupported rather than guessed at.
    fn parse_sheet_range_entire_edit(
        &mut self,
        sheet: Expr,
        addr: String,
        axis: Axis,
    ) -> Result<Stmt, String> {
        self.expect_tok(Tok::Dot)?;
        let method = self.consume_ident()?;
        let delete = match method.as_str() {
            "delete" => true,
            "insert" => false,
            _ => {
                self.skip_to_stmt_end();
                return Ok(Stmt::Unsupported {
                    reason: format!(
                        "Sheets(...).Range(...).Entire*.{} is not implemented",
                        method
                    ),
                });
            }
        };
        // optional kwargs (Shift:=, CopyOrigin:=)
        while *self.peek() != Tok::Newline && *self.peek() != Tok::Eof {
            self.advance();
        }
        let Some(((r1, c1), (r2, c2))) = crate::types::parse_range_addr(&addr) else {
            return Ok(Stmt::Unsupported {
                reason: if addr.contains(RANGE_ADDR_SLOT) {
                    "Sheets(...).Range(...).Entire* needs a literal A1 address".to_string()
                } else {
                    format!(
                        "Sheets(...).Range(\"{}\").Entire* needs an A1 address",
                        addr
                    )
                },
            });
        };
        let spec = match axis {
            Axis::Row => format!("{}:{}", r1, r2),
            Axis::Column => format!("{}:{}", col_letters(c1), col_letters(c2)),
        };
        Ok(Stmt::SheetRowColEdit {
            sheet,
            axis,
            index: Expr::Str(spec),
            delete,
        })
    }

    fn parse_sheets_stmt(&mut self) -> Result<Stmt, String> {
        // worksheets or sheets
        self.consume_ident()?; // consume "worksheets" or "sheets"
        if *self.peek() == Tok::Dot {
            // sheets.add ...
            self.advance(); // dot
            let method = self.consume_ident()?;
            if method == "add" {
                // `Worksheets.Add`, `Worksheets.Add After:=ws`,
                // `Worksheets.Add(Before:=Worksheets(1)).Name = "X"`.
                let args = if *self.peek() == Tok::LParen {
                    self.advance();
                    let args = self.parse_arg_list()?;
                    self.expect_tok(Tok::RParen)?;
                    args
                } else if *self.peek() == Tok::Dot {
                    Vec::new()
                } else {
                    self.parse_bare_call_args()?
                };
                let object = ObjectExpr::SheetsAdd(args);
                if *self.peek() == Tok::Dot
                    && self.is_ident_at(1, "name")
                    && *self.peek_at(2) == Tok::Eq
                {
                    self.pos += 3;
                    let value = self.parse_expr()?;
                    return Ok(Stmt::ObjectPropertySet {
                        object,
                        property: "name".to_string(),
                        value,
                    });
                }
                return Ok(Stmt::ObjectMethod {
                    object,
                    method: "activate".to_string(),
                    args: Vec::new(),
                });
            }
            // Leave the trailing newline for the caller's own `eat_stmt_end()`
            // (the "worksheets"/"sheets" dispatch arm) — see the identical
            // note on the EntireRow/EntireColumn fallback above.
            self.skip_to_stmt_end();
            return Ok(Stmt::Unsupported {
                reason: format!("Sheets.{} is not implemented", method),
            });
        }
        self.expect_tok(Tok::LParen)?;
        let sheet = self.parse_sheet_key()?;
        self.expect_tok(Tok::RParen)?;
        self.parse_sheet_property_write(sheet)
    }

    /// `Workbooks(workbook).Worksheets(sheet).Cells(...)`/`.Range(...)` —
    /// Milestone B6a. elixcee never has more than one workbook loaded, so
    /// this exists only so a mismatched workbook name/index can be
    /// diagnosed (`ResolutionFailureKind::WorkbookNotFound`), not to model
    /// real multi-workbook switching.
    fn parse_workbook_qualified_stmt(&mut self) -> Result<Stmt, String> {
        self.expect_ident("workbooks")?;
        if *self.peek() == Tok::Dot && self.is_ident_at(1, "open") {
            self.advance();
            self.advance();
            let args = self.parse_method_call_args()?;
            return Ok(Stmt::WorkbookMethod {
                workbook: ObjectExpr::WorkbooksOpen(args),
                method: String::new(),
                args: Vec::new(),
            });
        }
        self.expect_tok(Tok::LParen)?;
        let workbook = self.parse_sheet_key()?;
        self.expect_tok(Tok::RParen)?;
        self.expect_tok(Tok::Dot)?;
        if ["close", "activate", "save", "saveas", "savecopyas"]
            .iter()
            .any(|m| self.is_ident(m))
        {
            let method = self.consume_ident()?;
            let args = self.parse_method_call_args()?;
            return Ok(Stmt::WorkbookMethod {
                workbook: ObjectExpr::WorkbooksItem(Box::new(workbook)),
                method,
                args,
            });
        }
        if !(self.is_ident("worksheets") || self.is_ident("sheets")) {
            self.skip_to_stmt_end();
            return Ok(Stmt::Unsupported {
                reason:
                    "Workbooks(...) is only supported followed by .Worksheets(...)/.Sheets(...)"
                        .to_string(),
            });
        }
        self.advance();
        self.expect_tok(Tok::LParen)?;
        let sheet = self.parse_sheet_key()?;
        self.expect_tok(Tok::RParen)?;
        let qualified = Expr::WorkbookQualifiedSheet {
            workbook: Box::new(workbook),
            sheet: Box::new(sheet),
        };
        self.parse_sheet_property_write(qualified)
    }

    // ident-starting: assignment, array_write, call_stmt (without Call keyword)
    fn parse_ident_stmt(&mut self) -> Result<Stmt, String> {
        let name = self.consume_ident()?;
        // Label: "ErrHandler:". The `:` is deliberately NOT consumed here —
        // `eat_stmt_end` takes it as the statement terminator, which is what
        // makes real VBA's `label1: a = 1` (a label and a statement on one
        // line) parse as two statements rather than a parse error.
        if *self.peek() == Tok::Colon {
            return Ok(Stmt::Label(name));
        }
        if *self.peek() == Tok::LParen {
            self.advance(); // (
            let mut args: Vec<Expr> = vec![];
            if *self.peek() != Tok::RParen {
                args.push(self.parse_expr()?);
                while *self.peek() == Tok::Comma {
                    self.advance();
                    args.push(self.parse_expr()?);
                }
            }
            self.expect_tok(Tok::RParen)?;
            if *self.peek() == Tok::Eq {
                // array write: name(indices...) = value
                self.advance();
                let value = self.parse_expr()?;
                let indices: Vec<Expr> = args;
                Ok(Stmt::ArrayWrite {
                    name,
                    indices,
                    value,
                })
            } else if *self.peek() == Tok::Dot && matches!(self.peek_at(1), Tok::Ident(_)) {
                // arr(i).Field = val
                self.advance(); // consume '.'
                let field = self.consume_ident()?.to_lowercase();
                if *self.peek() == Tok::Eq {
                    self.advance();
                    let value = self.parse_expr()?;
                    Ok(Stmt::ArrayRecordSet {
                        name,
                        indices: args,
                        field,
                        value,
                    })
                } else {
                    // Leave the trailing newline for the caller's own
                    // `eat_stmt_end()` (the ident-statement dispatch fallback) —
                    // see the identical note on the EntireRow fallback above.
                    self.skip_to_stmt_end();
                    Ok(Stmt::Unsupported {
                        reason: format!(
                            "'{}(...).{}' read without assignment has no effect",
                            name, field
                        ),
                    })
                }
            } else {
                Ok(Stmt::CallSub { name, args })
            }
        } else if *self.peek() == Tok::Eq {
            self.advance();
            let value = self.parse_expr()?;
            Ok(Stmt::Assignment { var: name, value })
        } else if *self.peek() == Tok::Dot
            && (self.is_ident_at(1, "add") || self.is_ident_at(1, "remove"))
        {
            self.advance(); // '.'
            let method = self.consume_ident()?;
            self.parse_collection_method_stmt(CollectionTarget::Variable(name), &method)
        } else if *self.peek() == Tok::Dot && self.is_ident_at(1, "copy") {
            // <var>.Copy [Destination:=Range(addr)] — the object-variable
            // sibling of `Range("addr").Copy` (see `parse_range_stmt`'s
            // "copy" arm, same `Destination:=` grammar). Checked ahead of
            // the generic `.field`/`.field = value` branch below so `.Copy`
            // never gets swallowed into a bogus `RecordSet`/`Unsupported`.
            self.advance(); // '.'
            self.advance(); // 'copy'
            // `ws.Copy Before:=Worksheets(1)`: a Worksheet variable.
            if (self.is_ident("before") || self.is_ident("after"))
                && *self.peek_at(1) == Tok::ColonEq
            {
                let args = self.parse_method_call_args()?;
                return Ok(Stmt::ObjectMethodCall {
                    target: ObjectTarget::Variable(name),
                    method: "copy".to_string(),
                    args,
                });
            }
            // `r.Copy Range("D1")`, `r.Copy Destination:=Cells(1, 4)`,
            // `r.Copy ws.Range("A1")`: any other destination is an ordinary
            // argument list, run by the Range object's own `Copy`.
            let literal_destination = self.is_ident("destination")
                && *self.peek_at(1) == Tok::ColonEq
                && self.is_ident_at(2, "range")
                && *self.peek_at(3) == Tok::LParen;
            if !self.is_stmt_end() && !literal_destination {
                let args = self.parse_method_call_args()?;
                return Ok(Stmt::ObjectMethodCall {
                    target: ObjectTarget::Variable(name),
                    method: "copy".to_string(),
                    args,
                });
            }
            let dst = if self.is_ident("destination") {
                self.advance();
                self.expect_tok(Tok::ColonEq)?;
                self.expect_ident("range")?;
                self.expect_tok(Tok::LParen)?;
                let d = self.consume_range_addr()?;
                self.expect_tok(Tok::RParen)?;
                Some(d)
            } else {
                None
            };
            Ok(Stmt::RangeObjectCopy { var: name, dst })
        } else if *self.peek() == Tok::Dot
            && (self.is_ident_at(1, "range") || self.is_ident_at(1, "cells"))
            && *self.peek_at(2) == Tok::LParen
        {
            // <var>.Range(addr).Value/Formula = val / <var>.Cells(r,c).Value
            // = val (Phase 2C item 7) — the object-variable sibling of
            // `Sheets(...).Range(...)`/`.Cells(...)` (see
            // `parse_sheet_property_write`), for a `<var>` a `Set var =
            // ActiveSheet` assigned a Worksheet reference to.
            // `Expr::ObjectVarSheet` resolves against `Vm::object_variables`
            // at *runtime* — the parser can't know `<var>`'s type here, same
            // situation the `.Copy` branch above already accepts. Checked
            // ahead of the generic `.field = value` branch below (guarded
            // on an immediate `(` so a genuine UDT field literally named
            // "range"/"cells" — vanishingly unlikely, but same caution
            // `WithRecord`'s own `s != "range" && s != "cells"` guard
            // takes) still falls through there instead).
            self.parse_sheet_property_write(Expr::ObjectVarSheet(name))
        } else if *self.peek() == Tok::Dot
            && (self.is_ident_at(1, "worksheets") || self.is_ident_at(1, "sheets"))
            && *self.peek_at(2) == Tok::LParen
        {
            // <var>.Worksheets(...)/.Sheets(...) (Phase 2C item 8) — the
            // object-variable sibling of `ThisWorkbook.Worksheets(...)`/
            // `ActiveWorkbook.Worksheets(...)` (see `parse_stmt`'s
            // "thisworkbook"|"activeworkbook" arm), for a `<var>` a `Set
            // var = ThisWorkbook` assigned a Workbook reference to. elixcee
            // only ever has one workbook loaded, so — same as those two
            // keywords — this just skips the qualifier and re-enters the
            // plain `Worksheets(...)/Sheets(...)` grammar; nothing here (or
            // in the VM — see `ObjectRef::Workbook`) checks that `<var>`
            // actually holds a Workbook reference. Guarded on an immediate
            // `(` — same reason as the `.Range(`/`.Cells(` branch above —
            // so a paren-less `wb.Worksheets.Count` (a real, if unmodeled,
            // VBA read) or a UDT field literally named "worksheets"/"sheets"
            // still falls through to the generic path below instead of a
            // hard `expected LParen` error.
            self.advance(); // '.'
            self.pending_workbook = Some(Expr::Var(name));
            let stmt = self.parse_sheets_stmt();
            self.pending_workbook = None;
            stmt
        } else if *self.peek() == Tok::Dot {
            // p.field = val  /  p.a.b = val  /  p.method (noop)
            self.advance(); // consume first '.'
            let field = self.consume_ident()?.to_lowercase();
            if matches!(
                field.as_str(),
                "activate" | "select" | "removeall" | "clear" | "clearcontents"
            ) && self.is_stmt_end()
            {
                return Ok(Stmt::ObjectMethodCall {
                    target: ObjectTarget::Variable(name),
                    method: field,
                    args: Vec::new(),
                });
            }
            if *self.peek() != Tok::Eq && *self.peek() != Tok::Dot && !self.is_stmt_end() {
                let args = self.parse_method_call_args()?;
                if *self.peek() == Tok::Eq {
                    self.advance();
                    let value = self.parse_expr()?;
                    return Ok(Stmt::ObjectPropertyLet {
                        target: ObjectTarget::Variable(name),
                        member: field,
                        args,
                        value,
                    });
                }
                return Ok(Stmt::ObjectMethodCall {
                    target: ObjectTarget::Variable(name),
                    method: field,
                    args,
                });
            }
            let mut fields = vec![field];
            // Collect additional .field segments (nested access)
            while *self.peek() == Tok::Dot && matches!(self.peek_at(1), Tok::Ident(_)) {
                self.advance(); // consume '.'
                fields.push(self.consume_ident()?.to_lowercase());
            }
            if *self.peek() == Tok::Eq {
                self.advance();
                let value = self.parse_expr()?;
                if fields.len() == 1 {
                    Ok(Stmt::RecordSet {
                        var: name,
                        field: fields.remove(0),
                        value,
                    })
                } else {
                    Ok(Stmt::RecordSetNested {
                        var: name,
                        fields,
                        value,
                    })
                }
            } else if fields.len() == 1 && self.is_stmt_end() {
                // `obj.Method` with no arguments and no parentheses: a call,
                // the same as `obj.Method()` (a class Sub runs; built-in
                // objects report an unmodeled method as they do for `()`).
                Ok(Stmt::ObjectMethodCall {
                    target: ObjectTarget::Variable(name),
                    method: fields.remove(0),
                    args: Vec::new(),
                })
            } else {
                // p.a.b / property access without assignment — skip to
                // EOL (noop). Leave the trailing newline for the caller's
                // own `eat_stmt_end()` — see the identical note above.
                self.skip_to_stmt_end();
                Ok(Stmt::Unsupported {
                    reason: format!(
                        "'{}.{}' read without assignment has no effect",
                        name,
                        fields.join(".")
                    ),
                })
            }
        } else {
            // `Name [arg, ...]` — a procedure call without `Call`. Whether
            // `Name` is a user procedure is only known once every module is
            // loaded, so the VM and `check` decide; an unknown name keeps
            // the old skip-and-report behavior (`bare_statement_reason`).
            let start = self.pos;
            if let Ok(args) = self.parse_bare_call_args()
                && self.is_stmt_end()
            {
                return Ok(Stmt::BareCall { name, args });
            }
            self.pos = start;
            self.skip_to_stmt_end();
            Ok(Stmt::Unsupported {
                reason: bare_statement_reason(&name),
            })
        }
    }

    /// Parse the data-only subset of VBA's built-in Collection methods.
    /// Both the idiomatic statement form (`c.Add value, key`) and a
    /// parenthesized form are accepted. `Add` keeps all four VBA argument
    /// slots so keyed insertion and Before/After positioning do not need a
    /// later AST break.
    fn parse_collection_method_stmt(
        &mut self,
        target: CollectionTarget,
        method: &str,
    ) -> Result<Stmt, String> {
        let parenthesized = if *self.peek() == Tok::LParen {
            self.advance();
            true
        } else {
            false
        };

        if method == "remove" {
            if self.is_ident("index") && *self.peek_at(1) == Tok::ColonEq {
                self.advance();
                self.advance();
            }
            let index = self.parse_expr()?;
            if parenthesized {
                self.expect_tok(Tok::RParen)?;
            }
            return Ok(Stmt::CollectionRemove { target, index });
        }

        let mut slots: [Option<Expr>; 4] = [None, None, None, None];
        let mut positional = 0usize;
        while !(parenthesized && *self.peek() == Tok::RParen) && !self.is_stmt_end() {
            if *self.peek() == Tok::Comma {
                positional = positional.saturating_add(1);
                self.advance();
                continue;
            }

            let named_slot =
                if matches!(self.peek(), Tok::Ident(_)) && *self.peek_at(1) == Tok::ColonEq {
                    let name = self.consume_ident()?;
                    self.advance(); // ':='
                    Some(match name.as_str() {
                        "item" => 0,
                        "key" => 1,
                        "before" => 2,
                        "after" => 3,
                        _ => return Err(format!("Collection.Add: unknown argument '{name}'")),
                    })
                } else {
                    None
                };
            let slot = named_slot.unwrap_or(positional);
            if slot >= slots.len() {
                return Err("Collection.Add: too many arguments".to_string());
            }
            if slots[slot].is_some() {
                return Err("Collection.Add: duplicate argument".to_string());
            }
            slots[slot] = Some(self.parse_expr()?);

            if *self.peek() == Tok::Comma {
                self.advance();
                positional = positional.saturating_add(1);
            } else {
                break;
            }
        }
        if parenthesized {
            self.expect_tok(Tok::RParen)?;
        }
        let [item, key, before, after] = slots;
        let item = item.ok_or_else(|| "Collection.Add requires an item".to_string())?;
        Ok(Stmt::CollectionAdd {
            target,
            item,
            key,
            before,
            after,
        })
    }

    // ── Expression parser ──────────────────────────────────────────────────────

    fn parse_arg_list(&mut self) -> Result<Vec<Expr>, String> {
        let mut args = vec![];
        if *self.peek() == Tok::RParen {
            return Ok(args);
        }
        args.push(self.parse_call_arg_or_omitted(|tok| *tok == Tok::RParen)?);
        while *self.peek() == Tok::Comma {
            self.advance();
            args.push(self.parse_call_arg_or_omitted(|tok| *tok == Tok::RParen)?);
        }
        Ok(args)
    }

    /// One argument slot of a call. An empty slot between commas (`F(1, ,
    /// 3)`) or before the closing token (`F(1, )`) is an omitted Optional
    /// argument, bound by the callee exactly like a named-call omission.
    fn parse_call_arg_or_omitted(&mut self, closes: impl Fn(&Tok) -> bool) -> Result<Expr, String> {
        if *self.peek() == Tok::Comma || closes(self.peek()) {
            return Ok(Expr::OmittedArg);
        }
        self.parse_call_arg()
    }

    /// Arguments of a procedure call written without `Call` or parentheses
    /// (`Fill 5, , "x"`), up to the end of the statement.
    fn parse_bare_call_args(&mut self) -> Result<Vec<Expr>, String> {
        let mut args = Vec::new();
        if self.is_stmt_end() {
            return Ok(args);
        }
        let ends = |tok: &Tok| matches!(tok, Tok::Newline | Tok::Eof | Tok::Colon);
        args.push(self.parse_call_arg_or_omitted(ends)?);
        while *self.peek() == Tok::Comma {
            self.advance();
            args.push(self.parse_call_arg_or_omitted(ends)?);
        }
        Ok(args)
    }

    fn parse_call_arg(&mut self) -> Result<Expr, String> {
        if matches!(self.peek(), Tok::Ident(_)) && *self.peek_at(1) == Tok::ColonEq {
            let name = self.consume_ident()?;
            self.advance();
            return Ok(Expr::NamedArg {
                name,
                value: Box::new(self.parse_expr()?),
            });
        }
        self.parse_expr()
    }

    fn parse_debug_print(&mut self) -> Result<Stmt, String> {
        let mut values = Vec::new();
        while !self.is_stmt_end() {
            values.push(self.parse_expr()?);
            if *self.peek() == Tok::Comma {
                self.advance();
                continue;
            }
            break;
        }
        Ok(Stmt::DebugPrint { values })
    }

    // Precedence climbing, lowest (outermost/loosest-binding) to highest
    // (innermost/tightest-binding), matching real VBA's documented operator
    // precedence exactly:
    //   Xor < Or < And < Not < comparison < & < (+ -) < Mod < \ < (* /)
    //   < unary - < ^
    // Every tier below is a thin left-associative "climb one level, loop on
    // same-tier operators" wrapper, same shape as the pre-existing
    // parse_comparison/parse_additive/parse_term this replaces — Xor/Or/And
    // are just three more copies of that shape at looser precedence, and
    // Mod/\ two more copies slotted between (+ -) and (* /).
    fn parse_expr(&mut self) -> Result<Expr, String> {
        self.parse_xor()
    }

    fn parse_xor(&mut self) -> Result<Expr, String> {
        let mut lhs = self.parse_or()?;
        while self.is_ident("xor") {
            self.advance();
            let rhs = self.parse_or()?;
            lhs = Expr::BinOp {
                op: VbaBinOp::Xor,
                lhs: Box::new(lhs),
                rhs: Box::new(rhs),
            };
        }
        Ok(lhs)
    }

    fn parse_or(&mut self) -> Result<Expr, String> {
        let mut lhs = self.parse_and()?;
        while self.is_ident("or") {
            self.advance();
            let rhs = self.parse_and()?;
            lhs = Expr::BinOp {
                op: VbaBinOp::Or,
                lhs: Box::new(lhs),
                rhs: Box::new(rhs),
            };
        }
        Ok(lhs)
    }

    fn parse_and(&mut self) -> Result<Expr, String> {
        let mut lhs = self.parse_not_level()?;
        while self.is_ident("and") {
            self.advance();
            let rhs = self.parse_not_level()?;
            lhs = Expr::BinOp {
                op: VbaBinOp::And,
                lhs: Box::new(lhs),
                rhs: Box::new(rhs),
            };
        }
        Ok(lhs)
    }

    // `Not` is a prefix operator, not an infix one — real VBA has no `a Not
    // b` form — but it sits in the middle of the precedence table (looser
    // than comparison, tighter than And/Or/Xor), so `Not a And b` must parse
    // as `(Not a) And b`, and `Not a = b` as `Not (a = b)`. Recurses into
    // itself (not straight to parse_comparison) so a stacked `Not Not x`
    // still parses, same allowance the pre-existing unary-minus chain makes
    // for `- -x`.
    fn parse_not_level(&mut self) -> Result<Expr, String> {
        if self.is_ident("not") {
            self.advance();
            Ok(Expr::UnaryNot(Box::new(self.parse_not_level()?)))
        } else {
            self.parse_comparison()
        }
    }

    fn parse_comparison(&mut self) -> Result<Expr, String> {
        let mut lhs = self.parse_concat()?;
        // `<var> Is Nothing` — an object-identity comparison, at the same
        // precedence tier as the value comparisons below (Microsoft's own
        // comparison-operators reference lists `result = object1 Is object2`
        // alongside them). A general `a Is b` is handled below; `Case Is > 5` never reaches here (parse_case_match consumes its own
        // `Is` before ever calling parse_expr).
        if self.is_ident("is")
            && self.is_ident_at(1, "nothing")
            && let Expr::Var(name) = &lhs
        {
            let name = name.clone();
            self.advance(); // 'is'
            self.advance(); // 'nothing'
            lhs = Expr::IsNothing(name);
        }
        // `Intersect(a, b) Is Nothing`, `r.Find("x") Is Nothing`: any object
        // expression.
        if self.is_ident("is")
            && self.is_ident_at(1, "nothing")
            && matches!(
                &lhs,
                Expr::ObjectRead { member, .. } if member.is_empty()
            )
            || matches!(&lhs, Expr::WithRangeAddrs { expr, .. }
                if matches!(expr.as_ref(), Expr::ObjectRead { member, .. } if member.is_empty()))
        {
            self.advance(); // 'is'
            self.advance(); // 'nothing'
            lhs = Expr::FuncCall {
                name: "__is_nothing".to_string(),
                args: vec![lhs],
            };
        }
        // `a Is b`: object identity between two object expressions
        if self.is_ident("is") && !self.is_ident_at(1, "nothing") {
            self.advance(); // 'is'
            let rhs = self.parse_concat()?;
            lhs = Expr::FuncCall {
                name: "__is_same".to_string(),
                args: vec![lhs, rhs],
            };
        }
        loop {
            let op = match self.peek() {
                Tok::Eq => VbaBinOp::Eq,
                Tok::Ne => VbaBinOp::Ne,
                Tok::Lt => VbaBinOp::Lt,
                Tok::Le => VbaBinOp::Le,
                Tok::Gt => VbaBinOp::Gt,
                Tok::Ge => VbaBinOp::Ge,
                Tok::Ident(name) if name == "like" => VbaBinOp::Like,
                _ => break,
            };
            self.advance();
            let rhs = self.parse_concat()?;
            lhs = Expr::BinOp {
                op,
                lhs: Box::new(lhs),
                rhs: Box::new(rhs),
            };
        }
        Ok(lhs)
    }

    // `&` (string concat) binds tighter than comparison but looser than
    // `+`/`-` — e.g. `"x" & 1 + 2` is `"x" & (1 + 2)` = "x3", not `("x" & 1)
    // + 2`. Previously folded into the same tier as `+`/`-` (equal
    // precedence, left-to-right); split out here to match real VBA.
    fn parse_concat(&mut self) -> Result<Expr, String> {
        let mut lhs = self.parse_additive()?;
        while *self.peek() == Tok::Amp {
            self.advance();
            let rhs = self.parse_additive()?;
            lhs = Expr::BinOp {
                op: VbaBinOp::Concat,
                lhs: Box::new(lhs),
                rhs: Box::new(rhs),
            };
        }
        Ok(lhs)
    }

    fn parse_additive(&mut self) -> Result<Expr, String> {
        let mut lhs = self.parse_modop()?;
        loop {
            let op = match self.peek() {
                Tok::Plus => VbaBinOp::Add,
                Tok::Minus => VbaBinOp::Sub,
                _ => break,
            };
            self.advance();
            let rhs = self.parse_modop()?;
            lhs = Expr::BinOp {
                op,
                lhs: Box::new(lhs),
                rhs: Box::new(rhs),
            };
        }
        Ok(lhs)
    }

    fn parse_modop(&mut self) -> Result<Expr, String> {
        let mut lhs = self.parse_intdiv()?;
        while self.is_ident("mod") {
            self.advance();
            let rhs = self.parse_intdiv()?;
            lhs = Expr::BinOp {
                op: VbaBinOp::Mod,
                lhs: Box::new(lhs),
                rhs: Box::new(rhs),
            };
        }
        Ok(lhs)
    }

    fn parse_intdiv(&mut self) -> Result<Expr, String> {
        let mut lhs = self.parse_term()?;
        while *self.peek() == Tok::Backslash {
            self.advance();
            let rhs = self.parse_term()?;
            lhs = Expr::BinOp {
                op: VbaBinOp::IntDiv,
                lhs: Box::new(lhs),
                rhs: Box::new(rhs),
            };
        }
        Ok(lhs)
    }

    fn parse_term(&mut self) -> Result<Expr, String> {
        let mut lhs = self.parse_unary()?;
        loop {
            let op = match self.peek() {
                Tok::Star => VbaBinOp::Mul,
                Tok::Slash => VbaBinOp::Div,
                _ => break,
            };
            self.advance();
            let rhs = self.parse_unary()?;
            lhs = Expr::BinOp {
                op,
                lhs: Box::new(lhs),
                rhs: Box::new(rhs),
            };
        }
        Ok(lhs)
    }

    // Unary minus binds looser than `^` overall (`-2 ^ 2` is `-(2 ^ 2)` =
    // -4) but a `^`'s immediate right-hand operand may still start with its
    // own unary minus (`2 ^ -2` is 2 ^ (-2)) — see `parse_pow_operand`.
    // Recurses into itself so a stacked `- -x` still parses, matching the
    // pre-existing single-level behavior's intent but now allowing repeats.
    fn parse_unary(&mut self) -> Result<Expr, String> {
        if *self.peek() == Tok::Minus {
            self.advance();
            Ok(Expr::UnaryMinus(Box::new(self.parse_unary()?)))
        } else {
            self.parse_pow()
        }
    }

    // Exponentiation — highest precedence. Left-associative (`2 ^ 3 ^ 2` is
    // `(2 ^ 3) ^ 2` = 64), matching real VBA's documented left-to-right
    // evaluation rather than the right-associative convention some other
    // languages use for `^`/`**`.
    fn parse_pow(&mut self) -> Result<Expr, String> {
        let mut lhs = self.parse_pow_operand()?;
        while *self.peek() == Tok::Caret {
            self.advance();
            let rhs = self.parse_pow_operand()?;
            lhs = Expr::BinOp {
                op: VbaBinOp::Pow,
                lhs: Box::new(lhs),
                rhs: Box::new(rhs),
            };
        }
        Ok(lhs)
    }

    // A `^` operand, allowing one tightly-bound leading unary minus so `2 ^
    // -2` parses as `2 ^ (-2)` — without this, `-2` on the right of `^`
    // would have nowhere to bind, since plain unary minus sits at a looser
    // tier than `^` (see `parse_unary`).
    fn parse_pow_operand(&mut self) -> Result<Expr, String> {
        if *self.peek() == Tok::Minus {
            self.advance();
            Ok(Expr::UnaryMinus(Box::new(self.parse_pow_operand()?)))
        } else {
            self.parse_primary()
        }
    }

    /// `<object expression>[.<property>[(args)]]` as a read, or `None`
    /// when the tokens don't start an object expression.
    fn parse_object_chain_expr(&mut self) -> Result<Option<Expr>, String> {
        // Only one workbook is ever loaded.
        if self.is_ident("workbooks")
            && *self.peek_at(1) == Tok::Dot
            && self.is_ident_at(2, "count")
        {
            self.pos += 3;
            return Ok(Some(Expr::FuncCall {
                name: "__workbooks_count".to_string(),
                args: Vec::new(),
            }));
        }
        let Some(object) = self.parse_object_expr()? else {
            return Ok(None);
        };
        if *self.peek() != Tok::Dot {
            return Ok(match object {
                ObjectExpr::Nav { .. }
                | ObjectExpr::Intersect(_)
                | ObjectExpr::MethodCall { .. } => Some(Expr::ObjectRead {
                    object: Box::new(object),
                    member: String::new(),
                    args: Vec::new(),
                }),
                _ => None,
            });
        }
        self.advance();
        let mut member = self.consume_ident()?;
        let args = if *self.peek() == Tok::LParen {
            self.advance();
            let args = self.parse_arg_list()?;
            self.expect_tok(Tok::RParen)?;
            args
        } else {
            Vec::new()
        };
        // `.Font.Bold`, `.Interior.Color`
        if matches!(member.as_str(), "font" | "interior")
            && args.is_empty()
            && *self.peek() == Tok::Dot
            && matches!(self.peek_at(1), Tok::Ident(_))
        {
            self.advance();
            member = format!("{}.{}", member, self.consume_ident()?);
        }
        // `.Areas.Count`
        if member == "areas"
            && args.is_empty()
            && *self.peek() == Tok::Dot
            && self.is_ident_at(1, "count")
        {
            self.pos += 2;
            member = "areas.count".to_string();
        }
        Ok(Some(Expr::ObjectRead {
            object: Box::new(object),
            member,
            args,
        }))
    }

    /// `<object expression>.<path> = value` or `<object expression>.<path>
    /// args`, or `None` when the tokens don't start an object expression.
    fn parse_object_chain_stmt(&mut self) -> Result<Option<Stmt>, String> {
        // `ActiveWindow.SelectedSheets.PrintOut`: no window object here.
        if self.is_ident("activewindow") {
            return Ok(None);
        }
        let Some(object) = self.parse_object_expr()? else {
            return Ok(None);
        };
        if *self.peek() != Tok::Dot {
            // `ws.Range("A1:C9").AutoFilter Field:=1, ...`: `AutoFilter` is a
            // navigation member only when something follows it.
            if let ObjectExpr::Nav { base, member, args } = &object
                && member == "autofilter"
                && args.is_empty()
            {
                let base = (**base).clone();
                let args = self.parse_bare_call_args()?;
                return Ok(Some(Stmt::ObjectMethod {
                    object: base,
                    method: "autofilter".to_string(),
                    args,
                }));
            }
            // `lo.ListRows.Add` / `ws.ListObjects.Add(...)` as a statement.
            if let ObjectExpr::Nav { base, member, args } = &object
                && member.starts_with("add")
                && self.is_stmt_end()
            {
                return Ok(Some(Stmt::ObjectMethod {
                    object: (**base).clone(),
                    method: member.clone(),
                    args: args.clone(),
                }));
            }
            return Ok(None);
        }
        let mut path = Vec::new();
        while *self.peek() == Tok::Dot {
            self.advance();
            path.push(self.consume_ident()?);
        }
        let path = canonical_member_path(&path.join("."));
        if *self.peek() == Tok::Eq {
            self.advance();
            let value = self.parse_expr()?;
            if !CHAIN_PROPERTIES.contains(&path.as_str())
                && !crate::vm::FORMAT_PROPERTIES.contains(&path.as_str())
                && !crate::vm::page_setup::PAGE_SETUP_PROPERTIES.contains(&path.as_str())
            {
                return Ok(Some(Stmt::Unsupported {
                    reason: format!("Range property/method '{}' is not implemented", path),
                }));
            }
            return Ok(Some(Stmt::ObjectPropertySet {
                object,
                property: path,
                value,
            }));
        }
        let args = self.parse_bare_call_args()?;
        if !CHAIN_METHODS.contains(&path.as_str()) {
            return Ok(Some(Stmt::Unsupported {
                reason: format!("Range property/method '{}' is not implemented", path),
            }));
        }
        Ok(Some(Stmt::ObjectMethod {
            object,
            method: path,
            args,
        }))
    }

    /// `parse_simple_stmt_no_eol`, retried as an object-chain statement
    /// when the dedicated grammar fails or stops before the statement ends.
    fn parse_simple_stmt_or_chain(&mut self) -> Result<Stmt, String> {
        let start = self.pos;
        let slots = self.range_addr_slots.len();
        let first = self.parse_simple_stmt_no_eol();
        let retry = match &first {
            Err(_) | Ok(Stmt::Unsupported { .. }) => true,
            Ok(_) => !self.is_stmt_end() && !self.is_ident("else"),
        };
        if retry && matches!(self.tokens.get(start), Some(Tok::Ident(_))) {
            let after = self.pos;
            let first_slots = self.range_addr_slots.split_off(slots);
            self.pos = start;
            if let Ok(Some(stmt)) = self.parse_object_chain_stmt()
                && (self.is_stmt_end() || self.is_ident("else"))
                // An unsupported chain is no better than the first parse.
                && !(matches!(stmt, Stmt::Unsupported { .. }) && first.is_ok())
            {
                return Ok(stmt);
            }
            self.range_addr_slots.truncate(slots);
            self.range_addr_slots.extend(first_slots);
            self.pos = after;
        }
        first
    }

    fn parse_primary(&mut self) -> Result<Expr, String> {
        let start = self.pos;
        if (self.is_ident("intersect") || self.is_ident("union")) && *self.peek_at(1) == Tok::LParen
        {
            let (expr, addrs) = self.with_addr_slots(Self::parse_object_chain_expr)?;
            let expr = expr.ok_or_else(|| "expected Range arguments".to_string())?;
            return Ok(if addrs.is_empty() {
                expr
            } else {
                Expr::WithRangeAddrs {
                    addrs,
                    expr: Box::new(expr),
                }
            });
        }
        // `lo.ListRows.Count`, `lo.DataBodyRange.Address`: a table chain is
        // always an object expression.
        if matches!(self.peek(), Tok::Ident(_))
            && *self.peek_at(1) == Tok::Dot
            && (TABLE_NAV_MEMBERS
                .iter()
                .any(|member| self.is_ident_at(2, member))
                // `lo.Range.Address`, `lr.Range.Value`
                || (self.is_ident_at(2, "range") && *self.peek_at(3) == Tok::Dot))
        {
            if let Ok((Some(expr), addrs)) = self.with_addr_slots(Self::parse_object_chain_expr)
                && *self.peek() != Tok::Dot
            {
                return Ok(if addrs.is_empty() {
                    expr
                } else {
                    Expr::WithRangeAddrs {
                        addrs,
                        expr: Box::new(expr),
                    }
                });
            }
            self.pos = start;
        }
        let first = self.with_addr_slots(Self::parse_primary_unwrapped);
        // A chain the dedicated grammar doesn't cover (`Range("A1").Offset(1,
        // 0).Address`, `ws.Cells(r, 1).End(xlUp).Row`): parse it again as an
        // object expression followed by one property.
        let retry = match &first {
            Err(_) => true,
            Ok(_) => *self.peek() == Tok::Dot,
        };
        if retry && matches!(self.tokens.get(start), Some(Tok::Ident(_) | Tok::Dot)) {
            let after = self.pos;
            self.pos = start;
            if let Ok((Some(expr), addrs)) = self.with_addr_slots(Self::parse_object_chain_expr)
                && *self.peek() != Tok::Dot
            {
                return Ok(if addrs.is_empty() {
                    expr
                } else {
                    Expr::WithRangeAddrs {
                        addrs,
                        expr: Box::new(expr),
                    }
                });
            }
            self.pos = after;
        }
        let (expr, addrs) = first?;
        Ok(if addrs.is_empty() {
            expr
        } else {
            Expr::WithRangeAddrs {
                addrs,
                expr: Box::new(expr),
            }
        })
    }

    fn parse_primary_unwrapped(&mut self) -> Result<Expr, String> {
        match self.peek().clone() {
            Tok::LParen => {
                self.advance();
                // Full expression grammar, not just parse_comparison — a
                // parenthesized sub-expression can contain And/Or/Xor/Not
                // too (e.g. `(a And b) Or c`).
                let e = self.parse_expr()?;
                self.expect_tok(Tok::RParen)?;
                Ok(e)
            }
            Tok::Int(n) => {
                self.advance();
                Ok(Expr::Integer(n))
            }
            Tok::Float(f) => {
                self.advance();
                Ok(Expr::Float(f))
            }
            Tok::Str(s) => {
                self.advance();
                Ok(Expr::Str(s))
            }
            Tok::DateLit(s) => {
                self.advance();
                Ok(Expr::FuncCall {
                    name: "cdate".to_string(),
                    args: vec![Expr::Str(s)],
                })
            }
            Tok::Ident(ref s) => {
                let s = s.clone();
                match s.as_str() {
                    "true" => {
                        self.advance();
                        Ok(Expr::Bool(true))
                    }
                    "false" => {
                        self.advance();
                        Ok(Expr::Bool(false))
                    }
                    "rows" => self.parse_rows_cols_count("rows", Expr::RowsCount),
                    "columns" => self.parse_rows_cols_count("columns", Expr::ColsCount),
                    "cells" => self.parse_cells_expr(),
                    "range" => self.parse_range_expr(),
                    "worksheets" | "sheets"
                        if *self.peek_at(1) == Tok::Dot && self.is_ident_at(2, "count") =>
                    {
                        self.advance();
                        self.advance();
                        self.advance();
                        Ok(Expr::FuncCall {
                            name: "__worksheets_count".to_string(),
                            args: Vec::new(),
                        })
                    }
                    "worksheets" | "sheets" => self.parse_sheet_cell_read(),
                    "workbooks" => self.parse_workbook_qualified_read(),
                    "application" => self.parse_application_wsf_expr(),
                    "worksheetfunction" => self.parse_wsf_expr(),
                    // `ActiveSheet.Range(...)`/`.Cells(...)` (Milestone B7c
                    // item 6). Only when followed by `.` — a bare
                    // `ActiveSheet` (e.g. an unmodeled `Set ws =
                    // ActiveSheet`) falls through to `parse_ident_expr`
                    // like any other unrecognized bare identifier.
                    "activesheet"
                        if *self.peek_at(1) == Tok::Dot
                            && (self.is_ident_at(2, "name")
                                || self.is_ident_at(2, "index")
                                || self.is_ident_at(2, "visible")) =>
                    {
                        self.advance();
                        self.advance();
                        let property = self.consume_ident()?;
                        Ok(Expr::FuncCall {
                            name: format!("__worksheet_{}", property),
                            args: vec![Expr::ActiveSheetRef],
                        })
                    }
                    "activesheet" if *self.peek_at(1) == Tok::Dot => {
                        self.advance();
                        self.parse_sheet_property_read(Expr::ActiveSheetRef)
                    }
                    "thisworkbook" | "activeworkbook"
                        if *self.peek_at(1) == Tok::Dot && self.is_ident_at(2, "name") =>
                    {
                        let active = self.is_ident("activeworkbook");
                        self.advance();
                        self.advance();
                        self.advance();
                        Ok(Expr::FuncCall {
                            name: if active {
                                "__active_workbook_name"
                            } else {
                                "__workbook_name"
                            }
                            .to_string(),
                            args: Vec::new(),
                        })
                    }
                    "thisworkbook" | "activeworkbook"
                        if *self.peek_at(1) == Tok::Dot
                            && (self.is_ident_at(2, "worksheets")
                                || self.is_ident_at(2, "sheets"))
                            && *self.peek_at(3) == Tok::Dot
                            && self.is_ident_at(4, "count") =>
                    {
                        for _ in 0..5 {
                            self.advance();
                        }
                        Ok(Expr::FuncCall {
                            name: "__worksheets_count".to_string(),
                            args: Vec::new(),
                        })
                    }
                    // `ThisWorkbook.Worksheets(...)` / `ActiveWorkbook.
                    // Worksheets(...)` (Milestone B7c item 6) — see the
                    // matching statement-dispatch arm in `parse_stmt`.
                    "thisworkbook" | "activeworkbook"
                        if self.is_ident_at(2, "worksheets") || self.is_ident_at(2, "sheets") =>
                    {
                        let qualifier = self.consume_ident()?;
                        self.expect_tok(Tok::Dot)?;
                        self.pending_workbook = Some(Expr::Var(qualifier));
                        let read = self.parse_sheet_cell_read();
                        self.pending_workbook = None;
                        read
                    }
                    // `Err.Number` / `Err.Description` / `Err.Source` /
                    // `Err.HelpFile` / `Err.HelpContext` — guarded on the
                    // exact member name, same precedent as the
                    // `thisworkbook`/`activeworkbook` arm above, so a
                    // genuine user variable named `err` with an unrelated
                    // UDT field (`x = err.code`) still parses as ordinary
                    // field access.
                    "err"
                        if self.is_ident_at(2, "number")
                            || self.is_ident_at(2, "description")
                            || self.is_ident_at(2, "source")
                            || self.is_ident_at(2, "helpfile")
                            || self.is_ident_at(2, "helpcontext") =>
                    {
                        self.advance();
                        self.expect_tok(Tok::Dot)?;
                        if self.is_ident("number") {
                            self.advance();
                            Ok(Expr::ErrNumber)
                        } else if self.is_ident("description") {
                            self.advance();
                            Ok(Expr::ErrDescription)
                        } else if self.is_ident("source") {
                            self.advance();
                            Ok(Expr::ErrSource)
                        } else if self.is_ident("helpfile") {
                            self.advance();
                            Ok(Expr::ErrHelpFile)
                        } else {
                            self.expect_ident("helpcontext")?;
                            Ok(Expr::ErrHelpContext)
                        }
                    }
                    _ => self.parse_ident_expr(),
                }
            }
            // ── A bare `.member` read inside a With body ──────────────────────
            // e.g. the right-hand side of `.Value = .Value + 1`. Resolved
            // against the innermost active With target at runtime, so this
            // needs no parser state and works at any nesting depth.
            Tok::Dot => {
                self.advance(); // consume '.'
                if self.is_ident("item") && *self.peek_at(1) == Tok::LParen {
                    self.advance(); // 'item'
                    self.advance(); // '('
                    let index = self.parse_expr()?;
                    self.expect_tok(Tok::RParen)?;
                    return Ok(Expr::CollectionItem {
                        target: CollectionTarget::CurrentWith,
                        index: Box::new(index),
                    });
                }
                if matches!(self.peek(), Tok::Ident(_)) && *self.peek_at(1) == Tok::LParen {
                    let method = self.consume_ident()?;
                    self.advance(); // '('
                    let args = self.parse_arg_list()?;
                    self.expect_tok(Tok::RParen)?;
                    return Ok(Expr::ObjectMethodCall {
                        target: ObjectTarget::CurrentWith,
                        method,
                        args,
                    });
                }
                let mut fields = vec![self.consume_ident()?.to_lowercase()];
                while *self.peek() == Tok::Dot && matches!(self.peek_at(1), Tok::Ident(_)) {
                    self.advance(); // consume '.'
                    fields.push(self.consume_ident()?.to_lowercase());
                }
                Ok(Expr::WithDot(fields))
            }
            t => Err(format!("unexpected token in expression: {:?}", t)),
        }
    }

    fn parse_rows_cols_count(&mut self, kw: &str, expr: Expr) -> Result<Expr, String> {
        self.expect_ident(kw)?;
        self.expect_tok(Tok::Dot)?;
        self.expect_ident("count")?;
        Ok(expr)
    }

    fn parse_cells_expr(&mut self) -> Result<Expr, String> {
        self.expect_ident("cells")?;
        if *self.peek() == Tok::Dot {
            // cells.Find(...)
            self.advance();
            self.expect_ident("find")?;
            self.expect_tok(Tok::LParen)?;
            let mut what_expr = Expr::Str(String::new());
            let mut match_case = None;
            // parse kwargs: What:=expr, ...
            while *self.peek() != Tok::RParen && *self.peek() != Tok::Eof {
                let kw_name = self.consume_ident()?;
                self.expect_tok(Tok::ColonEq)?;
                let val = self.parse_expr()?;
                if kw_name == "what" {
                    what_expr = val;
                } else if kw_name == "matchcase" {
                    match_case = Some(Box::new(val));
                }
                if *self.peek() == Tok::Comma {
                    self.advance();
                }
            }
            self.expect_tok(Tok::RParen)?;
            self.expect_tok(Tok::Dot)?;
            let prop_kw = self.consume_ident()?;
            let find_row = prop_kw == "row";
            return Ok(Expr::CellsFind {
                what: Box::new(what_expr),
                find_row,
                match_case,
            });
        }
        self.expect_tok(Tok::LParen)?;
        let row = self.parse_expr()?;
        self.expect_tok(Tok::Comma)?;
        let col = self.parse_expr()?;
        self.expect_tok(Tok::RParen)?;
        // A bare `Cells(r, c)` reads its default `.Value` (and inside
        // `Range(Cells(...), Cells(...))` names that cell's address).
        if *self.peek() != Tok::Dot {
            return Ok(Expr::CellRead {
                row: Box::new(row),
                col: Box::new(col),
            });
        }
        self.expect_tok(Tok::Dot)?;
        let prop = self.consume_ident()?;
        match prop.as_str() {
            "value" | "value2" => Ok(Expr::CellRead {
                row: Box::new(row),
                col: Box::new(col),
            }),
            "end" => {
                self.expect_tok(Tok::LParen)?;
                let dir_str = self.consume_ident()?;
                let dir = match dir_str.as_str() {
                    "xlup" => XlDir::Up,
                    "xldown" => XlDir::Down,
                    "xltoleft" => XlDir::Left,
                    "xltoright" => XlDir::Right,
                    other => return Err(format!("unknown xl_dir: {}", other)),
                };
                self.expect_tok(Tok::RParen)?;
                self.expect_tok(Tok::Dot)?;
                let end_prop = self.consume_ident()?;
                let prop = if end_prop == "row" {
                    XlEndProp::Row
                } else {
                    XlEndProp::Column
                };
                Ok(Expr::CellsEndProp {
                    row: Box::new(row),
                    col: Box::new(col),
                    dir,
                    prop,
                })
            }
            other => Err(format!("unexpected property after Cells(...): {}", other)),
        }
    }

    fn parse_range_expr(&mut self) -> Result<Expr, String> {
        self.expect_ident("range")?;
        self.expect_tok(Tok::LParen)?;
        let addr = self.consume_range_addr()?.to_uppercase();
        self.expect_tok(Tok::RParen)?;
        // Without '.value': used as a Range object arg to WSF (e.g. WorksheetFunction.Sum(Range("A1:A3")))
        if *self.peek() != Tok::Dot {
            return Ok(Expr::FuncCall {
                name: "range".into(),
                args: vec![Expr::Str(addr)],
            });
        }
        self.advance(); // consume '.'
        let prop = self.consume_ident()?;
        match prop.as_str() {
            "value" | "value2" => Ok(Expr::RangeRead { addr }),
            "offset" => {
                self.expect_tok(Tok::LParen)?;
                let row_off = self.parse_expr()?;
                self.expect_tok(Tok::Comma)?;
                let col_off = self.parse_expr()?;
                self.expect_tok(Tok::RParen)?;
                self.expect_tok(Tok::Dot)?;
                self.expect_ident("value")?;
                Ok(Expr::RangeOffsetRead {
                    addr,
                    row_off: Box::new(row_off),
                    col_off: Box::new(col_off),
                })
            }
            other => Err(format!("unexpected property after Range(...): {}", other)),
        }
    }

    /// Parses the `.Cells(r,c).Value` / `.Range(addr).Value` suffix shared
    /// by `Sheets(...)`/`Worksheets(...)` and `Workbooks(...).Worksheets(...)`
    /// read expressions.
    fn parse_sheet_property_read(&mut self, sheet: Expr) -> Result<Expr, String> {
        self.expect_tok(Tok::Dot)?;
        let prop = self.consume_ident()?;
        match prop.as_str() {
            "cells" => {
                self.expect_tok(Tok::LParen)?;
                let row = self.parse_expr()?;
                self.expect_tok(Tok::Comma)?;
                let col = self.parse_expr()?;
                self.expect_tok(Tok::RParen)?;
                if *self.peek() == Tok::Dot {
                    self.advance();
                    let value_property = self.consume_ident()?;
                    if !matches!(value_property.as_str(), "value" | "value2") {
                        return Err(format!(
                            "unexpected property after Cells(...): {}",
                            value_property
                        ));
                    }
                }
                Ok(Expr::SheetCellRead {
                    sheet: Box::new(sheet),
                    row: Box::new(row),
                    col: Box::new(col),
                })
            }
            "range" => {
                self.expect_tok(Tok::LParen)?;
                let addr = self.consume_range_addr()?.to_uppercase();
                self.expect_tok(Tok::RParen)?;
                if *self.peek() == Tok::Dot {
                    self.advance();
                    let value_property = self.consume_ident()?;
                    if !matches!(value_property.as_str(), "value" | "value2") {
                        return Err(format!(
                            "unexpected property after Range(...): {}",
                            value_property
                        ));
                    }
                }
                Ok(Expr::SheetRangeRead {
                    sheet: Box::new(sheet),
                    addr,
                })
            }
            "name" | "index" | "visible" | "codename" => Ok(Expr::FuncCall {
                name: format!("__worksheet_{}", prop),
                args: vec![sheet],
            }),
            "listobjects" if *self.peek() == Tok::Dot && self.is_ident_at(1, "count") => {
                self.pos += 2;
                Ok(Expr::FuncCall {
                    name: "__worksheet_listobjects_count".to_string(),
                    args: vec![sheet],
                })
            }
            other => Err(format!(
                "unexpected property after sheet reference: {}",
                other
            )),
        }
    }

    fn parse_sheet_cell_read(&mut self) -> Result<Expr, String> {
        self.consume_ident()?; // "worksheets" or "sheets"
        self.expect_tok(Tok::LParen)?;
        let sheet = self.parse_sheet_key()?;
        self.expect_tok(Tok::RParen)?;
        self.parse_sheet_property_read(sheet)
    }

    /// `Workbooks(workbook).Worksheets(sheet).Cells(...)`/`.Range(...)` read
    /// form — see `parse_workbook_qualified_stmt` for the write-side twin
    /// and the same "no real multi-workbook model" caveat.
    fn parse_workbook_qualified_read(&mut self) -> Result<Expr, String> {
        self.expect_ident("workbooks")?;
        self.expect_tok(Tok::LParen)?;
        let workbook = self.parse_sheet_key()?;
        self.expect_tok(Tok::RParen)?;
        self.expect_tok(Tok::Dot)?;
        if self.is_ident("name") {
            self.advance();
            return Ok(Expr::FuncCall {
                name: "__workbook_name".to_string(),
                args: vec![workbook],
            });
        }
        if !(self.is_ident("worksheets") || self.is_ident("sheets")) {
            return Err(format!(
                "expected Worksheets(...)/Sheets(...) after Workbooks(...), got {:?}",
                self.peek()
            ));
        }
        self.advance();
        self.expect_tok(Tok::LParen)?;
        let sheet = self.parse_sheet_key()?;
        self.expect_tok(Tok::RParen)?;
        let qualified = Expr::WorkbookQualifiedSheet {
            workbook: Box::new(workbook),
            sheet: Box::new(sheet),
        };
        self.parse_sheet_property_read(qualified)
    }

    fn parse_application_wsf_expr(&mut self) -> Result<Expr, String> {
        self.expect_ident("application")?;
        self.expect_tok(Tok::Dot)?;
        if self.is_ident("worksheetfunction") {
            return self.parse_wsf_expr();
        }
        // `Application.Match(...)`, `Application.VLookup(...)`,
        // `Application.Evaluate(...)`: worksheet functions that return an
        // error value instead of raising one. `Application.Run(...)` calls a
        // procedure by name.
        let name = self.consume_ident()?;
        if name == "pathseparator" {
            return Ok(Expr::Str(std::path::MAIN_SEPARATOR.to_string()));
        }
        if matches!(
            name.as_str(),
            "union" | "intersect" | "range" | "cells" | "activesheet" | "worksheets" | "sheets"
        ) || *self.peek() != Tok::LParen
        {
            return Err(format!(
                "Application.{} is not supported in an expression",
                name
            ));
        }
        self.advance();
        let args = self.parse_arg_list()?;
        self.expect_tok(Tok::RParen)?;
        Ok(Expr::FuncCall {
            name: if name == "run" {
                "__application_run".to_string()
            } else {
                format!("app_{}", name)
            },
            args,
        })
    }

    fn parse_wsf_expr(&mut self) -> Result<Expr, String> {
        // peek: already consumed "worksheetfunction" if coming from application path;
        // or still need to consume it
        if self.is_ident("worksheetfunction") {
            self.advance();
        }
        self.expect_tok(Tok::Dot)?;
        let name = self.consume_ident()?;
        self.expect_tok(Tok::LParen)?;
        let args = self.parse_arg_list()?;
        self.expect_tok(Tok::RParen)?;
        Ok(Expr::FuncCall {
            name: format!("wsf_{}", name),
            args,
        })
    }

    fn parse_ident_expr(&mut self) -> Result<Expr, String> {
        let name = self.consume_ident()?;
        if *self.peek() == Tok::LParen {
            self.advance();
            let args = self.parse_arg_list()?;
            self.expect_tok(Tok::RParen)?;
            // arr(i).Field — array element field read
            if *self.peek() == Tok::Dot && matches!(self.peek_at(1), Tok::Ident(_)) {
                self.advance(); // consume '.'
                let field = self.consume_ident()?.to_lowercase();
                return Ok(Expr::ArrayRecordGet {
                    name,
                    indices: args,
                    field,
                });
            }
            Ok(Expr::FuncCall { name, args })
        } else if *self.peek() == Tok::Dot
            && self.is_ident_at(1, "item")
            && *self.peek_at(2) == Tok::LParen
        {
            self.advance(); // '.'
            self.advance(); // 'item'
            self.advance(); // '('
            let args = self.parse_arg_list()?;
            self.expect_tok(Tok::RParen)?;
            if args.len() == 1 {
                Ok(Expr::CollectionItem {
                    target: CollectionTarget::Variable(name),
                    index: Box::new(args.into_iter().next().unwrap()),
                })
            } else {
                Ok(Expr::ObjectMethodCall {
                    target: ObjectTarget::Variable(name),
                    method: "item".to_string(),
                    args,
                })
            }
        } else if *self.peek() == Tok::Dot
            && (self.is_ident_at(1, "range") || self.is_ident_at(1, "cells"))
            && *self.peek_at(2) == Tok::LParen
        {
            // x = <var>.Range(addr).Value / x = <var>.Cells(r,c).Value —
            // read-side twin of the statement-dispatch branch in
            // `parse_ident_stmt` (Phase 2C item 7); see its comment for the
            // full rationale.
            self.parse_sheet_property_read(Expr::ObjectVarSheet(name))
        } else if *self.peek() == Tok::Dot
            && (self.is_ident_at(1, "worksheets") || self.is_ident_at(1, "sheets"))
            && *self.peek_at(2) == Tok::LParen
        {
            // x = <var>.Worksheets(...)/.Sheets(...) — read-side twin
            // (Phase 2C item 8); same paren guard as the statement-dispatch
            // branch in `parse_ident_stmt` (a paren-less `wb.Worksheets.
            // Count` or a UDT field literally named "worksheets"/"sheets"
            // must still fall through to the generic `RecordGet` path).
            self.advance(); // '.'
            self.pending_workbook = Some(Expr::Var(name));
            let read = self.parse_sheet_cell_read();
            self.pending_workbook = None;
            read
        } else if *self.peek() == Tok::Dot
            && matches!(self.peek_at(1), Tok::Ident(_))
            && *self.peek_at(2) == Tok::LParen
        {
            self.advance(); // '.'
            let method = self.consume_ident()?;
            self.advance(); // '('
            let args = self.parse_arg_list()?;
            self.expect_tok(Tok::RParen)?;
            Ok(Expr::ObjectMethodCall {
                target: ObjectTarget::Variable(name),
                method,
                args,
            })
        } else if *self.peek() == Tok::Dot {
            // p.field  or  p.a.b.c
            self.advance(); // consume '.'
            let field = self.consume_ident()?.to_lowercase();
            let mut fields = vec![field];
            while *self.peek() == Tok::Dot && matches!(self.peek_at(1), Tok::Ident(_)) {
                self.advance(); // consume '.'
                fields.push(self.consume_ident()?.to_lowercase());
            }
            if fields.len() == 1 {
                Ok(Expr::RecordGet {
                    var: name,
                    field: fields.remove(0),
                })
            } else {
                Ok(Expr::RecordGetNested { var: name, fields })
            }
        } else {
            Ok(Expr::Var(name))
        }
    }
}

// ── Utility ───────────────────────────────────────────────────────────────────

/// 1-based column number -> A1 letters (`1` -> `"A"`, `28` -> `"AB"`).
/// Every cell of a sheet, for `Cells.Find(...)`.
const WHOLE_SHEET_ADDR: &str = "A1:XFD1048576";

/// Properties a chained Range/Worksheet statement can set
/// (`Stmt::ObjectPropertySet`); anything else stays `Unsupported`.
const CHAIN_PROPERTIES: &[&str] = &[
    // Sort / SortField
    "header",
    "matchcase",
    "orientation",
    "sortmethod",
    "order",
    "dataoption",
    // Validation
    "ignoreblank",
    "incelldropdown",
    "inputtitle",
    "inputmessage",
    "errortitle",
    "errormessage",
    "showinput",
    "showerror",
    "alertstyle",
    // FormatCondition
    "stopiftrue",
    "dupeunique",
    "topbottom",
    "rank",
    "percent",
    "abovebelow",
    "barcolor.color",
    "value",
    "value2",
    "formula",
    "name",
    "displayname",
    "visible",
    "numberformat",
    "mergecells",
    "autofiltermode",
    // Border
    "linestyle",
    "weight",
    "color",
    "colorindex",
    "tintandshade",
    // Tab
    "tab.color",
    "tab.colorindex",
];

/// Methods a chained Range/Worksheet statement can call
/// (`Stmt::ObjectMethod`); anything else stays `Unsupported`.
const CHAIN_METHODS: &[&str] = &[
    "add",
    "modify",
    "adduniquevalues",
    "addtop10",
    "addaboveaverage",
    "adddatabar",
    "addcolorscale",
    "resize",
    "clearcontents",
    "clear",
    "copy",
    "delete",
    "insert",
    "select",
    "activate",
    "paste",
    "pastespecial",
    "sort",
    "autofilter",
    "merge",
    "unmerge",
    "advancedfilter",
    "showalldata",
    "applyfilter",
    "add2",
    "setrange",
    "apply",
    "borderaround",
    "move",
    "calculate",
    "printout",
    "printpreview",
    "autofit",
    "replace",
    "removeduplicates",
    "addcomment",
    "clearcomments",
];

/// With-body heads (`.Borders(...)...`) parsed as an object chain on the
/// With target rather than as a field path.
const WITH_OBJECT_HEADS: &[&str] = &["borders", "pagesetup", "hyperlinks", "tab"];

/// Members that are another name for a modeled one (`NumberFormatLocal`
/// is `NumberFormat`: elixcee has no locale-specific format codes).
fn canonical_member_path(path: &str) -> String {
    match path {
        "numberformatlocal" => "numberformat".to_string(),
        "formulalocal" => "formula".to_string(),
        "formular1c1local" => "formular1c1".to_string(),
        other => other.to_string(),
    }
}

/// `ActiveSheet` as an object expression.
fn active_sheet_object() -> ObjectExpr {
    ObjectExpr::Member {
        target: ObjectTarget::Variable("thisworkbook".to_string()),
        member: "activesheet".to_string(),
    }
}

/// Placeholder text standing for computed `Range(...)` address number
/// `index` of the enclosing statement's or expression's slot list.
fn range_addr_slot(index: usize) -> String {
    format!("{}{}", RANGE_ADDR_SLOT, index)
}

/// One argument of `Range(...)`. `Cells(r, c)` (or `ws.Cells(r, c)`) means
/// that cell's address there, not its value.
pub(crate) fn range_addr_part(expr: Expr) -> Expr {
    match expr {
        Expr::CellRead { row, col } | Expr::SheetCellRead { row, col, .. } => Expr::FuncCall {
            name: "__cell_address".to_string(),
            args: vec![*row, *col],
        },
        other => other,
    }
}

fn col_letters(mut col: u32) -> String {
    let mut out = Vec::new();
    while col > 0 {
        let rem = (col - 1) % 26;
        out.push(b'A' + rem as u8);
        col = (col - 1) / 26;
    }
    out.reverse();
    String::from_utf8(out).unwrap_or_default()
}

// ── Public entry point ────────────────────────────────────────────────────────

pub fn parse(input: &str) -> Result<Program, String> {
    parse_with_span(input).map_err(|e| e.message)
}

/// A parse failure paired with the span of the token where it was detected.
pub struct ParseErrorWithSpan {
    pub message: String,
    pub span: SourceSpan,
}

/// Like `parse`, but on failure also reports where in the source the parser
/// gave up. Existing callers should keep using `parse` — this is additive,
/// for the `--json` CLI contract's location reporting.
pub fn parse_with_span(input: &str) -> Result<Program, ParseErrorWithSpan> {
    if input.len() > MAX_VBA_SOURCE_BYTES {
        return Err(ParseErrorWithSpan {
            message: format!(
                "VBA source is too long ({} bytes; maximum is {})",
                input.len(),
                MAX_VBA_SOURCE_BYTES
            ),
            span: SourceSpan { start: 0, end: 0 },
        });
    }
    let (tokens, spans) = tokenize(input).map_err(|message| ParseErrorWithSpan {
        message,
        span: SourceSpan { start: 0, end: 0 },
    })?;
    if tokens.len() > MAX_VBA_TOKENS {
        return Err(ParseErrorWithSpan {
            message: format!(
                "VBA source has too many tokens ({}; maximum is {})",
                tokens.len() - 1,
                MAX_VBA_TOKENS
            ),
            span: SourceSpan {
                start: input.chars().count() as u32,
                end: input.chars().count() as u32,
            },
        });
    }
    let mut parser = Parser::new(tokens, spans);
    let mut program = parser.parse_program().map_err(|message| {
        let span = parser.peek_span();
        ParseErrorWithSpan { message, span }
    })?;
    let module_name = program.module_name.clone();
    for sub in &mut program.subs {
        sub.module_name = module_name.clone();
    }
    for func in &mut program.funcs {
        func.module_name = module_name.clone();
    }
    for property in &mut program.properties {
        property.module_name = module_name.clone();
    }
    Ok(program)
}

// ── Multi-module resolution (Milestone B2) ────────────────────────────────────
//
// Pure functions over parsed `Program`s — no VM dependency. `modules` is a
// list of (module_name, Program) pairs; module names are expected to
// already be lowercased by the caller (mirroring the tokenizer's universal
// identifier-lowercasing convention used everywhere else).

/// Result of resolving a CLI entrypoint name against a set of modules.
pub enum EntrypointResolution<'a> {
    Found(&'a SubDef),
    NotFound,
}

/// Resolve a bare (`MySub`) or qualified (`Module1.MySub`) entrypoint name
/// against `modules`. Callers are expected to have already rejected
/// cross-module bare-name collisions (see `find_cross_module_sub_collisions`)
/// before calling this — a collision-free namespace means this only ever
/// has two outcomes, no "ambiguous" case.
pub fn resolve_entrypoint<'a>(
    modules: &'a [(String, Program)],
    entrypoint: &str,
) -> EntrypointResolution<'a> {
    let entrypoint = entrypoint.to_lowercase();
    if let Some((module_part, sub_part)) = entrypoint.rsplit_once('.') {
        for (name, prog) in modules {
            if name == module_part && !prog.is_class_module {
                return match prog.subs.iter().find(|s| s.name == sub_part) {
                    Some(sub) => EntrypointResolution::Found(sub),
                    None => EntrypointResolution::NotFound,
                };
            }
        }
        EntrypointResolution::NotFound
    } else {
        for (_, prog) in modules {
            if prog.is_class_module {
                continue;
            }
            if let Some(sub) = prog.subs.iter().find(|s| s.name == entrypoint) {
                return EntrypointResolution::Found(sub);
            }
        }
        EntrypointResolution::NotFound
    }
}

/// Bare Sub names that appear in 2+ modules, mapped to the list of module
/// names that declare them — the flat cross-module namespace can't
/// disambiguate these (own-module-first/Private VBA scoping isn't modeled),
/// so callers should reject the run rather than pick one silently.
pub fn find_cross_module_sub_collisions(
    modules: &[(String, Program)],
) -> Vec<(String, Vec<String>)> {
    let mut by_name: std::collections::HashMap<String, Vec<String>> =
        std::collections::HashMap::new();
    for (module_name, prog) in modules {
        if prog.is_class_module {
            continue;
        }
        for sub in &prog.subs {
            by_name
                .entry(sub.name.clone())
                .or_default()
                .push(module_name.clone());
        }
    }
    by_name
        .into_iter()
        .filter(|(_, mods)| mods.len() > 1)
        .collect()
}

/// Same as `find_cross_module_sub_collisions`, for bare Function names
/// (a separate namespace from Subs, same as within a single module today).
pub fn find_cross_module_func_collisions(
    modules: &[(String, Program)],
) -> Vec<(String, Vec<String>)> {
    let mut by_name: std::collections::HashMap<String, Vec<String>> =
        std::collections::HashMap::new();
    for (module_name, prog) in modules {
        if prog.is_class_module {
            continue;
        }
        for func in &prog.funcs {
            by_name
                .entry(func.name.clone())
                .or_default()
                .push(module_name.clone());
        }
    }
    by_name
        .into_iter()
        .filter(|(_, mods)| mods.len() > 1)
        .collect()
}

/// Bare user-defined type names that appear in 2+ modules. This is retained
/// as an informational project scan for callers that want to report possible
/// scope overlap; the VM resolves bare names against the active module and no
/// longer rejects this condition by itself.
pub fn find_cross_module_type_collisions(
    modules: &[(String, Program)],
) -> Vec<(String, Vec<String>)> {
    let mut by_name: std::collections::HashMap<String, Vec<String>> =
        std::collections::HashMap::new();
    for (module_name, prog) in modules {
        for type_def in &prog.type_defs {
            by_name
                .entry(type_def.name.clone())
                .or_default()
                .push(module_name.clone());
        }
    }
    by_name
        .into_iter()
        .filter(|(_, mods)| mods.len() > 1)
        .collect()
}

/// Duplicate UDT names within one module. VBA does not permit a second
/// `Type` declaration with the same case-insensitive name; returning the
/// names in sorted order keeps diagnostics independent of declaration/hash
/// iteration details.
pub fn find_type_collisions(program: &Program) -> Vec<String> {
    let mut counts: std::collections::HashMap<&str, usize> = std::collections::HashMap::new();
    for type_def in &program.type_defs {
        *counts.entry(type_def.name.as_str()).or_default() += 1;
    }
    let mut names: Vec<String> = counts
        .into_iter()
        .filter(|(_, count)| *count > 1)
        .map(|(name, _)| name.to_string())
        .collect();
    names.sort();
    names
}

// ── Tests ─────────────────────────────────────────────────────────────────────

#[cfg(test)]
mod tests {
    use super::*;

    fn parse_body(code: &str) -> Vec<Stmt> {
        parse(code)
            .unwrap()
            .subs
            .into_iter()
            .next()
            .unwrap()
            .body
            .into_iter()
            .map(|s| s.stmt)
            .collect()
    }

    #[test]
    fn test_empty_sub() {
        let prog = parse("Sub MySub()\nEnd Sub\n").unwrap();
        assert_eq!(prog.subs[0].name, "mysub");
        assert!(prog.subs[0].body.is_empty());
    }
    #[test]
    fn test_variable_assignment_integer() {
        let body = parse_body("Sub MySub()\n    a = 10\nEnd Sub\n");
        assert_eq!(
            body,
            vec![Stmt::Assignment {
                var: "a".into(),
                value: Expr::Integer(10)
            }]
        );
    }
    #[test]
    // 3.14 is an arbitrary decimal test value for float-literal assignment, not π.
    #[allow(clippy::approx_constant)]
    fn test_variable_assignment_float() {
        let body = parse_body("Sub MySub()\n    x = 3.14\nEnd Sub\n");
        assert_eq!(
            body,
            vec![Stmt::Assignment {
                var: "x".into(),
                value: Expr::Float(3.14)
            }]
        );
    }
    #[test]
    fn test_variable_assignment_string() {
        let body = parse_body("Sub MySub()\n    msg = \"hello\"\nEnd Sub\n");
        assert_eq!(
            body,
            vec![Stmt::Assignment {
                var: "msg".into(),
                value: Expr::Str("hello".into())
            }]
        );
    }
    #[test]
    fn test_cell_write_integer() {
        let body = parse_body("Sub MySub()\n    Cells(1, 1).Value = 42\nEnd Sub\n");
        assert_eq!(
            body,
            vec![Stmt::CellWrite {
                row: Expr::Integer(1),
                col: Expr::Integer(1),
                value: Expr::Integer(42)
            }]
        );
    }

    #[test]
    fn test_cell_write_accepts_value2_as_value_compatible_alias() {
        let body = parse_body("Sub MySub()\n    Cells(1, 1).Value2 = 42\nEnd Sub\n");
        assert_eq!(
            body,
            vec![Stmt::CellWrite {
                row: Expr::Integer(1),
                col: Expr::Integer(1),
                value: Expr::Integer(42)
            }]
        );
    }
    #[test]
    fn test_cell_write_var_ref() {
        let body = parse_body("Sub MySub()\n    a = 10\n    Cells(1, 1).Value = a\nEnd Sub\n");
        assert_eq!(
            body[1],
            Stmt::CellWrite {
                row: Expr::Integer(1),
                col: Expr::Integer(1),
                value: Expr::Var("a".into())
            }
        );
    }
    #[test]
    fn test_case_insensitive_keywords() {
        let prog = parse("SUB MYSUB()\n    A = 10\n    CELLS(1, 1).VALUE = A\nEND SUB\n").unwrap();
        assert_eq!(prog.subs[0].name, "mysub");
    }
    #[test]
    fn test_comment_ignored() {
        let body = parse_body("Sub MySub()\n    ' comment\n    a = 10\nEnd Sub\n");
        assert_eq!(
            body,
            vec![Stmt::Assignment {
                var: "a".into(),
                value: Expr::Integer(10)
            }]
        );
    }
    #[test]
    fn test_multiple_subs() {
        let prog =
            parse("Sub First()\n    a = 1\nEnd Sub\n\nSub Second()\n    b = 2\nEnd Sub\n").unwrap();
        assert_eq!(prog.subs.len(), 2);
    }
    #[test]
    fn test_arithmetic_expr() {
        let body = parse_body("Sub MySub()\n    a = 1 + 2\nEnd Sub\n");
        assert_eq!(
            body,
            vec![Stmt::Assignment {
                var: "a".into(),
                value: Expr::BinOp {
                    op: VbaBinOp::Add,
                    lhs: Box::new(Expr::Integer(1)),
                    rhs: Box::new(Expr::Integer(2))
                },
            }]
        );
    }
    #[test]
    fn test_precedence_mul_over_add() {
        let body = parse_body("Sub MySub()\n    a = 1 + 2 * 3\nEnd Sub\n");
        assert_eq!(
            body,
            vec![Stmt::Assignment {
                var: "a".into(),
                value: Expr::BinOp {
                    op: VbaBinOp::Add,
                    lhs: Box::new(Expr::Integer(1)),
                    rhs: Box::new(Expr::BinOp {
                        op: VbaBinOp::Mul,
                        lhs: Box::new(Expr::Integer(2)),
                        rhs: Box::new(Expr::Integer(3))
                    }),
                },
            }]
        );
    }
    #[test]
    fn test_for_loop() {
        let body =
            parse_body("Sub MySub()\n    For i = 1 To 3\n        a = i\n    Next i\nEnd Sub\n");
        assert!(matches!(body[0], Stmt::For { .. }));
    }
    #[test]
    fn test_for_loop_step() {
        let body = parse_body(
            "Sub MySub()\n    For i = 0 To 10 Step 2\n        a = i\n    Next i\nEnd Sub\n",
        );
        if let Stmt::For { step, .. } = &body[0] {
            assert_eq!(*step, Some(Expr::Integer(2)));
        }
    }
    #[test]
    fn test_if_no_else() {
        let body =
            parse_body("Sub MySub()\n    If a > 0 Then\n        b = 1\n    End If\nEnd Sub\n");
        assert!(matches!(&body[0], Stmt::If { else_body, .. } if else_body.is_empty()));
    }
    #[test]
    fn test_if_with_else() {
        let body = parse_body(
            "Sub MySub()\n    If a > 0 Then\n        b = 1\n    Else\n        b = 0\n    End If\nEnd Sub\n",
        );
        if let Stmt::If {
            then_body,
            else_body,
            ..
        } = &body[0]
        {
            assert_eq!(then_body.len(), 1);
            assert_eq!(else_body.len(), 1);
        }
    }
    #[test]
    fn test_single_line_if_no_else() {
        let body = parse_body("Sub MySub()\n    If a > m Then m = a\n    n = 1\nEnd Sub\n");
        assert!(matches!(&body[0], Stmt::If { .. }));
        if let Stmt::If {
            then_body,
            else_body,
            ..
        } = &body[0]
        {
            assert_eq!(then_body.len(), 1);
            assert!(else_body.is_empty());
            assert!(matches!(&then_body[0].stmt, Stmt::Assignment { var, .. } if var == "m"));
        }
        // The statement on the line after the single-line If must still parse.
        assert_eq!(body.len(), 2);
        assert!(matches!(&body[1], Stmt::Assignment { var, .. } if var == "n"));
    }
    #[test]
    fn test_single_line_if_with_else() {
        let body = parse_body("Sub MySub()\n    If a > 0 Then b = 1 Else b = 0\nEnd Sub\n");
        if let Stmt::If {
            then_body,
            else_body,
            ..
        } = &body[0]
        {
            assert_eq!(then_body.len(), 1);
            assert_eq!(else_body.len(), 1);
            assert!(matches!(&then_body[0].stmt, Stmt::Assignment { .. }));
            assert!(matches!(&else_body[0].stmt, Stmt::Assignment { .. }));
        } else {
            panic!("expected Stmt::If");
        }
    }
    #[test]
    fn test_comparison_expr() {
        let body = parse_body("Sub MySub()\n    x = a > 5\nEnd Sub\n");
        assert_eq!(
            body,
            vec![Stmt::Assignment {
                var: "x".into(),
                value: Expr::BinOp {
                    op: VbaBinOp::Gt,
                    lhs: Box::new(Expr::Var("a".into())),
                    rhs: Box::new(Expr::Integer(5))
                },
            }]
        );
    }
    #[test]
    fn test_unary_minus() {
        let body = parse_body("Sub MySub()\n    a = -1\nEnd Sub\n");
        assert_eq!(
            body,
            vec![Stmt::Assignment {
                var: "a".into(),
                value: Expr::UnaryMinus(Box::new(Expr::Integer(1)))
            }]
        );
    }
    #[test]
    fn test_do_while_loop() {
        let body = parse_body(
            "Sub MySub()\n    x = 0\n    Do While x < 3\n        x = x + 1\n    Loop\nEnd Sub\n",
        );
        assert!(matches!(
            &body[1],
            Stmt::DoLoop {
                pre_cond: Some((false, _)),
                ..
            }
        ));
    }
    #[test]
    fn test_do_until_loop() {
        let body = parse_body(
            "Sub MySub()\n    x = 0\n    Do Until x >= 3\n        x = x + 1\n    Loop\nEnd Sub\n",
        );
        assert!(matches!(
            &body[1],
            Stmt::DoLoop {
                pre_cond: Some((true, _)),
                ..
            }
        ));
    }
    #[test]
    fn test_do_loop_while() {
        let body = parse_body(
            "Sub MySub()\n    x = 0\n    Do\n        x = x + 1\n    Loop While x < 3\nEnd Sub\n",
        );
        assert!(matches!(
            &body[1],
            Stmt::DoLoop {
                pre_cond: None,
                post_cond: Some((false, _)),
                ..
            }
        ));
    }
    #[test]
    fn test_select_case() {
        let body = parse_body(
            "Sub MySub()\n    Select Case x\n        Case 1\n            a = 1\n        Case 2, 3\n            a = 23\n        Case Else\n            a = 0\n    End Select\nEnd Sub\n",
        );
        assert!(matches!(&body[0], Stmt::SelectCase { .. }));
        if let Stmt::SelectCase {
            cases, else_body, ..
        } = &body[0]
        {
            assert_eq!(cases.len(), 2);
            assert_eq!(else_body.len(), 1);
        }
    }
    #[test]
    fn test_dim_is_noop() {
        let body = parse_body("Sub MySub()\n    Dim x As Integer\n    x = 42\nEnd Sub\n");
        assert_eq!(
            body[0],
            Stmt::DimBare {
                var: "x".to_string()
            }
        );
    }
    #[test]
    fn test_dim_multi_declarator_all_builtin() {
        let body =
            parse_body("Sub MySub()\n    Dim a As Integer, b As String\n    a = 1\nEnd Sub\n");
        assert_eq!(
            body[0],
            Stmt::DimMulti(vec![
                Stmt::DimBare {
                    var: "a".to_string()
                },
                Stmt::DimBare {
                    var: "b".to_string()
                },
            ])
        );
    }
    #[test]
    fn test_dim_multi_declarator_mixed_record_type() {
        // The exact shape called out in CHANGELOG.md's Known limitations as
        // unparseable before this fix: a built-in-typed declarator followed
        // by a user-defined-typed one on the same `Dim`.
        let body =
            parse_body("Sub MySub()\n    Dim a As Integer, b As MyType\n    a = 1\nEnd Sub\n");
        assert_eq!(
            body[0],
            Stmt::DimMulti(vec![
                Stmt::DimBare {
                    var: "a".to_string()
                },
                Stmt::DimRecord {
                    var: "b".to_string(),
                    type_name: "mytype".to_string()
                },
            ])
        );
    }

    #[test]
    fn test_module_qualified_udt_name_is_preserved() {
        let body = parse_body("Sub MySub()\n    Dim p As Types.Point\nEnd Sub\n");
        assert_eq!(
            body[0],
            Stmt::DimRecord {
                var: "p".to_string(),
                type_name: "types.point".to_string(),
            }
        );
    }
    #[test]
    fn test_dim_multi_declarator_three_way_with_array() {
        let body = parse_body(
            "Sub MySub()\n    Dim a As Integer, b(3) As Integer, c As MyType\n    a = 1\nEnd Sub\n",
        );
        assert_eq!(
            body[0],
            Stmt::DimMulti(vec![
                Stmt::DimBare {
                    var: "a".to_string()
                },
                Stmt::DimArray {
                    name: "b".to_string(),
                    sizes: vec![ArrayDim {
                        lower: None,
                        upper: Expr::Integer(3)
                    }]
                },
                Stmt::DimRecord {
                    var: "c".to_string(),
                    type_name: "mytype".to_string()
                },
            ])
        );
    }

    #[test]
    fn dim_array_explicit_lo_to_hi_parses() {
        let body = parse_body("Sub MySub()\n    Dim arr(2 To 8)\n    a = 1\nEnd Sub\n");
        assert_eq!(
            body[0],
            Stmt::DimArray {
                name: "arr".to_string(),
                sizes: vec![ArrayDim {
                    lower: Some(Expr::Integer(2)),
                    upper: Expr::Integer(8)
                }],
            }
        );
    }

    #[test]
    fn dim_array_empty_parens_parses_as_a_zero_dimension_declarator() {
        let body = parse_body("Sub MySub()\n    Dim arr()\n    a = 1\nEnd Sub\n");
        assert_eq!(
            body[0],
            Stmt::DimArray {
                name: "arr".to_string(),
                sizes: vec![]
            }
        );
    }

    #[test]
    fn redim_explicit_lo_to_hi_parses() {
        let body = parse_body("Sub MySub()\n    ReDim arr(2 To 8)\n    a = 1\nEnd Sub\n");
        assert_eq!(
            body[0],
            Stmt::ReDim {
                name: "arr".to_string(),
                sizes: vec![ArrayDim {
                    lower: Some(Expr::Integer(2)),
                    upper: Expr::Integer(8)
                }],
                preserve: false,
            }
        );
    }

    #[test]
    fn erase_parses_as_its_own_statement() {
        let body = parse_body("Sub MySub()\n    Erase arr\n    a = 1\nEnd Sub\n");
        assert_eq!(
            body[0],
            Stmt::Erase {
                name: "arr".to_string()
            }
        );
    }
    #[test]
    fn test_dim_fixed_length_string_trailing_syntax_is_tolerated() {
        // `As String * 10`'s fixed-length suffix isn't modeled by
        // `parse_dim_declarator`, but it must still be tolerated (consumed,
        // not left for `eat_stmt_end()` to choke on) the same way a
        // single-declarator `Dim` always tolerated unmodeled trailing
        // syntax on its own line, before the comma loop existed.
        let body = parse_body("Sub MySub()\n    Dim s As String * 10\n    s = \"hi\"\nEnd Sub\n");
        assert_eq!(
            body[0],
            Stmt::DimBare {
                var: "s".to_string()
            }
        );
    }
    #[test]
    fn test_dim_fixed_length_string_mixed_with_comma_declarator() {
        let body =
            parse_body("Sub MySub()\n    Dim s As String * 10, i As Integer\n    i = 1\nEnd Sub\n");
        assert_eq!(
            body[0],
            Stmt::DimMulti(vec![
                Stmt::DimBare {
                    var: "s".to_string()
                },
                Stmt::DimBare {
                    var: "i".to_string()
                },
            ])
        );
    }
    #[test]
    fn test_with_block() {
        let body = parse_body(
            "Sub MySub()\n    With Sheet1\n        .Cells(1, 1).Value = 99\n    End With\nEnd Sub\n",
        );
        // `With Sheet1` is a bare-identifier target — `WithTarget::Var`,
        // resolved at runtime (it may name a Set-assigned object variable
        // or a UDT record; the parser can't tell).
        let body_len = match &body[0] {
            Stmt::With {
                target: WithTarget::Var(v),
                body,
            } if v == "sheet1" => body.len(),
            other => panic!(
                "expected With {{ target: Var(\"sheet1\") }}, got {:?}",
                other
            ),
        };
        assert_eq!(body_len, 1);
    }

    #[test]
    fn test_with_udt_field_read_without_assignment_is_unsupported() {
        let body = parse_body("Sub MySub()\n    With p\n        .Field\n    End With\nEnd Sub\n");
        let inner = match &body[0] {
            Stmt::With { body, .. } => body,
            other => panic!("expected With, got {:?}", other),
        };
        assert_eq!(
            inner[0].stmt,
            Stmt::Unsupported {
                reason: "With-block '.field' read without assignment has no effect".to_string()
            }
        );
    }

    #[test]
    fn test_with_unrecognized_dot_method_is_unsupported() {
        let body = parse_body(
            "Sub MySub()\n    With Sheets(\"Sheet1\")\n        .Foo\n    End With\nEnd Sub\n",
        );
        let inner = match &body[0] {
            Stmt::WithSheet { body, .. } => body,
            other => panic!("expected WithSheet, got {:?}", other),
        };
        assert_eq!(
            inner[0].stmt,
            Stmt::Unsupported {
                reason: "With-block '.foo' read without assignment has no effect".to_string()
            }
        );
    }

    #[test]
    fn test_with_non_identifier_dotted_statement_is_unsupported() {
        // `.42` tokenizes as Dot, Int(42) — a non-identifier after the dot.
        let body = parse_body("Sub MySub()\n    With p\n        .42\n    End With\nEnd Sub\n");
        let inner = match &body[0] {
            Stmt::With { body, .. } => body,
            other => panic!("expected With, got {:?}", other),
        };
        assert_eq!(
            inner[0].stmt,
            Stmt::Unsupported {
                reason: "With-block dotted statement is not recognized and was skipped".to_string()
            }
        );
    }
    #[test]
    fn test_func_call_in_expr() {
        let body = parse_body("Sub MySub()\n    a = Len(\"hello\")\nEnd Sub\n");
        assert!(
            matches!(&body[0], Stmt::Assignment { value: Expr::FuncCall { name, .. }, .. } if name == "len")
        );
    }
    #[test]
    fn test_bool_literal() {
        let body = parse_body("Sub MySub()\n    a = True\n    b = False\nEnd Sub\n");
        assert_eq!(
            body[0],
            Stmt::Assignment {
                var: "a".into(),
                value: Expr::Bool(true)
            }
        );
        assert_eq!(
            body[1],
            Stmt::Assignment {
                var: "b".into(),
                value: Expr::Bool(false)
            }
        );
    }
    #[test]
    fn test_unary_not() {
        let body = parse_body("Sub MySub()\n    a = Not True\nEnd Sub\n");
        assert!(matches!(
            &body[0],
            Stmt::Assignment {
                value: Expr::UnaryNot(_),
                ..
            }
        ));
    }
    #[test]
    fn test_dot_function_name() {
        // Handled in formula parser; VBA parser test
        let _ = parse("Sub MySub()\n    a = 1\nEnd Sub\n").unwrap();
    }
    #[test]
    fn test_elseif_chain() {
        let body = parse_body(
            "Sub MySub()\n    If x > 10 Then\n        a = 1\n    ElseIf x > 5 Then\n        a = 2\n    Else\n        a = 3\n    End If\nEnd Sub\n",
        );
        assert!(matches!(&body[0], Stmt::If { .. }));
        if let Stmt::If { else_body, .. } = &body[0] {
            assert!(matches!(else_body[0].stmt, Stmt::If { .. }));
        }
    }
    #[test]
    fn test_exit_for() {
        let body =
            parse_body("Sub MySub()\n    For i = 1 To 10\n        Exit For\n    Next i\nEnd Sub\n");
        if let Stmt::For { body, .. } = &body[0] {
            assert_eq!(body[0].stmt, Stmt::ExitFor);
        }
    }
    #[test]
    fn test_on_error_resume_next() {
        let body = parse_body("Sub MySub()\n    On Error Resume Next\n    a = 1\nEnd Sub\n");
        assert_eq!(body[0], Stmt::OnError { resume_next: true });
    }
    #[test]
    fn test_for_each() {
        let body = parse_body(
            "Sub MySub()\n    For Each cell In Range(\"A1:A5\")\n        x = 1\n    Next cell\nEnd Sub\n",
        );
        assert!(matches!(&body[0], Stmt::ForEach { var, .. } if var == "cell"));
    }
    #[test]
    fn test_collection_construction_methods_and_iteration_parse() {
        let body = parse_body(concat!(
            "Sub MySub()\n",
            "    Dim items As New Collection\n",
            "    items.Add \"alpha\", \"first\"\n",
            "    items.Add Item:=\"zero\", Before:=1\n",
            "    x = items.Item(\"first\")\n",
            "    y = items(1)\n",
            "    items.Remove Index:=\"first\"\n",
            "    For Each item In items\n",
            "        y = item\n",
            "    Next item\n",
            "End Sub\n",
        ));
        assert!(matches!(
            &body[0],
            Stmt::DimObjectNew {
                var,
                type_name,
                value: ObjectExpr::NewCollection
            } if var == "items" && type_name == "collection"
        ));
        assert!(matches!(
            &body[1],
            Stmt::CollectionAdd {
                target: CollectionTarget::Variable(collection),
                key: Some(_),
                ..
            } if collection == "items"
        ));
        assert!(matches!(
            &body[2],
            Stmt::CollectionAdd {
                target: CollectionTarget::Variable(collection),
                before: Some(_),
                ..
            } if collection == "items"
        ));
        assert!(matches!(
            &body[3],
            Stmt::Assignment {
                value: Expr::CollectionItem {
                    target: CollectionTarget::Variable(collection),
                    ..
                },
                ..
            } if collection == "items"
        ));
        assert!(matches!(
            &body[4],
            Stmt::Assignment {
                value: Expr::FuncCall { name, .. },
                ..
            } if name == "items"
        ));
        assert!(matches!(
            &body[5],
            Stmt::CollectionRemove {
                target: CollectionTarget::Variable(collection),
                ..
            } if collection == "items"
        ));
        assert!(matches!(
            &body[6],
            Stmt::ForEach {
                source: ForEachSource::ObjectVar(collection),
                ..
            } if collection == "items"
        ));
    }
    #[test]
    fn test_collection_object_item_and_with_members_parse() {
        let body = parse_body(concat!(
            "Sub MySub()\n",
            "    Set fromExplicit = items.Item(1)\n",
            "    Set fromDefault = items(\"key\")\n",
            "    With items\n",
            "        .Add fromExplicit, \"object\"\n",
            "        n = .Count\n",
            "        v = .Item(1)\n",
            "        Set fromWith = .Item(\"object\")\n",
            "        .Remove 1\n",
            "    End With\n",
            "End Sub\n",
        ));
        assert!(matches!(
            &body[0],
            Stmt::Set {
                value: ObjectExpr::CollectionItem {
                    target: CollectionTarget::Variable(name),
                    ..
                },
                ..
            } if name == "items"
        ));
        assert!(matches!(
            &body[1],
            Stmt::Set {
                value: ObjectExpr::CollectionItem {
                    target: CollectionTarget::Variable(name),
                    ..
                },
                ..
            } if name == "items"
        ));
        let Stmt::With {
            body: with_body, ..
        } = &body[2]
        else {
            panic!("expected With statement");
        };
        assert!(matches!(
            &with_body[0].stmt,
            Stmt::CollectionAdd {
                target: CollectionTarget::CurrentWith,
                ..
            }
        ));
        assert!(matches!(
            &with_body[1].stmt,
            Stmt::Assignment {
                value: Expr::WithDot(fields),
                ..
            } if fields == &["count"]
        ));
        assert!(matches!(
            &with_body[2].stmt,
            Stmt::Assignment {
                value: Expr::CollectionItem {
                    target: CollectionTarget::CurrentWith,
                    ..
                },
                ..
            }
        ));
        assert!(matches!(
            &with_body[3].stmt,
            Stmt::Set {
                value: ObjectExpr::CollectionItem {
                    target: CollectionTarget::CurrentWith,
                    ..
                },
                ..
            }
        ));
        assert!(matches!(
            &with_body[4].stmt,
            Stmt::CollectionRemove {
                target: CollectionTarget::CurrentWith,
                ..
            }
        ));
    }
    #[test]
    fn test_collection_object_item_can_be_a_direct_with_target() {
        let body = parse_body(concat!(
            "Sub MySub()\n",
            "    With parent.Item(1)\n",
            "        n = .Count\n",
            "    End With\n",
            "End Sub\n",
        ));
        assert!(matches!(
            &body[0],
            Stmt::With {
                target: WithTarget::Object(ObjectExpr::CollectionItem {
                    target: CollectionTarget::Variable(name),
                    ..
                }),
                ..
            } if name == "parent"
        ));
    }

    #[test]
    fn call_collection_add_and_remove_parse_to_collection_statements() {
        let body = parse_body(concat!(
            "Sub MySub()\n",
            "    Call items.Add(1, \"one\")\n",
            "    Call items.Remove(\"one\")\n",
            "End Sub\n",
        ));
        assert!(matches!(
            &body[0],
            Stmt::CollectionAdd {
                target: CollectionTarget::Variable(name),
                key: Some(_),
                ..
            } if name == "items"
        ));
        assert!(matches!(
            &body[1],
            Stmt::CollectionRemove {
                target: CollectionTarget::Variable(name),
                ..
            } if name == "items"
        ));
    }

    #[test]
    fn exported_class_module_captures_fields_and_methods() {
        let program = parse(concat!(
            "VERSION 1.0 CLASS\n",
            "BEGIN\n",
            "  MultiUse = -1\n",
            "END\n",
            "Attribute VB_Name = \"Counter\"\n",
            "Private total As Long\n",
            "Public Sub Add(value)\n",
            "    total = total + value\n",
            "End Sub\n",
            "Public Function Current()\n",
            "    Current = total\n",
            "End Function\n",
        ))
        .unwrap();
        assert!(program.is_class_module);
        assert_eq!(program.module_name.as_deref(), Some("Counter"));
        assert_eq!(
            program.class_fields,
            vec![ClassFieldDef {
                name: "total".to_string(),
                type_name: Some("long".to_string()),
                access: AccessModifier::Private,
                array_dims: vec![],
                is_array: false,
            }]
        );
        assert_eq!(program.subs[0].name, "add");
        assert_eq!(program.funcs[0].name, "current");
        assert!(program.module_diagnostics.is_empty());
    }

    #[test]
    fn class_method_statement_and_expression_calls_parse() {
        let body = parse_body(concat!(
            "Sub MySub()\n",
            "    Call item.Increment(2)\n",
            "    Call item.Reset\n",
            "    value = item.Current()\n",
            "    With item\n",
            "        .Increment 3\n",
            "        inside = .Current()\n",
            "    End With\n",
            "End Sub\n",
        ));
        assert!(matches!(&body[0], Stmt::ObjectMethodCall { method, .. } if method == "increment"));
        assert!(
            matches!(&body[1], Stmt::ObjectMethodCall { method, args, .. } if method == "reset" && args.is_empty())
        );
        assert!(
            matches!(&body[2], Stmt::Assignment { value: Expr::ObjectMethodCall { method, .. }, .. } if method == "current")
        );
        let Stmt::With { body, .. } = &body[3] else {
            panic!("expected With");
        };
        assert!(
            matches!(&body[0].stmt, Stmt::ObjectMethodCall { method, .. } if method == "increment")
        );
        assert!(
            matches!(&body[1].stmt, Stmt::Assignment { value: Expr::ObjectMethodCall { method, .. }, .. } if method == "current")
        );
    }
    #[test]
    fn test_call_stmt() {
        let body = parse_body("Sub MySub()\n    Call MySub2(1, 2)\nEnd Sub\n");
        assert!(
            matches!(&body[0], Stmt::CallSub { name, args } if name == "mysub2" && args.len() == 2)
        );
    }
    #[test]
    fn test_call_stmt_no_parens_zero_args() {
        // `Call Name` (no parens) is valid VBA for a zero-argument call —
        // the parens in `Call name [(argumentlist)]` are optional.
        let body = parse_body("Sub MySub()\n    Call MySub2\nEnd Sub\n");
        assert!(
            matches!(&body[0], Stmt::CallSub { name, args } if name == "mysub2" && args.is_empty())
        );
    }
    #[test]
    fn test_call_stmt_no_parens_followed_by_another_statement() {
        // A parenless `Call` must still correctly hand off statement
        // termination to the caller — regression guard against consuming
        // too much (or too little) of the line.
        let body = parse_body("Sub MySub()\n    Call MySub2\n    x = 1\nEnd Sub\n");
        assert!(
            matches!(&body[0], Stmt::CallSub { name, args } if name == "mysub2" && args.is_empty())
        );
        assert!(matches!(&body[1], Stmt::Assignment { var, .. } if var == "x"));
    }
    #[test]
    fn test_func_def_parsed() {
        let prog = parse("Function Add(a, b)\n    Add = a + b\nEnd Function\n").unwrap();
        assert_eq!(prog.funcs.len(), 1);
        assert_eq!(prog.funcs[0].name, "add");
        assert_eq!(prog.funcs[0].params, vec!["a", "b"]);
    }
    #[test]
    fn test_sub_with_params() {
        let prog = parse("Sub Fill(startRow As Long, endRow As Long)\n    a = startRow\nEnd Sub\n")
            .unwrap();
        assert_eq!(prog.subs[0].params, vec!["startrow", "endrow"]);
    }

    #[test]
    fn byval_and_byref_param_modifiers_are_preserved_as_metadata() {
        // Regression: the parser used to discard the passing mode entirely.
        // The VM still uses the legacy value-binding path until V1 alias
        // binding lands, but the AST now retains enough information to avoid
        // silently losing the VBA declaration's meaning.
        let prog =
            parse("Sub Foo(ByVal x As Integer, ByRef y As String)\n    a = x\nEnd Sub\n").unwrap();
        assert_eq!(prog.subs[0].params, vec!["x", "y"]);
        assert_eq!(
            prog.subs[0].param_modes,
            vec![ParamMode::ByVal, ParamMode::ByRef]
        );
    }

    #[test]
    fn optional_parameter_preserves_its_default_expression() {
        let prog = parse("Sub Foo(Optional x As Integer = 3)\n    a = x\nEnd Sub\n").unwrap();
        assert!(matches!(
            prog.subs[0].param_modes[0],
            ParamMode::OptionalByRef(Some(Expr::Integer(3)))
        ));
    }

    #[test]
    fn paramarray_parameter_is_retained_as_a_variable_arity_marker() {
        let prog = parse("Sub Foo(ParamArray items())\n    a = 1\nEnd Sub\n").unwrap();
        assert!(matches!(prog.subs[0].param_modes[0], ParamMode::ParamArray));
    }

    #[test]
    fn named_procedure_arguments_are_kept_in_the_call_ast() {
        let prog = parse(
            "Sub Foo(first As Integer, second As Integer)\n    a = first + second\nEnd Sub\nSub Main()\n    Call Foo(second:=2, first:=1)\nEnd Sub\n",
        )
        .unwrap();
        assert!(matches!(
            prog.subs[1].body[0].stmt,
            Stmt::CallSub { ref args, .. }
                if matches!(&args[0], Expr::NamedArg { name, .. } if name == "second")
        ));
    }

    // ── Module-level declarations and access modifiers ─────────────────────────

    #[test]
    fn test_option_explicit_ignored() {
        let prog = parse("Option Explicit\nSub MySub()\n    a = 1\nEnd Sub\n").unwrap();
        assert_eq!(prog.subs[0].name, "mysub");
        assert!(prog.option_explicit);
    }

    #[test]
    fn test_option_base_is_captured_and_does_not_disrupt_parsing() {
        let prog =
            parse("Option Base 1\nOption Explicit\nSub MySub()\n    a = 1\nEnd Sub\n").unwrap();
        assert_eq!(prog.subs.len(), 1);
        assert_eq!(prog.option_base, 1);
    }

    #[test]
    fn test_option_base_defaults_to_zero_when_absent() {
        let prog = parse("Sub MySub()\n    a = 1\nEnd Sub\n").unwrap();
        assert_eq!(prog.option_base, 0);
        assert!(!prog.option_explicit);
        assert_eq!(prog.option_compare, OptionCompare::Legacy);
    }

    #[test]
    fn test_option_compare_is_captured() {
        let binary = parse("Option Compare Binary\nSub MySub()\nEnd Sub\n").unwrap();
        assert_eq!(binary.option_compare, OptionCompare::Binary);
        let text = parse("Option Compare Text\nSub MySub()\nEnd Sub\n").unwrap();
        assert_eq!(text.option_compare, OptionCompare::Text);
    }

    #[test]
    fn standard_module_variables_are_separate_from_class_fields() {
        let program =
            parse("Private counter As Long\nSub Main()\n    counter = counter + 1\nEnd Sub\n")
                .unwrap();
        assert_eq!(program.module_variables.len(), 1);
        assert_eq!(program.module_variables[0].name, "counter");
        assert!(program.class_fields.is_empty());
    }

    #[test]
    fn standard_module_array_dimensions_are_preserved() {
        let program = parse("Private values(1 To 3, 2) As Long\nSub Main()\nEnd Sub\n").unwrap();
        assert_eq!(program.module_variables.len(), 1);
        assert_eq!(program.module_variables[0].array_dims.len(), 2);
        assert!(program.module_variables[0].is_array);
    }

    #[test]
    fn test_public_sub() {
        let prog = parse("Public Sub MySub()\n    a = 1\nEnd Sub\n").unwrap();
        assert_eq!(prog.subs[0].name, "mysub");
        assert_eq!(prog.subs[0].body.len(), 1);
    }

    #[test]
    fn test_private_sub() {
        let prog = parse("Private Sub MySub()\n    a = 1\nEnd Sub\n").unwrap();
        assert_eq!(prog.subs[0].name, "mysub");
    }

    #[test]
    fn test_public_function() {
        let prog = parse("Public Function Add(a, b)\n    Add = a + b\nEnd Function\n").unwrap();
        assert_eq!(prog.funcs[0].name, "add");
    }

    #[test]
    fn test_private_function() {
        let prog = parse("Private Function Sq(x)\n    Sq = x * x\nEnd Function\n").unwrap();
        assert_eq!(prog.funcs[0].name, "sq");
    }

    #[test]
    fn test_module_level_dim_ignored() {
        // Module-level Dim (outside Sub) is skipped
        let prog =
            parse("Option Explicit\nDim counter As Long\nSub MySub()\n    counter = 1\nEnd Sub\n")
                .unwrap();
        assert_eq!(prog.subs[0].name, "mysub");
    }

    #[test]
    fn test_module_level_const_with_modifier_is_parsed() {
        let prog =
            parse("Public Const MAX_RETRIES = 5\nSub MySub()\n    a = 1\nEnd Sub\n").unwrap();
        assert!(prog.module_diagnostics.is_empty());
        assert_eq!(prog.module_constants.len(), 1);
        assert_eq!(prog.module_constants[0].name, "max_retries");
    }

    #[test]
    fn test_module_level_bare_const_is_parsed() {
        let prog = parse("Const MAX_RETRIES = 5\nSub MySub()\n    a = 1\nEnd Sub\n").unwrap();
        assert!(prog.module_diagnostics.is_empty());
        assert_eq!(prog.module_constants.len(), 1);
    }

    #[test]
    fn test_module_level_unrecognized_line_is_flagged() {
        let prog =
            parse("Declare Function Foo Lib \"x.dll\" ()\nSub MySub()\n    a = 1\nEnd Sub\n")
                .unwrap();
        assert_eq!(prog.module_diagnostics.len(), 1);
        assert_eq!(
            prog.module_diagnostics[0].0,
            "Module-level statement starting with 'declare' is not recognized and was skipped"
        );
    }

    #[test]
    fn test_module_level_plain_public_declaration_is_not_flagged() {
        // Group A parity with the Sub-level case: no separate module scope
        // exists (`Vm::variables` is one flat namespace), so a plain
        // declaration with no value is a harmless no-op, not a gap.
        let prog = parse("Public x As Long\nSub MySub()\n    x = 1\nEnd Sub\n").unwrap();
        assert!(prog.module_diagnostics.is_empty());
    }

    #[test]
    fn test_module_level_bare_dim_is_not_flagged() {
        let prog = parse("Dim counter As Long\nSub MySub()\n    counter = 1\nEnd Sub\n").unwrap();
        assert!(prog.module_diagnostics.is_empty());
    }

    #[test]
    fn test_attribute_ignored() {
        let prog =
            parse("Attribute VB_Name = \"Module1\"\nSub MySub()\n    a = 1\nEnd Sub\n").unwrap();
        assert_eq!(prog.subs.len(), 1);
    }

    #[test]
    fn test_vb_name_attribute_is_captured_as_module_name() {
        let prog =
            parse("Attribute VB_Name = \"Module1\"\nSub MySub()\n    a = 1\nEnd Sub\n").unwrap();
        assert_eq!(prog.module_name, Some("Module1".to_string()));
    }

    #[test]
    fn test_module_name_is_none_without_vb_name_attribute() {
        let prog = parse("Sub MySub()\n    a = 1\nEnd Sub\n").unwrap();
        assert_eq!(prog.module_name, None);
    }

    #[test]
    fn test_other_attribute_lines_still_ignored_alongside_vb_name() {
        let prog = parse(
            "Attribute VB_Name = \"Module1\"\nAttribute VB_GlobalNameSpace = False\nSub MySub()\n    a = 1\nEnd Sub\n",
        )
        .unwrap();
        assert_eq!(prog.module_name, Some("Module1".to_string()));
        assert_eq!(prog.subs.len(), 1);
    }

    // ── Debug.Print and statement-level modifiers ─────────────────────────────

    #[test]
    fn test_debug_print_is_retained() {
        let body = parse_body("Sub MySub()\n    Debug.Print \"hello\"\n    a = 1\nEnd Sub\n");
        assert_eq!(body.len(), 2);
        assert_eq!(
            body[0],
            Stmt::DebugPrint {
                values: vec![Expr::Str("hello".into())]
            }
        );
        assert_eq!(
            body[1],
            Stmt::Assignment {
                var: "a".into(),
                value: Expr::Integer(1)
            }
        );
    }

    #[test]
    fn test_debug_assert_is_retained_for_host_policy() {
        let body = parse_body("Sub MySub()\n    Debug.Assert x > 0\n    a = 1\nEnd Sub\n");
        assert!(matches!(body[0], Stmt::DebugAssert { .. }));
        assert_eq!(
            body[1],
            Stmt::Assignment {
                var: "a".into(),
                value: Expr::Integer(1)
            }
        );
    }

    // ── Stmt::Unsupported: unrecognized constructs preserve *why*, distinct
    // from Stmt::Dim's intentional no-op (see test_static_dim_inside_sub and
    // test_dim_is_noop below, which are untouched by this) ──────────────────

    #[test]
    fn test_unknown_debug_member_reason_is_specific() {
        let body = parse_body("Sub MySub()\n    Debug.Trace x > 0\nEnd Sub\n");
        assert_eq!(
            body[0],
            Stmt::Unsupported {
                reason: "unknown Debug member".into()
            }
        );
    }

    #[test]
    fn test_entirerow_unknown_method_reason() {
        let body = parse_body("Sub MySub()\n    Range(\"A1\").EntireRow.Foo\nEnd Sub\n");
        assert_eq!(
            body[0],
            Stmt::Unsupported {
                reason: "EntireRow/EntireColumn.foo is not implemented".into()
            }
        );
    }

    #[test]
    fn test_range_unknown_property_reason() {
        let body = parse_body("Sub MySub()\n    Range(\"A1\").Foo = True\nEnd Sub\n");
        assert_eq!(
            body[0],
            Stmt::Unsupported {
                reason: "Range property/method 'foo' is not implemented".into()
            }
        );
    }

    #[test]
    fn test_sheets_unknown_method_reason() {
        let body = parse_body("Sub MySub()\n    Sheets.Foo\nEnd Sub\n");
        assert_eq!(
            body[0],
            Stmt::Unsupported {
                reason: "Sheets.foo is not implemented".into()
            }
        );
    }

    #[test]
    fn test_sheets_indexed_unknown_method_reason() {
        let body = parse_body("Sub MySub()\n    Sheets(\"Sheet1\").Foo\nEnd Sub\n");
        assert_eq!(
            body[0],
            Stmt::Unsupported {
                reason: "Sheets(...).foo is not implemented".into()
            }
        );
    }

    #[test]
    fn test_array_field_read_without_assignment_reason() {
        let body = parse_body("Sub MySub()\n    arr(0).Name\nEnd Sub\n");
        assert_eq!(
            body[0],
            Stmt::Unsupported {
                reason: "'arr(...).name' read without assignment has no effect".into()
            }
        );
    }

    #[test]
    fn test_record_field_read_without_assignment_reason() {
        let body = parse_body("Sub MySub()\n    p.Refresh\n    p.a.b\nEnd Sub\n");
        assert_eq!(
            body[0],
            Stmt::ObjectMethodCall {
                target: ObjectTarget::Variable("p".into()),
                method: "refresh".into(),
                args: vec![],
            }
        );
        assert_eq!(
            body[1],
            Stmt::Unsupported {
                reason: "'p.a.b' read without assignment has no effect".into()
            }
        );
    }

    #[test]
    fn test_bare_ident_statement_reason() {
        let body = parse_body(
            "Sub MySub()\n    Foo\n    Fill 1, , \"x\", n:=2\n    Open \"f\" For Input As #1\nEnd Sub\n",
        );
        assert_eq!(
            body[0],
            Stmt::BareCall {
                name: "foo".into(),
                args: vec![]
            }
        );
        assert_eq!(
            body[1],
            Stmt::BareCall {
                name: "fill".into(),
                args: vec![
                    Expr::Integer(1),
                    Expr::OmittedArg,
                    Expr::Str("x".into()),
                    Expr::NamedArg {
                        name: "n".into(),
                        value: Box::new(Expr::Integer(2)),
                    },
                ]
            }
        );
        // A statement whose arguments are not an expression list keeps the
        // skip-and-report behavior.
        assert!(matches!(body[2], Stmt::Unsupported { .. }), "{:?}", body[2]);
        assert_eq!(
            bare_statement_reason("foo"),
            "'foo' as a bare statement (no Call keyword or parentheses) is not supported and was skipped"
        );
    }

    #[test]
    fn call_arguments_may_omit_positional_slots() {
        let body = parse_body("Sub MySub()\n    Call F(1, , 3, )\n    x = G(, 2)\nEnd Sub\n");
        assert_eq!(
            body[0],
            Stmt::CallSub {
                name: "f".into(),
                args: vec![
                    Expr::Integer(1),
                    Expr::OmittedArg,
                    Expr::Integer(3),
                    Expr::OmittedArg
                ]
            }
        );
        assert!(matches!(
            &body[1],
            Stmt::Assignment { value: Expr::FuncCall { args, .. }, .. }
                if args == &vec![Expr::OmittedArg, Expr::Integer(2)]
        ));
    }

    #[test]
    fn for_each_accepts_an_expression_source() {
        let body = parse_body(
            "Sub MySub()\n    For Each v In Array(1, 2)\n    Next v\n    For Each p In Split(s, \",\")\n    Next\nEnd Sub\n",
        );
        assert!(matches!(
            &body[0],
            Stmt::ForEach { source: ForEachSource::Expr(Expr::FuncCall { name, .. }), .. } if name == "array"
        ));
        assert!(matches!(
            &body[1],
            Stmt::ForEach { source: ForEachSource::Expr(Expr::FuncCall { name, .. }), .. } if name == "split"
        ));
    }

    #[test]
    fn test_static_dim_inside_sub() {
        let body =
            parse_body("Sub MySub()\n    Static counter As Long\n    counter = 1\nEnd Sub\n");
        assert_eq!(
            body[0],
            Stmt::StaticDecl {
                declaration: Box::new(Stmt::DimBare {
                    var: "counter".into()
                })
            }
        );
        assert_eq!(
            body[1],
            Stmt::Assignment {
                var: "counter".into(),
                value: Expr::Integer(1)
            }
        );
    }

    #[test]
    fn test_mixed_module_preamble() {
        // Real-world VBA module preamble
        let code = concat!(
            "Option Explicit\n",
            "Option Base 1\n",
            "Attribute VB_Name = \"DataModule\"\n",
            "Private counter As Long\n",
            "\n",
            "Public Sub ProcessData()\n",
            "    counter = 0\n",
            "End Sub\n",
            "\n",
            "Private Function Helper(x)\n",
            "    Debug.Print \"helper called\"\n",
            "    Helper = x * 2\n",
            "End Function\n",
        );
        let prog = parse(code).unwrap();
        assert_eq!(prog.subs.len(), 1);
        assert_eq!(prog.subs[0].name, "processdata");
        assert_eq!(prog.funcs.len(), 1);
        assert_eq!(prog.funcs[0].name, "helper");
    }

    // ── On Error GoTo / labels / GoTo ─────────────────────────────────────────

    #[test]
    fn test_on_error_goto_label() {
        let body = parse_body(
            "Sub MySub()\n    On Error GoTo ErrH\n    a = 1\nErrH:\n    b = 2\nEnd Sub\n",
        );
        assert_eq!(body[0], Stmt::OnErrorGoTo("errh".into()));
        assert_eq!(
            body[1],
            Stmt::Assignment {
                var: "a".into(),
                value: Expr::Integer(1)
            }
        );
        assert_eq!(body[2], Stmt::Label("errh".into()));
        assert_eq!(
            body[3],
            Stmt::Assignment {
                var: "b".into(),
                value: Expr::Integer(2)
            }
        );
    }

    #[test]
    fn test_on_error_goto_zero() {
        let body = parse_body("Sub MySub()\n    On Error GoTo 0\n    a = 1\nEnd Sub\n");
        assert_eq!(body[0], Stmt::OnError { resume_next: false });
    }

    #[test]
    fn err_clear_parses() {
        let body = parse_body("Sub MySub()\n    Err.Clear\nEnd Sub\n");
        assert_eq!(body, vec![Stmt::ErrClear]);
    }

    #[test]
    fn err_raise_number_only_parses() {
        let body = parse_body("Sub MySub()\n    Err.Raise 5\nEnd Sub\n");
        assert_eq!(
            body,
            vec![Stmt::ErrRaise {
                number: Expr::Integer(5),
                source: None,
                description: None,
                help_file: None,
                help_context: None,
            }]
        );
    }

    #[test]
    fn err_raise_skips_source_with_a_bare_comma() {
        let body = parse_body("Sub MySub()\n    Err.Raise 513, , \"custom text\"\nEnd Sub\n");
        assert_eq!(
            body,
            vec![Stmt::ErrRaise {
                number: Expr::Integer(513),
                source: None,
                description: Some(Expr::Str("custom text".into())),
                help_file: None,
                help_context: None,
            }]
        );
    }

    #[test]
    fn err_raise_with_source_and_description_parses() {
        let body =
            parse_body("Sub MySub()\n    Err.Raise 513, \"MySource\", \"custom text\"\nEnd Sub\n");
        assert_eq!(
            body,
            vec![Stmt::ErrRaise {
                number: Expr::Integer(513),
                source: Some(Expr::Str("MySource".into())),
                description: Some(Expr::Str("custom text".into())),
                help_file: None,
                help_context: None,
            }]
        );
    }

    #[test]
    fn err_raise_with_all_five_positional_arguments_parses() {
        let body = parse_body(
            "Sub MySub()\n    Err.Raise 513, \"MySource\", \"custom text\", \"help.chm\", 100\nEnd Sub\n",
        );
        assert_eq!(
            body,
            vec![Stmt::ErrRaise {
                number: Expr::Integer(513),
                source: Some(Expr::Str("MySource".into())),
                description: Some(Expr::Str("custom text".into())),
                help_file: Some(Expr::Str("help.chm".into())),
                help_context: Some(Expr::Integer(100)),
            }]
        );
    }

    #[test]
    fn err_raise_skips_help_file_with_a_bare_comma() {
        let body = parse_body(
            "Sub MySub()\n    Err.Raise 513, \"MySource\", \"custom text\", , 100\nEnd Sub\n",
        );
        assert_eq!(
            body,
            vec![Stmt::ErrRaise {
                number: Expr::Integer(513),
                source: Some(Expr::Str("MySource".into())),
                description: Some(Expr::Str("custom text".into())),
                help_file: None,
                help_context: Some(Expr::Integer(100)),
            }]
        );
    }

    #[test]
    fn err_source_help_file_help_context_parse_as_expressions() {
        let body = parse_body(concat!(
            "Sub MySub()\n",
            "    s = Err.Source\n",
            "    h = Err.HelpFile\n",
            "    c = Err.HelpContext\n",
            "End Sub\n",
        ));
        assert_eq!(
            body,
            vec![
                Stmt::Assignment {
                    var: "s".into(),
                    value: Expr::ErrSource
                },
                Stmt::Assignment {
                    var: "h".into(),
                    value: Expr::ErrHelpFile
                },
                Stmt::Assignment {
                    var: "c".into(),
                    value: Expr::ErrHelpContext
                },
            ]
        );
    }

    #[test]
    fn err_number_and_description_parse_as_expressions() {
        let body =
            parse_body("Sub MySub()\n    n = Err.Number\n    d = Err.Description\nEnd Sub\n");
        assert_eq!(
            body,
            vec![
                Stmt::Assignment {
                    var: "n".into(),
                    value: Expr::ErrNumber
                },
                Stmt::Assignment {
                    var: "d".into(),
                    value: Expr::ErrDescription
                },
            ]
        );
    }

    #[test]
    fn a_bare_err_variable_is_unaffected_by_err_object_parsing() {
        // No `.Number`/`.Description`/`.Clear`/`.Raise` suffix — an
        // ordinary variable assignment, same as any other identifier.
        let body = parse_body("Sub MySub()\n    err = 1\nEnd Sub\n");
        assert_eq!(
            body,
            vec![Stmt::Assignment {
                var: "err".into(),
                value: Expr::Integer(1)
            }]
        );
    }

    #[test]
    fn test_goto_stmt() {
        let body = parse_body("Sub MySub()\n    GoTo Done\nDone:\n    a = 1\nEnd Sub\n");
        assert_eq!(body[0], Stmt::GoTo("done".into()));
        assert_eq!(body[1], Stmt::Label("done".into()));
    }

    #[test]
    fn test_resume_next_stmt() {
        let body = parse_body("Sub MySub()\n    Resume Next\nEnd Sub\n");
        assert_eq!(body[0], Stmt::Resume { next: true });
    }

    // ── Multi-module resolution (Milestone B2) ─────────────────────────────

    fn module(name: &str, src: &str) -> (String, Program) {
        (name.to_string(), parse(src).unwrap())
    }

    #[test]
    fn resolve_entrypoint_bare_name_found() {
        let modules = vec![module("module1", "Sub Foo()\n    a = 1\nEnd Sub\n")];
        assert!(matches!(
            resolve_entrypoint(&modules, "Foo"),
            EntrypointResolution::Found(sub) if sub.name == "foo"
        ));
    }

    #[test]
    fn resolve_entrypoint_bare_name_not_found() {
        let modules = vec![module("module1", "Sub Foo()\n    a = 1\nEnd Sub\n")];
        assert!(matches!(
            resolve_entrypoint(&modules, "Bar"),
            EntrypointResolution::NotFound
        ));
    }

    #[test]
    fn resolve_entrypoint_bare_name_across_modules() {
        let modules = vec![
            module("module1", "Sub Foo()\n    a = 1\nEnd Sub\n"),
            module("module2", "Sub Bar()\n    a = 1\nEnd Sub\n"),
        ];
        assert!(matches!(
            resolve_entrypoint(&modules, "Bar"),
            EntrypointResolution::Found(sub) if sub.name == "bar"
        ));
    }

    #[test]
    fn resolve_entrypoint_qualified_found() {
        let modules = vec![
            module("module1", "Sub Foo()\n    a = 1\nEnd Sub\n"),
            module("module2", "Sub Foo()\n    a = 2\nEnd Sub\n"),
        ];
        assert!(matches!(
            resolve_entrypoint(&modules, "Module2.Foo"),
            EntrypointResolution::Found(sub) if sub.name == "foo"
        ));
    }

    #[test]
    fn resolve_entrypoint_qualified_unknown_module() {
        let modules = vec![module("module1", "Sub Foo()\n    a = 1\nEnd Sub\n")];
        assert!(matches!(
            resolve_entrypoint(&modules, "NoSuchModule.Foo"),
            EntrypointResolution::NotFound
        ));
    }

    #[test]
    fn resolve_entrypoint_qualified_unknown_sub_in_known_module() {
        let modules = vec![module("module1", "Sub Foo()\n    a = 1\nEnd Sub\n")];
        assert!(matches!(
            resolve_entrypoint(&modules, "Module1.Bar"),
            EntrypointResolution::NotFound
        ));
    }

    #[test]
    fn no_sub_collisions_across_disjoint_modules() {
        let modules = vec![
            module("module1", "Sub Foo()\n    a = 1\nEnd Sub\n"),
            module("module2", "Sub Bar()\n    a = 1\nEnd Sub\n"),
        ];
        assert!(find_cross_module_sub_collisions(&modules).is_empty());
    }

    #[test]
    fn one_sub_collision_across_two_modules() {
        let modules = vec![
            module("module1", "Sub Foo()\n    a = 1\nEnd Sub\n"),
            module("module2", "Sub Foo()\n    a = 2\nEnd Sub\n"),
        ];
        let collisions = find_cross_module_sub_collisions(&modules);
        assert_eq!(collisions.len(), 1);
        assert_eq!(collisions[0].0, "foo");
        let mut mods = collisions[0].1.clone();
        mods.sort();
        assert_eq!(mods, vec!["module1".to_string(), "module2".to_string()]);
    }

    #[test]
    fn sub_collision_spanning_three_modules() {
        let modules = vec![
            module("module1", "Sub Foo()\n    a = 1\nEnd Sub\n"),
            module("module2", "Sub Foo()\n    a = 2\nEnd Sub\n"),
            module("module3", "Sub Foo()\n    a = 3\nEnd Sub\n"),
        ];
        let collisions = find_cross_module_sub_collisions(&modules);
        assert_eq!(collisions.len(), 1);
        assert_eq!(collisions[0].1.len(), 3);
    }

    #[test]
    fn func_collisions_are_a_separate_namespace_from_subs() {
        // A Sub and a Function sharing a name across modules is not a
        // collision — Subs and Funcs are separate namespaces, as within a
        // single module today.
        let modules = vec![
            module("module1", "Sub Foo()\n    a = 1\nEnd Sub\n"),
            module("module2", "Function Foo()\n    Foo = 1\nEnd Function\n"),
        ];
        assert!(find_cross_module_sub_collisions(&modules).is_empty());
        assert!(find_cross_module_func_collisions(&modules).is_empty());
    }

    #[test]
    fn type_collisions_are_case_insensitive_across_modules() {
        let left = module("left", "Type Point\n    X As Long\nEnd Type\n");
        let right = module("right", "Type point\n    Y As Long\nEnd Type\n");
        let collisions = find_cross_module_type_collisions(&[left, right]);
        assert_eq!(collisions.len(), 1);
        assert_eq!(collisions[0].0, "point");
        let mut modules = collisions[0].1.clone();
        modules.sort();
        assert_eq!(modules, vec!["left".to_string(), "right".to_string()]);
    }

    #[test]
    fn type_collisions_detect_duplicate_declarations_in_one_module() {
        let program =
            parse("Type Point\n    X As Long\nEnd Type\nType point\n    Y As Long\nEnd Type\n")
                .unwrap();
        assert_eq!(find_type_collisions(&program), vec!["point".to_string()]);
    }

    #[test]
    fn one_func_collision_across_two_modules() {
        let modules = vec![
            module("module1", "Function Foo()\n    Foo = 1\nEnd Function\n"),
            module("module2", "Function Foo()\n    Foo = 2\nEnd Function\n"),
        ];
        let collisions = find_cross_module_func_collisions(&modules);
        assert_eq!(collisions.len(), 1);
        assert_eq!(collisions[0].0, "foo");
    }

    // ── Milestone B7c: Set / object references ───────────────────────────────

    #[test]
    fn set_range_literal_parses_to_stmt_set_with_a_range_lit_object_expr() {
        let body = parse_body("Sub MySub()\n    Set rng = Range(\"A1:B2\")\nEnd Sub\n");
        assert_eq!(
            body,
            vec![Stmt::Set {
                var: "rng".into(),
                value: ObjectExpr::RangeLit("A1:B2".into())
            }]
        );
    }

    #[test]
    fn set_from_another_object_variable_parses_to_object_expr_var() {
        let body = parse_body("Sub MySub()\n    Set a = Range(\"A1\")\n    Set b = a\nEnd Sub\n");
        assert_eq!(
            body[1],
            Stmt::Set {
                var: "b".into(),
                value: ObjectExpr::Var("a".into())
            }
        );
    }

    #[test]
    fn set_union_of_two_range_literals_parses_to_object_expr_union() {
        let body = parse_body(
            "Sub MySub()\n    Set u = Union(Range(\"A1:A2\"), Range(\"C1:C2\"))\nEnd Sub\n",
        );
        assert_eq!(
            body,
            vec![Stmt::Set {
                var: "u".into(),
                value: ObjectExpr::Union(vec![
                    ObjectExpr::RangeLit("A1:A2".into()),
                    ObjectExpr::RangeLit("C1:C2".into()),
                ]),
            }]
        );
    }

    #[test]
    fn set_areas_index_parses_to_object_expr_area() {
        let body = parse_body(
            "Sub MySub()\n    Set u = Range(\"A1,C1\")\n    Set a = u.Areas(1)\nEnd Sub\n",
        );
        assert_eq!(
            body[1],
            Stmt::Set {
                var: "a".into(),
                value: ObjectExpr::Area(
                    Box::new(ObjectExpr::Var("u".into())),
                    Box::new(Expr::Integer(1))
                ),
            }
        );
    }

    #[test]
    fn set_specialcells_parses_type_and_optional_value_expressions() {
        let body = parse_body(
            "Sub MySub()\n    Set u = Range(\"A1:A3\")\n    Set v = u.SpecialCells(xlCellTypeConstants, xlNumbers + xlTextValues)\nEnd Sub\n",
        );
        assert_eq!(
            body[1],
            Stmt::Set {
                var: "v".into(),
                value: ObjectExpr::SpecialCells {
                    base: Box::new(ObjectExpr::Var("u".into())),
                    cell_type: Box::new(Expr::Var("xlcelltypeconstants".into())),
                    value: Some(Box::new(Expr::BinOp {
                        lhs: Box::new(Expr::Var("xlnumbers".into())),
                        op: VbaBinOp::Add,
                        rhs: Box::new(Expr::Var("xltextvalues".into())),
                    })),
                },
            }
        );
    }

    #[test]
    fn set_specialcells_accepts_vba_named_arguments() {
        let body = parse_body(
            "Sub MySub()\n    Set u = Range(\"A1:A3\")\n    Set v = u.SpecialCells(Type:=xlCellTypeConstants, Value:=xlTextValues)\nEnd Sub\n",
        );
        assert!(matches!(
            &body[1],
            Stmt::Set {
                value: ObjectExpr::SpecialCells {
                    cell_type,
                    value: Some(value),
                    ..
                },
                ..
            } if **cell_type == Expr::Var("xlcelltypeconstants".into())
                && **value == Expr::Var("xltextvalues".into())
        ));
    }

    #[test]
    fn set_with_an_unrecognized_rhs_degrades_to_unsupported_not_a_parse_error() {
        // `CreateObject(...)` isn't a modeled object expression — this must
        // stay a soft no-op (see `parse_set`'s doc comment), not a hard
        // parse error that would take down an otherwise-parseable module.
        let body = parse_body(
            "Sub MySub()\n    Set d = CreateObject(\"Scripting.FileSystemObject\")\nEnd Sub\n",
        );
        assert!(matches!(body[0], Stmt::Unsupported { .. }), "{:?}", body[0]);

        let body = parse_body("Sub MySub()\n    Set d = GetObject(\"book.xlsx\")\nEnd Sub\n");
        assert!(matches!(body[0], Stmt::Unsupported { .. }), "{:?}", body[0]);
    }

    #[test]
    fn range_object_copy_with_destination_parses_to_range_object_copy() {
        let body = parse_body(
            "Sub MySub()\n    Set rng = Range(\"A1\")\n    rng.Copy Destination:=Range(\"B1\")\nEnd Sub\n",
        );
        assert_eq!(
            body[1],
            Stmt::RangeObjectCopy {
                var: "rng".into(),
                dst: Some("B1".into())
            }
        );
    }

    #[test]
    fn bare_range_object_copy_has_no_destination() {
        let body = parse_body("Sub MySub()\n    Set rng = Range(\"A1\")\n    rng.Copy\nEnd Sub\n");
        assert_eq!(
            body[1],
            Stmt::RangeObjectCopy {
                var: "rng".into(),
                dst: None
            }
        );
    }

    // ── Milestone B7c item 6: ThisWorkbook / ActiveWorkbook / ActiveSheet ────

    #[test]
    fn activesheet_cell_write_parses_to_sheet_cell_write_with_activesheetref() {
        let body = parse_body("Sub MySub()\n    ActiveSheet.Cells(1, 1).Value = 5\nEnd Sub\n");
        assert_eq!(
            body,
            vec![Stmt::SheetCellWrite {
                sheet: Expr::ActiveSheetRef,
                row: Expr::Integer(1),
                col: Expr::Integer(1),
                value: Expr::Integer(5),
            }]
        );
    }

    /// `Worksheets("Data")` with the workbook qualifier kept, so the VM
    /// looks the sheet up in that workbook (another workbook can be active).
    fn qualified_data_sheet(workbook: &str) -> Expr {
        Expr::WorkbookQualifiedSheet {
            workbook: Box::new(Expr::Var(workbook.into())),
            sheet: Box::new(Expr::Str("Data".into())),
        }
    }

    #[test]
    fn thisworkbook_worksheets_cell_write_keeps_the_workbook_qualifier() {
        let body = parse_body(
            "Sub MySub()\n    ThisWorkbook.Worksheets(\"Data\").Cells(1, 1).Value = 5\nEnd Sub\n",
        );
        assert_eq!(
            body,
            vec![Stmt::SheetCellWrite {
                sheet: qualified_data_sheet("thisworkbook"),
                row: Expr::Integer(1),
                col: Expr::Integer(1),
                value: Expr::Integer(5),
            }]
        );
    }

    #[test]
    fn activeworkbook_worksheets_range_read_keeps_the_workbook_qualifier() {
        let body = parse_body(
            "Sub MySub()\n    x = ActiveWorkbook.Worksheets(\"Data\").Range(\"A1\").Value\nEnd Sub\n",
        );
        assert_eq!(
            body,
            vec![Stmt::Assignment {
                var: "x".into(),
                value: Expr::SheetRangeRead {
                    sheet: Box::new(qualified_data_sheet("activeworkbook")),
                    addr: "A1".into(),
                },
            }]
        );
    }

    #[test]
    fn a_bare_activesheet_without_a_dot_is_not_captured_by_the_activesheet_grammar() {
        // `Set ws = ActiveSheet` binds the active Worksheet object.
        let body = parse_body("Sub MySub()\n    Set ws = ActiveSheet\nEnd Sub\n");
        assert_eq!(
            body,
            vec![Stmt::Set {
                var: "ws".into(),
                value: active_sheet_object()
            }]
        );
    }

    // ── Phase 2C items 7/8: object-variable sheet/workbook qualifiers ────────

    #[test]
    fn object_var_range_write_parses_to_range_write_with_objectvarsheet() {
        let body = parse_body("Sub MySub()\n    ws.Range(\"A1\").Value = 5\nEnd Sub\n");
        assert_eq!(
            body,
            vec![Stmt::SheetRangeWrite {
                sheet: Expr::ObjectVarSheet("ws".into()),
                addr: "A1".into(),
                is_formula: false,
                value: Expr::Integer(5),
            }]
        );
    }

    #[test]
    fn object_var_cells_read_parses_to_sheet_cell_read_with_objectvarsheet() {
        let body = parse_body("Sub MySub()\n    x = ws.Cells(1, 1).Value\nEnd Sub\n");
        assert_eq!(
            body,
            vec![Stmt::Assignment {
                var: "x".into(),
                value: Expr::SheetCellRead {
                    sheet: Box::new(Expr::ObjectVarSheet("ws".into())),
                    row: Box::new(Expr::Integer(1)),
                    col: Box::new(Expr::Integer(1)),
                },
            }]
        );
    }

    #[test]
    fn object_var_worksheets_write_keeps_the_workbook_qualifier() {
        let body =
            parse_body("Sub MySub()\n    wb.Worksheets(\"Data\").Cells(1, 1).Value = 5\nEnd Sub\n");
        assert_eq!(
            body,
            vec![Stmt::SheetCellWrite {
                sheet: qualified_data_sheet("wb"),
                row: Expr::Integer(1),
                col: Expr::Integer(1),
                value: Expr::Integer(5),
            }]
        );
    }

    // A prior review round found the `.Worksheets(`/`.Sheets(` branches
    // above missing the immediate-`(` guard their `.Range(`/`.Cells(`
    // siblings already had — without it, any paren-less `<var>.Worksheets`/
    // `<var>.Sheets` (a real, if unmodeled, VBA read — `wb.Worksheets.
    // Count`) or a UDT field literally named "worksheets"/"sheets" would
    // hit a hard `expected LParen` parse error instead of falling through
    // to the pre-existing generic `RecordGet`/`RecordSet` no-op path. These
    // pin the fix; they don't need to assert *what* the fallback parses to,
    // only that it doesn't error, matching this file's existing "confirms
    // the parser doesn't error out on it" precedent just above.
    #[test]
    fn paren_less_worksheets_property_falls_back_instead_of_erroring() {
        let _ = parse("Sub MySub()\n    x = wb.Worksheets.Count\nEnd Sub\n").unwrap();
        let _ = parse("Sub MySub()\n    wb.Sheets.Add\nEnd Sub\n").unwrap();
    }

    #[test]
    fn udt_field_literally_named_sheets_still_round_trips() {
        let body = parse_body("Sub MySub()\n    p.sheets = 5\nEnd Sub\n");
        assert_eq!(
            body,
            vec![Stmt::RecordSet {
                var: "p".into(),
                field: "sheets".into(),
                value: Expr::Integer(5)
            }]
        );
    }

    // ── `:` statement separator ──────────────────────────────────────────
    // Real VBA's multi-statement-per-line form. Handled in the parser (the
    // tokenizer's own `Tok::Colon`), never as a pre-tokenize string rewrite
    // of `:` to a newline — which would corrupt `MsgBox "10:30"`, break the
    // `label:` declaration form, and mangle a single-line `If`'s own
    // Then/Else boundary. Each of those three is pinned below.

    #[test]
    fn colon_separates_two_statements_on_one_line() {
        let body = parse_body("Sub MySub()\n    a = 1: b = 2\nEnd Sub\n");
        assert_eq!(
            body,
            vec![
                Stmt::Assignment {
                    var: "a".into(),
                    value: Expr::Integer(1)
                },
                Stmt::Assignment {
                    var: "b".into(),
                    value: Expr::Integer(2)
                },
            ]
        );
    }

    #[test]
    fn colon_separates_three_statements_on_one_line() {
        let body = parse_body("Sub MySub()\n    a = 1: b = 2: c = 3\nEnd Sub\n");
        assert_eq!(body.len(), 3);
        assert_eq!(
            body[2],
            Stmt::Assignment {
                var: "c".into(),
                value: Expr::Integer(3)
            }
        );
    }

    #[test]
    fn colon_inside_a_string_literal_is_not_a_separator() {
        // The load-bearing case against a naive `:`→newline pre-rewrite.
        let body = parse_body("Sub MySub()\n    MsgBox \"10:30\": a = 1\nEnd Sub\n");
        assert_eq!(
            body,
            vec![
                Stmt::MsgBox {
                    message: Expr::Str("10:30".into())
                },
                Stmt::Assignment {
                    var: "a".into(),
                    value: Expr::Integer(1)
                },
            ]
        );
    }

    #[test]
    fn label_followed_by_a_statement_on_the_same_line() {
        let body = parse_body("Sub MySub()\n    label1: a = 1\nEnd Sub\n");
        assert_eq!(
            body,
            vec![
                Stmt::Label("label1".into()),
                Stmt::Assignment {
                    var: "a".into(),
                    value: Expr::Integer(1)
                },
            ]
        );
    }

    #[test]
    fn a_bare_label_on_its_own_line_still_parses_as_just_a_label() {
        let body = parse_body("Sub MySub()\n    errh:\n    a = 1\nEnd Sub\n");
        assert_eq!(
            body,
            vec![
                Stmt::Label("errh".into()),
                Stmt::Assignment {
                    var: "a".into(),
                    value: Expr::Integer(1)
                },
            ]
        );
    }

    #[test]
    fn single_line_if_then_takes_a_colon_separated_statement_list() {
        // Microsoft's own worked example shape: every colon-separated
        // statement after `Then` belongs to the Then branch.
        let body = parse_body("Sub MySub()\n    If x > 10 Then a = 1: b = 2: c = 3\nEnd Sub\n");
        match &body[0] {
            Stmt::If {
                then_body,
                else_body,
                ..
            } => {
                assert_eq!(then_body.len(), 3);
                assert!(else_body.is_empty());
            }
            other => panic!("expected If, got {:?}", other),
        }
    }

    #[test]
    fn single_line_if_else_takes_everything_after_else_on_the_line() {
        let body = parse_body("Sub MySub()\n    If x Then a = 1 Else b = 2: c = 3\nEnd Sub\n");
        match &body[0] {
            Stmt::If {
                then_body,
                else_body,
                ..
            } => {
                assert_eq!(then_body.len(), 1);
                assert_eq!(else_body.len(), 2);
            }
            other => panic!("expected If, got {:?}", other),
        }
    }

    #[test]
    fn colon_separated_statements_keep_their_own_distinct_spans() {
        // Not collapsed into one span: an error on the second statement must
        // point at the second statement, exactly as a newline-separated one
        // would (`SourceSpan` accuracy is what `--json`'s `location` reports).
        let sub = parse("Sub MySub()\n    a = 1: b = 2\nEnd Sub\n")
            .unwrap()
            .subs
            .into_iter()
            .next()
            .unwrap();
        assert_ne!(sub.body[0].span.start, sub.body[1].span.start);
        // `b` starts after `a = 1: ` on the same line.
        assert!(sub.body[1].span.start > sub.body[0].span.start);
    }

    #[test]
    fn colon_terminates_a_block_construct_header_and_body() {
        let body = parse_body("Sub MySub()\n    For i = 1 To 3: a = i: Next i\nEnd Sub\n");
        match &body[0] {
            Stmt::For { body, .. } => assert_eq!(body.len(), 1),
            other => panic!("expected For, got {:?}", other),
        }
    }

    #[test]
    fn trailing_colon_after_then_still_parses_as_a_block_if() {
        let body = parse_body("Sub MySub()\n    If x Then:\n    a = 1\n    End If\nEnd Sub\n");
        match &body[0] {
            Stmt::If { then_body, .. } => assert_eq!(then_body.len(), 1),
            other => panic!("expected block If, got {:?}", other),
        }
    }

    #[test]
    fn named_argument_colon_equals_is_not_a_statement_separator() {
        // `:=` tokenizes as `Tok::ColonEq`, never `Tok::Colon`.
        let body =
            parse_body("Sub MySub()\n    Range(\"A1\").Copy Destination:=Range(\"B1\")\nEnd Sub\n");
        assert_eq!(body.len(), 1);
    }

    #[test]
    fn integer_literal_wider_than_i64_falls_back_to_float_instead_of_panicking() {
        // Found by fuzz_vba_parser: a decimal literal too large for i64 used to
        // panic in tokenize() via `s.parse().unwrap()` on a `PosOverflow` error —
        // a crash on ordinary (if unusual) source text, not just adversarial
        // bytes.
        let body = parse_body("Sub MySub()\n    a = 99999999999999999999\nEnd Sub\n");
        assert_eq!(
            body,
            vec![Stmt::Assignment {
                var: "a".into(),
                value: Expr::Float(99999999999999999999.0),
            }]
        );
    }

    #[test]
    fn parser_limits_reject_excessive_source_length() {
        let error = parse(&"x".repeat(MAX_VBA_SOURCE_BYTES + 1)).unwrap_err();
        assert!(error.contains("source is too long"));
    }

    #[test]
    fn parser_limits_reject_excessive_identifier_length() {
        let identifier = "a".repeat(MAX_VBA_IDENTIFIER_CHARS + 1);
        let error = parse(&format!("Sub {identifier}()\nEnd Sub\n")).unwrap_err();
        assert!(error.contains("identifier is too long"));
    }

    #[test]
    fn parser_limits_reject_excessive_token_count() {
        let source = format!(
            "Sub X()\n{}\nEnd Sub\n",
            (0..(MAX_VBA_TOKENS / 3 + 1))
                .map(|_| "a = 1")
                .collect::<Vec<_>>()
                .join("\n")
        );
        let error = parse(&source).unwrap_err();
        assert!(error.contains("too many tokens"));
    }

    #[test]
    fn class_properties_types_access_and_implements_are_preserved() {
        let program = parse(concat!(
            "VERSION 1.0 CLASS\n",
            "Attribute VB_Name = \"Holder\"\n",
            "Implements IReadable\n",
            "Private child As Child\n",
            "Public Property Get Item() As Child\n",
            "    Set Item = child\n",
            "End Property\n",
            "Friend Property Set Item(ByVal value As Child)\n",
            "    Set child = value\n",
            "End Property\n",
        ))
        .unwrap();
        assert_eq!(program.implements, vec!["ireadable"]);
        assert_eq!(program.class_fields[0].type_name.as_deref(), Some("child"));
        assert_eq!(program.class_fields[0].access, AccessModifier::Private);
        assert_eq!(program.properties.len(), 2);
        assert_eq!(program.properties[0].kind, PropertyKind::Get);
        assert_eq!(program.properties[0].return_type.as_deref(), Some("child"));
        assert_eq!(program.properties[1].kind, PropertyKind::Set);
        assert_eq!(program.properties[1].access, AccessModifier::Friend);
        assert_eq!(
            program.properties[1].param_types,
            vec![Some("child".to_string())]
        );
    }
}

/// Puts each area of a `Range(...)` address in top-left to bottom-right
/// order, as Excel does: `D2:B1` is `B1:D2`, `3:1` is `1:3`, `C:A` is `A:C`.
/// Anything that isn't a reversed two-corner span is returned unchanged.
pub(crate) fn normalize_range_span(addr: &str) -> String {
    if !addr.contains(':') {
        return addr.to_string();
    }
    let normalize_piece = |piece: &str| -> String {
        let (prefix, cells) = match piece.rsplit_once('!') {
            Some((sheet, cells)) => (format!("{sheet}!"), cells),
            None => (String::new(), piece),
        };
        let Some((a, b)) = cells.split_once(':') else {
            return piece.to_string();
        };
        let (sa, sb) = (a.trim().replace('$', ""), b.trim().replace('$', ""));
        let rebuilt = if let (Some((r1, c1)), Some((r2, c2))) = (
            crate::types::parse_cell_addr(&sa),
            crate::types::parse_cell_addr(&sb),
        ) {
            if r1 <= r2 && c1 <= c2 {
                return piece.to_string();
            }
            format!(
                "{}{}:{}{}",
                col_letters(c1.min(c2)),
                r1.min(r2),
                col_letters(c1.max(c2)),
                r1.max(r2)
            )
        } else if let (Ok(r1), Ok(r2)) = (sa.parse::<u32>(), sb.parse::<u32>()) {
            if r1 <= r2 {
                return piece.to_string();
            }
            format!("{r2}:{r1}")
        } else if !sa.is_empty()
            && !sb.is_empty()
            && sa.len() <= 3
            && sb.len() <= 3
            && sa
                .bytes()
                .chain(sb.bytes())
                .all(|c| c.is_ascii_alphabetic())
        {
            let (ua, ub) = (sa.to_ascii_uppercase(), sb.to_ascii_uppercase());
            let key = |s: &str| (s.len(), s.to_string());
            if key(&ua) <= key(&ub) {
                return piece.to_string();
            }
            format!("{ub}:{ua}")
        } else {
            return piece.to_string();
        };
        format!("{prefix}{rebuilt}")
    };
    addr.split(',')
        .map(normalize_piece)
        .collect::<Vec<_>>()
        .join(",")
}

#[cfg(test)]
mod normalize_range_span_tests {
    use super::normalize_range_span;

    #[test]
    fn reversed_spans_are_put_in_order() {
        assert_eq!(normalize_range_span("D2:B1"), "B1:D2");
        assert_eq!(normalize_range_span("B2:D1"), "B1:D2");
        assert_eq!(normalize_range_span("$D$2:$B$1"), "B1:D2");
        assert_eq!(normalize_range_span("3:1"), "1:3");
        assert_eq!(normalize_range_span("C:A"), "A:C");
        assert_eq!(normalize_range_span("AA:Z"), "Z:AA");
        assert_eq!(normalize_range_span("Data!C3:A1,E2:E1"), "Data!A1:C3,E1:E2");
    }

    #[test]
    fn ordered_or_unparsed_addresses_are_unchanged() {
        for addr in [
            "A1",
            "A1:B2",
            "$A$1:$B$2",
            "1:3",
            "A:C",
            "Z:AA",
            "Sales[Amount]",
            "x:1",
        ] {
            assert_eq!(normalize_range_span(addr), addr);
        }
    }
}
