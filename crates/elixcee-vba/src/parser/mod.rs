pub mod ast;
use crate::a1::column_letters;
pub use ast::*;

mod call_stmt;
mod control;
mod declarations;
mod expr;
mod host_chain;
mod lexer;
mod object;
mod object_expr;
mod range_stmt;
mod sheet_stmt;
mod stmt;
mod with;
use lexer::*;

const MAX_VBA_SOURCE_BYTES: usize = 4 * 1024 * 1024;
const MAX_VBA_IDENTIFIER_CHARS: usize = 1_024;
const MAX_VBA_TOKENS: usize = 1_000_000;
/// Deepest nesting of blocks, parentheses and prefix operators. The parser,
/// the VM and `Drop` all recurse over the AST, so unbounded input would
/// overflow the stack and abort the host process.
const MAX_VBA_NESTING: usize = 64;
/// Most binary operators and chained object members in one statement. Each
/// one makes the AST one level taller.
#[doc(hidden)]
pub const MAX_VBA_OPERATORS: usize = 512;
/// Longest `ElseIf` ladder: each rung is one level of the AST.
#[doc(hidden)]
pub const MAX_VBA_ELSEIFS: usize = 512;
/// Recursive parsing steps allowed per source, plus `MAX_VBA_STEPS_PER_TOKEN`
/// for each token. A failed parse is retried with another grammar, so a
/// syntax error inside nested parentheses costs twice as much per level.
const MAX_VBA_BASE_STEPS: usize = 200_000;
const MAX_VBA_STEPS_PER_TOKEN: usize = 64;

// ── Tokenizer ─────────────────────────────────────────────────────────────────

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
    /// Lowercase names declared `As` a `Type` of this module. Only their
    /// deeper member chains are record paths; elsewhere the same shape is
    /// an object's.
    record_names: std::collections::HashSet<String>,
    /// Current recursion depth (see `MAX_VBA_NESTING`).
    depth: usize,
    /// Operators seen in the current statement (see `MAX_VBA_OPERATORS`).
    operators: usize,
    /// Recursive steps left (see `MAX_VBA_BASE_STEPS`).
    steps_left: usize,
    /// Whether `parse_for_host` asked for host object chains.
    host_mode: bool,
    /// `ElseIf` rungs open in the current ladder.
    elseifs: usize,
    /// Inside `With WorksheetFunction`, where `.Sum(a)` calls a worksheet
    /// function.
    with_worksheet_function: bool,
    /// Set once a limit is hit. Every later step fails at once, so that
    /// backtracking cannot retry its way through the input again.
    too_complex: Option<String>,
    // No With-target state lives here any more. `With` targets used to be
    // resolved by a parse-time textual rewrite (a literal `Range("...")`
    // address or a bare UDT variable name substituted into every statement
    // of the body); they are now resolved once at runtime against the VM's
    // own With stack — see `ast::WithTarget` / `ast::WithMember`.
}

impl Parser {
    fn new(tokens: Vec<Tok>, spans: Vec<(u32, u32)>) -> Self {
        let steps_left = MAX_VBA_BASE_STEPS + tokens.len().saturating_mul(MAX_VBA_STEPS_PER_TOKEN);
        Parser {
            tokens,
            spans,
            pos: 0,
            range_addr_slots: Vec::new(),
            record_names: Default::default(),
            pending_workbook: None,
            depth: 0,
            operators: 0,
            steps_left,
            elseifs: 0,
            with_worksheet_function: false,
            host_mode: false,
            too_complex: None,
        }
    }

    /// Runs one recursive parsing step, refusing to go past the nesting limit.
    fn nested<T>(
        &mut self,
        step: impl FnOnce(&mut Self) -> Result<T, String>,
    ) -> Result<T, String> {
        if let Some(message) = &self.too_complex {
            return Err(message.clone());
        }
        if self.depth >= MAX_VBA_NESTING {
            return Err(self.fail_too_complex(format!(
                "VBA code is nested more than {MAX_VBA_NESTING} levels deep"
            )));
        }
        if self.steps_left == 0 {
            return Err(self.fail_too_complex(
                "VBA code takes too many steps to parse; check for unbalanced parentheses"
                    .to_string(),
            ));
        }
        self.steps_left -= 1;
        self.depth += 1;
        let result = step(self);
        self.depth -= 1;
        match &self.too_complex {
            Some(message) => Err(message.clone()),
            None => result,
        }
    }

    /// Counts one operator or chained member of the current statement.
    fn count_operator(&mut self) -> Result<(), String> {
        self.operators += 1;
        if self.operators > MAX_VBA_OPERATORS {
            return Err(self.fail_too_complex(format!(
                "VBA statement has more than {MAX_VBA_OPERATORS} operators"
            )));
        }
        Ok(())
    }

    fn fail_too_complex(&mut self, message: String) -> String {
        self.too_complex = Some(message.clone());
        message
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
            self.operators = 0;
            if let (Some(s), range_addrs) = self.nested(|p| p.with_addr_slots(Self::parse_stmt))? {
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
#[doc(hidden)]
pub fn range_addr_part(expr: Expr) -> Expr {
    match expr {
        Expr::CellRead { row, col } | Expr::SheetCellRead { row, col, .. } => Expr::FuncCall {
            name: "__cell_address".to_string(),
            args: vec![*row, *col],
        },
        other => other,
    }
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
    parse_in_mode(input, false)
}

/// Experimental: parses a macro that drives a host application's objects
/// (see `vm::host`). Multi-step member chains are accepted, and Excel's
/// objects (`Range`, `Cells`, `ActiveSheet`, ...) are rejected.
#[cfg(feature = "host")]
pub fn parse_for_host(input: &str) -> Result<Program, String> {
    parse_in_mode(input, true).map_err(|e| e.message)
}

fn parse_in_mode(input: &str, host_mode: bool) -> Result<Program, ParseErrorWithSpan> {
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
    if host_mode && let Some((name, span)) = host_chain::excel_object_use(&tokens, &spans) {
        return Err(ParseErrorWithSpan {
            message: format!("'{name}' is not available in a host application"),
            span,
        });
    }
    let mut parser = Parser::new(tokens, spans);
    parser.host_mode = host_mode;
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
mod tests;

/// Puts each area of a `Range(...)` address in top-left to bottom-right
/// order, as Excel does: `D2:B1` is `B1:D2`, `3:1` is `1:3`, `C:A` is `A:C`.
/// Anything that isn't a reversed two-corner span is returned unchanged.
#[doc(hidden)]
pub fn normalize_range_span(addr: &str) -> String {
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
                column_letters(c1.min(c2)),
                r1.min(r2),
                column_letters(c1.max(c2)),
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
mod normalize_range_span_tests;
