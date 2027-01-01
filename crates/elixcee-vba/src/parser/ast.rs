/// A character-offset range into the original source text (not bytes — the
/// hand-written tokenizer already indexes into `Vec<char>`, and column-by-
/// character is what matters for CJK text). Statement-level granularity:
/// see `SpannedStmt`.
#[derive(Debug, Clone, Copy, PartialEq)]
pub struct SourceSpan {
    pub start: u32,
    pub end: u32,
}

/// A statement paired with the span of source text it was parsed from.
/// `PartialEq` ignores nothing — two `SpannedStmt`s are equal only if both
/// the statement and its span match — but existing tests never compare
/// spans directly (see `parse_body` in `src/parser/mod.rs`, which strips
/// them before comparing plain `Stmt`s).
#[derive(Debug, Clone, PartialEq)]
pub struct SpannedStmt {
    pub stmt: Stmt,
    pub span: SourceSpan,
    /// Computed `Range(...)` addresses (and computed `With Worksheets(...)`
    /// keys) that `stmt` itself uses, such as the `"A" & n` in
    /// `Range("A" & n).Value = 1`. `stmt` holds `RANGE_ADDR_SLOT`
    /// placeholders where they go; the VM evaluates these first and runs a
    /// copy of `stmt` with the placeholders filled in. Statements nested in
    /// a block body, and expressions (`Expr::WithRangeAddrs`), keep their
    /// own lists. Empty for almost every statement.
    pub range_addrs: Vec<Expr>,
}

/// Marks a computed `Range(...)` address in an AST address string: the
/// placeholder is this character followed by the slot's index in the
/// enclosing `SpannedStmt::range_addrs`/`Expr::WithRangeAddrs`. A private-use
/// character, so it never collides with a real A1 address or sheet name.
pub const RANGE_ADDR_SLOT: char = '\u{E000}';

#[derive(Debug, Clone, PartialEq)]
pub enum XlDir {
    Up,
    Down,
    Left,
    Right,
}

#[derive(Debug, Clone, PartialEq)]
pub enum XlEndProp {
    Row,
    Column,
}

/// One step of a walk through nested records.
#[derive(Debug, Clone, PartialEq)]
#[non_exhaustive]
pub enum PathStep {
    Field(String),
    Index(Vec<Expr>),
}

#[derive(Debug, Clone, PartialEq)]
#[non_exhaustive]
pub enum Expr {
    Integer(i64),
    Float(f64),
    Str(String),
    Bool(bool),
    Var(String),
    /// A named procedure argument (`name := expression`). This is kept in the
    /// expression list so existing call AST shapes remain compatible; the
    /// VM consumes it only while binding a user-defined Sub/Function.
    NamedArg {
        name: String,
        value: Box<Expr>,
    },
    /// An omitted Optional argument produced while normalizing a named call.
    /// This is an internal call-binding marker, not a VBA expression users
    /// can write. Keeping it distinct from `Empty` preserves `IsMissing`.
    OmittedArg,
    BinOp {
        op: VbaBinOp,
        lhs: Box<Expr>,
        rhs: Box<Expr>,
    },
    UnaryMinus(Box<Expr>),
    UnaryNot(Box<Expr>),
    CellRead {
        row: Box<Expr>,
        col: Box<Expr>,
    },
    FuncCall {
        name: String,
        args: Vec<Expr>,
    },
    RangeRead {
        addr: String,
    },
    RangeOffsetRead {
        addr: String,
        row_off: Box<Expr>,
        col_off: Box<Expr>,
    },
    CellsFind {
        what: Box<Expr>,
        find_row: bool,
        match_case: Option<Box<Expr>>,
    },
    SheetCellRead {
        sheet: Box<Expr>,
        row: Box<Expr>,
        col: Box<Expr>,
    },
    SheetRangeRead {
        sheet: Box<Expr>,
        addr: String,
    },
    /// `Workbooks(workbook).Worksheets(sheet)` / `Workbooks(workbook).Sheets(sheet)`
    /// — wraps a plain sheet key (name or 1-based index) with a workbook
    /// identity to check first. elixcee only ever loads one workbook at a
    /// time (see `Vm::loaded_workbook_name`), so this does not model real
    /// multi-workbook switching — it only lets a mismatched workbook name
    /// be diagnosed (Milestone B6a). Valid wherever a plain sheet `Expr` is
    /// (`SheetCellRead`/`SheetRangeRead`/`SheetCellWrite`/`SheetRangeWrite`/
    /// `SheetsDelete`'s `sheet` field).
    WorkbookQualifiedSheet {
        workbook: Box<Expr>,
        sheet: Box<Expr>,
    },
    RowsCount,
    ColsCount,
    CellsEndProp {
        row: Box<Expr>,
        col: Box<Expr>,
        dir: XlDir,
        prop: XlEndProp,
    },
    /// `ActiveSheet` used as a sheet qualifier (Milestone B7c item 6) —
    /// e.g. `ActiveSheet.Range("A1").Value`. Valid wherever a plain sheet
    /// `Expr` is (see `WorkbookQualifiedSheet`'s doc for the list); resolved
    /// to `Vm.active_sheet` by `resolve_sheet_expr`. `ThisWorkbook`/
    /// `ActiveWorkbook` don't need their own node — elixcee only ever loads
    /// one workbook (see `WorkbookQualifiedSheet`'s doc), so
    /// `ThisWorkbook.Worksheets(x)`/`ActiveWorkbook.Worksheets(x)` parse as
    /// a plain `Worksheets(x)`, the qualifier prefix simply skipped.
    ActiveSheetRef,
    /// A `Set`-assigned object variable used as a sheet qualifier (Phase 2C
    /// items 7/8) — e.g. `ws.Range("A1")` after `Set ws = ActiveSheet`, or
    /// `wb.Worksheets("X")` after `Set wb = ThisWorkbook`. Valid wherever a
    /// plain sheet `Expr` is, same as `ActiveSheetRef`. Holds the lowercase
    /// variable name; resolved against `Vm::object_variables` at *runtime*
    /// by `resolve_sheet_expr` — the parser has no variable-type tracking,
    /// so it can't tell `ws.Range(...)` apart from an ordinary UDT field
    /// access at parse time (see `parse_ident_stmt`'s dispatch order, which
    /// only special-cases `.Range(`/`.Cells(`/`.Worksheets(`/`.Sheets(`
    /// specifically to avoid misreading a genuine `p.range = ...` UDT
    /// field). A name that turns out not to hold an `ObjectRef::Worksheet`
    /// (unset, wrong type, or — for the `.Worksheets(...)`/`.Sheets(...)`
    /// qualifier-skip form — anything at all, since elixcee never checks
    /// that path holds a Workbook either) surfaces as a runtime error, not
    /// a parse error, same as `ObjectRef::Range`'s existing "'x' is
    /// Nothing" precedent.
    ObjectVarSheet(String),
    /// `<var> Is Nothing` — VBA's object-identity test against the null
    /// object reference. Holds the lowercase variable name; resolved against
    /// `Vm::object_variables` at *runtime* (the parser has no variable-type
    /// tracking — same situation `Expr::ObjectVarSheet` already accepts).
    /// Only the `Is Nothing` shape is modeled: a general `a Is b` object-
    /// identity comparison is still unparsed, exactly as before.
    IsNothing(String),
    /// `<collection>.Item(index_or_key)` — the explicit form of the
    /// Collection default member (`collection(index_or_key)`). The parser
    /// cannot know the variable's runtime object type, so the VM validates
    /// that `collection` really holds a Collection reference.
    CollectionItem {
        target: CollectionTarget,
        index: Box<Expr>,
    },
    /// A value-returning method on a class-module instance.
    ObjectMethodCall {
        target: ObjectTarget,
        method: String,
        args: Vec<Expr>,
    },
    /// A bare `.member` *read* inside a `With` body, e.g. the right-hand
    /// side of `.Value = .Value + 1`. Same runtime resolution as
    /// `Stmt::WithDot`, and likewise valid at any nesting depth.
    WithDot(Vec<String>),
    RecordGet {
        var: String,
        field: String,
    }, // p.x
    RecordGetNested {
        var: String,
        fields: Vec<String>,
    }, // p.a.b.c
    /// `f(x)(i)`: an element of the array a call returns.
    ElementAt {
        base: Box<Expr>,
        indices: Vec<Expr>,
    },
    ArrayRecordGet {
        name: String,
        indices: Vec<Expr>,
        field: String,
    }, // arr(i).f
    /// `rec.items(1).v(2)`: a deeper walk through nested records and their
    /// array fields.
    RecordPathGet {
        var: String,
        path: Vec<PathStep>,
    },
    /// `Err.Number` — real VBA's runtime error number of the most recent
    /// error caught by `On Error Resume Next`/`On Error GoTo`, or raised by
    /// `Err.Raise`; 0 if none since the start of this Sub/Function call or
    /// the last `Err.Clear`. See `vm::classify_vba_error_number`.
    ErrNumber,
    /// `Err.Description`, paired with `ErrNumber`.
    ErrDescription,
    /// `Err.Source` — "" unless set by `Err.Raise Number, Source, ...`; this
    /// project doesn't model a VBA project/class name to default it to for
    /// an internally-raised runtime error (same disclosed choice as before
    /// this property existed — see `Stmt::ErrRaise`'s own doc).
    ErrSource,
    /// `Err.HelpFile` — "" unless set by `Err.Raise` with a HelpFile argument.
    ErrHelpFile,
    /// `Err.HelpContext` — 0 unless set by `Err.Raise` with a HelpContext argument.
    ErrHelpContext,
    /// An expression that uses computed `Range(...)` addresses, such as
    /// `Range("A" & n).Value`. `expr` holds `RANGE_ADDR_SLOT` placeholders
    /// where the addresses go; the VM evaluates `addrs` first, then `expr`
    /// with the placeholders filled in.
    WithRangeAddrs {
        addrs: Vec<Expr>,
        expr: Box<Expr>,
    },
    /// A property of an object expression: `Range("A1").Offset(1, 0).Address`,
    /// `ws.Cells(ws.Rows.Count, 1).End(xlUp).Row`, `r.CurrentRegion.Rows.Count`.
    /// An empty `member` reads the object's default value (`.Value` for a
    /// Range). Resolved by `Vm::object_member_value`.
    ObjectRead {
        object: Box<ObjectExpr>,
        member: String,
        args: Vec<Expr>,
    },
}

#[derive(Debug, Clone, PartialEq)]
pub enum VbaBinOp {
    Add,
    Sub,
    Mul,
    Div,
    /// `Mod` — modulus. Result sign follows the dividend (left operand),
    /// same convention as Rust's `%`.
    Mod,
    /// `\` — integer division, truncating toward zero (same convention as
    /// Rust's integer `/`).
    IntDiv,
    /// `^` — exponentiation.
    Pow,
    Eq,
    Ne,
    Lt,
    Le,
    Gt,
    Ge,
    /// `Like` — pattern match (`?`, `*`, `#`, `[list]`, `[!list]`).
    Like,
    Concat,
    And,
    Or,
    Xor,
}

#[derive(Debug, Clone, PartialEq)]
pub enum CalcModeValue {
    Automatic,
    Manual,
}

/// Module-level string comparison mode. `Legacy` preserves elixcee's
/// historical case-insensitive behavior when a module has no declaration;
/// explicit `Option Compare Binary` and `Option Compare Text` select VBA's
/// corresponding comparison rules.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub enum OptionCompare {
    #[default]
    Legacy,
    Binary,
    Text,
}

/// Which dimension a row/column structural edit (`RangeDelete`/`RangeInsert`/
/// `RowColDelete`/`RowColInsert`) shifts along. `EntireRow`/`Rows(...)` -> `Row`;
/// `EntireColumn`/`Columns(...)` -> `Column`. See `Vm`'s `shift_rows`/`shift_cols`.
#[derive(Debug, Clone, Copy, PartialEq)]
pub enum Axis {
    Row,
    Column,
}

/// A reference-typed expression (Milestone B7c) — evaluates to an object
/// reference (currently only `Range`, possibly multi-area), never a plain
/// `Variant`. Kept as its own small AST, separate from `Expr`, matching
/// VBA's own value-vs-object distinction (`Set` vs plain `=`): `Expr`
/// always evaluates to a `Variant` in `Vm::eval_expr`, `ObjectExpr` always
/// evaluates to an `ObjectRef` in `Vm::eval_object_expr`. Only ever appears
/// as `Stmt::Set`'s RHS, or nested inside another `ObjectExpr` (`Union`'s
/// args, `Area`'s target, `SpecialCells`' target) — the parser only
/// ever constructs one when it can fully recognize the shape; an
/// unrecognized `Set <var> = <rhs>` becomes `Stmt::Unsupported` instead of
/// a hard parse error (see `parse_set`), same no-op-on-unknown-construct
/// precedent as `Stmt::Dim`/`Stmt::Unsupported` elsewhere.
#[derive(Debug, Clone, PartialEq)]
pub enum ObjectExpr {
    /// `New Collection`, used by both `Set c = New Collection` and
    /// `Dim c As New Collection`.
    NewCollection,
    /// `New Scripting.Dictionary`, the pure in-memory adapter. External
    /// `CreateObject` remains blocked by the security boundary.
    NewDictionary,
    /// `New <ClassName>` for a class module registered in a multi-module
    /// project. Resolution is deferred to the VM so parsing does not depend
    /// on source-file ordering.
    NewClass(String),
    /// An object-valued item retrieved from a Collection, either through a
    /// named variable (`Set x = c.Item(1)` / `Set x = c(1)`) or the active
    /// With target (`Set x = .Item(1)`).
    CollectionItem {
        target: CollectionTarget,
        index: Box<Expr>,
    },
    /// A multi-dimensional object-array element on the right side of `Set`.
    ObjectArrayItem { name: String, indices: Vec<Expr> },
    /// `Range("A1:B2")` / `Range("A1:A3,C1:C3")` — a literal address,
    /// resolved against the active sheet at `Set`-evaluation time (real
    /// VBA fixes a Range object's parent worksheet at creation, not at
    /// each later `.Value` access — see `Vm::eval_object_expr`).
    RangeLit(String),
    /// An existing object variable, e.g. `Set b = a`. Copying the
    /// underlying `RangeRef` by value already gives real `Set` reference
    /// semantics here — see the doc on `Vm::object_variables`.
    Var(String),
    /// An object-valued class field or Property Get result.
    Member {
        target: ObjectTarget,
        member: String,
    },
    /// An object-returning class method call used on the right side of `Set`.
    MethodCall {
        target: ObjectTarget,
        method: String,
        args: Vec<Expr>,
    },
    /// `Union(range1, range2, ...)` (Milestone B7c item 2).
    Union(Vec<ObjectExpr>),
    /// `<range>.Areas(n)` (Milestone B7c item 3) — 1-based, real VBA
    /// indexing. `n` is a plain VBA expression (evaluated as an Integer).
    Area(Box<ObjectExpr>, Box<Expr>),
    /// `<range>.SpecialCells(Type[, Value])`. `Value` is the optional
    /// `XlSpecialCellsValue` bit mask used by Constants and Formulas.
    /// `Workbooks(name or index)`.
    WorkbooksItem(Box<Expr>),
    /// `Workbooks.Open(FileName, ...)`: only workbooks the host provided.
    WorkbooksOpen(Vec<Expr>),
    SpecialCells {
        base: Box<ObjectExpr>,
        cell_type: Box<Expr>,
        value: Option<Box<Expr>>,
    },
    /// `<range>.Find(What, [After], [LookIn], [LookAt], [SearchOrder],
    /// [SearchDirection], [MatchCase])`, positional or `Name:=`. Evaluates
    /// to the first matching cell, or `Nothing`.
    Find {
        base: Box<ObjectExpr>,
        what: Box<Expr>,
        after: Option<Box<ObjectExpr>>,
        options: FindOptions,
    },
    /// `<range>.FindNext([After])` / `.FindPrevious([After])`: repeats the
    /// last `Find` (its What/LookIn/LookAt/SearchOrder/MatchCase) forward
    /// or backward from `After`.
    FindNext {
        base: Box<ObjectExpr>,
        after: Option<Box<ObjectExpr>>,
        previous: bool,
    },
    /// An object-returning member of a Range or Worksheet: `.Offset(r, c)`,
    /// `.Resize(r, c)`, `.End(dir)`, `.CurrentRegion`, `.EntireRow`,
    /// `.EntireColumn`, `.Cells(r, c)`, `.Range(addr)`, `.Rows(n)`,
    /// `.Columns(n)`, `.UsedRange`, `.MergeArea`, `.Worksheet`/`.Parent`.
    /// See `NAV_MEMBERS`. Resolved by `Vm::object_nav`.
    Nav {
        base: Box<ObjectExpr>,
        member: String,
        args: Vec<Expr>,
    },
    /// `Intersect(range1, range2, ...)`: the cells common to every
    /// argument, or `Nothing`.
    Intersect(Vec<ObjectExpr>),
    /// `Worksheets.Add([Before], [After])`: adds a sheet, activates it and
    /// evaluates to it, so `Worksheets.Add.Name = "X"` and
    /// `Set ws = Worksheets.Add(After:=...)` work.
    SheetsAdd(Vec<Expr>),
}

/// Members that return a Range/Worksheet and may be chained
/// (`Range("A1").Offset(1, 0).Resize(2).Address`).
pub const NAV_MEMBERS: &[&str] = &[
    "offset",
    "resize",
    "end",
    "currentregion",
    "entirerow",
    "entirecolumn",
    "cells",
    "range",
    "rows",
    "columns",
    "usedrange",
    "mergearea",
    "worksheet",
    "parent",
    "listobjects",
    "listrows",
    "listcolumns",
    "databodyrange",
    "headerrowrange",
    "totalsrowrange",
    "validation",
    "formatconditions",
    "autofilter",
    "sort",
    "sortfields",
    "borders",
    "pagesetup",
    "tab",
    "names",
    "hyperlinks",
];

/// Members of [`NAV_MEMBERS`] that always start a navigation chain after an
/// object variable (`lo.ListRows.Add`, `r.Validation.Add ...`).
pub const TABLE_NAV_MEMBERS: &[&str] = &[
    "borders",
    "pagesetup",
    "tab",
    "hyperlinks",
    "validation",
    "formatconditions",
    "listobjects",
    "listrows",
    "listcolumns",
    "databodyrange",
    "headerrowrange",
    "totalsrowrange",
];

/// The optional settings of `Range.Find`. Each is evaluated at run time;
/// `None` means the argument was left out.
#[derive(Debug, Clone, PartialEq, Default)]
pub struct FindOptions {
    pub look_in: Option<Box<Expr>>,
    pub look_at: Option<Box<Expr>>,
    pub search_order: Option<Box<Expr>>,
    pub search_direction: Option<Box<Expr>>,
    pub match_case: Option<Box<Expr>>,
}

/// What a `With` block targets, kept unevaluated so the VM can resolve it
/// **once, at runtime, when the block is entered** — not as the parse-time
/// literal-string rewrite this used to be. That rewrite is why a computed
/// target (`With Cells(r, c)`) couldn't be expressed at all, and why a bare
/// `.member` nested inside another block construct in the body didn't parse.
#[derive(Debug, Clone, PartialEq)]
pub enum WithTarget {
    /// `With Range("A1")`, `With Union(...)`, … — anything `ObjectExpr`
    /// already models. Evaluated by `Vm::eval_object_expr` on block entry.
    Object(ObjectExpr),
    /// `With Cells(r, c)` — a computed single-cell target. Both index
    /// expressions are evaluated exactly once, on block entry.
    Cells(Expr, Expr),
    /// `With <identifier>` — resolved at runtime, since the parser has no
    /// variable-type tracking: the name may hold a `Set`-assigned Range or
    /// Worksheet reference (`Vm::object_variables`) or a UDT record
    /// (`Vm::variables`). Same runtime-resolution precedent as
    /// `Expr::ObjectVarSheet`.
    Var(String),
    /// `With Range("A1").Font` / `With r.Interior`: one formatting group of
    /// a Range (`group` is "font" or "interior"); `.Bold = True` inside sets
    /// `Font.Bold`.
    Format { object: ObjectExpr, group: String },
    /// `With Application` and any other target elixcee doesn't model — the
    /// body still runs, and a bare `.member` inside it is a no-op, matching
    /// the previous behavior for an unrecognized `With` header.
    Unmodeled,
}

/// The member path of a statement that begins with a bare `.` — resolved
/// against the innermost active `With` target at runtime, wherever in the
/// AST it appears (including inside an `If`/`For`/`Do`/`Select Case` nested
/// in the With body).
#[derive(Debug, Clone, PartialEq)]
pub enum WithMember {
    /// `.Value` / `.Formula` / `.a.b.c`
    Fields(Vec<String>),
    /// `.Cells(r, c).Value`
    Cells {
        row: Box<Expr>,
        col: Box<Expr>,
        fields: Vec<String>,
    },
    /// `.Range("A1").Value`
    Range { addr: String, fields: Vec<String> },
}

#[derive(Debug, Clone, PartialEq)]
pub enum CaseMatch {
    Value(Expr),
    Range(Expr, Expr),
    IsOp(VbaBinOp, Expr),
}

/// One dimension of a `Dim`/`ReDim` array declarator: either a bare upper-
/// bound expression (`Dim arr(5)` — the lower bound is `None`, resolved at
/// Dim-time against `Option Base`/the caller's default) or an explicit `lo
/// To hi` pair (`Dim arr(2 To 8)`).
#[derive(Debug, Clone, PartialEq)]
pub struct ArrayDim {
    pub lower: Option<Expr>,
    pub upper: Expr,
}

#[derive(Debug, Clone, PartialEq)]
#[non_exhaustive]
pub enum Stmt {
    /// `RaiseEvent Name(args)` inside a class module.
    RaiseEvent {
        name: String,
        args: Vec<Expr>,
    },
    /// `chain.member(args) = value` on a host application's object.
    HostPropertySet {
        object: ObjectExpr,
        property: String,
        args: Vec<Expr>,
        value: Expr,
    },
    /// `Debug.Print` output, captured by the VM's diagnostic sink.
    DebugPrint {
        values: Vec<Expr>,
    },
    /// `Debug.Assert condition`; execution policy is selected by the host.
    DebugAssert {
        condition: Expr,
    },
    Assignment {
        var: String,
        value: Expr,
    },
    CellWrite {
        row: Expr,
        col: Expr,
        value: Expr,
    },
    SetCalcMode(CalcModeValue),
    SetAppProp {
        prop: String,
        value: Expr,
    },
    RangeWrite {
        addr: String,
        is_formula: bool,
        value: Expr,
    },
    /// `dst` is `None` for a bare `Range(src).Copy` (populates the VM's
    /// clipboard only); `Some(addr)` for `Range(src).Copy
    /// Destination:=Range(addr)` (also writes `addr` immediately).
    RangeCopy {
        src: String,
        dst: Option<String>,
    },
    /// `<var>.Copy` / `<var>.Copy Destination:=Range(addr)` (Milestone
    /// B7c) — the object-variable sibling of `RangeCopy`, for a source
    /// produced by `Set` (a `Range("...")` reference, or a `Union`/
    /// `.Areas(n)`/`.SpecialCells(...)` result). `dst` stays a literal
    /// address, same convention as `RangeCopy.dst` — pasting *into* an
    /// object-variable destination isn't modeled.
    RangeObjectCopy {
        var: String,
        dst: Option<String>,
    },
    /// `Set <var> = <value>` (Milestone B7c item 1) — VBA's object-
    /// assignment statement. Distinct from `Assignment` (plain `=`)
    /// because object variables live in `Vm::object_variables`, a
    /// namespace separate from `Vm::variables`, matching real VBA's own
    /// requirement that object references be assigned via `Set`.
    Set {
        var: String,
        value: ObjectExpr,
    },
    /// `collection.Add item [, key] [, before] [, after]`. Optional
    /// arguments may also use their VBA names (`Key:=`, `Before:=`,
    /// `After:=`). The VM preserves a bare Set-assigned object variable as
    /// an object-valued entry; other expressions evaluate to Variant values.
    CollectionAdd {
        target: CollectionTarget,
        item: Expr,
        key: Option<Expr>,
        before: Option<Expr>,
        after: Option<Expr>,
    },
    /// `collection.Remove index_or_key`.
    CollectionRemove {
        target: CollectionTarget,
        index: Expr,
    },
    /// `Range(dest_addr).Paste` or `PasteSpecial` with optional arguments.
    RangePaste {
        dest_addr: String,
        args: Vec<Expr>,
    },
    /// `Worksheets(sheet).Paste Destination:=Range(dest_addr)` (Milestone
    /// B6b). No `Transpose:=` here, matching real VBA's `Worksheet.Paste`.
    SheetRangePaste {
        sheet: Expr,
        dest_addr: String,
    },
    /// `Sheets(sheet).Protect` (`protect: true`) / `.Unprotect`
    /// (`protect: false`) (Milestone B6c) — one variant with a bool flag,
    /// same convention as `Stmt::OnError { resume_next: bool }`.
    /// `ui_only` is `.Protect UserInterfaceOnly:=<expr>` — when truthy,
    /// real Excel blocks manual UI edits but *not* macro writes, so the VM
    /// must not add the sheet to `protected_sheets` in that case.
    SheetProtection {
        sheet: Expr,
        protect: bool,
        ui_only: Option<Expr>,
    },
    RangeClear {
        addr: String,
        contents_only: bool,
    },
    RangeOffsetWrite {
        addr: String,
        row_off: Expr,
        col_off: Expr,
        value: Expr,
    },
    /// `Range(addr).Delete` (bare, or via `.EntireRow`/`.EntireColumn`) --
    /// `axis` picks which of `addr`'s two dimensions is shifted (see `Axis`).
    /// A bare `Range(addr).Delete` (no `Entire...` qualifier) is `Axis::Row`,
    /// matching this VM's pre-existing behavior for that form.
    RangeDelete {
        addr: String,
        axis: Axis,
    },
    /// `Range(addr).Insert`, same `axis` convention as `RangeDelete`.
    RangeInsert {
        addr: String,
        axis: Axis,
    },
    /// `Rows(index).Delete` / `Columns(index).Delete` -- a single row/column,
    /// dynamically indexed (unlike `RangeDelete`'s statically-parsed `addr`,
    /// matching `CellWrite`'s `Expr`-typed row/col rather than `Range`'s
    /// string-literal-only addressing).
    RowColDelete {
        axis: Axis,
        index: Expr,
    },
    /// `Rows(index).Insert` / `Columns(index).Insert`, same convention as `RowColDelete`.
    RowColInsert {
        axis: Axis,
        index: Expr,
    },
    /// Sheet-qualified row/column Delete/Insert: `Sheets(s).Rows(i).Delete`,
    /// `ActiveSheet.Columns("B:C").Insert`, `ws.Range("A2").EntireRow.Delete`, ...
    /// `index` is either `Rows`/`Columns`' own argument, or (for the `Range(addr)
    /// .EntireRow/.EntireColumn` form) a `"first:last"` line spec the parser derived
    /// from `addr`. These used to fall through to `Unsupported`, a silent no-op.
    SheetRowColEdit {
        sheet: Expr,
        axis: Axis,
        index: Expr,
        delete: bool,
    },
    /// `Range(addr).Sort Key1:=..., Order1:=..., Key2:=..., Header:=...`:
    /// the arguments are evaluated at run time (see `vm/range_sort.rs`).
    RangeSort {
        addr: String,
        args: Vec<Expr>,
    },
    /// `Range(addr).AutoFilter [Field], [Criteria1], [Operator], [Criteria2],
    /// ...` (GitHub #5), positional or `Name:=`. The VM (`vm/filters.rs`)
    /// turns the criteria into the same `FilterCriteria` model the Python
    /// filter API uses; a bare `.AutoFilter` toggles the sheet's filter.
    RangeAutoFilter {
        addr: String,
        args: Vec<Expr>,
    },
    RangeName {
        addr: String,
        name: String,
    }, // Range("A1:B3").Name = "MyRange"
    SheetCellWrite {
        sheet: Expr,
        row: Expr,
        col: Expr,
        value: Expr,
    },
    SheetRangeWrite {
        sheet: Expr,
        addr: String,
        is_formula: bool,
        value: Expr,
    },
    /// In-memory Worksheet properties currently exposed by VBA: `Name` and
    /// `Visible`. The sheet expression uses the same resolver as Cells/Range.
    SheetPropertySet {
        sheet: Expr,
        property: String,
        value: Expr,
    },
    /// `Worksheet.Activate` / `.Select` for any supported sheet qualifier.
    SheetActivate {
        sheet: Expr,
    },
    WithSheet {
        sheet_name: String,
        body: Vec<SpannedStmt>,
    },
    SheetsAdd,
    SheetsDelete {
        sheet: Expr,
    },
    For {
        var: String,
        from: Expr,
        to: Expr,
        step: Option<Expr>,
        body: Vec<SpannedStmt>,
    },
    ForEach {
        var: String,
        source: ForEachSource,
        body: Vec<SpannedStmt>,
    },
    If {
        condition: Expr,
        then_body: Vec<SpannedStmt>,
        else_body: Vec<SpannedStmt>,
    },
    DoLoop {
        pre_cond: Option<(bool, Expr)>,
        post_cond: Option<(bool, Expr)>,
        body: Vec<SpannedStmt>,
    },
    SelectCase {
        expr: Expr,
        cases: Vec<(Vec<CaseMatch>, Vec<SpannedStmt>)>,
        else_body: Vec<SpannedStmt>,
    },
    ExitFor,
    ExitDo,
    ExitSub,
    ExitFunction,
    OnError {
        resume_next: bool,
    }, // On Error Resume Next (true) / GoTo 0 (false)
    OnErrorGoTo(String), // On Error GoTo <label>
    /// `Err.Clear` — resets every `Err` property (`Number`, `Description`,
    /// `Source`, `HelpFile`, `HelpContext`) back to its zero value.
    ErrClear,
    /// `Err.Raise Number[, Source][, Description][, HelpFile][, HelpContext]`
    /// — real VBA's full positional argument order. Any of the four after
    /// `Number` may be skipped with a bare comma (`Err.Raise 513, ,
    /// "custom text"` — the idiomatic form for "no custom Source").
    ErrRaise {
        number: Expr,
        source: Option<Expr>,
        description: Option<Expr>,
        help_file: Option<Expr>,
        help_context: Option<Expr>,
    },
    Label(String), // <name>:  — marks a jump target
    GoTo(String),  // GoTo <label>
    Resume {
        next: bool,
        label: Option<String>,
    },
    CallSub {
        name: String,
        args: Vec<Expr>,
    },
    /// `Name [args]` in statement position, without `Call`. It runs as a
    /// procedure call when `Name` is a user Sub/Function (or a method of the
    /// current class), and is otherwise skipped and reported exactly like
    /// the `Unsupported` statement it used to parse to.
    BareCall {
        name: String,
        args: Vec<Expr>,
    },
    /// A Sub-like method invocation on a class-module instance. The VM
    /// resolves the target dynamically; non-class With targets retain the
    /// historical no-op behavior for unknown dotted methods.
    ObjectMethodCall {
        target: ObjectTarget,
        method: String,
        args: Vec<Expr>,
    },
    /// `Set object.member = value`, including Property Set dispatch.
    SetObjectMember {
        target: ObjectTarget,
        member: String,
        args: Vec<Expr>,
        value: ObjectExpr,
    },
    /// `object.property(index, ...) = value` for an indexed Property Let.
    ObjectPropertyLet {
        target: ObjectTarget,
        member: String,
        args: Vec<Expr>,
        value: Expr,
    },
    /// `Set objects(i, ...) = value` for an object array.
    SetObjectArray {
        name: String,
        indices: Vec<Expr>,
        value: ObjectExpr,
    },
    /// A truly no-op `Dim`-shaped statement: reached only when no variable
    /// name was actually available to record (a modifier — `Static`/
    /// `Friend` — followed by neither `Dim` nor `Const`, or a malformed
    /// `Dim` line with no identifier at all). Never introduces a name. A
    /// genuine `Dim x [As BuiltinType]` is `DimBare` instead, below.
    Dim,
    /// A procedure-local `Static` declaration. The wrapped declaration keeps
    /// the existing Dim variants while the VM supplies persistent storage.
    StaticDecl {
        declaration: Box<Stmt>,
    },
    /// `Dim x` or `Dim x As <builtin type>` — a real declaration: `x` now
    /// exists as `Empty` until assigned, matching real VBA (`IsEmpty(x)`
    /// is `True` right after this runs, not an "undefined variable" error
    /// — this variant is what makes that possible; the old bare `Dim`
    /// never recorded the name at all).
    DimBare {
        var: String,
    },
    DimArray {
        name: String,
        sizes: Vec<ArrayDim>,
    },
    ReDim {
        name: String,
        sizes: Vec<ArrayDim>,
        preserve: bool,
    },
    ArrayWrite {
        name: String,
        indices: Vec<Expr>,
        value: Expr,
    },
    /// `Erase <name>` on a fixed-size array resets every element back to
    /// its default (`Empty`, since every array here is Variant-typed) in
    /// place — bounds/lower-bound are untouched, unlike `ReDim` without
    /// `Preserve`, which also reallocates. Real VBA's comma-separated
    /// `Erase a, b` form and the "deallocates a dynamic array entirely"
    /// behavior (vs. a fixed one) aren't modeled — no case needs either.
    Erase {
        name: String,
    },
    /// `With <target> ... End With`. `target` is resolved once at runtime on
    /// block entry and pushed onto the VM's With stack; every bare-`.member`
    /// statement/expression in `body` (at any nesting depth) resolves
    /// against the innermost entry. Replaces the old `WithRecord` variant
    /// too — a bare-identifier target is `WithTarget::Var`, disambiguated at
    /// runtime rather than at parse time.
    With {
        target: WithTarget,
        body: Vec<SpannedStmt>,
    },
    /// A statement beginning with a bare `.` inside a `With` body, e.g.
    /// `.Value = 1` / `.Cells(i, 1).Value = i` / `.a.b = 2`. Valid wherever
    /// a statement is; resolving it against the innermost active With target
    /// is the VM's job, not the parser's.
    WithDot {
        member: WithMember,
        value: Expr,
    },
    MsgBox {
        message: Expr,
    },
    RecordSet {
        var: String,
        field: String,
        value: Expr,
    }, // p.x = val
    DimRecord {
        var: String,
        type_name: String,
    }, // Dim p As PersonType
    /// `Dim x As New ClassName/Collection`, preserving the declared object type.
    DimObjectNew {
        var: String,
        type_name: String,
        value: ObjectExpr,
    },
    /// Follows the `DimArray` of a typed array (`Dim a(3) As Long`): its
    /// elements start, and are reset, at that type's zero value.
    ArrayElementType {
        name: String,
        type_name: String,
    },
    DimArrayRecord {
        name: String,
        sizes: Vec<ArrayDim>,
        type_name: String,
    }, // Dim arr(10) As MyType
    /// `Dim a As Integer, b As Range, c(3) As MyType` — a comma-separated
    /// multi-declarator `Dim`. Each element is exactly what a single-
    /// declarator `Dim` would have produced on its own (`Dim`/`DimRecord`/
    /// `DimArray`/`DimArrayRecord`); the VM just runs them in order.
    DimMulti(Vec<Stmt>),
    RecordSetNested {
        var: String,
        fields: Vec<String>,
        value: Expr,
    }, // p.a.b = val
    /// `rec.items(1).v(2) = val`, see [`Expr::RecordPathGet`].
    RecordPathSet {
        var: String,
        path: Vec<PathStep>,
        value: Expr,
    },
    ArrayRecordSet {
        name: String,
        indices: Vec<Expr>,
        field: String,
        value: Expr,
    }, // arr(i).f=v
    /// A no-op the parser inserted because the construct on this line isn't
    /// recognized/implemented (as opposed to `Dim`, which is intentionally
    /// a no-op by design). Executes as a true no-op in the VM, same as
    /// `Dim` — this variant only exists so `check` can surface *why* a line
    /// silently did nothing.
    Unsupported {
        reason: String,
    },
    /// `<object expression>.<property> = value` for an object reached by a
    /// chain the literal-address statements don't cover, such as
    /// `Range("A1").Offset(1, 0).Value = 5` or `ws.Cells(r, c).Resize(2).Value = x`.
    ObjectPropertySet {
        object: ObjectExpr,
        property: String,
        value: Expr,
    },
    /// `<object expression>.<method> args`, such as
    /// `ws.Range("A1:B2").ClearContents` or
    /// `Range("A1").Copy Range("C1")`. Resolved by `Vm::exec_object_method`.
    ObjectMethod {
        object: ObjectExpr,
        method: String,
        args: Vec<Expr>,
    },
    /// A Workbook method as a statement: `Workbooks.Open "x.xlsx"`
    /// (`workbook` is `ObjectExpr::WorkbooksOpen`, `method` empty),
    /// `Workbooks("x.xlsx").Close SaveChanges:=False`, `.Activate`.
    WorkbookMethod {
        workbook: ObjectExpr,
        method: String,
        args: Vec<Expr>,
    },
}

/// The iterable accepted by `For Each`. Range iteration retains its
/// single-cell object/default-value behavior; a variable source is resolved
/// at runtime and accepts a real `Collection` object or a Variant array.
#[derive(Debug, Clone, PartialEq)]
pub enum ForEachSource {
    Range(String),
    ObjectVar(String),
    DictionaryKeys(String),
    DictionaryItems(String),
    /// `Worksheets` / `Sheets` (optionally `ThisWorkbook.`/`ActiveWorkbook.`
    /// qualified): each sheet in tab order, bound as a Worksheet object.
    Worksheets,
    /// `<workbook>.Worksheets`: `ThisWorkbook`, `ActiveWorkbook` or a
    /// Workbook variable (lowercased name).
    WorkbookWorksheets(String),
    /// Any other source expression, evaluated once to a Variant array.
    Expr(Expr),
}

/// A Collection member receiver. `CurrentWith` is resolved against the
/// innermost runtime With target, so nested control-flow blocks retain the
/// same behavior as other bare-dot members.
#[derive(Debug, Clone, PartialEq)]
pub enum CollectionTarget {
    Variable(String),
    CurrentWith,
}

/// Receiver for a class-module method. `CurrentWith` uses the innermost
/// runtime With target, matching `CollectionTarget`'s resolution rule.
#[derive(Debug, Clone, PartialEq)]
pub enum ObjectTarget {
    Variable(String),
    CurrentWith,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
pub enum AccessModifier {
    #[default]
    Public,
    Private,
    Friend,
}

#[derive(Debug, Clone, PartialEq)]
#[non_exhaustive]
pub struct ClassFieldDef {
    pub name: String,
    pub type_name: Option<String>,
    pub access: AccessModifier,
    /// Array dimensions for module/class fields. Empty means scalar.
    pub array_dims: Vec<ArrayDim>,
    /// True when the declaration used parentheses, including an unsized
    /// dynamic array (`name()`), whose dimensions vector is empty.
    pub is_array: bool,
    /// Declared `WithEvents`: its events call `name_Event` handlers.
    pub with_events: bool,
}

/// An `Event` declaration of a class module.
#[derive(Debug, Clone, PartialEq)]
#[non_exhaustive]
pub struct EventDef {
    pub name: String,
    pub params: Vec<String>,
    pub param_types: Vec<Option<String>>,
    pub param_modes: Vec<ParamMode>,
    pub access: AccessModifier,
}

/// A module-level constant declaration. The expression is evaluated when the
/// module is loaded into the headless VM, not as a mutable runtime variable.
#[derive(Debug, Clone)]
pub struct ConstDef {
    pub name: String,
    pub type_name: Option<String>,
    pub value: Expr,
    pub access: AccessModifier,
}

#[derive(Debug, Clone, PartialEq)]
pub enum ParamMode {
    /// VBA's omitted modifier. Kept distinct so the compatibility migration
    /// can improve default-ByRef calls without changing existing literals.
    DefaultByRef,
    /// The argument is bound to the caller's lvalue when the VM supports it.
    ByRef,
    /// The argument is evaluated as a value and cannot write back.
    ByVal,
    /// An optional argument with a compile-time default expression.
    OptionalByRef(Option<Expr>),
    OptionalByVal(Option<Expr>),
    /// A trailing variable-length argument list, represented as an Array.
    ParamArray,
}

#[derive(Debug, Clone)]
pub struct SubDef {
    pub name: String,
    /// Module scope used for resolving bare user-defined types. `None` is
    /// retained for hand-built ASTs and single-source callers without a
    /// declared module name.
    pub module_name: Option<String>,
    pub params: Vec<String>,
    pub param_types: Vec<Option<String>>,
    /// Passing mode metadata. Kept parallel to `params`; older hand-built
    /// ASTs may leave this empty and retain the historical value-binding path.
    pub param_modes: Vec<ParamMode>,
    pub access: AccessModifier,
    pub body: Vec<SpannedStmt>,
}

#[derive(Debug, Clone)]
pub struct FuncDef {
    pub name: String,
    /// Module scope used for resolving bare user-defined types.
    pub module_name: Option<String>,
    pub params: Vec<String>,
    pub param_types: Vec<Option<String>>,
    pub param_modes: Vec<ParamMode>,
    pub return_type: Option<String>,
    pub access: AccessModifier,
    pub body: Vec<SpannedStmt>,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum PropertyKind {
    Get,
    Let,
    Set,
}

#[derive(Debug, Clone)]
pub struct PropertyDef {
    pub name: String,
    /// Module scope used for resolving bare user-defined types.
    pub module_name: Option<String>,
    pub kind: PropertyKind,
    pub params: Vec<String>,
    pub param_types: Vec<Option<String>>,
    pub param_modes: Vec<ParamMode>,
    pub return_type: Option<String>,
    pub access: AccessModifier,
    pub body: Vec<SpannedStmt>,
}

/// A user-defined type field: (field_name_lowercase, vba_type_name_lowercase).
pub type TypeField = (String, String);

/// A `Type ... End Type` definition.
#[derive(Debug, Clone)]
pub struct TypeDef {
    pub name: String,           // lowercase type name
    pub fields: Vec<TypeField>, // (field_name, vba_type) in declaration order
    /// Source range covering the `Type` declaration, used for diagnostics.
    pub span: SourceSpan,
}

#[derive(Debug, Clone)]
#[non_exhaustive]
pub struct Program {
    pub subs: Vec<SubDef>,
    pub funcs: Vec<FuncDef>,
    pub properties: Vec<PropertyDef>,
    /// `Event` declarations (class modules only).
    pub events: Vec<EventDef>,
    pub type_defs: Vec<TypeDef>,
    /// True for an exported `.cls` source (`VERSION 1.0 CLASS`) or when the
    /// file loader marks a `.cls` path. Class procedures are registered as
    /// instance methods rather than merged into the standard-module scope.
    pub is_class_module: bool,
    /// Module-level instance fields declared by a class module. Types and
    /// access modifiers are intentionally not enforced in this first
    /// class-object subset; names remain case-insensitive.
    pub class_fields: Vec<ClassFieldDef>,
    /// Mutable scalar declarations owned by a standard module. These are
    /// separate from procedure locals and persist across procedure calls.
    pub module_variables: Vec<ClassFieldDef>,
    /// Module-level constants evaluated before the entrypoint runs.
    pub module_constants: Vec<ConstDef>,
    /// Class/interface names named by module-level `Implements` clauses.
    pub implements: Vec<String>,
    /// Module-level lines that are unsupported/unevaluated (e.g. a
    /// module-level `Const`, which never actually sets its value —
    /// see `check::run_check`). Each entry is `(reason, span)`.
    pub module_diagnostics: Vec<(String, SourceSpan)>,
    /// The module's declared name, captured from `Attribute VB_Name =
    /// "..."` if present (as real VBA does). `None` if the module has no
    /// such line — callers fall back to a file-stem-derived name.
    pub module_name: Option<String>,
    /// The module-level `Option Base` value (0 or 1 in real VBA), default
    /// 0 if the module has no such statement. Used as the default lower
    /// bound for `Dim`/`ReDim` array declarators that don't give an
    /// explicit `lo To hi`.
    pub option_base: i64,
    /// Whether the module declares `Option Explicit`. Legacy execution still
    /// permits implicit variables; strict validation consumes this flag
    /// separately so existing callers retain their compatibility profile.
    pub option_explicit: bool,
    /// Module-level string comparison mode. Absent declarations retain the
    /// legacy case-insensitive compatibility profile.
    pub option_compare: OptionCompare,
}

/// Replaces `RANGE_ADDR_SLOT` placeholders in `addr` with the computed
/// addresses in `values`. Leaves `addr` alone when it has none.
fn fill_addr(addr: &mut String, values: &[String]) {
    if let Some(index) = addr.strip_prefix(RANGE_ADDR_SLOT)
        && let Ok(index) = index.parse::<usize>()
        && let Some(value) = values.get(index)
    {
        *addr = value.clone();
    }
}

impl ObjectExpr {
    /// Fills computed-address placeholders in this object expression (see
    /// `SpannedStmt::range_addrs`). Argument expressions are left alone:
    /// they carry their own `Expr::WithRangeAddrs`.
    pub fn fill_range_addrs(&mut self, values: &[String]) {
        match self {
            ObjectExpr::RangeLit(addr) => fill_addr(addr, values),
            ObjectExpr::Union(parts) => {
                for part in parts {
                    part.fill_range_addrs(values);
                }
            }
            ObjectExpr::Area(base, _) => base.fill_range_addrs(values),
            ObjectExpr::SpecialCells { base, .. } => base.fill_range_addrs(values),
            ObjectExpr::Find { base, after, .. } | ObjectExpr::FindNext { base, after, .. } => {
                base.fill_range_addrs(values);
                if let Some(after) = after {
                    after.fill_range_addrs(values);
                }
            }
            ObjectExpr::Nav { base, .. } => base.fill_range_addrs(values),
            ObjectExpr::Intersect(parts) => {
                for part in parts {
                    part.fill_range_addrs(values);
                }
            }
            ObjectExpr::NewCollection
            | ObjectExpr::SheetsAdd(_)
            | ObjectExpr::WorkbooksItem(_)
            | ObjectExpr::WorkbooksOpen(_)
            | ObjectExpr::NewDictionary
            | ObjectExpr::NewClass(_)
            | ObjectExpr::CollectionItem { .. }
            | ObjectExpr::ObjectArrayItem { .. }
            | ObjectExpr::Var(_)
            | ObjectExpr::Member { .. }
            | ObjectExpr::MethodCall { .. } => {}
        }
    }
}

impl Stmt {
    /// Fills the computed-address placeholders this statement owns (see
    /// `SpannedStmt::range_addrs`) with `values`, already evaluated to
    /// address text. Nested bodies and expressions are not touched: they
    /// carry their own lists. `WithSheet`'s computed key is resolved by the
    /// VM itself, since a number there is a sheet index, not a name.
    pub fn fill_range_addrs(&mut self, values: &[String]) {
        match self {
            Stmt::RangeWrite { addr, .. }
            | Stmt::RangeClear { addr, .. }
            | Stmt::RangeOffsetWrite { addr, .. }
            | Stmt::RangeDelete { addr, .. }
            | Stmt::RangeInsert { addr, .. }
            | Stmt::RangeSort { addr, .. }
            | Stmt::RangeAutoFilter { addr, .. }
            | Stmt::RangeName { addr, .. }
            | Stmt::SheetRangeWrite { addr, .. }
            | Stmt::RangePaste {
                dest_addr: addr, ..
            }
            | Stmt::SheetRangePaste {
                dest_addr: addr, ..
            }
            | Stmt::ForEach {
                source: ForEachSource::Range(addr),
                ..
            }
            | Stmt::WithDot {
                member: WithMember::Range { addr, .. },
                ..
            } => fill_addr(addr, values),
            Stmt::RangeCopy { src, dst } => {
                fill_addr(src, values);
                if let Some(dst) = dst {
                    fill_addr(dst, values);
                }
            }
            Stmt::RangeObjectCopy { dst: Some(dst), .. } => fill_addr(dst, values),
            Stmt::Set { value, .. }
            | Stmt::SetObjectMember { value, .. }
            | Stmt::SetObjectArray { value, .. }
            | Stmt::With {
                target: WithTarget::Object(value),
                ..
            }
            | Stmt::ObjectPropertySet { object: value, .. }
            | Stmt::ObjectMethod { object: value, .. } => value.fill_range_addrs(values),
            _ => {}
        }
    }
}

impl Expr {
    /// Fills the computed-address placeholders of an `Expr::WithRangeAddrs`
    /// body (see `Stmt::fill_range_addrs`). Only this node's own address
    /// is touched; sub-expressions carry their own lists.
    pub fn fill_range_addrs(&mut self, values: &[String]) {
        match self {
            Expr::RangeRead { addr }
            | Expr::RangeOffsetRead { addr, .. }
            | Expr::SheetRangeRead { addr, .. } => fill_addr(addr, values),
            Expr::ObjectRead { object, .. } => object.fill_range_addrs(values),
            Expr::FuncCall { name, args } if name == "range" => {
                if let Some(Expr::Str(addr)) = args.first_mut() {
                    fill_addr(addr, values);
                }
            }
            _ => {}
        }
    }
}
