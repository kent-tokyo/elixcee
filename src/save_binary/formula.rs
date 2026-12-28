//! Excel formula text to the parsed-token (`rgce`) form of binary workbooks.

use crate::reader::biff_ftab::FTAB;

/// Excel's own limits on a formula.
const MAX_CHARS: usize = 8192;
const MAX_DEPTH: usize = 64;

/// Functions whose arguments are evaluated as arrays.
const ARRAY_FUNCTIONS: [&str; 14] = [
    "SUMPRODUCT",
    "MMULT",
    "MDETERM",
    "MINVERSE",
    "TRANSPOSE",
    "FREQUENCY",
    "SUMX2MY2",
    "SUMX2PY2",
    "SUMXMY2",
    "LINEST",
    "LOGEST",
    "TREND",
    "GROWTH",
    "LOOKUP",
];

/// Functions that can return a reference.
const REFERENCE_FUNCTIONS: [&str; 5] = ["IF", "CHOOSE", "INDEX", "OFFSET", "INDIRECT"];

const VOLATILE_FUNCTIONS: [&str; 8] = [
    "NOW",
    "TODAY",
    "RAND",
    "RANDBETWEEN",
    "OFFSET",
    "INDIRECT",
    "CELL",
    "INFO",
];

/// Functions with optional arguments that the table gives a count for: they
/// are written with their own argument count.
const OPTIONAL_ARGUMENTS: &[&str] = &[
    "IF",
    "ROW",
    "COLUMN",
    "DOLLAR",
    "FIXED",
    "LOOKUP",
    "INDEX",
    "LINEST",
    "TREND",
    "LOGEST",
    "GROWTH",
    "PV",
    "FV",
    "NPER",
    "PMT",
    "RATE",
    "IRR",
    "MATCH",
    "WEEKDAY",
    "OFFSET",
    "SEARCH",
    "HLOOKUP",
    "VLOOKUP",
    "LOG",
    "LEFT",
    "RIGHT",
    "SUBSTITUTE",
    "FIND",
    "CELL",
    "INDIRECT",
    "IPMT",
    "PPMT",
    "DDB",
    "TRUNC",
    "USDOLLAR",
    "RANK",
    "ADDRESS",
    "DAYS360",
    "VDB",
    "DB",
    "SUMIF",
    "HYPERLINK",
    "SEARCHB",
    "FINDB",
    "LEFTB",
    "RIGHTB",
    "BETADIST",
    "BETAINV",
    "ROMAN",
    "PERCENTRANK",
    "AVERAGEIF",
    "HEX2BIN",
    "HEX2OCT",
    "DEC2BIN",
    "DEC2HEX",
    "DEC2OCT",
    "OCT2BIN",
    "OCT2HEX",
    "BIN2OCT",
    "BIN2HEX",
    "COMPLEX",
    "DELTA",
    "GESTEP",
    "ERF",
    "XIRR",
    "PRICEMAT",
    "YIELDMAT",
    "INTRATE",
    "RECEIVED",
    "DISC",
    "PRICEDISC",
    "YIELDDISC",
    "PRICE",
    "YIELD",
    "ACCRINT",
    "ACCRINTM",
    "YEARFRAC",
    "COUPDAYBS",
    "COUPDAYS",
    "COUPDAYSNC",
    "COUPNCD",
    "COUPNUM",
    "COUPPCD",
    "DURATION",
    "MDURATION",
    "ODDLPRICE",
    "ODDLYIELD",
    "ODDFPRICE",
    "ODDFYIELD",
    "WEEKNUM",
    "AMORDEGRC",
    "AMORLINC",
    "WORKDAY",
    "NETWORKDAYS",
];

/// One corner of a reference: 0-based, with whether each part is relative.
#[derive(Clone, Copy)]
struct Corner {
    row: u32,
    col: u32,
    row_relative: bool,
    col_relative: bool,
}

/// The sheets of a 3D reference: indexes of the first and last.
type Span = (usize, usize);

enum Node {
    Number(f64),
    Text(String),
    Bool(bool),
    Error(u8),
    Missing,
    Ref(Option<Span>, Corner),
    Area(Option<Span>, Corner, Corner),
    Paren(Box<Node>),
    /// The token of a unary operator and its operand.
    Unary(u8, Box<Node>),
    Binary(u8, Box<Node>, Box<Node>),
    Call(usize, Vec<Node>),
}

#[derive(Clone, Copy, PartialEq)]
enum Class {
    Reference,
    Value,
    Array,
}

impl Class {
    /// `token` (given in its reference form, 0x2X or 0x3X) in this class.
    fn of(self, token: u8) -> u8 {
        match self {
            Class::Reference => token,
            Class::Value => token + 0x20,
            Class::Array => token + 0x40,
        }
    }
}

/// Which binary format the tokens are for.
#[derive(Clone, Copy, PartialEq)]
pub(super) enum Biff {
    /// `.xls`: 16-bit rows, 8-bit columns, Excel 97-2003 functions.
    Biff8,
    Xlsb,
}

/// Functions from this table index on are newer than `.xls`.
const BIFF8_FUNCTIONS: usize = 380;
/// The longest token stream a `.xls` cell formula holds.
const BIFF8_MAX_TOKENS: usize = 1800;

/// The token bytes of `formula` in a workbook of format `biff` whose sheets
/// are `sheets`, or `None` if it has no token form here. `extern_sheets` collects
/// the sheet spans the 3D tokens index into.
pub(super) fn encode(
    biff: Biff,
    formula: &str,
    sheets: &[&str],
    extern_sheets: &mut Vec<Span>,
) -> Option<Vec<u8>> {
    encode_as(biff, formula, sheets, extern_sheets, Class::Value)
}

/// As [`encode`], for what a defined name stands for.
pub(super) fn encode_name(
    biff: Biff,
    formula: &str,
    sheets: &[&str],
    extern_sheets: &mut Vec<Span>,
) -> Option<Vec<u8>> {
    encode_as(biff, formula, sheets, extern_sheets, Class::Reference)
}

fn encode_as(
    biff: Biff,
    formula: &str,
    sheets: &[&str],
    extern_sheets: &mut Vec<Span>,
    class: Class,
) -> Option<Vec<u8>> {
    let body = formula.strip_prefix('=').unwrap_or(formula);
    if body.len() > MAX_CHARS {
        return None;
    }
    let mut parser = Parser {
        chars: body.chars().collect(),
        at: 0,
        biff,
        sheets,
        depth: 0,
        volatile: false,
    };
    let node = parser.comparison()?;
    parser.spaces();
    if parser.at != parser.chars.len() {
        return None;
    }
    let mut out = Vec::new();
    if parser.volatile {
        out.extend_from_slice(&[0x19, 0x01, 0, 0]);
    }
    let mut tokens = Tokens {
        biff,
        out,
        extern_sheets,
    };
    emit(&node, class, false, &mut tokens)?;
    out = tokens.out;
    (biff == Biff::Xlsb || out.len() <= BIFF8_MAX_TOKENS).then_some(out)
}

struct Parser<'a> {
    biff: Biff,
    chars: Vec<char>,
    at: usize,
    sheets: &'a [&'a str],
    depth: usize,
    volatile: bool,
}

impl Parser<'_> {
    fn spaces(&mut self) {
        while matches!(self.chars.get(self.at), Some(' ' | '\n' | '\r' | '\t')) {
            self.at += 1;
        }
    }

    fn peek(&mut self) -> Option<char> {
        self.spaces();
        self.chars.get(self.at).copied()
    }

    fn eat(&mut self, c: char) -> bool {
        let found = self.peek() == Some(c);
        if found {
            self.at += 1;
        }
        found
    }

    fn comparison(&mut self) -> Option<Node> {
        self.depth += 1;
        if self.depth > MAX_DEPTH {
            return None;
        }
        let mut node = self.concatenation()?;
        loop {
            let token = if self.eat('<') {
                match self.chars.get(self.at) {
                    Some('=') => {
                        self.at += 1;
                        0x0A
                    }
                    Some('>') => {
                        self.at += 1;
                        0x0E
                    }
                    _ => 0x09,
                }
            } else if self.eat('>') {
                if self.chars.get(self.at) == Some(&'=') {
                    self.at += 1;
                    0x0C
                } else {
                    0x0D
                }
            } else if self.eat('=') {
                0x0B
            } else {
                break;
            };
            node = Node::Binary(token, Box::new(node), Box::new(self.concatenation()?));
        }
        self.depth -= 1;
        Some(node)
    }

    fn concatenation(&mut self) -> Option<Node> {
        let mut node = self.sum()?;
        while self.eat('&') {
            node = Node::Binary(0x08, Box::new(node), Box::new(self.sum()?));
        }
        Some(node)
    }

    fn sum(&mut self) -> Option<Node> {
        let mut node = self.product()?;
        loop {
            let token = if self.eat('+') {
                0x03
            } else if self.eat('-') {
                0x04
            } else {
                return Some(node);
            };
            node = Node::Binary(token, Box::new(node), Box::new(self.product()?));
        }
    }

    fn product(&mut self) -> Option<Node> {
        let mut node = self.power()?;
        loop {
            let token = if self.eat('*') {
                0x05
            } else if self.eat('/') {
                0x06
            } else {
                return Some(node);
            };
            node = Node::Binary(token, Box::new(node), Box::new(self.power()?));
        }
    }

    fn power(&mut self) -> Option<Node> {
        let mut node = self.percent()?;
        while self.eat('^') {
            node = Node::Binary(0x07, Box::new(node), Box::new(self.percent()?));
        }
        Some(node)
    }

    fn percent(&mut self) -> Option<Node> {
        let mut node = self.signed()?;
        while self.eat('%') {
            node = Node::Unary(0x14, Box::new(node));
        }
        Some(node)
    }

    /// Negation binds tighter than `^` in Excel: `-2^2` is 4.
    fn signed(&mut self) -> Option<Node> {
        let mut signs = Vec::new();
        loop {
            if self.eat('-') {
                signs.push(0x13);
            } else if self.eat('+') {
                signs.push(0x12);
            } else {
                break;
            }
            if signs.len() > MAX_DEPTH {
                return None;
            }
        }
        let mut node = self.range()?;
        for token in signs.into_iter().rev() {
            node = Node::Unary(token, Box::new(node));
        }
        Some(node)
    }

    fn range(&mut self) -> Option<Node> {
        let mut node = self.primary()?;
        while self.eat(':') {
            node = Node::Binary(0x11, Box::new(node), Box::new(self.primary()?));
        }
        Some(node)
    }

    fn primary(&mut self) -> Option<Node> {
        match self.peek()? {
            '"' => self.text().map(Node::Text),
            '#' => self.error().map(Node::Error),
            '(' => {
                self.at += 1;
                let node = self.comparison()?;
                self.eat(')').then(|| Node::Paren(Box::new(node)))
            }
            '\'' => {
                let name = self.quoted_sheet()?;
                self.qualified(&name)
            }
            _ => self.word_or_number(),
        }
    }

    fn text(&mut self) -> Option<String> {
        let mut text = String::new();
        self.at += 1;
        loop {
            let c = *self.chars.get(self.at)?;
            self.at += 1;
            if c == '"' {
                if self.chars.get(self.at) != Some(&'"') {
                    break;
                }
                self.at += 1;
            }
            text.push(c);
        }
        (text.encode_utf16().count() <= 255).then_some(text)
    }

    fn error(&mut self) -> Option<u8> {
        const ERRORS: [(&str, u8); 7] = [
            ("#NULL!", 0x00),
            ("#DIV/0!", 0x07),
            ("#VALUE!", 0x0F),
            ("#REF!", 0x17),
            ("#NAME?", 0x1D),
            ("#NUM!", 0x24),
            ("#N/A", 0x2A),
        ];
        let rest: String = self.chars[self.at..].iter().take(7).collect();
        let (text, code) = ERRORS
            .iter()
            .find(|(text, _)| rest.to_ascii_uppercase().starts_with(text))?;
        self.at += text.len();
        Some(*code)
    }

    /// `'My Sheet'` (with `''` for a quote), leaving the `!`.
    fn quoted_sheet(&mut self) -> Option<String> {
        let mut name = String::new();
        self.at += 1;
        loop {
            let c = *self.chars.get(self.at)?;
            self.at += 1;
            if c == '\'' {
                if self.chars.get(self.at) != Some(&'\'') {
                    return Some(name);
                }
                self.at += 1;
            }
            name.push(c);
        }
    }

    /// A run of name characters, `$` included.
    fn word(&mut self) -> String {
        let start = self.at;
        while self
            .chars
            .get(self.at)
            .is_some_and(|&c| c.is_alphanumeric() || matches!(c, '_' | '.' | '$'))
        {
            self.at += 1;
        }
        self.chars[start..self.at].iter().collect()
    }

    fn word_or_number(&mut self) -> Option<Node> {
        let start = self.at;
        let c = self.chars[start];
        if c.is_ascii_digit() || c == '.' {
            // A row range such as `1:3`, or a number.
            if let Some(node) = self.whole_lines(None) {
                return Some(node);
            }
            return self.number();
        }
        let word = self.word();
        if word.is_empty() {
            return None;
        }
        match self.chars.get(self.at) {
            Some('(') => {
                self.at += 1;
                return self.call(&word);
            }
            Some('!') => return self.qualified(&word),
            // `First:Last!A1`.
            Some(':') => {
                let after = self.at;
                self.at += 1;
                let last = self.word();
                if self.chars.get(self.at) == Some(&'!') {
                    return self.qualified(&format!("{word}:{last}"));
                }
                self.at = after;
            }
            _ => {}
        }
        if word.eq_ignore_ascii_case("TRUE") {
            return Some(Node::Bool(true));
        }
        if word.eq_ignore_ascii_case("FALSE") {
            return Some(Node::Bool(false));
        }
        self.at = start;
        self.reference(None)
    }

    fn number(&mut self) -> Option<Node> {
        let start = self.at;
        let digits = |parser: &mut Self| {
            while parser
                .chars
                .get(parser.at)
                .is_some_and(char::is_ascii_digit)
            {
                parser.at += 1;
            }
        };
        digits(self);
        if self.chars.get(self.at) == Some(&'.') {
            self.at += 1;
            digits(self);
        }
        if matches!(self.chars.get(self.at), Some('e' | 'E')) {
            self.at += 1;
            if matches!(self.chars.get(self.at), Some('+' | '-')) {
                self.at += 1;
            }
            digits(self);
        }
        let text: String = self.chars[start..self.at].iter().collect();
        let value: f64 = text.parse().ok()?;
        value.is_finite().then_some(Node::Number(value))
    }

    /// The reference after a sheet qualifier; `self.at` is at the `!`.
    fn qualified(&mut self, sheets: &str) -> Option<Node> {
        if self.chars.get(self.at) != Some(&'!') {
            return None;
        }
        self.at += 1;
        let index = |name: &str| {
            let name = name.to_lowercase();
            self.sheets.iter().position(|s| s.to_lowercase() == name)
        };
        // `'[1]Sheet1'!A1` (another workbook) matches no sheet.
        let span = match sheets.split_once(':') {
            Some((first, last)) => (index(first)?, index(last)?),
            None => (index(sheets)?, index(sheets)?),
        };
        if self.chars.get(self.at) == Some(&'#') {
            return self.error().map(Node::Error);
        }
        self.reference(Some(span))
    }

    fn max_row(&self) -> u32 {
        match self.biff {
            Biff::Biff8 => BIFF8_MAX_ROW,
            Biff::Xlsb => MAX_ROW,
        }
    }

    fn max_col(&self) -> u32 {
        match self.biff {
            Biff::Biff8 => BIFF8_MAX_COL,
            Biff::Xlsb => MAX_COL,
        }
    }

    fn holds(&self, corner: Corner) -> bool {
        corner.row <= self.max_row() && corner.col <= self.max_col()
    }

    /// `A1`, `A1:B2`, `A:B` or `1:3`.
    fn reference(&mut self, span: Option<Span>) -> Option<Node> {
        if let Some(node) = self.whole_lines(span) {
            return Some(node);
        }
        let first = cell(&self.word()).filter(|&c| self.holds(c))?;
        let after = self.at;
        if self.chars.get(self.at) == Some(&':') {
            self.at += 1;
            if let Some(last) = cell(&self.word())
                && self.holds(last)
                && !matches!(self.chars.get(self.at), Some('(' | '!'))
            {
                return Some(Node::Area(span, first, last));
            }
            self.at = after;
        }
        Some(Node::Ref(span, first))
    }

    /// Whole columns (`A:B`) or whole rows (`1:3`).
    fn whole_lines(&mut self, span: Option<Span>) -> Option<Node> {
        let start = self.at;
        let first = self.word();
        if self.chars.get(self.at) == Some(&':') {
            self.at += 1;
            let second = self.word();
            if !matches!(self.chars.get(self.at), Some('(' | '!')) {
                let whole = |row, col, row_relative, col_relative| Corner {
                    row,
                    col,
                    row_relative,
                    col_relative,
                };
                if let (Some((a, ar)), Some((b, br))) = (column(&first), column(&second))
                    && (self.biff == Biff::Xlsb || a.max(b) <= BIFF8_MAX_COL)
                {
                    return Some(Node::Area(
                        span,
                        whole(0, a, false, ar),
                        whole(self.max_row(), b, false, br),
                    ));
                }
                if let (Some((a, ar)), Some((b, br))) = (row(&first), row(&second))
                    && (self.biff == Biff::Xlsb || a.max(b) <= BIFF8_MAX_ROW)
                {
                    return Some(Node::Area(
                        span,
                        whole(a, 0, ar, false),
                        whole(b, self.max_col(), br, false),
                    ));
                }
            }
        }
        self.at = start;
        None
    }

    fn call(&mut self, name: &str) -> Option<Node> {
        let upper = name.to_ascii_uppercase();
        let upper = upper.strip_prefix("_XLFN.").unwrap_or(&upper);
        let index = FTAB.iter().position(|&(known, _)| known == upper)?;
        if self.biff == Biff::Biff8 && index >= BIFF8_FUNCTIONS {
            return None;
        }
        if VOLATILE_FUNCTIONS.contains(&upper) {
            self.volatile = true;
        }
        let mut args = Vec::new();
        if !self.eat(')') {
            loop {
                if matches!(self.peek(), Some(',' | ')')) {
                    args.push(Node::Missing);
                } else {
                    args.push(self.comparison()?);
                }
                if self.eat(')') {
                    break;
                }
                if !self.eat(',') || args.len() >= 254 {
                    return None;
                }
            }
        }
        let count = usize::from(FTAB[index].1);
        let fits = if count >= 128 {
            true
        } else if OPTIONAL_ARGUMENTS.contains(&upper) {
            args.len() <= count
        } else {
            args.len() == count
        };
        fits.then_some(Node::Call(index, args))
    }
}

const MAX_ROW: u32 = 1_048_575;
const MAX_COL: u32 = 16_383;
const BIFF8_MAX_ROW: u32 = 65_535;
const BIFF8_MAX_COL: u32 = 255;

/// `$AB` as a 0-based column and whether it is relative.
fn column(word: &str) -> Option<(u32, bool)> {
    let letters = word.strip_prefix('$').unwrap_or(word);
    if letters.is_empty() || letters.len() > 3 || !letters.bytes().all(|b| b.is_ascii_alphabetic())
    {
        return None;
    }
    let number = letters.bytes().fold(0u32, |n, b| {
        n * 26 + u32::from(b.to_ascii_uppercase() - b'A' + 1)
    });
    (number - 1 <= MAX_COL).then_some((number - 1, !word.starts_with('$')))
}

/// `$12` as a 0-based row and whether it is relative.
fn row(word: &str) -> Option<(u32, bool)> {
    let digits = word.strip_prefix('$').unwrap_or(word);
    if digits.is_empty() || !digits.bytes().all(|b| b.is_ascii_digit()) {
        return None;
    }
    let number: u32 = digits.parse().ok()?;
    (1..=MAX_ROW + 1)
        .contains(&number)
        .then(|| (number - 1, !word.starts_with('$')))
}

/// `$A$1` as a corner.
fn cell(word: &str) -> Option<Corner> {
    let rest = word.strip_prefix('$').unwrap_or(word);
    let letters = rest.len()
        - rest
            .trim_start_matches(|c: char| c.is_ascii_alphabetic())
            .len();
    let split = word.len() - rest.len() + letters;
    let (col, col_relative) = column(&word[..split])?;
    let (row, row_relative) = row(&word[split..])?;
    Some(Corner {
        row,
        col,
        row_relative,
        col_relative,
    })
}

fn column_bits(corner: Corner) -> u16 {
    corner.col as u16
        | if corner.col_relative { 0x4000 } else { 0 }
        | if corner.row_relative { 0x8000 } else { 0 }
}

/// Writes `node` in postfix order. `class` is what its parent expects;
/// `in_array` is set under a function that evaluates arrays.
fn emit(node: &Node, class: Class, in_array: bool, tokens: &mut Tokens<'_>) -> Option<()> {
    let operand = if in_array { Class::Array } else { Class::Value };
    match node {
        Node::Number(value) => {
            if value.fract() == 0.0 && (0.0..=65_535.0).contains(value) {
                tokens.out.push(0x1E);
                tokens.out.extend_from_slice(&(*value as u16).to_le_bytes());
            } else {
                tokens.out.push(0x1F);
                tokens.out.extend_from_slice(&value.to_le_bytes());
            }
        }
        Node::Text(text) => {
            tokens.out.push(0x17);
            let units: Vec<u16> = text.encode_utf16().collect();
            match tokens.biff {
                Biff::Xlsb => tokens
                    .out
                    .extend_from_slice(&(units.len() as u16).to_le_bytes()),
                // The length, then a flag for two-byte characters.
                Biff::Biff8 => tokens.out.extend_from_slice(&[units.len() as u8, 1]),
            }
            tokens
                .out
                .extend(units.iter().flat_map(|u| u.to_le_bytes()));
        }
        Node::Bool(value) => tokens.out.extend_from_slice(&[0x1D, u8::from(*value)]),
        Node::Error(code) => tokens.out.extend_from_slice(&[0x1C, *code]),
        Node::Missing => tokens.out.push(0x16),
        Node::Ref(span, corner) => {
            match span {
                Some(span) => tokens.sheet_token(class.of(0x3A), *span)?,
                None => tokens.out.push(class.of(0x24)),
            }
            tokens.row(corner.row);
            tokens.column(*corner);
        }
        Node::Area(span, first, last) => {
            match span {
                Some(span) => tokens.sheet_token(class.of(0x3B), *span)?,
                None => tokens.out.push(class.of(0x25)),
            }
            tokens.row(first.row);
            tokens.row(last.row);
            tokens.column(*first);
            tokens.column(*last);
        }
        Node::Paren(inner) => {
            emit(inner, class, in_array, tokens)?;
            tokens.out.push(0x15);
        }
        Node::Unary(token, inner) => {
            emit(inner, operand, in_array, tokens)?;
            tokens.out.push(*token);
        }
        Node::Binary(token, left, right) => {
            // The range operator takes references.
            let side = if *token == 0x11 {
                Class::Reference
            } else {
                operand
            };
            emit(left, side, in_array, tokens)?;
            emit(right, side, in_array, tokens)?;
            tokens.out.push(*token);
        }
        Node::Call(index, args) => {
            let (name, count) = FTAB[*index];
            let array = in_array || ARRAY_FUNCTIONS.contains(&name);
            let argument = if ARRAY_FUNCTIONS.contains(&name) {
                Class::Array
            } else {
                Class::Reference
            };
            for arg in args {
                emit(arg, argument, array, tokens)?;
            }
            let result = match class {
                Class::Reference if !REFERENCE_FUNCTIONS.contains(&name) => Class::Value,
                other => other,
            };
            if count < 128 && !OPTIONAL_ARGUMENTS.contains(&name) {
                tokens.out.push(result.of(0x21));
            } else {
                tokens.out.push(result.of(0x22));
                tokens.out.push(args.len() as u8);
            }
            tokens.out.extend_from_slice(&(*index as u16).to_le_bytes());
        }
    }
    Some(())
}

struct Tokens<'a> {
    biff: Biff,
    out: Vec<u8>,
    extern_sheets: &'a mut Vec<Span>,
}

impl Tokens<'_> {
    /// A 3D token and the index of the sheets it names.
    fn sheet_token(&mut self, token: u8, span: Span) -> Option<()> {
        let list = &mut self.extern_sheets;
        let at = list.iter().position(|&s| s == span).unwrap_or_else(|| {
            list.push(span);
            list.len() - 1
        });
        self.out.push(token);
        self.out
            .extend_from_slice(&u16::try_from(at).ok()?.to_le_bytes());
        Some(())
    }

    fn row(&mut self, row: u32) {
        match self.biff {
            Biff::Biff8 => self.out.extend_from_slice(&(row as u16).to_le_bytes()),
            Biff::Xlsb => self.out.extend_from_slice(&row.to_le_bytes()),
        }
    }

    fn column(&mut self, corner: Corner) {
        self.out
            .extend_from_slice(&column_bits(corner).to_le_bytes());
    }
}
