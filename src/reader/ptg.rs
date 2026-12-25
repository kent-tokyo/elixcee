//! Decodes the parsed-token form of a formula (`rgce`) in Excel's binary
//! formats, `.xlsb` ([MS-XLSB] 2.2.2) and BIFF8 `.xls` ([MS-XLS] 2.2.2), to
//! the text Excel writes in an `.xlsx` `<f>` element (no leading `=`).
//!
//! The formats share the token set and differ in operand sizes: `.xlsb`
//! stores rows in 4 bytes and has a 1,048,576 x 16,384 grid, BIFF8 stores
//! rows in 2 bytes and has a 65,536 x 256 grid, and BIFF5 (Excel 5.0/95)
//! packs a 14-bit row and the relative flags into 2 bytes, a column into 1,
//! and has a 16,384 x 256 grid.

use super::biff_ftab::FTAB;

/// Which binary format a token stream comes from.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(super) enum Dialect {
    Xlsb,
    Biff8,
    Biff5,
}

impl Dialect {
    pub(super) fn max_row(self) -> u32 {
        match self {
            Dialect::Xlsb => 1_048_575,
            Dialect::Biff8 => 65_535,
            Dialect::Biff5 => 16_383,
        }
    }

    pub(super) fn max_col(self) -> u32 {
        match self {
            Dialect::Xlsb => 16_383,
            Dialect::Biff8 | Dialect::Biff5 => 255,
        }
    }

    /// Bytes of a cell reference operand (`RgceLoc`).
    fn cell_bytes(self) -> usize {
        match self {
            Dialect::Xlsb => 6,
            Dialect::Biff8 => 4,
            Dialect::Biff5 => 3,
        }
    }

    /// Bytes of an area operand (`RgceArea`).
    fn area_bytes(self) -> usize {
        match self {
            Dialect::Xlsb => 12,
            Dialect::Biff8 => 8,
            Dialect::Biff5 => 6,
        }
    }

    /// The row and the column with its relative flags in bits 15 (row) and
    /// 14 (column), as `.xlsb` and BIFF8 store them.
    fn read_cell(self, rgce: &[u8], at: usize) -> Option<(u32, u16)> {
        match self {
            Dialect::Xlsb => Some((u32_at(rgce, at)?, u16_at(rgce, at + 4)?)),
            Dialect::Biff8 => Some((u32::from(u16_at(rgce, at)?), u16_at(rgce, at + 2)?)),
            Dialect::Biff5 => {
                let row = u16_at(rgce, at)?;
                let col = *rgce.get(at + 2)?;
                Some((u32::from(row & 0x3FFF), (row & 0xC000) | u16::from(col)))
            }
        }
    }

    /// `(first row, last row, first col, last col)`, columns with flags.
    fn read_area(self, rgce: &[u8], at: usize) -> Option<(u32, u32, u16, u16)> {
        match self {
            Dialect::Xlsb | Dialect::Biff8 => {
                let rb = if self == Dialect::Xlsb { 4 } else { 2 };
                let row = |at| {
                    if rb == 4 {
                        u32_at(rgce, at)
                    } else {
                        u16_at(rgce, at).map(u32::from)
                    }
                };
                Some((
                    row(at)?,
                    row(at + rb)?,
                    u16_at(rgce, at + 2 * rb)?,
                    u16_at(rgce, at + 2 * rb + 2)?,
                ))
            }
            Dialect::Biff5 => {
                let (r1, r2) = (u16_at(rgce, at)?, u16_at(rgce, at + 2)?);
                let (c1, c2) = (*rgce.get(at + 4)?, *rgce.get(at + 5)?);
                Some((
                    u32::from(r1 & 0x3FFF),
                    u32::from(r2 & 0x3FFF),
                    (r1 & 0xC000) | u16::from(c1),
                    (r2 & 0xC000) | u16::from(c2),
                ))
            }
        }
    }
}

/// The first token of a cell formula that belongs to a shared or array
/// formula: its tokens are in a separate record.
pub(super) const PTG_EXP: u8 = 0x01;

/// What a token stream refers to outside itself.
pub(super) struct FormulaContext<'a> {
    pub(super) dialect: Dialect,
    /// Sheet qualifier (`Name`, `First:Last`, quoted as needed) for each
    /// `ixti`, or `None` for one that names no sheet of this workbook.
    pub(super) sheets: &'a [Option<String>],
    /// Defined names in record order: `PtgName` indexes this list (1-based).
    pub(super) names: &'a [String],
    /// The external names (add-in functions such as `_xlfn.IFS`) that
    /// `PtgNameX` reaches through each `ixti`; empty where there are none.
    pub(super) extern_names: &'a [Vec<String>],
    /// BIFF5 only: the workbook's sheet names, which its 3D references
    /// index directly, and the code page of its string constants.
    pub(super) biff5_sheets: &'a [String],
    pub(super) codepage: u16,
}

fn u16_at(buf: &[u8], at: usize) -> Option<u16> {
    Some(u16::from_le_bytes(buf.get(at..at + 2)?.try_into().ok()?))
}

fn u32_at(buf: &[u8], at: usize) -> Option<u32> {
    Some(u32::from_le_bytes(buf.get(at..at + 4)?.try_into().ok()?))
}

fn f64_at(buf: &[u8], at: usize) -> Option<f64> {
    Some(f64::from_le_bytes(buf.get(at..at + 8)?.try_into().ok()?))
}

pub(super) fn utf16(bytes: &[u8]) -> String {
    let units: Vec<u16> = bytes
        .as_chunks::<2>()
        .0
        .iter()
        .map(|pair| u16::from_le_bytes(*pair))
        .collect();
    String::from_utf16_lossy(&units)
}

/// Text of an error code (`BErr`) as written in a formula.
pub(super) fn error_text(code: u8) -> Option<&'static str> {
    Some(match code {
        0x00 => "#NULL!",
        0x07 => "#DIV/0!",
        0x0F => "#VALUE!",
        0x17 => "#REF!",
        0x1D => "#NAME?",
        0x24 => "#NUM!",
        0x2A => "#N/A",
        _ => return None,
    })
}

/// Decodes `rgce`. `cell` is the 0-based position the formula is evaluated
/// at, which the relative `PtgRefN`/`PtgAreaN` tokens of shared formulas are
/// offsets from.
///
/// Returns `None` for a token this decoder does not know or a malformed
/// stream: the cell then keeps its cached value without a formula, rather
/// than getting formula text that means something else.
pub(super) fn decode(
    rgce: &[u8],
    cell: (u32, u32),
    context: &FormulaContext<'_>,
) -> Option<String> {
    let dialect = context.dialect;
    let (cb, ab) = (dialect.cell_bytes(), dialect.area_bytes());
    // BIFF5 3D tokens: ixals, 8 reserved bytes, itabFirst, itabLast.
    let prefix3d = if dialect == Dialect::Biff5 { 14 } else { 2 };
    let mut stack: Vec<String> = Vec::new();
    let mut at = 0usize;
    while at < rgce.len() {
        let ptg = rgce[at];
        at += 1;
        // Reference and value tokens come in reference, value and array
        // classes (0x2X, 0x4X, 0x6X); the text is the same for each.
        let base = if ptg >= 0x20 {
            (ptg & 0x1F) | 0x20
        } else {
            ptg
        };
        match base {
            0x03..=0x11 => {
                let right = stack.pop()?;
                let left = stack.pop()?;
                let op = [
                    "+", "-", "*", "/", "^", "&", "<", "<=", "=", ">=", ">", "<>", " ", ",", ":",
                ][usize::from(ptg - 0x03)];
                stack.push(format!("{left}{op}{right}"));
            }
            0x12 => {
                let operand = stack.pop()?;
                stack.push(format!("+{operand}"));
            }
            0x13 => {
                let operand = stack.pop()?;
                stack.push(format!("-{operand}"));
            }
            0x14 => {
                let operand = stack.pop()?;
                stack.push(format!("{operand}%"));
            }
            0x15 => {
                let operand = stack.pop()?;
                stack.push(format!("({operand})"));
            }
            0x16 => stack.push(String::new()),
            0x17 => {
                let text = match dialect {
                    Dialect::Xlsb => {
                        let count = usize::from(u16_at(rgce, at)?);
                        let end = at + 2 + count * 2;
                        let text = utf16(rgce.get(at + 2..end)?);
                        at = end;
                        text
                    }
                    Dialect::Biff5 => {
                        let count = usize::from(*rgce.get(at)?);
                        let end = at + 1 + count;
                        let text =
                            super::xls::decode_codepage(rgce.get(at + 1..end)?, context.codepage)
                                .ok()?;
                        at = end;
                        text
                    }
                    Dialect::Biff8 => {
                        let count = usize::from(*rgce.get(at)?);
                        let wide = rgce.get(at + 1)? & 1 != 0;
                        let start = at + 2;
                        if wide {
                            let end = start + count * 2;
                            let text = utf16(rgce.get(start..end)?);
                            at = end;
                            text
                        } else {
                            let end = start + count;
                            let text = rgce
                                .get(start..end)?
                                .iter()
                                .map(|&b| char::from(b))
                                .collect();
                            at = end;
                            text
                        }
                    }
                };
                stack.push(format!("\"{}\"", text.replace('"', "\"\"")));
            }
            0x18 => return None, // PtgExtend (structured references, …)
            0x19 => {
                let kind = *rgce.get(at)?;
                at += 1;
                match kind {
                    // PtgAttrChoose: a jump table of (count + 1) offsets.
                    0x04 => {
                        let count = usize::from(u16_at(rgce, at)?);
                        at += 2 + (count + 1) * 2;
                    }
                    // PtgAttrSum: SUM with a single argument.
                    0x10 => {
                        let operand = stack.pop()?;
                        stack.push(format!("SUM({operand})"));
                        at += 2;
                    }
                    // Semi(volatile), If, Goto, Baxcel, Space, SpaceSemi:
                    // no effect on the text.
                    0x01 | 0x02 | 0x08 | 0x20 | 0x21 | 0x40 | 0x41 => at += 2,
                    _ => return None,
                }
            }
            0x1C => {
                stack.push(error_text(*rgce.get(at)?)?.to_string());
                at += 1;
            }
            0x1D => {
                let value = *rgce.get(at)?;
                stack.push(if value != 0 { "TRUE" } else { "FALSE" }.to_string());
                at += 1;
            }
            0x1E => {
                stack.push(u16_at(rgce, at)?.to_string());
                at += 2;
            }
            0x1F => {
                stack.push(format_number(f64_at(rgce, at)?));
                at += 8;
            }
            // PtgArray: the constant values sit in the extra data after the
            // tokens, which is not decoded here.
            0x20 => return None,
            0x21 => {
                let index = usize::from(u16_at(rgce, at)?);
                at += 2;
                let (name, argc) = *FTAB.get(index)?;
                if argc >= 128 {
                    return None;
                }
                push_call(&mut stack, name, usize::from(argc))?;
            }
            0x22 => {
                let argc = usize::from(*rgce.get(at)?);
                let index = usize::from(u16_at(rgce, at + 1)? & 0x7FFF);
                at += 3;
                if index == 255 {
                    // A user-defined or newer function: its name is the
                    // first operand (a `PtgName`/`PtgNameX` such as
                    // `_xlfn.XLOOKUP`).
                    if argc == 0 || stack.len() < argc {
                        return None;
                    }
                    let args = stack.split_off(stack.len() - (argc - 1));
                    let name = stack.pop()?;
                    if name.is_empty() {
                        return None;
                    }
                    stack.push(format!("{name}({})", args.join(",")));
                } else {
                    let (name, _) = *FTAB.get(index)?;
                    push_call(&mut stack, name, argc)?;
                }
            }
            0x23 => {
                let index = match dialect {
                    Dialect::Xlsb => u32_at(rgce, at)? as usize,
                    Dialect::Biff8 | Dialect::Biff5 => usize::from(u16_at(rgce, at)?),
                };
                // BIFF5 follows the index with 12 unused bytes.
                at += if dialect == Dialect::Biff5 { 14 } else { 4 };
                stack.push(context.names.get(index.checked_sub(1)?)?.clone());
            }
            0x24 | 0x2C => {
                let (row, col) = dialect.read_cell(rgce, at)?;
                at += cb;
                stack.push(cell_ref(dialect, row, col, cell, base == 0x2C)?);
            }
            0x25 | 0x2D => {
                let (r1, r2, c1, c2) = dialect.read_area(rgce, at)?;
                at += ab;
                stack.push(area_ref(dialect, r1, r2, c1, c2, cell, base == 0x2D)?);
            }
            // PtgMemArea, PtgMemErr, PtgMemNoMem: 4 unused bytes and the
            // length of the reference subexpression that follows, which is
            // decoded as ordinary tokens.
            0x26..=0x28 => at += 6,
            // PtgMemFunc: the same without the unused bytes.
            0x29 => at += 2,
            0x2A => {
                at += cb;
                stack.push("#REF!".to_string());
            }
            0x2B => {
                at += ab;
                stack.push("#REF!".to_string());
            }
            0x39 if dialect == Dialect::Biff5 => return None,
            0x39 => {
                // PtgNameX: an external name, here an add-in or newer
                // function name used as a `PtgFuncVar` 255 operand.
                let ixti = usize::from(u16_at(rgce, at)?);
                let index = usize::from(u16_at(rgce, at + 2)?);
                at += 6;
                let names = context.extern_names.get(ixti)?;
                stack.push(names.get(index.checked_sub(1)?)?.clone());
            }
            0x3A => {
                let sheet = sheet_3d(context, rgce, at)?;
                let (row, col) = dialect.read_cell(rgce, at + prefix3d)?;
                at += prefix3d + cb;
                stack.push(format!(
                    "{sheet}!{}",
                    cell_ref(dialect, row, col, cell, false)?
                ));
            }
            0x3B => {
                let sheet = sheet_3d(context, rgce, at)?;
                let (r1, r2, c1, c2) = dialect.read_area(rgce, at + prefix3d)?;
                at += prefix3d + ab;
                stack.push(format!(
                    "{sheet}!{}",
                    area_ref(dialect, r1, r2, c1, c2, cell, false)?
                ));
            }
            0x3C => {
                let sheet = sheet_3d(context, rgce, at)?;
                at += prefix3d + cb;
                stack.push(format!("{sheet}!#REF!"));
            }
            0x3D => {
                let sheet = sheet_3d(context, rgce, at)?;
                at += prefix3d + ab;
                stack.push(format!("{sheet}!#REF!"));
            }
            // PtgExp outside a lone-token formula, PtgTbl (data tables) and
            // anything unknown.
            _ => return None,
        }
        if at > rgce.len() {
            return None;
        }
    }
    if stack.len() == 1 { stack.pop() } else { None }
}

fn push_call(stack: &mut Vec<String>, name: &str, argc: usize) -> Option<()> {
    if stack.len() < argc {
        return None;
    }
    let args = stack.split_off(stack.len() - argc);
    stack.push(format!("{name}({})", args.join(",")));
    Some(())
}

/// The sheet qualifier of a 3D token whose operands start at `at`: an
/// `ixti` into the EXTERNSHEET list, or in BIFF5 a negative `ixals` (this
/// workbook; a positive one is another workbook) and the first and last
/// sheet indexes.
fn sheet_3d(context: &FormulaContext<'_>, rgce: &[u8], at: usize) -> Option<String> {
    if context.dialect != Dialect::Biff5 {
        return context.sheets.get(usize::from(u16_at(rgce, at)?))?.clone();
    }
    if u16_at(rgce, at)? as i16 >= 0 {
        return None;
    }
    let first = context
        .biff5_sheets
        .get(usize::from(u16_at(rgce, at + 10)?))?;
    let last = context
        .biff5_sheets
        .get(usize::from(u16_at(rgce, at + 12)?))?;
    Some(if first == last {
        sheet_qualifier(first)
    } else {
        sheet_span_qualifier(first, last)
    })
}

const ROW_RELATIVE: u16 = 0x8000;
const COL_RELATIVE: u16 = 0x4000;

/// Resolves one corner of a reference to a 0-based `(row, col)` plus its
/// relative flags. In the `N` forms (shared formulas) a relative row and
/// column are signed offsets from `cell` (row: 32 bits in `.xlsb`, 16 in
/// BIFF8; column: 14 bits in `.xlsb`, 8 in BIFF8) that wrap at the sheet's
/// edge.
fn resolve_corner(
    dialect: Dialect,
    row: u32,
    col: u16,
    cell: (u32, u32),
    offsets: bool,
) -> Option<(u32, u32, bool, bool)> {
    let row_rel = col & ROW_RELATIVE != 0;
    let col_rel = col & COL_RELATIVE != 0;
    let (col_bits, row_mod, col_mod) = match dialect {
        Dialect::Xlsb => (14, 1_048_576i64, 16_384i64),
        Dialect::Biff8 => (8, 65_536, 256),
        Dialect::Biff5 => (8, 16_384, 256),
    };
    let col_value = col & ((1u16 << col_bits) - 1);
    let mut r = row;
    let mut c = u32::from(col_value);
    if offsets {
        if row_rel {
            let delta = match dialect {
                Dialect::Xlsb => i64::from(row as i32),
                Dialect::Biff8 => i64::from(row as u16 as i16),
                // 14 bits, sign-extended
                Dialect::Biff5 => i64::from(((row as u16) << 2) as i16 >> 2),
            };
            r = (i64::from(cell.0) + delta).rem_euclid(row_mod) as u32;
        }
        if col_rel {
            let shift = 16 - col_bits;
            let delta = i64::from(((col_value << shift) as i16) >> shift);
            c = (i64::from(cell.1) + delta).rem_euclid(col_mod) as u32;
        }
    }
    (r <= dialect.max_row() && c <= dialect.max_col()).then_some((r, c, row_rel, col_rel))
}

fn cell_ref(
    dialect: Dialect,
    row: u32,
    col: u16,
    cell: (u32, u32),
    offsets: bool,
) -> Option<String> {
    let (r, c, row_rel, col_rel) = resolve_corner(dialect, row, col, cell, offsets)?;
    Some(format!(
        "{}{}{}{}",
        if col_rel { "" } else { "$" },
        super::column_letters(c + 1),
        if row_rel { "" } else { "$" },
        r + 1
    ))
}

/// An area, written as whole columns (`A:C`) or whole rows (`1:3`) when it
/// spans the full height or width of the sheet, as Excel writes it.
fn area_ref(
    dialect: Dialect,
    r1: u32,
    r2: u32,
    c1: u16,
    c2: u16,
    cell: (u32, u32),
    offsets: bool,
) -> Option<String> {
    let first = resolve_corner(dialect, r1, c1, cell, offsets)?;
    let last = resolve_corner(dialect, r2, c2, cell, offsets)?;
    let col = |c: u32, rel: bool| {
        format!(
            "{}{}",
            if rel { "" } else { "$" },
            super::column_letters(c + 1)
        )
    };
    let row = |r: u32, rel: bool| format!("{}{}", if rel { "" } else { "$" }, r + 1);
    if first.0 == 0 && last.0 == dialect.max_row() {
        return Some(format!("{}:{}", col(first.1, first.3), col(last.1, last.3)));
    }
    if first.1 == 0 && last.1 == dialect.max_col() {
        return Some(format!("{}:{}", row(first.0, first.2), row(last.0, last.2)));
    }
    Some(format!(
        "{}{}:{}{}",
        col(first.1, first.3),
        row(first.0, first.2),
        col(last.1, last.3),
        row(last.0, last.2)
    ))
}

/// A number constant as Excel writes it in formula text.
fn format_number(value: f64) -> String {
    if value.fract() == 0.0 && value.abs() < 1e15 {
        format!("{}", value as i64)
    } else {
        let text = format!("{value}");
        if text.contains('e') {
            format!("{value:E}")
        } else {
            text
        }
    }
}

/// `Name`, quoted with `'…'` when a formula needs it.
pub(super) fn sheet_qualifier(name: &str) -> String {
    if needs_quoting(name) {
        format!("'{}'", name.replace('\'', "''"))
    } else {
        name.to_string()
    }
}

/// `First:Last` for a reference that spans several sheets.
pub(super) fn sheet_span_qualifier(first: &str, last: &str) -> String {
    if needs_quoting(first) || needs_quoting(last) {
        format!(
            "'{}:{}'",
            first.replace('\'', "''"),
            last.replace('\'', "''")
        )
    } else {
        format!("{first}:{last}")
    }
}

fn needs_quoting(name: &str) -> bool {
    let mut chars = name.chars();
    match chars.next() {
        Some(c) if c.is_alphabetic() || c == '_' => {}
        _ => return true,
    }
    if !chars.all(|c| c.is_alphanumeric() || c == '_' || c == '.') {
        return true;
    }
    // A name that reads as a cell reference (`A1`, `XFD100`) or an R1C1
    // reference (`R1C1`, `R`, `C`) must be quoted.
    let upper = name.to_ascii_uppercase();
    let letters = upper.chars().take_while(char::is_ascii_alphabetic).count();
    let digits = &upper[letters..];
    let column = upper[..letters].bytes().fold(0u32, |n, b| {
        n.saturating_mul(26).saturating_add(u32::from(b - b'A' + 1))
    });
    if (1..=3).contains(&letters)
        && column <= 16_384
        && !digits.is_empty()
        && digits.chars().all(|c| c.is_ascii_digit())
    {
        return true;
    }
    upper == "TRUE"
        || upper == "FALSE"
        || upper == "R"
        || upper == "C"
        || upper.starts_with('R') && upper[1..].chars().all(|c| c.is_ascii_digit() || c == 'C')
}

#[cfg(test)]
mod tests {
    use super::*;

    fn context<'a>(
        dialect: Dialect,
        sheets: &'a [Option<String>],
        names: &'a [String],
    ) -> FormulaContext<'a> {
        FormulaContext {
            dialect,
            sheets,
            names,
            extern_names: &[],
            biff5_sheets: &[],
            codepage: 0,
        }
    }

    fn xlsb(
        sheets: &[Option<String>],
        names: &[String],
        rgce: &[u8],
        cell: (u32, u32),
    ) -> Option<String> {
        decode(rgce, cell, &context(Dialect::Xlsb, sheets, names))
    }

    fn biff8(rgce: &[u8], cell: (u32, u32)) -> Option<String> {
        decode(rgce, cell, &context(Dialect::Biff8, &[], &[]))
    }

    fn ref_token(ptg: u8, row: u32, col: u16) -> Vec<u8> {
        let mut t = vec![ptg];
        t.extend_from_slice(&row.to_le_bytes());
        t.extend_from_slice(&col.to_le_bytes());
        t
    }

    fn ref_token8(ptg: u8, row: u16, col: u16) -> Vec<u8> {
        let mut t = vec![ptg];
        t.extend_from_slice(&row.to_le_bytes());
        t.extend_from_slice(&col.to_le_bytes());
        t
    }

    #[test]
    fn decodes_operators_functions_and_references() {
        // SUM(A1:B2)*2 & "x""y"
        let mut rgce = vec![0x25];
        rgce.extend_from_slice(&0u32.to_le_bytes());
        rgce.extend_from_slice(&1u32.to_le_bytes());
        rgce.extend_from_slice(&(0xC000u16).to_le_bytes());
        rgce.extend_from_slice(&(0xC001u16).to_le_bytes());
        rgce.extend_from_slice(&[0x19, 0x10, 0, 0]); // AttrSum
        rgce.extend_from_slice(&[0x1E, 2, 0, 0x05]); // 2, *
        rgce.extend_from_slice(&[0x17, 3, 0]);
        for unit in "x\"y".encode_utf16() {
            rgce.extend_from_slice(&unit.to_le_bytes());
        }
        rgce.push(0x08); // &
        assert_eq!(
            xlsb(&[], &[], &rgce, (0, 0)).as_deref(),
            Some("SUM(A1:B2)*2&\"x\"\"y\"")
        );
    }

    #[test]
    fn decodes_shared_formula_offsets_and_absolute_refs() {
        // RefN one row up, same column, evaluated at C6.
        let rgce = ref_token(0x4C, (-1i32) as u32, 0xC000);
        assert_eq!(xlsb(&[], &[], &rgce, (5, 2)).as_deref(), Some("C5"));
        let rgce = ref_token(0x44, 1, 2);
        assert_eq!(xlsb(&[], &[], &rgce, (0, 0)).as_deref(), Some("$C$2"));
    }

    #[test]
    fn biff8_refs_strings_and_shared_offsets() {
        // A1 + "é" (compressed) in BIFF8.
        let mut rgce = ref_token8(0x44, 0, 0xC000);
        rgce.extend_from_slice(&[0x17, 1, 0, 0xE9, 0x03]);
        assert_eq!(biff8(&rgce, (0, 0)).as_deref(), Some("A1+\"é\""));
        // RefN: one row up, one column left of D10, as 16-bit and 8-bit
        // signed offsets.
        let rgce = ref_token8(0x4C, 0xFFFF, 0xC000 | 0x00FF);
        assert_eq!(biff8(&rgce, (9, 3)).as_deref(), Some("C9"));
        // A whole column in a 65,536-row sheet.
        let mut rgce = vec![0x25];
        for v in [0u16, 65_535, 1, 1] {
            rgce.extend_from_slice(&v.to_le_bytes());
        }
        assert_eq!(biff8(&rgce, (0, 0)).as_deref(), Some("$B:$B"));
    }

    #[test]
    fn biff5_refs_3d_spans_names_and_code_page_strings() {
        let sheets = ["Jan".to_string(), "Feb".to_string(), "My Data".to_string()];
        let names = ["Rate".to_string()];
        let context = FormulaContext {
            dialect: Dialect::Biff5,
            sheets: &[],
            names: &names,
            extern_names: &[],
            biff5_sheets: &sheets,
            codepage: 1252,
        };
        let ref3d = |ptg: u8, first: u16, last: u16| {
            let mut t = vec![ptg];
            t.extend_from_slice(&(-1i16).to_le_bytes()); // ixals: this workbook
            t.extend_from_slice(&[0; 8]);
            t.extend_from_slice(&first.to_le_bytes());
            t.extend_from_slice(&last.to_le_bytes());
            t
        };
        // SUM(Jan:Feb!B3) + 'My Data'!$A$1:$C$16384 * Rate & "€"
        let mut rgce = ref3d(0x3A, 0, 1);
        rgce.extend_from_slice(&(0xC000u16 | 2).to_le_bytes()); // B3, relative
        rgce.push(1);
        rgce.extend_from_slice(&[0x19, 0x10, 0, 0]); // AttrSum
        rgce.extend(ref3d(0x3B, 2, 2));
        rgce.extend_from_slice(&0u16.to_le_bytes());
        rgce.extend_from_slice(&16_383u16.to_le_bytes());
        rgce.extend_from_slice(&[0, 2]);
        rgce.push(0x23); // PtgName: index, then 12 unused bytes
        rgce.extend_from_slice(&1u16.to_le_bytes());
        rgce.extend_from_slice(&[0; 12]);
        rgce.extend_from_slice(&[0x05, 0x03]); // *, +
        rgce.extend_from_slice(&[0x17, 1, 0x80, 0x08]); // "€" in cp1252, &
        assert_eq!(
            decode(&rgce, (0, 0), &context).as_deref(),
            Some("SUM(Jan:Feb!B3)+'My Data'!$A:$C*Rate&\"€\"")
        );
        // RefN one row up and one column left of D10: a 14-bit row offset
        // packed with the flags, an 8-bit column.
        let rgce = [0x4C, 0xFF, 0xFF, 0xFF];
        assert_eq!(decode(&rgce, (9, 3), &context).as_deref(), Some("C9"));
        // A positive ixals is another workbook, which has no sheet name here.
        let mut rgce = ref3d(0x3A, 0, 0);
        rgce[1..3].copy_from_slice(&1i16.to_le_bytes());
        rgce.extend_from_slice(&[0, 0, 0]);
        assert_eq!(decode(&rgce, (0, 0), &context), None);
    }

    #[test]
    fn writes_whole_columns_and_quoted_sheets() {
        let sheets = [Some(sheet_qualifier("My Data"))];
        let mut rgce = vec![0x3B, 0, 0];
        rgce.extend_from_slice(&0u32.to_le_bytes());
        rgce.extend_from_slice(&1_048_575u32.to_le_bytes());
        rgce.extend_from_slice(&0u16.to_le_bytes());
        rgce.extend_from_slice(&2u16.to_le_bytes());
        assert_eq!(
            xlsb(&sheets, &[], &rgce, (0, 0)).as_deref(),
            Some("'My Data'!$A:$C")
        );
    }

    #[test]
    fn user_defined_function_takes_its_name_from_the_first_operand() {
        let names = ["_xlfn.XLOOKUP".to_string()];
        let mut rgce = vec![0x23, 1, 0, 0, 0];
        rgce.extend_from_slice(&ref_token(0x44, 0, 0xC000));
        rgce.extend_from_slice(&[0x22, 2, 0xFF, 0x00]);
        assert_eq!(
            xlsb(&[], &names, &rgce, (0, 0)).as_deref(),
            Some("_xlfn.XLOOKUP(A1)")
        );
        // The same through an add-in name (PtgNameX) in BIFF8.
        let extern_names = [vec!["_xlfn.IFS".to_string()]];
        let ctx = FormulaContext {
            dialect: Dialect::Biff8,
            sheets: &[],
            names: &[],
            extern_names: &extern_names,
            biff5_sheets: &[],
            codepage: 0,
        };
        let mut rgce = vec![0x39, 0, 0, 1, 0, 0, 0];
        rgce.extend_from_slice(&[0x1D, 1, 0x1E, 1, 0]);
        rgce.extend_from_slice(&[0x22, 3, 0xFF, 0x00]);
        assert_eq!(
            decode(&rgce, (0, 0), &ctx).as_deref(),
            Some("_xlfn.IFS(TRUE,1)")
        );
    }

    #[test]
    fn unknown_or_truncated_tokens_give_no_formula() {
        assert_eq!(xlsb(&[], &[], &[0x20, 0, 0], (0, 0)), None); // PtgArray
        assert_eq!(xlsb(&[], &[], &[0x44, 0, 0], (0, 0)), None);
        assert_eq!(xlsb(&[], &[], &[0x03], (0, 0)), None);
        assert_eq!(xlsb(&[], &[], &[0x1E, 1, 0, 0x1E, 2, 0], (0, 0)), None);
        assert_eq!(biff8(&[0x17, 4, 0, b'a'], (0, 0)), None);
    }

    #[test]
    fn sheet_names_that_need_quotes() {
        for name in ["My Data", "A1", "xfd100", "R1C1", "1st", "a-b", "R"] {
            assert!(needs_quoting(name), "{name}");
        }
        for name in ["Sheet1", "Data", "売上", "_x", "ABCD1"] {
            assert!(!needs_quoting(name), "{name}");
        }
    }
}
