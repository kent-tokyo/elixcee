//! Excel's file-format spelling of newer functions.
//!
//! Excel stores every function added after Excel 2007 with a `_xlfn.`
//! prefix in the XLSX (`_xlfn.XLOOKUP(...)`), `FILTER`/`SORT` as
//! `_xlfn._xlws.FILTER`, and `LET`/`LAMBDA` parameter names with `_xlpm.`.
//! A formula written without them opens as `#NAME?` until it is re-entered.
//! `to_file_formula` adds the prefixes to a formula typed in its user-facing
//! form; formulas already carrying them are left as they are.

/// Functions Excel writes with `_xlfn.` (Excel 2010 and later).
const XLFN: &[&str] = &[
    "ACOT",
    "ACOTH",
    "AGGREGATE",
    "ARABIC",
    "ARRAYTOTEXT",
    "BASE",
    "BETA.DIST",
    "BETA.INV",
    "BINOM.DIST",
    "BINOM.DIST.RANGE",
    "BINOM.INV",
    "BITAND",
    "BITLSHIFT",
    "BITOR",
    "BITRSHIFT",
    "BITXOR",
    "BYCOL",
    "BYROW",
    "CEILING.MATH",
    "CEILING.PRECISE",
    "CHISQ.DIST",
    "CHISQ.DIST.RT",
    "CHISQ.INV",
    "CHISQ.INV.RT",
    "CHISQ.TEST",
    "CHOOSECOLS",
    "CHOOSEROWS",
    "COMBINA",
    "CONCAT",
    "CONFIDENCE.NORM",
    "CONFIDENCE.T",
    "COT",
    "COTH",
    "COVARIANCE.P",
    "COVARIANCE.S",
    "CSC",
    "CSCH",
    "DAYS",
    "DECIMAL",
    "DROP",
    "ECMA.CEILING",
    "ENCODEURL",
    "ERF.PRECISE",
    "ERFC.PRECISE",
    "EXPAND",
    "EXPON.DIST",
    "F.DIST",
    "F.DIST.RT",
    "F.INV",
    "F.INV.RT",
    "F.TEST",
    "FIELDVALUE",
    "FILTERXML",
    "FLOOR.MATH",
    "FLOOR.PRECISE",
    "FORECAST.ETS",
    "FORECAST.ETS.CONFINT",
    "FORECAST.ETS.SEASONALITY",
    "FORECAST.ETS.STAT",
    "FORECAST.LINEAR",
    "FORMULATEXT",
    "GAMMA",
    "GAMMA.DIST",
    "GAMMA.INV",
    "GAMMALN.PRECISE",
    "GAUSS",
    "GROUPBY",
    "HSTACK",
    "HYPGEOM.DIST",
    "IFNA",
    "IFS",
    "IMAGE",
    "IMCOSH",
    "IMCOT",
    "IMCSC",
    "IMCSCH",
    "IMSEC",
    "IMSECH",
    "IMSINH",
    "IMTAN",
    "ISFORMULA",
    "ISOMITTED",
    "ISOWEEKNUM",
    "LAMBDA",
    "LET",
    "LOGNORM.DIST",
    "LOGNORM.INV",
    "MAKEARRAY",
    "MAP",
    "MAXIFS",
    "MINIFS",
    "MODE.MULT",
    "MODE.SNGL",
    "MUNIT",
    "NEGBINOM.DIST",
    "NETWORKDAYS.INTL",
    "NORM.DIST",
    "NORM.INV",
    "NORM.S.DIST",
    "NORM.S.INV",
    "NUMBERVALUE",
    "PDURATION",
    "PERCENTILE.EXC",
    "PERCENTILE.INC",
    "PERCENTOF",
    "PERCENTRANK.EXC",
    "PERCENTRANK.INC",
    "PERMUTATIONA",
    "PHI",
    "PIVOTBY",
    "POISSON.DIST",
    "QUARTILE.EXC",
    "QUARTILE.INC",
    "RANDARRAY",
    "RANK.AVG",
    "RANK.EQ",
    "REDUCE",
    "REGEXEXTRACT",
    "REGEXREPLACE",
    "REGEXTEST",
    "RRI",
    "SCAN",
    "SEC",
    "SECH",
    "SEQUENCE",
    "SHEET",
    "SHEETS",
    "SINGLE",
    "SKEW.P",
    "SORTBY",
    "STDEV.P",
    "STDEV.S",
    "STOCKHISTORY",
    "SWITCH",
    "T.DIST",
    "T.DIST.2T",
    "T.DIST.RT",
    "T.INV",
    "T.INV.2T",
    "T.TEST",
    "TAKE",
    "TEXTAFTER",
    "TEXTBEFORE",
    "TEXTJOIN",
    "TEXTSPLIT",
    "TOCOL",
    "TOROW",
    "TRANSLATE",
    "TRIMRANGE",
    "UNICHAR",
    "UNICODE",
    "UNIQUE",
    "VALUETOTEXT",
    "VAR.P",
    "VAR.S",
    "VSTACK",
    "WEBSERVICE",
    "WEIBULL.DIST",
    "WORKDAY.INTL",
    "WRAPCOLS",
    "WRAPROWS",
    "XLOOKUP",
    "XMATCH",
    "XOR",
    "Z.TEST",
];

/// Functions Excel writes as `_xlfn._xlws.NAME`.
const XLWS: &[&str] = &["FILTER", "SORT"];

#[derive(Debug, PartialEq)]
enum Token<'a> {
    /// Text copied as-is (operators, numbers, strings, quoted sheet names).
    Raw(&'a str),
    /// An identifier; `call` when followed (after spaces) by `(`.
    Ident { text: &'a str, call: bool },
}

fn tokenize(src: &str) -> Vec<Token<'_>> {
    let bytes = src.as_bytes();
    let mut out = Vec::new();
    let mut i = 0;
    let mut raw_start = 0;
    while i < bytes.len() {
        let b = bytes[i];
        if b == b'"' || b == b'\'' {
            // String literal or quoted sheet name; doubled quote escapes.
            i += 1;
            while i < bytes.len() {
                if bytes[i] == b {
                    if bytes.get(i + 1) == Some(&b) {
                        i += 2;
                        continue;
                    }
                    break;
                }
                i += 1;
            }
            i += 1;
            continue;
        }
        if b == b'[' {
            // Structured reference / external book: copy verbatim.
            let mut depth = 0;
            while i < bytes.len() {
                match bytes[i] {
                    b'[' => depth += 1,
                    b']' => {
                        depth -= 1;
                        if depth == 0 {
                            break;
                        }
                    }
                    _ => {}
                }
                i += 1;
            }
            i += 1;
            continue;
        }
        let ident_start = b.is_ascii_alphabetic() || b == b'_' || b == b'\\';
        let after_word = i > 0 && (bytes[i - 1].is_ascii_alphanumeric() || bytes[i - 1] == b'$');
        if ident_start && !after_word {
            let start = i;
            while i < bytes.len()
                && (bytes[i].is_ascii_alphanumeric() || matches!(bytes[i], b'_' | b'.' | b'\\'))
            {
                i += 1;
            }
            let mut j = i;
            while j < bytes.len() && bytes[j] == b' ' {
                j += 1;
            }
            let call = bytes.get(j) == Some(&b'(');
            // A sheet qualifier (`Data!`) or anything glued to `$`/digits
            // after it isn't a name we rewrite.
            let qualifier = bytes.get(i) == Some(&b'!');
            if raw_start < start {
                out.push(Token::Raw(&src[raw_start..start]));
            }
            if qualifier {
                out.push(Token::Raw(&src[start..i]));
            } else {
                out.push(Token::Ident {
                    text: &src[start..i],
                    call,
                });
            }
            raw_start = i;
            continue;
        }
        i += 1;
    }
    if raw_start < src.len() {
        out.push(Token::Raw(&src[raw_start..]));
    }
    out
}

fn is_cell_ref(word: &str) -> bool {
    let w = word.trim_start_matches('$');
    let letters = w.chars().take_while(|c| c.is_ascii_alphabetic()).count();
    let rest = w[letters..].trim_start_matches('$');
    (1..=3).contains(&letters) && !rest.is_empty() && rest.chars().all(|c| c.is_ascii_digit())
}

/// Names bound by `LET(name, value, ..., calc)` and `LAMBDA(p1, ..., body)`
/// calls anywhere in the formula (upper-cased).
fn bound_names(tokens: &[Token<'_>]) -> Vec<String> {
    let mut names = Vec::new();
    for (k, tok) in tokens.iter().enumerate() {
        let Token::Ident { text, call: true } = tok else {
            continue;
        };
        let upper = strip_prefixes(text).to_ascii_uppercase();
        let is_let = upper == "LET";
        if !is_let && upper != "LAMBDA" {
            continue;
        }
        // Walk the call's top-level arguments.
        let mut depth = 0i32;
        let mut arg_index = 0usize;
        let mut arg_first_ident: Option<&str> = None;
        let mut arg_token_count = 0usize;
        let mut params: Vec<(usize, String)> = Vec::new();
        for t in &tokens[k + 1..] {
            match t {
                Token::Raw(raw) => {
                    for ch in raw.chars() {
                        match ch {
                            '(' | '{' => {
                                depth += 1;
                            }
                            ')' | '}' => {
                                depth -= 1;
                                if depth == 0 {
                                    if let Some(name) = arg_first_ident.take()
                                        && arg_token_count == 1
                                    {
                                        params.push((arg_index, name.to_ascii_uppercase()));
                                    }
                                    break;
                                }
                            }
                            ',' if depth == 1 => {
                                if let Some(name) = arg_first_ident.take()
                                    && arg_token_count == 1
                                {
                                    params.push((arg_index, name.to_ascii_uppercase()));
                                }
                                arg_index += 1;
                                arg_token_count = 0;
                            }
                            c if !c.is_whitespace() && depth == 1 => arg_token_count += 1,
                            _ => {}
                        }
                    }
                    if depth == 0 && arg_index > 0 || depth < 0 {
                        break;
                    }
                }
                Token::Ident { text, .. } => {
                    if depth == 1 {
                        if arg_token_count == 0 {
                            arg_first_ident = Some(strip_prefixes(text));
                        }
                        arg_token_count += 1;
                    }
                }
            }
            if depth == 0 && arg_index > 0 {
                break;
            }
        }
        let last = arg_index;
        for (index, name) in params {
            // LET: names at even positions except the final calculation;
            // LAMBDA: every argument but the last (the body).
            let is_param = if is_let {
                index % 2 == 0 && index < last
            } else {
                index < last
            };
            if is_param && !is_cell_ref(&name) {
                names.push(name);
            }
        }
    }
    names
}

fn strip_prefixes(text: &str) -> &str {
    let mut t = text;
    loop {
        let upper = t.get(..6).map(|p| p.to_ascii_uppercase());
        match upper.as_deref() {
            Some("_XLFN.") | Some("_XLWS.") | Some("_XLPM.") => t = &t[6..],
            _ => return t,
        }
    }
}

/// Adds the `_xlfn.`/`_xlws.`/`_xlpm.` prefixes Excel expects in the file.
/// `formula` has no leading `=`.
pub fn to_file_formula(formula: &str) -> String {
    let rewritten;
    let formula = if formula.bytes().any(|b| b == b'@' || b == b'#') {
        rewritten = spill_and_intersection_to_functions(formula);
        rewritten.as_str()
    } else {
        formula
    };
    if !formula.bytes().any(|b| b == b'(') {
        return formula.to_string();
    }
    let tokens = tokenize(formula);
    let params = bound_names(&tokens);
    let mut out = String::with_capacity(formula.len() + 16);
    for tok in &tokens {
        match tok {
            Token::Raw(raw) => out.push_str(raw),
            Token::Ident { text, call } => {
                let bare = strip_prefixes(text);
                let upper = bare.to_ascii_uppercase();
                if *call {
                    if text.len() != bare.len() {
                        out.push_str(text); // already prefixed
                    } else if XLWS.contains(&upper.as_str()) {
                        out.push_str("_xlfn._xlws.");
                        out.push_str(bare);
                    } else if XLFN.contains(&upper.as_str()) {
                        out.push_str("_xlfn.");
                        out.push_str(bare);
                    } else {
                        out.push_str(text);
                    }
                } else if text.len() == bare.len() && params.contains(&upper) {
                    out.push_str("_xlpm.");
                    out.push_str(bare);
                } else {
                    out.push_str(text);
                }
            }
        }
    }
    out
}

/// Length of a reference-like operand at `bytes[i..]`: an optional sheet
/// qualifier (`Sheet1!`, `'My Sheet'!`) followed by name/reference
/// characters (`$A$1:B9`, `Table`, `Data!A:A`).
fn reference_len(bytes: &[u8], i: usize) -> usize {
    let mut j = i;
    if bytes.get(j) == Some(&b'\'') {
        j += 1;
        while j < bytes.len() {
            if bytes[j] == b'\'' {
                if bytes.get(j + 1) == Some(&b'\'') {
                    j += 2;
                    continue;
                }
                break;
            }
            j += 1;
        }
        if bytes.get(j + 1) != Some(&b'!') {
            return 0;
        }
        j += 2;
    }
    while j < bytes.len()
        && (bytes[j].is_ascii_alphanumeric()
            || matches!(bytes[j], b'_' | b'.' | b'$' | b':' | b'!'))
    {
        j += 1;
    }
    j - i
}

/// Excel's file form of the two dynamic-array operators: `A1#` is
/// `_xlfn.ANCHORARRAY(A1)` and `@x` is `_xlfn.SINGLE(x)`. Strings and
/// bracketed structured references (`Table1[@Col]`) are left alone.
fn spill_and_intersection_to_functions(src: &str) -> String {
    let bytes = src.as_bytes();
    let mut out = String::with_capacity(src.len() + 24);
    let mut i = 0;
    // Start of the reference-like run ending at `i` (for `A1#`).
    let mut run_start: Option<usize> = None;
    while i < bytes.len() {
        let b = bytes[i];
        match b {
            b'"' => {
                let start = i;
                i += 1;
                while i < bytes.len() {
                    if bytes[i] == b'"' {
                        if bytes.get(i + 1) == Some(&b'"') {
                            i += 2;
                            continue;
                        }
                        break;
                    }
                    i += 1;
                }
                i = (i + 1).min(bytes.len());
                out.push_str(&src[start..i]);
                run_start = None;
            }
            b'[' => {
                let start = i;
                let mut depth = 0;
                while i < bytes.len() {
                    match bytes[i] {
                        b'[' => depth += 1,
                        b']' => {
                            depth -= 1;
                            if depth == 0 {
                                break;
                            }
                        }
                        _ => {}
                    }
                    i += 1;
                }
                i = (i + 1).min(bytes.len());
                out.push_str(&src[start..i]);
                run_start = None;
            }
            b'#' if run_start.is_some()
                && !matches!(bytes.get(i + 1), Some(c) if c.is_ascii_alphanumeric() || *c == b'/') =>
            {
                let start = run_start.take().unwrap_or(i);
                let reference = out.split_off(out.len() - (i - start));
                out.push_str("_xlfn.ANCHORARRAY(");
                out.push_str(&reference);
                out.push(')');
                i += 1;
            }
            b'@' => {
                i += 1;
                let len = reference_len(bytes, i);
                let mut end = i + len;
                if bytes.get(end) == Some(&b'(') {
                    let mut depth = 0;
                    while end < bytes.len() {
                        match bytes[end] {
                            b'(' => depth += 1,
                            b')' => {
                                depth -= 1;
                                if depth == 0 {
                                    end += 1;
                                    break;
                                }
                            }
                            b'"' => {
                                end += 1;
                                while end < bytes.len() && bytes[end] != b'"' {
                                    end += 1;
                                }
                            }
                            _ => {}
                        }
                        end += 1;
                    }
                }
                if end == i {
                    out.push('@');
                    continue;
                }
                let inner = spill_and_intersection_to_functions(&src[i..end.min(bytes.len())]);
                out.push_str("_xlfn.SINGLE(");
                out.push_str(&inner);
                out.push(')');
                i = end.min(bytes.len());
                run_start = None;
            }
            b'\'' if run_start.is_none() => {
                let len = reference_len(bytes, i);
                if len == 0 {
                    out.push('\'');
                    i += 1;
                } else {
                    run_start = Some(i);
                    out.push_str(&src[i..i + len]);
                    i += len;
                }
            }
            _ => {
                let is_ref_char =
                    b.is_ascii_alphanumeric() || matches!(b, b'_' | b'.' | b'$' | b':' | b'!');
                if is_ref_char {
                    if run_start.is_none() {
                        run_start = Some(i);
                    }
                } else {
                    run_start = None;
                }
                let ch = src[i..].chars().next().unwrap_or_default();
                out.push(ch);
                i += ch.len_utf8();
            }
        }
    }
    out
}

#[cfg(test)]
mod tests {
    use super::to_file_formula;

    #[test]
    fn prefixes_newer_functions_only() {
        let cases = [
            ("SUM(A1:A3)", "SUM(A1:A3)"),
            ("XLOOKUP(1,A1:A3,B1:B3)", "_xlfn.XLOOKUP(1,A1:A3,B1:B3)"),
            (
                "IFERROR(XLOOKUP(1,A:A,B:B),0)",
                "IFERROR(_xlfn.XLOOKUP(1,A:A,B:B),0)",
            ),
            ("FILTER(A1:A9,A1:A9>1)", "_xlfn._xlws.FILTER(A1:A9,A1:A9>1)"),
            (
                "SORT(UNIQUE(A1:A9))",
                "_xlfn._xlws.SORT(_xlfn.UNIQUE(A1:A9))",
            ),
            (
                "_xlfn.XLOOKUP(1,A1:A3,B1:B3)",
                "_xlfn.XLOOKUP(1,A1:A3,B1:B3)",
            ),
            (
                "TEXTJOIN(\",\",TRUE,A1:A3)",
                "_xlfn.TEXTJOIN(\",\",TRUE,A1:A3)",
            ),
            ("\"XLOOKUP(\"&A1", "\"XLOOKUP(\"&A1"),
            (
                "'IFS Data'!A1+IFS(A1>0,1)",
                "'IFS Data'!A1+_xlfn.IFS(A1>0,1)",
            ),
            (
                "STDEV.S(A1:A9)+STDEV(A1:A9)",
                "_xlfn.STDEV.S(A1:A9)+STDEV(A1:A9)",
            ),
            (
                "CONCAT(A1,B1)&CONCATENATE(A1)",
                "_xlfn.CONCAT(A1,B1)&CONCATENATE(A1)",
            ),
            ("Table1[Amount]", "Table1[Amount]"),
            ("SUM(Table1[XLOOKUP])", "SUM(Table1[XLOOKUP])"),
        ];
        for (input, want) in cases {
            assert_eq!(to_file_formula(input), want, "{input}");
        }
    }

    #[test]
    fn writes_spill_and_intersection_operators_as_functions() {
        let cases = [
            ("SUM(A1#)", "SUM(_xlfn.ANCHORARRAY(A1))"),
            ("ROWS(Sheet2!$B$2#)", "ROWS(_xlfn.ANCHORARRAY(Sheet2!$B$2))"),
            ("SUM('My Data'!A1#)", "SUM(_xlfn.ANCHORARRAY('My Data'!A1))"),
            ("@A1:A9+1", "_xlfn.SINGLE(A1:A9)+1"),
            ("@INDEX(A:A,2)", "_xlfn.SINGLE(INDEX(A:A,2))"),
            ("IFERROR(#N/A,0)", "IFERROR(#N/A,0)"),
            ("A1&\"#@\"", "A1&\"#@\""),
            ("SUM(Table1[@Amount])", "SUM(Table1[@Amount])"),
            ("_xlfn.ANCHORARRAY(A1)", "_xlfn.ANCHORARRAY(A1)"),
        ];
        for (input, want) in cases {
            assert_eq!(to_file_formula(input), want, "{input}");
        }
    }

    #[test]
    fn prefixes_let_and_lambda_parameters() {
        assert_eq!(
            to_file_formula("LET(x,A1*2,y,x+1,x*y)"),
            "_xlfn.LET(_xlpm.x,A1*2,_xlpm.y,_xlpm.x+1,_xlpm.x*_xlpm.y)"
        );
        assert_eq!(
            to_file_formula("MAP(A1:A3,LAMBDA(v,v*2))"),
            "_xlfn.MAP(A1:A3,_xlfn.LAMBDA(_xlpm.v,_xlpm.v*2))"
        );
        assert_eq!(
            to_file_formula("LET(rate,0.1,SUM(A1:A3)*rate)"),
            "_xlfn.LET(_xlpm.rate,0.1,SUM(A1:A3)*_xlpm.rate)"
        );
        // Already in file form: untouched.
        assert_eq!(
            to_file_formula("_xlfn.LET(_xlpm.x,1,_xlpm.x+1)"),
            "_xlfn.LET(_xlpm.x,1,_xlpm.x+1)"
        );
    }
}
