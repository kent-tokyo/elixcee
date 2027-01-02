//! Excel number-format codes, as used by the `TEXT` worksheet function.
//!
//! Covers the parts of the format-code language real workbooks use: up to
//! four `;`-separated sections (positive; negative; zero; text) with optional
//! `[>100]`-style conditions, digit placeholders `0 # ?`, the decimal point,
//! the thousands separator and trailing-comma scaling, `%`, scientific
//! `E+00`, simple fractions `# ?/?`, quoted/escaped literals, `_x` spacing,
//! `*x` fill (ignored), colors (ignored), `[$€-407]` currency symbols, `@`,
//! `General`, and dates/times including `AM/PM`, elapsed `[h]:mm`, and
//! fractional seconds. Locale is en-US (`.` decimal, `,` grouping, English
//! month and day names), plus the Japanese calendar: era names `g`/`gg`/`ggg`
//! and era years `e`/`ee` (`[$-ja-JP-x-gannen]` shows year one as 元), and
//! `[DBNum1]` kanji numerals in dates and times. A `[$-40E]` / `[$-hu-HU]`
//! tag switches month and day names and the AM/PM marker to Japanese,
//! Chinese, Korean or one of 23 European languages (numbers keep `.` and
//! `,`, as in Excel, where separators follow the system, not the tag).

use super::FormulaLocale;
use super::numfmt_locales::{EU_LOCALES, EuNames};
use crate::types::serial_to_ymd;

const MONTHS: [&str; 12] = [
    "January",
    "February",
    "March",
    "April",
    "May",
    "June",
    "July",
    "August",
    "September",
    "October",
    "November",
    "December",
];
const DAYS: [&str; 7] = [
    "Sunday",
    "Monday",
    "Tuesday",
    "Wednesday",
    "Thursday",
    "Friday",
    "Saturday",
];

#[derive(Debug, Clone, PartialEq)]
enum Tok {
    Lit(String),
    Zero,
    Hash,
    Question,
    Point,
    Comma,
    Percent,
    Exp {
        plus: bool,
        lower: bool,
    },
    Slash,
    At,
    General,
    // date/time
    Year(usize),
    Month(usize),
    Minute(usize),
    Day(usize),
    Hour(usize),
    Second(usize),
    FracSecond(usize),
    AmPm {
        long: bool,
        upper: bool,
    },
    Elapsed(char, usize),
    /// Japanese era name: `g` (R), `gg` (令), `ggg` (令和).
    Era(usize),
    /// Year within the Japanese era: `e` (1), `ee` (01).
    EraYear(usize),
    /// Japanese weekday: `aaa` (水), `aaaa` (水曜日).
    JpWeekday(bool),
    /// Chinese or Korean AM/PM marker written out: `上午/下午`, `오전/오후`.
    CjkAmPm(&'static str, &'static str),
}

/// Locale picked by a `[$-411]`-style tag: it changes month and day names
/// and the AM/PM marker the way Excel shows them in that language.
#[derive(Debug, Clone, Copy, PartialEq)]
enum Locale {
    En,
    Ja,
    ZhCn,
    ZhTw,
    Ko,
    /// A European language: an index into [`EU_LOCALES`].
    Eu(u8),
}

impl Locale {
    fn from_tag(tag: &str) -> Option<Locale> {
        // `[$-411]`, `[$-ja-JP]`, `[$-ja-JP-x-gannen]`, `[$-1030411]`
        // (calendar in the high bytes, language id in the low 16 bits).
        let tag = tag.to_ascii_lowercase();
        if let Ok(lcid) = u32::from_str_radix(&tag, 16) {
            return match lcid & 0xFFFF {
                0x0411 => Some(Locale::Ja),
                0x0804 | 0x1004 => Some(Locale::ZhCn),
                0x0404 | 0x0C04 | 0x1404 => Some(Locale::ZhTw),
                0x0412 => Some(Locale::Ko),
                0x0409 | 0x0809 | 0xF800 | 0xF400 => Some(Locale::En),
                id => EU_LOCALES
                    .iter()
                    .position(|names| names.lcid == id)
                    .map(|i| Locale::Eu(i as u8)),
            };
        }
        let lang = tag.split('-').take(2).collect::<Vec<_>>().join("-");
        match lang.as_str() {
            "ja-jp" | "ja" => Some(Locale::Ja),
            "zh-cn" | "zh-sg" | "zh" => Some(Locale::ZhCn),
            "zh-tw" | "zh-hk" | "zh-mo" => Some(Locale::ZhTw),
            "ko-kr" | "ko" => Some(Locale::Ko),
            // `[$-hu-HU]` or `[$-hu]`; `pt` alone is ambiguous (pt-PT, pt-BR).
            lang => EU_LOCALES
                .iter()
                .position(|names| {
                    names.tag == lang || (lang != "pt" && names.tag.split('-').next() == Some(lang))
                })
                .map(|i| Locale::Eu(i as u8)),
        }
    }

    fn eu(self) -> Option<&'static EuNames> {
        match self {
            Locale::Eu(i) => EU_LOCALES.get(usize::from(i)),
            _ => None,
        }
    }

    /// `mmmmm`: the first letter of the month name.
    fn month_initial(self, m: usize) -> String {
        match self.eu() {
            Some(names) => names.months[m].chars().take(1).collect(),
            None => MONTHS[m][..1].to_string(),
        }
    }

    fn month(self, m: usize, long: bool) -> String {
        const ZH: [&str; 12] = [
            "一月",
            "二月",
            "三月",
            "四月",
            "五月",
            "六月",
            "七月",
            "八月",
            "九月",
            "十月",
            "十一月",
            "十二月",
        ];
        match (self, long) {
            (Locale::En, true) => MONTHS[m].to_string(),
            (Locale::En, false) => MONTHS[m][..3].to_string(),
            (Locale::Ja, _) | (Locale::ZhCn | Locale::ZhTw, false) => format!("{}月", m + 1),
            (Locale::ZhCn | Locale::ZhTw, true) => ZH[m].to_string(),
            (Locale::Ko, _) => format!("{}월", m + 1),
            (Locale::Eu(_), long) => {
                let names = self.eu().unwrap_or(&EU_LOCALES[0]);
                if long {
                    names.months[m]
                } else {
                    names.months_short[m]
                }
                .to_string()
            }
        }
    }

    fn weekday(self, w: usize, long: bool) -> String {
        const JA: [&str; 7] = ["日", "月", "火", "水", "木", "金", "土"];
        const ZH: [&str; 7] = ["日", "一", "二", "三", "四", "五", "六"];
        const KO: [&str; 7] = ["일", "월", "화", "수", "목", "금", "토"];
        match (self, long) {
            (Locale::En, true) => DAYS[w].to_string(),
            (Locale::En, false) => DAYS[w][..3].to_string(),
            (Locale::Ja, false) => JA[w].to_string(),
            (Locale::Ja, true) => format!("{}曜日", JA[w]),
            (Locale::ZhCn, false) => format!("周{}", ZH[w]),
            (Locale::ZhTw, false) => format!("週{}", ZH[w]),
            (Locale::ZhCn | Locale::ZhTw, true) => format!("星期{}", ZH[w]),
            (Locale::Ko, false) => KO[w].to_string(),
            (Locale::Ko, true) => format!("{}요일", KO[w]),
            (Locale::Eu(_), long) => {
                let names = self.eu().unwrap_or(&EU_LOCALES[0]);
                if long {
                    names.days[w]
                } else {
                    names.days_short[w]
                }
                .to_string()
            }
        }
    }

    fn am_pm(self) -> Option<(&'static str, &'static str)> {
        match self {
            Locale::Ja => Some(("午前", "午後")),
            Locale::ZhCn | Locale::ZhTw => Some(("上午", "下午")),
            Locale::Ko => Some(("오전", "오후")),
            Locale::Eu(_) => self.eu().and_then(|names| names.am_pm),
            Locale::En => None,
        }
    }
}

struct Section {
    toks: Vec<Tok>,
    cond: Option<(String, f64)>,
    /// `[DBNum1]`: date and time numbers in kanji (二〇一九, 十五).
    kanji: bool,
    /// `[$-ja-JP-x-gannen]`: the first year of an era is 元.
    gannen: bool,
    /// `[DBNum1]`..`[DBNum3]` for plain numbers: kanji (千二百三十四),
    /// formal kanji (壱阡弐百参拾四), full-width digits (１２３４).
    dbnum: u8,
    locale: Locale,
}

/// Japanese eras Excel knows, latest first: start serial (1900 system), and
/// the `g`, `gg` and `ggg` names.
const ERAS: [(i64, &str, &str, &str); 5] = [
    (43_586, "R", "令", "令和"), // 2019-05-01
    (32_516, "H", "平", "平成"), // 1989-01-08
    (9_856, "S", "昭", "昭和"),  // 1926-12-25
    (4_595, "T", "大", "大正"),  // 1912-07-30
    (i64::MIN, "M", "明", "明治"),
];
const ERA_START_YEARS: [i32; 5] = [2019, 1989, 1926, 1912, 1868];

/// Whether `code` formats numbers as dates or times (its first section has
/// a date or time part), the way Excel decides a cell holds a date.
pub fn is_date_format(code: &str) -> bool {
    split_sections(code)
        .first()
        .and_then(|section| parse_section(section, FormulaLocale::EnUs))
        .is_some_and(|section| is_date_time(&section.toks))
}

/// Format `n` with an Excel number-format code.
pub fn format_number(n: f64, code: &str) -> String {
    NumberFormat::parse(code, FormulaLocale::EnUs)
        .and_then(|format| format.number(n))
        .unwrap_or_else(|| "#".repeat(8))
}

/// One past the last serial Excel can show as a date (31-Dec-9999).
const MAX_DATE_SERIAL: f64 = 2_958_466.0;

/// Format text with an Excel number-format code.
pub fn format_text(text: &str, code: &str) -> String {
    NumberFormat::parse(code, FormulaLocale::EnUs)
        .map_or_else(|| text.to_string(), |format| format.text(text))
}

pub struct NumberFormat(Vec<Section>);

impl NumberFormat {
    pub fn parse(code: &str, language: FormulaLocale) -> Option<Self> {
        split_sections(code)
            .iter()
            .map(|section| parse_section(section, language))
            .collect::<Option<Vec<_>>>()
            .map(Self)
    }

    /// Returns `None` if a date/time section gets an out-of-range serial.
    pub fn number(&self, n: f64) -> Option<String> {
        if let [only] = self.0.as_slice()
            && let Some((op, limit)) = &only.cond
            && !compare(n, op, *limit)
        {
            return Some(general(n));
        }
        let (section, value, show_minus) = choose_section(&self.0, n);
        if is_date_time(&section.toks) {
            let serial = if show_minus { -value } else { value };
            if !(0.0..MAX_DATE_SERIAL).contains(&serial) {
                return None;
            }
        }
        Some(render(section, value, show_minus))
    }

    /// Only a section containing `@` (or the fourth section) formats text.
    pub fn text(&self, text: &str) -> String {
        let section = self
            .0
            .get(3)
            .or_else(|| self.0.iter().find(|s| s.toks.contains(&Tok::At)));
        let Some(section) = section else {
            return text.to_string();
        };
        let mut out = String::new();
        for tok in &section.toks {
            match tok {
                Tok::At => out.push_str(text),
                Tok::Lit(s) => out.push_str(s),
                _ => {}
            }
        }
        out
    }
}

fn choose_section(sections: &[Section], n: f64) -> (&Section, f64, bool) {
    if sections.iter().any(|s| s.cond.is_some()) {
        // Conditional sections: the first matching condition wins; a
        // section without a condition is the fallback.
        for s in sections.iter().take(2) {
            if let Some((op, limit)) = &s.cond
                && compare(n, op, *limit)
            {
                return (s, n.abs(), n < 0.0 && sections.len() == 1);
            }
        }
        let fallback = sections
            .iter()
            .take(3)
            .find(|s| s.cond.is_none())
            .unwrap_or(&sections[0]);
        return (fallback, n.abs(), n < 0.0);
    }
    let numeric: Vec<&Section> = sections
        .iter()
        .take(3)
        .filter(|s| !(s.toks.contains(&Tok::At) && s.toks.len() == 1))
        .collect();
    let numeric = if numeric.is_empty() {
        sections.iter().take(1).collect()
    } else {
        numeric
    };
    if n < 0.0 && numeric.len() >= 2 {
        (numeric[1], -n, false)
    } else if n == 0.0 && numeric.len() >= 3 {
        (numeric[2], 0.0, false)
    } else {
        (numeric[0], n.abs(), n < 0.0)
    }
}

fn compare(n: f64, op: &str, limit: f64) -> bool {
    match op {
        "<" => n < limit,
        "<=" => n <= limit,
        ">" => n > limit,
        ">=" => n >= limit,
        "=" => n == limit,
        "<>" => n != limit,
        _ => false,
    }
}

fn split_sections(code: &str) -> Vec<String> {
    let mut out = Vec::new();
    let mut cur = String::new();
    let mut chars = code.chars().peekable();
    while let Some(c) = chars.next() {
        match c {
            '"' => {
                cur.push(c);
                for q in chars.by_ref() {
                    cur.push(q);
                    if q == '"' {
                        break;
                    }
                }
            }
            '\\' | '_' | '*' => {
                cur.push(c);
                if let Some(next) = chars.next() {
                    cur.push(next);
                }
            }
            '[' => {
                cur.push(c);
                for q in chars.by_ref() {
                    cur.push(q);
                    if q == ']' {
                        break;
                    }
                }
            }
            ';' => out.push(std::mem::take(&mut cur)),
            _ => cur.push(c),
        }
    }
    out.push(cur);
    out
}

fn parse_section(src: &str, language: FormulaLocale) -> Option<Section> {
    let japanese = language == FormulaLocale::JaJp;
    let chars: Vec<char> = src.chars().collect();
    let mut toks = Vec::new();
    let mut cond = None;
    let mut kanji = false;
    let mut gannen = false;
    let mut dbnum = 0u8;
    // The date tokens ddd, mmm and AM/PM stay English even in Japanese
    // TEXT. A locale tag can switch their output independently.
    let mut locale = Locale::En;
    let mut i = 0;
    let lower = |c: char| c.to_ascii_lowercase();
    while i < chars.len() {
        let c = chars[i];
        let run = |ch: char| {
            let mut j = i;
            while j < chars.len() && lower(chars[j]) == ch {
                j += 1;
            }
            j - i
        };
        match c {
            '"' => {
                let mut s = String::new();
                i += 1;
                while i < chars.len() && chars[i] != '"' {
                    s.push(chars[i]);
                    i += 1;
                }
                toks.push(Tok::Lit(s));
                i += 1;
            }
            '\\' => {
                if let Some(&n) = chars.get(i + 1) {
                    toks.push(Tok::Lit(n.to_string()));
                }
                i += 2;
            }
            '_' => {
                toks.push(Tok::Lit(" ".into()));
                i += 2;
            }
            '*' => i += 2,
            '[' => {
                let end = chars[i..].iter().position(|&c| c == ']').map(|p| i + p);
                let Some(end) = end else {
                    i += 1;
                    continue;
                };
                let inner: String = chars[i + 1..end].iter().collect();
                let low = inner.to_ascii_lowercase();
                // Excel for Mac's Japanese TEXT accepts [赤] and other
                // localized color names, while English directives are invalid.
                if japanese && is_english_color(&low) {
                    return None;
                }
                if let Some(rest) = inner.strip_prefix('$') {
                    // [$€-407] currency/locale: emit the symbol part.
                    // [$-411], [$-ja-JP-x-gannen], [$-1030411] are locale only.
                    let symbol = rest.split('-').next().unwrap_or("");
                    if !symbol.is_empty() {
                        toks.push(Tok::Lit(symbol.to_string()));
                    }
                    if low.ends_with("-x-gannen") {
                        gannen = true;
                    }
                    if let Some(tag) = rest.split_once('-').map(|(_, tag)| tag)
                        && let Some(found) = Locale::from_tag(tag)
                    {
                        locale = found;
                    }
                } else if let Some(n @ b'1'..=b'3') = low
                    .strip_prefix("dbnum")
                    .filter(|d| d.len() == 1)
                    .map(|d| d.as_bytes()[0])
                {
                    kanji = n == b'1';
                    dbnum = n - b'0';
                } else if !low.is_empty() && low.chars().all(|c| c == 'h') {
                    toks.push(Tok::Elapsed('h', low.len()));
                } else if !low.is_empty() && low.chars().all(|c| c == 'm') {
                    toks.push(Tok::Elapsed('m', low.len()));
                } else if !low.is_empty() && low.chars().all(|c| c == 's') {
                    toks.push(Tok::Elapsed('s', low.len()));
                } else if let Some(op_len) = ["<=", ">=", "<>", "<", ">", "="]
                    .iter()
                    .find(|op| inner.starts_with(**op))
                    .map(|op| op.len())
                    && let Ok(limit) = inner[op_len..].trim().parse::<f64>()
                {
                    cond = Some((inner[..op_len].to_string(), limit));
                }
                // Colors ([Red], [Color10]) are display-only: ignored.
                i = end + 1;
            }
            '0' => {
                toks.push(Tok::Zero);
                i += 1;
            }
            '#' => {
                toks.push(Tok::Hash);
                i += 1;
            }
            '?' => {
                toks.push(Tok::Question);
                i += 1;
            }
            '.' => {
                // `ss.00`: fractional seconds.
                if matches!(toks.last(), Some(Tok::Second(_))) && chars.get(i + 1) == Some(&'0') {
                    let mut j = i + 1;
                    while j < chars.len() && chars[j] == '0' {
                        j += 1;
                    }
                    toks.push(Tok::FracSecond(j - i - 1));
                    i = j;
                } else {
                    toks.push(Tok::Point);
                    i += 1;
                }
            }
            ',' => {
                toks.push(Tok::Comma);
                i += 1;
            }
            '%' => {
                toks.push(Tok::Percent);
                i += 1;
            }
            '/' => {
                toks.push(Tok::Slash);
                i += 1;
            }
            '@' => {
                toks.push(Tok::At);
                i += 1;
            }
            'E' | 'e' if matches!(chars.get(i + 1), Some('+') | Some('-')) => {
                toks.push(Tok::Exp {
                    plus: chars[i + 1] == '+',
                    lower: c == 'e',
                });
                i += 2;
            }
            _ if src[char_offset(src, i)..]
                .to_ascii_lowercase()
                .starts_with("general") =>
            {
                if japanese {
                    return None;
                }
                toks.push(Tok::General);
                i += 7;
            }
            '標' if japanese && chars.get(i + 1) == Some(&'準') => {
                toks.push(Tok::General);
                i += 2;
            }
            // `General` as Japanese, Chinese and Korean Excel save it.
            'G' | 'g'
                if ["G/標準", "G/通用格式", "G/표준"]
                    .iter()
                    .find(|word| src[char_offset(src, i)..].starts_with(**word))
                    .is_some() =>
            {
                let word = ["G/標準", "G/通用格式", "G/표준"]
                    .into_iter()
                    .find(|word| src[char_offset(src, i)..].starts_with(*word))
                    .unwrap_or_default();
                toks.push(Tok::General);
                i += word.chars().count();
            }
            '上' if src[char_offset(src, i)..].starts_with("上午/下午") => {
                toks.push(Tok::CjkAmPm("上午", "下午"));
                i += 5;
            }
            '오' if src[char_offset(src, i)..].starts_with("오전/오후") => {
                toks.push(Tok::CjkAmPm("오전", "오후"));
                i += 5;
            }
            'a' | 'A' if run('a') >= 3 => {
                let n = run('a');
                toks.push(Tok::JpWeekday(n >= 4));
                i += n;
            }
            _ if src[char_offset(src, i)..]
                .to_ascii_uppercase()
                .starts_with("AM/PM") =>
            {
                let upper = c.is_ascii_uppercase();
                toks.push(Tok::AmPm { long: true, upper });
                i += 5;
            }
            _ if src[char_offset(src, i)..]
                .to_ascii_uppercase()
                .starts_with("A/P") =>
            {
                toks.push(Tok::AmPm {
                    long: false,
                    upper: c.is_ascii_uppercase(),
                });
                i += 3;
            }
            'y' | 'Y' => {
                let n = run('y');
                toks.push(Tok::Year(if n <= 2 { 2 } else { 4 }));
                i += n;
            }
            'm' | 'M' => {
                let n = run('m');
                toks.push(Tok::Month(n));
                i += n;
            }
            'd' | 'D' => {
                let n = run('d');
                toks.push(Tok::Day(n));
                i += n;
            }
            'h' | 'H' => {
                let n = run('h');
                toks.push(Tok::Hour(n.min(2)));
                i += n;
            }
            's' | 'S' => {
                let n = run('s');
                toks.push(Tok::Second(n.min(2)));
                i += n;
            }
            'g' | 'G' => {
                let n = run('g');
                toks.push(Tok::Era(n.min(3)));
                i += n;
            }
            // `E+`/`E-` (scientific) was matched above.
            'e' | 'E' => {
                let n = run('e');
                toks.push(Tok::EraYear(n.min(2)));
                i += n;
            }
            _ => {
                match toks.last_mut() {
                    Some(Tok::Lit(s)) => s.push(c),
                    _ => toks.push(Tok::Lit(c.to_string())),
                }
                i += 1;
            }
        }
    }
    resolve_minutes(&mut toks);
    Some(Section {
        toks,
        cond,
        kanji,
        gannen,
        dbnum,
        locale,
    })
}

fn is_english_color(word: &str) -> bool {
    matches!(
        word,
        "black" | "blue" | "cyan" | "green" | "magenta" | "red" | "white" | "yellow"
    ) || word
        .strip_prefix("color")
        .is_some_and(|index| !index.is_empty() && index.bytes().all(|b| b.is_ascii_digit()))
}

fn char_offset(s: &str, char_index: usize) -> usize {
    s.char_indices().nth(char_index).map_or(s.len(), |(o, _)| o)
}

/// `m`/`mm` means minutes right after an hour or right before a second.
fn resolve_minutes(toks: &mut [Tok]) {
    let is_time = |t: &Tok| matches!(t, Tok::Hour(_) | Tok::Elapsed('h', _));
    let date_time_idx: Vec<usize> = toks
        .iter()
        .enumerate()
        .filter(|(_, t)| {
            matches!(
                t,
                Tok::Year(_)
                    | Tok::EraYear(_)
                    | Tok::Month(_)
                    | Tok::Day(_)
                    | Tok::Hour(_)
                    | Tok::Second(_)
                    | Tok::Elapsed(..)
            )
        })
        .map(|(i, _)| i)
        .collect();
    for (k, &i) in date_time_idx.iter().enumerate() {
        if let Tok::Month(n) = toks[i]
            && n <= 2
        {
            let prev = k.checked_sub(1).map(|p| &toks[date_time_idx[p]]);
            let next = date_time_idx.get(k + 1).map(|&j| &toks[j]);
            if prev.is_some_and(is_time)
                || next.is_some_and(|t| matches!(t, Tok::Second(_) | Tok::Elapsed('s', _)))
            {
                toks[i] = Tok::Minute(n);
            }
        }
    }
}

fn is_date_time(toks: &[Tok]) -> bool {
    toks.iter().any(|t| {
        matches!(
            t,
            Tok::Year(_)
                | Tok::Month(_)
                | Tok::Minute(_)
                | Tok::Day(_)
                | Tok::Hour(_)
                | Tok::Second(_)
                | Tok::AmPm { .. }
                | Tok::Elapsed(..)
                | Tok::Era(_)
                | Tok::EraYear(_)
                | Tok::JpWeekday(_)
                | Tok::CjkAmPm(..)
        )
    })
}

fn render(section: &Section, value: f64, show_minus: bool) -> String {
    let toks = &section.toks;
    if is_date_time(toks) {
        return render_date_time(section, if show_minus { -value } else { value });
    }
    if toks
        .iter()
        .all(|t| matches!(t, Tok::Lit(_) | Tok::General | Tok::At))
        && toks.contains(&Tok::General)
    {
        let mut out = String::new();
        for t in toks {
            match t {
                Tok::General => out.push_str(&general(if show_minus { -value } else { value })),
                Tok::Lit(s) => out.push_str(s),
                _ => {}
            }
        }
        return dbnum_digits(&out, section.dbnum);
    }
    let body = render_number(toks, value);
    let has_digits = toks
        .iter()
        .any(|t| matches!(t, Tok::Zero | Tok::Hash | Tok::Question));
    let body = if show_minus && (has_digits || toks.contains(&Tok::General)) {
        format!("-{body}")
    } else {
        body
    };
    dbnum_digits(&body, section.dbnum)
}

/// `[DBNum1]`-`[DBNum3]` applied to formatted digits: each run of integer
/// digits is spelled positionally (千二百三十四 / 壱阡弐百参拾四), digits
/// after a decimal point one by one, and `[DBNum3]` uses full-width digits.
fn dbnum_digits(text: &str, dbnum: u8) -> String {
    if dbnum == 0 {
        return text.to_string();
    }
    let chars: Vec<char> = text.chars().collect();
    let mut out = String::new();
    let mut i = 0;
    let mut after_point = false;
    while i < chars.len() {
        let c = chars[i];
        if !c.is_ascii_digit() {
            after_point = c == '.';
            out.push(c);
            i += 1;
            continue;
        }
        let start = i;
        // `20,500` is one number: a thousands separator between digits
        // disappears when the digits are spelled in kanji.
        while i < chars.len()
            && (chars[i].is_ascii_digit()
                || (dbnum != 3
                    && !after_point
                    && chars[i] == ','
                    && chars.get(i + 1).is_some_and(char::is_ascii_digit)))
        {
            i += 1;
        }
        let run: String = chars[start..i].iter().filter(|c| **c != ',').collect();
        match dbnum {
            3 => out.extend(
                run.chars()
                    .map(|d| char::from_u32(d as u32 + 0xFEE0).unwrap_or(d)),
            ),
            _ if after_point => out.extend(run.bytes().map(|b| {
                let digits = if dbnum == 2 {
                    FORMAL_DIGITS
                } else {
                    KANJI_DIGITS
                };
                digits[usize::from(b - b'0')]
            })),
            _ => out.push_str(&positional_kanji(&run, dbnum == 2)),
        }
        after_point = false;
    }
    out
}

const KANJI_DIGITS: [char; 10] = ['〇', '一', '二', '三', '四', '五', '六', '七', '八', '九'];
const FORMAL_DIGITS: [char; 10] = ['〇', '壱', '弐', '参', '四', '伍', '六', '七', '八', '九'];

/// A run of decimal digits spelled with kanji place values: `1234` is
/// 千二百三十四 (or 壱阡弐百参拾四 in formal kanji), `20500` is 二万五百.
fn positional_kanji(digits: &str, formal: bool) -> String {
    let digits = digits.trim_start_matches('0');
    if digits.is_empty() {
        return "〇".into();
    }
    let (set, small, big) = if formal {
        (FORMAL_DIGITS, ['拾', '百', '阡'], ['萬', '億', '兆', '京'])
    } else {
        (KANJI_DIGITS, ['十', '百', '千'], ['万', '億', '兆', '京'])
    };
    let values: Vec<usize> = digits.bytes().map(|b| usize::from(b - b'0')).collect();
    let mut out = String::new();
    let len = values.len();
    // Groups of four digits from the right: 万, 億, 兆, 京.
    for (index, &v) in values.iter().enumerate() {
        let place = len - 1 - index;
        let in_group = place % 4;
        let group = place / 4;
        if v != 0 {
            // 一 is left out before 十, 百, 千 in plain kanji (千, not 一千),
            // but kept in formal kanji (壱阡).
            if formal || v != 1 || in_group == 0 {
                out.push(set[v]);
            }
            if in_group > 0 {
                out.push(small[in_group - 1]);
            }
        }
        if in_group == 0 && group > 0 {
            let start = index + 1 - 4.min(index + 1);
            let group_digits = &values[start..=index];
            if group_digits.iter().any(|&d| d != 0) {
                out.push(big[(group - 1).min(big.len() - 1)]);
            }
        }
    }
    out
}

/// Decimal digits of `x` (>= 0) rounded half away from zero to `places`
/// decimals, after first rounding to Excel's 15 significant digits.
fn round_digits(x: f64, places: usize) -> (String, String) {
    let sig = format!("{:.14e}", x);
    let (mantissa, exp) = sig.split_once('e').unwrap_or((&sig, "0"));
    let exp: i64 = exp.parse().unwrap_or(0);
    let digits: Vec<u8> = mantissa
        .bytes()
        .filter(u8::is_ascii_digit)
        .map(|b| b - b'0')
        .collect();
    // value = 0.d1d2d3... * 10^(exp+1)
    let point = exp + 1;
    let keep = point + places as i64; // number of digits before the cut
    let mut kept: Vec<u8> = if keep <= 0 {
        Vec::new()
    } else {
        digits.iter().copied().take(keep as usize).collect()
    };
    while (kept.len() as i64) < keep {
        kept.push(0);
    }
    let round_up = if keep < 0 {
        false
    } else {
        digits.get(keep as usize).is_some_and(|&d| d >= 5)
    };
    let mut point = point;
    if round_up {
        let mut i = kept.len();
        loop {
            if i == 0 {
                kept.insert(0, 1);
                point += 1;
                break;
            }
            i -= 1;
            if kept[i] == 9 {
                kept[i] = 0;
            } else {
                kept[i] += 1;
                break;
            }
        }
    }
    let int_len = point.max(0) as usize;
    let mut int_part: String = kept
        .iter()
        .take(int_len)
        .map(|d| (b'0' + d) as char)
        .collect();
    while int_part.len() < int_len {
        int_part.push('0');
    }
    let int_part = int_part.trim_start_matches('0').to_string();
    let frac_digits: Vec<u8> = if point >= 0 {
        kept.iter().skip(int_len).copied().collect()
    } else {
        let mut v = vec![0u8; (-point) as usize];
        v.extend(kept.iter().copied());
        v
    };
    let mut frac: String = frac_digits.iter().map(|d| (b'0' + d) as char).collect();
    frac.truncate(places);
    while frac.len() < places {
        frac.push('0');
    }
    (int_part, frac)
}

fn render_number(toks: &[Tok], value: f64) -> String {
    let mut value = value;
    let is_digit = |t: &Tok| matches!(t, Tok::Zero | Tok::Hash | Tok::Question);
    // Commas right after the last digit placeholder scale by 1000 each
    // (`#,##0,` thousands, `0.0,,` millions) and are not printed.
    let owned: Vec<Tok>;
    let toks = match toks.iter().rposition(is_digit) {
        Some(last) if toks.get(last + 1) == Some(&Tok::Comma) => {
            let mut v = toks.to_vec();
            let k = last + 1;
            while v.get(k) == Some(&Tok::Comma) {
                v.remove(k);
                value /= 1000.0;
            }
            owned = v;
            &owned[..]
        }
        _ => toks,
    };
    let scientific = toks.iter().any(|t| matches!(t, Tok::Exp { .. }));
    let percents = toks.iter().filter(|t| **t == Tok::Percent).count();
    // `%` in a scientific format is only printed.
    for _ in 0..if scientific { 0 } else { percents } {
        value *= 100.0;
    }
    if let Some(exp_at) = toks.iter().position(|t| matches!(t, Tok::Exp { .. })) {
        return render_scientific(toks, exp_at, value);
    }
    if let Some(slash) = toks.iter().position(|t| *t == Tok::Slash)
        && toks[..slash]
            .iter()
            .any(|t| matches!(t, Tok::Zero | Tok::Hash | Tok::Question))
    {
        return render_fraction(toks, slash, value);
    }
    let point = toks.iter().position(|t| *t == Tok::Point);
    let (int_toks, frac_toks) = match point {
        Some(p) => (&toks[..p], &toks[p + 1..]),
        None => (toks, &toks[toks.len()..]),
    };
    let last_int_digit = int_toks.iter().rposition(is_digit);
    let thousands = match last_int_digit {
        Some(last) => {
            let first = int_toks.iter().position(is_digit).unwrap_or(0);
            int_toks[first..last].contains(&Tok::Comma)
        }
        None => false,
    };
    let frac_places = frac_toks.iter().filter(|t| is_digit(t)).count();
    let (int_digits, frac_digits) = round_digits(value, frac_places);

    // Integer part: placeholders filled right to left; extra digits go in
    // front of the leftmost placeholder.
    let placeholders: Vec<usize> = int_toks
        .iter()
        .enumerate()
        .filter(|(_, t)| is_digit(t))
        .map(|(i, _)| i)
        .collect();
    let mut filled: Vec<String> = vec![String::new(); int_toks.len()];
    let digits: Vec<char> = int_digits.chars().collect();
    let mut remaining = digits.len();
    for (k, &pos) in placeholders.iter().enumerate().rev() {
        let mut s = String::new();
        if k == 0 {
            s.extend(digits[..remaining].iter());
            remaining = 0;
            if s.is_empty() {
                match int_toks[pos] {
                    Tok::Zero => s.push('0'),
                    Tok::Question => s.push(' '),
                    _ => {}
                }
            }
        } else if remaining > 0 {
            remaining -= 1;
            s.push(digits[remaining]);
        } else {
            match int_toks[pos] {
                Tok::Zero => s.push('0'),
                Tok::Question => s.push(' '),
                _ => {}
            }
        }
        filled[pos] = s;
    }
    let mut out = String::new();
    if thousands {
        // Group the digit run; literals before/after it stay in place.
        let first = placeholders.first().copied().unwrap_or(0);
        let last = placeholders.last().copied().unwrap_or(0);
        for t in &int_toks[..first] {
            push_literal(&mut out, t);
        }
        let run: String = placeholders.iter().map(|&p| filled[p].as_str()).collect();
        out.push_str(&group_thousands(&run));
        for t in &int_toks[last + 1..] {
            if *t != Tok::Comma {
                push_literal(&mut out, t);
            }
        }
    } else {
        for (i, t) in int_toks.iter().enumerate() {
            if is_digit(t) {
                out.push_str(&filled[i]);
            } else if *t != Tok::Comma || last_int_digit.is_none_or(|l| i < l) {
                push_literal(&mut out, t);
            }
        }
    }
    if point.is_some() {
        out.push('.');
        // Decimal placeholders left to right; trailing zero digits under `#`
        // are dropped, under `?` become spaces.
        let frac: Vec<char> = frac_digits.chars().collect();
        let last_significant = frac.iter().rposition(|&c| c != '0');
        let mut k = 0;
        for t in frac_toks {
            if is_digit(t) {
                let d = frac.get(k).copied().unwrap_or('0');
                let significant = last_significant.is_some_and(|l| k <= l);
                match t {
                    Tok::Zero => out.push(d),
                    Tok::Hash if significant => out.push(d),
                    Tok::Question if significant => out.push(d),
                    Tok::Question => out.push(' '),
                    _ => {}
                }
                k += 1;
            } else {
                push_literal(&mut out, t);
            }
        }
    }
    out
}

fn push_literal(out: &mut String, t: &Tok) {
    match t {
        Tok::Lit(s) => out.push_str(s),
        Tok::Percent => out.push('%'),
        Tok::Slash => out.push('/'),
        Tok::Comma => out.push(','),
        _ => {}
    }
}

fn group_thousands(run: &str) -> String {
    let lead = run.len() - run.trim_start().len();
    let digits = &run[lead..];
    let n = digits.chars().count();
    // A `?` that stays blank takes the room of its comma too.
    let mut out = " ".repeat(lead + (lead + n).saturating_sub(1) / 3 - n.saturating_sub(1) / 3);
    for (i, c) in digits.chars().enumerate() {
        if i > 0 && (n - i).is_multiple_of(3) {
            out.push(',');
        }
        out.push(c);
    }
    out
}

fn render_scientific(toks: &[Tok], exp_at: usize, value: f64) -> String {
    // A comma in the mantissa is not a thousands separator.
    let mant_toks: Vec<Tok> = toks[..exp_at]
        .iter()
        .filter(|t| **t != Tok::Comma)
        .cloned()
        .collect();
    let mant_toks = mant_toks.as_slice();
    let exp_toks = &toks[exp_at + 1..];
    let Tok::Exp { plus, lower } = toks[exp_at] else {
        unreachable!("the caller found an exponent here")
    };
    let is_digit = |t: &Tok| matches!(t, Tok::Zero | Tok::Hash | Tok::Question);
    let point = mant_toks.iter().position(|t| *t == Tok::Point);
    let int_places = mant_toks[..point.unwrap_or(mant_toks.len())]
        .iter()
        .filter(|t| is_digit(t))
        .count()
        .max(1);
    let frac_places = point.map_or(0, |p| {
        mant_toks[p + 1..].iter().filter(|t| is_digit(t)).count()
    });
    let exponent_step = int_places as i32;
    let (mut mantissa, mut exponent) = if value == 0.0 {
        (0.0, 0i32)
    } else {
        let e = value.abs().log10().floor() as i32;
        // Engineering-style grouping when several integer placeholders exist
        // (`##0.0E+0`): the exponent is a multiple of their count.
        let e = e.div_euclid(exponent_step) * exponent_step;
        (value / 10f64.powi(e), e)
    };
    let (rounded_integer, _) = round_digits(mantissa, frac_places);
    if rounded_integer.len() > int_places && value != 0.0 {
        // Carry into the next exponent group when the rounded mantissa
        // no longer fits the integer placeholders.
        exponent += exponent_step;
        mantissa /= 10f64.powi(exponent_step);
    }
    let mant_text = render_number(mant_toks, mantissa);
    let exp_digits = exp_toks.iter().filter(|t| is_digit(t)).count().max(1);
    let sign = if exponent < 0 {
        "-"
    } else if plus {
        "+"
    } else {
        ""
    };
    // Literals between `E` and the exponent digits stay before its sign.
    let first_digit = exp_toks.iter().position(is_digit).unwrap_or(exp_toks.len());
    let last_digit = exp_toks
        .iter()
        .rposition(is_digit)
        .map_or(first_digit, |i| i + 1);
    let mut out = mant_text;
    out.push(if lower { 'e' } else { 'E' });
    for t in &exp_toks[..first_digit] {
        push_literal(&mut out, t);
    }
    out.push_str(&format!(
        "{sign}{:0width$}",
        exponent.abs(),
        width = exp_digits
    ));
    for t in &exp_toks[last_digit..] {
        push_literal(&mut out, t);
    }
    out
}

fn render_fraction(toks: &[Tok], slash: usize, value: f64) -> String {
    let is_digit = |t: &Tok| matches!(t, Tok::Zero | Tok::Hash | Tok::Question);
    let after = &toks[slash + 1..];
    // A literal denominator ("# ?/8") fixes it; otherwise its placeholder
    // count bounds it (?/? -> up to 9, ??/?? -> up to 99).
    let fixed_at = after
        .iter()
        .position(|t| matches!(t, Tok::Lit(s) if s.trim().parse::<u64>().is_ok()));
    let fixed: Option<u64> = fixed_at.and_then(|i| match &after[i] {
        Tok::Lit(s) => s.trim().parse().ok(),
        _ => None,
    });
    // The denominator: literals before it, its digits, and what follows.
    let den_start = after.iter().position(is_digit).or(fixed_at).unwrap_or(0);
    let den_end = match fixed_at {
        Some(i) => i + 1,
        None => after
            .iter()
            .rposition(is_digit)
            .map_or(den_start, |i| i + 1),
    };
    let denom_places = after.iter().filter(|t| is_digit(t)).count().max(1);
    // The numerator is the last run of placeholders before the slash; a
    // whole part is any placeholder before it.
    let before = &toks[..slash];
    let num_end = before.iter().rposition(is_digit).map_or(0, |p| p + 1);
    let num_start = before[..num_end]
        .iter()
        .rposition(|t| !is_digit(t))
        .map_or(0, |p| p + 1);
    let has_whole = before[..num_start].iter().any(is_digit);
    let whole = if has_whole { value.trunc() } else { 0.0 };
    let frac = value - whole;
    let (num, den) = match fixed {
        Some(d) => ((frac * d as f64).round() as u64, d),
        None => best_fraction(frac, 10u64.pow(denom_places as u32) - 1),
    };
    let (whole, num) = if has_whole && num == den && den > 0 {
        (whole + 1.0, 0)
    } else {
        (whole, num)
    };

    // `?` placeholders keep their width, so that fractions line up.
    let question = |toks: &[Tok]| toks.iter().filter(|t| **t == Tok::Question).count();
    let numerator_width = question(&before[num_start..num_end]);
    let denominator_width = question(after);
    let mut fraction = format!("{num:>numerator_width$}");
    for t in &before[num_end..] {
        push_literal(&mut fraction, t);
    }
    fraction.push('/');
    for t in &after[..den_start] {
        push_literal(&mut fraction, t);
    }
    fraction.push_str(&format!("{den:<denominator_width$}"));

    let mut out = String::new();
    if has_whole {
        let mut prefix = before[..num_start].to_vec();
        // A zero with no fraction to show is still written.
        if whole == 0.0
            && num == 0
            && let Some(last) = prefix.iter().rposition(is_digit)
        {
            prefix[last] = Tok::Zero;
        }
        // With no whole part to show, only blank space separates it from
        // the fraction: a printed separator goes.
        if whole == 0.0
            && num != 0
            && prefix.contains(&Tok::Hash)
            && let Some(last) = prefix.iter().rposition(is_digit)
        {
            let space = prefix
                .split_off(last + 1)
                .into_iter()
                .filter(|t| matches!(t, Tok::Lit(s) if s.trim().is_empty()));
            prefix.extend(space);
        }
        // A whole number alone has nothing to be separated from.
        if num == 0 && denominator_width == 0 && numerator_width == 0 {
            let last = prefix.iter().rposition(is_digit).map_or(0, |i| i + 1);
            prefix.truncate(last);
        }
        out = render_number(&prefix, whole);
    }
    if has_whole && num == 0 {
        if denominator_width == 0 && numerator_width == 0 {
            out.truncate(out.trim_end().len());
        } else {
            out.push_str(&" ".repeat(fraction.chars().count()));
        }
    } else {
        out.push_str(&fraction);
    }
    for t in &after[den_end..] {
        push_literal(&mut out, t);
    }
    out
}

/// The last continued-fraction convergent of `x` whose denominator is at most
/// `max_den`, which is what Excel shows.
fn best_fraction(x: f64, max_den: u64) -> (u64, u64) {
    let sign = x < 0.0;
    let mut rest = x.abs();
    let (mut num, mut den) = ((rest.floor() as u64), 1u64);
    let (mut previous_num, mut previous_den) = (1u64, 0u64);
    for _ in 0..40 {
        let fraction = rest - rest.floor();
        if fraction < 1e-10 {
            break;
        }
        rest = 1.0 / fraction;
        let term = rest.floor() as u64;
        let next_den = term.saturating_mul(den).saturating_add(previous_den);
        if next_den > max_den.max(1) {
            break;
        }
        let next_num = term.saturating_mul(num).saturating_add(previous_num);
        (previous_num, previous_den) = (num, den);
        (num, den) = (next_num, next_den);
    }
    // A negative value keeps its numerator 0, as a saturating cast would.
    (if sign { 0 } else { num }, den)
}

/// `n` in kanji numerals: digit by digit (`二〇一九`) or positional (`十五`).
fn kanji_number(n: i64, digit_by_digit: bool) -> String {
    const DIGITS: [char; 10] = ['〇', '一', '二', '三', '四', '五', '六', '七', '八', '九'];
    let digits = n.unsigned_abs().to_string();
    if digit_by_digit || n.unsigned_abs() >= 100 {
        return digits
            .bytes()
            .map(|b| DIGITS[usize::from(b - b'0')])
            .collect();
    }
    let n = n.unsigned_abs() as usize;
    let (tens, ones) = (n / 10, n % 10);
    let mut out = String::new();
    if tens > 1 {
        out.push(DIGITS[tens]);
    }
    if tens > 0 {
        out.push('十');
    }
    if ones > 0 || tens == 0 {
        out.push(DIGITS[ones]);
    }
    out
}

fn render_date_time(section: &Section, serial: f64) -> String {
    let toks = &section.toks;
    let frac_places = toks
        .iter()
        .find_map(|t| match t {
            Tok::FracSecond(n) => Some(*n),
            _ => None,
        })
        .unwrap_or(0);
    let unit = 10f64.powi(frac_places as i32);
    // Total time in the smallest displayed unit, rounded like Excel.
    let total = (serial * 86_400.0 * unit).round();
    let day = (total / (86_400.0 * unit)).floor();
    let in_day = total - day * 86_400.0 * unit;
    let secs_total = (in_day / unit).floor() as i64;
    let sub = (in_day - (secs_total as f64) * unit).round() as i64;
    let (y, m, d) = serial_to_ymd(day as i64);
    let hour = secs_total / 3600;
    let minute = (secs_total / 60) % 60;
    let second = secs_total % 60;
    let twelve = toks
        .iter()
        .any(|t| matches!(t, Tok::AmPm { .. } | Tok::CjkAmPm(..)));
    let weekday = (day as i64 - 1).rem_euclid(7) as usize;
    let era = ERAS
        .iter()
        .position(|(start, ..)| day as i64 >= *start)
        .unwrap_or(ERAS.len() - 1);
    let era_year = y - ERA_START_YEARS[era] + 1;
    // A number field: kanji under [DBNum1], else zero-padded to `width`.
    let num = |n: i64, width: usize| -> String {
        if section.kanji {
            kanji_number(n, false)
        } else {
            format!("{:0width$}", n, width = width)
        }
    };
    let mut out = String::new();
    for t in toks {
        match t {
            Tok::Year(2) if section.kanji => {
                out.push_str(&kanji_number(i64::from(y.rem_euclid(100)), true))
            }
            Tok::Year(_) if section.kanji => out.push_str(&kanji_number(i64::from(y), true)),
            Tok::Year(2) => out.push_str(&format!("{:02}", y.rem_euclid(100))),
            Tok::Year(_) => out.push_str(&format!("{:04}", y)),
            Tok::Era(n) => {
                let (_, short, kanji, long) = ERAS[era];
                out.push_str(match n {
                    1 => short,
                    2 => kanji,
                    _ => long,
                });
            }
            Tok::EraYear(_) if era_year == 1 && section.gannen => out.push('元'),
            Tok::EraYear(n) => out.push_str(&num(i64::from(era_year), *n)),
            Tok::Month(n @ (1 | 2)) => out.push_str(&num(i64::from(m), *n)),
            Tok::Month(3) => out.push_str(
                &section
                    .locale
                    .month((m as usize).saturating_sub(1) % 12, false),
            ),
            Tok::Month(5) => out.push_str(
                &section
                    .locale
                    .month_initial((m as usize).saturating_sub(1) % 12),
            ),
            Tok::Month(_) => out.push_str(
                &section
                    .locale
                    .month((m as usize).saturating_sub(1) % 12, true),
            ),
            Tok::Day(n @ (1 | 2)) => out.push_str(&num(i64::from(d), *n)),
            Tok::Day(3) => out.push_str(&section.locale.weekday(weekday, false)),
            Tok::Day(_) => out.push_str(&section.locale.weekday(weekday, true)),
            Tok::JpWeekday(long) => out.push_str(&Locale::Ja.weekday(weekday, *long)),
            Tok::CjkAmPm(am, pm) => out.push_str(if hour >= 12 { pm } else { am }),
            Tok::Hour(n) => {
                let h = if twelve {
                    let h = hour % 12;
                    if h == 0 { 12 } else { h }
                } else {
                    hour
                };
                out.push_str(&num(h, *n));
            }
            Tok::Minute(n) => out.push_str(&num(minute, *n)),
            Tok::Second(n) => out.push_str(&num(second, *n)),
            Tok::FracSecond(n) => {
                out.push('.');
                out.push_str(&format!("{:0width$}", sub, width = *n));
            }
            // A European locale's own marker also replaces `A/P` (Excel
            // shows `6 du.` for `[$-40E]h A/P`, `6 PM` for `[$-407]h A/P`).
            Tok::AmPm { long, .. }
                if section.locale.am_pm().is_some()
                    && (*long || matches!(section.locale, Locale::Eu(_))) =>
            {
                let (am, pm) = section.locale.am_pm().unwrap_or_default();
                out.push_str(if hour >= 12 { pm } else { am });
            }
            Tok::AmPm { long, upper } => {
                let pm = hour >= 12;
                // Under a European locale tag `A/P` shows the full marker too.
                let long = *long || matches!(section.locale, Locale::Eu(_));
                let s = match (long, pm) {
                    (true, false) => "AM",
                    (true, true) => "PM",
                    (false, false) => "A",
                    (false, true) => "P",
                };
                if *upper {
                    out.push_str(s);
                } else {
                    out.push_str(&s.to_ascii_lowercase());
                }
            }
            Tok::Elapsed(unit_char, n) => {
                let total_secs = day as i64 * 86_400 + secs_total;
                let v = match unit_char {
                    'h' => total_secs / 3600,
                    'm' => total_secs / 60,
                    _ => total_secs,
                };
                out.push_str(&format!("{:0width$}", v, width = *n));
            }
            Tok::Lit(s) => out.push_str(s),
            Tok::Point => out.push('.'),
            Tok::Comma => out.push(','),
            Tok::Slash => out.push('/'),
            Tok::Percent => out.push('%'),
            Tok::Zero => out.push('0'),
            _ => {}
        }
    }
    out
}

/// Excel's `General` format: up to 11 characters, switching to scientific
/// notation for very large or small magnitudes.
pub fn general(n: f64) -> String {
    if n == 0.0 {
        return "0".into();
    }
    let a = n.abs();
    let sign = if n < 0.0 { "-" } else { "" };
    if !(1e-9..1e11).contains(&a) {
        let e = a.log10().floor() as i32;
        let mut m = a / 10f64.powi(e);
        let mut e = e;
        let (i, f) = round_digits(m, 5);
        if i.len() > 1 {
            m /= 10.0;
            e += 1;
        }
        let (i, f2) = round_digits(m, 5);
        let _ = f;
        let f2 = f2.trim_end_matches('0');
        let mant = if f2.is_empty() {
            i
        } else {
            format!("{i}.{f2}")
        };
        let es = if e < 0 { "-" } else { "+" };
        return format!("{sign}{mant}E{es}{:02}", e.abs());
    }
    let int_len = if a >= 1.0 {
        a.log10().floor() as usize + 1
    } else {
        1
    };
    let places = 10usize.saturating_sub(int_len);
    let (i, f) = round_digits(a, places);
    let i = if i.is_empty() { "0".to_string() } else { i };
    let f = f.trim_end_matches('0');
    if f.is_empty() {
        format!("{sign}{i}")
    } else {
        format!("{sign}{i}.{f}")
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn numbers() {
        let cases: &[(f64, &str, &str)] = &[
            (1234567.891, "#,##0.00", "1,234,567.89"),
            (1234.5, "#,##0", "1,235"),
            (1234.5, "$#,##0", "$1,235"),
            (-1234.5, "#,##0.00;(#,##0.00)", "(1,234.50)"),
            (-1234.5, "#,##0.00", "-1,234.50"),
            (0.0, "#,##0.00;-#,##0.00;\"zero\"", "zero"),
            (0.5, "0%", "50%"),
            (0.1234, "0.0%", "12.3%"),
            (5.0, "000", "005"),
            (1.5, "#.##", "1.5"),
            (0.5, "#.##", ".5"),
            (1.005, "0.00", "1.01"),
            (2.675, "0.00", "2.68"),
            (1234567.0, "#,##0,", "1,235"),
            (1234567.0, "0.0,,\"M\"", "1.2M"),
            (5551234567.0, "000-000-0000", "555-123-4567"),
            (1234.5, "0.0E+00", "1.2E+03"),
            (0.000123, "0.00E+00", "1.23E-04"),
            (12345.0, "##0.0E+0", "12.3E+3"),
            (0.1, "00.00E+0", "10.00E-2"),
            (0.9999999999, "00.00E+0", "01.00E+0"),
            (-99999.99999, "00.00E+0", "-10.00E+4"),
            (999.99, "##0.0E+0", "1.0E+3"),
            (9.999, "0.00E+00", "1.00E+01"),
            (1.25, "# ?/?", "1 1/4"),
            (0.75, "?/4", "3/4"),
            (1.0, "0.00 \"kg\"", "1.00 kg"),
            (3.0, "[<5]\"small\";\"big\"", "small"),
            (9.0, "[<5]\"small\";\"big\"", "big"),
            (1234.5, "[$€-407]#,##0.00", "€1,234.50"),
            (42.0, "[Red]0", "42"),
            (0.3, "General", "0.3"),
            (1.0 / 3.0, "General", "0.333333333"),
            (12.0, "0_);(0)", "12 "),
        ];
        for (n, code, want) in cases {
            assert_eq!(format_number(*n, code), *want, "{n} with {code:?}");
        }
    }

    #[test]
    fn dates_and_times() {
        // 45000.5 = 2023-03-15 12:00
        let cases: &[(f64, &str, &str)] = &[
            (45000.5, "yyyy/mm/dd hh:mm", "2023/03/15 12:00"),
            (45000.5, "yyyy-mm-dd", "2023-03-15"),
            (45000.5, "m/d/yy", "3/15/23"),
            (45000.5, "mmm d, yyyy", "Mar 15, 2023"),
            (45000.5, "mmmm", "March"),
            (45000.5, "dddd", "Wednesday"),
            (45000.5, "ddd", "Wed"),
            (45000.75, "h:mm AM/PM", "6:00 PM"),
            (45000.0, "h:mm am/pm", "12:00 am"),
            (0.5 + 1.0 / 86_400.0 * 5.25, "hh:mm:ss.00", "12:00:05.25"),
            (1.5, "[h]:mm", "36:00"),
            (0.0423611111, "[mm]:ss", "61:00"),
            (45000.5, "mm:ss", "00:00"),
        ];
        for (n, code, want) in cases {
            assert_eq!(format_number(*n, code), *want, "{n} with {code:?}");
        }
    }

    #[test]
    fn japanese_era_and_east_asian_dates() {
        // 43586 = 2019-05-01, the first day of Reiwa; 43585 = 2019-04-30.
        let cases: &[(f64, &str, &str)] = &[
            (43586.0, "ggge\"年\"m\"月\"d\"日\"", "令和1年5月1日"),
            (43586.0, "[$-411]ggge\"年\"m\"月\"d\"日\"", "令和1年5月1日"),
            (
                43586.0,
                "[$-ja-JP-x-gannen]ggge\"年\"m\"月\"d\"日\";@",
                "令和元年5月1日",
            ),
            (
                43586.0,
                "[$-1030411]ggge\"年\"m\"月\"d\"日\"",
                "令和1年5月1日",
            ),
            (43585.0, "ggge\"年\"m\"月\"d\"日\"", "平成31年4月30日"),
            (43585.0, "gge.mm.dd", "平31.04.30"),
            (43585.0, "ge.m.d", "H31.4.30"),
            (32515.0, "ggg ee", "昭和 64"),
            (5000.0, "gggee", "大正02"),
            (1.0, "ggge", "明治33"),
            (
                43586.0,
                "[DBNum1][$-411]yyyy\"年\"m\"月\"d\"日\"",
                "二〇一九年五月一日",
            ),
            (44190.0, "[DBNum1]m\"月\"d\"日\"", "十二月二十五日"),
            (
                43600.0,
                "[DBNum1]ggge\"年\"m\"月\"d\"日\"",
                "令和一年五月十五日",
            ),
            (43586.0, "yyyy\"년\" m\"월\" d\"일\"", "2019년 5월 1일"),
            (43586.0, "yyyy\"年\"m\"月\"d\"日\"", "2019年5月1日"),
        ];
        for (n, code, want) in cases {
            assert_eq!(format_number(*n, code), *want, "{n} with {code:?}");
        }
        assert_eq!(format_number(1234.5, "0.0E+00"), "1.2E+03");
        // A lower-case `e` in the code stays lower-case.
        assert_eq!(format_number(0.000123, "0.00e-00"), "1.23e-04");
    }

    /// Every European locale tag against what Excel for Mac 16.108 showed
    /// (docs/measurements/excel-mac-locale-names-2026-12-16.json).
    #[test]
    fn european_locales_match_excel() {
        let doc =
            include_str!("../../../../docs/measurements/excel-mac-locale-names-2026-12-16.json");
        // Each locale is one line of the file: `"40E": {"a": "...", ...}`.
        let mut checked = 0;
        for line in doc.lines().filter(|l| l.contains("\"g\": \"1,234.50\"")) {
            let tag = line.trim().split('"').nth(1).unwrap();
            let field = |key: &str| -> Vec<&str> {
                let start = line.find(&format!("\"{key}\": \"")).unwrap() + key.len() + 5;
                line[start..]
                    .split('"')
                    .next()
                    .unwrap()
                    .split('|')
                    .collect()
            };
            let check = |want: Vec<&str>, serials: Vec<f64>, code: &str| {
                assert_eq!(want.len(), serials.len());
                for (w, n) in want.iter().zip(serials) {
                    let code = format!("[$-{tag}]{code}");
                    assert_eq!(format_number(n, &code), *w, "{n} with {code:?}");
                }
            };
            // DATE(2023,m,1), DATE(2023,m,15) and 2023-01-01 (a Sunday) onward.
            let firsts: Vec<f64> = [
                44927, 44958, 44986, 45017, 45047, 45078, 45108, 45139, 45170, 45200, 45231, 45261,
            ]
            .iter()
            .map(|&n| f64::from(n))
            .collect();
            let fifteenths: Vec<f64> = firsts.iter().map(|n| n + 14.0).collect();
            let week: Vec<f64> = (0..7).map(|i| 44927.0 + f64::from(i)).collect();
            check(field("a"), firsts.clone(), "mmmm");
            check(field("b"), firsts.clone(), "mmm");
            check(field("c"), fifteenths, "d mmmm");
            check(field("d"), week.clone(), "dddd");
            check(field("e"), week, "ddd");
            check(field("h"), firsts, "mmmmm");
            let f = field("f");
            check(vec![f[0], f[1]], vec![0.25, 0.75], "h AM/PM");
            check(vec![f[2]], vec![0.75], "h A/P");
            check(field("g"), vec![1234.5], "#,##0.00");
            checked += 1;
        }
        assert_eq!(checked, 24);
        assert_eq!(
            format_number(45000.0, "[$-hu]yyyy. mmmm d., dddd"),
            "2023. március 15., szerda"
        );
        assert_eq!(format_number(45000.0, "[$€-407]mmm"), "€Mär");
        // `pt` alone could be either Portuguese; it stays English.
        assert_eq!(format_number(45000.0, "[$-pt]mmmm"), "March");
    }

    #[test]
    fn east_asian_locales_weekdays_and_kanji_numbers() {
        // 45000.75 = Wednesday 2023-03-15 18:00.
        let cases: &[(f64, &str, &str)] = &[
            (45000.75, "aaaa", "水曜日"),
            (
                45000.75,
                "yyyy\"年\"m\"月\"d\"日\"(aaa)",
                "2023年3月15日(水)",
            ),
            (
                45000.75,
                "[$-411]dddd mmmm AM/PM h:mm",
                "水曜日 3月 午後 6:00",
            ),
            (45000.75, "[$-ja-JP]ddd", "水"),
            (
                45000.75,
                "[$-804]dddd ddd mmm mmmm AM/PM",
                "星期三 周三 3月 三月 下午",
            ),
            (45000.75, "[$-zh-TW]ddd", "週三"),
            (45000.75, "[$-412]dddd mmmm AM/PM", "수요일 3월 오후"),
            (45000.25, "上午/下午h:mm", "上午6:00"),
            (45000.75, "오전/오후 h:mm", "오후 6:00"),
            (45000.75, "dddd mmm", "Wednesday Mar"),
            (1234.0, "[DBNum1]G/標準", "千二百三十四"),
            (1234.0, "[DBNum1]0", "千二百三十四"),
            (1234.0, "[DBNum2]0", "壱阡弐百参拾四"),
            (1234.0, "[DBNum3]0", "１２３４"),
            (20500.5, "[DBNum1]#,##0.0", "二万五百.五"),
            (100_000_010.0, "[DBNum1]0", "一億十"),
            (0.0, "[DBNum1]0", "〇"),
            (1234.5, "G/標準", "1234.5"),
            (1234.5, "G/通用格式", "1234.5"),
        ];
        for (n, code, want) in cases {
            assert_eq!(format_number(*n, code), *want, "{n} with {code:?}");
        }
        assert!(is_date_format("aaaa"));
        assert!(is_date_format("上午/下午h:mm"));
        assert!(!is_date_format("[DBNum1]0"));
    }

    #[test]
    fn date_format_classification() {
        for code in [
            "m/d/yyyy",
            "yyyy-mm-dd hh:mm",
            "h:mm AM/PM",
            "[h]:mm:ss",
            "ggge\"年\"m\"月\"d\"日\"",
            "[$-411]ggge\"年\"m\"月\"d\"日\"",
            "[$-ja-JP-x-gannen]ggge\"年\"m\"月\"d\"日\";@",
            "[DBNum1][$-411]yyyy\"年\"m\"月\"d\"日\"",
            "[$-1030411]ggge\"年\"m\"月\"d\"日\"",
            "yyyy\"년\" m\"월\" d\"일\"",
            "[$-F800]dddd, mmmm dd, yyyy",
        ] {
            assert!(is_date_format(code), "{code} is a date format");
        }
        for code in [
            "General",
            "0.00",
            "#,##0",
            "0.00E+00",
            "0.0e-0",
            "@",
            "\"yyyy\"0",
            "[Red]0.00",
            "_(* #,##0_);_(* (#,##0);_(* \"-\"_);_(@_)",
        ] {
            assert!(!is_date_format(code), "{code} is not a date format");
        }
    }

    #[test]
    fn text_sections() {
        assert_eq!(format_text("abc", "0;0;0;\"[\"@\"]\""), "[abc]");
        assert_eq!(format_text("abc", "@\" x\""), "abc x");
        assert_eq!(format_text("abc", "0.00"), "abc");
    }
}

#[cfg(test)]
mod sweep_tests {
    use super::*;

    const CODES: &[&str] = &[
        "General",
        "0",
        "0.00",
        "#,##0",
        "#,##0.00",
        "0%",
        "0.0%",
        "0.00E+00",
        "##0.0E+0",
        "0.0e-0",
        "# ?/?",
        "# ??/??",
        "?/8",
        "0 ?/100",
        "#,##0;(#,##0)",
        "0;-0;\"zero\"",
        "0;-0;\"z\";\"text:\"@",
        "[<=100]\"small\";[>100]\"big\"",
        "[>=1000]#,##0;[<0]\"neg\";0",
        "[=0]\"nil\";0",
        "[<>1]0;\"one\"",
        "[Red]0;[Blue]-0",
        "\\$0.00",
        "0\\ \"units\"",
        "0_);(0)",
        "*-0",
        "0.???",
        "???.??",
        "#,",
        "#,,\"M\"",
        "0.0,",
        "@",
        "\"lit\"@\"lit\"",
        "yyyy-mm-dd",
        "yy/m/d",
        "mmm d, yyyy",
        "mmmm",
        "mmmmm",
        "ddd",
        "dddd",
        "d-mmm",
        "h:mm",
        "h:mm:ss AM/PM",
        "hh:mm:ss.000",
        "h:mm A/P",
        "a/p h",
        "[h]:mm:ss",
        "[mm]:ss",
        "[ss]",
        "[s]",
        "mm:ss.0",
        "yyyy\"年\"m\"月\"d\"日\"",
        "[$-409]mmmm d",
        "[$¥-411]#,##0",
        "e",
        "0.00;",
        ";;;",
        "0;",
        "",
        "#",
        "#.#",
        "00000",
        "0.0#",
        "#,##0.###",
        "0 \\% x",
        "\\0",
        "0\"\\\"",
    ];
    const NUMBERS: &[f64] = &[
        0.0,
        -0.0,
        1.0,
        -1.0,
        0.5,
        -0.5,
        0.125,
        1.5,
        12.345,
        -12.345,
        99.999,
        100.0,
        101.0,
        1000.0,
        1234567.891,
        -1234567.891,
        0.001,
        1e-10,
        1e10,
        1e15,
        1e21,
        -1e21,
        123456789012.0,
        45000.75,
        45000.999999,
        2.5e-5,
        1.0 / 3.0,
        2.0 / 3.0,
        59.9999999,
        3600.0,
        0.99999,
        1e300,
        -1e-300,
    ];

    #[test]
    fn every_code_formats_every_number_without_panicking() {
        for code in CODES {
            for &n in NUMBERS {
                let out = format_number(n, code);
                assert!(out.len() < 4096, "{code} {n} -> {out}");
            }
            let _ = format_text("abc", code);
            let _ = format_text("", code);
        }
        for &n in NUMBERS {
            assert!(!general(n).is_empty());
        }
    }

    #[test]
    fn pinned_excel_results() {
        for (n, code, expected) in [
            (1234.5, "#,##0.00", "1,234.50"),
            (-1234.5, "#,##0;(#,##0)", "(1,235)"),
            (0.0, "0;-0;\"zero\"", "zero"),
            (0.256, "0.0%", "25.6%"),
            (12345.0, "0.00E+00", "1.23E+04"),
            (1.25, "# ?/?", "1 1/4"),
            (1500.0, "[>=1000]#,##0;[<0]\"neg\";0", "1,500"),
            (1234567.0, "#,,\"M\"", "1M"),
            (5.0, "00000", "00005"),
            (45000.0, "yyyy-mm-dd", "2023-03-15"),
            (45000.0, "mmmm", "March"),
            (45000.0, "mmmmm", "M"),
            (45000.0, "dddd", "Wednesday"),
            (0.75, "h:mm AM/PM", "6:00 PM"),
            (1.5, "[h]:mm", "36:00"),
        ] {
            assert_eq!(format_number(n, code), expected, "{n} {code}");
        }
        assert_eq!(format_text("abc", "\"<\"@\">\""), "<abc>");
    }
}
