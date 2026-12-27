//! Excel number format codes as ODF data styles.

use super::attribute_escape;

#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(super) enum ValueKind {
    Number,
    Percentage,
    Date,
    Time,
}

/// The ODF form of one format code: the data style element and its children.
#[derive(Clone, PartialEq, Eq, Debug)]
pub(super) struct Style {
    kind: ValueKind,
    body: String,
}

impl Style {
    pub(super) fn kind(&self) -> ValueKind {
        self.kind
    }

    /// `None` for General, text, fraction and scientific formats.
    pub(super) fn from_code(code: &str) -> Option<Self> {
        let section = first_section(code);
        if section.is_empty() || section.eq_ignore_ascii_case("general") {
            return None;
        }
        if crate::formula::is_date_format(&section) {
            date_style(&section)
        } else {
            number_style(&section)
        }
    }
}

/// The part before the first `;` outside quotes.
fn first_section(code: &str) -> String {
    let mut quoted = false;
    let mut escaped = false;
    for (at, c) in code.char_indices() {
        match c {
            _ if escaped => escaped = false,
            '\\' => escaped = true,
            '"' => quoted = !quoted,
            ';' if !quoted => return code[..at].to_string(),
            _ => {}
        }
    }
    code.to_string()
}

fn text_element(out: &mut String, text: &mut String) {
    if !text.is_empty() {
        out.push_str(&format!(
            "<number:text>{}</number:text>",
            attribute_escape(text)
        ));
        text.clear();
    }
}

/// The literal at `chars[i]` (quoted, escaped or a `[$…]` currency symbol),
/// added to `text`; returns the next position.
fn literal(chars: &[char], i: usize, text: &mut String) -> usize {
    match chars[i] {
        '"' => {
            let end = chars[i + 1..]
                .iter()
                .position(|&c| c == '"')
                .map_or(chars.len(), |p| i + 1 + p);
            text.extend(&chars[i + 1..end]);
            end + 1
        }
        '\\' => {
            text.extend(chars.get(i + 1));
            i + 2
        }
        // `_x` pads with a space the width of `x`; `*x` repeats `x`.
        '_' => {
            text.push(' ');
            i + 2
        }
        '*' => i + 2,
        '[' => {
            let end = chars[i..]
                .iter()
                .position(|&c| c == ']')
                .map_or(chars.len(), |p| i + p);
            let inner: String = chars[i + 1..end].iter().collect();
            if let Some(symbol) = inner.strip_prefix('$') {
                text.push_str(symbol.split('-').next().unwrap_or(""));
            }
            end + 1
        }
        c => {
            text.push(c);
            i + 1
        }
    }
}

fn number_style(code: &str) -> Option<Style> {
    let chars: Vec<char> = code.chars().collect();
    let digit = |c: char| matches!(c, '0' | '#' | '?');
    let (mut body, mut text) = (String::new(), String::new());
    let mut percentage = false;
    let mut number_written = false;
    let mut i = 0;
    while i < chars.len() {
        let c = chars[i];
        if digit(c) || (c == '.' && chars.get(i + 1).copied().is_some_and(digit)) {
            if number_written {
                return None; // A fraction or a mask such as `000-0000`.
            }
            let (mut zeros, mut decimals, mut grouping, mut point) = (0, 0, false, false);
            while i < chars.len() && (digit(chars[i]) || matches!(chars[i], ',' | '.')) {
                match chars[i] {
                    '.' => point = true,
                    ',' => grouping |= chars.get(i + 1).copied().is_some_and(digit),
                    d if point => decimals += usize::from(d == '0' || d == '#' || d == '?'),
                    d => zeros += usize::from(d == '0'),
                }
                i += 1;
            }
            text_element(&mut body, &mut text);
            body.push_str(&format!(
                "<number:number number:decimal-places=\"{decimals}\" number:min-integer-digits=\"{zeros}\"{}/>",
                if grouping { " number:grouping=\"true\"" } else { "" }
            ));
            number_written = true;
            continue;
        }
        match c {
            '%' => {
                percentage = true;
                text.push('%');
                i += 1;
            }
            '@' | '/' => return None,
            'E' | 'e' if matches!(chars.get(i + 1), Some('+' | '-')) => return None,
            _ => i = literal(&chars, i, &mut text),
        }
    }
    text_element(&mut body, &mut text);
    number_written.then_some(Style {
        kind: if percentage {
            ValueKind::Percentage
        } else {
            ValueKind::Number
        },
        body,
    })
}

fn date_style(code: &str) -> Option<Style> {
    let chars: Vec<char> = code.chars().collect();
    // Letter runs, with whatever text stands before each.
    let mut parts: Vec<(String, char, usize)> = Vec::new();
    let mut text = String::new();
    let mut i = 0;
    while i < chars.len() {
        let c = chars[i].to_ascii_lowercase();
        let rest: String = chars[i..]
            .iter()
            .take(5)
            .collect::<String>()
            .to_ascii_uppercase();
        if rest.starts_with("AM/PM") || rest.starts_with("A/P") {
            parts.push((std::mem::take(&mut text), 'a', 1));
            i += if rest.starts_with("AM/PM") { 5 } else { 3 };
        } else if matches!(c, 'y' | 'm' | 'd' | 'h' | 's') {
            let run = chars[i..]
                .iter()
                .take_while(|x| x.to_ascii_lowercase() == c)
                .count();
            parts.push((std::mem::take(&mut text), c, run));
            i += run;
        } else if c == '[' && chars.get(i + 1) != Some(&'$') {
            // Elapsed time (`[h]`) or a color or locale tag.
            let end = i + chars[i..].iter().position(|&x| x == ']')?;
            let inner = chars[i + 1..end]
                .iter()
                .collect::<String>()
                .to_ascii_lowercase();
            if matches!(inner.as_str(), "h" | "hh") {
                parts.push((std::mem::take(&mut text), 'h', inner.len()));
            }
            i = end + 1;
        } else {
            i = literal(&chars, i, &mut text);
        }
    }
    let has_date = parts.iter().any(|p| matches!(p.1, 'y' | 'd'))
        || !parts.iter().any(|p| matches!(p.1, 'h' | 's'));
    let mut body = String::new();
    for (index, (before, letter, run)) in parts.iter().enumerate() {
        let mut before = before.clone();
        text_element(&mut body, &mut before);
        let long = |wanted: usize| {
            if *run >= wanted {
                " number:style=\"long\""
            } else {
                ""
            }
        };
        // `m` next to hours or seconds is minutes.
        let minutes = *letter == 'm'
            && *run <= 2
            && (parts[..index]
                .iter()
                .rev()
                .find(|p| p.1 != 'a')
                .is_some_and(|p| p.1 == 'h')
                || parts[index + 1..].first().is_some_and(|p| p.1 == 's'));
        let element = match letter {
            'y' => format!("<number:year{}/>", long(3)),
            'm' if minutes => format!("<number:minutes{}/>", long(2)),
            'm' if *run >= 3 => format!("<number:month{} number:textual=\"true\"/>", long(4)),
            'm' => format!("<number:month{}/>", long(2)),
            'd' if *run >= 3 => format!("<number:day-of-week{}/>", long(4)),
            'd' => format!("<number:day{}/>", long(2)),
            'h' => format!("<number:hours{}/>", long(2)),
            's' => format!("<number:seconds{}/>", long(2)),
            _ => "<number:am-pm/>".to_string(),
        };
        body.push_str(&element);
    }
    text_element(&mut body, &mut text);
    (!parts.is_empty()).then_some(Style {
        kind: if has_date {
            ValueKind::Date
        } else {
            ValueKind::Time
        },
        body,
    })
}

/// The data and cell styles used so far.
#[derive(Default)]
pub(super) struct Styles {
    used: Vec<Style>,
}

impl Styles {
    /// The cell style name for `style`, adding it if new.
    pub(super) fn cell_style(&mut self, style: Style) -> String {
        let index = self
            .used
            .iter()
            .position(|used| *used == style)
            .unwrap_or_else(|| {
                self.used.push(style);
                self.used.len() - 1
            });
        format!("ce{}", index + 1)
    }

    pub(super) fn to_xml(&self) -> String {
        let mut out = String::from("<office:automatic-styles>\n");
        for (index, style) in (1usize..).zip(&self.used) {
            let element = match style.kind {
                ValueKind::Number => "number:number-style",
                ValueKind::Percentage => "number:percentage-style",
                ValueKind::Date => "number:date-style",
                ValueKind::Time => "number:time-style",
            };
            out.push_str(&format!(
                "<{element} style:name=\"N{index}\">{}</{element}>\n\
                 <style:style style:name=\"ce{index}\" style:family=\"table-cell\" style:data-style-name=\"N{index}\"/>\n",
                style.body
            ));
        }
        out.push_str("</office:automatic-styles>\n");
        out
    }
}
