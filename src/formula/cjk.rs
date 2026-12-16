//! Japanese, Chinese and Korean text conversions shared by the worksheet
//! functions (`ASC`, `JIS`/`DBCS`, `LENB`, ...) and VBA (`StrConv`, `LenB`).
//!
//! Width conversions follow Excel and VBA on a Japanese system: full-width
//! ASCII and katakana become half-width (voiced kana split into a base kana
//! plus `ﾞ`/`ﾟ`), and back again (a half-width kana followed by `ﾞ`/`ﾟ`
//! joins into one voiced kana). Hiragana and kanji have no half-width form
//! and are left as they are.

/// Full-width katakana and Japanese punctuation with a half-width form:
/// (full-width, half-width base, voicing mark or `'\0'`).
const KANA: &[(char, char, char)] = &[
    ('。', '｡', '\0'),
    ('「', '｢', '\0'),
    ('」', '｣', '\0'),
    ('、', '､', '\0'),
    ('・', '･', '\0'),
    ('ー', 'ｰ', '\0'),
    ('゛', 'ﾞ', '\0'),
    ('゜', 'ﾟ', '\0'),
    ('ヲ', 'ｦ', '\0'),
    ('ァ', 'ｧ', '\0'),
    ('ィ', 'ｨ', '\0'),
    ('ゥ', 'ｩ', '\0'),
    ('ェ', 'ｪ', '\0'),
    ('ォ', 'ｫ', '\0'),
    ('ャ', 'ｬ', '\0'),
    ('ュ', 'ｭ', '\0'),
    ('ョ', 'ｮ', '\0'),
    ('ッ', 'ｯ', '\0'),
    ('ア', 'ｱ', '\0'),
    ('イ', 'ｲ', '\0'),
    ('ウ', 'ｳ', '\0'),
    ('エ', 'ｴ', '\0'),
    ('オ', 'ｵ', '\0'),
    ('カ', 'ｶ', '\0'),
    ('キ', 'ｷ', '\0'),
    ('ク', 'ｸ', '\0'),
    ('ケ', 'ｹ', '\0'),
    ('コ', 'ｺ', '\0'),
    ('サ', 'ｻ', '\0'),
    ('シ', 'ｼ', '\0'),
    ('ス', 'ｽ', '\0'),
    ('セ', 'ｾ', '\0'),
    ('ソ', 'ｿ', '\0'),
    ('タ', 'ﾀ', '\0'),
    ('チ', 'ﾁ', '\0'),
    ('ツ', 'ﾂ', '\0'),
    ('テ', 'ﾃ', '\0'),
    ('ト', 'ﾄ', '\0'),
    ('ナ', 'ﾅ', '\0'),
    ('ニ', 'ﾆ', '\0'),
    ('ヌ', 'ﾇ', '\0'),
    ('ネ', 'ﾈ', '\0'),
    ('ノ', 'ﾉ', '\0'),
    ('ハ', 'ﾊ', '\0'),
    ('ヒ', 'ﾋ', '\0'),
    ('フ', 'ﾌ', '\0'),
    ('ヘ', 'ﾍ', '\0'),
    ('ホ', 'ﾎ', '\0'),
    ('マ', 'ﾏ', '\0'),
    ('ミ', 'ﾐ', '\0'),
    ('ム', 'ﾑ', '\0'),
    ('メ', 'ﾒ', '\0'),
    ('モ', 'ﾓ', '\0'),
    ('ヤ', 'ﾔ', '\0'),
    ('ユ', 'ﾕ', '\0'),
    ('ヨ', 'ﾖ', '\0'),
    ('ラ', 'ﾗ', '\0'),
    ('リ', 'ﾘ', '\0'),
    ('ル', 'ﾙ', '\0'),
    ('レ', 'ﾚ', '\0'),
    ('ロ', 'ﾛ', '\0'),
    ('ワ', 'ﾜ', '\0'),
    ('ン', 'ﾝ', '\0'),
    ('ガ', 'ｶ', 'ﾞ'),
    ('ギ', 'ｷ', 'ﾞ'),
    ('グ', 'ｸ', 'ﾞ'),
    ('ゲ', 'ｹ', 'ﾞ'),
    ('ゴ', 'ｺ', 'ﾞ'),
    ('ザ', 'ｻ', 'ﾞ'),
    ('ジ', 'ｼ', 'ﾞ'),
    ('ズ', 'ｽ', 'ﾞ'),
    ('ゼ', 'ｾ', 'ﾞ'),
    ('ゾ', 'ｿ', 'ﾞ'),
    ('ダ', 'ﾀ', 'ﾞ'),
    ('ヂ', 'ﾁ', 'ﾞ'),
    ('ヅ', 'ﾂ', 'ﾞ'),
    ('デ', 'ﾃ', 'ﾞ'),
    ('ド', 'ﾄ', 'ﾞ'),
    ('バ', 'ﾊ', 'ﾞ'),
    ('ビ', 'ﾋ', 'ﾞ'),
    ('ブ', 'ﾌ', 'ﾞ'),
    ('ベ', 'ﾍ', 'ﾞ'),
    ('ボ', 'ﾎ', 'ﾞ'),
    ('パ', 'ﾊ', 'ﾟ'),
    ('ピ', 'ﾋ', 'ﾟ'),
    ('プ', 'ﾌ', 'ﾟ'),
    ('ペ', 'ﾍ', 'ﾟ'),
    ('ポ', 'ﾎ', 'ﾟ'),
    ('ヴ', 'ｳ', 'ﾞ'),
    ('ヷ', 'ﾜ', 'ﾞ'),
    ('ヺ', 'ｦ', 'ﾞ'),
];

/// `ASC`, `StrConv(s, vbNarrow)`: full-width to half-width.
pub(crate) fn to_halfwidth(s: &str) -> String {
    let mut out = String::with_capacity(s.len());
    for c in s.chars() {
        let cp = c as u32;
        if (0xFF01..=0xFF5E).contains(&cp) {
            out.push(char::from_u32(cp - 0xFEE0).unwrap_or(c));
        } else if c == '\u{3000}' {
            out.push(' ');
        } else if let Some(&(_, base, mark)) = KANA.iter().find(|(full, _, _)| *full == c) {
            out.push(base);
            if mark != '\0' {
                out.push(mark);
            }
        } else {
            out.push(c);
        }
    }
    out
}

/// `JIS`/`DBCS`, `StrConv(s, vbWide)`: half-width to full-width. A
/// half-width kana followed by `ﾞ` or `ﾟ` becomes one voiced kana.
pub(crate) fn to_fullwidth(s: &str) -> String {
    let chars: Vec<char> = s.chars().collect();
    let mut out = String::with_capacity(s.len() * 2);
    let mut i = 0;
    while i < chars.len() {
        let c = chars[i];
        let cp = c as u32;
        if (0x21..=0x7E).contains(&cp) {
            out.push(char::from_u32(cp + 0xFEE0).unwrap_or(c));
        } else if c == ' ' {
            out.push('\u{3000}');
        } else if (0xFF61..=0xFF9F).contains(&cp) {
            let next = chars.get(i + 1).copied();
            let voiced = next.filter(|m| matches!(m, 'ﾞ' | 'ﾟ')).and_then(|m| {
                KANA.iter()
                    .find(|(_, base, mark)| *base == c && *mark == m)
                    .map(|(full, _, _)| *full)
            });
            if let Some(full) = voiced {
                out.push(full);
                i += 1;
            } else if let Some(&(full, _, _)) = KANA
                .iter()
                .find(|(_, base, mark)| *base == c && *mark == '\0')
            {
                out.push(full);
            } else {
                out.push(c);
            }
        } else {
            out.push(c);
        }
        i += 1;
    }
    out
}

/// `StrConv(s, vbKatakana)`: hiragana to katakana.
pub(crate) fn to_katakana(s: &str) -> String {
    s.chars()
        .map(|c| match c as u32 {
            cp @ (0x3041..=0x3096 | 0x309D..=0x309E) => char::from_u32(cp + 0x60).unwrap_or(c),
            _ => c,
        })
        .collect()
}

/// `StrConv(s, vbHiragana)`: katakana to hiragana.
pub(crate) fn to_hiragana(s: &str) -> String {
    s.chars()
        .map(|c| match c as u32 {
            cp @ (0x30A1..=0x30F6 | 0x30FD..=0x30FE) => char::from_u32(cp - 0x60).unwrap_or(c),
            _ => c,
        })
        .collect()
}

/// Bytes a character takes in a double-byte (Shift_JIS-like) code page, as
/// `LENB`, `LEFTB`, `MIDB`, ... count them: ASCII and half-width katakana
/// take one byte, other characters two per UTF-16 code unit.
pub(crate) fn dbcs_width(c: char) -> usize {
    let cp = c as u32;
    if cp <= 0x7F || (0xFF61..=0xFF9F).contains(&cp) {
        1
    } else {
        2 * c.len_utf16()
    }
}

/// Length in UTF-16 code units, which is how Excel's `LEN` and VBA's `Len`
/// count: a character outside the Basic Multilingual Plane (𠮷, emoji)
/// counts as two.
pub(crate) fn utf16_len(s: &str) -> usize {
    s.chars().map(char::len_utf16).sum()
}

/// Characters 128–159 of Windows-1252, which `CHAR` returns for those codes
/// (Unicode puts invisible control characters there).
pub(crate) fn cp1252_high(code: u32) -> Option<char> {
    const TABLE: [char; 32] = [
        '€', '\u{81}', '‚', 'ƒ', '„', '…', '†', '‡', 'ˆ', '‰', 'Š', '‹', 'Œ', '\u{8D}', 'Ž',
        '\u{8F}', '\u{90}', '‘', '’', '“', '”', '•', '–', '—', '˜', '™', 'š', '›', 'œ', '\u{9D}',
        'ž', 'Ÿ',
    ];
    (128..160)
        .contains(&code)
        .then(|| TABLE[(code - 128) as usize])
}

/// Full-width digits, signs and separators read as their ASCII forms, so
/// `VALUE("１２３")` is 123 as in Excel on a Japanese system.
pub(crate) fn normalize_fullwidth_number(s: &str) -> Option<String> {
    if !s
        .chars()
        .any(|c| ('\u{FF01}'..='\u{FF5E}').contains(&c) || c == '\u{3000}')
    {
        return None;
    }
    Some(
        s.chars()
            .map(|c| match c {
                '０'..='９'
                | '．'
                | '，'
                | '＋'
                | '－'
                | '％'
                | '＄'
                | 'Ｅ'
                | 'ｅ'
                | '（'
                | '）'
                | '／'
                | '：' => char::from_u32(c as u32 - 0xFEE0).unwrap_or(c),
                '\u{3000}' => ' ',
                '￥' => '¥',
                _ => c,
            })
            .collect(),
    )
}

/// Upper case one character at a time, as Excel's `UPPER` and VBA's `UCase`
/// do: a letter whose upper case is longer stays as it is (`ß` stays `ß`,
/// not `SS`), so the text keeps its length.
pub(crate) fn excel_upper(s: &str) -> String {
    s.chars()
        .map(|c| {
            let mut upper = c.to_uppercase();
            match (upper.next(), upper.next()) {
                (Some(u), None) => u,
                _ => c,
            }
        })
        .collect()
}

/// Lower case one character at a time, as Excel's `LOWER` and VBA's
/// `LCase` do: `İ` becomes `i`, without a combining dot.
pub(crate) fn excel_lower(s: &str) -> String {
    s.chars()
        .map(|c| c.to_lowercase().next().unwrap_or(c))
        .collect()
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn width_conversions_round_trip_voiced_kana() {
        assert_eq!(to_halfwidth("ガッコウ　ＡＢＣ"), "ｶﾞｯｺｳ ABC");
        assert_eq!(to_halfwidth("パーティー。「ヴ」"), "ﾊﾟｰﾃｨｰ｡｢ｳﾞ｣");
        assert_eq!(to_halfwidth("ひらがな漢字"), "ひらがな漢字");
        assert_eq!(to_fullwidth("ｶﾞｯｺｳ ABC"), "ガッコウ　ＡＢＣ");
        assert_eq!(to_fullwidth("ﾊﾟｰﾃｨｰ｡｢ｳﾞ｣"), "パーティー。「ヴ」");
        assert_eq!(to_fullwidth("ﾞｱ"), "゛ア");
    }

    #[test]
    fn kana_conversions() {
        assert_eq!(to_katakana("ひらがなゔ"), "ヒラガナヴ");
        assert_eq!(to_hiragana("カタカナヴ漢"), "かたかなゔ漢");
    }

    #[test]
    fn byte_and_utf16_widths() {
        assert_eq!("ｱｲｳ".chars().map(dbcs_width).sum::<usize>(), 3);
        assert_eq!("あA".chars().map(dbcs_width).sum::<usize>(), 3);
        assert_eq!(utf16_len("𠮷野家"), 4);
        assert_eq!(cp1252_high(128), Some('€'));
        assert_eq!(cp1252_high(65), None);
        assert_eq!(
            normalize_fullwidth_number("１，２３４．５").as_deref(),
            Some("1,234.5")
        );
        assert_eq!(normalize_fullwidth_number("123"), None);
    }
}
