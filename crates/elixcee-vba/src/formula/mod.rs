//! Number formats, text widths and random numbers that VBA shares with
//! worksheet formulas.

pub mod cjk;
pub mod numfmt;
pub mod numfmt_locales;
pub mod rand;

pub use numfmt::{
    format_number as numfmt_format_number, format_text as numfmt_format_text, is_date_format,
};

/// The random-number functions under the path worksheet code uses.
pub mod eval {
    pub use super::rand::{vba_randomize, vba_rnd};
}

/// Locale used by worksheet functions that interpret localized format codes.
#[derive(Debug, Default, Clone, Copy, PartialEq, Eq)]
pub enum FormulaLocale {
    #[default]
    EnUs,
    JaJp,
}

impl FormulaLocale {
    /// The language tag, `en-US` or `ja-JP`.
    pub fn as_str(self) -> &'static str {
        match self {
            Self::EnUs => "en-US",
            Self::JaJp => "ja-JP",
        }
    }
}

impl std::str::FromStr for FormulaLocale {
    type Err = String;

    /// Parses `en-US` or `ja-JP`, ignoring case.
    fn from_str(tag: &str) -> Result<Self, String> {
        [Self::EnUs, Self::JaJp]
            .into_iter()
            .find(|locale| tag.eq_ignore_ascii_case(locale.as_str()))
            .ok_or_else(|| "formula locale must be en-US or ja-JP".to_string())
    }
}
