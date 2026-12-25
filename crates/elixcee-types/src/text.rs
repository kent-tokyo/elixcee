//! [`Text`]: the string held by [`crate::Variant::Str`].

use std::borrow::Borrow;
use std::fmt;
use std::ops::Deref;

/// A string of 16 bytes that stores up to 15 bytes
/// inline (most cell text) and longer text in a shared, reference-counted
/// buffer, so cloning is cheap. Dereferences to `str`; convert with
/// `Text::from` / `.into()` from `String` and `&str`, and back with
/// `String::from(text)` or `to_string()`.
#[derive(Clone, Default, PartialEq, Eq, PartialOrd, Ord, Hash)]
pub struct Text(ecow::EcoString);

impl Text {
    /// An empty text.
    pub const fn new() -> Self {
        Text(ecow::EcoString::new())
    }

    /// The text as `&str`.
    pub fn as_str(&self) -> &str {
        self.0.as_str()
    }

    /// Appends `s`.
    pub fn push_str(&mut self, s: &str) {
        self.0.push_str(s);
    }

    /// Appends `c`.
    pub fn push(&mut self, c: char) {
        self.0.push(c);
    }

    /// The text as an owned `String`.
    pub fn into_string(self) -> String {
        self.0.into()
    }
}

impl Deref for Text {
    type Target = str;
    fn deref(&self) -> &str {
        self.0.as_str()
    }
}

impl AsRef<str> for Text {
    fn as_ref(&self) -> &str {
        self
    }
}

impl AsRef<std::ffi::OsStr> for Text {
    fn as_ref(&self) -> &std::ffi::OsStr {
        self.as_str().as_ref()
    }
}

impl AsRef<std::path::Path> for Text {
    fn as_ref(&self) -> &std::path::Path {
        self.as_str().as_ref()
    }
}

impl AsRef<[u8]> for Text {
    fn as_ref(&self) -> &[u8] {
        self.as_bytes()
    }
}

impl Borrow<str> for Text {
    fn borrow(&self) -> &str {
        self
    }
}

impl fmt::Debug for Text {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        fmt::Debug::fmt(self.as_str(), f)
    }
}

impl fmt::Display for Text {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        fmt::Display::fmt(self.as_str(), f)
    }
}

impl fmt::Write for Text {
    fn write_str(&mut self, s: &str) -> fmt::Result {
        self.push_str(s);
        Ok(())
    }
}

impl From<&str> for Text {
    fn from(s: &str) -> Self {
        Text(s.into())
    }
}

impl From<&mut str> for Text {
    fn from(s: &mut str) -> Self {
        Text((&*s).into())
    }
}

impl From<String> for Text {
    fn from(s: String) -> Self {
        Text(s.into())
    }
}

impl From<&String> for Text {
    fn from(s: &String) -> Self {
        Text(s.as_str().into())
    }
}

impl From<&Text> for Text {
    fn from(s: &Text) -> Self {
        s.clone()
    }
}

impl From<Box<str>> for Text {
    fn from(s: Box<str>) -> Self {
        Text((&*s).into())
    }
}

impl From<std::borrow::Cow<'_, str>> for Text {
    fn from(s: std::borrow::Cow<'_, str>) -> Self {
        Text(s.as_ref().into())
    }
}

impl From<char> for Text {
    fn from(c: char) -> Self {
        Text(c.into())
    }
}

impl From<Text> for String {
    fn from(t: Text) -> Self {
        t.0.into()
    }
}

impl From<&Text> for String {
    fn from(t: &Text) -> Self {
        t.as_str().to_owned()
    }
}

impl From<Text> for Box<str> {
    fn from(t: Text) -> Self {
        t.as_str().into()
    }
}

impl<'a> FromIterator<&'a char> for Text {
    fn from_iter<I: IntoIterator<Item = &'a char>>(iter: I) -> Self {
        iter.into_iter().copied().collect()
    }
}

impl FromIterator<char> for Text {
    fn from_iter<I: IntoIterator<Item = char>>(iter: I) -> Self {
        Text(iter.into_iter().collect())
    }
}

impl<'a> FromIterator<&'a str> for Text {
    fn from_iter<I: IntoIterator<Item = &'a str>>(iter: I) -> Self {
        let mut text = Text::new();
        for s in iter {
            text.push_str(s);
        }
        text
    }
}

impl FromIterator<String> for Text {
    fn from_iter<I: IntoIterator<Item = String>>(iter: I) -> Self {
        let mut text = Text::new();
        for s in iter {
            text.push_str(&s);
        }
        text
    }
}

impl Extend<char> for Text {
    fn extend<I: IntoIterator<Item = char>>(&mut self, iter: I) {
        for c in iter {
            self.push(c);
        }
    }
}

impl<'a> Extend<&'a str> for Text {
    fn extend<I: IntoIterator<Item = &'a str>>(&mut self, iter: I) {
        for s in iter {
            self.push_str(s);
        }
    }
}

impl std::ops::Add<&str> for Text {
    type Output = Text;
    fn add(mut self, rhs: &str) -> Text {
        self.push_str(rhs);
        self
    }
}

impl std::ops::AddAssign<&str> for Text {
    fn add_assign(&mut self, rhs: &str) {
        self.push_str(rhs);
    }
}

macro_rules! text_eq {
    ($($other:ty),*) => {$(
        impl PartialEq<$other> for Text {
            fn eq(&self, other: &$other) -> bool {
                self.as_str() == AsRef::<str>::as_ref(other)
            }
        }
        impl PartialEq<Text> for $other {
            fn eq(&self, other: &Text) -> bool {
                AsRef::<str>::as_ref(self) == other.as_str()
            }
        }
    )*};
}
text_eq!(str, String, std::borrow::Cow<'_, str>);

impl PartialEq<&str> for Text {
    fn eq(&self, other: &&str) -> bool {
        self.as_str() == *other
    }
}

impl PartialEq<Text> for &str {
    fn eq(&self, other: &Text) -> bool {
        *self == other.as_str()
    }
}

impl PartialEq<&Text> for Text {
    fn eq(&self, other: &&Text) -> bool {
        self == *other
    }
}

impl PartialEq<String> for &Text {
    fn eq(&self, other: &String) -> bool {
        self.as_str() == other
    }
}

impl PartialEq<str> for &Text {
    fn eq(&self, other: &str) -> bool {
        self.as_str() == other
    }
}

#[cfg(test)]
mod tests {
    use super::Text;

    #[test]
    fn text_is_small_and_reads_like_a_string() {
        assert_eq!(std::mem::size_of::<Text>(), 16);
        let short = Text::from("fifteen bytes!!");
        let long = Text::from("a text longer than fifteen bytes".to_string());
        assert_eq!(short, "fifteen bytes!!");
        assert_eq!(long.len(), 32);
        assert_eq!(
            format!("{short}/{long:?}"),
            "fifteen bytes!!/\"a text longer than fifteen bytes\""
        );
        let mut grown = short.clone();
        grown.push_str(" and more");
        assert_eq!(String::from(grown), "fifteen bytes!! and more");
        assert!(Text::from("a").as_str() < "b");
    }

    #[test]
    fn every_conversion_and_comparison() {
        use std::borrow::{Borrow, Cow};
        use std::fmt::Write as _;
        let mut owned = String::from("m");
        let from: [Text; 8] = [
            Text::from("m"),
            Text::from(owned.as_mut_str()),
            Text::from(&owned),
            Text::from(&Text::from("m")),
            Text::from(Box::<str>::from("m")),
            Text::from(Cow::Borrowed("m")),
            Text::from('m'),
            ['m'].iter().collect(),
        ];
        for t in &from {
            assert_eq!(*t, *"m");
            assert_eq!(*"m", *t);
            assert_eq!(*t, owned);
            assert_eq!(owned, *t);
            assert_eq!(*t, Cow::Borrowed("m"));
            assert_eq!(Cow::Borrowed("m"), *t);
            assert_eq!(*t, "m");
            assert_eq!("m", *t);
            assert_eq!(*t, t);
            assert_eq!(t, owned);
            assert!(t == *"m");
        }
        let t = Text::new() + "a";
        assert_eq!(AsRef::<str>::as_ref(&t), "a");
        assert_eq!(AsRef::<[u8]>::as_ref(&t), b"a");
        assert_eq!(AsRef::<std::ffi::OsStr>::as_ref(&t), "a");
        assert_eq!(
            AsRef::<std::path::Path>::as_ref(&t),
            std::path::Path::new("a")
        );
        assert_eq!(Borrow::<str>::borrow(&t), "a");
        let mut w = t.clone();
        write!(w, "{}", 1).unwrap();
        w += "b";
        w.extend(['c']);
        w.extend(["d"]);
        assert_eq!(w.into_string(), "a1bcd");
        assert_eq!(String::from(&t), "a");
        assert_eq!(&*Box::<str>::from(t), "a");
        assert_eq!(["a", "b"].into_iter().collect::<Text>(), "ab");
        assert_eq!(vec![String::from("c")].into_iter().collect::<Text>(), "c");
    }
}
