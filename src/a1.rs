//! A1-style address text.

/// 1-based column number to letters (`1` -> `A`, `27` -> `AA`); `0` is empty.
pub(crate) fn column_letters(mut col: u32) -> String {
    let mut bytes = Vec::new();
    while col > 0 {
        col -= 1;
        bytes.push(b'A' + (col % 26) as u8);
        col /= 26;
    }
    bytes.reverse();
    bytes.into_iter().map(char::from).collect()
}
