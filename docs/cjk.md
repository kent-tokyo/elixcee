# Japanese, Chinese and Korean workbooks

elixcee is built and tested against workbooks written in Japanese, Chinese
and Korean. This page lists what works, with examples, and what is still
missing. 日本語・中文・한국어 workbooks are first-class input.

## Reading

| Topic | Behaviour |
|---|---|
| Furigana | Phonetic readings (`<rPh>`) are not mixed into cell values: `得意先`, not `得意先トクイサキ`. |
| Dates | Japanese era formats (`ggge"年"m"月"d"日"`, `[$-ja-JP-x-gannen]` 元年), `[DBNum1]` kanji dates, Korean `yyyy"년" m"월" d"일"` and the East Asian built-in date formats (ids 27–36, 50–58) are recognised as dates. |
| CSV / TSV | `elixcee convert` and Python `read_csv`/`read_tsv` read UTF-8, UTF-16 (BOM) and Shift_JIS without being told; GBK, Big5, EUC-KR and other encodings with `--encoding gbk` / `encoding="gbk"`. The release CLI binaries and the Python wheel include this; a `cargo install` build needs `--features legacy-formats`. |
| Legacy encodings | CSV, HTML and SpreadsheetML files saved as `.xls` in Shift_JIS are read when the `legacy-formats` feature is on. Real Excel 97-2003 `.xls` workbooks store text as Unicode and are read in every build; Excel 5.0/95 workbooks in Shift_JIS/GBK/Big5/EUC-KR need the feature. |
| Names | Sheet names, defined names, table names and LET/LAMBDA parameters can be written in any script: `=SUM(金額)`, `=売上!A1`, `=LET(税率,0.1,A1*税率)`. |

## Writing

| Topic | Behaviour |
|---|---|
| Furigana | Readings survive a save, also when the macro adds new strings, so Excel's `PHONETIC` and sort-by-reading keep working. |
| Styles | East Asian fonts (`游ゴシック` with its charset), vertical text (`textRotation="255"`) and CJK number formats are kept as they are. |
| Text | Strings, sheet names and comments are written as UTF-8 inside the workbook. |
| CSV / TSV | `elixcee convert book.xlsx out.csv --encoding shift_jis` (also `cp932`, `gbk`, `big5`, `euc-kr`) and Python `write_csv(..., encoding="cp932")` write legacy encodings for tools that need them; a character the encoding can't hold is an error, not a silent `?`. |

## Formulas

| Function | Behaviour |
|---|---|
| `ASC` | Full-width to half-width, including voiced and small kana and Japanese punctuation: `ASC("ガッコウ　ＡＢＣ")` = `ｶﾞｯｺｳ ABC`. |
| `JIS` / `DBCS` | Half-width to full-width; `ｶﾞ` joins into `ガ`. |
| `LEN` | Counts UTF-16 code units like Excel: `LEN("𠮷野家")` = 4. |
| `LENB`, `LEFTB`, `MIDB`, `RIGHTB`, `FINDB`, `SEARCHB`, `REPLACEB` | Double-byte widths: ASCII and half-width katakana count 1, other characters 2. |
| `VALUE`, `NUMBERVALUE`, arithmetic | Full-width digits are numbers: `VALUE("１２３")` = 123, `"１２３"+1` = 124. |
| `TEXT` | `aaa` / `aaaa` (水 / 水曜日), `G/標準` / `G/通用格式` / `G/표준` (General), `[DBNum1]` 千二百三十四, `[DBNum2]` 壱阡弐百参拾四, `[DBNum3]` １２３４, Japanese eras, `上午/下午` and `오전/오후`. |
| Locale tags | `[$-411]`/`[$-ja-JP]`, `[$-804]`/`[$-zh-CN]`, `[$-404]`/`[$-zh-TW]` and `[$-412]`/`[$-ko-KR]` switch month and weekday names and the AM/PM marker: `TEXT(45000,"[$-804]dddd")` = `星期三`, `TEXT(45000,"[$-412]dddd")` = `수요일`. |

## VBA

| Feature | Behaviour |
|---|---|
| `StrConv` | `vbWide`, `vbNarrow`, `vbKatakana`, `vbHiragana` and their combinations with the case constants: `StrConv("ｶﾀｶﾅ", vbHiragana + vbWide)` = `かたかな`. |
| `Len`, `LenB` | UTF-16 code units and their bytes: `LenB("あいう")` = 6. |
| `Format` | Date formats with Japanese eras and weekdays: `Format(Date, "ggge年m月d日(aaa)")`, `Format(Now, "yyyy/mm/dd hh:nn")`, `[DBNum1]`, and the named date formats (`Short Date`, `Long Date`, ...). |
| `Range.Text` | Shows the cell the way its CJK number format displays it. |

## Not yet

- `PHONETIC` returns the cell's text, not its furigana.
- `StrConv(s, vbFromUnicode)` / `vbUnicode` (ANSI byte strings) and the
  byte-string functions `LeftB`, `MidB`, `InStrB`, `AscB` in VBA.
- `Asc` and `CODE` return Unicode code points, not Shift_JIS codes.
- `vbTextCompare` and `SEARCH` don't treat full-width and half-width forms as
  equal.
- `[DBNum1]` in Chinese and Korean locales uses Japanese numerals.
- Column auto-fit (`AutoFit`) does not measure text; full-width characters
  therefore get no extra width.
