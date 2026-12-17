# European languages

elixcee keeps all text as Unicode, so Hungarian `ő`/`ű`, Polish `ł`, Czech
`ř`, Greek and Cyrillic work in cells, formulas, names and VBA like any other
text. This page lists what is specific to European workbooks and files.

## Number formats

A locale tag in a number format switches month names, day names and the
AM/PM marker, the way Excel does. Both forms work: `[$-40E]` and
`[$-hu-HU]` (or just `[$-hu]`).

| Language | Tag | `mmmm` / `mmm` | `dddd` / `ddd` | AM/PM |
|---|---|---|---|---|
| Hungarian | `[$-40E]` | március / márc. | szerda / Sze | de. / du. |
| German | `[$-407]` | März / Mär | Mittwoch / Mi | AM / PM |
| French | `[$-40C]` | mars / mars | mercredi / mer. | AM / PM |
| Spanish | `[$-C0A]` | marzo / mar. | miércoles / mi. | a. m. / p. m. |
| Italian | `[$-410]` | marzo / mar | mercoledì / mer | AM / PM |
| Portuguese | `[$-816]` (PT), `[$-416]` (BR) | março / mar | quarta-feira | AM / PM |
| Dutch | `[$-413]` | maart / mrt | woensdag / wo | AM / PM |
| Polish | `[$-415]` | marzec / mar | środa / śr. | AM / PM |
| Czech | `[$-405]` | březen / III | středa / st | dop. / odp. |
| Slovak | `[$-41B]` | marec / 3 | streda / st | AM / PM |
| Russian | `[$-419]` | март / март | среда / Ср | AM / PM |
| Ukrainian | `[$-422]` | березень / бер. | середа / ср | дп / пп |
| Swedish | `[$-41D]` | mars / mars | onsdag / ons | fm / em |
| Danish | `[$-406]` | marts / mar | onsdag / ons. | AM / PM |
| Norwegian | `[$-414]` | mars / mar | onsdag / ons | am / pm |
| Finnish | `[$-40B]` | maaliskuu / maalis | keskiviikko / ke | ap. / ip. |
| Greek | `[$-408]` | Μάρτιος / Μάρ | Τετάρτη / Τετ | πμ / μμ |
| Turkish | `[$-41F]` | Mart / Mar | Çarşamba / Çar | ÖÖ / ÖS |
| Romanian | `[$-418]` | martie / mar. | miercuri / mie. | a.m. / p.m. |
| Croatian | `[$-41A]` | ožujak / ožu | srijeda / sri | AM / PM |
| Slovenian | `[$-424]` | marec / mar. | sreda / sre. | dop. / pop. |
| Bulgarian | `[$-402]` | март / мар | сряда / ср | AM / PM |

`TEXT(45000,"[$-hu-HU]yyyy. mmmm d., dddd")` gives `2023. március 15., szerda`.
`mmmmm` gives the first letter of the month name, and `A/P` gives the full
marker, as Excel does under a locale tag.

The names are what Excel for Mac 16.108 shows, measured for every month,
weekday and marker
([measurement](measurements/excel-mac-locale-names-2026-12-16.json)); a unit
test compares all of them. Excel keeps the nominative month name after a day
(`15 styczeń`, `15 январь`), and so does elixcee.

The tag does not change the decimal or thousands separator. In Excel those
follow the computer's regional settings, so `[$-40E]#,##0.00` shows
`1,234.50` on an English or Japanese system. elixcee always shows `.` and `,`.

## CSV and TSV

Excel in most European countries saves CSV with `;` between fields, a decimal
comma (`3,5`) and often a Windows code page instead of UTF-8.

| Need | CLI | Python |
|---|---|---|
| Decimal comma | `--decimal ,` (the delimiter then defaults to `;`) | `read_csv(path, decimal=",")`, `write_csv(..., decimal=",")` |
| Thousands separator | `--thousands space` (also matches the no-break spaces Excel writes), `--thousands .` or `--thousands "'"` | `thousands=" "`, `"."` or `"'"` |
| Central European (hu, pl, cs, sk, hr, sl, ro) | `--encoding windows-1250` (or `cp1250`) | `encoding="cp1250"` |
| Western European | `--encoding windows-1252` (or `cp1252`) | `encoding="cp1252"` |
| Cyrillic, Greek, Turkish, Baltic | `windows-1251`, `windows-1253`, `windows-1254`, `windows-1257` | `cp1251`, `cp1253`, `cp1254`, `cp1257` |

```sh
elixcee convert export.csv book.xlsx --encoding windows-1250 --decimal , --thousands space
elixcee convert book.xlsx export.csv --encoding windows-1250 --decimal ,
```

```python
import elixcee.csv as xcsv

vm = xcsv.read_csv("export.csv", encoding="cp1250", decimal=",", thousands=" ")
xcsv.write_csv(vm, "back.csv", encoding="cp1250", decimal=",")
```

Grouping must be in threes, so with `--thousands .` the text `1.234,5` becomes
1234.5 but `1.23` stays text. Codes such as `007` stay text as before. Writing
never adds a thousands separator. Code pages need the `legacy-formats`
feature, which the release CLI binaries and the Python wheel include.

A file in a Windows code page is not detected on its own: without an
encoding, non-UTF-8 text is read as Shift_JIS, and an error asks for
`--encoding`. Name the code page explicitly.

## Formulas and VBA

| Feature | Behaviour |
|---|---|
| `UPPER`, `LOWER`, VBA `UCase`, `LCase`, `StrConv` | One letter in, one letter out, as in Excel: `UPPER("straße")` = `STRAßE`, `LOWER("İ")` = `i`. |
| `NUMBERVALUE` | `NUMBERVALUE("1 234,5", ",", " ")` = 1234.5. |
| `LEN`, `MID`, `FIND`, ... | Count characters, so `LEN("Győr")` = 4. |

## Not yet

- `CODE` and VBA `Asc` return Unicode code points (`CODE("ő")` = 337), not
  the code-page byte Excel on Windows returns.
- `TEXT` and `VALUE` don't read the decimal comma from a locale; only
  `NUMBERVALUE` takes separators.
- Locale tags for regional variants not listed above (for example `[$-C07]`
  German in Austria) fall back to English names.
- Text sorting and comparison follow Unicode code points, not a language's
  alphabetical order (Hungarian `cs` after `c`, for example).
