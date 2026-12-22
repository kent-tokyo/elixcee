//! Filters, data validation, conditional formats and comments.

use super::*;

pub(super) fn parse_filter_criteria_xml(filter_column_span: &str) -> Option<FilterCriteria> {
    let mut iter = XmlIter::new(filter_column_span);
    let mut values = Vec::new();
    let mut date_groups = Vec::new();
    let mut is_blank = false;
    let mut custom_filters: Vec<(String, String)> = Vec::new();
    let mut custom_and = true;
    let mut top10: Option<(bool, bool, f64)> = None;

    while let Some(ev) = iter.next_ev() {
        let (Ev::Open(tag, ref attrs) | Ev::SelfClose(tag, ref attrs)) = ev else {
            continue;
        };
        match tag.split(':').next_back().unwrap_or(tag) {
            "filters" => {
                if matches!(attr_get(attrs, "blank"), Some("1")) {
                    is_blank = true;
                }
            }
            "filter" => {
                if let Some(v) = attr_get(attrs, "val") {
                    values.push(v.to_string());
                }
            }
            "dateGroupItem" => {
                date_groups.push(DateGroupItem {
                    year: attr_get(attrs, "year").and_then(|v| v.parse().ok()),
                    month: attr_get(attrs, "month").and_then(|v| v.parse().ok()),
                    day: attr_get(attrs, "day").and_then(|v| v.parse().ok()),
                    hour: attr_get(attrs, "hour").and_then(|v| v.parse().ok()),
                    minute: attr_get(attrs, "minute").and_then(|v| v.parse().ok()),
                    second: attr_get(attrs, "second").and_then(|v| v.parse().ok()),
                    date_time_grouping: attr_get(attrs, "dateTimeGrouping")
                        .unwrap_or("")
                        .to_string(),
                });
            }
            "customFilters" => {
                custom_and = matches!(attr_get(attrs, "and"), Some("1"));
            }
            "customFilter" => {
                custom_filters.push((
                    attr_get(attrs, "operator").unwrap_or("equal").to_string(),
                    attr_get(attrs, "val").unwrap_or("").to_string(),
                ));
            }
            "top10" => {
                top10 = Some((
                    attr_get(attrs, "top").map(|v| v != "0").unwrap_or(true),
                    matches!(attr_get(attrs, "percent"), Some("1")),
                    attr_get(attrs, "val")
                        .and_then(|v| v.parse().ok())
                        .unwrap_or(0.0),
                ));
            }
            _ => {}
        }
    }
    if let Some((top, percent, val)) = top10 {
        return Some(FilterCriteria::Top10 { top, percent, val });
    }
    if !custom_filters.is_empty() {
        let mut it = custom_filters.into_iter();
        let (op1, val1) = it.next().unwrap();
        let (op2, val2) = match it.next() {
            Some((o, v)) => (Some(o), Some(v)),
            None => (None, None),
        };
        return Some(FilterCriteria::Custom {
            op1,
            val1,
            and: custom_and,
            op2,
            val2,
        });
    }
    if !date_groups.is_empty() {
        return Some(FilterCriteria::DateGroup(date_groups));
    }
    if is_blank {
        return Some(FilterCriteria::Blank);
    }
    if !values.is_empty() {
        return Some(FilterCriteria::Values(values));
    }
    None
}

pub(super) fn parse_filter_column_xml(span: &str) -> Option<FilterColumn> {
    let (tag_start, tag_close_rel, full_name) = find_next_open_tag(span, 0)?;
    let name_end = tag_start + 1 + full_name.len();
    let raw_attrs = &span[name_end..name_end + tag_close_rel];
    let attrs_str = raw_attrs.trim_end().strip_suffix('/').unwrap_or(raw_attrs);
    let attrs = parse_attrs(attrs_str);
    let col_offset = attr_get(&attrs, "colId")?.parse().ok()?;
    Some(FilterColumn {
        col_offset,
        hidden_button: matches!(attr_get(&attrs, "hiddenButton"), Some("1")),
        show_button: attr_get(&attrs, "showButton")
            .map(|v| v != "0")
            .unwrap_or(true),
        criteria: parse_filter_criteria_xml(span)?,
        raw_span: Some(span.to_string()),
        dirty: false,
    })
}

/// Parses a sheet's standalone `<autoFilter>`, if any (0.16.0-B). Tolerant of any single
/// `<filterColumn>` that fails to parse (skipped, matching `xlsx_data_validations`'s own
/// per-record tolerance) -- a bare `<autoFilter ref="...">` with no children at all
/// parses to `Some` with an empty `columns` list, not `None`.
pub(crate) fn xlsx_autofilter(sheet_xml: &str) -> Option<AutoFilterDef> {
    let span = extract_raw_element(sheet_xml, "autoFilter")?;
    let ref_range = span_attr_str(&span, "ref").and_then(|s| parse_merge_ref(&s))?;
    let columns = extract_records(&span, "autoFilter", "filterColumn")
        .iter()
        .filter_map(|s| parse_filter_column_xml(s))
        .collect();
    Some(AutoFilterDef { ref_range, columns })
}

/// One `<dataValidation>` record (0.16.0-C), parsed from a raw span `extract_records`
/// already isolated. `raw_span` is the write-time source of truth: it preserves every
/// attribute/child this struct doesn't model (e.g. the real `xr:uid` extension GUID seen
/// on `fixture3`'s own data validation) byte-for-byte for anything not explicitly
/// re-patched. `dirty` marks a rule whose `sqref` has been shifted since `raw_span` was
/// captured (a structural edit) -- the writer only re-patches `raw_span` (via
/// `with_attr`, touching just the `sqref` attribute) for `dirty` rules, so an untouched
/// rule's bytes never move at all. Freshly-added rules (`add_data_validation_on_sheet`)
/// build `raw_span` directly from the given fields and are never `dirty` -- there is
/// nothing stale to reconcile.
#[derive(Clone, Debug, PartialEq)]
pub struct DataValidationRule {
    pub validation_type: String,
    pub operator: Option<String>,
    /// Raw `<formula1>` text, unparsed and unevaluated -- a `list` type's formula1 is
    /// often a literal comma-separated string (`"Yes,No,Maybe"`) rather than a cell
    /// reference; this project's own persist-only scope for 0.16.0 never needs to tell
    /// the two apart.
    pub formula1: Option<String>,
    pub formula2: Option<String>,
    pub allow_blank: bool,
    pub show_input_message: bool,
    pub prompt_title: Option<String>,
    pub prompt: Option<String>,
    pub show_error_message: bool,
    pub error_style: Option<String>,
    pub error_title: Option<String>,
    pub error: Option<String>,
    /// Parsed `sqref` areas, 1-based inclusive rects -- `ST_Sqref` is a SPACE-delimited
    /// list of ranges (distinct from `<definedName>`'s comma-delimited multi-area
    /// grammar), each of which may be a single cell (`"E1"`, no colon, confirmed against
    /// `fixture3`'s real `sqref="E1"`) or a range (`"A1:C4"`).
    pub sqref: Vec<MergeRect>,
    pub dirty: bool,
    pub raw_span: String,
}

/// Fields for a NEW data-validation rule (`Vm::add_data_validation_on_sheet`), grouped
/// into one struct to keep that method's (and `build_data_validation_span`'s, `src/
/// lib.rs`) signature small -- mirrors `StyleAttrEdit`'s own grouping of `set_style`'s
/// many optional fields. `show_input_message`/`show_error_message` are deliberately NOT
/// separate fields here: the caller-facing `add_data_validation` derives them from
/// whether a prompt/error message was actually given (see that method's own doc
/// comment), so by the time a `DataValidationSpec` exists they're already resolved and
/// live on `DataValidationRule` directly, not duplicated here.
#[derive(Clone, Debug)]
pub struct DataValidationSpec {
    pub validation_type: String,
    pub operator: Option<String>,
    pub formula1: Option<String>,
    pub formula2: Option<String>,
    pub allow_blank: bool,
    pub show_input_message: bool,
    pub prompt_title: Option<String>,
    pub prompt: Option<String>,
    pub show_error_message: bool,
    pub error_style: Option<String>,
    pub error_title: Option<String>,
    pub error: Option<String>,
}

/// Splits and parses an `ST_Sqref` value ("A1:B2 D5") into its individual 1-based
/// inclusive ranges, tolerant of any unparseable token (skipped, not fatal) -- matches
/// this reader's existing "contributes nothing" tolerance elsewhere (e.g. an
/// unresolvable table part). Uses `elixcee_types::parse_range_addr`'s own single-cell-or-
/// range convention, not `parse_merge_ref`'s colon-required one -- a real `sqref` token
/// commonly has no colon at all.
pub(super) fn parse_sqref(s: &str) -> Vec<MergeRect> {
    s.split_whitespace()
        .filter_map(elixcee_types::parse_range_addr)
        .collect()
}

pub(super) fn parse_data_validation_xml(span: &str) -> Option<DataValidationRule> {
    let mut iter = XmlIter::new(span);
    let mut rule: Option<DataValidationRule> = None;
    let mut in_formula1 = false;
    let mut in_formula2 = false;
    let mut f1_text = String::new();
    let mut f2_text = String::new();

    let as_bool = |attrs: &[Attr], name: &str| {
        attr_get(attrs, name)
            .map(|v| matches!(v, "1" | "true" | "TRUE"))
            .unwrap_or(false)
    };

    while let Some(ev) = iter.next_ev() {
        match ev {
            Ev::Open(tag, ref attrs) | Ev::SelfClose(tag, ref attrs) => {
                let local = tag.split(':').next_back().unwrap_or(tag);
                match local {
                    "dataValidation" => {
                        rule = Some(DataValidationRule {
                            validation_type: attr_get(attrs, "type").unwrap_or("none").to_string(),
                            operator: attr_get(attrs, "operator").map(|s| s.to_string()),
                            formula1: None,
                            formula2: None,
                            allow_blank: as_bool(attrs, "allowBlank"),
                            show_input_message: as_bool(attrs, "showInputMessage"),
                            prompt_title: attr_get(attrs, "promptTitle").map(|s| s.to_string()),
                            prompt: attr_get(attrs, "prompt").map(|s| s.to_string()),
                            show_error_message: as_bool(attrs, "showErrorMessage"),
                            error_style: attr_get(attrs, "errorStyle").map(|s| s.to_string()),
                            error_title: attr_get(attrs, "errorTitle").map(|s| s.to_string()),
                            error: attr_get(attrs, "error").map(|s| s.to_string()),
                            sqref: attr_get(attrs, "sqref")
                                .map(parse_sqref)
                                .unwrap_or_default(),
                            dirty: false,
                            raw_span: span.to_string(),
                        });
                    }
                    "formula1" if !matches!(ev, Ev::SelfClose(_, _)) => {
                        in_formula1 = true;
                        f1_text.clear();
                    }
                    "formula2" if !matches!(ev, Ev::SelfClose(_, _)) => {
                        in_formula2 = true;
                        f2_text.clear();
                    }
                    _ => {}
                }
            }
            Ev::Close(tag) => {
                let local = tag.split(':').next_back().unwrap_or(tag);
                match local {
                    "formula1" if in_formula1 => {
                        if let Some(r) = rule.as_mut() {
                            r.formula1 = Some(f1_text.clone());
                        }
                        in_formula1 = false;
                    }
                    "formula2" if in_formula2 => {
                        if let Some(r) = rule.as_mut() {
                            r.formula2 = Some(f2_text.clone());
                        }
                        in_formula2 = false;
                    }
                    _ => {}
                }
            }
            Ev::Text(ref text) => {
                if in_formula1 {
                    f1_text.push_str(text);
                } else if in_formula2 {
                    f2_text.push_str(text);
                }
            }
        }
    }
    rule
}

/// Parses every `<dataValidation>` record inside `sheet_xml`'s `<dataValidations>`
/// container (0.16.0-C), tolerant of any single record that fails to parse (skipped, not
/// fatal). Empty when the sheet has no `<dataValidations>` at all.
pub(crate) fn xlsx_data_validations(sheet_xml: &str) -> Vec<DataValidationRule> {
    extract_records(sheet_xml, "dataValidations", "dataValidation")
        .iter()
        .filter_map(|span| parse_data_validation_xml(span))
        .collect()
}

/// Parses each worksheet-level conditional-format block's `sqref`. Rule
/// bodies remain opaque; block identity is sufficient for both All and Same
/// format-condition `SpecialCells` queries.
pub(crate) fn xlsx_conditional_format_ranges(sheet_xml: &str) -> Vec<Vec<MergeRect>> {
    extract_all_raw_elements(sheet_xml, "conditionalFormatting")
        .into_iter()
        .filter_map(|span| {
            let mut iter = XmlIter::new(&span);
            while let Some(ev) = iter.next_ev() {
                match ev {
                    Ev::Open(tag, attrs) | Ev::SelfClose(tag, attrs)
                        if tag.split(':').next_back() == Some("conditionalFormatting") =>
                    {
                        let ranges = attr_get(&attrs, "sqref")
                            .map(parse_sqref)
                            .unwrap_or_default();
                        return (!ranges.is_empty()).then_some(ranges);
                    }
                    _ => {}
                }
            }
            None
        })
        .collect()
}

/// Parses the first supported `cfRule` in each worksheet conditional-format block.
pub(crate) fn xlsx_conditional_formats(sheet_xml: &str) -> Vec<ConditionalFormatDef> {
    extract_all_raw_elements(sheet_xml, "conditionalFormatting")
        .into_iter()
        .filter_map(|span| {
            let mut iter = XmlIter::new(&span);
            let mut sqref = Vec::new();
            let mut rule_type = None;
            let mut operator = None;
            let mut priority = None;
            let mut stop_if_true = false;
            let mut dxf_id = None;
            let mut formulas = Vec::new();
            let mut in_formula = false;
            while let Some(ev) = iter.next_ev() {
                match ev {
                    Ev::Open(tag, attrs) | Ev::SelfClose(tag, attrs) => {
                        match tag.split(':').next_back() {
                            Some("conditionalFormatting") => {
                                sqref = attr_get(&attrs, "sqref")
                                    .map(parse_sqref)
                                    .unwrap_or_default()
                            }
                            Some("cfRule") => {
                                rule_type = attr_get(&attrs, "type").map(str::to_string);
                                operator = attr_get(&attrs, "operator").map(str::to_string);
                                priority =
                                    attr_get(&attrs, "priority").and_then(|v| v.parse().ok());
                                stop_if_true =
                                    matches!(attr_get(&attrs, "stopIfTrue"), Some("1" | "true"));
                                dxf_id = attr_get(&attrs, "dxfId").and_then(|v| v.parse().ok());
                            }
                            Some("formula") => {
                                in_formula = true;
                                if formulas.len() < 2 {
                                    formulas.push(String::new());
                                }
                            }
                            _ => {}
                        }
                    }
                    Ev::Close(tag) => {
                        if tag.split(':').next_back() == Some("formula") {
                            in_formula = false;
                        }
                    }
                    Ev::Text(text) => {
                        if in_formula && let Some(formula) = formulas.last_mut() {
                            formula.push_str(&text);
                        }
                    }
                }
            }
            let rule_type = rule_type?;
            let formula1 = formulas.first()?.clone();
            Some(ConditionalFormatDef {
                sqref,
                rule_type,
                operator,
                formula1,
                formula2: formulas.get(1).cloned(),
                priority,
                stop_if_true,
                dxf_id,
                dxf: None,
            })
        })
        .filter(|rule| !rule.sqref.is_empty())
        .collect()
}

/// Parses legacy comment/note anchors from an `xl/comments*.xml` part.
pub(crate) fn xlsx_comment_cells(comments_xml: &str) -> Vec<(u32, u32)> {
    let mut iter = XmlIter::new(comments_xml);
    let mut cells = HashSet::new();
    while let Some(ev) = iter.next_ev() {
        match ev {
            Ev::Open(tag, attrs) | Ev::SelfClose(tag, attrs)
                if tag.split(':').next_back() == Some("comment") =>
            {
                if let Some(cell) = attr_get(&attrs, "ref").and_then(parse_cell_ref) {
                    cells.insert(cell);
                }
            }
            _ => {}
        }
    }
    let mut cells: Vec<_> = cells.into_iter().collect();
    cells.sort_unstable();
    cells
}

/// Parses legacy comment authors and rich-text runs into a small, plain-text projection.
/// Threaded comments and formatting runs remain outside this projection.
pub(crate) fn xlsx_comment_notes(comments_xml: &str) -> Vec<CommentNote> {
    let mut iter = XmlIter::new(comments_xml);
    let mut authors = Vec::new();
    let mut author_text = String::new();
    let mut in_author = false;
    let mut current: Option<((u32, u32), usize, String)> = None;
    let mut in_text = false;
    let mut notes = Vec::new();
    while let Some(ev) = iter.next_ev() {
        match ev {
            Ev::Open(tag, attrs) | Ev::SelfClose(tag, attrs) => match tag.split(':').next_back() {
                Some("author") => {
                    in_author = true;
                    author_text.clear();
                }
                Some("comment") => {
                    if let Some(cell) = attr_get(&attrs, "ref").and_then(parse_cell_ref) {
                        let id = attr_get(&attrs, "authorId")
                            .and_then(|value| value.parse().ok())
                            .unwrap_or(usize::MAX);
                        current = Some((cell, id, String::new()));
                    }
                }
                Some("t") if current.is_some() => in_text = true,
                _ => {}
            },
            Ev::Close(tag) => match tag.split(':').next_back() {
                Some("author") => {
                    authors.push(std::mem::take(&mut author_text));
                    in_author = false;
                }
                Some("t") => in_text = false,
                Some("comment") => {
                    if let Some((cell, id, text)) = current.take() {
                        notes.push(CommentNote {
                            cell,
                            author: authors.get(id).cloned().unwrap_or_default(),
                            text,
                        });
                    }
                }
                _ => {}
            },
            Ev::Text(text) => {
                if in_author {
                    author_text.push_str(&text);
                }
                if in_text && let Some((_, _, current_text)) = current.as_mut() {
                    current_text.push_str(&decode_xstring(&text));
                }
            }
        }
    }
    notes.sort_by_key(|note| note.cell);
    notes.dedup_by_key(|note| note.cell);
    notes
}
