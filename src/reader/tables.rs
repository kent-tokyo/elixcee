//! Table parts: model, edits and rendering.

use super::*;

/// One `<tableColumn>` entry inside a `<table>`'s `<tableColumns>` (0.16.0-A1).
#[derive(Clone, Debug, PartialEq)]
pub struct TableColumn {
    pub id: Option<String>,
    pub name: String,
    pub totals_row_function: Option<String>,
    pub totals_row_label: Option<String>,
    /// Raw `<calculatedColumnFormula>` text, unparsed and unevaluated -- structured
    /// references are out of scope for 0.16.0-A (see `TableDef`'s own doc comment).
    pub calculated_column_formula: Option<String>,
}

/// A parsed `xl/tables/tableN.xml` part (0.16.0-A1), read-only. `<fonts>`/`<fills>`/
/// `<borders>`-style deep interpretation is never needed here -- only the table's own
/// structural metadata is modeled.
#[derive(Clone, Debug, PartialEq)]
pub struct TableDef {
    pub name: String,
    /// Distinct from `name` in real Excel (the identifier structured references and
    /// the UI use, unique workbook-wide) -- defaults to `name` when the `displayName`
    /// attribute happens to be absent (real Excel always writes both, but nothing
    /// technically requires it).
    pub display_name: String,
    /// 1-based inclusive `(top-left, bottom-right)`, from `ref="A1:C4"`.
    pub ref_range: MergeRect,
    /// Defaults to 1 per ECMA-376 §18.5.1.2 when the `headerRowCount` attribute is
    /// absent (no fixture in this repo exercises a non-default value).
    pub header_row_count: u32,
    pub totals_row_count: u32,
    /// Defaults to `true` per the `CT_Table` XSD when the `totalsRowShown` attribute
    /// is absent (real Excel/`fixture3` always writes it explicitly either way).
    pub totals_row_shown: bool,
    pub columns: Vec<TableColumn>,
    /// `<tableStyleInfo name="...">`'s name, when present.
    pub style_name: Option<String>,
    /// The table's own nested `<autoFilter ref="...">`, when present -- structural
    /// only.
    pub auto_filter_ref: Option<MergeRect>,
    /// `auto_filter_ref`'s own `<filterColumn>` children (0.16.0-B2), parsed the same
    /// way as a standalone `AutoFilterDef.columns` -- reuses `FilterColumn`/
    /// `FilterCriteria` and the same `col_offset` convention (0-based, relative to
    /// `auto_filter_ref`'s own left edge, not `ref_range`'s). Empty when
    /// `auto_filter_ref` is `None` or has no active criteria yet.
    pub autofilter_columns: Vec<FilterColumn>,
    /// Normalized `xl/tables/tableN.xml` part path this table was parsed from
    /// (0.16.0-A2) -- lets the writer find the right `raw_entries` key to surgically
    /// patch. Empty for a table built programmatically (never happens today -- no
    /// table-creation API exists yet, 0.16.0-A3).
    pub source_part: String,
    /// Edits requested via `edit_table` since load, applied against `source_part`'s
    /// RAW bytes at save time (`apply_table_edits`) rather than reserializing this
    /// struct -- `TableDef`/`TableColumn` are lossy read projections (no `id`,
    /// `xr:uid`/`xr3:uid` extension GUIDs, or original attribute order), so a full
    /// reserialize would silently drop them. See
    /// `internal_docs/tables-0.16.0-a-design.md`'s A2 Addendum.
    pub(crate) pending_edits: Vec<TableEditOp>,
}

/// One requested change to a table, recorded at `edit_table` call time and applied,
/// in order, against the table's original raw XML bytes at save time (0.16.0-A2).
#[derive(Clone, Debug, PartialEq)]
pub(crate) enum TableEditOp {
    SetDisplayName(String),
    Resize(MergeRect),
    /// The nested `<autoFilter ref="...">`'s own `ref`, kept in sync with `Resize`
    /// whenever a structural edit shifts both together (`shift_tables_for_structural_edit`)
    /// -- closes a real gap 0.16.0-A1 left behind: the in-memory shift was already
    /// correct, but never reached the saved file. See the A2 Addendum.
    ResizeAutoFilter(MergeRect),
    SetStyle(Option<String>),
    SetTotalsRowShown(bool),
    AddColumn(String),
    RemoveColumn(String),
    /// Sets (replacing any existing entry for the same `col_offset`) one
    /// `<filterColumn>` on the table's own nested `<autoFilter>` (0.16.0-B2).
    SetFilterColumn(u32, FilterCriteria),
    /// Removes `col_offset`'s `<filterColumn>` entry, if any.
    ClearFilterColumn(u32),
}

pub(super) fn col_letters(mut col: u32) -> String {
    let mut s = String::new();
    while col > 0 {
        let rem = ((col - 1) % 26) as u8;
        s.push((b'A' + rem) as char);
        col = (col - 1) / 26;
    }
    s.chars().rev().collect()
}

pub(super) fn format_merge_ref(rect: &MergeRect) -> String {
    let ((r1, c1), (r2, c2)) = *rect;
    format!("{}{}:{}{}", col_letters(c1), r1, col_letters(c2), r2)
}

pub(crate) fn span_attr_str(span: &str, attr_name: &str) -> Option<String> {
    let (tag_start, tag_close_rel, full_name) = find_next_open_tag(span, 0)?;
    let name_end = tag_start + 1 + full_name.len();
    let raw_attrs = &span[name_end..name_end + tag_close_rel];
    let attrs_str = raw_attrs.trim_end().strip_suffix('/').unwrap_or(raw_attrs);
    attr_get(&parse_attrs(attrs_str), attr_name).map(|s| s.to_string())
}

/// Order of `<table>`'s own top-level children per ECMA-376 `CT_Table`'s sequence,
/// as confirmed against real bytes (`autoFilter` -> `tableColumns` -> `tableStyleInfo`;
/// `sortState` -- unseen in any fixture -- placed per spec sequence, not independently
/// verified). Shared by every `with_ordered_child` call in `apply_table_edits`.
pub(super) const TABLE_CHILD_ORDER: &[&str] =
    &["autoFilter", "sortState", "tableColumns", "tableStyleInfo"];

/// Applies `edits` in order against `table_xml` (the table's ORIGINAL raw bytes),
/// returning the patched document. Surgical, not a reserialize: every op touches only
/// the specific attribute/child it changes via `with_attr`/`with_ordered_child`,
/// leaving `id`, `xr:uid`/`xr3:uid`, attribute order, and every untouched column's
/// raw span byte-identical. See `TableDef::pending_edits`.
pub(crate) fn apply_table_edits(table_xml: &str, edits: &[TableEditOp]) -> String {
    let mut xml = table_xml.to_string();
    for edit in edits {
        xml = match edit {
            TableEditOp::SetDisplayName(name) => with_attr(&xml, "displayName", name),
            TableEditOp::Resize(rect) => with_attr(&xml, "ref", &format_merge_ref(rect)),
            TableEditOp::ResizeAutoFilter(rect) => match extract_raw_element(&xml, "autoFilter") {
                Some(old) => {
                    let new_child = with_attr(&old, "ref", &format_merge_ref(rect));
                    with_ordered_child(&xml, "autoFilter", TABLE_CHILD_ORDER, Some(&new_child))
                }
                None => xml,
            },
            TableEditOp::SetStyle(Some(name)) => {
                let new_child = match extract_raw_element(&xml, "tableStyleInfo") {
                    Some(old) => with_attr(&old, "name", name),
                    None => format!("<tableStyleInfo name=\"{}\"/>", crate::xml_escape(name)),
                };
                with_ordered_child(&xml, "tableStyleInfo", TABLE_CHILD_ORDER, Some(&new_child))
            }
            TableEditOp::SetStyle(None) => {
                with_ordered_child(&xml, "tableStyleInfo", TABLE_CHILD_ORDER, None)
            }
            TableEditOp::SetTotalsRowShown(shown) => {
                with_attr(&xml, "totalsRowShown", if *shown { "1" } else { "0" })
            }
            TableEditOp::AddColumn(name) => {
                let mut spans = extract_records(&xml, "tableColumns", "tableColumn");
                let next_id = spans
                    .iter()
                    .filter_map(|s| span_attr_str(s, "id").and_then(|v| v.parse::<u32>().ok()))
                    .max()
                    .unwrap_or(0)
                    + 1;
                spans.push(format!(
                    "<tableColumn id=\"{next_id}\" name=\"{}\"/>",
                    crate::xml_escape(name)
                ));
                let new_child = format!(
                    "<tableColumns count=\"{}\">{}</tableColumns>",
                    spans.len(),
                    spans.concat()
                );
                with_ordered_child(&xml, "tableColumns", TABLE_CHILD_ORDER, Some(&new_child))
            }
            TableEditOp::RemoveColumn(name) => {
                let spans: Vec<String> = extract_records(&xml, "tableColumns", "tableColumn")
                    .into_iter()
                    .filter(|s| span_attr_str(s, "name").as_deref() != Some(name.as_str()))
                    .collect();
                let new_child = format!(
                    "<tableColumns count=\"{}\">{}</tableColumns>",
                    spans.len(),
                    spans.concat()
                );
                with_ordered_child(&xml, "tableColumns", TABLE_CHILD_ORDER, Some(&new_child))
            }
            TableEditOp::SetFilterColumn(col_offset, criteria) => {
                match extract_raw_element(&xml, "autoFilter") {
                    Some(af) => {
                        let ref_str = span_attr_str(&af, "ref").unwrap_or_default();
                        let mut cols: Vec<String> =
                            extract_records(&af, "autoFilter", "filterColumn")
                                .into_iter()
                                .filter(|c| {
                                    span_attr_str(c, "colId").and_then(|v| v.parse::<u32>().ok())
                                        != Some(*col_offset)
                                })
                                .collect();
                        cols.push(crate::build_filter_column_xml(&FilterColumn {
                            col_offset: *col_offset,
                            hidden_button: false,
                            show_button: true,
                            criteria: criteria.clone(),
                            raw_span: None,
                            dirty: false,
                        }));
                        let new_af = crate::rebuild_autofilter_container(
                            Some(&af),
                            &ref_str,
                            &cols.concat(),
                        );
                        with_ordered_child(&xml, "autoFilter", TABLE_CHILD_ORDER, Some(&new_af))
                    }
                    None => xml,
                }
            }
            TableEditOp::ClearFilterColumn(col_offset) => {
                match extract_raw_element(&xml, "autoFilter") {
                    Some(af) => {
                        let ref_str = span_attr_str(&af, "ref").unwrap_or_default();
                        let cols: Vec<String> = extract_records(&af, "autoFilter", "filterColumn")
                            .into_iter()
                            .filter(|c| {
                                span_attr_str(c, "colId").and_then(|v| v.parse::<u32>().ok())
                                    != Some(*col_offset)
                            })
                            .collect();
                        let new_af = crate::rebuild_autofilter_container(
                            Some(&af),
                            &ref_str,
                            &cols.concat(),
                        );
                        with_ordered_child(&xml, "autoFilter", TABLE_CHILD_ORDER, Some(&new_af))
                    }
                    None => xml,
                }
            }
        };
    }
    xml
}

/// Every `Id="rIdN"` value declared by a `.rels` document's `<Relationship>` elements, as
/// raw strings (0.16.0-A3) -- used to pick a fresh, non-colliding id when inserting one
/// more relationship into an existing worksheet `.rels` file. Unlike `workbook_rels_decls`
/// (which deliberately drops ids, since that caller always reassigns fresh ones for every
/// entry it carries over), a NEW relationship inserted alongside existing ones must avoid
/// colliding with whichever ids the source already used.
pub(crate) fn relationship_ids(xml: &str) -> Vec<String> {
    let mut ids = vec![];
    let mut iter = XmlIter::new(xml);
    while let Some(ev) = iter.next_ev() {
        if let Ev::Open(tag, ref attrs) | Ev::SelfClose(tag, ref attrs) = ev {
            let local = tag.split(':').next_back().unwrap_or(tag);
            if local == "Relationship"
                && let Some(id) = attr_get(attrs, "Id")
            {
                ids.push(id.to_string());
            }
        }
    }
    ids
}

/// Serializes a freshly-created `TableDef` (0.16.0-A3) into a full `<table>...</table>`
/// document from scratch. Safe only because a NEW table has no existing raw bytes to
/// preserve -- unlike `apply_table_edits`, which surgically patches an EXISTING table's
/// original bytes specifically to avoid dropping the `id`/`xr:uid`/`xr3:uid` extension
/// GUIDs `TableDef` doesn't store. Omits those GUIDs entirely -- confirmed safely
/// omittable by inspecting a real `openpyxl`-authored table directly, which ships to real
/// users without them. Includes an `<autoFilter ref="...">` matching the table's own
/// `ref` (also confirmed against the same real sample: openpyxl always includes one, even
/// with no filter criteria), embedding any `autofilter_columns` already set on this
/// `TableDef` before its first save (0.16.0-B2) -- always built fresh via
/// `build_filter_column_xml`, never a `raw_span` to preserve, since the table itself
/// never existed on disk before now.
pub(crate) fn render_table_xml(table: &TableDef, table_id: u32) -> String {
    let table_ref = format_merge_ref(&table.ref_range);
    let mut out = format!(
        concat!(
            "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n",
            "<table xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" ",
            "id=\"{}\" name=\"{}\" displayName=\"{}\" ref=\"{}\" headerRowCount=\"1\" ",
            "totalsRowShown=\"0\">",
        ),
        table_id,
        crate::xml_escape(&table.name),
        crate::xml_escape(&table.display_name),
        table_ref,
    );
    // 0.16.0-B2: a freshly created table can already have filter criteria set on it
    // (via set_table_*_filter, before the first save) -- embed them the same way
    // apply_table_edits' SetFilterColumn op does for an existing table, via
    // build_filter_column_xml, since a brand-new table's own filter columns are
    // ALWAYS fresh (never a raw_span to preserve).
    if table.autofilter_columns.is_empty() {
        out.push_str(&format!("<autoFilter ref=\"{table_ref}\"/>"));
    } else {
        let body: String = table
            .autofilter_columns
            .iter()
            .map(crate::build_filter_column_xml)
            .collect();
        out.push_str(&format!(
            "<autoFilter ref=\"{table_ref}\">{body}</autoFilter>"
        ));
    }
    out.push_str(&format!("<tableColumns count=\"{}\">", table.columns.len()));
    for (i, col) in table.columns.iter().enumerate() {
        out.push_str(&format!(
            "<tableColumn id=\"{}\" name=\"{}\"/>",
            i + 1,
            crate::xml_escape(&col.name)
        ));
    }
    out.push_str("</tableColumns>");
    if let Some(style) = &table.style_name {
        out.push_str(&format!(
            "<tableStyleInfo name=\"{}\" showFirstColumn=\"0\" showLastColumn=\"0\" \
             showRowStripes=\"1\" showColumnStripes=\"0\"/>",
            crate::xml_escape(style)
        ));
    }
    out.push_str("</table>\n");
    out
}
