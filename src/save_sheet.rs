//! Worksheet XML and shared strings.

use super::*;

pub(super) trait XmlSink {
    fn xml_str(&mut self, value: &str) -> std::io::Result<()>;
    fn xml_char(&mut self, value: char) -> std::io::Result<()>;
    fn xml_fmt(&mut self, args: std::fmt::Arguments<'_>) -> std::io::Result<()>;
}

impl XmlSink for String {
    fn xml_str(&mut self, value: &str) -> std::io::Result<()> {
        self.push_str(value);
        Ok(())
    }

    fn xml_char(&mut self, value: char) -> std::io::Result<()> {
        self.push(value);
        Ok(())
    }

    fn xml_fmt(&mut self, args: std::fmt::Arguments<'_>) -> std::io::Result<()> {
        use std::fmt::Write as _;
        self.write_fmt(args)
            .map_err(|_| std::io::Error::other("XML string formatting failed"))
    }
}

pub(super) struct ZipXmlSink<W>(pub(super) W);

impl<W: std::io::Write> XmlSink for ZipXmlSink<W> {
    fn xml_str(&mut self, value: &str) -> std::io::Result<()> {
        self.0.write_all(value.as_bytes())
    }

    fn xml_char(&mut self, value: char) -> std::io::Result<()> {
        let mut buf = [0u8; 4];
        self.0.write_all(value.encode_utf8(&mut buf).as_bytes())
    }

    fn xml_fmt(&mut self, args: std::fmt::Arguments<'_>) -> std::io::Result<()> {
        std::io::Write::write_fmt(&mut self.0, args)
    }
}

/// A bounded writer wrapper that checks the host-owned cancellation flag at
/// every XML write boundary. The underlying writer remains responsible for
/// buffering and ZIP compression; this wrapper adds no workbook-sized buffer.
pub(super) struct CancellableWriter<'a, W> {
    pub(super) cancellation: Option<&'a std::sync::atomic::AtomicBool>,
    pub(super) inner: W,
}

impl<W: std::io::Write> std::io::Write for CancellableWriter<'_, W> {
    fn write(&mut self, bytes: &[u8]) -> std::io::Result<usize> {
        if self
            .cancellation
            .is_some_and(|flag| flag.load(std::sync::atomic::Ordering::Relaxed))
        {
            return Err(std::io::Error::other(
                "CANCELED: workbook save was canceled",
            ));
        }
        let written = self.inner.write(bytes)?;
        if self
            .cancellation
            .is_some_and(|flag| flag.load(std::sync::atomic::Ordering::Relaxed))
        {
            return Err(std::io::Error::other(
                "CANCELED: workbook save was canceled",
            ));
        }
        Ok(written)
    }

    fn flush(&mut self) -> std::io::Result<()> {
        if self
            .cancellation
            .is_some_and(|flag| flag.load(std::sync::atomic::Ordering::Relaxed))
        {
            return Err(std::io::Error::other(
                "CANCELED: workbook save was canceled",
            ));
        }
        self.inner.flush()
    }
}

pub(super) struct TemporaryOutputGuard {
    pub(super) path: Option<std::path::PathBuf>,
}

impl TemporaryOutputGuard {
    pub(super) fn new(path: std::path::PathBuf) -> Self {
        Self { path: Some(path) }
    }

    pub(super) fn disarm(&mut self) {
        self.path = None;
    }
}

impl Drop for TemporaryOutputGuard {
    fn drop(&mut self) {
        if let Some(path) = self.path.take() {
            let _ = std::fs::remove_file(path);
        }
    }
}

#[allow(clippy::too_many_arguments)]
pub(super) fn write_xlsx_sheet<'a, W: XmlSink>(
    vm: &'a Vm,
    sheet_name: &str,
    str_index: &mut StrIndex<'a>,
    fragments: &OpaqueWorksheetFragments,
    style_override: Option<&std::collections::HashMap<(u32, u32), u32>>,
    row_style_override: Option<&std::collections::HashMap<u32, u32>>,
    column_style_override: Option<&[(u32, u32, u32)]>,
    out: &mut W,
) -> std::io::Result<()> {
    out.xml_str("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n")?;
    match fragments.root_attrs {
        Some(attrs) => {
            out.xml_str("<worksheet ")?;
            out.xml_str(attrs)?;
            out.xml_str(">\n")?;
        }
        None => out.xml_str(
            "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">\n",
        )?,
    }
    // CT_Worksheet order (§8): sheetPr, dimension, sheetViews, sheetFormatPr, cols,
    // sheetData, ... — dimension is deliberately never emitted here (see design doc's
    // "dropped from 0.10.0-B's scope" note: it's derived from cell data, not opaque view
    // state, so carrying the source's stale value verbatim would be actively wrong after
    // a macro writes outside the original range).
    for fragment in [
        fragments.sheet_pr,
        fragments.sheet_views,
        fragments.sheet_format_pr,
    ]
    .into_iter()
    .flatten()
    {
        out.xml_str(fragment)?;
        out.xml_char('\n')?;
    }

    let sheet_key = sheet_name.to_lowercase();
    let rich_text_cells = vm
        .xl
        .rich_text_cells
        .get(&sheet_key)
        .filter(|m| !m.is_empty());
    // `style_override` contains only sheets participating in a pending cell-style
    // operation. A missing sheet falls back to the unchanged VM map below.
    let style_indices = style_override.or_else(|| vm.xl.cell_style_indices.get(&sheet_key));
    let visibility = vm.xl.sheet_visibility.get(&sheet_key);
    let hidden_columns = visibility
        .map(|v| v.hidden_columns.as_slice())
        .unwrap_or(&[]);
    let hidden_rows = visibility.map(|v| v.hidden_rows.as_slice()).unwrap_or(&[]);
    let row_heights = vm.xl.row_heights.get(&sheet_key);
    let column_widths = vm.xl.column_widths.get(&sheet_key);
    // `row_style_override`/`column_style_override` (0.15.0-C2) follow the exact same
    // present-for-every-sheet-whenever-anything-is-pending-anywhere convention as
    // `style_override` above.
    let row_styles = row_style_override.or_else(|| vm.xl.row_styles.get(&sheet_key));
    let column_styles =
        column_style_override.or_else(|| vm.xl.column_styles.get(&sheet_key).map(|v| v.as_slice()));

    // <cols> — schema-ordered before <sheetData>. Merged by exact (min,max)
    // range rather than emitted as two independent passes: a source `<col>`
    // can carry `hidden="1"` and `customWidth="1" width="..."` together on
    // one element (the reader parses both attributes off the SAME element
    // into these two separate maps -- see `reader.rs`'s `"col" =>` arm), and
    // this is the inverse of that, restoring the combined shape when both
    // maps agree on the same range rather than splitting it into two
    // elements. A hidden interval and a width triple that DON'T share the
    // same exact range (real producers don't always coalesce ranges either,
    // confirmed via openpyxl -- see `internal_docs/openpyxl-gap-audit.md`'s
    // "Implementation notes for P2: row height / column width") land as
    // separate `<col>` elements, same as those independent, unmerged
    // real-world shapes.
    let mut col_attrs: ColAttrsMap = std::collections::BTreeMap::new();
    for iv in hidden_columns {
        col_attrs.entry((iv.start, iv.end)).or_default().0 = true;
    }
    if let Some(widths) = column_widths {
        for &(min, max, width) in widths {
            col_attrs.entry((min, max)).or_default().1 = Some(width);
        }
    }
    // `style=` (0.15.0-C2) merges onto the same exact-range convention as hidden/width
    // above -- a style range that doesn't share its exact (min,max) with a hidden/width
    // range lands as its own separate `<col>` element, same as the pre-existing
    // hidden/width mismatch case already does.
    if let Some(styles) = column_styles {
        for &(min, max, style) in styles {
            col_attrs.entry((min, max)).or_default().2 = Some(style);
        }
    }
    if let Some(outline) = fragments.outline {
        for (&col, &entry) in &outline.cols {
            col_attrs.entry((col, col)).or_default().3 = Some(entry);
        }
    }
    if !col_attrs.is_empty() {
        out.xml_str("<cols>\n")?;
        for ((min, max), (hidden, width, style, outline)) in disjoint_col_attrs(col_attrs) {
            let width_attr = width
                .map(|w| format!(" customWidth=\"1\" width=\"{w}\""))
                .unwrap_or_default();
            let style_attr = style.map(|s| format!(" style=\"{s}\"")).unwrap_or_default();
            let hidden_attr = if hidden { " hidden=\"1\"" } else { "" };
            let outline_attr = outline_attrs(outline);
            out.xml_fmt(format_args!(
                "<col min=\"{min}\" max=\"{max}\"{width_attr}{style_attr}{hidden_attr}{outline_attr}/>\n"
            ))?;
        }
        out.xml_str("</cols>\n")?;
    }

    out.xml_str("<sheetData>\n")?;

    if let Some(cells) = vm.get_sheet_cells(sheet_name) {
        // One flat list of packed `(row << 32 | col)` positions, in row then
        // column order. `None` is style-only; column zero is an empty-row
        // marker, never a cell (including for sparse hidden/height/style
        // rows). Plain values are copied out while the map is walked, so
        // writing them needs no second visit to the map.
        let mut ordered_cells: Vec<(u64, SheetSlot<'_>)> = Vec::with_capacity(cells.len());
        for (&(r, c), v) in cells.iter() {
            if r > 0 && c > 0 {
                ordered_cells.push((
                    ((r as u64) << 32) | c as u64,
                    if cells.opaque_errors.contains(&(r, c)) {
                        SheetSlot::Cell(v)
                    } else {
                        PlainValue::of(v).map_or(SheetSlot::Cell(v), SheetSlot::Plain)
                    },
                ));
            }
        }
        // A value-less, pre-formatted cell (e.g. a merged-cell anchor styled but never
        // given a value — `fixture1`'s own `B1:C1`) has no entry in `cells` at all:
        // `populate_from_sheets` only inserts a `cells` entry from a real `<v>`/formula,
        // while `cell_style_indices` is populated unconditionally from the raw `s="N"`
        // attribute (see that field's own doc comment). Without this, such a cell's own
        // `<c>` element — and its style — was silently dropped on every save. `style_
        // indices` here is already the RESOLVED effective map (`style_override` when any
        // `set_number_format`/`set_style` edit is pending anywhere, falling back to
        // `vm.cell_style_indices` otherwise), so a cell newly styled via one of those
        // calls with no prior value is covered too, not just one preserved from the
        // loaded source.
        // The map hands cells out in row, then column order already; only
        // the positions added below need sorting in.
        let from_map = ordered_cells.len();
        if let Some(styles) = style_indices {
            for &(r, c) in styles.keys() {
                if r > 0 && c > 0 && !cells.contains_key(&(r, c)) {
                    ordered_cells.push((((r as u64) << 32) | c as u64, SheetSlot::Empty));
                }
            }
        }
        // A hidden row (or one with an explicit height) with no cell data
        // still needs its own <row .../> element for the attribute to
        // actually apply to a real reader — hidden-ness/height are <row>
        // attributes, so an absent element is just default/visible/
        // default-height. Expanded per-row (not min/max like <col>) because
        // that's what a real <row>-element-per-row source already looks like.
        for iv in hidden_rows {
            for r in iv.start..=iv.end {
                ordered_cells.push(((r as u64) << 32, SheetSlot::Empty));
            }
        }
        if let Some(heights) = row_heights {
            for &r in heights.keys() {
                ordered_cells.push(((r as u64) << 32, SheetSlot::Empty));
            }
        }
        if let Some(styles) = row_styles {
            for &r in styles.keys() {
                ordered_cells.push(((r as u64) << 32, SheetSlot::Empty));
            }
        }
        let row_outline = fragments.outline.map(|o| &o.rows);
        if let Some(rows) = row_outline {
            for &r in rows.keys() {
                ordered_cells.push(((r as u64) << 32, SheetSlot::Empty));
            }
        }
        if ordered_cells.len() > from_map {
            sort_packed_cells(&mut ordered_cells);
        }
        let mut cell_ref_buffer = [0u8; 17];
        // Rows are assembled in memory and handed to `out` in large batches:
        // every `out` write passes through cancellation checks, a BufWriter
        // and the zip compressor, which costs far more per call than the
        // few bytes of one cell.
        let mut buf = String::with_capacity(SHEET_XML_BATCH_BYTES + 4096);
        for row_cells in ordered_cells.chunk_by(|a, b| a.0 >> 32 == b.0 >> 32) {
            if buf.len() >= SHEET_XML_BATCH_BYTES {
                out.xml_str(&buf)?;
                buf.clear();
            }
            let out = &mut buf;
            let row = (row_cells[0].0 >> 32) as u32;
            let row_hidden = hidden_rows
                .iter()
                .any(|iv| iv.start <= row && row <= iv.end);
            let hidden_attr = if row_hidden { " hidden=\"1\"" } else { "" };
            let height_attr = row_heights
                .and_then(|m| m.get(&row))
                .map(|ht| format!(" customHeight=\"1\" ht=\"{ht}\""))
                .unwrap_or_default();
            let style_attr = row_styles
                .and_then(|m| m.get(&row))
                .map(|s| format!(" s=\"{s}\" customFormat=\"1\""))
                .unwrap_or_default();

            out.push_str("<row r=\"");
            push_u64(out, u64::from(row));
            out.push('"');
            out.push_str(&height_attr);
            out.push_str(&style_attr);
            out.push_str(hidden_attr);
            if let Some(entry) = row_outline.and_then(|rows| rows.get(&row)) {
                out.push_str(&outline_attrs(Some(*entry)));
            }
            out.push_str(">\n");
            for &(position, content) in row_cells {
                let c = position as u32;
                if c == 0 {
                    continue;
                }
                let cell_ref = xlsx_cell_ref(row, c, &mut cell_ref_buffer);
                let style_idx = style_indices.and_then(|m| m.get(&(row, c)).copied());
                if let Some(rich) = rich_text_cells.and_then(|m| m.get(&(row, c)))
                    && slot_holds_plain_text(&content, &rich.text)
                {
                    // Rich text gets its own shared-string entry: the `<si>`
                    // with its runs, keyed apart from the plain text.
                    let idx = shared_string_index(str_index, &rich.sst_key);
                    out.push_str("<c r=\"");
                    out.push_str(cell_ref);
                    out.push('"');
                    if let Some(idx) = style_idx {
                        out.push_str(" s=\"");
                        push_u64(out, u64::from(idx));
                        out.push('"');
                    }
                    out.push_str(" t=\"s\"><v>");
                    push_u64(out, idx as u64);
                    out.push_str("</v></c>\n");
                    continue;
                }
                match content {
                    SheetSlot::Plain(value) => {
                        push_plain_cell_xml(out, cell_ref, value, str_index, style_idx);
                        out.push('\n');
                    }
                    SheetSlot::Cell(content) => {
                        if let Variant::Str(code) = &content.value
                            && cells.opaque_errors.contains(&(row, c))
                        {
                            let style = style_idx.map(|idx| format!(" s=\"{idx}\""));
                            let formula = content.formula.as_deref().map(xlsx_formula_text);
                            xlsx_error_xml(
                                out,
                                cell_ref,
                                style.as_deref(),
                                formula.as_deref(),
                                code,
                            )?;
                            out.xml_char('\n')?;
                            continue;
                        }
                        if xlsx_cell_xml(
                            out,
                            cell_ref,
                            &content.value,
                            str_index,
                            style_idx,
                            content.formula.as_deref(),
                        )? {
                            out.xml_char('\n')?;
                        }
                    }
                    // Value-less, style-only cell — matches real Excel's own
                    // `<c r="A1" s="5"/>` shape for a formatted-but-empty cell.
                    SheetSlot::Empty => {
                        if let Some(idx) = style_idx {
                            out.xml_fmt(format_args!("<c r=\"{cell_ref}\" s=\"{idx}\"/>\n"))?;
                        }
                    }
                }
            }
            out.xml_str("</row>\n")?;
        }
        out.xml_str(&buf)?;
    }

    out.xml_str("</sheetData>\n")?;

    // <sheetProtection> -- CT_Worksheet: sheetData, sheetCalcPr, sheetProtection,
    // protectedRanges, scenarios, autoFilter, ...
    if let Some(protection) = fragments.sheet_protection {
        out.xml_str(protection)?;
        out.xml_char('\n')?;
    }

    // <autoFilter> — schema-ordered after <sheetData>/before <mergeCells> (CT_Worksheet's
    // real sequence has sheetCalcPr/sheetProtection/protectedRanges/scenarios/autoFilter
    // between sheetData and mergeCells; none of the earlier ones are emitted here, but
    // autoFilter itself is byte-preserved verbatim — see `OpaqueWorksheetFragments::
    // auto_filter`'s doc comment). Verified against openpyxl's own writer order
    // (`worksheet/_writer.py`'s `write_tail`), not guessed.
    //
    // 0.16.0-B: an untouched sheet's `<autoFilter>` passes through byte-identical exactly
    // as before this feature existed (`fragments.auto_filter`, captured from `source_xml`
    // same as every other opaque fragment here); a touched one (add/remove/set/clear a
    // filter column, a real structural-edit shift, or a copy with no source XML at all) is
    // regenerated from current `Vm` state instead — same `*_touched`-gated pattern as
    // `<dataValidations>` just below. See `resolve_autofilter_for_sheet`'s own doc comment.
    let af_output = if vm.xl.autofilters_touched.contains(&sheet_key) {
        resolve_autofilter_for_sheet(vm, &sheet_key, fragments.auto_filter)
    } else {
        fragments.auto_filter.map(str::to_string)
    };
    if let Some(af) = af_output {
        out.xml_str(&af)?;
        out.xml_char('\n')?;
    }

    // <mergeCells> — schema-ordered after <sheetData>.
    if let Some(merges) = vm.xl.merged_ranges.get(&sheet_key)
        && !merges.is_empty()
    {
        out.xml_fmt(format_args!("<mergeCells count=\"{}\">\n", merges.len()))?;
        for rect in merges {
            out.xml_fmt(format_args!(
                "<mergeCell ref=\"{}\"/>\n",
                merge_rect_to_a1(rect)
            ))?;
        }
        out.xml_str("</mergeCells>\n")?;
    }

    // CT_Worksheet order (§8): mergeCells, phoneticPr, conditionalFormatting,
    // dataValidations, hyperlinks, printOptions, pageMargins, ... — printOptions has no
    // fixture evidence yet, still not emitted. conditionalFormatting's real position
    // (immediately after phoneticPr, before dataValidations) is confirmed against real
    // bytes, not just this comment's own claim — both fixture3 and fixture4 show exactly
    // this order. `<dxfs>` (which a `dxfId` here may reference) is never touched by any
    // `<cellXfs>`/`<fonts>`/`<fills>`/`<borders>` resolve pass, so a preserved rule's
    // `dxfId` stays valid regardless of any style mutation — see
    // `OpaqueWorksheetFragments::conditional_formatting`'s own doc comment.
    if let Some(pp) = fragments.phonetic_pr {
        out.xml_str(pp)?;
        out.xml_char('\n')?;
    }
    for cf in fragments.conditional_formatting {
        out.xml_str(cf)?;
        out.xml_char('\n')?;
    }
    // 0.16.0-C: an untouched sheet's `<dataValidations>` passes through byte-identical
    // exactly as before this feature existed (`fragments.data_validations`, captured
    // from `source_xml` same as every other opaque fragment above); a touched one
    // (add/remove/a real structural-edit shift, or a copy with no source XML at all) is
    // regenerated from current `Vm` state instead. See `resolve_data_validations_for_sheet`'s
    // own doc comment.
    let dv_output = if vm.xl.data_validations_touched.contains(&sheet_key) {
        resolve_data_validations_for_sheet(vm, &sheet_key, fragments.data_validations)
    } else {
        fragments.data_validations.map(str::to_string)
    };
    if let Some(dv) = dv_output {
        out.xml_str(&dv)?;
        out.xml_char('\n')?;
    }

    // <hyperlinks> — reconstructed from filtered children, not a single opaque blob
    // (unlike every other fragment above/below). `CT_Hyperlinks`' own `<hyperlink>`
    // child is `minOccurs="1"` (confirmed against the real XSD): if every hyperlink was
    // r:id-backed and got filtered out, the container itself must be omitted entirely --
    // an empty `<hyperlinks/>` would be invalid XML, not merely "nothing to show".
    if !fragments.hyperlinks.is_empty() {
        out.xml_str("<hyperlinks>\n")?;
        for hyperlink in fragments.hyperlinks {
            out.xml_str(hyperlink)?;
            out.xml_char('\n')?;
        }
        out.xml_str("</hyperlinks>\n")?;
    }

    for fragment in [
        fragments.print_options,
        fragments.page_margins,
        fragments.page_setup,
        fragments.header_footer,
        fragments.row_breaks,
        fragments.col_breaks,
    ]
    .into_iter()
    .flatten()
    {
        out.xml_str(fragment)?;
        out.xml_char('\n')?;
    }

    // CT_Worksheet order (§8): ... pageMargins, pageSetup, headerFooter, rowBreaks,
    // colBreaks, customProperties, cellWatches, ignoredErrors, smartTags, drawing,
    // legacyDrawing, legacyDrawingHF, drawingHF, picture, oleObjects, controls,
    // webPublishItems, tableParts, extLst. headerFooter..smartTags aren't emitted yet, so
    // drawing/legacyDrawing's schema-correct position is still simply "right after
    // pageSetup" until one of those unemitted slots is restored too.
    if let Some(d) = fragments.drawing {
        out.xml_str(d)?;
        out.xml_char('\n')?;
    }
    if let Some(ld) = fragments.legacy_drawing {
        out.xml_str(ld)?;
        out.xml_char('\n')?;
    }

    if let Some(objects) = fragments.objects {
        out.xml_str(objects)?;
        out.xml_char('\n')?;
    }
    if let Some(tp) = fragments.table_parts {
        out.xml_str(tp)?;
        out.xml_char('\n')?;
    }
    if let Some(ext) = fragments.ext_lst {
        out.xml_str(ext)?;
        out.xml_char('\n')?;
    }

    out.xml_str("</worksheet>\n")?;
    Ok(())
}

// `style_idx` is the cell's original `s="N"` index (Milestone: safe round-trip,
// style-index preservation) -- `Some` when this cell survived from a passthrough
// source (see `Vm::cell_style_indices`), `None` for a cell built purely in-VBA.
// Always safe to re-emit unchanged: no VBA statement in this VM ever mutates a
// cell's style (see `Vm::cell_style_indices`'s own doc comment).
/// Shared-string index of a save: each distinct cell string and its
/// position in `sharedStrings.xml`, in order of first use.
pub(super) type StrIndex<'a> = std::collections::HashMap<&'a str, usize>;

/// `text`'s shared-string index, given the next free one if it is new.
pub(super) fn shared_string_index<'a>(index: &mut StrIndex<'a>, text: &'a str) -> usize {
    let next = index.len();
    *index.entry(text).or_insert(next)
}

/// Worksheets with at least this many cells are compressed on helper
/// threads while the XML is generated.
pub(super) const PIPELINED_SHEET_MIN_CELLS: usize = 10_000;

/// Size of the in-memory batches `write_xlsx_sheet` hands to its sink.
pub(super) const SHEET_XML_BATCH_BYTES: usize = 64 * 1024;

/// Append the decimal form of `n` (same text as `Display`).
pub(super) fn push_u64(out: &mut String, mut n: u64) {
    let mut digits = [0u8; 20];
    let mut start = digits.len();
    loop {
        start -= 1;
        digits[start] = b'0' + (n % 10) as u8;
        n /= 10;
        if n == 0 {
            break;
        }
    }
    out.push_str(std::str::from_utf8(&digits[start..]).expect("decimal digits are ASCII"));
}

/// Append the decimal form of `n` (same text as `Display`).
pub(super) fn push_i64(out: &mut String, n: i64) {
    if n < 0 {
        out.push('-');
    }
    push_u64(out, n.unsigned_abs());
}

/// A worksheet cell as `write_xlsx_sheet` orders it: a plain value copied
/// out of the cell map, any other cell by reference, or a position that only
/// carries row/cell formatting.
#[derive(Clone, Copy)]
pub(super) enum SheetSlot<'a> {
    Plain(PlainValue<'a>),
    Cell(&'a vm::CellContent),
    Empty,
}

/// A cell without a formula holding a number, string or boolean: the values
/// [`push_plain_cell_xml`] writes without the formatting machinery.
#[derive(Clone, Copy)]
pub(super) enum PlainValue<'a> {
    Integer(i64),
    Float(f64),
    /// `&Text`, not `&str`: a thin pointer keeps the slot at 16 bytes.
    Str(&'a elixcee_types::Text),
    Boolean(bool),
}

impl<'a> PlainValue<'a> {
    pub(super) fn of(cell: &'a vm::CellContent) -> Option<Self> {
        if cell.formula.is_some() {
            return None;
        }
        Some(match &cell.value {
            Variant::Integer(n) => Self::Integer(*n),
            // NaN/infinity take the slow path, which writes an error cell.
            Variant::Float(f) if f.is_finite() => Self::Float(*f),
            Variant::Str(text) => Self::Str(text),
            Variant::Boolean(b) => Self::Boolean(*b),
            _ => return None,
        })
    }
}

/// Fast path of [`xlsx_cell_xml`] for a [`PlainValue`]: the same XML,
/// appended without the formatting machinery.
pub(super) fn push_plain_cell_xml<'a>(
    out: &mut String,
    cell_ref: &str,
    v: PlainValue<'a>,
    str_index: &mut StrIndex<'a>,
    style_idx: Option<u32>,
) {
    let (type_attr, write_value): (&str, &dyn Fn(&mut String)) = match v {
        PlainValue::Integer(n) => ("", &move |out: &mut String| push_i64(out, n)),
        PlainValue::Float(f) => (
            "",
            &move |out: &mut String| match float_text::FloatText::default().display(f) {
                Some(text) => out.push_str(text),
                None => {
                    use std::fmt::Write as _;
                    let _ = write!(out, "{f}");
                }
            },
        ),
        PlainValue::Str(text) => {
            let idx = shared_string_index(str_index, text);
            (" t=\"s\"", &move |out: &mut String| {
                push_u64(out, idx as u64)
            })
        }
        PlainValue::Boolean(b) => (" t=\"b\"", &move |out: &mut String| {
            out.push(if b { '1' } else { '0' })
        }),
    };
    out.push_str("<c r=\"");
    out.push_str(cell_ref);
    out.push('"');
    if let Some(idx) = style_idx {
        out.push_str(" s=\"");
        push_u64(out, u64::from(idx));
        out.push('"');
    }
    out.push_str(type_attr);
    out.push_str("><v>");
    write_value(out);
    out.push_str("</v></c>");
}

/// Whether a cell slot holds exactly the plain string `text` (no formula),
/// so rich-text runs made for that text still belong to it.
pub(super) fn slot_holds_plain_text(slot: &SheetSlot<'_>, text: &str) -> bool {
    match slot {
        SheetSlot::Plain(PlainValue::Str(s)) => &***s == text,
        SheetSlot::Cell(content) => {
            content.formula.is_none() && matches!(&content.value, Variant::Str(s) if &**s == text)
        }
        _ => false,
    }
}

/// Sort `(row << 32 | col, _)` keys ascending. Large sheets are bucketed by
/// row first (a counting sort, linear and cache friendly), then each row's
/// handful of cells is sorted by column; small inputs use a plain sort.
/// Large inputs are bucketed on several threads: the scatter is bound by
/// cache misses, which threads overlap.
pub(super) fn sort_packed_cells<T: Copy + Send + Sync>(cells: &mut Vec<(u64, T)>) {
    let len = cells.len();
    let max_row = cells.iter().map(|&(key, _)| key >> 32).max().unwrap_or(0) as usize;
    // The bucket table must stay small next to the cells themselves.
    if len < 4096 || max_row > len.saturating_mul(4) {
        cells.sort_unstable_by_key(|&(key, _)| key);
        return;
    }
    let threads = par::threads(len);
    let chunk_len = len.div_ceil(threads);
    // Per-thread row counts, then per-thread write positions: thread `t`
    // writes its cells of row `r` after those of threads before it.
    let mut counts: Vec<Vec<u32>> = par::run_chunks(cells.chunks(chunk_len), |chunk| {
        let mut count = vec![0u32; max_row + 1];
        for &(key, _) in chunk {
            count[(key >> 32) as usize] += 1;
        }
        count
    });
    let mut bounds = Vec::with_capacity(max_row + 2);
    let mut next = 0u32;
    for row in 0..=max_row {
        bounds.push(next);
        for count in counts.iter_mut() {
            let n = count[row];
            count[row] = next;
            next += n;
        }
    }
    bounds.push(next);
    let mut sorted: Vec<(u64, T)> = Vec::with_capacity(len);
    let target = par::SendPtr(sorted.as_mut_ptr());
    let jobs: Vec<_> = cells.chunks(chunk_len).zip(counts).collect();
    par::run_chunks(jobs.into_iter(), |(chunk, mut starts)| {
        let target = &target;
        for &cell in chunk {
            let slot = &mut starts[(cell.0 >> 32) as usize];
            // SAFETY: the positions handed to the threads are disjoint and
            // together cover `0..len` once, all inside the capacity.
            unsafe { target.0.add(*slot as usize).write(cell) };
            *slot += 1;
        }
    });
    // SAFETY: every slot in `0..len` was written above.
    unsafe { sorted.set_len(len) };
    // Then each row by column, the rows split between the threads.
    let mut rest: &mut [(u64, T)] = &mut sorted;
    let mut row_groups = Vec::with_capacity(threads);
    let mut taken = 0usize;
    let mut row = 0usize;
    for t in 1..=threads {
        let goal = len * t / threads;
        let first_row = row;
        while row <= max_row && (bounds[row + 1] as usize) <= goal {
            row += 1;
        }
        if t == threads {
            row = max_row + 1;
        }
        let end = bounds[row] as usize;
        let (group, tail) = std::mem::take(&mut rest).split_at_mut(end - taken);
        row_groups.push((group, &bounds[first_row..=row], taken));
        rest = tail;
        taken = end;
    }
    par::run_chunks(row_groups.into_iter(), |(group, rows, base)| {
        for window in rows.windows(2) {
            let cells = &mut group[window[0] as usize - base..window[1] as usize - base];
            if cells.len() > 1 {
                cells.sort_unstable_by_key(|&(key, _)| key);
            }
        }
    });
    *cells = sorted;
}

pub(super) fn xlsx_formula_text(formula: &str) -> String {
    xml_escape(&crate::formula::to_file_formula(
        formula.trim().trim_start_matches('='),
    ))
}

pub(super) fn xlsx_error_xml<W: XmlSink>(
    out: &mut W,
    cell_ref: &str,
    style: Option<&str>,
    formula: Option<&str>,
    code: &str,
) -> std::io::Result<()> {
    out.xml_fmt(format_args!(
        "<c r=\"{cell_ref}\"{} t=\"e\">",
        style.unwrap_or_default()
    ))?;
    write_formula_tag(out, formula)?;
    // Error codes use XML text escaping, without OOXML string-value escapes.
    let code = code
        .replace('&', "&amp;")
        .replace('<', "&lt;")
        .replace('>', "&gt;");
    out.xml_fmt(format_args!("<v>{code}</v></c>"))
}

pub(super) fn xlsx_cell_xml<'a, W: XmlSink>(
    out: &mut W,
    cell_ref: &str,
    v: &'a Variant,
    str_index: &mut StrIndex<'a>,
    style_idx: Option<u32>,
    formula: Option<&str>,
) -> std::io::Result<bool> {
    let s_attr = style_idx.map(|idx| format!(" s=\"{}\"", idx));
    // A loaded cell's formula text (no leading `=`, matching how <f> is written in the
    // file -- see WorkbookSheet::formulas' doc comment); a VBA-assigned formula
    // (Vm::set_cell_formula) may still carry one, so it's stripped here too rather than
    // trusting the source. Emitted before <v>, matching real Excel's own element order.
    let f_tag = formula.map(xlsx_formula_text);
    match v {
        Variant::Integer(n) => {
            write_cell_value(out, cell_ref, s_attr.as_deref(), f_tag.as_deref(), n)?;
            Ok(true)
        }
        // `<v>NaN</v>`/`<v>inf</v>` is not a valid number: Excel repairs the
        // file. Write the error a spreadsheet shows instead.
        Variant::Float(f) if !f.is_finite() => {
            let error = Variant::Error(
                float_text::nonfinite_cell_error(*f).expect("a non-finite value maps to an error"),
            );
            xlsx_cell_xml(
                out,
                cell_ref,
                &error,
                &mut StrIndex::default(),
                style_idx,
                formula,
            )
        }
        Variant::Float(f) => {
            write_cell_value(out, cell_ref, s_attr.as_deref(), f_tag.as_deref(), f)?;
            Ok(true)
        }
        Variant::Currency(value) => {
            write_cell_value(
                out,
                cell_ref,
                s_attr.as_deref(),
                f_tag.as_deref(),
                elixcee_types::currency_to_f64(*value),
            )?;
            Ok(true)
        }
        Variant::Date(s) => {
            write_cell_value(out, cell_ref, s_attr.as_deref(), f_tag.as_deref(), s)?;
            Ok(true)
        }
        Variant::Str(s) => {
            let idx = shared_string_index(str_index, s);
            out.xml_fmt(format_args!(
                "<c r=\"{}\"{} t=\"s\">",
                cell_ref,
                s_attr.as_deref().unwrap_or_default()
            ))?;
            write_formula_tag(out, f_tag.as_deref())?;
            out.xml_fmt(format_args!("<v>{idx}</v></c>"))?;
            Ok(true)
        }
        // t="e" with the literal error text in <v>, never shared-string indexed -- matches
        // real Excel's own shape exactly (confirmed against fixture5_chart_image_freeze_
        // print.xlsm's D8, a real #VALUE! cell). Writing this as t="s" (the pre-fix
        // behavior) round-tripped the cell as an ordinary string, not an error.
        Variant::Error(e) => {
            xlsx_error_xml(
                out,
                cell_ref,
                s_attr.as_deref(),
                f_tag.as_deref(),
                e.as_str(),
            )?;
            Ok(true)
        }
        Variant::Boolean(b) => {
            out.xml_fmt(format_args!(
                "<c r=\"{}\"{} t=\"b\">",
                cell_ref,
                s_attr.as_deref().unwrap_or_default()
            ))?;
            write_formula_tag(out, f_tag.as_deref())?;
            out.xml_fmt(format_args!("<v>{}</v></c>", if *b { 1 } else { 0 }))?;
            Ok(true)
        }
        // An empty, styled cell still needs its <c> tag. A formula whose cached
        // value just happens to be Empty (freshly typed and not yet recalculated, or
        // -- 0.14.0-A2 -- a cross-sheet reference this engine doesn't evaluate) is NOT
        // the same as an empty cell and must never be silently dropped: "no cached
        // result" and "no formula" are different things. No <v> element is written at
        // all here, rather than fabricating a placeholder value -- valid per the OOXML
        // schema (<v> is optional) and avoids inventing a number that was never
        // computed. See `Vm::populate_from_sheets`'s matching reader-side fix -- a
        // formula-only cell now round-trips correctly on reload too, not just on save.
        Variant::Empty => {
            let Some(formula) = f_tag.as_deref() else {
                if let Some(style) = s_attr {
                    out.xml_fmt(format_args!("<c r=\"{cell_ref}\"{style}/>"))?;
                    return Ok(true);
                }
                return Ok(false);
            };
            out.xml_fmt(format_args!(
                "<c r=\"{}\"{}>",
                cell_ref,
                s_attr.as_deref().unwrap_or_default(),
            ))?;
            write_formula_tag(out, Some(formula))?;
            out.xml_str("</c>")?;
            Ok(true)
        }
        // A formula whose value is an unspilled array (e.g. `=SEQUENCE(3)` set
        // without `recalculate_all_with_spills`) used to vanish from the file
        // altogether. Keep the formula, caching its top-left value like Excel's
        // anchor cell does (a non-scalar or text top-left is left uncached).
        Variant::Array(items) if formula.is_some() => {
            let first = match items.first() {
                Some(
                    v @ (Variant::Integer(_)
                    | Variant::Float(_)
                    | Variant::Boolean(_)
                    | Variant::Error(_)
                    | Variant::Date(_)),
                ) => v.clone(),
                _ => Variant::Empty,
            };
            // Never a string, so it needs no shared-string index.
            xlsx_cell_xml(
                out,
                cell_ref,
                &first,
                &mut StrIndex::default(),
                style_idx,
                formula,
            )
        }
        Variant::Null | Variant::Array(_) | Variant::VbaArray(_) | Variant::Record(_) => Ok(false),
    }
}

pub(super) fn write_formula_tag<W: XmlSink>(
    out: &mut W,
    escaped_formula: Option<&str>,
) -> std::io::Result<()> {
    if let Some(formula) = escaped_formula {
        out.xml_fmt(format_args!("<f>{formula}</f>"))?;
    }
    Ok(())
}

pub(super) fn write_cell_value<W: XmlSink, T: std::fmt::Display>(
    out: &mut W,
    cell_ref: &str,
    style_attr: Option<&str>,
    formula: Option<&str>,
    value: T,
) -> std::io::Result<()> {
    out.xml_fmt(format_args!(
        "<c r=\"{}\"{}>",
        cell_ref,
        style_attr.unwrap_or_default()
    ))?;
    write_formula_tag(out, formula)?;
    out.xml_fmt(format_args!("<v>{value}</v></c>"))?;
    Ok(())
}

/// Write the shared-string table directly from its owning index.
///
/// `HashMap<String, usize>` is the authoritative store during a save. Sorting a
/// temporary vector of references preserves the insertion-assigned indices
/// without cloning every string into a second long-lived `Vec<String>`.
pub(super) fn write_xlsx_shared_strings_from_index<W: std::io::Write>(
    out: &mut W,
    index: &StrIndex<'_>,
) -> std::io::Result<()> {
    let count = index.len();
    write!(
        out,
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n\
         <sst xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" \
         count=\"{count}\" uniqueCount=\"{count}\">\n"
    )?;

    let mut ordered: Vec<(&str, usize)> = index
        .iter()
        .map(|(value, &position)| (*value, position))
        .collect();
    ordered.sort_unstable_by_key(|(_, position)| *position);
    for (s, _) in ordered {
        if let Some(element) = s.strip_prefix('\0') {
            // Rich text is keyed by its exact `<si>` element.
            writeln!(out, "{element}")?;
        } else if s.trim() != s {
            writeln!(
                out,
                "<si><t xml:space=\"preserve\">{}</t></si>",
                xml_escape(s)
            )?;
        } else {
            writeln!(out, "<si><t>{}</t></si>", xml_escape(s))?;
        }
    }
    out.write_all(b"</sst>\n")
}

/// Check whether the source shared-string table can be copied without creating
/// a second owned table. The index stores the source-compatible output order,
/// so compare by index directly instead of materializing a temporary Vec.
pub(super) fn shared_string_table_matches_index(source: &[String], index: &StrIndex<'_>) -> bool {
    source.len() == index.len()
        && index.iter().all(|(value, position)| {
            source
                .get(*position)
                .is_some_and(|candidate| candidate == value)
        })
}

#[allow(dead_code)]
pub(super) fn build_xlsx_shared_strings(strings: &[String]) -> String {
    let count = strings.len();
    let mut out = format!(
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n\
         <sst xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" \
         count=\"{count}\" uniqueCount=\"{count}\">\n"
    );
    for s in strings {
        // Leading/trailing whitespace is only guaranteed to survive a round trip through a
        // spec-following XML consumer (real Excel included) when marked xml:space="preserve" —
        // the mirror-image, writer-side counterpart of the xml:space="preserve" handling
        // xlsx_sheet_cells already honors on read for `<v>` (see reader.rs).
        if s.trim() != s.as_str() {
            out.push_str(&format!(
                "<si><t xml:space=\"preserve\">{}</t></si>\n",
                xml_escape(s)
            ));
        } else {
            out.push_str(&format!("<si><t>{}</t></si>\n", xml_escape(s)));
        }
    }
    out.push_str("</sst>\n");
    out
}
