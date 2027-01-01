//! Workbook-wide formula evaluation for sheet-qualified references.
//!
//! The hot single-sheet path remains in [`super::eval::evaluate`].  This module
//! is deliberately a separate slow-path: it builds one dependency order only
//! when a workbook contains a qualified reference, then evaluates the existing
//! formula AST against a coordinate-remapped view of all sheets.  The remap
//! lets the mature scalar/range/function evaluator stay unchanged while making
//! the sheet dimension explicit and preventing accidental reads from the host
//! sheet.

use crate::CellMap;
use std::collections::{HashMap, HashSet, VecDeque};

use super::ast::{FormulaExpr, SheetQualifier};
use super::{eval, parse};
use crate::vm::{CellContent, reads_only_its_references};

type Position = (u32, u32);
type SheetCells = CellMap;
type NodeKey = (String, u32, u32);
/// A range `(r1, c1, r2, c2)` and the formula node that reads it.
type RangeReader = (u32, u32, u32, u32, usize);
/// One sheet's formula nodes by column, as `(row, node)` in row order.
type Column = std::collections::BTreeMap<u32, Vec<(u32, usize)>>;

pub(crate) const SHEET_ROW_STRIDE: u32 = 2_000_000;

/// A bounded, syntax-level dependency edge for snapshot/diagnostic consumers.
/// Range edges remain ranges; they are never expanded into one record per cell.
#[cfg(any(feature = "python", test))]
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) struct FormulaDependency {
    pub source_sheet: String,
    pub source_row: u32,
    pub source_col: u32,
    pub target_sheet: String,
    pub target_kind: &'static str,
    pub target_row: u32,
    pub target_col: u32,
    pub target_end_row: u32,
    pub target_end_col: u32,
}

#[cfg(any(feature = "python", test))]
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) struct FormulaDependencyDiagnostic {
    pub source_sheet: String,
    pub source_row: u32,
    pub source_col: u32,
    pub kind: &'static str,
    pub detail: String,
}

#[cfg(any(feature = "python", test))]
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) struct FormulaIoCandidate {
    pub sheet: String,
    pub row: u32,
    pub col: u32,
    pub kind: &'static str,
}

/// Return bounded input/output candidates for agent-facing snapshots.
/// Inputs retain range shape; they are not expanded to individual cells.
#[cfg(any(feature = "python", test))]
pub(crate) fn formula_io_candidates(
    sheets: &HashMap<String, SheetCells>,
    sheet_order: Option<&[String]>,
) -> (Vec<FormulaIoCandidate>, Vec<FormulaIoCandidate>) {
    let edges = formula_dependencies(sheets, sheet_order);
    let formula_cells = sheets
        .iter()
        .flat_map(|(sheet, cells)| {
            cells.iter().filter_map(move |(&(row, col), cell)| {
                cell.formula
                    .as_ref()
                    .map(|_| (sheet.to_lowercase(), row, col))
            })
        })
        .collect::<HashSet<_>>();
    let mut inputs = edges
        .iter()
        .filter_map(|edge| {
            let key = (
                edge.target_sheet.to_lowercase(),
                edge.target_row,
                edge.target_col,
            );
            if edge.target_kind == "cell" && formula_cells.contains(&key) {
                return None;
            }
            Some(FormulaIoCandidate {
                sheet: edge.target_sheet.clone(),
                row: edge.target_row,
                col: edge.target_col,
                kind: edge.target_kind,
            })
        })
        .collect::<Vec<_>>();
    inputs.sort_by_cached_key(|c| (c.sheet.to_lowercase(), c.row, c.col, c.kind));
    inputs.dedup_by(|left, right| {
        left.sheet.eq_ignore_ascii_case(&right.sheet)
            && left.row == right.row
            && left.col == right.col
            && left.kind == right.kind
    });

    // A formula nothing refers to is an output. Referenced cells are removed
    // from the set: each range takes its own cells out once, however many
    // formulas read it.
    use std::collections::{BTreeMap, BTreeSet};
    let mut left: HashMap<String, BTreeMap<u32, BTreeSet<u32>>> = HashMap::new();
    for (sheet, row, col) in &formula_cells {
        left.entry(sheet.clone())
            .or_default()
            .entry(*col)
            .or_default()
            .insert(*row);
    }
    let mut seen = HashSet::new();
    for edge in &edges {
        let sheet = edge.target_sheet.to_lowercase();
        let (r1, c1) = (edge.target_row, edge.target_col);
        let (r2, c2) = if edge.target_kind == "cell" {
            (r1, c1)
        } else {
            (edge.target_end_row, edge.target_end_col)
        };
        if r2 < r1 || c2 < c1 || !seen.insert((sheet.clone(), r1, c1, r2, c2)) {
            continue;
        }
        let Some(columns) = left.get_mut(&sheet) else {
            continue;
        };
        for (_, rows) in columns.range_mut(c1..=c2) {
            if rows.range(r1..=r2).next().is_some() {
                let inside: Vec<u32> = rows.range(r1..=r2).copied().collect();
                for row in inside {
                    rows.remove(&row);
                }
            }
        }
    }
    let mut outputs = left
        .into_iter()
        .flat_map(|(sheet, columns)| {
            columns.into_iter().flat_map(move |(col, rows)| {
                let sheet = sheet.clone();
                rows.into_iter().map(move |row| FormulaIoCandidate {
                    sheet: sheet.clone(),
                    row,
                    col,
                    kind: "formula",
                })
            })
        })
        .collect::<Vec<_>>();
    outputs.sort_by(|left, right| {
        (left.sheet.to_lowercase(), left.row, left.col).cmp(&(
            right.sheet.to_lowercase(),
            right.row,
            right.col,
        ))
    });
    (inputs, outputs)
}

/// Extract deterministic, bounded dependency edges without evaluating formulas.
/// Parse failures are intentionally omitted; callers can inspect the formula
/// text and parser diagnostics separately rather than treating an incomplete
/// graph as authoritative.
#[cfg(any(feature = "python", test))]
pub(crate) fn formula_dependencies(
    sheets: &HashMap<String, SheetCells>,
    sheet_order: Option<&[String]>,
) -> Vec<FormulaDependency> {
    let order = tab_order(sheets, sheet_order);
    let mut edges = Vec::new();
    for (sheet, cells) in sheets {
        for (&(row, col), cell) in cells {
            let Some(source) = cell.formula.as_deref() else {
                continue;
            };
            let Ok(expr) = parse_in_workbook(source, &order) else {
                continue;
            };
            let mut refs = Vec::new();
            let mut ranges = Vec::new();
            collect_dependencies(&expr, sheet, &mut refs, &mut ranges);
            for (target_sheet, target_row, target_col) in refs {
                edges.push(FormulaDependency {
                    source_sheet: sheet.clone(),
                    source_row: row,
                    source_col: col,
                    target_sheet,
                    target_kind: "cell",
                    target_row,
                    target_col,
                    target_end_row: target_row,
                    target_end_col: target_col,
                });
            }
            for (target_sheet, r1, c1, r2, c2) in ranges {
                edges.push(FormulaDependency {
                    source_sheet: sheet.clone(),
                    source_row: row,
                    source_col: col,
                    target_sheet,
                    target_kind: "range",
                    target_row: r1,
                    target_col: c1,
                    target_end_row: r2,
                    target_end_col: c2,
                });
            }
        }
    }
    // One lowercase copy of the names per edge, not one per comparison.
    edges.sort_by_cached_key(|edge| {
        (
            edge.source_sheet.to_lowercase(),
            edge.source_row,
            edge.source_col,
            edge.target_sheet.to_lowercase(),
            edge.target_kind,
            edge.target_row,
            edge.target_col,
            edge.target_end_row,
            edge.target_end_col,
        )
    });
    edges.dedup();
    edges
}

/// Report dependency information that cannot be represented as a complete
/// edge list. This is diagnostic metadata, not an evaluation result.
#[cfg(any(feature = "python", test))]
pub(crate) fn formula_dependency_diagnostics(
    sheets: &HashMap<String, SheetCells>,
    sheet_order: Option<&[String]>,
) -> Vec<FormulaDependencyDiagnostic> {
    let sheet_names = sheets
        .keys()
        .map(|name| name.to_lowercase())
        .collect::<HashSet<_>>();
    let order = tab_order(sheets, sheet_order);
    let mut diagnostics = Vec::new();
    // Kept for the cycle check, so each formula is parsed once.
    let mut parsed = Vec::new();
    for (sheet, cells) in sheets {
        for (&(row, col), cell) in cells {
            let Some(source) = cell.formula.as_deref() else {
                continue;
            };
            let Ok(expr) = parse_in_workbook(source, &order) else {
                diagnostics.push(FormulaDependencyDiagnostic {
                    source_sheet: sheet.clone(),
                    source_row: row,
                    source_col: col,
                    kind: "parse_error",
                    detail: "formula could not be parsed".to_string(),
                });
                continue;
            };
            let mut refs = Vec::new();
            let mut ranges = Vec::new();
            collect_dependencies(&expr, sheet, &mut refs, &mut ranges);
            let mut missing = HashSet::new();
            for (target_sheet, _, _) in refs {
                if !sheet_names.contains(&target_sheet) {
                    missing.insert(target_sheet);
                }
            }
            for (target_sheet, _, _, _, _) in ranges {
                if !sheet_names.contains(&target_sheet) {
                    missing.insert(target_sheet);
                }
            }
            for target_sheet in missing {
                diagnostics.push(FormulaDependencyDiagnostic {
                    source_sheet: sheet.clone(),
                    source_row: row,
                    source_col: col,
                    kind: "unresolved_sheet",
                    detail: target_sheet,
                });
            }
            parsed.push(((sheet.to_lowercase(), row, col), expr));
        }
    }
    if parsed_formulas_have_cycle(parsed) {
        diagnostics.push(FormulaDependencyDiagnostic {
            source_sheet: String::new(),
            source_row: 0,
            source_col: 0,
            kind: "cycle",
            detail: "formula dependency graph contains a cycle".to_string(),
        });
    }
    diagnostics.sort_by(|left, right| {
        (
            left.source_sheet.to_lowercase(),
            left.source_row,
            left.source_col,
            left.kind,
            &left.detail,
        )
            .cmp(&(
                right.source_sheet.to_lowercase(),
                right.source_row,
                right.source_col,
                right.kind,
                &right.detail,
            ))
    });
    diagnostics
}

/// Recalculate every formula in a workbook containing at least one qualified
/// reference. Returns `Ok(true)` when this slow path handled the workbook and
/// `Ok(false)` when the caller should use its existing active-sheet plan.
#[allow(clippy::too_many_arguments)]
pub(crate) fn recalculate(
    sheets: &mut HashMap<String, SheetCells>,
    named_ranges: &HashMap<String, String>,
    scoped_named_ranges: &HashMap<String, HashMap<String, String>>,
    structured_ranges: &HashMap<String, String>,
    dirty_cells: Option<&HashMap<String, HashSet<Position>>>,
    force_full: bool,
    sheet_order: Option<&[String]>,
    mut cache: Option<&mut PlanCache>,
) -> Result<bool, String> {
    // A plan kept from the last pass serves again while no formula, name or
    // sheet has changed: only the changed values need copying into it.
    if let Some(cache) = cache.as_deref_mut()
        && let Some(mut plan) = cache.plan.take()
        && let Some(changed) = plan.follow(
            sheets,
            named_ranges,
            scoped_named_ranges,
            structured_ranges,
            sheet_order,
        )
    {
        if force_full || dirty_cells.is_none_or(|dirty| !dirty.is_empty()) {
            // Once every formula has been evaluated, a full recalculation
            // only has to redo those that a change can reach, and those
            // whose result does not follow from their references alone.
            let pass = match (force_full, plan.complete) {
                (true, false) => Pass::Every,
                (true, true) => Pass::Reached(&changed, true),
                (false, _) => Pass::Reached(&changed, false),
            };
            plan.evaluate(sheets, dirty_cells, pass, Default::default())?;
        }
        plan.watch(sheets);
        cache.plan = Some(plan);
        return Ok(true);
    }
    // Parsing every formula only to learn that the active-sheet plan applies
    // is most of the cost of such a recalculation, so rule it out from the
    // source text first: a sheet-qualified or 3D reference needs a `!`.
    if named_ranges.is_empty()
        && structured_ranges.is_empty()
        && scoped_named_ranges.values().all(HashMap::is_empty)
    {
        // The verdict is kept, so a macro that writes and reads in a loop
        // does not look through every cell on each pass.
        let crosses = match cache.as_deref_mut() {
            Some(cache) => cache.local.crosses_sheets(sheets),
            None => may_cross_sheets(sheets),
        };
        if !crosses {
            return Ok(false);
        }
    }
    let order = tab_order(sheets, sheet_order);
    // Sheets are numbered in lower-case name order, so node keys sort as the
    // names would without carrying or comparing any strings.
    let mut sorted_sheets: Vec<(String, String)> = sheets
        .keys()
        .map(|name| (name.to_lowercase(), name.clone()))
        .collect();
    sorted_sheets.sort();
    let sheet_ids: HashMap<&str, u32> = sorted_sheets
        .iter()
        .enumerate()
        .map(|(id, (lower, _))| (lower.as_str(), id as u32))
        .collect();

    // Formula nodes in (sheet, row, column) order: cells iterate row-major.
    let mut keys: Vec<(u32, u32, u32)> = Vec::new();
    let mut exprs: Vec<FormulaExpr> = Vec::new();
    let mut needs_workbook_path = false;
    for (id, (lower, sheet)) in sorted_sheets.iter().enumerate() {
        let cells = &sheets[sheet];
        let local_names = scoped_named_ranges.get(lower);
        for (&(row, col), cell) in cells {
            let Some(source) = cell.formula.as_deref() else {
                continue;
            };
            let normalized;
            let source = if structured_ranges.is_empty() {
                source
            } else {
                normalized = normalize_structured_refs(source, structured_ranges, sheet, row);
                &normalized
            };
            let Ok(raw_expr) = parse(source) else {
                continue;
            };
            let has_3d = contains_3d(&raw_expr);
            let raw_expr = if has_3d {
                expand_3d(raw_expr, &order)
            } else {
                raw_expr
            };
            needs_workbook_path |= has_3d
                || contains_qualified_ref(&raw_expr)
                || contains_named_range(&raw_expr, named_ranges, local_names)
                || (sheets.len() > 1 && contains_indirect(&raw_expr));
            let Ok(expr) = expand_named_ranges(raw_expr, named_ranges, local_names) else {
                continue;
            };
            keys.push((id as u32, row, col));
            exprs.push(expr);
        }
    }
    if !needs_workbook_path {
        return Ok(false);
    }
    if !force_full && dirty_cells.is_some_and(HashMap::is_empty) {
        return Ok(true);
    }

    // Tab order, so SHEET() and 3D spans agree with the workbook.
    let names = order.names;
    let mut offsets = HashMap::new();
    for (index, name) in names.iter().enumerate() {
        let offset = (index as u32)
            .checked_mul(SHEET_ROW_STRIDE)
            .ok_or_else(|| "too many worksheets for formula coordinate remapping".to_string())?;
        offsets.insert(name.to_lowercase(), offset);
    }
    // Per sheet id: the actual name, the row offset and the SHEET() number.
    let layout: Vec<SheetLayout> = sorted_sheets
        .iter()
        .map(|(lower, sheet)| {
            let number = names
                .iter()
                .position(|name| name.eq_ignore_ascii_case(sheet))
                .map_or(1, |index| index + 1);
            SheetLayout {
                name: sheet.clone(),
                offset: offsets[lower],
                number,
                token: 0,
            }
        })
        .collect();
    // The copy of the cells doubles their memory, so a large workbook is
    // laid out afresh each time instead.
    let keep =
        cache.is_some() && sheets.values().map(SheetCells::len).sum::<usize>() <= MAX_PLAN_CELLS;

    let mut merged = CellMap::new();
    for name in &names {
        let Some(cells) = sheets.get(name) else {
            continue;
        };
        let offset = offsets[&name.to_lowercase()];
        for (&(row, col), cell) in cells {
            let mapped_row = row.checked_add(offset).ok_or_else(|| {
                "worksheet row overflows formula coordinate remapping".to_string()
            })?;
            merged.insert((mapped_row, col), cell.clone());
        }
    }

    let count = keys.len();
    let index: HashMap<(u32, u32, u32), usize> =
        keys.iter().enumerate().map(|(i, &key)| (key, i)).collect();
    // Formula nodes by sheet and column, each column ordered by row.
    let mut columns: Vec<Column> = vec![Default::default(); sorted_sheets.len()];
    for (i, &(sheet, row, col)) in keys.iter().enumerate() {
        columns[sheet as usize]
            .entry(col)
            .or_default()
            .push((row, i));
    }

    // What a later write selects, only needed for an incremental pass.
    let mut readers: HashMap<(u32, u32, u32), Vec<usize>> = HashMap::new();
    // Indexed by source sheet: a write only checks ranges on its own sheet.
    let mut range_readers: Vec<Vec<RangeReader>> = vec![Vec::new(); sorted_sheets.len()];
    let mut indegree = vec![0usize; count];
    // (j, i): formula i reads formula j. Built with i ascending.
    let mut edges: Vec<(usize, usize)> = Vec::new();
    let mut refs = Vec::new();
    let mut ranges = Vec::new();
    let mut inputs = Vec::new();
    for (i, expr) in exprs.iter().enumerate() {
        collect_node_inputs(expr, keys[i].0, &sheet_ids, &mut refs, &mut ranges);
        refs.sort_unstable();
        refs.dedup();
        for reference in refs.drain(..) {
            if let Some(&j) = index.get(&reference) {
                inputs.push(j);
            }
            if keep || !force_full {
                readers.entry(reference).or_default().push(i);
            }
        }
        // Ranges stay intervals; only the formula cells inside them matter.
        for (sheet, r1, c1, r2, c2) in ranges.drain(..) {
            if keep || !force_full {
                range_readers[sheet as usize].push((r1, c1, r2, c2, i));
            }
            for (_, rows) in columns[sheet as usize].range(c1..=c2) {
                let start = rows.partition_point(|&(row, _)| row < r1);
                inputs.extend(
                    rows[start..]
                        .iter()
                        .take_while(|&&(row, _)| row <= r2)
                        .map(|&(_, j)| j),
                );
            }
        }
        inputs.sort_unstable();
        inputs.dedup();
        indegree[i] = inputs.len();
        edges.extend(inputs.drain(..).map(|j| (j, i)));
    }
    // The formulas reading j are `children[starts[j]..starts[j + 1]]`, in
    // ascending order.
    let mut starts = vec![0usize; count + 1];
    for &(j, _) in &edges {
        starts[j + 1] += 1;
    }
    for j in 0..count {
        starts[j + 1] += starts[j];
    }
    let mut next = starts.clone();
    let mut children = vec![0usize; edges.len()];
    for (j, i) in edges {
        children[next[j]] = i;
        next[j] += 1;
    }

    let mut queue: VecDeque<usize> = (0..count).filter(|&i| indegree[i] == 0).collect();
    let mut evaluation = Vec::with_capacity(count);
    while let Some(i) = queue.pop_front() {
        evaluation.push(i);
        for &child in &children[starts[i]..starts[i + 1]] {
            indegree[child] -= 1;
            if indegree[child] == 0 {
                queue.push_back(child);
            }
        }
    }
    // Preserve the existing best-effort cycle behavior: cyclic formulas are
    // evaluated after acyclic formulas using their previous cached values.
    let has_cycle = evaluation.len() != count;
    if has_cycle {
        evaluation.extend((0..count).filter(|&i| indegree[i] != 0));
    }
    // Formulas a full recalculation must redo even when nothing they refer
    // to changed: volatile and unlisted functions, whole rows or columns
    // (whose extent can move) and cycles (which iterate).
    let always: Vec<usize> = (0..count)
        .filter(|&i| {
            indegree[i] != 0
                || eval::is_whole_line(&exprs[i])
                || !reads_only_its_references(&exprs[i])
        })
        .collect();
    // INDIRECT targets are unknown to the graph: evaluate those formulas
    // after everything else, like Excel's volatile pass.
    let (indirect, mut evaluation): (Vec<_>, Vec<_>) = evaluation
        .into_iter()
        .partition(|&i| contains_indirect(&exprs[i]));
    let indirect_count = indirect.len();
    evaluation.extend(indirect);

    // `A1#` re-evaluates the anchor's formula, so keep every remapped
    // formula by its stacked position (only when a spill reference exists).
    let anchors = if exprs.iter().any(contains_anchor_array) {
        let mut anchors = HashMap::new();
        for (&(sheet, row, col), expr) in keys.iter().zip(&exprs) {
            let offset = layout[sheet as usize].offset;
            let mut mapped = expr.clone();
            remap_expr(&mut mapped, offset, &offsets)?;
            anchors.insert((row + offset, col), mapped);
        }
        anchors
    } else {
        HashMap::new()
    };
    // Anchors hold formulas of their own, which a kept plan does not follow.
    let keep = keep && anchors.is_empty();
    let mut plan = Box::new(WorkbookPlan {
        named_ranges: HashMap::new(),
        scoped_named_ranges: HashMap::new(),
        structured_ranges: HashMap::new(),
        order: names,
        layout,
        offsets,
        merged,
        keys,
        index,
        columns,
        added_children: HashMap::new(),
        indirect_count,
        has_cycle,
        remapped: vec![false; count],
        exprs,
        readers,
        range_readers,
        starts,
        children,
        evaluation,
        always,
        complete: false,
    });
    let pass = if force_full {
        Pass::Every
    } else {
        Pass::Reached(&[], false)
    };
    plan.evaluate(sheets, dirty_cells, pass, anchors)?;
    if keep && let Some(cache) = cache {
        plan.named_ranges = named_ranges.clone();
        plan.scoped_named_ranges = scoped_named_ranges.clone();
        plan.structured_ranges = structured_ranges.clone();
        plan.watch(sheets);
        cache.plan = Some(plan);
    }
    Ok(true)
}

/// The most cells a workbook may have for its plan to be kept.
const MAX_PLAN_CELLS: usize = 500_000;

/// The plan of the last workbook recalculation, if it can be used again. A
/// cloned interpreter starts without one.
#[derive(Default)]
pub(crate) struct PlanCache {
    plan: Option<Box<WorkbookPlan>>,
    /// Used while the workbook needs no plan.
    local: LocalVerdict,
}

impl PlanCache {
    #[cfg(test)]
    pub(crate) fn is_some(&self) -> bool {
        self.plan.is_some()
    }
}

impl Clone for PlanCache {
    fn clone(&self) -> Self {
        Self::default()
    }
}

struct SheetLayout {
    name: String,
    /// Rows added to this sheet's rows in the merged map.
    offset: u32,
    /// What `SHEET()` returns.
    number: usize,
    /// The sheet's change log ([`SheetCells::start_log`]).
    token: u64,
}

/// Which formulas a pass of a [`WorkbookPlan`] evaluates.
#[derive(Clone, Copy)]
enum Pass<'a> {
    Every,
    /// Those depending on the dirty cells or on these changed ones, by
    /// `(sheet id, row, column)`; with `true`, also those in `always`.
    Reached(&'a [(u32, u32, u32)], bool),
}

/// Everything a workbook recalculation derives from the formulas, names and
/// sheets, plus the merged copy of the cells it evaluates against.
struct WorkbookPlan {
    named_ranges: HashMap<String, String>,
    scoped_named_ranges: HashMap<String, HashMap<String, String>>,
    structured_ranges: HashMap<String, String>,
    /// Sheet names in tab order.
    order: Vec<String>,
    /// By sheet id.
    layout: Vec<SheetLayout>,
    offsets: HashMap<String, u32>,
    merged: SheetCells,
    keys: Vec<(u32, u32, u32)>,
    /// The node of each entry of `keys`.
    index: HashMap<(u32, u32, u32), usize>,
    columns: Vec<Column>,
    /// Dependents of a node that joined after `children` was laid out.
    added_children: HashMap<usize, Vec<usize>>,
    /// How many `INDIRECT` formulas end `evaluation`.
    indirect_count: usize,
    /// Cyclic formulas are evaluated in key order, which an added one
    /// would not take its place in.
    has_cycle: bool,
    exprs: Vec<FormulaExpr>,
    /// Whether `exprs[i]` already points into the merged map.
    remapped: Vec<bool>,
    readers: HashMap<(u32, u32, u32), Vec<usize>>,
    range_readers: Vec<Vec<RangeReader>>,
    starts: Vec<usize>,
    children: Vec<usize>,
    evaluation: Vec<usize>,
    /// See where the plan is built.
    always: Vec<usize>,
    /// Whether every formula has been evaluated since the plan was built.
    complete: bool,
}

impl WorkbookPlan {
    /// Brings the merged map up to date with the sheets and returns the
    /// cells that changed. Returns `None`, leaving the plan unusable, when a formula, name or sheet changed or
    /// the changes are not all known.
    fn follow(
        &mut self,
        sheets: &mut HashMap<String, SheetCells>,
        named_ranges: &HashMap<String, String>,
        scoped_named_ranges: &HashMap<String, HashMap<String, String>>,
        structured_ranges: &HashMap<String, String>,
        sheet_order: Option<&[String]>,
    ) -> Option<Vec<(u32, u32, u32)>> {
        let order = tab_order(sheets, sheet_order);
        if self.named_ranges != *named_ranges
            || self.scoped_named_ranges != *scoped_named_ranges
            || self.structured_ranges != *structured_ranges
            || sheets.len() != self.layout.len()
            || order.names != self.order
        {
            return None;
        }
        let mut all = Vec::new();
        for id in 0..self.layout.len() {
            let sheet = &self.layout[id];
            let offset = sheet.offset;
            let cells = sheets.get_mut(&sheet.name)?;
            let changed = cells.take_log(sheet.token)?;
            for (row, col) in changed {
                let mapped_row = row.checked_add(offset)?;
                all.push((id as u32, row, col));
                let key = (mapped_row, col);
                let cell = cells.get(&(row, col));
                let formula = |cell: Option<&CellContent>| cell.and_then(|c| c.formula.clone());
                let new = formula(cell);
                let old = formula(self.merged.get(&key));
                if old != new {
                    // A formula in a cell that had none can join the plan.
                    let (None, Some(source)) = (old, new) else {
                        return None;
                    };
                    if !self.add_formula(id as u32, row, col, &source, &order) {
                        return None;
                    }
                }
                match cell {
                    Some(cell) => {
                        self.merged.insert(key, cell.clone());
                    }
                    None => {
                        self.merged.remove(&key);
                    }
                }
            }
        }
        Some(all)
    }

    /// Adds the formula `source`, new at `(row, col)` of sheet `id`, as the
    /// last to evaluate. Returns `false`, leaving the plan as it was, when
    /// something already reads that cell, so the order would change.
    fn add_formula(&mut self, id: u32, row: u32, col: u32, source: &str, order: &TabOrder) -> bool {
        let sheet = &self.layout[id as usize].name;
        let covers =
            |&(r1, c1, r2, c2, _): &RangeReader| r1 <= row && row <= r2 && c1 <= col && col <= c2;
        if self.has_cycle
            || self.readers.contains_key(&(id, row, col))
            || self.range_readers[id as usize].iter().any(covers)
        {
            return false;
        }
        let normalized;
        let source = if self.structured_ranges.is_empty() {
            source
        } else {
            normalized = normalize_structured_refs(source, &self.structured_ranges, sheet, row);
            &normalized
        };
        // Text that doesn't parse is kept in the cell and never evaluated.
        let Ok(mut expr) = parse(source) else {
            return true;
        };
        if contains_3d(&expr) {
            expr = expand_3d(expr, order);
        }
        let local_names = self.scoped_named_ranges.get(&sheet.to_lowercase());
        let Ok(expr) = expand_named_ranges(expr, &self.named_ranges, local_names) else {
            return true;
        };
        if contains_anchor_array(&expr) {
            return false;
        }
        let sheet_ids: HashMap<String, u32> = (0u32..)
            .zip(&self.layout)
            .map(|(id, layout)| (layout.name.to_lowercase(), id))
            .collect();
        let sheet_ids: HashMap<&str, u32> = sheet_ids
            .iter()
            .map(|(name, &id)| (name.as_str(), id))
            .collect();
        let (mut refs, mut ranges) = (Vec::new(), Vec::new());
        collect_node_inputs(&expr, id, &sheet_ids, &mut refs, &mut ranges);
        refs.sort_unstable();
        refs.dedup();
        // A formula that reads itself starts a cycle.
        if refs.contains(&(id, row, col))
            || ranges
                .iter()
                .any(|&(sheet, r1, c1, r2, c2)| sheet == id && covers(&(r1, c1, r2, c2, 0)))
        {
            return false;
        }
        let node = self.keys.len();
        let mut inputs = Vec::new();
        for reference in refs {
            if let Some(&j) = self.index.get(&reference) {
                inputs.push(j);
            }
            self.readers.entry(reference).or_default().push(node);
        }
        for (sheet, r1, c1, r2, c2) in ranges {
            self.range_readers[sheet as usize].push((r1, c1, r2, c2, node));
            for (_, rows) in self.columns[sheet as usize].range(c1..=c2) {
                let start = rows.partition_point(|&(row, _)| row < r1);
                inputs.extend(
                    rows[start..]
                        .iter()
                        .take_while(|&&(row, _)| row <= r2)
                        .map(|&(_, j)| j),
                );
            }
        }
        inputs.sort_unstable();
        inputs.dedup();
        for j in inputs {
            self.added_children.entry(j).or_default().push(node);
        }
        let column = self.columns[id as usize].entry(col).or_default();
        column.insert(column.partition_point(|&(r, _)| r < row), (row, node));
        self.index.insert((id, row, col), node);
        self.keys.push((id, row, col));
        self.starts.push(self.children.len());
        if eval::is_whole_line(&expr) || !reads_only_its_references(&expr) {
            self.always.push(node);
        }
        let indirect = contains_indirect(&expr);
        let at = self.evaluation.len() - if indirect { 0 } else { self.indirect_count };
        self.evaluation.insert(at, node);
        self.indirect_count += usize::from(indirect);
        self.remapped.push(false);
        self.exprs.push(expr);
        true
    }

    /// Starts following the sheets' changes from here, leaving out the
    /// results an evaluation has just written.
    fn watch(&mut self, sheets: &mut HashMap<String, SheetCells>) {
        for sheet in &mut self.layout {
            sheet.token = sheets.get_mut(&sheet.name).map_or(0, SheetCells::start_log);
        }
    }

    /// Evaluates every formula, or those depending on `dirty_cells`, and
    /// writes the results to the sheets.
    fn evaluate(
        &mut self,
        sheets: &mut HashMap<String, SheetCells>,
        dirty_cells: Option<&HashMap<String, HashSet<Position>>>,
        pass: Pass,
        anchors: HashMap<Position, FormulaExpr>,
    ) -> Result<(), String> {
        let count = self.keys.len();
        let selected = if let Pass::Reached(changed, redo_always) = pass {
            let mut selected = vec![false; count];
            let mut queue = VecDeque::new();
            let read_by = |sheet: u32, row: u32, col: u32, queue: &mut VecDeque<usize>| {
                if let Some(formulas) = self.readers.get(&(sheet, row, col)) {
                    queue.extend(formulas.iter().copied());
                }
                for &(r1, c1, r2, c2, formula) in &self.range_readers[sheet as usize] {
                    if r1 <= row && row <= r2 && c1 <= col && col <= c2 {
                        queue.push_back(formula);
                    }
                }
            };
            if redo_always {
                queue.extend(self.always.iter().copied());
            }
            for &(sheet, row, col) in changed {
                // A formula cell whose cached value was overwritten.
                if let Some(&i) = self.index.get(&(sheet, row, col)) {
                    queue.push_back(i);
                }
                read_by(sheet, row, col, &mut queue);
            }
            if let Some(dirty_cells) = dirty_cells {
                for (sheet, cells) in dirty_cells {
                    let Some(sheet) = self
                        .layout
                        .iter()
                        .position(|layout| layout.name.to_lowercase() == sheet.to_lowercase())
                    else {
                        continue;
                    };
                    for &(row, col) in cells {
                        read_by(sheet as u32, row, col, &mut queue);
                    }
                }
            }
            while let Some(i) = queue.pop_front() {
                if !std::mem::replace(&mut selected[i], true) {
                    queue.extend(
                        self.children[self.starts[i]..self.starts[i + 1]]
                            .iter()
                            .copied(),
                    );
                    if let Some(added) = self.added_children.get(&i) {
                        queue.extend(added.iter().copied());
                    }
                }
            }
            selected
        } else {
            self.complete = true;
            vec![true; count]
        };
        let offsets = std::rc::Rc::new(self.offsets.clone());
        let anchors = std::rc::Rc::new(anchors);
        let mut extent: Option<eval::UsedExtent> = None;
        // A few formulas use the indexes the merged map keeps between
        // passes; many share fresh ones for this pass.
        let _shared = (selected.iter().filter(|&&s| s).take(33).count() > 32)
            .then(|| eval::range_cache::Scope::new(&self.merged));
        let merged = &mut self.merged;
        for &i in &self.evaluation {
            if !selected[i] {
                continue;
            }
            let (sheet, row, col) = self.keys[i];
            let layout = &self.layout[sheet as usize];
            let offset = layout.offset;
            // Each formula is remapped where it is, once.
            let mapped = &mut self.exprs[i];
            if !std::mem::replace(&mut self.remapped[i], true) {
                remap_expr(mapped, offset, &offsets)?;
            }
            let host_cells = sheets.get_mut(&layout.name);
            let intersects = host_cells
                .as_deref()
                .is_some_and(|cells| cells.intersects_implicitly((row, col)));
            let value = eval::with_sheet_context(layout.number, self.order.len(), || {
                eval::with_sheet_offsets(offset, &offsets, &anchors, || {
                    eval::with_caller_cell(row, col, || {
                        eval::with_implicit_intersection(intersects, || {
                            if eval::is_whole_line(mapped) {
                                // Values change during the loop but cell positions don't,
                                // so the used extent is computed once, on first need.
                                let extent = extent.get_or_insert_with(|| {
                                    eval::UsedExtent::of(merged, SHEET_ROW_STRIDE)
                                });
                                eval::evaluate_cell(
                                    &eval::clamp_whole_lines(mapped, extent),
                                    merged,
                                )
                            } else {
                                eval::evaluate_cell(mapped, merged)
                            }
                        })
                    })
                })
            })?;
            let mapped_row = row.checked_add(offset).ok_or_else(|| {
                "worksheet row overflows formula coordinate remapping".to_string()
            })?;
            // The formula text stays, for FORMULATEXT on this cell.
            if let Some(cell) = merged.get_mut(&(mapped_row, col)) {
                cell.value = value.clone();
            }
            eval::range_cache::note_write(mapped_row, col);
            if let Some(cell) = host_cells.and_then(|cells| cells.get_mut(&(row, col))) {
                cell.value = value;
            }
        }
        Ok(())
    }
}

/// The cells and ranges `expr`, on sheet `host`, reads. References to sheets
/// the workbook does not have are left out.
fn collect_node_inputs(
    expr: &FormulaExpr,
    host: u32,
    sheet_ids: &HashMap<&str, u32>,
    refs: &mut Vec<(u32, u32, u32)>,
    ranges: &mut Vec<(u32, u32, u32, u32, u32)>,
) {
    let target = |sheet: &Option<SheetQualifier>| match sheet {
        Some(sheet) => sheet_ids
            .get(sheet.normalized_name.to_lowercase().as_str())
            .copied(),
        None => Some(host),
    };
    match expr {
        FormulaExpr::CellRef {
            col, row, sheet, ..
        } => {
            if let Some(sheet) = target(sheet) {
                refs.push((sheet, *row, *col));
            }
        }
        FormulaExpr::Range {
            c1,
            r1,
            c2,
            r2,
            sheet,
            ..
        } => {
            if let Some(sheet) = target(sheet) {
                ranges.push((
                    sheet,
                    (*r1).min(*r2),
                    (*c1).min(*c2),
                    (*r1).max(*r2),
                    (*c1).max(*c2),
                ));
            }
        }
        FormulaExpr::BinOp { lhs, rhs, .. } => {
            collect_node_inputs(lhs, host, sheet_ids, refs, ranges);
            collect_node_inputs(rhs, host, sheet_ids, refs, ranges);
        }
        FormulaExpr::UnaryMinus(inner) => collect_node_inputs(inner, host, sheet_ids, refs, ranges),
        FormulaExpr::FuncCall { args, .. } => {
            for arg in args {
                collect_node_inputs(arg, host, sheet_ids, refs, ranges);
            }
        }
        FormulaExpr::Call { callee, args } => {
            collect_node_inputs(callee, host, sheet_ids, refs, ranges);
            for arg in args {
                collect_node_inputs(arg, host, sheet_ids, refs, ranges);
            }
        }
        FormulaExpr::Number(_)
        | FormulaExpr::Str(_)
        | FormulaExpr::Bool(_)
        | FormulaExpr::Omitted => {}
    }
}

/// Detect whether the formula dependency graph contains a cycle.
///
/// This is intentionally diagnostic-only: recalculation keeps its historical
/// best-effort behavior and evaluates cyclic nodes using their cached values.
pub(crate) fn has_formula_cycle(
    sheets: &HashMap<String, SheetCells>,
    sheet_order: Option<&[String]>,
) -> bool {
    let order = tab_order(sheets, sheet_order);
    let order = &order;
    parsed_formulas_have_cycle(sheets.iter().flat_map(|(sheet, cells)| {
        let sheet_key = sheet.to_lowercase();
        cells.iter().filter_map(move |(&(row, col), cell)| {
            let expr = parse_in_workbook(cell.formula.as_deref()?, order).ok()?;
            Some(((sheet_key.clone(), row, col), expr))
        })
    }))
}

/// Whether the formulas, each with its lowercased sheet name and position,
/// depend on one another in a circle.
fn parsed_formulas_have_cycle(parsed: impl IntoIterator<Item = (NodeKey, FormulaExpr)>) -> bool {
    let mut formulas = HashMap::new();
    let mut nodes_by_sheet: HashMap<String, Vec<NodeKey>> = HashMap::new();
    for (key, expr) in parsed {
        nodes_by_sheet
            .entry(key.0.clone())
            .or_default()
            .push(key.clone());
        formulas.insert(key, expr);
    }
    if formulas.is_empty() {
        return false;
    }

    let mut indegree: HashMap<NodeKey, usize> =
        formulas.keys().map(|key| (key.clone(), 0usize)).collect();
    let mut dependents: HashMap<NodeKey, Vec<NodeKey>> = HashMap::new();
    for (key, expr) in &formulas {
        let mut refs = Vec::new();
        let mut ranges = Vec::new();
        collect_dependencies(expr, &key.0, &mut refs, &mut ranges);
        let mut unique = HashSet::new();
        for reference in refs {
            if formulas.contains_key(&reference) && unique.insert(reference.clone()) {
                *indegree.get_mut(key).expect("formula node has indegree") += 1;
                dependents.entry(reference).or_default().push(key.clone());
            }
        }
        for (sheet, r1, c1, r2, c2) in ranges {
            for reference in nodes_by_sheet
                .get(&sheet)
                .into_iter()
                .flatten()
                .filter(|(_, row, col)| r1 <= *row && *row <= r2 && c1 <= *col && *col <= c2)
            {
                if unique.insert(reference.clone()) {
                    *indegree.get_mut(key).expect("formula node has indegree") += 1;
                    dependents
                        .entry(reference.clone())
                        .or_default()
                        .push(key.clone());
                }
            }
        }
    }

    let mut queue = VecDeque::new();
    let mut ready = indegree
        .iter()
        .filter_map(|(key, &degree)| (degree == 0).then_some(key.clone()))
        .collect::<Vec<_>>();
    ready.sort();
    queue.extend(ready);
    let mut visited = 0;
    while let Some(key) = queue.pop_front() {
        visited += 1;
        if let Some(children) = dependents.get(&key) {
            let mut children = children.clone();
            children.sort();
            for child in children {
                let degree = indegree.get_mut(&child).expect("dependent node exists");
                *degree -= 1;
                if *degree == 0 {
                    queue.push_back(child);
                }
            }
        }
    }
    visited != formulas.len()
}

fn contains_anchor_array(expr: &FormulaExpr) -> bool {
    match expr {
        FormulaExpr::FuncCall { name, args } => {
            name.eq_ignore_ascii_case("ANCHORARRAY") || args.iter().any(contains_anchor_array)
        }
        FormulaExpr::BinOp { lhs, rhs, .. } => {
            contains_anchor_array(lhs) || contains_anchor_array(rhs)
        }
        FormulaExpr::UnaryMinus(inner) => contains_anchor_array(inner),
        FormulaExpr::Call { callee, args } => {
            contains_anchor_array(callee) || args.iter().any(contains_anchor_array)
        }
        _ => false,
    }
}

/// INDIRECT builds its reference from text, so its targets are not in the
/// dependency graph and it may name another sheet.
fn contains_indirect(expr: &FormulaExpr) -> bool {
    match expr {
        FormulaExpr::FuncCall { name, args } => {
            name.eq_ignore_ascii_case("INDIRECT") || args.iter().any(contains_indirect)
        }
        FormulaExpr::BinOp { lhs, rhs, .. } => contains_indirect(lhs) || contains_indirect(rhs),
        FormulaExpr::UnaryMinus(inner) => contains_indirect(inner),
        FormulaExpr::Call { callee, args } => {
            contains_indirect(callee) || args.iter().any(contains_indirect)
        }
        _ => false,
    }
}

fn contains_qualified_ref(expr: &FormulaExpr) -> bool {
    match expr {
        FormulaExpr::CellRef { sheet, .. } | FormulaExpr::Range { sheet, .. } => sheet.is_some(),
        FormulaExpr::BinOp { lhs, rhs, .. } => {
            contains_qualified_ref(lhs) || contains_qualified_ref(rhs)
        }
        FormulaExpr::UnaryMinus(inner) => contains_qualified_ref(inner),
        FormulaExpr::FuncCall { args, .. } => args.iter().any(contains_qualified_ref),
        FormulaExpr::Call { callee, args } => {
            contains_qualified_ref(callee) || args.iter().any(contains_qualified_ref)
        }
        FormulaExpr::Number(_)
        | FormulaExpr::Str(_)
        | FormulaExpr::Bool(_)
        | FormulaExpr::Omitted => false,
    }
}

/// Whether any formula's text could reach another worksheet, either through a
/// qualified reference or through `INDIRECT` in a workbook with several.
fn may_cross_sheets(sheets: &HashMap<String, SheetCells>) -> bool {
    let several = sheets.len() > 1;
    sheets.values().any(|cells| {
        cells
            .iter()
            .filter_map(|(_, cell)| cell.formula.as_deref())
            .any(|source| formula_may_cross(source, several))
    })
}

fn formula_may_cross(source: &str, several: bool) -> bool {
    source.contains('!')
        || (several
            && source
                .as_bytes()
                .windows(8)
                .any(|word| word.eq_ignore_ascii_case(b"INDIRECT")))
}

/// The sheets last found to have no formula that [`may_cross_sheets`], each
/// with the change log that says which cells to look at again.
#[derive(Default)]
struct LocalVerdict(Vec<(String, u64)>);

impl LocalVerdict {
    fn crosses_sheets(&mut self, sheets: &mut HashMap<String, SheetCells>) -> bool {
        if self.still_local(sheets) {
            return false;
        }
        self.0.clear();
        if may_cross_sheets(sheets) {
            return true;
        }
        self.0 = sheets
            .iter_mut()
            .map(|(name, cells)| (name.clone(), cells.start_log()))
            .collect();
        false
    }

    fn still_local(&self, sheets: &mut HashMap<String, SheetCells>) -> bool {
        let several = sheets.len() > 1;
        sheets.len() == self.0.len()
            && self.0.iter().all(|(name, token)| {
                let Some(cells) = sheets.get_mut(name) else {
                    return false;
                };
                let Some(changed) = cells.take_log(*token) else {
                    return false;
                };
                changed.iter().all(|key| {
                    cells
                        .get(key)
                        .and_then(|cell| cell.formula.as_deref())
                        .is_none_or(|source| !formula_may_cross(source, several))
                })
            })
    }
}

pub(crate) fn normalize_structured_refs(
    source: &str,
    structured_ranges: &HashMap<String, String>,
    host_sheet: &str,
    host_row: u32,
) -> String {
    let mut normalized = source.to_string();
    let mut patterns = structured_ranges.keys().collect::<Vec<_>>();
    patterns.sort_by_key(|pattern| std::cmp::Reverse(pattern.len()));
    for pattern in patterns {
        let replacement = &structured_ranges[pattern];
        let (scope, replacement) = replacement
            .strip_prefix("@sheet:")
            .and_then(|value| value.split_once('|'))
            .map_or((None, replacement.as_str()), |(scope, value)| {
                (Some(scope), value)
            });
        if let Some(scope) = scope {
            let Some((scope_sheet, row_band)) = scope.split_once(";rows:") else {
                continue;
            };
            let Some((first_row, last_row)) = row_band.split_once('-') else {
                continue;
            };
            let Ok(first_row) = first_row.parse::<u32>() else {
                continue;
            };
            let Ok(last_row) = last_row.parse::<u32>() else {
                continue;
            };
            if !scope_sheet.eq_ignore_ascii_case(host_sheet)
                || host_row < first_row
                || host_row > last_row
            {
                continue;
            }
        }
        let lower = normalized.to_lowercase();
        let pattern_lower = pattern.to_lowercase();
        let mut rebuilt = String::with_capacity(normalized.len());
        let mut cursor = 0;
        while let Some(relative) = lower[cursor..].find(&pattern_lower) {
            let start = cursor + relative;
            let end = start + pattern.len();
            let preceded_by_identifier = normalized[..start]
                .chars()
                .next_back()
                .is_some_and(|ch| ch.is_ascii_alphanumeric() || ch == '_');
            let followed_by_identifier = normalized[end..]
                .chars()
                .next()
                .is_some_and(|ch| ch.is_ascii_alphanumeric() || ch == '_');
            let inside_string = normalized[..start]
                .chars()
                .fold(false, |inside, ch| if ch == '"' { !inside } else { inside });
            rebuilt.push_str(&normalized[cursor..start]);
            if preceded_by_identifier || followed_by_identifier || inside_string {
                rebuilt.push_str(&normalized[start..end]);
            } else {
                rebuilt.push_str(&replacement.replace("{row}", &host_row.to_string()));
            }
            cursor = end;
        }
        if cursor != 0 {
            rebuilt.push_str(&normalized[cursor..]);
            normalized = rebuilt;
        }
    }
    normalized
}

fn contains_named_range(
    expr: &FormulaExpr,
    named_ranges: &HashMap<String, String>,
    scoped_named_ranges: Option<&HashMap<String, String>>,
) -> bool {
    match expr {
        FormulaExpr::FuncCall { name, args } => {
            (args.is_empty()
                && (scoped_named_ranges
                    .is_some_and(|local| local.contains_key(&name.to_lowercase()))
                    || named_ranges.contains_key(&name.to_lowercase())))
                || args
                    .iter()
                    .any(|arg| contains_named_range(arg, named_ranges, scoped_named_ranges))
        }
        FormulaExpr::Call { callee, args } => {
            contains_named_range(callee, named_ranges, scoped_named_ranges)
                || args
                    .iter()
                    .any(|arg| contains_named_range(arg, named_ranges, scoped_named_ranges))
        }
        FormulaExpr::BinOp { lhs, rhs, .. } => {
            contains_named_range(lhs, named_ranges, scoped_named_ranges)
                || contains_named_range(rhs, named_ranges, scoped_named_ranges)
        }
        FormulaExpr::UnaryMinus(inner) => {
            contains_named_range(inner, named_ranges, scoped_named_ranges)
        }
        FormulaExpr::Number(_)
        | FormulaExpr::Str(_)
        | FormulaExpr::Bool(_)
        | FormulaExpr::CellRef { .. }
        | FormulaExpr::Range { .. }
        | FormulaExpr::Omitted => false,
    }
}

fn expand_named_ranges(
    expr: FormulaExpr,
    named_ranges: &HashMap<String, String>,
    scoped_named_ranges: Option<&HashMap<String, String>>,
) -> Result<FormulaExpr, String> {
    Ok(match expr {
        FormulaExpr::FuncCall { name, args } if args.is_empty() => {
            let address = scoped_named_ranges
                .and_then(|local| local.get(&name.to_lowercase()))
                .or_else(|| named_ranges.get(&name.to_lowercase()));
            let Some(address) = address else {
                return Ok(FormulaExpr::FuncCall { name, args });
            };
            if address.contains('!') || crate::vm::parse_range_addr(address).is_none() {
                // A name for several areas is stored without the parentheses
                // a union needs inside a formula.
                parse(address)
                    .or_else(|_| parse(&format!("({address})")))
                    .map_err(|_| format!("named range has an invalid address: {name}"))?
            } else {
                let ((r1, c1), (r2, c2)) = crate::vm::parse_range_addr(address)
                    .ok_or_else(|| format!("named range has an invalid address: {name}"))?;
                FormulaExpr::Range {
                    c1,
                    r1,
                    c2,
                    r2,
                    abs_c1: false,
                    abs_r1: false,
                    abs_c2: false,
                    abs_r2: false,
                    sheet: None,
                }
            }
        }
        FormulaExpr::BinOp { op, lhs, rhs } => FormulaExpr::BinOp {
            op,
            lhs: Box::new(expand_named_ranges(
                *lhs,
                named_ranges,
                scoped_named_ranges,
            )?),
            rhs: Box::new(expand_named_ranges(
                *rhs,
                named_ranges,
                scoped_named_ranges,
            )?),
        },
        FormulaExpr::UnaryMinus(inner) => FormulaExpr::UnaryMinus(Box::new(expand_named_ranges(
            *inner,
            named_ranges,
            scoped_named_ranges,
        )?)),
        FormulaExpr::FuncCall { name, args } => FormulaExpr::FuncCall {
            name,
            args: args
                .into_iter()
                .map(|arg| expand_named_ranges(arg, named_ranges, scoped_named_ranges))
                .collect::<Result<_, _>>()?,
        },
        FormulaExpr::Call { callee, args } => FormulaExpr::Call {
            callee: Box::new(expand_named_ranges(
                *callee,
                named_ranges,
                scoped_named_ranges,
            )?),
            args: args
                .into_iter()
                .map(|arg| expand_named_ranges(arg, named_ranges, scoped_named_ranges))
                .collect::<Result<_, _>>()?,
        },
        other => other,
    })
}

/// Sheet names in tab order, as far as the caller knows it.
///
/// `names` lists every sheet: first those of `order` (the host's tab order, as
/// the VM or a reader knows it), then any remaining sheets alphabetically, so
/// `SHEET()` offsets stay deterministic. Only the first `known` names have a
/// real tab position; a 3D span reaching past them can't be resolved (a plain
/// `HashMap` workbook has no tab order), and becomes `#REF!` rather than a
/// silently wrong sum over alphabetically ordered sheets.
struct TabOrder {
    names: Vec<String>,
    known: usize,
}

fn tab_order(sheets: &HashMap<String, SheetCells>, order: Option<&[String]>) -> TabOrder {
    let mut names: Vec<String> = Vec::new();
    for name in order.unwrap_or_default() {
        if sheets.keys().any(|k| k.eq_ignore_ascii_case(name))
            && !names.iter().any(|n| n.eq_ignore_ascii_case(name))
        {
            names.push(name.clone());
        }
    }
    let known = names.len();
    let mut rest: Vec<String> = sheets
        .keys()
        .filter(|k| !names.iter().any(|n| n.eq_ignore_ascii_case(k)))
        .cloned()
        .collect();
    rest.sort_by_key(|name| name.to_lowercase());
    names.extend(rest);
    TabOrder { names, known }
}

fn is_3d(qualifier: Option<&SheetQualifier>) -> bool {
    qualifier.is_some_and(|q| q.normalized_name.contains(':'))
}

/// The sheets a 3D span `First:Last` covers, in tab order; `None` when an
/// end isn't a sheet of this workbook, or when the span crosses sheets whose
/// tab position the caller didn't supply (see `TabOrder`).
fn sheets_in_span(span: &str, order: &TabOrder) -> Option<Vec<String>> {
    let (first, last) = span.split_once(':')?;
    let names = &order.names;
    let a = names.iter().position(|n| n.eq_ignore_ascii_case(first))?;
    let b = names.iter().position(|n| n.eq_ignore_ascii_case(last))?;
    if a != b && (a >= order.known || b >= order.known) {
        return None;
    }
    Some(names[a.min(b)..=a.max(b)].to_vec())
}

/// Rewrites 3D references (`SUM(Sheet1:Sheet3!A1)`) as one reference per
/// sheet in the span, passed as separate arguments: Excel only accepts 3D
/// references as arguments of aggregate functions, where that is exactly
/// their meaning. A 3D reference anywhere else, or naming a missing sheet,
/// becomes `#REF!`.
fn expand_3d(expr: FormulaExpr, order: &TabOrder) -> FormulaExpr {
    let ref_error = || FormulaExpr::FuncCall {
        name: "#REF!".into(),
        args: vec![],
    };
    let per_sheet = |expr: &FormulaExpr| -> Option<Vec<FormulaExpr>> {
        let qualifier = match expr {
            FormulaExpr::CellRef { sheet, .. } | FormulaExpr::Range { sheet, .. } => sheet.as_ref(),
            _ => return None,
        }?;
        let names = sheets_in_span(&qualifier.normalized_name, order)?;
        Some(
            names
                .into_iter()
                .map(|name| {
                    let single = SheetQualifier {
                        raw_span: qualifier.raw_span,
                        raw_text: name.clone(),
                        normalized_name: name,
                    };
                    let mut copy = expr.clone();
                    match &mut copy {
                        FormulaExpr::CellRef { sheet, .. } | FormulaExpr::Range { sheet, .. } => {
                            *sheet = Some(single)
                        }
                        _ => {}
                    }
                    copy
                })
                .collect(),
        )
    };
    match expr {
        FormulaExpr::CellRef { ref sheet, .. } | FormulaExpr::Range { ref sheet, .. }
            if is_3d(sheet.as_ref()) =>
        {
            ref_error()
        }
        FormulaExpr::FuncCall { name, args } => {
            let mut out = Vec::with_capacity(args.len());
            for arg in args {
                let three_d = matches!(
                    &arg,
                    FormulaExpr::CellRef { sheet, .. } | FormulaExpr::Range { sheet, .. }
                        if is_3d(sheet.as_ref())
                );
                if three_d {
                    match per_sheet(&arg) {
                        Some(refs) => out.extend(refs),
                        None => out.push(ref_error()),
                    }
                } else {
                    out.push(expand_3d(arg, order));
                }
            }
            FormulaExpr::FuncCall { name, args: out }
        }
        FormulaExpr::BinOp { op, lhs, rhs } => FormulaExpr::BinOp {
            op,
            lhs: Box::new(expand_3d(*lhs, order)),
            rhs: Box::new(expand_3d(*rhs, order)),
        },
        FormulaExpr::UnaryMinus(inner) => {
            FormulaExpr::UnaryMinus(Box::new(expand_3d(*inner, order)))
        }
        FormulaExpr::Call { callee, args } => FormulaExpr::Call {
            callee: Box::new(expand_3d(*callee, order)),
            args: args.into_iter().map(|a| expand_3d(a, order)).collect(),
        },
        other => other,
    }
}

fn contains_3d(expr: &FormulaExpr) -> bool {
    match expr {
        FormulaExpr::CellRef { sheet, .. } | FormulaExpr::Range { sheet, .. } => {
            is_3d(sheet.as_ref())
        }
        FormulaExpr::FuncCall { args, .. } => args.iter().any(contains_3d),
        FormulaExpr::BinOp { lhs, rhs, .. } => contains_3d(lhs) || contains_3d(rhs),
        FormulaExpr::UnaryMinus(inner) => contains_3d(inner),
        FormulaExpr::Call { callee, args } => contains_3d(callee) || args.iter().any(contains_3d),
        _ => false,
    }
}

/// Parses a cell formula with its 3D references expanded (see `expand_3d`).
fn parse_in_workbook(source: &str, order: &TabOrder) -> Result<FormulaExpr, String> {
    let expr = parse(source)?;
    Ok(if contains_3d(&expr) {
        expand_3d(expr, order)
    } else {
        expr
    })
}

fn target_sheet(host: &str, qualifier: Option<&SheetQualifier>) -> String {
    qualifier
        .map(|sheet| sheet.normalized_name.to_lowercase())
        .unwrap_or_else(|| host.to_lowercase())
}

fn collect_dependencies(
    expr: &FormulaExpr,
    host: &str,
    refs: &mut Vec<NodeKey>,
    ranges: &mut Vec<(String, u32, u32, u32, u32)>,
) {
    match expr {
        FormulaExpr::CellRef {
            col, row, sheet, ..
        } => {
            refs.push((target_sheet(host, sheet.as_ref()), *row, *col));
        }
        FormulaExpr::Range {
            c1,
            r1,
            c2,
            r2,
            sheet,
            ..
        } => {
            ranges.push((
                target_sheet(host, sheet.as_ref()),
                (*r1).min(*r2),
                (*c1).min(*c2),
                (*r1).max(*r2),
                (*c1).max(*c2),
            ));
        }
        FormulaExpr::BinOp { lhs, rhs, .. } => {
            collect_dependencies(lhs, host, refs, ranges);
            collect_dependencies(rhs, host, refs, ranges);
        }
        FormulaExpr::UnaryMinus(inner) => collect_dependencies(inner, host, refs, ranges),
        FormulaExpr::FuncCall { name, args } => {
            if let Some(range) = crate::formula::parser::index_range_envelope(name, args) {
                collect_dependencies(&range, host, refs, ranges);
            }
            for arg in args {
                collect_dependencies(arg, host, refs, ranges);
            }
        }
        FormulaExpr::Call { callee, args } => {
            collect_dependencies(callee, host, refs, ranges);
            for arg in args {
                collect_dependencies(arg, host, refs, ranges);
            }
        }
        FormulaExpr::Number(_)
        | FormulaExpr::Str(_)
        | FormulaExpr::Bool(_)
        | FormulaExpr::Omitted => {}
    }
}

/// Moves every reference in `expr`, on the sheet starting at row
/// `host_offset`, into the stacked coordinates of the merged cell map.
fn remap_expr(
    expr: &mut FormulaExpr,
    host_offset: u32,
    offsets: &HashMap<String, u32>,
) -> Result<(), String> {
    let offset_of = |sheet: &Option<SheetQualifier>| match sheet {
        Some(sheet) => {
            let name = sheet.normalized_name.to_lowercase();
            offsets
                .get(&name)
                .copied()
                .ok_or_else(|| format!("unknown worksheet in formula reference: {name}"))
        }
        None => Ok(host_offset),
    };
    let map = |row: &mut u32, offset: u32| {
        *row = row
            .checked_add(offset)
            .ok_or_else(|| "worksheet row overflows formula coordinate remapping".to_string())?;
        Ok::<_, String>(())
    };
    match expr {
        FormulaExpr::CellRef { row, sheet, .. } => {
            map(row, offset_of(sheet)?)?;
            *sheet = None;
        }
        FormulaExpr::Range { r1, r2, sheet, .. } => {
            let offset = offset_of(sheet)?;
            map(r1, offset)?;
            map(r2, offset)?;
            *sheet = None;
        }
        FormulaExpr::BinOp { lhs, rhs, .. } => {
            remap_expr(lhs, host_offset, offsets)?;
            remap_expr(rhs, host_offset, offsets)?;
        }
        FormulaExpr::UnaryMinus(inner) => remap_expr(inner, host_offset, offsets)?,
        FormulaExpr::FuncCall { args, .. } => {
            for arg in args {
                remap_expr(arg, host_offset, offsets)?;
            }
        }
        FormulaExpr::Call { callee, args } => {
            remap_expr(callee, host_offset, offsets)?;
            for arg in args {
                remap_expr(arg, host_offset, offsets)?;
            }
        }
        FormulaExpr::Number(_)
        | FormulaExpr::Str(_)
        | FormulaExpr::Bool(_)
        | FormulaExpr::Omitted => {}
    }
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::vm::Variant;

    fn cell(value: Variant, formula: Option<&str>) -> CellContent {
        CellContent {
            formula: formula.map(str::to_string),
            value,
        }
    }

    #[test]
    fn recalculates_qualified_cells_and_cross_sheet_formula_chains() {
        let mut sheets = HashMap::new();
        sheets.insert(
            "Sheet1".to_string(),
            CellMap::from([
                ((1, 1), cell(Variant::Integer(3), None)),
                ((1, 2), cell(Variant::Empty, Some("=Sheet2!A1+1"))),
            ]),
        );
        sheets.insert(
            "Sheet2".to_string(),
            CellMap::from([((1, 1), cell(Variant::Empty, Some("=Sheet1!A1*2")))]),
        );
        assert!(
            recalculate(
                &mut sheets,
                &HashMap::new(),
                &HashMap::new(),
                &HashMap::new(),
                None,
                true,
                None,
                None
            )
            .unwrap()
        );
        assert_eq!(sheets["Sheet2"][&(1, 1)].value, Variant::Integer(6));
        assert_eq!(sheets["Sheet1"][&(1, 2)].value, Variant::Integer(7));
    }

    #[test]
    fn supplies_sheet_context_to_unqualified_sheet_functions() {
        let mut sheets = HashMap::new();
        sheets.insert(
            "Sheet1".to_string(),
            CellMap::from([
                ((1, 1), cell(Variant::Empty, Some("=SHEET()"))),
                ((1, 2), cell(Variant::Empty, Some("=Sheet2!A1"))),
            ]),
        );
        sheets.insert(
            "Sheet2".to_string(),
            CellMap::from([
                ((1, 1), cell(Variant::Empty, Some("=SHEET()"))),
                ((1, 2), cell(Variant::Empty, Some("=Sheet1!A1"))),
            ]),
        );
        assert!(
            recalculate(
                &mut sheets,
                &HashMap::new(),
                &HashMap::new(),
                &HashMap::new(),
                None,
                true,
                None,
                None
            )
            .unwrap()
        );
        assert_eq!(sheets["Sheet1"][&(1, 1)].value, Variant::Integer(1));
        assert_eq!(sheets["Sheet2"][&(1, 1)].value, Variant::Integer(2));
    }

    #[test]
    fn unqualified_formulas_stay_on_their_host_sheet() {
        let mut sheets = HashMap::from([
            (
                "A".to_string(),
                CellMap::from([((1, 1), cell(Variant::Integer(2), None))]),
            ),
            (
                "B".to_string(),
                CellMap::from([((1, 1), cell(Variant::Integer(9), None))]),
            ),
        ]);
        assert!(
            !recalculate(
                &mut sheets,
                &HashMap::new(),
                &HashMap::new(),
                &HashMap::new(),
                None,
                true,
                None,
                None
            )
            .unwrap()
        );
    }

    #[test]
    fn expands_a_named_range_inside_a_cross_sheet_formula_workbook() {
        let mut sheets = HashMap::from([
            (
                "Sheet1".to_string(),
                CellMap::from([((1, 1), cell(Variant::Integer(2), None))]),
            ),
            (
                "Sheet2".to_string(),
                CellMap::from([
                    ((1, 1), cell(Variant::Integer(2), None)),
                    (
                        (2, 1),
                        cell(Variant::Empty, Some("=SUM(MyRange)+Sheet1!A1")),
                    ),
                ]),
            ),
        ]);
        let names = HashMap::from([(String::from("myrange"), String::from("A1:A1"))]);
        assert!(
            recalculate(
                &mut sheets,
                &names,
                &HashMap::new(),
                &HashMap::new(),
                None,
                true,
                None,
                None
            )
            .unwrap()
        );
        assert_eq!(sheets["Sheet2"][&(2, 1)].value, Variant::Integer(4));
    }

    #[test]
    fn sheet_local_named_range_shadows_global_name_on_its_host_sheet() {
        let mut sheets = HashMap::from([
            (
                "Sheet1".to_string(),
                CellMap::from([
                    ((1, 1), cell(Variant::Integer(2), None)),
                    ((2, 1), cell(Variant::Integer(9), None)),
                ]),
            ),
            (
                "Sheet2".to_string(),
                CellMap::from([
                    ((1, 1), cell(Variant::Empty, Some("=SUM(MyRange)"))),
                    ((2, 1), cell(Variant::Integer(9), None)),
                ]),
            ),
        ]);
        let global = HashMap::from([(String::from("myrange"), String::from("A1:A1"))]);
        let local = HashMap::from([(
            String::from("sheet2"),
            HashMap::from([(String::from("myrange"), String::from("A2:A2"))]),
        )]);
        assert!(
            recalculate(
                &mut sheets,
                &global,
                &local,
                &HashMap::new(),
                None,
                true,
                None,
                None
            )
            .unwrap()
        );
        assert_eq!(sheets["Sheet2"][&(1, 1)].value, Variant::Integer(9));
    }

    #[test]
    fn expands_a_qualified_named_range_without_rebinding_to_the_host_sheet() {
        let mut sheets = HashMap::from([
            (
                "Sheet1".to_string(),
                CellMap::from([((1, 1), cell(Variant::Integer(8), None))]),
            ),
            (
                "Sheet2".to_string(),
                CellMap::from([((1, 1), cell(Variant::Integer(3), None))]),
            ),
        ]);
        let names = HashMap::from([(String::from("source"), String::from("Sheet1!$A$1"))]);
        sheets
            .get_mut("Sheet2")
            .unwrap()
            .insert((2, 1), cell(Variant::Empty, Some("=Source+1")));
        assert!(
            recalculate(
                &mut sheets,
                &names,
                &HashMap::new(),
                &HashMap::new(),
                None,
                true,
                None,
                None
            )
            .unwrap()
        );
        assert_eq!(sheets["Sheet2"][&(2, 1)].value, Variant::Integer(9));
    }

    #[test]
    fn expands_a_dynamic_offset_named_range_for_aggregates() {
        let mut sheets = HashMap::from([
            (
                "Sheet1".to_string(),
                CellMap::from([
                    ((1, 1), cell(Variant::Integer(2), None)),
                    ((2, 1), cell(Variant::Integer(3), None)),
                    ((3, 1), cell(Variant::Integer(5), None)),
                ]),
            ),
            (
                "Sheet2".to_string(),
                CellMap::from([((1, 1), cell(Variant::Empty, Some("=SUM(DynamicRange)")))]),
            ),
        ]);
        let names = HashMap::from([(
            String::from("dynamicrange"),
            String::from("OFFSET(Sheet1!$A$1,0,0,3,1)"),
        )]);
        assert!(
            recalculate(
                &mut sheets,
                &names,
                &HashMap::new(),
                &HashMap::new(),
                None,
                true,
                None,
                None
            )
            .unwrap()
        );
        assert_eq!(sheets["Sheet2"][&(1, 1)].value, Variant::Integer(10));
    }

    #[test]
    fn formula_cycle_diagnostic_distinguishes_cyclic_and_acyclic_workbooks() {
        let mut cyclic = HashMap::from([("Sheet1".to_string(), CellMap::new())]);
        cyclic
            .get_mut("Sheet1")
            .unwrap()
            .insert((1, 1), cell(Variant::Empty, Some("=B1+1")));
        cyclic
            .get_mut("Sheet1")
            .unwrap()
            .insert((1, 2), cell(Variant::Empty, Some("=A1+1")));
        assert!(has_formula_cycle(&cyclic, None));

        let mut acyclic = cyclic.clone();
        acyclic
            .get_mut("Sheet1")
            .unwrap()
            .insert((1, 2), cell(Variant::Integer(1), None));
        assert!(!has_formula_cycle(&acyclic, None));
    }

    #[test]
    fn formula_cycle_diagnostic_crosses_qualified_sheet_references() {
        let mut sheets = HashMap::from([
            (
                "Input".to_string(),
                CellMap::from([((1, 1), cell(Variant::Empty, Some("=Calc!A1+1")))]),
            ),
            (
                "Calc".to_string(),
                CellMap::from([((1, 1), cell(Variant::Empty, Some("=Input!A1+1")))]),
            ),
        ]);
        assert!(has_formula_cycle(&sheets, None));

        sheets
            .get_mut("Calc")
            .unwrap()
            .insert((1, 1), cell(Variant::Integer(1), None));
        assert!(!has_formula_cycle(&sheets, None));
    }

    #[test]
    fn normalizes_a_simple_structured_column_reference() {
        let mut sheets = HashMap::from([
            (
                "Sheet1".to_string(),
                CellMap::from([
                    ((2, 2), cell(Variant::Integer(4), None)),
                    ((3, 2), cell(Variant::Integer(6), None)),
                ]),
            ),
            (
                "Sheet2".to_string(),
                CellMap::from([((1, 1), cell(Variant::Empty, Some("=SUM(Sales[Amount])")))]),
            ),
        ]);
        let structured = HashMap::from([(
            String::from("sales[amount]"),
            String::from("elixceetablesalesamount"),
        )]);
        let names = HashMap::from([(
            String::from("elixceetablesalesamount"),
            String::from("Sheet1!B2:B3"),
        )]);
        assert_eq!(
            normalize_structured_refs("=SUM(Sales[Amount])", &structured, "Sheet1", 1),
            "=SUM(elixceetablesalesamount)"
        );
        let normalized = parse("=SUM(ElixceeTableSalesAmount)").unwrap();
        assert!(contains_named_range(&normalized, &names, None));
        assert!(
            recalculate(
                &mut sheets,
                &names,
                &HashMap::new(),
                &structured,
                None,
                true,
                None,
                None
            )
            .unwrap()
        );
        assert_eq!(sheets["Sheet2"][&(1, 1)].value, Variant::Integer(10));
    }

    #[test]
    fn does_not_normalize_structured_text_inside_a_string_literal() {
        let structured = HashMap::from([(
            String::from("sales[amount]"),
            String::from("elixceetablesalesamount"),
        )]);

        assert_eq!(
            normalize_structured_refs("=\"Sales[Amount]\"", &structured, "Sheet1", 1),
            "=\"Sales[Amount]\""
        );
    }

    #[test]
    fn does_not_normalize_a_structured_fragment_inside_a_longer_identifier() {
        let structured = HashMap::from([(
            String::from("sales[amount]"),
            String::from("elixceetablesalesamount"),
        )]);

        assert_eq!(
            normalize_structured_refs("=MySales[Amount]", &structured, "Sheet1", 1),
            "=MySales[Amount]"
        );
    }

    #[test]
    fn normalizes_this_row_structured_reference_using_formula_host_row() {
        let mut sheets = HashMap::from([(
            "Sheet1".to_string(),
            CellMap::from([
                ((2, 2), cell(Variant::Integer(4), None)),
                ((3, 2), cell(Variant::Integer(6), None)),
                ((2, 3), cell(Variant::Empty, Some("=Sales[@Amount]*2"))),
            ]),
        )]);
        let structured = HashMap::from([(
            String::from("sales[@amount]"),
            String::from("@sheet:Sheet1;rows:2-3|Sheet1!B{row}"),
        )]);
        let names = HashMap::new();
        assert!(
            recalculate(
                &mut sheets,
                &names,
                &HashMap::new(),
                &structured,
                None,
                true,
                None,
                None
            )
            .unwrap()
        );
        assert_eq!(sheets["Sheet1"][&(2, 3)].value, Variant::Integer(8));
    }

    #[test]
    fn leaves_this_row_reference_unchanged_outside_the_table_data_rows() {
        let structured = HashMap::from([(
            String::from("sales[@amount]"),
            String::from("@sheet:Sheet1;rows:2-3|Sheet1!B{row}"),
        )]);
        assert_eq!(
            normalize_structured_refs("=Sales[@Amount]", &structured, "Sheet1", 1),
            "=Sales[@Amount]"
        );
    }

    #[test]
    fn normalizes_a_multi_column_structured_reference() {
        let mut sheets = HashMap::from([
            (
                "Sheet1".to_string(),
                CellMap::from([
                    ((2, 2), cell(Variant::Integer(4), None)),
                    ((2, 3), cell(Variant::Integer(6), None)),
                    ((3, 2), cell(Variant::Integer(1), None)),
                    ((3, 3), cell(Variant::Integer(2), None)),
                ]),
            ),
            (
                "Sheet2".to_string(),
                CellMap::from([(
                    (1, 1),
                    cell(Variant::Empty, Some("=SUM(Sales[[Amount]:[Tax]])")),
                )]),
            ),
        ]);
        let structured = HashMap::from([(
            String::from("sales[[amount]:[tax]]"),
            String::from("elixceetablesalesamounttaxrange"),
        )]);
        let names = HashMap::from([(
            String::from("elixceetablesalesamounttaxrange"),
            String::from("Sheet1!B2:C3"),
        )]);
        assert!(
            recalculate(
                &mut sheets,
                &names,
                &HashMap::new(),
                &structured,
                None,
                true,
                None,
                None
            )
            .unwrap()
        );
        assert_eq!(sheets["Sheet2"][&(1, 1)].value, Variant::Integer(13));
    }

    #[test]
    fn range_dependencies_order_formula_nodes_without_expanding_the_range() {
        let mut sheets = HashMap::from([
            (
                "Sheet1".to_string(),
                CellMap::from([
                    ((1, 1), cell(Variant::Integer(3), None)),
                    ((2, 1), cell(Variant::Empty, Some("=A1+1"))),
                ]),
            ),
            (
                "Sheet2".to_string(),
                CellMap::from([((1, 1), cell(Variant::Empty, Some("=SUM(Sheet1!A1:A2)")))]),
            ),
        ]);
        assert!(
            recalculate(
                &mut sheets,
                &HashMap::new(),
                &HashMap::new(),
                &HashMap::new(),
                None,
                true,
                None,
                None
            )
            .unwrap()
        );
        assert_eq!(sheets["Sheet1"][&(2, 1)].value, Variant::Integer(4));
        assert_eq!(sheets["Sheet2"][&(1, 1)].value, Variant::Integer(7));
    }

    #[test]
    fn formula_dependency_snapshot_edges_are_bounded_and_deterministic() {
        let sheets = HashMap::from([(
            "Sheet1".to_string(),
            CellMap::from([(
                (1, 1),
                cell(Variant::Empty, Some("=Sheet2!B2+Sheet1!A1:A2")),
            )]),
        )]);
        let edges = formula_dependencies(&sheets, None);
        assert_eq!(edges.len(), 2);
        assert_eq!(edges[0].target_kind, "range");
        assert_eq!(edges[0].target_sheet, "sheet1");
        assert_eq!((edges[0].target_row, edges[0].target_end_row), (1, 2));
        assert_eq!(edges[1].target_kind, "cell");
        assert_eq!(edges[1].target_sheet, "sheet2");
    }

    #[test]
    fn formula_io_candidates_are_bounded_and_deterministic() {
        let sheets = HashMap::from([(
            "Sheet1".to_string(),
            CellMap::from([
                ((1, 1), cell(Variant::Integer(3), None)),
                ((2, 1), cell(Variant::Empty, Some("=A1+1"))),
                ((3, 1), cell(Variant::Empty, Some("=SUM(A1:A2)"))),
            ]),
        )]);
        let (inputs, outputs) = formula_io_candidates(&sheets, None);
        assert_eq!(inputs.len(), 2);
        assert_eq!(
            (inputs[0].sheet.as_str(), inputs[0].row, inputs[0].col),
            ("sheet1", 1, 1)
        );
        assert_eq!(inputs[1].kind, "range");
        assert_eq!(outputs.len(), 1);
        assert_eq!(
            (outputs[0].sheet.as_str(), outputs[0].row, outputs[0].col),
            ("sheet1", 3, 1)
        );
        assert_eq!(outputs[0].kind, "formula");
    }

    #[test]
    fn formula_dependency_diagnostics_report_parse_missing_sheet_and_cycle() {
        let sheets = HashMap::from([(
            "Sheet1".to_string(),
            CellMap::from([
                ((1, 1), cell(Variant::Empty, Some("=Missing!A1"))),
                ((1, 2), cell(Variant::Empty, Some("=B1"))),
                ((1, 3), cell(Variant::Empty, Some("=A1"))),
                ((1, 4), cell(Variant::Empty, Some("=+"))),
            ]),
        )]);
        let diagnostics = formula_dependency_diagnostics(&sheets, None);
        assert!(
            diagnostics
                .iter()
                .any(|item| item.kind == "unresolved_sheet" && item.detail == "missing")
        );
        assert!(diagnostics.iter().any(|item| item.kind == "cycle"));
        assert!(diagnostics.iter().any(|item| item.kind == "parse_error"));
    }

    #[test]
    fn lambda_calls_with_qualified_3d_and_named_arguments() {
        let mut sheets = HashMap::from([
            (
                "S1".to_string(),
                CellMap::from([
                    ((1, 1), cell(Variant::Integer(2), None)),
                    (
                        (2, 1),
                        cell(Variant::Empty, Some("=LAMBDA(x,x+S2!A1)(Data)")),
                    ),
                    (
                        (3, 1),
                        cell(Variant::Empty, Some("=LAMBDA(x,x*2)(SUM(S1:S2!A1))")),
                    ),
                    ((4, 1), cell(Variant::Empty, Some("=LAMBDA(x,-x)(-S2!A1)"))),
                    (
                        (5, 1),
                        cell(Variant::Empty, Some("=LAMBDA(x,x)(INDIRECT(\"S2!A1\"))")),
                    ),
                    ((6, 1), cell(Variant::Empty, Some("=SUM(S1:S9!A1)"))),
                ]),
            ),
            (
                "S2".to_string(),
                CellMap::from([((1, 1), cell(Variant::Integer(5), None))]),
            ),
        ]);
        let names = HashMap::from([("data".to_string(), "S1!$A$1".to_string())]);
        recalculate(
            &mut sheets,
            &names,
            &HashMap::new(),
            &HashMap::new(),
            None,
            true,
            Some(&["S1".to_string(), "S2".to_string()]),
            None,
        )
        .unwrap();
        let got: Vec<String> = (2..=6)
            .map(|r| format!("{:?}", sheets["S1"][&(r, 1)].value))
            .collect();
        assert_eq!(
            got,
            [
                "Integer(7)",
                "Integer(14)",
                "Integer(5)",
                "Integer(5)",
                "Error(Ref)"
            ]
        );
        let order = ["S1".to_string(), "S2".to_string()];
        assert!(!has_formula_cycle(&sheets, Some(&order)));
        let diags = formula_dependency_diagnostics(&sheets, Some(&order));
        assert!(diags.is_empty(), "{diags:?}");
        let deps = formula_dependencies(&sheets, Some(&order));
        assert!(
            deps.iter()
                .any(|d| d.source_row == 3 && d.target_sheet == "s2" && d.target_row == 1),
            "{deps:?}"
        );
    }

    /// A 3D span follows the tab order the caller supplies, not sheet names:
    /// with tabs Jan, Feb, Mar, Jun, `Jan:Mar` covers Jan+Feb+Mar. Without a
    /// tab order the span is unknowable and is `#REF!`, never an alphabetical
    /// guess (which would have summed Jan+Jun+Mar).
    #[test]
    fn three_d_span_follows_supplied_tab_order_and_refuses_to_guess() {
        let build = || {
            let mut sheets: HashMap<String, SheetCells> = HashMap::new();
            for (name, n) in [("Jan", 1), ("Feb", 2), ("Mar", 3), ("Jun", 4)] {
                sheets.insert(
                    name.to_string(),
                    CellMap::from([
                        ((1, 1), cell(Variant::Integer(n), None)),
                        ((2, 1), cell(Variant::Integer(n * 10), None)),
                    ]),
                );
            }
            sheets.insert(
                "Total".to_string(),
                CellMap::from([
                    ((1, 1), cell(Variant::Empty, Some("=SUM(Jan:Mar!A1)"))),
                    ((2, 1), cell(Variant::Empty, Some("=SUM(Jan:Mar!A1:A2)"))),
                    ((3, 1), cell(Variant::Empty, Some("=SUM(Mar:Mar!A1)"))),
                    ((4, 1), cell(Variant::Empty, Some("=SUM(Mar:Jan!A1)"))),
                ]),
            );
            sheets
        };
        let run = |order: Option<&[String]>| {
            let mut sheets = build();
            recalculate(
                &mut sheets,
                &HashMap::new(),
                &HashMap::new(),
                &HashMap::new(),
                None,
                true,
                order,
                None,
            )
            .unwrap();
            (1..=4)
                .map(|r| sheets["Total"][&(r, 1)].value.clone())
                .collect::<Vec<_>>()
        };
        let tabs: Vec<String> = ["Jan", "Feb", "Mar", "Jun", "Total"]
            .iter()
            .map(|s| s.to_string())
            .collect();
        assert_eq!(
            run(Some(&tabs)),
            [
                Variant::Integer(6),
                Variant::Integer(66),
                Variant::Integer(3),
                Variant::Integer(6)
            ]
        );
        // Moving Jun between Jan and Feb pulls it into the span.
        let moved: Vec<String> = ["Jan", "Jun", "Feb", "Mar", "Total"]
            .iter()
            .map(|s| s.to_string())
            .collect();
        assert_eq!(run(Some(&moved))[0], Variant::Integer(10));
        // A partial order: Jun's position is unknown, so a span touching it can't
        // be resolved; spans inside the known prefix still work.
        let partial: Vec<String> = ["Jan", "Feb", "Mar"]
            .iter()
            .map(|s| s.to_string())
            .collect();
        assert_eq!(run(Some(&partial))[0], Variant::Integer(6));
        let ref_error = Variant::Error(crate::types::ExcelError::Ref);
        assert_eq!(
            run(None),
            [
                ref_error.clone(),
                ref_error.clone(),
                Variant::Integer(3),
                ref_error
            ]
        );
    }
}
