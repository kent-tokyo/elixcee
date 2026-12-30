//! Work shared between the formulas of one recalculation: hash indexes,
//! sorted numbers and aggregate results over ranges that many formulas read.
//!
//! The recalculation loop opens a [`Scope`] for the cell map it evaluates
//! against and reports every write with [`note_write`], which drops whatever
//! covers that cell. Outside a scope, or for any other map, indexes are kept
//! by the map itself ([`MapCache`]).

use std::cell::RefCell;
use std::collections::{HashMap, HashSet};
use std::sync::{Arc, Mutex, PoisonError};

use super::*;

/// Entries kept at once. A write checks each of them, so this stays small.
const MAX_ENTRIES: usize = 64;
const MAX_FINDS: usize = 8;
/// Ranges smaller than this are cheap enough to scan each time.
const MIN_CELLS: u64 = 64;
const MAX_CELLS: u64 = 1_000_000;

/// A normalized rectangle: (top, left, bottom, right).
pub(super) type Area = (u32, u32, u32, u32);

#[derive(Clone, PartialEq, Eq, Hash)]
enum Kind {
    Index,
    Sorted,
    /// The values as numbers, in row-major order.
    Numbers,
    Result(String),
}

type Key = (Kind, Vec<Area>);

#[derive(Clone)]
enum Entry {
    Index(Arc<Index>),
    Sorted(Arc<Vec<f64>>),
    Result(Variant),
}

struct State {
    cells: usize,
    entries: HashMap<Key, Entry>,
    /// Keys asked for once. Only a second request builds an entry, so ranges
    /// no two formulas share (running totals) cost nothing extra.
    seen: HashSet<Key>,
}

thread_local! {
    static STATE: RefCell<Option<State>> = const { RefCell::new(None) };
}

pub(crate) struct Scope {
    previous: Option<State>,
}

impl Scope {
    pub(crate) fn new(cells: &CellMap) -> Self {
        Self::for_address(cells as *const CellMap as usize)
    }

    /// For a caller that goes on to borrow the map mutably.
    pub(crate) fn for_address(cells: usize) -> Self {
        let state = State {
            cells,
            entries: HashMap::new(),
            seen: HashSet::new(),
        };
        Scope {
            previous: STATE.with(|s| s.replace(Some(state))),
        }
    }
}

impl Drop for Scope {
    fn drop(&mut self) {
        let previous = self.previous.take();
        STATE.with(|s| *s.borrow_mut() = previous);
    }
}

/// Drops every entry that covers `(row, col)`.
pub(crate) fn note_write(row: u32, col: u32) {
    STATE.with(|s| {
        if let Some(state) = s.borrow_mut().as_mut()
            && !state.entries.is_empty()
        {
            state
                .entries
                .retain(|(_, areas), _| !covers(areas, row, col));
        }
    });
}

pub(super) fn area_of(expr: &FormulaExpr) -> Option<Area> {
    let FormulaExpr::Range { c1, r1, c2, r2, .. } = expr else {
        return None;
    };
    let area = (*r1.min(r2), *c1.min(c2), *r1.max(r2), *c1.max(c2));
    (size(area) <= MAX_CELLS).then_some(area)
}

fn size((r1, c1, r2, c2): Area) -> u64 {
    u64::from(r2 - r1 + 1) * u64::from(c2 - c1 + 1)
}

/// What a [`CellMap`] keeps between evaluations outside a recalculation, for
/// a macro that looks up the same range again and again. Only indexes and
/// sorted numbers, which depend on nothing but the cells; the map drops them
/// as those cells change.
#[derive(Default)]
pub(crate) struct MapCache(Mutex<Kept>);

#[derive(Default)]
struct Kept {
    entries: HashMap<Key, Entry>,
    seen: HashSet<Key>,
    /// The highest used row and column (`CellMap::used_ends`).
    ends: Option<(u32, u32)>,
    /// The bounds of the cells that hold a value (`CellMap::value_bounds`).
    bounds: Option<Option<Bounds>>,
    /// Whether no cell holds a formula (`CellMap::formulas`).
    no_formulas: Option<bool>,
    /// `Range.Find`'s indexes. `None` marks a range searched once.
    finds: HashMap<FindKey, Option<Arc<FindIndex>>>,
}

/// What a [`FindIndex`] was built for.
#[derive(Clone, Copy, PartialEq, Eq, Hash)]
pub(crate) struct FindKey {
    pub(crate) area: Area,
    pub(crate) formulas: bool,
    pub(crate) match_case: bool,
}

/// The cells of a range by the text `Find` compares, each list in row order.
pub(crate) type FindIndex = HashMap<String, Vec<(u32, u32)>>;

pub(crate) type Bounds = ((u32, u32), (u32, u32));

/// A cloned map starts with nothing kept.
impl Clone for MapCache {
    fn clone(&self) -> Self {
        Self::default()
    }
}

impl MapCache {
    fn kept(&mut self) -> &mut Kept {
        self.0.get_mut().unwrap_or_else(PoisonError::into_inner)
    }

    fn lock(&self) -> std::sync::MutexGuard<'_, Kept> {
        self.0.lock().unwrap_or_else(PoisonError::into_inner)
    }

    /// Drops every entry that covers `(row, col)`.
    pub(crate) fn touch(&mut self, row: u32, col: u32) {
        let kept = self.kept();
        kept.bounds = None;
        kept.no_formulas = None;
        // Dropped with the mark, so a macro that writes into the range between
        // searches goes on scanning and never rebuilds.
        if !kept.finds.is_empty() {
            kept.finds.retain(|key, _| !covers(&[key.area], row, col));
        }
        let entries = &mut kept.entries;
        if !entries.is_empty() {
            entries.retain(|(_, areas), _| !covers(areas, row, col));
        }
    }

    /// A cell was added at `(row, col)`.
    pub(crate) fn grow(&mut self, row: u32, col: u32) {
        if let Some(ends) = &mut self.kept().ends {
            *ends = (ends.0.max(row), ends.1.max(col));
        }
    }

    /// A cell was removed.
    pub(crate) fn forget_ends(&mut self) {
        self.kept().ends = None;
    }

    /// Any cell may have changed.
    pub(crate) fn clear(&mut self) {
        let kept = self.kept();
        kept.entries.clear();
        kept.finds.clear();
        kept.ends = None;
        kept.bounds = None;
        kept.no_formulas = None;
    }

    pub(crate) fn no_formulas(&self, compute: impl FnOnce() -> bool) -> bool {
        *self.lock().no_formulas.get_or_insert_with(compute)
    }

    /// Restores the answer of `no_formulas` after an edit that only moves or
    /// drops cells.
    pub(crate) fn keep_no_formulas(&mut self, known: bool) {
        if known {
            self.kept().no_formulas = Some(true);
        }
    }

    pub(crate) fn known_no_formulas(&mut self) -> bool {
        self.kept().no_formulas == Some(true)
    }

    /// The index for `key`, built on the second request.
    pub(crate) fn find_index(
        &self,
        key: FindKey,
        build: impl FnOnce() -> FindIndex,
    ) -> Option<Arc<FindIndex>> {
        {
            let mut kept = self.lock();
            match kept.finds.get(&key) {
                Some(Some(index)) => return Some(Arc::clone(index)),
                Some(None) => {}
                None => {
                    if kept.finds.len() >= MAX_FINDS {
                        kept.finds.clear();
                    }
                    kept.finds.insert(key, None);
                    return None;
                }
            }
        }
        let built = Arc::new(build());
        self.lock().finds.insert(key, Some(Arc::clone(&built)));
        Some(built)
    }

    pub(crate) fn bounds(&self, compute: impl FnOnce() -> Option<Bounds>) -> Option<Bounds> {
        *self.lock().bounds.get_or_insert_with(compute)
    }

    pub(crate) fn ends(&self, compute: impl FnOnce() -> Option<(u32, u32)>) -> Option<(u32, u32)> {
        let mut kept = self.lock();
        if kept.ends.is_none() {
            kept.ends = compute();
        }
        kept.ends
    }

    fn entry(&self, key: Key, build: impl FnOnce() -> Option<Entry>) -> Option<Entry> {
        if matches!(key.0, Kind::Result(_)) {
            return None;
        }
        {
            let mut kept = self.lock();
            if let Some(entry) = kept.entries.get(&key) {
                return Some(entry.clone());
            }
            if kept.seen.len() >= MAX_ENTRIES * 4 {
                kept.seen.clear();
            }
            if kept.seen.insert(key.clone()) {
                return None;
            }
        }
        // Built outside the lock, like a scope's entries.
        let built = build()?;
        let mut kept = self.lock();
        if kept.entries.len() >= MAX_ENTRIES {
            kept.entries.clear();
        }
        kept.entries.insert(key, built.clone());
        Some(built)
    }
}

fn covers(areas: &[Area], row: u32, col: u32) -> bool {
    areas
        .iter()
        .any(|&(r1, c1, r2, c2)| r1 <= row && row <= r2 && c1 <= col && col <= c2)
}

/// The entry for `key`, building it on the second request. `None` on a first
/// request or if `build` declines. Without a scope for `cells` the map's own
/// cache is used.
fn entry(cells: &CellMap, key: Key, build: impl FnOnce() -> Option<Entry>) -> Option<Entry> {
    let address = cells as *const CellMap as usize;
    let scoped = STATE.with(|s| s.borrow().as_ref().is_some_and(|s| s.cells == address));
    if !scoped {
        return cells.cache.entry(key, build);
    }
    let build_now = STATE.with(|s| {
        let mut s = s.borrow_mut();
        let state = s.as_mut()?;
        if let Some(entry) = state.entries.get(&key) {
            return Some(Err(entry.clone()));
        }
        if state.entries.len() >= MAX_ENTRIES {
            return None;
        }
        if state.seen.insert(key.clone()) {
            return None;
        }
        Some(Ok(()))
    })?;
    if let Err(found) = build_now {
        return Some(found);
    }
    // Built outside the borrow: it may evaluate formulas of its own.
    let built = build()?;
    STATE.with(|s| {
        if let Some(state) = s.borrow_mut().as_mut() {
            state.entries.insert(key, built.clone());
        }
    });
    Some(built)
}

/// Cell positions, as row-major offsets into a range, grouped by the number or
/// the text a comparison could match. The groups are supersets: callers still
/// apply the real comparison to every offset they get.
pub(super) struct Index {
    numbers: HashMap<u64, Vec<u32>>,
    texts: HashMap<String, Vec<u32>>,
}

fn number_key(value: f64) -> u64 {
    // Numbers compare to 15 significant digits, and -0 equals 0.
    (sig15(value) + 0.0).to_bits()
}

impl Index {
    /// The offsets that may satisfy `criteria`, in order, or `None` when the
    /// criteria is not an equality an index can answer.
    pub(super) fn candidates(&self, criteria: &ParsedCriteria) -> Option<&[u32]> {
        let number = |v: &Variant| match v {
            Variant::Integer(n) => Some(*n as f64),
            Variant::Float(f) => Some(*f),
            Variant::Date(d) => Some(*d as f64),
            _ => None,
        };
        let text = |s: &str| self.texts.get(&s.to_ascii_lowercase());
        let found = match criteria {
            ParsedCriteria::EqStr(s) => text(s),
            ParsedCriteria::Direct(Variant::Str(s)) => text(s),
            ParsedCriteria::EqNum(v) | ParsedCriteria::Direct(v) => {
                self.numbers.get(&number_key(number(v)?))
            }
            _ => return None,
        };
        Some(found.map_or(&[], Vec::as_slice))
    }
}

pub(super) fn index(cells: &CellMap, area: Area) -> Option<Arc<Index>> {
    if size(area) < MIN_CELLS {
        return None;
    }
    let entry = entry(cells, (Kind::Index, vec![area]), || {
        let mut index = Index {
            numbers: HashMap::new(),
            texts: HashMap::new(),
        };
        let (r1, c1, r2, c2) = area;
        let mut offset = 0u32;
        for row in r1..=r2 {
            for col in c1..=c2 {
                let value = cell_ref(cells, row, col);
                match value {
                    Some(Variant::Integer(n)) => index
                        .numbers
                        .entry(number_key(*n as f64))
                        .or_default()
                        .push(offset),
                    Some(Variant::Float(f)) => index
                        .numbers
                        .entry(number_key(*f))
                        .or_default()
                        .push(offset),
                    Some(Variant::Date(d)) => index
                        .numbers
                        .entry(number_key(*d as f64))
                        .or_default()
                        .push(offset),
                    // A numeric criteria also matches the number as text.
                    Some(Variant::Str(s)) => {
                        if let Ok(n) = s.trim().parse::<f64>() {
                            index.numbers.entry(number_key(n)).or_default().push(offset);
                        }
                    }
                    _ => {}
                }
                let text = match value {
                    Some(Variant::Str(s)) => s.to_ascii_lowercase(),
                    Some(Variant::Empty) | None => String::new(),
                    Some(other) => to_str(other).to_ascii_lowercase(),
                };
                index.texts.entry(text).or_default().push(offset);
                offset += 1;
            }
        }
        Some(Entry::Index(Arc::new(index)))
    })?;
    match entry {
        Entry::Index(index) => Some(index),
        _ => None,
    }
}

/// The numbers of a range in ascending order.
pub(super) fn sorted_numbers(cells: &CellMap, expr: &FormulaExpr) -> Option<Arc<Vec<f64>>> {
    let area = area_of(expr)?;
    if size(area) < MIN_CELLS {
        return None;
    }
    let entry = entry(cells, (Kind::Sorted, vec![area]), || {
        let (r1, c1, r2, c2) = area;
        let mut numbers = Vec::new();
        for row in r1..=r2 {
            for col in c1..=c2 {
                if let Some(number) = cell_ref(cells, row, col).and_then(as_f64) {
                    if number.is_nan() {
                        return None;
                    }
                    numbers.push(number);
                }
            }
        }
        numbers.sort_by(f64::total_cmp);
        Some(Entry::Sorted(Arc::new(numbers)))
    })?;
    match entry {
        Entry::Sorted(numbers) => Some(numbers),
        _ => None,
    }
}

/// The values of a range as SUMPRODUCT reads them: row-major, with anything
/// but a number as 0. `None` on a first request, or if the range holds an
/// error value.
pub(super) fn numbers(cells: &CellMap, expr: &FormulaExpr) -> Option<Arc<Vec<f64>>> {
    let area = area_of(expr)?;
    if size(area) < MIN_CELLS {
        return None;
    }
    let entry = entry(cells, (Kind::Numbers, vec![area]), || {
        let mut numbers = Vec::with_capacity(size(area) as usize);
        let mut failed = false;
        for_each_in_rows(cells, (area.0, area.1), (area.2, area.3), |value| {
            failed |= matches!(value, Variant::Error(_));
            numbers.push(sumproduct_number(value));
        });
        (!failed).then(|| Entry::Sorted(Arc::new(numbers)))
    })?;
    match entry {
        Entry::Sorted(numbers) => Some(numbers),
        _ => None,
    }
}

/// Runs an aggregate whose arguments are all plain ranges, reusing its result
/// for the next formula that asks the same.
pub(super) fn shared_result(
    name: &str,
    args: &[FormulaExpr],
    cells: &CellMap,
    compute: impl FnOnce() -> Result<Variant, String>,
) -> Result<Variant, String> {
    let shared = matches!(
        name,
        "SUM"
            | "AVERAGE"
            | "MIN"
            | "MAX"
            | "COUNT"
            | "COUNTA"
            | "MEDIAN"
            | "PRODUCT"
            | "STDEV"
            | "STDEV.S"
            | "STDEVP"
            | "STDEV.P"
            | "VAR"
            | "VAR.S"
            | "VARP"
            | "VAR.P"
            | "SUMPRODUCT"
    );
    let areas = if shared {
        args.iter().map(area_of).collect::<Option<Vec<_>>>()
    } else {
        None
    };
    let Some(areas) = areas.filter(|a| a.iter().map(|&a| size(a)).sum::<u64>() >= MIN_CELLS) else {
        return compute();
    };
    let mut compute = Some(compute);
    let mut failed = None;
    let entry = entry(
        cells,
        (Kind::Result(name.to_string()), areas),
        || match (compute.take()?)() {
            Ok(value) => Some(Entry::Result(value)),
            Err(error) => {
                failed = Some(error);
                None
            }
        },
    );
    match (entry, failed, compute) {
        (Some(Entry::Result(value)), ..) => Ok(value),
        (_, Some(error), _) => Err(error),
        (_, None, Some(compute)) => compute(),
        _ => Err(format!("{name}: could not be evaluated")),
    }
}

/// Matching offsets, and the range the caller will read them from (the
/// `shape` argument of [`matching`]).
pub(super) type Matches = (Vec<u32>, Option<Area>);

/// The offsets, in order, where every `(range, criteria)` pair matches, found
/// through an index on one of the ranges. `None` when that is not possible:
/// the caller then scans as usual.
pub(super) fn matching(
    pairs: &[(&FormulaExpr, &FormulaExpr)],
    shape: Option<&FormulaExpr>,
    cells: &CellMap,
) -> Result<Option<Matches>, String> {
    let Some(areas) = pairs
        .iter()
        .map(|(range, _)| area_of(range))
        .collect::<Option<Vec<_>>>()
    else {
        return Ok(None);
    };
    let dimensions = |a: Area| (a.2 - a.0, a.3 - a.1);
    let shape = match shape {
        Some(expr) => match area_of(expr) {
            Some(area) => Some(area),
            None => return Ok(None),
        },
        None => None,
    };
    let first = dimensions(areas[0]);
    if areas.iter().chain(&shape).any(|&a| dimensions(a) != first) {
        return Ok(None);
    }
    let mut criteria = Vec::with_capacity(pairs.len());
    for (_, expr) in pairs {
        match evaluate(expr, cells)? {
            Variant::Array(_) | Variant::VbaArray(_) => return Ok(None),
            value => criteria.push(parse_criteria(&value)),
        }
    }
    let Some((found, index)) = criteria.iter().zip(&areas).find_map(|(c, &area)| {
        let usable = matches!(
            c,
            ParsedCriteria::EqStr(_)
                | ParsedCriteria::EqNum(_)
                | ParsedCriteria::Direct(
                    Variant::Str(_) | Variant::Integer(_) | Variant::Float(_) | Variant::Date(_)
                )
        );
        usable.then(|| index(cells, area).map(|i| (c, i))).flatten()
    }) else {
        return Ok(None);
    };
    let Some(candidates) = index.candidates(found) else {
        return Ok(None);
    };
    let empty = Variant::Empty;
    let width = first.1 + 1;
    let offsets = candidates
        .iter()
        .copied()
        .filter(|&offset| {
            criteria.iter().zip(&areas).all(|(c, area)| {
                let value = cell_ref(cells, area.0 + offset / width, area.1 + offset % width);
                matches_parsed(value.unwrap_or(&empty), c)
            })
        })
        .collect();
    Ok(Some((offsets, shape)))
}

/// The value at `offset` of `area`.
pub(super) fn value_at(cells: &CellMap, area: Area, offset: u32) -> Option<&Variant> {
    let width = area.3 - area.1 + 1;
    cell_ref(cells, area.0 + offset / width, area.1 + offset % width)
}
