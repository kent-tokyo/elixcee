//! [`CellMap`]: one worksheet's cells, stored row by row.
//!
//! A sheet used to be a `CellMap`. At a million
//! cells that table was ~150 MB (64-byte buckets at most 7/8 full, rounded up
//! to a power of two), every insert and lookup hashed the key with SipHash,
//! and writing a sheet out needed a sort. `CellMap` keeps each row's cells in
//! column order in two parallel vectors, and finds a row by number through a
//! two-level table, so:
//!
//! - memory is about 64 bytes a cell plus 48 bytes a used row, with no
//!   load-factor slack;
//! - loading a sheet in document order only appends;
//! - iteration is in row, then column order (deterministic, and what the
//!   worksheet writer needs);
//! - a lookup is two array indexes and a binary search of one row.
//!
//! The methods mirror the `HashMap` ones the crate used (`get`, `insert`,
//! `iter`, `retain`, `entry`, ...), keyed by `(row, col)`.

use crate::formula::range_cache::MapCache;
use crate::types::{CellContent, Variant};
use std::collections::{BTreeMap, HashSet};
use std::sync::atomic::{AtomicU64, Ordering};

/// Rows per page of the row table.
const PAGE_BITS: u32 = 8;
const PAGE_ROWS: usize = 1 << PAGE_BITS;
/// Rows below this are found through the page table (whose pointer list
/// grows with the highest row used: 8 bytes per 256 rows). The formula
/// engine lays sheets out 2,000,000 rows apart in one map, so this covers
/// over a hundred sheets; any higher row is kept in an ordered map instead.
const PAGED_ROWS: u32 = 1 << 28;

/// One row's cells, sorted by column. `keys[i]` is `(row, col)` of
/// `cells[i]`; the row is repeated so iteration can hand out `&(u32, u32)`
/// keys the way a `HashMap` does.
#[derive(Clone, Debug, Default)]
struct Row {
    keys: Vec<(u32, u32)>,
    cells: Vec<CellContent>,
}

impl Row {
    fn find(&self, col: u32) -> Result<usize, usize> {
        // Rows are usually filled left to right: check the end first.
        match self.keys.last() {
            Some(&(_, last)) if last < col => Err(self.keys.len()),
            Some(&(_, last)) if last == col => Ok(self.keys.len() - 1),
            _ => self.keys.binary_search_by_key(&col, |&(_, c)| c),
        }
    }

    fn len(&self) -> usize {
        self.keys.len()
    }

    /// Inserts at `i`, growing by half rather than doubling when full: a
    /// row filled cell by cell then wastes at most a third of its room,
    /// not half.
    fn insert_at(&mut self, i: usize, key: (u32, u32), value: CellContent) {
        if self.keys.len() == self.keys.capacity() {
            let more = (self.keys.len() / 2).max(4);
            self.keys.reserve_exact(more);
            self.cells.reserve_exact(more);
        }
        self.keys.insert(i, key);
        self.cells.insert(i, value);
    }
}

type Page = [Row; PAGE_ROWS];

fn empty_page() -> Box<Page> {
    Box::new(std::array::from_fn(|_| Row::default()))
}

/// Changes recorded before a log gives up: past this a reader is better off
/// starting over than replaying them one by one.
const LOG_LIMIT: usize = 4096;

/// The positions of cells that may have changed since [`CellMap::start_log`],
/// for a reader that keeps its own copy of the cells.
#[derive(Default)]
struct ChangeLog {
    /// Which `start_log` call is running; 0 when nothing is being recorded.
    token: u64,
    cells: Vec<(u32, u32)>,
}

impl ChangeLog {
    fn note(&mut self, key: (u32, u32)) {
        if self.token == 0 {
            return;
        }
        if self.cells.len() < LOG_LIMIT {
            self.cells.push(key);
        } else {
            self.stop();
        }
    }

    fn stop(&mut self) {
        *self = Self::default();
    }
}

/// A cloned map is not the one being followed.
impl Clone for ChangeLog {
    fn clone(&self) -> Self {
        Self::default()
    }
}

/// A worksheet's cells by `(row, col)`, kept in row then column order. See
/// the module documentation.
#[derive(Clone, Default)]
pub struct CellMap {
    pages: Vec<Option<Box<Page>>>,
    far: BTreeMap<u32, Row>,
    len: usize,
    /// Indexes and extents shared between formula evaluations; every
    /// mutation below drops what it makes stale.
    pub(crate) cache: MapCache,
    log: ChangeLog,
    /// OOXML error text that the public ExcelError enum cannot represent.
    pub(crate) opaque_errors: HashSet<(u32, u32)>,
    /// Set for a sheet loaded from `.xlsx`/`.xlsm`: there a formula that is
    /// not an array formula takes one cell of a range where one value is
    /// wanted, as Excel does with formulas without dynamic arrays.
    pub(crate) implicit_intersection: bool,
    /// Formulas that keep array results on such a sheet: array formulas from
    /// the file and formulas set afterwards.
    pub(crate) array_formulas: HashSet<(u32, u32)>,
}

impl std::fmt::Debug for CellMap {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        f.debug_map().entries(self.iter()).finish()
    }
}

impl CellMap {
    /// An empty map.
    pub fn new() -> Self {
        Self::default()
    }

    /// An empty map. The capacity is only a hint and is ignored: rows grow
    /// as cells arrive.
    pub fn with_capacity(_capacity: usize) -> Self {
        Self::default()
    }

    /// Number of cells.
    pub fn len(&self) -> usize {
        self.len
    }

    /// Whether there are no cells.
    pub fn is_empty(&self) -> bool {
        self.len == 0
    }

    /// Removes every cell.
    pub fn clear(&mut self) {
        *self = Self::default();
    }

    /// Starts recording which cells change. Returns the token that
    /// [`CellMap::take_log`] wants back.
    pub(crate) fn start_log(&mut self) -> u64 {
        static NEXT: AtomicU64 = AtomicU64::new(1);
        self.log.stop();
        self.log.token = NEXT.fetch_add(1, Ordering::Relaxed);
        self.log.token
    }

    /// The positions that may have changed since the log of `token` started
    /// or was last taken. `None` when that is no longer known: the map was
    /// replaced or cloned, changed in bulk, or changed too many times.
    pub(crate) fn take_log(&mut self, token: u64) -> Option<Vec<(u32, u32)>> {
        (token != 0 && self.log.token == token).then(|| std::mem::take(&mut self.log.cells))
    }

    /// Kept for `HashMap` compatibility; does nothing.
    pub fn reserve(&mut self, _additional: usize) {}

    fn row(&self, row: u32) -> Option<&Row> {
        if row < PAGED_ROWS {
            let page = self.pages.get((row >> PAGE_BITS) as usize)?.as_ref()?;
            Some(&page[row as usize & (PAGE_ROWS - 1)])
        } else {
            self.far.get(&row)
        }
    }

    fn row_mut(&mut self, row: u32) -> Option<&mut Row> {
        if row < PAGED_ROWS {
            let page = self.pages.get_mut((row >> PAGE_BITS) as usize)?.as_mut()?;
            Some(&mut page[row as usize & (PAGE_ROWS - 1)])
        } else {
            self.far.get_mut(&row)
        }
    }

    fn row_or_insert(&mut self, row: u32) -> &mut Row {
        if row < PAGED_ROWS {
            let index = (row >> PAGE_BITS) as usize;
            if self.pages.len() <= index {
                self.pages.resize_with(index + 1, || None);
            }
            let page = self.pages[index].get_or_insert_with(empty_page);
            &mut page[row as usize & (PAGE_ROWS - 1)]
        } else {
            self.far.entry(row).or_default()
        }
    }

    /// The cells of `row` in columns `first..=last`: their keys and contents,
    /// in column order.
    pub(crate) fn row_span(
        &self,
        row: u32,
        first: u32,
        last: u32,
    ) -> (&[(u32, u32)], &[CellContent]) {
        let Some(row) = self.row(row) else {
            return (&[], &[]);
        };
        let start = row.keys.partition_point(|&(_, c)| c < first);
        let end = start + row.keys[start..].partition_point(|&(_, c)| c <= last);
        (&row.keys[start..end], &row.cells[start..end])
    }

    /// The non-empty rows numbered `first..=last`, looked up one by one for a
    /// short span and filtered from all rows for a long one.
    fn rows_between(&self, first: u32, last: u32) -> Box<dyn Iterator<Item = &Row> + '_> {
        if u64::from(last.saturating_sub(first)) < 1024 {
            Box::new((first..=last).filter_map(|row| self.row(row).filter(|r| r.len() > 0)))
        } else {
            Box::new(
                self.rows()
                    .filter(move |row| (first..=last).contains(&row.keys[0].0)),
            )
        }
    }

    /// Every cell in rows `r1..=r2`, columns `c1..=c2`, in no promised order.
    pub(crate) fn iter_in(
        &self,
        (r1, c1): (u32, u32),
        (r2, c2): (u32, u32),
    ) -> impl Iterator<Item = (&(u32, u32), &CellContent)> {
        self.rows_between(r1, r2).flat_map(move |row| {
            let start = row.keys.partition_point(|&(_, c)| c < c1);
            let end = row.keys.partition_point(|&(_, c)| c <= c2).max(start);
            row.keys[start..end].iter().zip(&row.cells[start..end])
        })
    }

    /// The last row at or above `max_row` whose cell in `col` has a value.
    pub(crate) fn last_value_row(&self, col: u32, max_row: u32) -> Option<u32> {
        let has_value = |row: &Row| {
            row.find(col)
                .is_ok_and(|i| !matches!(row.cells[i].value, Variant::Empty))
        };
        if max_row >= PAGED_ROWS
            && let Some((&row, _)) = self
                .far
                .range(..=max_row)
                .rev()
                .find(|(_, row)| has_value(row))
        {
            return Some(row);
        }
        let max_row = max_row.min(PAGED_ROWS - 1);
        let last_page = (max_row >> PAGE_BITS) as usize;
        let pages = &self.pages[..self.pages.len().min(last_page + 1)];
        for (page_index, page) in pages.iter().enumerate().rev() {
            let Some(page) = page else { continue };
            let base = (page_index as u32) << PAGE_BITS;
            let rows = (max_row - base).min(PAGE_ROWS as u32 - 1) as usize + 1;
            if let Some(offset) = page[..rows].iter().rposition(has_value) {
                return Some(base + offset as u32);
            }
        }
        None
    }

    /// The last column at or left of `max_col` whose cell in `row` has a value.
    pub(crate) fn last_value_col(&self, row: u32, max_col: u32) -> Option<u32> {
        let (keys, cells) = self.row_span(row, 0, max_col);
        cells
            .iter()
            .rposition(|cell| !matches!(cell.value, Variant::Empty))
            .map(|i| keys[i].1)
    }

    /// Whether the formula at `key` intersects ranges implicitly.
    pub(crate) fn intersects_implicitly(&self, key: (u32, u32)) -> bool {
        self.implicit_intersection && !self.array_formulas.contains(&key)
    }

    /// The cell at `key`.
    pub fn get(&self, key: &(u32, u32)) -> Option<&CellContent> {
        let row = self.row(key.0)?;
        row.find(key.1).ok().map(|i| &row.cells[i])
    }

    /// Drops the preserved error text of a cell about to change. Almost no
    /// workbook has any, so the key is only hashed when one does.
    fn forget_error(&mut self, key: &(u32, u32)) {
        if !self.opaque_errors.is_empty() {
            self.opaque_errors.remove(key);
        }
    }

    /// The cell at `key`, mutably.
    pub fn get_mut(&mut self, key: &(u32, u32)) -> Option<&mut CellContent> {
        self.forget_error(key);
        self.cache.touch(key.0, key.1);
        self.log.note(*key);
        let row = self.row_mut(key.0)?;
        row.find(key.1).ok().map(move |i| &mut row.cells[i])
    }

    /// Mutates only the formula, leaving the cached value and its type intact.
    pub(crate) fn formula_mut(&mut self, key: &(u32, u32)) -> Option<&mut Option<String>> {
        // `Find` indexes formula text.
        self.cache.touch(key.0, key.1);
        self.log.note(*key);
        let row = self.row_mut(key.0)?;
        row.find(key.1).ok().map(move |i| &mut row.cells[i].formula)
    }

    /// The stored key and cell at `key`.
    pub fn get_key_value(&self, key: &(u32, u32)) -> Option<(&(u32, u32), &CellContent)> {
        let row = self.row(key.0)?;
        row.find(key.1).ok().map(|i| (&row.keys[i], &row.cells[i]))
    }

    /// Whether a cell is stored at `key`.
    pub fn contains_key(&self, key: &(u32, u32)) -> bool {
        self.get(key).is_some()
    }

    /// Stores `value` at `key`, returning the cell it replaced.
    pub fn insert(&mut self, key: (u32, u32), value: CellContent) -> Option<CellContent> {
        self.forget_error(&key);
        self.cache.touch(key.0, key.1);
        self.log.note(key);
        let row = self.row_or_insert(key.0);
        match row.find(key.1) {
            Ok(i) => Some(std::mem::replace(&mut row.cells[i], value)),
            Err(i) => {
                row.insert_at(i, key, value);
                self.len += 1;
                self.cache.grow(key.0, key.1);
                None
            }
        }
    }

    /// Replaces the `width` cells of `row` from column `first` with what
    /// `next` returns, when all of them are stored already: the row is found
    /// once instead of once a cell. Returns `false`, having called nothing,
    /// when any is missing.
    pub(crate) fn replace_run(
        &mut self,
        row: u32,
        first: u32,
        width: u32,
        mut next: impl FnMut() -> CellContent,
    ) -> bool {
        if !self.opaque_errors.is_empty() || width == 0 {
            return false;
        }
        let width = width as usize;
        let Some(start) = self.row(row).and_then(|cells| {
            let start = cells.find(first).ok()?;
            let &(_, last) = cells.keys.get(start + width - 1)?;
            (last == first + (width as u32 - 1)).then_some(start)
        }) else {
            return false;
        };
        for col in first..first + width as u32 {
            self.cache.touch(row, col);
            self.log.note((row, col));
        }
        let Some(cells) = self.row_mut(row) else {
            return false;
        };
        for cell in &mut cells.cells[start..start + width] {
            *cell = next();
        }
        true
    }

    /// `get` for many keys in row then column order, finding each row once
    /// and each following column next to the one before.
    pub(crate) fn get_in_order<'a>(
        &'a self,
        keys: &'a [(u32, u32)],
    ) -> impl Iterator<Item = Option<&'a CellContent>> + 'a {
        let mut current: Option<(u32, Option<&'a Row>)> = None;
        let mut next = 0usize;
        keys.iter().map(move |&(row, col)| {
            let cells = match current {
                Some((number, cells)) if number == row => cells,
                _ => {
                    let cells = self.row(row);
                    current = Some((row, cells));
                    next = 0;
                    cells
                }
            }?;
            let index = match cells.keys.get(next) {
                Some(&(_, c)) if c == col => next,
                _ => cells.find(col).ok()?,
            };
            next = index + 1;
            Some(&cells.cells[index])
        })
    }

    /// Removes and returns the cell at `key`.
    pub fn remove(&mut self, key: &(u32, u32)) -> Option<CellContent> {
        self.remove_entry(key).map(|(_, cell)| cell)
    }

    /// Removes and returns the key and cell at `key`.
    pub fn remove_entry(&mut self, key: &(u32, u32)) -> Option<((u32, u32), CellContent)> {
        self.forget_error(key);
        self.cache.touch(key.0, key.1);
        self.cache.forget_ends();
        self.log.note(*key);
        let row = self.row_mut(key.0)?;
        let i = row.find(key.1).ok()?;
        let removed = (row.keys.remove(i), row.cells.remove(i));
        if row.keys.is_empty() {
            row.keys = Vec::new();
            row.cells = Vec::new();
            if key.0 >= PAGED_ROWS {
                self.far.remove(&key.0);
            }
        }
        self.len -= 1;
        Some(removed)
    }

    /// The entry at `key`, for in-place insertion or update.
    pub fn entry(&mut self, key: (u32, u32)) -> Entry<'_> {
        Entry { map: self, key }
    }

    fn rows(&self) -> impl Iterator<Item = &Row> {
        self.pages
            .iter()
            .flatten()
            .flat_map(|page| page.iter())
            .chain(self.far.values())
            .filter(|row| row.len() > 0)
    }

    fn rows_mut(&mut self) -> impl Iterator<Item = &mut Row> {
        self.cache.clear();
        self.log.stop();
        self.pages
            .iter_mut()
            .flatten()
            .flat_map(|page| page.iter_mut())
            .chain(self.far.values_mut())
            .filter(|row| row.len() > 0)
    }

    /// The highest row and the highest column that hold a cell, or `None`
    /// for an empty map. Kept until a removal, so that evaluating one
    /// whole-column formula after another does not walk every row each time.
    pub(crate) fn used_ends(&self) -> Option<(u32, u32)> {
        self.cache.ends(|| {
            self.row_ends()
                .reduce(|(r1, c1), (r2, c2)| (r1.max(r2), c1.max(c2)))
        })
    }

    /// Every cell that holds a formula, in row then column order.
    pub(crate) fn formulas(&self) -> impl Iterator<Item = ((u32, u32), &str)> {
        // Asked once a structural edit: remembered so that a loop deleting or
        // inserting rows on a sheet of plain values does not scan it each time.
        let none = self.cache.no_formulas(|| {
            self.rows()
                .all(|row| row.cells.iter().all(|cell| cell.formula.is_none()))
        });
        (!none)
            .then(|| self.rows())
            .into_iter()
            .flatten()
            .flat_map(|row| {
                row.keys
                    .iter()
                    .zip(&row.cells)
                    .filter_map(|(&key, cell)| Some((key, cell.formula.as_deref()?)))
            })
    }

    fn take_row(&mut self, row: u32) -> Row {
        self.row_mut(row).map(std::mem::take).unwrap_or_default()
    }

    /// One past the highest row the page table can hold as it stands.
    fn paged_end(&self) -> u32 {
        (self.pages.len() << PAGE_BITS) as u32
    }

    /// The highest row that holds a cell, among the paged rows.
    fn last_paged_row(&self) -> Option<u32> {
        self.pages
            .iter()
            .enumerate()
            .rev()
            .find_map(|(index, page)| {
                let offset = page
                    .as_ref()?
                    .iter()
                    .rposition(|row| !row.keys.is_empty())?;
                Some(((index << PAGE_BITS) + offset) as u32)
            })
    }

    /// Moves the `run` rows from `source` to `target`. Both spans lie inside
    /// one page each, and the rows `target` covers that are not also moved
    /// are empty. Rows move whole: only their keys are rewritten.
    fn move_rows(&mut self, source: u32, target: u32, run: u32) {
        let (source_page, target_page) = (
            (source >> PAGE_BITS) as usize,
            (target >> PAGE_BITS) as usize,
        );
        let (from, to, run) = (
            source as usize & (PAGE_ROWS - 1),
            target as usize & (PAGE_ROWS - 1),
            run as usize,
        );
        let used = self
            .pages
            .get(source_page)
            .and_then(Option::as_ref)
            .is_some_and(|page| {
                page[from..from + run]
                    .iter()
                    .any(|row| !row.keys.is_empty())
            });
        if !used {
            return;
        }
        if source_page == target_page {
            let Some(page) = self.pages[source_page].as_mut() else {
                return;
            };
            if to < from {
                page[to..from + run].rotate_left(from - to);
            } else {
                page[from..to + run].rotate_right(to - from);
            }
        } else {
            if self.pages.len() <= target_page {
                self.pages.resize_with(target_page + 1, || None);
            }
            self.pages[target_page].get_or_insert_with(empty_page);
            let (low, high) = self.pages.split_at_mut(source_page.max(target_page));
            let (low, high) = (&mut low[source_page.min(target_page)], &mut high[0]);
            let (Some(low), Some(high)) = (low.as_mut(), high.as_mut()) else {
                return;
            };
            let (source_rows, target_rows) = if source_page < target_page {
                (low, high)
            } else {
                (high, low)
            };
            source_rows[from..from + run].swap_with_slice(&mut target_rows[to..to + run]);
        }
        if let Some(page) = self.pages[target_page].as_mut() {
            for (number, row) in (target..).zip(&mut page[to..to + run]) {
                for key in &mut row.keys {
                    key.0 = number;
                }
            }
        }
    }

    /// Removes rows `first..first + count` and moves the rows below them up.
    /// Rows move whole, so the cost does not grow with the number of columns.
    /// Returns `false`, having changed nothing, for a map with rows beyond
    /// the paged range.
    pub(crate) fn delete_row_band(&mut self, first: u32, count: u32) -> bool {
        if !self.far.is_empty() {
            return false;
        }
        let plain = self.cache.known_no_formulas();
        self.cache.clear();
        self.log.stop();
        let end = self.paged_end();
        for number in first..first.saturating_add(count).min(end) {
            self.len -= self.take_row(number).len();
        }
        // Ascending: `target..target + count` is always empty.
        let mut target = first;
        while target < end.saturating_sub(count) {
            let source = target + count;
            let run = (end - source)
                .min(PAGE_ROWS as u32 - source % PAGE_ROWS as u32)
                .min(PAGE_ROWS as u32 - target % PAGE_ROWS as u32);
            self.move_rows(source, target, run);
            target += run;
        }
        self.cache.keep_no_formulas(plain);
        true
    }

    /// Moves rows `first..` down by `count`, dropping those pushed past
    /// `max_row`. Returns `false` like [`CellMap::delete_row_band`].
    pub(crate) fn insert_row_band(&mut self, first: u32, count: u32, max_row: u32) -> bool {
        if !self.far.is_empty() || max_row >= PAGED_ROWS {
            return false;
        }
        let plain = self.cache.known_no_formulas();
        self.cache.clear();
        self.log.stop();
        let dropped_from = max_row.saturating_sub(count).saturating_add(1).max(first);
        for number in dropped_from..self.paged_end() {
            self.len -= self.take_row(number).len();
        }
        // Descending: `source_end..source_end + count` is always empty.
        let mut source_end = self.last_paged_row().map_or(0, |row| row + 1);
        while source_end > first {
            let last = source_end - 1;
            let run = (source_end - first)
                .min(last % PAGE_ROWS as u32 + 1)
                .min((last + count) % PAGE_ROWS as u32 + 1);
            self.move_rows(source_end - run, source_end - run + count, run);
            source_end -= run;
        }
        self.cache.keep_no_formulas(plain);
        true
    }

    /// The highest row holding a cell `keep` accepts, found by walking back
    /// from the end instead of visiting every cell.
    pub(crate) fn last_row_where(&self, keep: impl Fn(&CellContent) -> bool) -> Option<u32> {
        let hit = |row: &Row| row.cells.iter().any(&keep).then(|| row.keys[0].0);
        self.far.values().rev().find_map(hit).or_else(|| {
            self.pages
                .iter()
                .rev()
                .flatten()
                .flat_map(|page| page.iter().rev())
                .find_map(hit)
        })
    }

    /// Every row that holds a cell, as `(row, last_col)`, visiting rows rather than cells.
    pub(crate) fn row_ends(&self) -> impl Iterator<Item = (u32, u32)> + '_ {
        self.rows().filter_map(|row| row.keys.last().copied())
    }

    /// The smallest and largest row and column among cells with a value,
    /// looking only at the two ends of each row.
    pub(crate) fn value_bounds(&self) -> Option<((u32, u32), (u32, u32))> {
        self.cache.bounds(|| self.scan_value_bounds())
    }

    fn scan_value_bounds(&self) -> Option<((u32, u32), (u32, u32))> {
        let has_value = |cell: &CellContent| !matches!(cell.value, Variant::Empty);
        self.rows().fold(None, |bounds, row| {
            let Some(first) = row.cells.iter().position(has_value) else {
                return bounds;
            };
            let last = row.cells.iter().rposition(has_value).unwrap_or(first);
            let (r, c1) = row.keys[first];
            let c2 = row.keys[last].1;
            Some(match bounds {
                None => ((r, c1), (r, c2)),
                Some(((top, left), (_, right))) => ((top, left.min(c1)), (r, right.max(c2))),
            })
        })
    }

    /// Every cell with its key, in row then column order.
    pub fn iter(&self) -> Iter<'_> {
        Iter {
            inner: Box::new(
                self.rows()
                    .flat_map(|row| row.keys.iter().zip(row.cells.iter())),
            ),
            remaining: self.len,
        }
    }

    /// Every cell with its key, mutably, in row then column order.
    pub fn iter_mut(&mut self) -> IterMut<'_> {
        let remaining = self.len;
        IterMut {
            inner: Box::new(
                self.rows_mut()
                    .flat_map(|row| row.keys.iter().zip(row.cells.iter_mut())),
            ),
            remaining,
        }
    }

    /// Every key, in row then column order.
    pub fn keys(&self) -> impl Iterator<Item = &(u32, u32)> + '_ {
        self.iter().map(|(key, _)| key)
    }

    /// Every cell, in row then column order.
    pub fn values(&self) -> impl Iterator<Item = &CellContent> + '_ {
        self.iter().map(|(_, cell)| cell)
    }

    /// Every cell, mutably, in row then column order.
    pub fn values_mut(&mut self) -> impl Iterator<Item = &mut CellContent> + '_ {
        self.iter_mut().map(|(_, cell)| cell)
    }

    /// Keeps only the cells for which `keep` returns true.
    pub fn retain(&mut self, mut keep: impl FnMut(&(u32, u32), &mut CellContent) -> bool) {
        let mut removed = 0;
        let mut errors = std::mem::take(&mut self.opaque_errors);
        for row in self.rows_mut() {
            let before = row.keys.len();
            let mut write = 0;
            for read in 0..before {
                if keep(&row.keys[read], &mut row.cells[read]) {
                    if write != read {
                        row.keys.swap(write, read);
                        row.cells.swap(write, read);
                    }
                    write += 1;
                } else {
                    if !errors.is_empty() {
                        errors.remove(&row.keys[read]);
                    }
                }
            }
            row.keys.truncate(write);
            row.cells.truncate(write);
            removed += before - write;
        }
        self.far.retain(|_, row| row.len() > 0);
        self.len -= removed;
        self.opaque_errors = errors;
    }

    /// Removes every cell, returning them in row then column order.
    pub fn drain(&mut self) -> std::vec::IntoIter<((u32, u32), CellContent)> {
        std::mem::take(self).into_iter()
    }

    /// Stores every cell of `cells`, which must be in row, then column order
    /// with no repeated keys; appending such a list is the fast path for
    /// loading a sheet. Falls back to `insert` for any cell out of order.
    pub fn extend_sorted(&mut self, cells: impl IntoIterator<Item = ((u32, u32), CellContent)>) {
        // A row's cells are gathered first and stored with an exact-size
        // allocation: pushing them one by one would leave each row's vectors
        // with up to twice the room they need (a third of the map's memory
        // on a ten-column sheet).
        let mut keys: Vec<(u32, u32)> = Vec::new();
        let mut row_cells: Vec<CellContent> = Vec::new();
        for (key, value) in cells {
            if let Some(&(row, last)) = keys.last()
                && (row != key.0 || last >= key.1)
            {
                self.store_row(&mut keys, &mut row_cells);
            }
            keys.push(key);
            row_cells.push(value);
        }
        self.store_row(&mut keys, &mut row_cells);
    }

    /// Moves one row's sorted cells (all keys on one row) out of the
    /// buffers into the map.
    fn store_row(&mut self, keys: &mut Vec<(u32, u32)>, cells: &mut Vec<CellContent>) {
        let Some(&(row_number, first)) = keys.first() else {
            return;
        };
        self.cache.clear();
        self.log.stop();
        let row = self.row_or_insert(row_number);
        if row.keys.is_empty() {
            row.keys = keys.drain(..).collect::<Box<[_]>>().into_vec();
            row.cells = cells.drain(..).collect::<Box<[_]>>().into_vec();
            self.len += row.keys.len();
        } else if row.keys.last().is_some_and(|&(_, last)| last < first) {
            let added = keys.len();
            row.keys.append(keys);
            row.cells.append(cells);
            self.len += added;
        } else {
            for (key, value) in keys.drain(..).zip(cells.drain(..)) {
                self.insert(key, value);
            }
        }
    }
}

/// An entry of a [`CellMap`], from [`CellMap::entry`].
pub struct Entry<'a> {
    map: &'a mut CellMap,
    key: (u32, u32),
}

impl<'a> Entry<'a> {
    /// The entry's key.
    pub fn key(&self) -> &(u32, u32) {
        &self.key
    }

    /// The cell, inserting `default` first if there is none.
    pub fn or_insert(self, default: CellContent) -> &'a mut CellContent {
        self.or_insert_with(|| default)
    }

    /// The cell, inserting `make()` first if there is none.
    pub fn or_insert_with(self, make: impl FnOnce() -> CellContent) -> &'a mut CellContent {
        let key = self.key;
        self.map.forget_error(&key);
        self.map.cache.touch(key.0, key.1);
        self.map.log.note(key);
        let row = self.map.row_or_insert(key.0);
        let i = match row.find(key.1) {
            Ok(i) => i,
            Err(i) => {
                row.insert_at(i, key, make());
                self.map.len += 1;
                self.map.cache.grow(key.0, key.1);
                i
            }
        };
        // Re-borrow through the map so the lifetime is the entry's.
        let row = self.map.row_mut(key.0).expect("row was just filled");
        &mut row.cells[i]
    }

    /// The cell, inserting an empty one first if there is none.
    pub fn or_default(self) -> &'a mut CellContent {
        self.or_insert_with(|| CellContent {
            formula: None,
            value: crate::types::Variant::Empty,
        })
    }

    /// Runs `f` on the cell if there is one.
    pub fn and_modify(self, f: impl FnOnce(&mut CellContent)) -> Self {
        if let Some(cell) = self.map.get_mut(&self.key) {
            f(cell);
        }
        self
    }
}

/// Borrowing iterator over a [`CellMap`], in row then column order.
pub struct Iter<'a> {
    inner: Box<dyn Iterator<Item = (&'a (u32, u32), &'a CellContent)> + 'a>,
    remaining: usize,
}

impl<'a> Iterator for Iter<'a> {
    type Item = (&'a (u32, u32), &'a CellContent);
    fn next(&mut self) -> Option<Self::Item> {
        let item = self.inner.next()?;
        self.remaining -= 1;
        Some(item)
    }
    fn size_hint(&self) -> (usize, Option<usize>) {
        (self.remaining, Some(self.remaining))
    }
}

impl ExactSizeIterator for Iter<'_> {}

/// Mutable iterator over a [`CellMap`], in row then column order.
pub struct IterMut<'a> {
    inner: Box<dyn Iterator<Item = (&'a (u32, u32), &'a mut CellContent)> + 'a>,
    remaining: usize,
}

impl<'a> Iterator for IterMut<'a> {
    type Item = (&'a (u32, u32), &'a mut CellContent);
    fn next(&mut self) -> Option<Self::Item> {
        let item = self.inner.next()?;
        self.remaining -= 1;
        Some(item)
    }
    fn size_hint(&self) -> (usize, Option<usize>) {
        (self.remaining, Some(self.remaining))
    }
}

impl ExactSizeIterator for IterMut<'_> {}

impl<'a> IntoIterator for &'a CellMap {
    type Item = (&'a (u32, u32), &'a CellContent);
    type IntoIter = Iter<'a>;
    fn into_iter(self) -> Iter<'a> {
        self.iter()
    }
}

impl<'a> IntoIterator for &'a mut CellMap {
    type Item = (&'a (u32, u32), &'a mut CellContent);
    type IntoIter = IterMut<'a>;
    fn into_iter(self) -> IterMut<'a> {
        self.iter_mut()
    }
}

impl IntoIterator for CellMap {
    type Item = ((u32, u32), CellContent);
    type IntoIter = std::vec::IntoIter<((u32, u32), CellContent)>;
    fn into_iter(self) -> Self::IntoIter {
        let mut out = Vec::with_capacity(self.len);
        let rows = self
            .pages
            .into_iter()
            .flatten()
            .flat_map(|page| (page as Box<[Row]>).into_vec())
            .chain(self.far.into_values());
        for row in rows {
            out.extend(row.keys.into_iter().zip(row.cells));
        }
        out.into_iter()
    }
}

impl Extend<((u32, u32), CellContent)> for CellMap {
    fn extend<I: IntoIterator<Item = ((u32, u32), CellContent)>>(&mut self, cells: I) {
        for (key, value) in cells {
            self.insert(key, value);
        }
    }
}

impl FromIterator<((u32, u32), CellContent)> for CellMap {
    fn from_iter<I: IntoIterator<Item = ((u32, u32), CellContent)>>(cells: I) -> Self {
        let mut map = Self::new();
        map.extend(cells);
        map
    }
}

impl<const N: usize> From<[((u32, u32), CellContent); N]> for CellMap {
    fn from(cells: [((u32, u32), CellContent); N]) -> Self {
        cells.into_iter().collect()
    }
}

impl std::ops::Index<&(u32, u32)> for CellMap {
    type Output = CellContent;
    fn index(&self, key: &(u32, u32)) -> &CellContent {
        self.get(key).expect("no cell at this key")
    }
}

#[cfg(test)]
mod tests {
    use super::{CellMap, PAGED_ROWS};
    use crate::types::{CellContent, Variant};
    use std::collections::BTreeMap;

    fn cell(n: i64) -> CellContent {
        CellContent {
            formula: None,
            value: Variant::Integer(n),
        }
    }

    fn value(cell: &CellContent) -> i64 {
        match cell.value {
            Variant::Integer(n) => n,
            _ => panic!("not an integer"),
        }
    }

    /// Random inserts, overwrites, removes and retains against a BTreeMap.
    #[test]
    fn behaves_like_an_ordered_map() {
        let mut seed = 0x2545_f491_4f6c_dd1du64;
        let mut next = move || {
            seed ^= seed << 13;
            seed ^= seed >> 7;
            seed ^= seed << 17;
            seed
        };
        let rows = [
            0,
            1,
            2,
            255,
            256,
            257,
            1_048_576,
            PAGED_ROWS - 1,
            PAGED_ROWS,
            u32::MAX,
        ];
        let mut map = CellMap::new();
        let mut model: BTreeMap<(u32, u32), i64> = BTreeMap::new();
        for step in 0..20_000i64 {
            let key = (
                rows[(next() % rows.len() as u64) as usize],
                (next() % 40) as u32,
            );
            match next() % 10 {
                0..=5 => {
                    let old = map.insert(key, cell(step)).map(|c| value(&c));
                    assert_eq!(old, model.insert(key, step));
                }
                6 | 7 => {
                    let old = map.remove(&key).map(|c| value(&c));
                    assert_eq!(old, model.remove(&key));
                }
                8 => {
                    *map.entry(key).or_insert_with(|| cell(-1)) = cell(step);
                    model.insert(key, step);
                }
                _ => {
                    if step % 500 == 0 {
                        map.retain(|&(_, c), _| c % 3 != 0);
                        model.retain(|&(_, c), _| c % 3 != 0);
                    }
                }
            }
            assert_eq!(map.len(), model.len());
            assert_eq!(map.get(&key).map(value), model.get(&key).copied());
        }
        let got: Vec<_> = map.iter().map(|(&k, c)| (k, value(c))).collect();
        let want: Vec<_> = model.iter().map(|(&k, &v)| (k, v)).collect();
        assert_eq!(got, want, "iteration is in row then column order");
        assert_eq!(map.iter().len(), model.len());
        for (_, c) in map.iter_mut() {
            c.value = Variant::Integer(value(c) + 1);
        }
        let owned: Vec<_> = map
            .clone()
            .into_iter()
            .map(|(k, c)| (k, value(&c)))
            .collect();
        let bumped: Vec<_> = want.iter().map(|&(k, v)| (k, v + 1)).collect();
        assert_eq!(owned, bumped);
        assert_eq!(map.drain().len(), model.len());
        assert!(map.is_empty());
        assert!(map.iter().next().is_none());
    }

    #[test]
    fn sorted_extend_appends_and_falls_back_to_insert() {
        let mut map = CellMap::new();
        map.extend_sorted([((1, 1), cell(1)), ((1, 3), cell(3)), ((2, 1), cell(4))]);
        // Out of order and repeated keys still land in the right place.
        map.extend_sorted([((1, 2), cell(2)), ((2, 1), cell(5))]);
        let got: Vec<_> = map.iter().map(|(&k, c)| (k, value(c))).collect();
        assert_eq!(got, [((1, 1), 1), ((1, 2), 2), ((1, 3), 3), ((2, 1), 5)]);
        assert_eq!(map.len(), 4);
    }

    /// Whatever the map keeps between evaluations (lookup indexes, sorted
    /// numbers, used ends) must answer like a map that kept nothing.
    #[test]
    fn cached_answers_match_a_fresh_map_after_edits() {
        let formulas: Vec<_> = [
            "=MATCH(5,A1:A100,0)",
            "=VLOOKUP(5,A1:B100,2,FALSE)",
            "=MATCH(5,A1:A100,1)",
            "=COUNTIF(A1:A100,5)",
            "=SUMIF(A1:A100,5,B1:B100)",
            "=LARGE(B1:B100,3)",
            "=SUM(A:A)",
            "=MAX(B:B)",
        ]
        .iter()
        .map(|text| crate::formula::parse(text).unwrap())
        .collect();
        let mut map = CellMap::new();
        let mut state = 7u64;
        let mut random = |below: u64| {
            // A small xorshift: the run is the same every time.
            state ^= state << 13;
            state ^= state >> 7;
            state ^= state << 17;
            state % below
        };
        for step in 0..600 {
            let key = (random(110) as u32 + 1, random(2) as u32 + 1);
            match random(10) {
                0 => drop(map.remove(&key)),
                1 => {
                    if let Some(found) = map.get_mut(&key) {
                        *found = cell(random(12) as i64);
                    }
                }
                2 => assert!(map.insert_row_band(key.0, random(3) as u32 + 1, 1000)),
                3 => assert!(map.delete_row_band(key.0, random(3) as u32 + 1)),
                4 => map.retain(|&(row, _), _| row != key.0),
                _ => drop(map.insert(key, cell(random(12) as i64))),
            }
            let mut fresh = CellMap::new();
            fresh.extend_sorted(map.iter().map(|(&key, cell)| (key, cell.clone())));
            for (number, formula) in formulas.iter().enumerate() {
                // Twice: an index is only built on the second request.
                for _ in 0..2 {
                    let kept = crate::formula::evaluate_formula(formula, &map);
                    let new = crate::formula::evaluate_formula(formula, &fresh.clone());
                    assert_eq!(kept, new, "step {step}, formula {number}");
                }
            }
        }
    }

    /// Moving whole rows matches moving the cells one by one.
    #[test]
    fn row_bands_move_like_cells() {
        let rows = [1, 2, 3, 5, 255, 256, 257, 600, 1000, 5000, 70_000];
        for (first, count) in [
            (1, 1),
            (2, 3),
            (255, 2),
            (256, 300),
            (999, 5),
            (1001, 1),
            (4000, 10_000),
            (1, 255),
            (3, 256),
            (250, 257),
            (257, 255),
            (511, 512),
            (600, 100_000),
        ] {
            for delete in [true, false] {
                let mut map = CellMap::new();
                let mut model = BTreeMap::new();
                for (n, &row) in rows.iter().enumerate() {
                    for col in 1..=(n as u32 % 3 + 1) {
                        map.insert((row, col), cell(i64::from(row * 10 + col)));
                        model.insert((row, col), i64::from(row * 10 + col));
                    }
                }
                let moved: BTreeMap<(u32, u32), i64> = model
                    .iter()
                    .filter_map(|(&(row, col), &v)| {
                        let row = match delete {
                            _ if row < first => row,
                            true if row < first + count => return None,
                            true => row - count,
                            false if row + count > 80_000 => return None,
                            false => row + count,
                        };
                        Some(((row, col), v))
                    })
                    .collect();
                if delete {
                    assert!(map.delete_row_band(first, count));
                } else {
                    assert!(map.insert_row_band(first, count, 80_000));
                }
                let got: BTreeMap<(u32, u32), i64> =
                    map.iter().map(|(&key, c)| (key, value(c))).collect();
                assert_eq!(got, moved, "delete={delete} first={first} count={count}");
                assert_eq!(map.len(), moved.len());
                assert_eq!(
                    map.used_ends().map(|e| e.0),
                    moved.keys().map(|k| k.0).max()
                );
            }
        }
    }

    #[test]
    fn value_bounds_follow_every_kind_of_change() {
        let empty = || CellContent {
            formula: None,
            value: Variant::Empty,
        };
        let mut map = CellMap::new();
        assert_eq!(map.value_bounds(), None);
        map.insert((3, 4), cell(1));
        assert_eq!(map.value_bounds(), Some(((3, 4), (3, 4))));
        map.insert((5, 2), cell(2));
        assert_eq!(map.value_bounds(), Some(((3, 2), (5, 4))));
        map.get_mut(&(5, 2)).unwrap().value = Variant::Empty;
        assert_eq!(map.value_bounds(), Some(((3, 4), (3, 4))));
        map.insert((3, 4), empty());
        assert_eq!(map.value_bounds(), None);
        map.entry((7, 7)).or_insert_with(|| cell(3));
        assert_eq!(map.value_bounds(), Some(((7, 7), (7, 7))));
        assert!(map.insert_row_band(1, 2, 80_000));
        assert_eq!(map.value_bounds(), Some(((9, 7), (9, 7))));
        map.remove(&(9, 7));
        assert_eq!(map.value_bounds(), None);
    }

    #[test]
    fn runs_and_ordered_reads_match_cell_by_cell_access() {
        let mut map = CellMap::new();
        for col in [1, 2, 3, 5] {
            map.insert((2, col), cell(i64::from(col)));
        }
        let mut n = 10;
        let mut next = || {
            n += 1;
            cell(n)
        };
        assert!(!map.replace_run(2, 2, 3, &mut next), "column 4 is missing");
        assert!(!map.replace_run(3, 1, 1, &mut next), "no such row");
        assert!(map.replace_run(2, 1, 3, &mut next));
        let keys = [(1, 1), (2, 1), (2, 2), (2, 3), (2, 4), (2, 5), (3, 1)];
        let got: Vec<_> = map.get_in_order(&keys).map(|c| c.map(value)).collect();
        let want: Vec<_> = keys.iter().map(|k| map.get(k).map(value)).collect();
        assert_eq!(got, want);
        assert_eq!(map.get(&(2, 3)).map(value), Some(13));
        assert_eq!(map.len(), 4);
    }

    /// The invariant of formal/tla/ChangeLog.tla on the real map, over every
    /// way of changing it: while `take_log` answers, the noted cells are all
    /// that changed.
    #[test]
    fn a_change_log_that_answers_has_every_changed_cell() {
        type Copy = BTreeMap<(u32, u32), (i64, Option<String>)>;
        let snapshot = |map: &CellMap| -> Copy {
            map.iter()
                .map(|(&key, c)| (key, (value(c), c.formula.clone())))
                .collect()
        };
        let mut state = 11u64;
        let mut random = |below: u64| {
            state ^= state << 13;
            state ^= state >> 7;
            state ^= state << 17;
            state % below
        };
        let mut map = CellMap::new();
        let mut copy = Copy::new();
        let mut token = map.start_log();
        let (mut followed, mut restarted) = (0, 0);
        for step in 0..20_000 {
            let key = (random(30) as u32 + 1, random(5) as u32 + 1);
            let next = cell(random(1000) as i64);
            match random(18) {
                0 => drop(map.remove(&key)),
                1 => {
                    if let Some(found) = map.get_mut(&key) {
                        *found = next;
                    }
                }
                2 => {
                    if let Some(formula) = map.formula_mut(&key) {
                        *formula = Some(format!("=A{step}"));
                    }
                }
                3 => *map.entry(key).or_insert_with(|| next.clone()) = next.clone(),
                4 => drop(map.entry(key).or_insert(next.clone())),
                5 => *map.entry(key).or_default() = next.clone(),
                6 => drop(map.entry(key).and_modify(|c| *c = next.clone())),
                7 => {
                    map.replace_run(key.0, key.1, 2, || next.clone());
                }
                8 => map.extend_sorted([(key, next)]),
                // The bulk changes are rarer, so logs get to fill.
                9 if step % 7 == 0 => assert!(map.insert_row_band(key.0, 2, 100)),
                10 if step % 7 == 0 => assert!(map.delete_row_band(key.0, 2)),
                11 if step % 7 == 0 => map.retain(|&(row, _), _| row != key.0),
                12 if step % 7 == 0 => map.values_mut().for_each(|c| *c = next.clone()),
                13 if step % 11 == 0 => map.clear(),
                14 if step % 11 == 0 => map = map.clone(),
                15 if step % 11 == 0 => drop(map.drain()),
                // Enough writes to run past the log's limit.
                16 if step % 101 == 0 => {
                    for _ in 0..=super::LOG_LIMIT {
                        map.insert(key, next.clone());
                    }
                }
                _ => drop(map.insert(key, next)),
            }
            if random(4) != 0 {
                continue;
            }
            match map.take_log(token) {
                Some(changed) => {
                    followed += 1;
                    for key in changed {
                        match map.get(&key) {
                            Some(c) => copy.insert(key, (value(c), c.formula.clone())),
                            None => copy.remove(&key),
                        };
                    }
                    assert_eq!(copy, snapshot(&map), "step {step}");
                }
                None => {
                    restarted += 1;
                    token = map.start_log();
                    copy = snapshot(&map);
                }
            }
        }
        // Both answers must have been exercised.
        assert!(followed > 1000 && restarted > 100, "{followed} {restarted}");
    }

    #[test]
    fn a_formula_added_after_a_row_edit_is_still_shifted_by_the_next_one() {
        let mut map = CellMap::new();
        map.insert((1, 1), cell(1));
        map.insert((5, 1), cell(5));
        // The answer "no formulas" is remembered across row moves.
        assert_eq!(map.formulas().count(), 0);
        assert!(map.delete_row_band(2, 1));
        assert_eq!(map.formulas().count(), 0);
        assert!(map.insert_row_band(2, 1, 1_048_576));
        assert_eq!(map.formulas().count(), 0);
        // Every way of writing a formula drops it.
        map.get_mut(&(1, 1)).unwrap().formula = Some("=A2".into());
        assert_eq!(map.formulas().count(), 1);
        assert!(map.delete_row_band(3, 1));
        assert_eq!(map.formulas().count(), 1);
        map.remove(&(1, 1));
        assert_eq!(map.formulas().count(), 0);
        map.insert(
            (2, 2),
            CellContent {
                formula: Some("=A1".into()),
                ..cell(0)
            },
        );
        assert_eq!(map.formulas().count(), 1);
    }
}
