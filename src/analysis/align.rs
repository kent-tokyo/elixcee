//! Finds the rows or columns that were inserted into or deleted from a sheet,
//! so that everything after them is not reported as changed.

use std::collections::{BTreeMap, HashSet};
use std::hash::{DefaultHasher, Hash, Hasher};

use super::normalize::formula_shape;
use crate::diagnostics::variant_to_json;
use crate::types::Variant;
use crate::vm::Vm;

/// Sheets longer than this are compared position by position.
const MAX_LINES: u32 = 200_000;
/// The largest number of differing lines the alignment searches through.
const MAX_EDITS: usize = 2_000;

/// A block of lines present on one side only.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(super) struct Block {
    pub inserted: bool,
    /// 1-based. For an insertion, its position in the new sheet; for a
    /// deletion, the position in the sheet as edited so far.
    pub at: u32,
    pub count: u32,
}

/// What each non-empty line holds. Formulas count without their references,
/// which move with the insertion being looked for.
fn signatures(
    vm: &Vm,
    key: &str,
    columns: bool,
    skip: &HashSet<u32>,
    ignored: &HashSet<u32>,
) -> Vec<u64> {
    let mut lines: BTreeMap<u32, BTreeMap<u32, String>> = BTreeMap::new();
    for (&(row, col), cell) in vm.get_sheet_cells(key).into_iter().flatten() {
        let (line, other) = if columns { (col, row) } else { (row, col) };
        if (columns && skip.contains(&row)) || ignored.contains(&other) {
            continue;
        }
        let text = match &cell.formula {
            Some(f) => formula_shape(f).unwrap_or_else(|| f.clone()),
            None => match &cell.value {
                Variant::Empty => continue,
                Variant::Date(serial) => serial.to_string(),
                value => variant_to_json(value),
            },
        };
        lines.entry(line).or_default().insert(other, text);
    }
    let Some(&last) = lines.keys().next_back() else {
        return Vec::new();
    };
    if last > MAX_LINES {
        return Vec::new();
    }
    (1..=last)
        .map(|line| match lines.get(&line) {
            Some(cells) => {
                // Only the order of the values counts, so that a column (or
                // row) inserted at the same time does not hide this one.
                let mut hasher = DefaultHasher::new();
                for text in cells.values() {
                    text.hash(&mut hasher);
                }
                hasher.finish().max(1)
            }
            None => 0,
        })
        .collect()
}

/// The most columns [`unmatched_columns`] compares pairwise.
const MAX_COMPARED_COLUMNS: usize = 256;

/// The columns of `before` with no counterpart in `after`, and those of
/// `after` with none in `before`: less than half of their values are found in
/// any one column of the other side.
fn unmatched_columns(before: &Vm, after: &Vm, key: &str) -> (HashSet<u32>, HashSet<u32>) {
    let values = |vm: &Vm| -> BTreeMap<u32, HashSet<String>> {
        let mut columns: BTreeMap<u32, HashSet<String>> = BTreeMap::new();
        for (&(_, col), cell) in vm.get_sheet_cells(key).into_iter().flatten() {
            let text = match &cell.formula {
                Some(f) => formula_shape(f).unwrap_or_else(|| f.clone()),
                None => match &cell.value {
                    Variant::Empty => continue,
                    Variant::Date(serial) => serial.to_string(),
                    value => variant_to_json(value),
                },
            };
            columns.entry(col).or_default().insert(text);
        }
        columns
    };
    let (old, new) = (values(before), values(after));
    // Only an insertion or deletion of columns needs this.
    if old.len() == new.len() || old.len().max(new.len()) > MAX_COMPARED_COLUMNS {
        return Default::default();
    }
    let unmatched = |a: &BTreeMap<u32, HashSet<String>>, b: &BTreeMap<u32, HashSet<String>>| {
        a.iter()
            .filter(|(_, mine)| {
                !b.values()
                    .any(|theirs| mine.intersection(theirs).count() * 2 >= mine.len())
            })
            .map(|(&col, _)| col)
            .collect()
    };
    (unmatched(&old, &new), unmatched(&new, &old))
}

/// The pairs of equal lines on a shortest edit path (Myers), or `None` when
/// the two differ in more than `MAX_EDITS` lines.
fn matches(a: &[u64], b: &[u64]) -> Option<Vec<(usize, usize)>> {
    let (n, m) = (a.len() as isize, b.len() as isize);
    let max = ((n + m) as usize).min(MAX_EDITS) as isize;
    let offset = max + 1;
    let mut v = vec![0isize; 2 * offset as usize + 1];
    let mut trace: Vec<Vec<isize>> = Vec::new();
    for d in 0..=max {
        // Only the diagonals -d..=d are read back for this step.
        trace.push(v[(offset - d) as usize..=(offset + d) as usize].to_vec());
        let mut k = -d;
        while k <= d {
            let i = (offset + k) as usize;
            let mut x = if k == -d || (k != d && v[i - 1] < v[i + 1]) {
                v[i + 1]
            } else {
                v[i - 1] + 1
            };
            let mut y = x - k;
            while x < n && y < m && a[x as usize] == b[y as usize] {
                x += 1;
                y += 1;
            }
            v[i] = x;
            if x >= n && y >= m {
                return Some(backtrack(&trace, n, m));
            }
            k += 2;
        }
    }
    None
}

fn backtrack(trace: &[Vec<isize>], n: isize, m: isize) -> Vec<(usize, usize)> {
    let (mut x, mut y) = (n, m);
    let mut pairs = Vec::new();
    for d in (1..trace.len() as isize).rev() {
        let row = &trace[d as usize];
        let at = |k: isize| row[(k + d) as usize];
        let k = x - y;
        let previous = if k == -d || (k != d && at(k - 1) < at(k + 1)) {
            k + 1
        } else {
            k - 1
        };
        let px = at(previous);
        let py = px - previous;
        while x > px && y > py {
            x -= 1;
            y -= 1;
            pairs.push((x as usize, y as usize));
        }
        // The one step that was not a match.
        x = px;
        y = py;
    }
    while x > 0 && y > 0 {
        x -= 1;
        y -= 1;
        pairs.push((x as usize, y as usize));
    }
    pairs.reverse();
    pairs
}

/// The insertions and deletions that turn `before`'s lines into `after`'s, in
/// order from the top. Only blocks that move other content count: lines added
/// or removed at the end are ordinary cell changes.
pub(super) fn blocks(
    before: &Vm,
    after: &Vm,
    key: &str,
    columns: bool,
    skip: &HashSet<u32>,
) -> Vec<Block> {
    // A column inserted at the same time as a row would change every row it
    // crosses, so rows are compared without the columns that are new or gone.
    let (gone, added) = if columns {
        Default::default()
    } else {
        unmatched_columns(before, after, key)
    };
    let old = signatures(before, key, columns, &HashSet::new(), &gone);
    let new = signatures(after, key, columns, skip, &added);
    if old == new || old.is_empty() || new.is_empty() {
        return Vec::new();
    }
    let Some(mut pairs) = matches(&old, &new) else {
        return Vec::new();
    };
    // Blank lines match anything blank; they say nothing about the alignment.
    let aligned = pairs.iter().filter(|&&(i, _)| old[i] != 0).count();
    let in_place = old
        .iter()
        .zip(&new)
        .filter(|&(a, b)| a == b && *a != 0)
        .count();
    if aligned <= in_place {
        return Vec::new();
    }
    pairs.push((old.len(), new.len()));
    let mut found = Vec::new();
    let (mut i, mut j) = (0, 0);
    for (x, y) in pairs {
        let (removed, added) = (x - i, y - j);
        let at_end = x == old.len() && y == new.len();
        if removed != added && !at_end {
            // Lines that were both replaced stay paired; the surplus is the
            // block, placed where the remaining pairs agree best.
            let paired = removed.min(added);
            let surplus = removed.abs_diff(added);
            let offset = (0..=paired)
                .rev()
                .max_by_key(|&split| {
                    (0..paired)
                        .filter(|&p| {
                            let shift = if p < split { 0 } else { surplus };
                            let (a, b) = if added > removed {
                                (old[i + p], new[j + p + shift])
                            } else {
                                (old[i + p + shift], new[j + p])
                            };
                            a == b
                        })
                        .count()
                })
                .unwrap_or(0);
            found.push(Block {
                inserted: added > removed,
                at: (j + offset + 1) as u32,
                count: surplus as u32,
            });
        }
        (i, j) = (x + 1, y + 1);
    }
    found
}

#[cfg(test)]
mod tests {
    use super::matches;

    #[test]
    fn the_matched_pairs_are_equal_and_increasing() {
        let mut seed = 7u64;
        let mut next = move |n: u64| {
            seed = seed.wrapping_mul(6_364_136_223_846_793_005).wrapping_add(1);
            (seed >> 33) % n
        };
        for _ in 0..2_000 {
            let a: Vec<u64> = (0..next(12)).map(|_| next(4)).collect();
            let b: Vec<u64> = (0..next(12)).map(|_| next(4)).collect();
            let pairs = matches(&a, &b).unwrap();
            assert!(pairs.iter().all(|&(i, j)| a[i] == b[j]), "{a:?} {b:?}");
            assert!(pairs.windows(2).all(|w| w[0].0 < w[1].0 && w[0].1 < w[1].1));
            // As long as the longest common subsequence.
            let mut lcs = vec![vec![0usize; b.len() + 1]; a.len() + 1];
            for i in 0..a.len() {
                for j in 0..b.len() {
                    lcs[i + 1][j + 1] = if a[i] == b[j] {
                        lcs[i][j] + 1
                    } else {
                        lcs[i][j + 1].max(lcs[i + 1][j])
                    };
                }
            }
            assert_eq!(pairs.len(), lcs[a.len()][b.len()], "{a:?} {b:?}");
        }
    }
}
