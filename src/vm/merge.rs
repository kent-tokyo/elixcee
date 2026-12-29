//! Cell merging from VBA: `Range.Merge [Across]`, `Range.UnMerge`,
//! `Range.MergeCells` (read and write) and `Range.MergeArea`. Merges live in
//! the same `merged_ranges` map as the Python `merge_cells` API, so they are
//! saved with the workbook.

use super::*;

/// Most merges one `Merge Across:=True` may create (one per row); a whole
/// column merged across would otherwise write a million `<mergeCell>`s.
const MAX_MERGES_PER_CALL: usize = 100_000;

pub(super) fn to_merge_rect(area: Rect) -> MergeRect {
    (
        (area.start_row, area.start_col),
        (area.end_row, area.end_col),
    )
}

fn from_merge_rect(((start_row, start_col), (end_row, end_col)): MergeRect) -> Rect {
    Rect {
        start_row,
        start_col,
        end_row,
        end_col,
    }
}

impl Vm {
    /// The merge on `sheet` that covers `(row, col)`, if any.
    pub(super) fn merge_at(&self, sheet: &str, row: u32, col: u32) -> Option<Rect> {
        self.0.xl.merged_ranges.get(sheet).and_then(|merges| {
            merges
                .iter()
                .find(|&&m| rects_overlap(m, ((row, col), (row, col))))
                .map(|&m| from_merge_rect(m))
        })
    }

    /// `Range.Merge [Across]`. Like Excel, each area is merged on its own,
    /// only the upper-left value of each new merge is kept (the other cells
    /// are cleared, as Excel does once its warning is answered or
    /// `DisplayAlerts` is off), a merge the area touches is absorbed into it
    /// (the area grows to cover it, the way Excel extends a selection over a
    /// merged cell), and a single cell is left alone. `Across:=True` merges
    /// each row of the area separately.
    pub(super) fn range_merge(&mut self, range: &RangeRef, across: bool) -> Result<(), String> {
        self.check_sheet_not_protected(&range.sheet, &range.sheet)?;
        let mut targets = Vec::new();
        for area in &range.areas {
            if across {
                for row in area.start_row..=area.end_row {
                    targets.push(Rect {
                        start_row: row,
                        end_row: row,
                        ..*area
                    });
                }
            } else {
                targets.push(*area);
            }
            if targets.len() > MAX_MERGES_PER_CALL {
                return Err(format!(
                    "Range.Merge would create more than {MAX_MERGES_PER_CALL} merged areas"
                ));
            }
        }
        for target in targets {
            self.merge_one(&range.sheet, target)?;
        }
        Ok(())
    }

    fn merge_one(&mut self, sheet: &str, area: Rect) -> Result<(), String> {
        // Grow the area over every merge it touches, until it stops growing.
        let mut rect = to_merge_rect(area);
        let existing = self
            .0
            .xl
            .merged_ranges
            .get(sheet)
            .cloned()
            .unwrap_or_default();
        loop {
            let ((mut r1, mut c1), (mut r2, mut c2)) = rect;
            for &m in existing.iter().filter(|&&m| rects_overlap(m, rect)) {
                let ((mr1, mc1), (mr2, mc2)) = m;
                r1 = r1.min(mr1);
                c1 = c1.min(mc1);
                r2 = r2.max(mr2);
                c2 = c2.max(mc2);
            }
            let grown = ((r1, c1), (r2, c2));
            if grown == rect {
                break;
            }
            rect = grown;
        }
        let ((r1, c1), (r2, c2)) = rect;
        if r1 == r2 && c1 == c2 {
            return Ok(());
        }
        // Keep only the upper-left value.
        let anchor = (r1, c1);
        let occupied = self.get_sheet_cells(sheet).is_some_and(|cells| {
            cells.iter_in((r1, c1), (r2, c2)).any(|(&key, cell)| {
                key != anchor && (cell.formula.is_some() || !matches!(cell.value, Variant::Empty))
            })
        });
        if occupied {
            if c2 > c1 {
                self.clear_range_on_sheet(
                    sheet,
                    Rect {
                        start_row: r1,
                        start_col: c1 + 1,
                        end_row: r1,
                        end_col: c2,
                    },
                    true,
                )?;
            }
            if r2 > r1 {
                self.clear_range_on_sheet(
                    sheet,
                    Rect {
                        start_row: r1 + 1,
                        start_col: c1,
                        end_row: r2,
                        end_col: c2,
                    },
                    true,
                )?;
            }
        }
        if let Some(merges) = self.0.xl.merged_ranges.get_mut(sheet) {
            merges.retain(|&m| !rects_overlap(m, rect));
        }
        self.0
            .xl
            .merged_ranges
            .entry(sheet.to_string())
            .or_default()
            .push(rect);
        Ok(())
    }

    /// `Range.Merge [Across]` / `Range.UnMerge` with their arguments.
    pub(super) fn range_merge_method(
        &mut self,
        range: &RangeRef,
        method: &str,
        args: &[Expr],
    ) -> Result<(), String> {
        if method == "unmerge" {
            if !args.is_empty() {
                return Err("Range.UnMerge expects no arguments".to_string());
            }
            return self.range_unmerge(range);
        }
        let values = self.chain_args(args, &["across"], "Range.Merge")?;
        let across = values[0].as_ref().is_some_and(is_truthy);
        self.range_merge(range, across)
    }

    /// `Range.MergeCells = value`: `True` merges like `Merge`, `False`
    /// unmerges like `UnMerge`.
    pub(super) fn range_merge_cells_write(
        &mut self,
        range: &RangeRef,
        value: &Variant,
    ) -> Result<(), String> {
        if is_truthy(value) {
            self.range_merge(range, false)
        } else {
            self.range_unmerge(range)
        }
    }

    /// `Range.UnMerge`: removes every merge the range touches. The values
    /// stay where they are (the upper-left cell keeps its value).
    pub(super) fn range_unmerge(&mut self, range: &RangeRef) -> Result<(), String> {
        self.check_sheet_not_protected(&range.sheet, &range.sheet)?;
        let areas: Vec<MergeRect> = range.areas.iter().map(|&a| to_merge_rect(a)).collect();
        if let Some(merges) = self.0.xl.merged_ranges.get_mut(&range.sheet) {
            merges.retain(|&m| !areas.iter().any(|&a| rects_overlap(m, a)));
        }
        Ok(())
    }

    /// `Range.MergeCells`: `True` when every cell of the range is in a
    /// merge, `False` when none is, and `Null` for a mix (as in Excel).
    pub(super) fn range_merge_cells(&self, range: &RangeRef) -> Variant {
        let merges = self
            .0
            .xl
            .merged_ranges
            .get(&range.sheet)
            .map(Vec::as_slice)
            .unwrap_or_default();
        let total: u64 = range
            .areas
            .iter()
            .map(|a| a.rows() as u64 * a.cols() as u64)
            .sum();
        // Merges never overlap each other, so the covered counts add up.
        let covered: u64 = range
            .areas
            .iter()
            .flat_map(|&area| {
                merges.iter().map(move |&((mr1, mc1), (mr2, mc2))| {
                    let rows = mr2.min(area.end_row) as i64 - mr1.max(area.start_row) as i64 + 1;
                    let cols = mc2.min(area.end_col) as i64 - mc1.max(area.start_col) as i64 + 1;
                    if rows > 0 && cols > 0 {
                        (rows * cols) as u64
                    } else {
                        0
                    }
                })
            })
            .sum();
        if covered == 0 {
            Variant::Boolean(false)
        } else if covered == total {
            Variant::Boolean(true)
        } else {
            Variant::Null
        }
    }

    /// `Range.MergeArea`: the merge holding the range's first cell, or that
    /// cell alone when it is not merged.
    pub(super) fn range_merge_area(&self, range: &RangeRef) -> Result<RangeRef, String> {
        let first = *range
            .areas
            .first()
            .ok_or_else(|| "Range has no areas".to_string())?;
        let rect = self
            .merge_at(&range.sheet, first.start_row, first.start_col)
            .unwrap_or(Rect {
                end_row: first.start_row,
                end_col: first.start_col,
                ..first
            });
        Ok(RangeRef::single(range.sheet.clone(), rect))
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::parser;

    fn run(vm: &mut Vm, body: &str) -> Result<Vec<String>, String> {
        let program = parser::parse(&format!("Sub T()\n{body}\nEnd Sub\n"))?;
        vm.run_sub(&program, "t")?;
        assert!(
            vm.skipped_statements().is_empty(),
            "skipped: {:?}",
            vm.skipped_statements()
        );
        Ok(vm.take_messages())
    }

    fn merges(vm: &Vm) -> Vec<String> {
        let mut out: Vec<String> = vm
            .xl
            .merged_ranges
            .get(&vm.active_sheet)
            .map(|m| m.iter().map(crate::merge_rect_to_a1).collect())
            .unwrap_or_default();
        out.sort();
        out
    }

    #[test]
    fn merge_keeps_only_the_upper_left_value() {
        let mut vm = Vm::new();
        let out = run(
            &mut vm,
            "Range(\"A1\").Value = \"keep\"\n\
             Range(\"B1\").Value = \"gone\"\n\
             Range(\"A2\").Formula = \"=1+1\"\n\
             Range(\"A1:B2\").Merge\n\
             MsgBox Range(\"A1\").Value & \"|\" & Range(\"B1\").Value & \"|\" & Range(\"A2\").Formula\n\
             MsgBox Range(\"B2\").MergeArea.Address & \" \" & Range(\"A1\").MergeCells",
        )
        .unwrap();
        assert_eq!(out, ["keep||", "$A$1:$B$2 True"]);
        assert_eq!(merges(&vm), ["A1:B2"]);
    }

    #[test]
    fn merge_across_merges_each_row() {
        let mut vm = Vm::new();
        run(
            &mut vm,
            "Range(\"A1:C3\").Merge True\nRange(\"E1:F2\").Merge Across:=True",
        )
        .unwrap();
        assert_eq!(merges(&vm), ["A1:C1", "A2:C2", "A3:C3", "E1:F1", "E2:F2"]);
        // A single column has nothing to merge across.
        let mut vm = Vm::new();
        run(&mut vm, "Range(\"A1:A3\").Merge Across:=True").unwrap();
        assert!(merges(&vm).is_empty());
    }

    #[test]
    fn single_cell_merge_is_a_no_op() {
        let mut vm = Vm::new();
        run(
            &mut vm,
            "Range(\"A1\").Merge\nMsgBox Range(\"A1\").MergeCells",
        )
        .unwrap();
        assert!(merges(&vm).is_empty());
    }

    #[test]
    fn merge_absorbs_a_merge_it_touches() {
        let mut vm = Vm::new();
        run(&mut vm, "Range(\"A1:B1\").Merge\nRange(\"B1:C2\").Merge").unwrap();
        assert_eq!(merges(&vm), ["A1:C2"]);
    }

    #[test]
    fn unmerge_removes_every_merge_the_range_touches() {
        let mut vm = Vm::new();
        let out = run(
            &mut vm,
            "Range(\"A1:B2\").Value = 5\n\
             Range(\"A1:B2\").Merge\n\
             Range(\"D1:E1\").Merge\n\
             Range(\"G1:H1\").Merge\n\
             Range(\"B1:D2\").UnMerge\n\
             MsgBox Range(\"A1\").Value & \" \" & Range(\"A1\").MergeCells",
        )
        .unwrap();
        assert_eq!(out, ["5 False"]);
        assert_eq!(merges(&vm), ["G1:H1"]);
    }

    #[test]
    fn merge_cells_reads_true_false_or_null() {
        let mut vm = Vm::new();
        let out = run(
            &mut vm,
            "Range(\"A1:B1\").MergeCells = True\n\
             MsgBox Range(\"A1:B1\").MergeCells & \" \" & Range(\"C1\").MergeCells & \" \" & IsNull(Range(\"A1:C1\").MergeCells)\n\
             Range(\"A1\").MergeCells = False\n\
             MsgBox Range(\"B1\").MergeCells",
        )
        .unwrap();
        assert_eq!(out, ["True False True", "False"]);
    }

    #[test]
    fn merge_area_is_the_cell_itself_when_not_merged() {
        let mut vm = Vm::new();
        let out = run(
            &mut vm,
            "Range(\"B2:C3\").Merge\n\
             MsgBox Range(\"C3\").MergeArea.Address & \" \" & Range(\"D4\").MergeArea.Address & \" \" & Range(\"C3\").MergeArea.Cells(1, 1).Address",
        )
        .unwrap();
        assert_eq!(out, ["$B$2:$C$3 $D$4 $B$2"]);
    }

    #[test]
    fn merge_works_on_variables_with_blocks_and_selection() {
        let mut vm = Vm::new();
        run(
            &mut vm,
            "Dim r As Range\n\
             Set r = Range(\"A1:B1\")\n\
             r.Merge\n\
             Set r = Range(\"A3:B3\")\n\
             r.MergeCells = True\n\
             With Range(\"A5:C5\")\n\
             .Merge\n\
             .HorizontalAlignment = xlCenter\n\
             End With\n\
             With Range(\"A7:B8\")\n\
             .Merge Across:=True\n\
             End With\n\
             With Range(\"A10:B10\")\n\
             .MergeCells = True\n\
             End With\n\
             Range(\"D1:E1\").Select\n\
             Selection.Merge\n\
             Cells(12, 1).Resize(1, 2).Merge\n\
             ActiveSheet.Range(\"D3:E3\").Merge",
        )
        .unwrap();
        assert_eq!(
            merges(&vm),
            [
                "A10:B10", "A12:B12", "A1:B1", "A3:B3", "A5:C5", "A7:B7", "A8:B8", "D1:E1", "D3:E3"
            ]
        );
        run(
            &mut vm,
            "Dim r As Range\n\
             Set r = Range(\"A1\")\n\
             r.MergeArea.UnMerge\n\
             With Range(\"A3\")\n\
             .UnMerge\n\
             End With\n\
             Range(\"A5:C12\").MergeCells = False\n\
             Range(\"D1\").Select\n\
             Selection.UnMerge",
        )
        .unwrap();
        assert_eq!(merges(&vm), ["D3:E3"]);
    }

    #[test]
    fn merge_on_a_protected_sheet_fails() {
        let mut vm = Vm::new();
        let err = run(&mut vm, "ActiveSheet.Protect\nRange(\"A1:B1\").Merge").unwrap_err();
        assert!(err.contains("protected"), "{err}");
        assert!(merges(&vm).is_empty());
    }

    #[test]
    fn huge_merge_across_is_refused() {
        let mut vm = Vm::new();
        let err = run(&mut vm, "Range(\"A:B\").Merge Across:=True").unwrap_err();
        assert!(err.contains("more than"), "{err}");
        assert!(merges(&vm).is_empty());
    }

    #[test]
    fn a_reversed_address_means_the_same_cells() {
        let mut vm = Vm::new();
        let out = run(
            &mut vm,
            "Dim a As String\n\
             a = \"C4:A3\"\n\
             Range(\"D2:B1\").Value = 7\n\
             MsgBox Range(\"B2:D1\").Address & \" \" & Range(\"B1\").Value & Range(\"D2\").Value\n\
             Range(a).Merge\n\
             MsgBox Range(Cells(5, 4), Cells(3, 2)).Address",
        )
        .unwrap();
        assert_eq!(out, ["$B$1:$D$2 77", "$B$3:$D$5"]);
        assert_eq!(merges(&vm), ["A3:C4"]);
    }
}
