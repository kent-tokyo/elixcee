//! What the language runtime asks of the spreadsheet model outside
//! expression evaluation (see `excel_eval.rs` for that half).

use super::*;

impl Vm {
    /// Before a single-module run: also marks which sheets need calculating.
    pub(super) fn excel_before_run(&mut self) {
        self.excel_before_load();
        self.0.xl.formula_cells_present = self
            .0
            .xl
            .sheets
            .values()
            .any(|cells| cells.values().any(|cell| cell.formula.is_some()));
        if self.0.xl.formula_cells_present {
            self.0
                .xl
                .recalc_pending
                .extend(self.0.xl.sheet_order.iter().cloned());
        }
    }

    /// Before any module of a run is loaded.
    pub(super) fn excel_before_load(&mut self) {
        self.0.xl.next_append_rows.clear();
        // Best effort: a source file that vanished after load only loses
        // code-name lookups, not the run.
        let _ = self.ensure_sheet_code_names_loaded();
    }

    /// Right before the entrypoint starts.
    pub(super) fn excel_before_entry(&mut self) {
        self.0.xl.on_time_queue.clear();
    }

    /// After the entrypoint returned without an error.
    pub(super) fn excel_after_entry(&mut self) -> Result<(), String> {
        self.run_on_time_queue()?;
        self.return_to_this_workbook();
        Ok(())
    }

    /// The spreadsheet's part of `Application.<property> = value`.
    /// `Application.EnableEvents` and the other settings a macro reads back.
    pub(super) fn app_setting(&self, property: &str) -> Variant {
        match property {
            "enableevents" => Variant::Boolean(self.0.enable_events),
            "screenupdating" => Variant::Boolean(self.0.xl.screen_updating.unwrap_or(true)),
            "displayalerts" => Variant::Boolean(self.0.xl.display_alerts.unwrap_or(true)),
            _ => self
                .0
                .xl
                .status_bar
                .clone()
                .unwrap_or(Variant::Boolean(false)),
        }
    }

    pub(super) fn excel_app_property_set(&mut self, property: &str, value: &Variant) {
        match property {
            "screenupdating" => self.0.xl.screen_updating = Some(is_truthy(value)),
            "displayalerts" => self.0.xl.display_alerts = Some(is_truthy(value)),
            "statusbar" => self.0.xl.status_bar = Some(value.clone()),
            _ => {}
        }
        if property == "cutcopymode" && !is_truthy(value) {
            self.0.xl.clipboard = None;
        }
    }

    pub(super) fn active_sheet_ref(&self) -> ObjectRef {
        ObjectRef::Worksheet(self.0.active_sheet.clone())
    }

    /// One cell of the active sheet.
    pub(super) fn active_cell_range(&self, row: u32, col: u32) -> RangeRef {
        RangeRef::single(self.0.active_sheet.clone(), Rect::cell(row, col))
    }
}
