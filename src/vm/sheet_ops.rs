//! Worksheet methods month-end macros call on a sheet object:
//! `Copy`/`Move` with `Before:=`/`After:=`, `Calculate`, `PrintOut` and
//! `PrintPreview`, and `ws.Tab.Color`.

use super::*;

impl Vm {
    /// `ws.<method> args` for a Worksheet object.
    pub(super) fn worksheet_method(
        &mut self,
        key: &str,
        method: &str,
        args: &[Expr],
    ) -> Result<(), String> {
        match method {
            "activate" | "select" => {
                no_extra_args(args, method)?;
                self.exec_stmt_inner(&Stmt::SheetActivate {
                    sheet: Vm::sheet_key_expr(key),
                })
            }
            "delete" => {
                no_extra_args(args, method)?;
                let display = self.sheet_display_name(key);
                self.remove_sheet(key, &display)
            }
            "copy" | "move" => {
                let Some(index) = self.before_after_index(method, args)? else {
                    // Without Before/After Excel makes a new workbook.
                    return self.skip_unsupported(&format!(
                        "Worksheet.{method} without Before:= or After:= creates a new \
                         workbook, which elixcee does not model"
                    ));
                };
                self.reject_host_structure_edit(key, "copying or moving a sheet")?;
                if method == "move" {
                    // `index` counts the sheet itself while it is still in place.
                    let from = self.0.xl.sheet_order.iter().position(|k| k == key);
                    let index = match from {
                        Some(from) if from < index => index - 1,
                        _ => index,
                    };
                    let display = self.sheet_display_name(key);
                    return self.move_sheet(&display, index);
                }
                let display = self.sheet_display_name(key);
                let mut n = 2;
                let mut name = format!("{display} ({n})");
                while self.0.xl.sheets.contains_key(&name.to_lowercase()) {
                    n += 1;
                    name = format!("{display} ({n})");
                }
                self.copy_sheet(key, &name)?;
                let new_key = name.to_lowercase();
                if let Some(setup) = self.0.xl.page_setups.get(key).cloned() {
                    self.0.xl.page_setups.insert(new_key.clone(), setup);
                }
                if let Some(color) = self.0.xl.tab_colors.get(key).cloned() {
                    self.0.xl.tab_colors.insert(new_key.clone(), color);
                }
                self.move_sheet(&name, index)?;
                // The copy becomes the active sheet, as in Excel.
                self.0.active_sheet = new_key;
                Ok(())
            }
            "showalldata" => {
                no_extra_args(args, method)?;
                self.worksheet_show_all_data(key)
            }
            "calculate" => {
                no_extra_args(args, method)?;
                self.recalculate_all()
            }
            "printout" | "printpreview" => self.skip_unsupported(&format!(
                "Worksheet.{method}: nothing is printed when a macro runs headless"
            )),
            other => Err(format!("Worksheet method '{}' is not implemented", other)),
        }
    }

    /// The 0-based tab position `Before:=` / `After:=` names, or `None`.
    fn before_after_index(&mut self, what: &str, args: &[Expr]) -> Result<Option<usize>, String> {
        let mut index = None;
        for (position, arg) in args.iter().enumerate() {
            let (slot, value) = match arg {
                Expr::NamedArg { name, value } => (name.as_str(), value.as_ref()),
                Expr::OmittedArg => continue,
                other if position == 0 => ("before", other),
                other => ("after", other),
            };
            if !matches!(slot, "before" | "after") {
                return Err(format!("Worksheet.{what}: unknown argument '{slot}'"));
            }
            let ObjectRef::Worksheet(target) = self.expr_to_object(value)? else {
                return Err(format!("Worksheet.{what}: {slot} must be a Worksheet"));
            };
            let at = self
                .0
                .xl
                .sheet_order
                .iter()
                .position(|k| *k == target)
                .ok_or_else(|| format!("Worksheet.{what}: no sheet '{target}'"))?;
            index = Some(if slot == "before" { at } else { at + 1 });
        }
        Ok(index)
    }

    /// `ws.Tab.Color = v` / `ws.Tab.ColorIndex = v`.
    pub(super) fn tab_set(
        &mut self,
        key: &str,
        property: &str,
        value: &Variant,
    ) -> Result<(), String> {
        let none = matches!(value, Variant::Boolean(false))
            || matches!(value, Variant::Integer(n) if *n == -4142 || *n == -4105);
        let argb = if none {
            None
        } else {
            match property {
                "color" => Some(formatting::vba_to_argb(value)?),
                "colorindex" => Some(formatting::color_index_argb(to_i64_rounded(value)?)?),
                _ => {
                    return self.skip_unsupported(&format!(
                        "Tab property '{property}' is not implemented"
                    ));
                }
            }
        };
        self.0.xl.tab_colors.insert(key.to_string(), argb);
        Ok(())
    }

    /// `ws.Tab.Color` (False when the tab has no colour) / `.ColorIndex`.
    pub(super) fn tab_read(&self, key: &str, property: &str) -> Result<Variant, String> {
        let argb = self.0.xl.tab_colors.get(key).cloned().flatten();
        match (property, argb) {
            ("color", None) => Ok(Variant::Boolean(false)),
            ("colorindex", None) => Ok(Variant::Integer(-4142)),
            ("color", Some(argb)) => Ok(Variant::Integer(formatting::argb_to_vba(&argb))),
            ("colorindex", Some(argb)) => {
                let rgb = u32::from_str_radix(argb.get(2..).unwrap_or(""), 16).unwrap_or(0);
                Ok(Variant::Integer(formatting::nearest_color_index(rgb)))
            }
            _ => Err(format!("Tab property '{property}' is not implemented")),
        }
    }
}

fn no_extra_args(args: &[Expr], method: &str) -> Result<(), String> {
    if args.is_empty() {
        Ok(())
    } else {
        Err(format!("Worksheet.{method} expects no arguments"))
    }
}
