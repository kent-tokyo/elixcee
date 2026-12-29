//! VBA's `Range.Validation` and `Range.FormatConditions` objects, over the
//! data-validation and conditional-format rules the VM already saves
//! (`Vm::data_validations`, `Vm::new_conditional_formats`).
//!
//! `Validation` and `FormatConditions` name the range they were reached
//! from; a `FormatCondition` names a rule this run added, by its position
//! in the sheet's list of added rules. Rules that came with a loaded file
//! can be counted and cleared but not edited one by one.

use super::*;
use crate::reader::{ConditionalFormatStyle, DataValidationSpec};

/// A rule object reached from a Range.
#[derive(Debug, Clone, PartialEq)]
pub enum RuleRef {
    /// `r.Validation`
    Validation(RangeRef),
    /// `r.FormatConditions`
    FormatConditions(RangeRef),
    /// `r.FormatConditions.Add(...)` / `r.FormatConditions(i)`: index into
    /// `Vm::new_conditional_formats[sheet]`.
    FormatCondition { sheet: String, index: usize },
    /// `r.Borders` (`index` None) or `r.Borders(xlEdgeBottom)`.
    Borders { range: RangeRef, index: Option<i64> },
    /// `ws.PageSetup` (sheet key).
    PageSetup(String),
    /// `ws.Tab` (sheet key).
    Tab(String),
    /// `ws.Hyperlinks` (sheet key).
    Hyperlinks(String),
    /// `ThisWorkbook.Names` (`None`) or `ws.Names` (sheet key).
    Names(Option<String>),
}

pub(super) fn rule_type_name(rule: &RuleRef) -> &'static str {
    match rule {
        RuleRef::Validation(_) => "Validation",
        RuleRef::FormatConditions(_) => "FormatConditions",
        RuleRef::FormatCondition { .. } => "FormatCondition",
        RuleRef::Borders { index: None, .. } => "Borders",
        RuleRef::Borders { .. } => "Border",
        RuleRef::PageSetup(_) => "PageSetup",
        RuleRef::Names(_) => "Names",
        RuleRef::Tab(_) => "Tab",
        RuleRef::Hyperlinks(_) => "Hyperlinks",
    }
}

fn merge_rects(range: &RangeRef) -> Vec<MergeRect> {
    range
        .areas
        .iter()
        .map(|a| ((a.start_row, a.start_col), (a.end_row, a.end_col)))
        .collect()
}

fn overlaps(a: MergeRect, b: MergeRect) -> bool {
    a.0.0 <= b.1.0 && b.0.0 <= a.1.0 && a.0.1 <= b.1.1 && b.0.1 <= a.1.1
}

fn any_overlap(a: &[MergeRect], b: &[MergeRect]) -> bool {
    a.iter().any(|x| b.iter().any(|y| overlaps(*x, *y)))
}

/// `rect` minus `hole`: up to four rectangles (above, below, left, right).
fn subtract(rect: MergeRect, hole: MergeRect) -> Vec<MergeRect> {
    if !overlaps(rect, hole) {
        return vec![rect];
    }
    let ((r1, c1), (r2, c2)) = rect;
    let ((h1, k1), (h2, k2)) = hole;
    let mut out = Vec::new();
    if r1 < h1 {
        out.push(((r1, c1), (h1 - 1, c2)));
    }
    if h2 < r2 {
        out.push(((h2 + 1, c1), (r2, c2)));
    }
    let (top, bottom) = (r1.max(h1), r2.min(h2));
    if c1 < k1 {
        out.push(((top, c1), (bottom, k1 - 1)));
    }
    if k2 < c2 {
        out.push(((top, k2 + 1), (bottom, c2)));
    }
    out
}

fn subtract_all(rects: &[MergeRect], holes: &[MergeRect]) -> Vec<MergeRect> {
    let mut out = rects.to_vec();
    for hole in holes {
        out = out.into_iter().flat_map(|r| subtract(r, *hole)).collect();
    }
    out
}

fn constant(value: &Option<Variant>) -> Result<Option<i64>, String> {
    value
        .as_ref()
        .filter(|v| !matches!(v, Variant::Empty))
        .map(|v| to_f64(v).map(|n| n as i64))
        .transpose()
}

fn text_arg(value: &Option<Variant>) -> Option<String> {
    value
        .as_ref()
        .filter(|v| !matches!(v, Variant::Empty))
        .map(vba_to_str)
}

fn strip_eq(text: String) -> String {
    text.strip_prefix('=').map(str::to_string).unwrap_or(text)
}

/// `xlBetween` .. `xlLessEqual` as the file's operator names.
fn operator_name(value: i64) -> Result<&'static str, String> {
    Ok(match value {
        1 => "between",
        2 => "notBetween",
        3 => "equal",
        4 => "notEqual",
        5 => "greaterThan",
        6 => "lessThan",
        7 => "greaterThanOrEqual",
        8 => "lessThanOrEqual",
        other => return Err(format!("Invalid operator {other}")),
    })
}

fn operator_constant(name: &str) -> i64 {
    match name {
        "notBetween" => 2,
        "equal" => 3,
        "notEqual" => 4,
        "greaterThan" => 5,
        "lessThan" => 6,
        "greaterThanOrEqual" => 7,
        "lessThanOrEqual" => 8,
        _ => 1,
    }
}

fn validation_type_name(value: i64) -> Result<&'static str, String> {
    Ok(match value {
        0 => "none",
        1 => "whole",
        2 => "decimal",
        3 => "list",
        4 => "date",
        5 => "time",
        6 => "textLength",
        7 => "custom",
        other => return Err(format!("Validation.Add: invalid Type {other}")),
    })
}

fn validation_type_constant(name: &str) -> i64 {
    match name {
        "whole" => 1,
        "decimal" => 2,
        "list" => 3,
        "date" => 4,
        "time" => 5,
        "textLength" => 6,
        "custom" => 7,
        _ => 0,
    }
}

fn alert_style_name(value: i64) -> Result<Option<&'static str>, String> {
    Ok(match value {
        1 => None,
        2 => Some("warning"),
        3 => Some("information"),
        other => return Err(format!("Invalid AlertStyle {other}")),
    })
}

/// A validation formula as the file stores it: a literal list is quoted,
/// a reference or formula loses its leading `=`.
fn validation_formula(kind: &str, text: String) -> String {
    if let Some(formula) = text.strip_prefix('=') {
        return formula.to_string();
    }
    if kind == "list" && !text.starts_with('"') {
        return format!("\"{}\"", text.replace('"', "\"\""));
    }
    text
}

/// The VBA view of a stored validation formula (`"a,b"` -> `a,b`, a
/// reference -> `=$A$1:$A$3`).
fn validation_formula_text(kind: &str, stored: &str) -> String {
    if kind == "list" && stored.len() >= 2 && stored.starts_with('"') && stored.ends_with('"') {
        return stored[1..stored.len() - 1].replace("\"\"", "\"");
    }
    if stored.parse::<f64>().is_ok() {
        return stored.to_string();
    }
    format!("={stored}")
}

fn spec_of(rule: &DataValidationRule) -> DataValidationSpec {
    DataValidationSpec {
        validation_type: rule.validation_type.clone(),
        operator: rule.operator.clone(),
        formula1: rule.formula1.clone(),
        formula2: rule.formula2.clone(),
        allow_blank: rule.allow_blank,
        show_input_message: rule.show_input_message,
        prompt_title: rule.prompt_title.clone(),
        prompt: rule.prompt.clone(),
        show_error_message: rule.show_error_message,
        error_style: rule.error_style.clone(),
        error_title: rule.error_title.clone(),
        error: rule.error.clone(),
    }
}

fn condition_kind_constant(kind: &ConditionalFormatKind) -> i64 {
    match kind {
        ConditionalFormatKind::CellIs { .. } => 1,
        ConditionalFormatKind::Expression { .. } => 2,
        ConditionalFormatKind::ColorScale { .. } => 3,
        ConditionalFormatKind::DataBar { .. } => 4,
        ConditionalFormatKind::Top10 { .. } => 5,
        ConditionalFormatKind::DuplicateValues | ConditionalFormatKind::UniqueValues => 8,
        ConditionalFormatKind::Text { .. } => 9,
        ConditionalFormatKind::AboveAverage { .. } => 12,
    }
}

impl Vm {
    /// One navigation step from a rule object (`.Add(...)`, `.Item(i)`).
    pub(super) fn rule_nav(
        &mut self,
        rule: RuleRef,
        member: &str,
        args: &[Expr],
    ) -> Result<ObjectRef, String> {
        match (rule, member) {
            (RuleRef::FormatConditions(range), "add") => self.format_conditions_add(&range, args),
            (
                RuleRef::FormatConditions(range),
                "adduniquevalues" | "addtop10" | "addaboveaverage" | "adddatabar" | "addcolorscale",
            ) => self.format_conditions_add_special(&range, member, args),
            (RuleRef::Borders { range, index: None }, "item") => {
                let [index] = args else {
                    return Err("Borders.Item takes one index".to_string());
                };
                let index = to_i64_rounded(&self.eval_expr(index)?)?;
                Ok(ObjectRef::Rule(RuleRef::Borders {
                    range,
                    index: Some(index),
                }))
            }
            (RuleRef::FormatConditions(range), "item") => {
                let [index] = args else {
                    return Err("FormatConditions.Item takes one index".to_string());
                };
                let index = to_f64(&self.eval_expr(index)?)? as i64;
                self.format_condition_item(&range, index)
            }
            (rule, member) => Err(format!(
                "{} member '{}' is not implemented",
                rule_type_name(&rule),
                member
            )),
        }
    }

    /// `r.Validation` / `r.FormatConditions` / `r.FormatConditions(i)`.
    pub(super) fn range_rule_nav(
        &mut self,
        range: RangeRef,
        member: &str,
        args: &[Expr],
    ) -> Result<ObjectRef, String> {
        match (member, args) {
            ("validation", []) => Ok(ObjectRef::Rule(RuleRef::Validation(range))),
            ("borders", []) => Ok(ObjectRef::Rule(RuleRef::Borders { range, index: None })),
            ("borders", [index]) => {
                let index = to_i64_rounded(&self.eval_expr(index)?)?;
                Ok(ObjectRef::Rule(RuleRef::Borders {
                    range,
                    index: Some(index),
                }))
            }
            ("formatconditions", []) => Ok(ObjectRef::Rule(RuleRef::FormatConditions(range))),
            ("formatconditions", [index]) => {
                let index = to_f64(&self.eval_expr(index)?)? as i64;
                self.format_condition_item(&range, index)
            }
            _ => Err(format!("Range.{member} takes no arguments here")),
        }
    }

    pub(super) fn rule_member_value(
        &mut self,
        rule: RuleRef,
        member: &str,
    ) -> Result<Variant, String> {
        match rule {
            RuleRef::Validation(range) => self.validation_member(&range, member),
            RuleRef::Borders { range, index } => self.borders_read(&range, index, member),
            RuleRef::PageSetup(sheet) => self.page_setup_read(&sheet, member),
            RuleRef::Tab(sheet) => self.tab_read(&sheet, member),
            RuleRef::Hyperlinks(_) => {
                Err(format!("Hyperlinks property '{member}' is not implemented"))
            }
            RuleRef::Names(sheet) => match member {
                "count" => Ok(Variant::Integer(
                    self.0
                        .xl
                        .added_names
                        .iter()
                        .filter(|n| n.local_sheet == sheet)
                        .count() as i64,
                )),
                _ => Err(format!("Names property '{member}' is not implemented")),
            },
            RuleRef::FormatConditions(range) => match member {
                "count" => Ok(Variant::Integer(
                    self.format_condition_slots(&range).len() as i64
                )),
                _ => Err(format!(
                    "FormatConditions property '{member}' is not implemented"
                )),
            },
            RuleRef::FormatCondition { sheet, index } => {
                let rule = self.added_condition(&sheet, index)?.clone();
                let style = rule.style.clone().unwrap_or_default();
                let color = |argb: &Option<String>| match argb {
                    Some(argb) => Ok(Variant::Integer(formatting::argb_to_vba(argb))),
                    None => Ok(Variant::Empty),
                };
                match member {
                    "type" => Ok(Variant::Integer(condition_kind_constant(&rule.kind))),
                    "operator" => match &rule.kind {
                        ConditionalFormatKind::CellIs { operator, .. } => {
                            Ok(Variant::Integer(operator_constant(operator)))
                        }
                        _ => Err("FormatCondition.Operator: not a cell-value rule".to_string()),
                    },
                    "formula1" => match &rule.kind {
                        ConditionalFormatKind::CellIs { formula1: f, .. }
                        | ConditionalFormatKind::Expression { formula: f } => {
                            Ok(Variant::Str(format!("={f}").into()))
                        }
                        _ => Err("FormatCondition.Formula1: this rule has no formula".to_string()),
                    },
                    "formula2" => {
                        match &rule.kind {
                            ConditionalFormatKind::CellIs {
                                formula2: Some(f), ..
                            } => Ok(Variant::Str(format!("={f}").into())),
                            _ => Err("FormatCondition.Formula2: this rule has no second formula"
                                .to_string()),
                        }
                    }
                    "stopiftrue" => Ok(Variant::Boolean(rule.stop_if_true)),
                    "interior.color" => color(&style.fill_color),
                    "font.color" => color(&style.font_color),
                    "font.bold" => Ok(Variant::Boolean(style.bold)),
                    "font.italic" => Ok(Variant::Boolean(style.italic)),
                    "appliesto" | "appliesto.address" => Ok(Variant::Str(
                        (rule
                            .sqref
                            .iter()
                            .map(|&((r1, c1), (r2, c2))| {
                                range_address(&RangeRef::single(
                                    sheet.clone(),
                                    Rect {
                                        start_row: r1,
                                        start_col: c1,
                                        end_row: r2,
                                        end_col: c2,
                                    },
                                ))
                            })
                            .collect::<Vec<_>>()
                            .join(","))
                        .into(),
                    )),
                    _ => Err(format!(
                        "FormatCondition property '{member}' is not implemented"
                    )),
                }
            }
        }
    }

    pub(super) fn rule_property_set(
        &mut self,
        rule: RuleRef,
        property: &str,
        value: &Variant,
    ) -> Result<(), String> {
        match rule {
            RuleRef::Validation(range) => self.validation_set(&range, property, value),
            RuleRef::Borders { range, index } => self.borders_set(&range, index, property, value),
            RuleRef::Tab(sheet) => self.tab_set(&sheet, property, value),
            RuleRef::PageSetup(sheet) => {
                self.check_sheet_not_protected(&sheet, &sheet)?;
                self.page_setup_set(&sheet, property, value)
            }
            RuleRef::FormatCondition { sheet, index } => {
                self.format_condition_set(&sheet, index, property, value)
            }
            RuleRef::FormatConditions(_) | RuleRef::Names(_) | RuleRef::Hyperlinks(_) => self
                .skip_unsupported(&format!(
                    "{} property '{property}' is not implemented",
                    rule_type_name(&rule)
                )),
        }
    }

    pub(super) fn rule_method(
        &mut self,
        rule: RuleRef,
        method: &str,
        args: &[Expr],
    ) -> Result<(), String> {
        match (rule, method) {
            (RuleRef::Validation(range), "add") => self.validation_add(&range, args),
            (RuleRef::Hyperlinks(sheet), "add") => self.hyperlinks_add(&sheet, args),
            (RuleRef::Names(sheet), "add") => {
                let values = self.chain_args(args, &["name", "refersto"], "Names.Add")?;
                let name = values[0]
                    .as_ref()
                    .map(vba_to_str)
                    .ok_or("Names.Add requires Name")?;
                let refers_to = values[1]
                    .as_ref()
                    .map(vba_to_str)
                    .ok_or("Names.Add requires RefersTo")?;
                self.add_defined_name(&name, sheet, &refers_to)
            }
            (RuleRef::Validation(range), "modify") => {
                self.validation_delete(&range);
                self.validation_add(&range, args)
            }
            (RuleRef::Validation(range), "delete") => {
                self.validation_delete(&range);
                Ok(())
            }
            (RuleRef::FormatConditions(range), "delete") => self.format_conditions_delete(&range),
            (
                rule @ RuleRef::FormatConditions(_),
                "add" | "adduniquevalues" | "addtop10" | "addaboveaverage" | "adddatabar"
                | "addcolorscale",
            ) => self.rule_nav(rule, method, args).map(|_| ()),
            (RuleRef::FormatCondition { sheet, index }, "delete") => {
                self.added_condition(&sheet, index)?;
                self.edit_added_conditions(&sheet, |rules| {
                    rules.remove(index);
                });
                Ok(())
            }
            (RuleRef::FormatCondition { sheet, index }, "modify") => {
                self.added_condition(&sheet, index)?;
                let kind = self.condition_kind_from_args(args)?;
                self.0
                    .xl
                    .new_conditional_formats
                    .get_mut(&sheet)
                    .expect("checked")[index]
                    .kind = kind;
                Ok(())
            }
            (rule, method) => self.skip_unsupported(&format!(
                "{} method '{}' is not implemented",
                rule_type_name(&rule),
                method
            )),
        }
    }

    // ---- Validation -------------------------------------------------

    /// The rule that covers the range's top-left cell, if any.
    fn validation_index(&self, range: &RangeRef) -> Option<usize> {
        let area = range.areas.first()?;
        let cell = (
            (area.start_row, area.start_col),
            (area.start_row, area.start_col),
        );
        self.0
            .xl
            .data_validations
            .get(&range.sheet)?
            .iter()
            .rposition(|rule| rule.sqref.iter().any(|r| overlaps(*r, cell)))
    }

    fn validation_member(&mut self, range: &RangeRef, member: &str) -> Result<Variant, String> {
        let Some(index) = self.validation_index(range) else {
            return Err(
                "Application-defined or object-defined error (the range has no data validation)"
                    .to_string(),
            );
        };
        let rule = &self.0.xl.data_validations[&range.sheet][index];
        let text = |value: &Option<String>| Variant::Str(value.clone().unwrap_or_default().into());
        Ok(match member {
            "type" => Variant::Integer(validation_type_constant(&rule.validation_type)),
            "operator" => Variant::Integer(operator_constant(
                rule.operator.as_deref().unwrap_or("between"),
            )),
            "formula1" => Variant::Str(
                (rule
                    .formula1
                    .as_deref()
                    .map(|f| validation_formula_text(&rule.validation_type, f))
                    .unwrap_or_default())
                .into(),
            ),
            "formula2" => Variant::Str(
                (rule
                    .formula2
                    .as_deref()
                    .map(|f| validation_formula_text(&rule.validation_type, f))
                    .unwrap_or_default())
                .into(),
            ),
            "ignoreblank" => Variant::Boolean(rule.allow_blank),
            "showinput" => Variant::Boolean(rule.show_input_message),
            "showerror" => Variant::Boolean(rule.show_error_message),
            "inputtitle" => text(&rule.prompt_title),
            "inputmessage" => text(&rule.prompt),
            "errortitle" => text(&rule.error_title),
            "errormessage" => text(&rule.error),
            "alertstyle" => Variant::Integer(match rule.error_style.as_deref() {
                Some("warning") => 2,
                Some("information") => 3,
                _ => 1,
            }),
            _ => return Err(format!("Validation property '{member}' is not implemented")),
        })
    }

    fn validation_add(&mut self, range: &RangeRef, args: &[Expr]) -> Result<(), String> {
        self.check_sheet_not_protected(&range.sheet, &range.sheet)?;
        let [kind, alert, operator, formula1, formula2] =
            <[Option<Variant>; 5]>::try_from(self.chain_args(
                args,
                &["type", "alertstyle", "operator", "formula1", "formula2"],
                "Validation.Add",
            )?)
            .expect("five names");
        let kind = validation_type_name(
            constant(&kind)?.ok_or_else(|| "Validation.Add needs Type:=".to_string())?,
        )?;
        let rects = merge_rects(range);
        if self
            .0
            .xl
            .data_validations
            .get(&range.sheet)
            .is_some_and(|rules| rules.iter().any(|r| any_overlap(&r.sqref, &rects)))
        {
            return Err("Application-defined or object-defined error (the range already has data validation; call .Validation.Delete first)".to_string());
        }
        let operator = match (kind, constant(&operator)?) {
            ("list" | "custom" | "none", _) | (_, None | Some(1)) => None,
            (_, Some(op)) => Some(operator_name(op)?.to_string()),
        };
        let formula1 = text_arg(&formula1).map(|f| validation_formula(kind, f));
        if formula1.is_none() && kind != "none" {
            return Err("Validation.Add needs Formula1:=".to_string());
        }
        let spec = DataValidationSpec {
            validation_type: kind.to_string(),
            operator,
            formula1,
            formula2: text_arg(&formula2).map(|f| validation_formula(kind, f)),
            allow_blank: true,
            show_input_message: true,
            prompt_title: None,
            prompt: None,
            show_error_message: true,
            error_style: alert_style_name(constant(&alert)?.unwrap_or(1))?.map(str::to_string),
            error_title: None,
            error: None,
        };
        self.add_data_validation_on_sheet(&range.sheet, rects, spec);
        Ok(())
    }

    fn validation_delete(&mut self, range: &RangeRef) {
        let rects = merge_rects(range);
        let Some(rules) = self.0.xl.data_validations.get_mut(&range.sheet) else {
            return;
        };
        let mut changed = false;
        for rule in rules.iter_mut() {
            if any_overlap(&rule.sqref, &rects) {
                rule.sqref = subtract_all(&rule.sqref, &rects);
                rule.dirty = true;
                changed = true;
            }
        }
        rules.retain(|rule| !rule.sqref.is_empty());
        if changed {
            self.0
                .xl
                .data_validations_touched
                .insert(range.sheet.clone());
        }
    }

    fn validation_set(
        &mut self,
        range: &RangeRef,
        property: &str,
        value: &Variant,
    ) -> Result<(), String> {
        let Some(index) = self.validation_index(range) else {
            return Err(
                "Application-defined or object-defined error (the range has no data validation)"
                    .to_string(),
            );
        };
        let sheet = range.sheet.clone();
        let rule = &mut self.0.xl.data_validations.get_mut(&sheet).expect("indexed")[index];
        let text = || Some(vba_to_str(value)).filter(|s| !s.is_empty());
        match property {
            "ignoreblank" => rule.allow_blank = is_truthy(value),
            "showinput" => rule.show_input_message = is_truthy(value),
            "showerror" => rule.show_error_message = is_truthy(value),
            "inputtitle" => rule.prompt_title = text(),
            "inputmessage" => rule.prompt = text(),
            "errortitle" => rule.error_title = text(),
            "errormessage" => rule.error = text(),
            "alertstyle" => {
                rule.error_style = alert_style_name(to_f64(value)? as i64)?.map(str::to_string)
            }
            // Always on in a saved file; `InCellDropdown = False` isn't
            // written.
            "incelldropdown" | "imemode" => {}
            _ => {
                return self.skip_unsupported(&format!(
                    "Validation property '{property}' is not implemented"
                ));
            }
        }
        let rule = &mut self.0.xl.data_validations.get_mut(&sheet).expect("indexed")[index];
        rule.raw_span = crate::build_data_validation_span(&spec_of(rule), &rule.sqref);
        rule.dirty = false;
        self.0.xl.data_validations_touched.insert(sheet);
        Ok(())
    }

    // ---- FormatConditions -------------------------------------------

    fn added_condition(&self, sheet: &str, index: usize) -> Result<&ConditionalFormatRule, String> {
        self.0
            .xl
            .new_conditional_formats
            .get(sheet)
            .and_then(|rules| rules.get(index))
            .ok_or_else(|| "FormatCondition no longer exists".to_string())
    }

    /// The rules that touch `range`, in order: `Err(())` for a rule from
    /// the loaded file, `Ok(i)` for added rule `i`.
    fn format_condition_slots(&self, range: &RangeRef) -> Vec<Result<usize, ()>> {
        let rects = merge_rects(range);
        let all = self
            .0
            .xl
            .conditional_format_ranges
            .get(&range.sheet)
            .map(Vec::as_slice)
            .unwrap_or_default();
        let added = self
            .0
            .xl
            .new_conditional_formats
            .get(&range.sheet)
            .map_or(0, Vec::len);
        let loaded = all.len().saturating_sub(added);
        all.iter()
            .enumerate()
            .filter(|(_, sqref)| any_overlap(sqref, &rects))
            .map(|(i, _)| if i < loaded { Err(()) } else { Ok(i - loaded) })
            .collect()
    }

    fn format_condition_item(&mut self, range: &RangeRef, index: i64) -> Result<ObjectRef, String> {
        let slots = self.format_condition_slots(range);
        let slot = usize::try_from(index - 1)
            .ok()
            .and_then(|i| slots.get(i))
            .ok_or_else(|| "Subscript out of range".to_string())?;
        match slot {
            Ok(i) => Ok(ObjectRef::Rule(RuleRef::FormatCondition {
                sheet: range.sheet.clone(),
                index: *i,
            })),
            Err(()) => Err(
                "FormatConditions(i): rules from the loaded file can't be edited one by one"
                    .to_string(),
            ),
        }
    }

    /// Runs `edit` on the sheet's added rules and keeps
    /// `conditional_format_ranges` (the loaded file's rules, then the added
    /// ones) in step.
    fn edit_added_conditions(
        &mut self,
        sheet: &str,
        edit: impl FnOnce(&mut Vec<ConditionalFormatRule>),
    ) {
        let added_before = self
            .0
            .xl
            .new_conditional_formats
            .get(sheet)
            .map_or(0, Vec::len);
        let loaded = self
            .0
            .xl
            .conditional_format_ranges
            .get(sheet)
            .map_or(0, Vec::len)
            .saturating_sub(added_before);
        let rules = self
            .0
            .xl
            .new_conditional_formats
            .entry(sheet.to_string())
            .or_default();
        edit(rules);
        let added: Vec<Vec<MergeRect>> = rules.iter().map(|r| r.sqref.clone()).collect();
        let ranges = self
            .0
            .xl
            .conditional_format_ranges
            .entry(sheet.to_string())
            .or_default();
        ranges.truncate(loaded);
        ranges.extend(added);
    }

    fn push_condition(&mut self, range: &RangeRef, kind: ConditionalFormatKind) -> ObjectRef {
        let rule = ConditionalFormatRule {
            sqref: merge_rects(range),
            kind,
            style: None,
            stop_if_true: false,
        };
        self.add_conditional_format_on_sheet(&range.sheet, rule);
        let index = self.0.xl.new_conditional_formats[&range.sheet].len() - 1;
        ObjectRef::Rule(RuleRef::FormatCondition {
            sheet: range.sheet.clone(),
            index,
        })
    }

    fn condition_kind_from_args(&mut self, args: &[Expr]) -> Result<ConditionalFormatKind, String> {
        let [kind, operator, formula1, formula2, string, text_operator] =
            <[Option<Variant>; 6]>::try_from(self.chain_args(
                args,
                &[
                    "type",
                    "operator",
                    "formula1",
                    "formula2",
                    "string",
                    "textoperator",
                ],
                "FormatConditions.Add",
            )?)
            .expect("six names");
        let kind =
            constant(&kind)?.ok_or_else(|| "FormatConditions.Add needs Type:=".to_string())?;
        let formula = |value: &Option<Variant>, what: &str| {
            text_arg(value)
                .map(strip_eq)
                .filter(|f| !f.is_empty())
                .ok_or_else(|| format!("FormatConditions.Add needs {what}:="))
        };
        Ok(match kind {
            // xlCellValue
            1 => {
                let operator = operator_name(constant(&operator)?.unwrap_or(1))?;
                let formula2 = if matches!(operator, "between" | "notBetween") {
                    Some(formula(&formula2, "Formula2")?)
                } else {
                    None
                };
                ConditionalFormatKind::CellIs {
                    operator: operator.to_string(),
                    formula1: formula(&formula1, "Formula1")?,
                    formula2,
                }
            }
            // xlExpression
            2 => ConditionalFormatKind::Expression {
                formula: formula(&formula1, "Formula1")?,
            },
            // xlTextString
            9 => ConditionalFormatKind::Text {
                rule_type: match constant(&text_operator)?.unwrap_or(0) {
                    0 => "containsText",
                    1 => "notContainsText",
                    2 => "beginsWith",
                    3 => "endsWith",
                    other => return Err(format!("Invalid TextOperator {other}")),
                }
                .to_string(),
                text: text_arg(&string)
                    .ok_or_else(|| "FormatConditions.Add needs String:=".to_string())?,
            },
            other => {
                return Err(format!(
                    "FormatConditions.Add Type {other} is not supported (use xlCellValue, xlExpression or xlTextString)"
                ));
            }
        })
    }

    fn format_conditions_add(
        &mut self,
        range: &RangeRef,
        args: &[Expr],
    ) -> Result<ObjectRef, String> {
        self.check_sheet_not_protected(&range.sheet, &range.sheet)?;
        let kind = self.condition_kind_from_args(args)?;
        Ok(self.push_condition(range, kind))
    }

    fn format_conditions_add_special(
        &mut self,
        range: &RangeRef,
        method: &str,
        args: &[Expr],
    ) -> Result<ObjectRef, String> {
        self.check_sheet_not_protected(&range.sheet, &range.sheet)?;
        let kind = match method {
            "adduniquevalues" => ConditionalFormatKind::UniqueValues,
            "addtop10" => ConditionalFormatKind::Top10 {
                rank: 10,
                percent: false,
                bottom: false,
            },
            "addaboveaverage" => ConditionalFormatKind::AboveAverage {
                above: true,
                equal: false,
            },
            "adddatabar" => ConditionalFormatKind::DataBar {
                color: "FF638EC6".to_string(),
            },
            _ => {
                let [scale] = <[Option<Variant>; 1]>::try_from(self.chain_args(
                    args,
                    &["colorscaletype"],
                    "FormatConditions.AddColorScale",
                )?)
                .expect("one name");
                let colors: &[&str] = match constant(&scale)?.unwrap_or(3) {
                    2 => &["FFF8696B", "FF63BE7B"],
                    3 => &["FFF8696B", "FFFFEB84", "FF63BE7B"],
                    other => return Err(format!("Invalid ColorScaleType {other}")),
                };
                ConditionalFormatKind::ColorScale {
                    colors: colors.iter().map(|c| c.to_string()).collect(),
                }
            }
        };
        if method != "addcolorscale" && !args.is_empty() {
            return Err(format!("FormatConditions.{method} takes no arguments here"));
        }
        Ok(self.push_condition(range, kind))
    }

    fn format_conditions_delete(&mut self, range: &RangeRef) -> Result<(), String> {
        let slots = self.format_condition_slots(range);
        if slots.iter().any(Result::is_err) {
            let all = self
                .0
                .xl
                .conditional_format_ranges
                .get(&range.sheet)
                .map_or(0, Vec::len);
            if slots.len() == all {
                // Every rule on the sheet touches the range: clear them all.
                self.clear_conditional_formats_on_sheet(&range.sheet);
                return Ok(());
            }
            return Err(
                "FormatConditions.Delete: rules from the loaded file can only be cleared for the whole sheet (Cells.FormatConditions.Delete)"
                    .to_string(),
            );
        }
        let rects = merge_rects(range);
        self.edit_added_conditions(&range.sheet, |rules| {
            for rule in rules.iter_mut() {
                if any_overlap(&rule.sqref, &rects) {
                    rule.sqref = subtract_all(&rule.sqref, &rects);
                }
            }
            rules.retain(|rule| !rule.sqref.is_empty());
        });
        Ok(())
    }

    fn format_condition_set(
        &mut self,
        sheet: &str,
        index: usize,
        property: &str,
        value: &Variant,
    ) -> Result<(), String> {
        self.added_condition(sheet, index)?;
        let color = || formatting::vba_to_argb(value);
        let rule = &mut self
            .0
            .xl
            .new_conditional_formats
            .get_mut(sheet)
            .expect("checked")[index];
        let style = rule
            .style
            .get_or_insert_with(ConditionalFormatStyle::default);
        match property {
            "interior.color" => style.fill_color = Some(color()?),
            "font.color" => style.font_color = Some(color()?),
            "font.bold" => style.bold = is_truthy(value),
            "font.italic" => style.italic = is_truthy(value),
            "font.underline" => style.underline = is_truthy(value) || to_f64(value)? > 0.0,
            "stopiftrue" => rule.stop_if_true = is_truthy(value),
            // AddUniqueValues: xlDuplicate (1) / xlUnique (2).
            "dupeunique" => {
                rule.kind = match to_f64(value)? as i64 {
                    1 => ConditionalFormatKind::DuplicateValues,
                    _ => ConditionalFormatKind::UniqueValues,
                }
            }
            // AddTop10: xlTop10Top (1) / xlTop10Bottom (0).
            "topbottom" | "rank" | "percent" => {
                let ConditionalFormatKind::Top10 {
                    rank,
                    percent,
                    bottom,
                } = &mut rule.kind
                else {
                    return Err(format!("FormatCondition.{property}: not a top/bottom rule"));
                };
                match property {
                    "topbottom" => *bottom = to_f64(value)? as i64 == 0,
                    "rank" => {
                        let n = to_f64(value)? as i64;
                        *rank = u32::try_from(n)
                            .ok()
                            .filter(|n| *n >= 1)
                            .ok_or_else(|| format!("Invalid Rank {n}"))?;
                    }
                    _ => *percent = is_truthy(value),
                }
            }
            // AddAboveAverage: xlAboveAverage (0) / xlBelowAverage (1).
            "abovebelow" => {
                let ConditionalFormatKind::AboveAverage { above, .. } = &mut rule.kind else {
                    return Err("FormatCondition.AboveBelow: not an average rule".to_string());
                };
                *above = to_f64(value)? as i64 == 0;
            }
            "barcolor.color" => {
                let ConditionalFormatKind::DataBar { color: bar } = &mut rule.kind else {
                    return Err("FormatCondition.BarColor: not a data bar".to_string());
                };
                *bar = color()?;
            }
            _ => {
                return self.skip_unsupported(&format!(
                    "FormatCondition property '{property}' is not implemented"
                ));
            }
        }
        Ok(())
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    use crate::parser;

    fn run(vm: &mut Vm, body: &str) -> Result<(), String> {
        let src = format!("Sub Main()\n{body}\nEnd Sub\n");
        let prog = parser::parse(&src).map_err(|e| e.to_string())?;
        vm.run_sub(&prog, "Main")
    }

    fn text(vm: &Vm, row: u32, col: u32) -> String {
        vba_to_str(&vm.get_cell(row, col))
    }

    #[test]
    fn validation_add_set_read_and_delete() {
        let mut vm = Vm::new();
        run(
            &mut vm,
            "    With Range(\"B1:B3\").Validation
        .Delete
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertWarning, Formula1:=\"Yes,No\"
        .InputTitle = \"Pick\"
        .ErrorMessage = \"Yes or No\"
    End With
    Range(\"C1:C3\").Validation.Add Type:=xlValidateWholeNumber, Operator:=xlGreater, Formula1:=\"5\"
    With Range(\"B2\").Validation
        Range(\"D1\").Value = .Formula1 & \"|\" & .Type & \"|\" & .AlertStyle & \"|\" & .InputTitle & \"|\" & .IgnoreBlank
    End With
    Range(\"D2\").Value = Range(\"C3\").Validation.Operator
    Range(\"C2\").Validation.Delete",
        )
        .unwrap();
        assert_eq!(text(&vm, 1, 4), "Yes,No|3|2|Pick|True");
        assert_eq!(text(&vm, 2, 4), "5");
        let rules = &vm.xl.data_validations["sheet1"];
        assert_eq!(rules.len(), 2);
        assert_eq!(rules[0].formula1.as_deref(), Some("\"Yes,No\""));
        assert_eq!(rules[0].error_style.as_deref(), Some("warning"));
        assert!(rules[0].raw_span.contains("promptTitle=\"Pick\""));
        assert_eq!(rules[1].operator.as_deref(), Some("greaterThan"));
        // C2 was cut out of C1:C3.
        assert_eq!(rules[1].sqref, vec![((1, 3), (1, 3)), ((3, 3), (3, 3))]);
    }

    #[test]
    fn validation_add_on_a_validated_range_is_an_error_like_excel() {
        let mut vm = Vm::new();
        let err = run(
            &mut vm,
            "    Range(\"A1\").Validation.Add Type:=xlValidateList, Formula1:=\"a\"
    Range(\"A1:A2\").Validation.Add Type:=xlValidateList, Formula1:=\"b\"",
        )
        .unwrap_err();
        assert!(err.contains("already has data validation"), "{err}");
        let mut vm = Vm::new();
        let err = run(&mut vm, "    x = Range(\"A1\").Validation.Formula1").unwrap_err();
        assert!(err.contains("no data validation"), "{err}");
    }

    #[test]
    fn format_conditions_add_style_count_and_delete() {
        let mut vm = Vm::new();
        run(
            &mut vm,
            "    Range(\"A1:A5\").FormatConditions.Add(Type:=xlCellValue, Operator:=xlBetween, Formula1:=\"=1\", Formula2:=\"=9\").Interior.Color = RGB(255, 0, 0)
    Dim fc As FormatCondition
    Set fc = Range(\"A1:A5\").FormatConditions.Add(Type:=xlExpression, Formula1:=\"=$A1<0\")
    fc.Font.Bold = True
    fc.StopIfTrue = True
    With Range(\"B1:B5\").FormatConditions.AddTop10
        .TopBottom = xlTop10Bottom
        .Rank = 3
        .Font.Color = vbBlue
    End With
    Range(\"C1:C5\").FormatConditions.Add Type:=xlTextString, String:=\"err\", TextOperator:=xlContains
    Range(\"D1\").Value = Range(\"A3\").FormatConditions.Count & \"|\" & TypeName(fc) & \"|\" & fc.Formula1 & \"|\" & Range(\"A1\").FormatConditions(1).Interior.Color
    Range(\"C1:C5\").FormatConditions.Delete
    Range(\"D2\").Value = Range(\"C1\").FormatConditions.Count",
        )
        .unwrap();
        assert_eq!(text(&vm, 1, 4), "2|FormatCondition|=$A1<0|255");
        assert_eq!(text(&vm, 2, 4), "0");
        let rules = &vm.xl.new_conditional_formats["sheet1"];
        assert_eq!(rules.len(), 3);
        assert!(matches!(
            &rules[0].kind,
            ConditionalFormatKind::CellIs { operator, formula1, formula2: Some(f2) }
                if operator == "between" && formula1 == "1" && f2 == "9"
        ));
        assert_eq!(
            rules[0].style.as_ref().unwrap().fill_color.as_deref(),
            Some("FFFF0000")
        );
        assert!(rules[1].style.as_ref().unwrap().bold);
        assert!(rules[1].stop_if_true);
        assert_eq!(
            rules[2].kind,
            ConditionalFormatKind::Top10 {
                rank: 3,
                percent: false,
                bottom: true
            }
        );
        assert_eq!(vm.xl.conditional_format_ranges["sheet1"].len(), 3);
    }

    #[test]
    fn with_block_methods_run_on_the_target() {
        let mut vm = Vm::new();
        run(
            &mut vm,
            "    Range(\"A1\").Value = 5
    With Range(\"A1\")
        .ClearContents
    End With",
        )
        .unwrap();
        assert_eq!(vm.get_cell(1, 1), Variant::Empty);
        assert!(vm.skipped_statements().is_empty());
    }

    #[test]
    fn subtract_splits_around_the_hole() {
        let parts = subtract(((1, 1), (5, 5)), ((2, 2), (3, 3)));
        let cells: usize = parts
            .iter()
            .map(|((r1, c1), (r2, c2))| ((r2 - r1 + 1) * (c2 - c1 + 1)) as usize)
            .sum();
        assert_eq!(cells, 25 - 4);
        assert!(parts.iter().all(|p| !overlaps(*p, ((2, 2), (3, 3)))));
        assert_eq!(subtract(((1, 1), (2, 2)), ((1, 1), (5, 5))), vec![]);
    }

    #[test]
    fn list_formulas_are_quoted_and_references_lose_their_equals() {
        assert_eq!(validation_formula("list", "a,b".into()), "\"a,b\"");
        assert_eq!(validation_formula("list", "=$A$1:$A$3".into()), "$A$1:$A$3");
        assert_eq!(validation_formula("whole", "10".into()), "10");
        assert_eq!(validation_formula_text("list", "\"a,b\""), "a,b");
        assert_eq!(validation_formula_text("list", "$A$1:$A$3"), "=$A$1:$A$3");
    }

    #[test]
    fn every_validation_and_format_condition_shape_reads_back() {
        let mut vm = Vm::new();
        vm.print_msgbox = false;
        let r = run(
            &mut vm,
            "    On Error Resume Next
    Dim t, o
    For t = 0 To 8
        For o = 1 To 9
            Range(\"A1\").Validation.Delete
            Range(\"A1\").Validation.Add Type:=t, Operator:=o, Formula1:=\"1\", Formula2:=\"9\", AlertStyle:=(o Mod 4)
            If Err.Number <> 0 Then
                MsgBox \"V\" & t & \"/\" & o & \" \" & Err.Description: Err.Clear
            Else
                With Range(\"A1\").Validation
                    MsgBox \"V\" & t & \"/\" & o & \" \" & .Type & \" \" & .Operator & \" \" & .Formula1 & \" \" & .Formula2 & \" \" & .AlertStyle & \" \" & .ShowInput & \" \" & .ShowError & \" \" & .InputMessage & \" \" & .ErrorTitle & \" \" & .ErrorMessage
                    If Err.Number <> 0 Then MsgBox \"VE \" & Err.Description: Err.Clear
                End With
            End If
        Next
    Next
    Range(\"A1\").Validation.Add Type:=7, Formula1:=\"=A2>0\"
    With Range(\"A1\").Validation
        .IgnoreBlank = False
        .ShowInput = False
        .ShowError = False
        .InputMessage = \"in\"
        .ErrorTitle = \"et\"
        .AlertStyle = 3
        .InCellDropdown = True
        .IMEMode = 1
        .Bogus = 1
        MsgBox \"S \" & .IgnoreBlank & .ShowInput & .ShowError & .InputMessage & .ErrorTitle & .AlertStyle & \" \" & Err.Description: Err.Clear
        .AlertStyle = 9
        MsgBox \"S2 \" & Err.Description: Err.Clear
        x = .Nope
        MsgBox \"S3 \" & Err.Description: Err.Clear
        .Modify Type:=1, Operator:=1, Formula1:=\"2\", Formula2:=\"3\"
        MsgBox \"S4 \" & .Formula1 & Err.Description: Err.Clear
    End With
    Range(\"A1\").Validation.Add Type:=3
    MsgBox \"S5 \" & Err.Description: Err.Clear
    Range(\"Z9\").Validation.ShowInput = True
    MsgBox \"S6 \" & Err.Description: Err.Clear
    Dim i
    For i = 0 To 13
        Range(\"C1:C5\").FormatConditions.Delete
        Range(\"C1:C5\").FormatConditions.Add Type:=i, Operator:=((i Mod 8) + 1), Formula1:=\"=1\", Formula2:=\"=5\", String:=\"ab\", TextOperator:=(i Mod 5)
        If Err.Number <> 0 Then
            MsgBox \"F\" & i & \" \" & Err.Description: Err.Clear
        Else
            With Range(\"C1\").FormatConditions(1)
                MsgBox \"F\" & i & \" \" & .Type & \" \" & .Operator & \" \" & .Formula1 & \" \" & .Formula2 & \" \" & .StopIfTrue & \" \" & .Font.Bold & .Font.Italic & \" \" & .Font.Color & \" \" & .AppliesTo.Address
                If Err.Number <> 0 Then MsgBox \"FE \" & Err.Description: Err.Clear
            End With
        End If
    Next
    Range(\"D1:D4\").FormatConditions.AddUniqueValues
    Range(\"D1:D4\").FormatConditions(1).DupeUnique = 1
    MsgBox \"U \" & Range(\"D1\").FormatConditions(1).Type & Err.Description: Err.Clear
    Range(\"E1:E4\").FormatConditions.AddAboveAverage
    Range(\"E1:E4\").FormatConditions.AddDatabar
    Range(\"E1:E4\").FormatConditions.AddColorScale ColorScaleType:=2
    Range(\"E1:E4\").FormatConditions.AddColorScale ColorScaleType:=3
    Range(\"E1:E4\").FormatConditions.AddColorScale ColorScaleType:=4
    MsgBox \"C \" & Range(\"E1\").FormatConditions.Count & \" \" & Range(\"E1\").FormatConditions(1).Type & Range(\"E1\").FormatConditions(2).Type & Range(\"E1\").FormatConditions(3).Type & \" \" & Err.Description: Err.Clear
    Range(\"E1:E4\").FormatConditions.AddDatabar 1
    MsgBox \"C2 \" & Err.Description: Err.Clear
    With Range(\"E1\").FormatConditions(1)
        .Font.Italic = True
        .Font.Underline = True
        .Modify Type:=1, Operator:=3, Formula1:=\"=7\"
        MsgBox \"M \" & .Type & .Operator & .Formula1 & \" \" & Err.Description: Err.Clear
        .Delete
    End With
    MsgBox \"D \" & Range(\"E1\").FormatConditions.Count
    x = Range(\"E1\").FormatConditions(9).Type
    MsgBox \"D2 \" & Err.Description: Err.Clear
    x = Range(\"E1\").FormatConditions.Item(1, 2)
    MsgBox \"D3 \" & Err.Description: Err.Clear
    x = Range(\"E1\").FormatConditions.Bogus
    MsgBox \"D4 \" & Err.Description: Err.Clear
    Range(\"E1\").FormatConditions.Bogus = 1
    MsgBox \"D5 \" & Err.Description: Err.Clear
    Range(\"E1\").FormatConditions(1).Frob
    MsgBox \"D6 \" & Err.Description: Err.Clear
    x = Range(\"E1\").Validation.Frob(1)
    MsgBox \"D7 \" & Err.Description: Err.Clear
    x = Range(\"E1\").FormatConditions(1).Formula2
    MsgBox \"D8 \" & Err.Description: Err.Clear",
        );
        r.unwrap();
        let expected = [
            "V0/1 0 1 1 9 1 True True   ",
            "V0/2 0 1 1 9 2 True True   ",
            "V0/3 0 1 1 9 3 True True   ",
            "V0/4 Invalid AlertStyle 0",
            "V0/5 0 1 1 9 1 True True   ",
            "V0/6 0 1 1 9 2 True True   ",
            "V0/7 0 1 1 9 3 True True   ",
            "V0/8 Invalid AlertStyle 0",
            "V0/9 0 1 1 9 1 True True   ",
            "V1/1 1 1 1 9 1 True True   ",
            "V1/2 1 2 1 9 2 True True   ",
            "V1/3 1 3 1 9 3 True True   ",
            "V1/4 Invalid AlertStyle 0",
            "V1/5 1 5 1 9 1 True True   ",
            "V1/6 1 6 1 9 2 True True   ",
            "V1/7 1 7 1 9 3 True True   ",
            "V1/8 Invalid AlertStyle 0",
            "V1/9 Invalid operator 9",
            "V2/1 2 1 1 9 1 True True   ",
            "V2/2 2 2 1 9 2 True True   ",
            "V2/3 2 3 1 9 3 True True   ",
            "V2/4 Invalid AlertStyle 0",
            "V2/5 2 5 1 9 1 True True   ",
            "V2/6 2 6 1 9 2 True True   ",
            "V2/7 2 7 1 9 3 True True   ",
            "V2/8 Invalid AlertStyle 0",
            "V2/9 Invalid operator 9",
            "V3/1 3 1 1 9 1 True True   ",
            "V3/2 3 1 1 9 2 True True   ",
            "V3/3 3 1 1 9 3 True True   ",
            "V3/4 Invalid AlertStyle 0",
            "V3/5 3 1 1 9 1 True True   ",
            "V3/6 3 1 1 9 2 True True   ",
            "V3/7 3 1 1 9 3 True True   ",
            "V3/8 Invalid AlertStyle 0",
            "V3/9 3 1 1 9 1 True True   ",
            "V4/1 4 1 1 9 1 True True   ",
            "V4/2 4 2 1 9 2 True True   ",
            "V4/3 4 3 1 9 3 True True   ",
            "V4/4 Invalid AlertStyle 0",
            "V4/5 4 5 1 9 1 True True   ",
            "V4/6 4 6 1 9 2 True True   ",
            "V4/7 4 7 1 9 3 True True   ",
            "V4/8 Invalid AlertStyle 0",
            "V4/9 Invalid operator 9",
            "V5/1 5 1 1 9 1 True True   ",
            "V5/2 5 2 1 9 2 True True   ",
            "V5/3 5 3 1 9 3 True True   ",
            "V5/4 Invalid AlertStyle 0",
            "V5/5 5 5 1 9 1 True True   ",
            "V5/6 5 6 1 9 2 True True   ",
            "V5/7 5 7 1 9 3 True True   ",
            "V5/8 Invalid AlertStyle 0",
            "V5/9 Invalid operator 9",
            "V6/1 6 1 1 9 1 True True   ",
            "V6/2 6 2 1 9 2 True True   ",
            "V6/3 6 3 1 9 3 True True   ",
            "V6/4 Invalid AlertStyle 0",
            "V6/5 6 5 1 9 1 True True   ",
            "V6/6 6 6 1 9 2 True True   ",
            "V6/7 6 7 1 9 3 True True   ",
            "V6/8 Invalid AlertStyle 0",
            "V6/9 Invalid operator 9",
            "V7/1 7 1 1 9 1 True True   ",
            "V7/2 7 1 1 9 2 True True   ",
            "V7/3 7 1 1 9 3 True True   ",
            "V7/4 Invalid AlertStyle 0",
            "V7/5 7 1 1 9 1 True True   ",
            "V7/6 7 1 1 9 2 True True   ",
            "V7/7 7 1 1 9 3 True True   ",
            "V7/8 Invalid AlertStyle 0",
            "V7/9 7 1 1 9 1 True True   ",
            "V8/1 Validation.Add: invalid Type 8",
            "V8/2 Validation.Add: invalid Type 8",
            "V8/3 Validation.Add: invalid Type 8",
            "V8/4 Validation.Add: invalid Type 8",
            "V8/5 Validation.Add: invalid Type 8",
            "V8/6 Validation.Add: invalid Type 8",
            "V8/7 Validation.Add: invalid Type 8",
            "V8/8 Validation.Add: invalid Type 8",
            "V8/9 Validation.Add: invalid Type 8",
            "S FalseFalseFalseinet3 ",
            "S2 Invalid AlertStyle 9",
            "S3 Validation property 'nope' is not implemented",
            "S4 2",
            "S5 Application-defined or object-defined error (the range already has data validation; call .Validation.Delete first)",
            "S6 Application-defined or object-defined error (the range has no data validation)",
            "F0 FormatConditions.Add Type 0 is not supported (use xlCellValue, xlExpression or xlTextString)",
            "F1 1 2 =1 =5 False FalseFalse  $C$1:$C$5",
            "FE FormatCondition.Operator: not a cell-value rule",
            "F3 FormatConditions.Add Type 3 is not supported (use xlCellValue, xlExpression or xlTextString)",
            "F4 FormatConditions.Add Type 4 is not supported (use xlCellValue, xlExpression or xlTextString)",
            "F5 FormatConditions.Add Type 5 is not supported (use xlCellValue, xlExpression or xlTextString)",
            "F6 FormatConditions.Add Type 6 is not supported (use xlCellValue, xlExpression or xlTextString)",
            "F7 FormatConditions.Add Type 7 is not supported (use xlCellValue, xlExpression or xlTextString)",
            "F8 FormatConditions.Add Type 8 is not supported (use xlCellValue, xlExpression or xlTextString)",
            "F9 Invalid TextOperator 4",
            "F10 FormatConditions.Add Type 10 is not supported (use xlCellValue, xlExpression or xlTextString)",
            "F11 FormatConditions.Add Type 11 is not supported (use xlCellValue, xlExpression or xlTextString)",
            "F12 FormatConditions.Add Type 12 is not supported (use xlCellValue, xlExpression or xlTextString)",
            "F13 FormatConditions.Add Type 13 is not supported (use xlCellValue, xlExpression or xlTextString)",
            "U 8",
            "C 4 1243 Invalid ColorScaleType 4",
            "C2 FormatConditions.adddatabar takes no arguments here",
            "M 13=7 ",
            "D 3",
            "D2 Subscript out of range",
            "D3 FormatConditions.Item takes one index",
            "D4 FormatConditions property 'bogus' is not implemented",
            "D5 ",
            "D6 ",
            "D7 Application-defined or object-defined error (the range has no data validation)",
            "D8 FormatCondition.Formula2: this rule has no second formula",
        ];
        assert_eq!(vm.take_messages(), expected);
    }
}
