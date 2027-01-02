//! The spreadsheet half of expression evaluation: cells, ranges, worksheet
//! properties and `xl*` constants. `eval_expr.rs` hands over here.

use super::*;

impl Vm {
    /// Evaluates the expressions that read a worksheet.
    pub(super) fn eval_excel_expr(&mut self, expr: &Expr) -> Result<Variant, String> {
        match expr {
            Expr::CellRead { row, col } => {
                let r = to_cell_index(self.eval_expr(row)?, "row")?;
                let c = to_cell_index(self.eval_expr(col)?, "col")?;
                // Without formulas there is nothing to settle, and no need to
                // copy the sheet's name.
                if self.0.xl.formula_cells_present && !self.0.xl.recalc_pending.is_empty() {
                    let active = self.0.active_sheet.clone();
                    self.settle_formulas_in(&active, Rect::cell(r, c))?;
                }
                Ok(self.read_cell(r, c))
            }
            Expr::RangeRead { addr } => {
                let ((r1, c1), (r2, c2)) = self
                    .resolve_range_addr(addr)
                    .ok_or_else(|| format!("RangeRead: invalid address '{}'", addr))?;
                if self.0.vba.excel_compat && (r1 == 0 || c1 == 0) {
                    return Err(format!("RangeRead: invalid address '{}'", addr));
                }
                let active = self.0.active_sheet.clone();
                self.settle_formulas_in(
                    &active,
                    Rect {
                        start_row: r1,
                        start_col: c1,
                        end_row: r2,
                        end_col: c2,
                    },
                )?;
                if r1 == r2 && c1 == c2 {
                    Ok(self.read_cell(r1, c1))
                } else {
                    self.check_array_area(r2 - r1 + 1, c2 - c1 + 1)?;
                    Ok(self.area_value(
                        &active,
                        Rect {
                            start_row: r1,
                            start_col: c1,
                            end_row: r2,
                            end_col: c2,
                        },
                    ))
                }
            }
            Expr::RangeOffsetRead {
                addr,
                row_off,
                col_off,
            } => {
                let (base_r, base_c) = parse_cell_addr(addr)
                    .ok_or_else(|| format!("RangeOffsetRead: invalid address '{}'", addr))?;
                let ro = to_f64(&self.eval_expr(row_off)?)? as i64;
                let co = to_f64(&self.eval_expr(col_off)?)? as i64;
                Ok(self.read_cell((base_r as i64 + ro) as u32, (base_c as i64 + co) as u32))
            }
            Expr::SheetCellRead { sheet, row, col } => {
                if let Expr::ObjectVarSheet(name) = sheet.as_ref()
                    && let Some(base) = self.object_variable_range(name)?
                {
                    let target = self.relative_cell_ref(&base, row, col)?;
                    return self.read_range_ref_value(&target);
                }
                let (key, display) = self.resolve_sheet_expr(sheet)?;
                self.check_strict_sheet_exists(&display, &key)?;
                let r = to_cell_index(self.eval_expr(row)?, "row")?;
                let c = to_cell_index(self.eval_expr(col)?, "col")?;
                self.settle_formulas_in(&key, Rect::cell(r, c))?;
                let value = self
                    .0
                    .xl
                    .sheets
                    .get(&key)
                    .and_then(|s| s.get(&(r, c)))
                    .map(|cell| cell.value.clone())
                    .unwrap_or(Variant::Empty);
                Ok(self.as_formatted(&key, (r, c), value))
            }
            Expr::SheetRangeRead { sheet, addr } => {
                if let Expr::ObjectVarSheet(name) = sheet.as_ref()
                    && let Some(target) = self.object_variable_address(name, addr)?
                {
                    return self.read_range_ref_value(&target);
                }
                let (key, display) = self.resolve_sheet_expr(sheet)?;
                self.check_strict_sheet_exists(&display, &key)?;
                let ((r1, c1), (r2, c2)) = parse_range_addr(addr)
                    .ok_or_else(|| format!("SheetRangeRead: invalid address '{}'", addr))?;
                self.settle_formulas_in(
                    &key,
                    Rect {
                        start_row: r1,
                        start_col: c1,
                        end_row: r2,
                        end_col: c2,
                    },
                )?;
                let cells = self.0.xl.sheets.get(&key);
                let get = |r: u32, c: u32| {
                    cells
                        .and_then(|s| s.get(&(r, c)))
                        .map(|cell| cell.value.clone())
                        .unwrap_or(Variant::Empty)
                };
                if r1 == r2 && c1 == c2 {
                    let value = get(r1, c1);
                    Ok(self.as_formatted(&key, (r1, c1), value))
                } else if let Some(limit) = self.0.max_array_elements
                    && u64::from(r2 - r1 + 1) * u64::from(c2 - c1 + 1) > limit as u64
                {
                    Err(format!(
                        "BUDGET: VBA array element limit exceeded (maximum is {limit})"
                    ))
                } else {
                    let arr = (r1..=r2)
                        .flat_map(|r| (c1..=c2).map(move |c| (r, c)))
                        .map(|(r, c)| get(r, c))
                        .collect();
                    Ok(range_value_array(r2 - r1 + 1, c2 - c1 + 1, arr))
                }
            }
            Expr::WorkbookQualifiedSheet { .. } => {
                // Only meaningful as the `sheet` field wrapped inside another
                // sheet-access node (see `resolve_sheet_expr`) — never
                // evaluated as a standalone expression by the parser.
                Err(
                    "Workbooks(...).Worksheets(...) is only valid as part of a Cells/Range access"
                        .to_string(),
                )
            }
            // Same "only meaningful wrapped inside a sheet-access node" story
            // as `WorkbookQualifiedSheet` above — `resolve_sheet_expr`
            // intercepts `ActiveSheetRef` before it ever reaches here, for
            // every use the parser actually produces (Milestone B7c item 6).
            Expr::ActiveSheetRef => Ok(Variant::Str(self.0.active_sheet.clone().into())),
            // Same "only meaningful wrapped inside a sheet-access node"
            // story as `ActiveSheetRef` above — `resolve_sheet_expr`
            // intercepts `ObjectVarSheet` before it ever reaches here, for
            // every use the parser actually produces (Phase 2C items 7/8).
            Expr::ObjectVarSheet(name) => match self.resolve_object_name(name) {
                Ok(ObjectRef::Worksheet(key)) => Ok(Variant::Str(key.into())),
                Ok(_) => Err(format!("'{}' is not a Worksheet object variable", name)),
                Err(_) => Err(format!("'{}' is not a Worksheet object variable", name)),
            },
            Expr::CellsFind {
                what,
                find_row,
                match_case,
            } => {
                let target = self.eval_expr(what)?;
                let match_case = match_case
                    .as_ref()
                    .map(|expr| self.eval_expr(expr).map(|value| is_truthy(&value)))
                    .transpose()?
                    .unwrap_or(false);
                let mut keys: Vec<(u32, u32)> = self.cells().keys().cloned().collect();
                keys.sort(); // 行優先スキャン
                for (r, c) in keys {
                    let equal = if match_case {
                        vba_eq_with_compare(&self.get_cell(r, c), &target, OptionCompare::Binary)
                    } else {
                        vba_eq_with_compare(&self.get_cell(r, c), &target, OptionCompare::Legacy)
                    };
                    if equal {
                        return Ok(Variant::Integer(if *find_row {
                            r as i64
                        } else {
                            c as i64
                        }));
                    }
                }
                Ok(Variant::Integer(0)) // not found
            }
            Expr::RowsCount => Ok(Variant::Integer(1_048_576)),
            Expr::ColsCount => Ok(Variant::Integer(16_384)),
            Expr::CellsEndProp {
                row,
                col,
                dir,
                prop,
            } => {
                let r = to_cell_index(self.eval_expr(row)?, "row")?;
                let c = to_cell_index(self.eval_expr(col)?, "col")?;
                let sheet = self.0.active_sheet.clone();
                let result = match (dir, prop) {
                    // The fast path does not know about hidden rows.
                    (XlDir::Up, XlEndProp::Row)
                        if !self.hidden_rows_on_sheet(&sheet).is_empty() =>
                    {
                        self.range_end(&sheet, r, c, -4162)?.0
                    }
                    (XlDir::Up, XlEndProp::Row) => self.last_nonempty_row(c, r),
                    // Ctrl+Down/Right: the end of the filled block, or the
                    // next filled cell, or the sheet edge
                    (XlDir::Down, XlEndProp::Row) => self.range_end(&sheet, r, c, -4121)?.0,
                    (XlDir::Left, XlEndProp::Column) => self.last_nonempty_col(r, c),
                    (XlDir::Right, XlEndProp::Column) => self.range_end(&sheet, r, c, -4161)?.1,
                    (XlDir::Up, XlEndProp::Column) | (XlDir::Down, XlEndProp::Column) => c,
                    (XlDir::Left, XlEndProp::Row) | (XlDir::Right, XlEndProp::Row) => r,
                };
                Ok(Variant::Integer(result as i64))
            }
            _ => unreachable!("not a worksheet expression"),
        }
    }

    /// The calls the parser rewrites worksheet and `Application` members to
    /// (`__...`, `wsf_...`, `app_...`). `None` when `name` is not one of them.
    pub(super) fn eval_excel_call(
        &mut self,
        name: &str,
        args: &[Expr],
    ) -> Result<Option<Variant>, String> {
        if let Some(property) = name.strip_prefix("__worksheet_") {
            let sheet = args
                .first()
                .ok_or_else(|| "Worksheet property requires a target".to_string())?;
            return self.eval_worksheet_property(sheet, property).map(Some);
        }
        if name == "__cell_address" {
            let [row, col] = args else {
                return Err("Cells(...) needs a row and a column".to_string());
            };
            let r = to_cell_index(self.eval_expr(row)?, "row")?;
            let c = to_cell_index(self.eval_expr(col)?, "col")?;
            return Ok(Some(Variant::Str(
                format!("{}{}", column_letters(c), r).into(),
            )));
        }
        if name == "__columns_address" || name == "__rows_address" {
            let [index] = args else {
                return Err("Columns(...)/Rows(...) needs one index".to_string());
            };
            let index = self.eval_expr(index)?;
            return Ok(Some(Variant::Str(match (name, &index) {
                // `Columns("B")`, `Columns("B:D")`, `Rows("2:5")`
                (_, Variant::Str(text)) if text.contains(':') => text.clone(),
                ("__columns_address", Variant::Str(text)) => format!("{text}:{text}").into(),
                ("__columns_address", other) => {
                    let col = column_letters(to_cell_index(other.clone(), "col")?);
                    format!("{col}:{col}").into()
                }
                (_, other) => {
                    let row = to_cell_index(other.clone(), "row")?;
                    format!("{row}:{row}").into()
                }
            })));
        }
        if name == "__worksheets_count" {
            return Ok(Some(Variant::Integer(self.0.xl.sheet_order.len() as i64)));
        }
        if name == "__workbooks_count" {
            return Ok(Some(Variant::Integer(self.workbooks_count())));
        }
        if name == "__active_workbook_name" {
            if let ObjectRef::HostWorkbook(index) = self.active_workbook_ref() {
                return self.host_workbook_property(index, "name").map(Some);
            }
            return Ok(Some(Variant::Str(
                self.0
                    .xl
                    .loaded_workbook_name
                    .clone()
                    .unwrap_or_default()
                    .into(),
            )));
        }
        if let Some(func) = name.strip_prefix("wsf_")
            && (!LEGACY_WSF.contains(&func)
                || self.has_whole_line_range_arg(args)?
                || self.reads_ranges(func, args)?)
        {
            return self.eval_worksheet_function(func, args, true).map(Some);
        }
        if name == "__application_calculate" {
            self.recalculate_all()?;
            return Ok(Some(Variant::Empty));
        }
        if name == "__application_run" {
            return self.application_run(args).map(Some);
        }
        if name == "__application_ontime" {
            return self.application_on_time(args).map(Some);
        }
        if name == "__app_setting" {
            let [Expr::Str(setting)] = args else {
                return Err("Application setting read needs a name".to_string());
            };
            return Ok(Some(self.app_setting(setting)));
        }
        if name == "app_inputbox" {
            return self.eval_input_box(args, true).map(Some);
        }
        if let Some(func) = name.strip_prefix("app_") {
            return self.eval_worksheet_function(func, args, false).map(Some);
        }
        if name == "__workbook_name" {
            if let Some(workbook) = args.first() {
                let requested = self.eval_expr(workbook)?;
                if !self.0.xl.host_workbooks.is_empty()
                    && let ObjectRef::HostWorkbook(index) = self.workbook_by_item(&requested)?
                {
                    return self.host_workbook_property(index, "name").map(Some);
                }
                if !self.workbook_matches(&requested) {
                    return Err(format!("Workbook '{}' not found", vba_to_str(&requested)));
                }
            }
            return Ok(Some(Variant::Str(
                self.0
                    .xl
                    .loaded_workbook_name
                    .clone()
                    .unwrap_or_default()
                    .into(),
            )));
        }
        Ok(None)
    }

    /// Built-ins that read a range or run a worksheet function. `None` when
    /// `name` is not one of them.
    pub(super) fn eval_excel_builtin(
        &mut self,
        name: &str,
        vals: &[Variant],
    ) -> Option<Result<Variant, String>> {
        if let Some(func) = name.strip_prefix("wsf_") {
            // `WorksheetFunction.X` raises where the formula would show an error.
            return Some(match eval_wsf(func, vals) {
                Ok(Variant::Error(error)) => Err(format!(
                    "Unable to get the {func} property of the WorksheetFunction class ({error})"
                )),
                other => other,
            });
        }
        // VBA's own financial functions take the worksheet ones' arguments.
        if matches!(
            name,
            "pmt" | "ipmt" | "ppmt" | "fv" | "pv" | "nper" | "sln" | "ddb" | "syd"
        ) {
            return Some(self.eval_vba_financial(name, vals));
        }
        if name != "range" {
            return None;
        }
        let Some(Variant::Str(addr)) = vals.first() else {
            return Some(Err("Range: requires a string address argument".into()));
        };
        let Some(areas) = self.resolve_multi_area_addr(addr) else {
            return Some(Err(format!("Range: invalid address '{}'", addr)));
        };
        Some(self.read_range_ref_value(&RangeRef {
            sheet: self.0.active_sheet.clone(),
            areas,
        }))
    }

    fn eval_vba_financial(&mut self, name: &str, vals: &[Variant]) -> Result<Variant, String> {
        let mut args = Vec::with_capacity(vals.len());
        for value in vals {
            let number = coerce_vba_numeric(value, self.0.vba.formula_locale)?;
            if !number.is_finite() {
                return Err("Invalid procedure call or argument".into());
            }
            args.push(number.to_string());
        }
        let text = format!("={}({})", name.to_uppercase(), args.join(","));
        let sheet = self.0.active_sheet.clone();
        match self.eval_formula_text_on(&sheet, &text)? {
            Variant::Error(_) => Err("Invalid procedure call or argument".into()),
            Variant::Integer(n) => Ok(Variant::Float(n as f64)),
            other => Ok(other),
        }
    }

    /// `.member` inside `With` on a range, a format group or a worksheet.
    pub(super) fn excel_with_member(
        &mut self,
        value: WithValue,
        fields: &[String],
    ) -> Result<Variant, String> {
        match value {
            WithValue::Range(r) => {
                let path = fields.join(".");
                if fields.first().map(String::as_str) == Some("value") {
                    self.read_range_ref_value(&r)
                } else if FORMAT_PROPERTIES.contains(&path.as_str()) {
                    self.range_format_read(&r, &path)
                } else {
                    Ok(Variant::Empty)
                }
            }
            WithValue::Format(r, group) => {
                let path = format!("{}.{}", group, fields.join("."));
                self.range_format_read(&r, &path)
            }
            WithValue::Sheet(key) => {
                match fields {
                    [lists, count] if lists == "listobjects" && count == "count" => {
                        self.eval_worksheet_property(&Vm::sheet_key_expr(&key), "listobjects_count")
                    }
                    // `.Rows.Count` / `.Columns.Count` inside `With ws`.
                    [lines, count]
                        if count == "count" && (lines == "rows" || lines == "columns") =>
                    {
                        Ok(Variant::Integer(if lines == "rows" {
                            MAX_WORKSHEET_ROW as i64
                        } else {
                            MAX_WORKSHEET_COLUMN as i64
                        }))
                    }
                    [property] => {
                        self.object_member_value(ObjectRef::Worksheet(key), property, &[])
                    }
                    _ => Err(format!(
                        "Worksheet property '{}' is not implemented",
                        fields.join(".")
                    )),
                }
            }
            _ => Ok(Variant::Empty),
        }
    }
}

/// The value of an `xl*` constant.
pub(super) fn excel_constant(name: &str) -> Option<Variant> {
    Some(match name {
        // Calculation mode
        "xlcalculationmanual" => Variant::Integer(-4135),
        "xlcalculationautomatic" => Variant::Integer(-4105),
        "xlcalculationsemiautomatic" => Variant::Integer(2),
        // Range.SpecialCells cell types
        "xlcelltypeallformatconditions" => Variant::Integer(-4172),
        "xlcelltypesameformatconditions" => Variant::Integer(-4173),
        "xlcelltypeallvalidation" => Variant::Integer(-4174),
        "xlcelltypesamevalidation" => Variant::Integer(-4175),
        "xlcelltypecomments" => Variant::Integer(-4144),
        "xlcelltypeformulas" => Variant::Integer(-4123),
        "xlcelltypeconstants" => Variant::Integer(2),
        "xlcelltypeblanks" => Variant::Integer(4),
        "xlcelltypelastcell" => Variant::Integer(11),
        "xlcelltypevisible" => Variant::Integer(12),
        // XlSpecialCellsValue bit flags
        "xlnumbers" => Variant::Integer(1),
        "xltextvalues" => Variant::Integer(2),
        "xllogical" => Variant::Integer(4),
        "xlerrors" => Variant::Integer(16),
        // Worksheet visibility
        "xlsheetvisible" => Variant::Integer(-1),
        "xlsheethidden" => Variant::Integer(0),
        "xlsheetveryhidden" => Variant::Integer(2),
        // Range.Find settings
        "xlwhole" => Variant::Integer(1),
        "xlpart" => Variant::Integer(2),
        "xlbyrows" => Variant::Integer(1),
        "xlbycolumns" => Variant::Integer(2),
        "xlnext" => Variant::Integer(1),
        "xlprevious" => Variant::Integer(2),
        "xlvalues" => Variant::Integer(-4163),
        "xlformulas" => Variant::Integer(-4123),
        // Direction
        "xlup" => Variant::Integer(-4162),
        "xldown" => Variant::Integer(-4121),
        "xltoleft" => Variant::Integer(-4159),
        "xltoright" => Variant::Integer(-4161),
        "xlshiftup" => Variant::Integer(-4162),
        "xlshiftdown" => Variant::Integer(-4121),
        "xlshifttoleft" => Variant::Integer(-4159),
        "xlshifttoright" => Variant::Integer(-4161),
        // Validation.Add
        "xlvalidateinputonly" => Variant::Integer(0),
        "xlvalidatewholenumber" => Variant::Integer(1),
        "xlvalidatedecimal" => Variant::Integer(2),
        "xlvalidatelist" => Variant::Integer(3),
        "xlvalidatedate" => Variant::Integer(4),
        "xlvalidatetime" => Variant::Integer(5),
        "xlvalidatetextlength" => Variant::Integer(6),
        "xlvalidatecustom" => Variant::Integer(7),
        "xlvalidalertstop" => Variant::Integer(1),
        "xlvalidalertwarning" => Variant::Integer(2),
        "xlvalidalertinformation" => Variant::Integer(3),
        // Comparison operators (Validation, FormatConditions)
        "xlbetween" => Variant::Integer(1),
        "xlnotbetween" => Variant::Integer(2),
        "xlequal" => Variant::Integer(3),
        "xlnotequal" => Variant::Integer(4),
        "xlgreater" => Variant::Integer(5),
        "xlless" => Variant::Integer(6),
        "xlgreaterequal" => Variant::Integer(7),
        "xllessequal" => Variant::Integer(8),
        // FormatConditions
        "xlcellvalue" => Variant::Integer(1),
        "xlexpression" => Variant::Integer(2),
        "xltextstring" => Variant::Integer(9),
        "xlcontains" => Variant::Integer(0),
        "xldoesnotcontain" => Variant::Integer(1),
        "xlbeginswith" => Variant::Integer(2),
        "xlendswith" => Variant::Integer(3),
        "xlduplicate" => Variant::Integer(1),
        "xlunique" => Variant::Integer(2),
        "xltop10top" => Variant::Integer(1),
        "xltop10bottom" => Variant::Integer(0),
        "xlaboveaverage" => Variant::Integer(0),
        "xlbelowaverage" => Variant::Integer(1),
        // ListObjects.Add source type and header flag
        "xlsrcrange" => Variant::Integer(1),
        "xlsrcexternal" => Variant::Integer(0),
        // Cursor
        "xlwait" => Variant::Integer(2),
        "xldefault" => Variant::Integer(1),
        "xlibeam" => Variant::Integer(3),
        "xlnorthwestarrow" => Variant::Integer(4),
        // CVErr codes
        "xlerrnull" => Variant::Integer(2000),
        "xlerrdiv0" => Variant::Integer(2007),
        "xlerrvalue" => Variant::Integer(2015),
        "xlerrref" => Variant::Integer(2023),
        "xlerrname" => Variant::Integer(2029),
        "xlerrnum" => Variant::Integer(2036),
        "xlerrna" => Variant::Integer(2042),
        // Alignment, fills, underline
        "xlgeneral" => Variant::Integer(1),
        "xlleft" => Variant::Integer(-4131),
        "xlcenter" => Variant::Integer(-4108),
        "xlright" => Variant::Integer(-4152),
        "xlfill" => Variant::Integer(5),
        "xljustify" => Variant::Integer(-4130),
        "xlcenteracrossselection" => Variant::Integer(7),
        "xldistributed" => Variant::Integer(-4117),
        "xltop" => Variant::Integer(-4160),
        "xlbottom" => Variant::Integer(-4107),
        "xlnone" => Variant::Integer(-4142),
        "xlautomatic" => Variant::Integer(-4105),
        "xlunderlinestylesingle" => Variant::Integer(2),
        "xlunderlinestyledouble" => Variant::Integer(-4119),
        "xlunderlinestylenone" => Variant::Integer(-4142),
        // Sort, filter and paste arguments
        "xlascending" | "xltoptobottom" | "xlyes" | "xland" => Variant::Integer(1),
        "xldescending" | "xllefttoright" | "xlno" | "xlor" => Variant::Integer(2),
        "xlguess" | "xlsortonvalues" | "xlsortnormal" => Variant::Integer(0),
        "xlsortcolumns"
        | "xlsorttextasnumbers"
        | "xlsortoncellcolor"
        | "xlpinyin"
        | "xlsortvalues" => Variant::Integer(1),
        "xlsortrows" | "xlsortonfontcolor" | "xlstroke" | "xlsortlabels" => Variant::Integer(2),
        "xlsortonicon" => Variant::Integer(3),
        "xltop10items" => Variant::Integer(3),
        "xlbottom10items" => Variant::Integer(4),
        "xltop10percent" => Variant::Integer(5),
        "xlbottom10percent" => Variant::Integer(6),
        "xlfiltervalues" => Variant::Integer(7),
        "xlfiltercellcolor" => Variant::Integer(8),
        "xlfilterfontcolor" => Variant::Integer(9),
        "xlfiltericon" => Variant::Integer(10),
        "xlfilterdynamic" => Variant::Integer(11),
        "xlfilterinplace" => Variant::Integer(1),
        "xlfiltercopy" => Variant::Integer(2),
        "xlfilteraboveaverage" => Variant::Integer(33),
        "xlfilterbelowaverage" => Variant::Integer(34),
        "xlpasteall" => Variant::Integer(-4104),
        "xlpastevalues" => Variant::Integer(-4163),
        "xlpasteformulas" => Variant::Integer(-4123),
        "xlpasteformats" => Variant::Integer(-4122),
        "xlpastecolumnwidths" => Variant::Integer(8),
        "xlpasteformulasandnumberformats" => Variant::Integer(11),
        "xlpastevaluesandnumberformats" => Variant::Integer(12),
        "xlpastespecialoperationnone" => Variant::Integer(-4142),
        "xlpastespecialoperationadd" => Variant::Integer(2),
        "xlpastespecialoperationsubtract" => Variant::Integer(3),
        "xlpastespecialoperationmultiply" => Variant::Integer(4),
        "xlpastespecialoperationdivide" => Variant::Integer(5),
        // Borders
        "xledgeleft" => Variant::Integer(7),
        "xledgetop" => Variant::Integer(8),
        "xledgebottom" => Variant::Integer(9),
        "xledgeright" => Variant::Integer(10),
        "xlinsidevertical" => Variant::Integer(11),
        "xlinsidehorizontal" => Variant::Integer(12),
        "xlhairline" => Variant::Integer(1),
        "xlthin" => Variant::Integer(2),
        "xlmedium" => Variant::Integer(-4138),
        "xlthick" => Variant::Integer(4),
        "xlcontinuous" => Variant::Integer(1),
        "xldash" => Variant::Integer(-4115),
        "xldot" => Variant::Integer(-4118),
        "xldouble" => Variant::Integer(-4119),
        "xllinestylenone" => Variant::Integer(-4142),
        // Reference style, file formats, page orientation
        "xla1" | "xlportrait" => Variant::Integer(1),
        "xlr1c1" => Variant::Integer(-4150),
        "xlcsv" => Variant::Integer(6),
        "xlopenxmlworkbook" => Variant::Integer(51),
        "xlopenxmlworkbookmacroenabled" => Variant::Integer(52),
        "xllandscape" => Variant::Integer(2),
        // PageSetup.PaperSize / .Order
        "xlpaperletter" => Variant::Integer(1),
        "xlpaperlegal" => Variant::Integer(5),
        "xlpapera3" => Variant::Integer(8),
        "xlpapera4" => Variant::Integer(9),
        "xlpapera5" => Variant::Integer(11),
        "xlpaperb4" => Variant::Integer(12),
        "xlpaperb5" => Variant::Integer(13),
        "xldownthenover" => Variant::Integer(1),
        "xloverthendown" => Variant::Integer(2),
        _ => return None,
    })
}
