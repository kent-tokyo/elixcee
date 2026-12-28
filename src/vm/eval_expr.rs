//! Expression evaluation.

use super::*;

impl Vm {
    pub fn eval_expr(&mut self, expr: &Expr) -> Result<Variant, String> {
        // Literals, locals and operators are handled here, in a small stack
        // frame; everything else is in `eval_other_expr`.
        match expr {
            Expr::Integer(n) => Ok(Variant::Integer(*n)),
            Expr::Float(f) => Ok(Variant::Float(*f)),
            Expr::Var(name) => match self.variables.get(name) {
                Some(v) => Ok(v.clone()),
                None => self.eval_other_expr(expr),
            },
            Expr::BinOp { op, lhs, rhs } => {
                let l = self.eval_expr(lhs)?;
                let r = self.eval_expr(rhs)?;
                // `&` (and `+` on two strings) refuses before concatenating.
                if let (Variant::Str(a), Variant::Str(b)) = (&l, &r)
                    && matches!(op, VbaBinOp::Concat | VbaBinOp::Add)
                {
                    self.check_string_len(a.len().saturating_add(b.len()))?;
                }
                eval_binop_with_compare(op, l, r, self.vba.option_compare)
            }
            _ => self.eval_other_expr(expr),
        }
    }

    #[inline(never)]
    fn eval_other_expr(&mut self, expr: &Expr) -> Result<Variant, String> {
        match expr {
            Expr::Integer(n) => Ok(Variant::Integer(*n)),
            Expr::Float(f) => Ok(Variant::Float(*f)),
            Expr::Str(s) => Ok(Variant::Str(s.clone().into())),
            Expr::Bool(b) => Ok(Variant::Boolean(*b)),
            Expr::ErrNumber => Ok(Variant::Integer(self.vba.err_number)),
            Expr::ErrDescription => Ok(Variant::Str(self.vba.err_description.clone().into())),
            Expr::ErrSource => Ok(Variant::Str(self.vba.err_source.clone().into())),
            Expr::ErrHelpFile => Ok(Variant::Str(self.vba.err_help_file.clone().into())),
            Expr::ErrHelpContext => Ok(Variant::Integer(self.vba.err_help_context)),
            Expr::Var(name) => {
                if let Some(v) = self.variables.get(name) {
                    return Ok(v.clone());
                }
                if let Some(key) = self.module_variable_key(name)
                    && let Some(v) = self.vba.module_variables.get(&key)
                {
                    return Ok(v.clone());
                }
                if let Some(v) = self
                    .vba
                    .module_constants
                    .get(&(
                        self.vba
                            .current_module_scope
                            .as_deref()
                            .map(str::to_lowercase),
                        name.clone(),
                    ))
                    .or_else(|| self.vba.module_constants.get(&(None, name.clone())))
                {
                    return Ok(v.clone());
                }
                if let Some(ObjectRef::Range(range)) = self.object_variable_ref(name).as_ref() {
                    return self.read_range_ref_value(range);
                }
                if let Some(id) = self.current_class_instance_id()
                    && self.class_declares_field(id, name)
                {
                    return Ok(self.class_field(id, name).unwrap_or(Variant::Empty));
                }
                if let Some(value) = self.host_constant(name) {
                    return Ok(value);
                }
                // Excel built-in constants
                Ok(match name.as_str() {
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
                    // VB string constants
                    "vbcrlf" => Variant::Str("\r\n".into()),
                    "vblf" => Variant::Str("\n".into()),
                    "vbcr" => Variant::Str("\r".into()),
                    "vbtab" => Variant::Str("\t".into()),
                    "vbnullstring" => Variant::Str(String::new().into()),
                    "vbnullchar" => Variant::Str("\0".into()),
                    // Compare modes
                    "vbbinarycompare" => Variant::Integer(0),
                    "vbtextcompare" => Variant::Integer(1),
                    "vbdatabasecompare" => Variant::Integer(2),
                    // StrConv
                    "vbuppercase" => Variant::Integer(1),
                    "vblowercase" => Variant::Integer(2),
                    "vbpropercase" => Variant::Integer(3),
                    "vbwide" => Variant::Integer(4),
                    "vbnarrow" => Variant::Integer(8),
                    "vbkatakana" => Variant::Integer(16),
                    "vbhiragana" => Variant::Integer(32),
                    "vbunicode" => Variant::Integer(64),
                    "vbfromunicode" => Variant::Integer(128),
                    // Days of the week
                    "vbusesystemdayofweek" => Variant::Integer(0),
                    "vbsunday" => Variant::Integer(1),
                    "vbmonday" => Variant::Integer(2),
                    "vbtuesday" => Variant::Integer(3),
                    "vbwednesday" => Variant::Integer(4),
                    "vbthursday" => Variant::Integer(5),
                    "vbfriday" => Variant::Integer(6),
                    "vbsaturday" => Variant::Integer(7),
                    // CVErr codes
                    "xlerrnull" => Variant::Integer(2000),
                    "xlerrdiv0" => Variant::Integer(2007),
                    "xlerrvalue" => Variant::Integer(2015),
                    "xlerrref" => Variant::Integer(2023),
                    "xlerrname" => Variant::Integer(2029),
                    "xlerrnum" => Variant::Integer(2036),
                    "xlerrna" => Variant::Integer(2042),
                    // VB boolean constants (in addition to True/False literals)
                    // Dir/GetAttr file attributes
                    "vbnormal" => Variant::Integer(0),
                    "vbreadonly" => Variant::Integer(1),
                    "vbhidden" => Variant::Integer(2),
                    "vbsystem" => Variant::Integer(4),
                    "vbvolume" => Variant::Integer(8),
                    "vbdirectory" => Variant::Integer(16),
                    "vbarchive" => Variant::Integer(32),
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
                    "xlsortrows" | "xlsortonfontcolor" | "xlstroke" | "xlsortlabels" => {
                        Variant::Integer(2)
                    }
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
                    // Color constants (BGR, as in VBA)
                    "vbblack" => Variant::Integer(0),
                    "vbred" => Variant::Integer(255),
                    "vbgreen" => Variant::Integer(65280),
                    "vbyellow" => Variant::Integer(65535),
                    "vbblue" => Variant::Integer(16711680),
                    "vbmagenta" => Variant::Integer(16711935),
                    "vbcyan" => Variant::Integer(16776960),
                    "vbwhite" => Variant::Integer(16777215),
                    "vbtrue" => Variant::Boolean(true),
                    "vbfalse" => Variant::Boolean(false),
                    // VB MsgBox return values
                    "vbok" => Variant::Integer(1),
                    "vbcancel" => Variant::Integer(2),
                    "vbyes" => Variant::Integer(6),
                    "vbno" => Variant::Integer(7),
                    "vbabort" => Variant::Integer(3),
                    "vbretry" => Variant::Integer(4),
                    "vbignore" => Variant::Integer(5),
                    // VB MsgBox buttons and icons
                    "vbokonly" | "vbdefaultbutton1" | "vbapplicationmodal" => Variant::Integer(0),
                    "vbokcancel" => Variant::Integer(1),
                    "vbabortretryignore" => Variant::Integer(2),
                    "vbyesnocancel" => Variant::Integer(3),
                    "vbyesno" => Variant::Integer(4),
                    "vbretrycancel" => Variant::Integer(5),
                    "vbcritical" => Variant::Integer(16),
                    "vbquestion" => Variant::Integer(32),
                    "vbexclamation" => Variant::Integer(48),
                    "vbinformation" => Variant::Integer(64),
                    "vbdefaultbutton2" => Variant::Integer(256),
                    "vbdefaultbutton3" => Variant::Integer(512),
                    "vbsystemmodal" => Variant::Integer(4096),
                    // `Null` is its own value, not Empty: "no valid data"
                    // versus "uninitialized". Folding the two together (as
                    // this line used to) made every documented Null rule
                    // unobservable. `Nothing` stays Empty — it's the null
                    // *object* reference, and object state lives in
                    // `object_variables`, not in a `Variant` (see
                    // `Expr::IsNothing`).
                    "null" => return Ok(Variant::Null),
                    "empty" | "nothing" => return Ok(Variant::Empty),
                    // Real VBA allows omitting `()` on these three zero-arg
                    // functions (`Date`, not just `Date()`) — every other
                    // `eval_vba_func` entry needs at least one argument, so
                    // this doesn't generalize to "any unrecognized bare
                    // identifier might be a function call" (that would risk
                    // masking a genuine variable-name typo as a function
                    // call instead of the clearer "Undefined variable").
                    "date" | "now" | "time" | "timer" | "dir" | "rnd" | "freefile" => {
                        return self.eval_vba_func(name, &[]);
                    }
                    _ => return Err(format!("Undefined variable: '{}'", name)),
                })
            }
            Expr::NamedArg { name, .. } => Err(format!(
                "named argument '{}' is only valid in a procedure call",
                name
            )),
            Expr::OmittedArg => Err("omitted argument is only valid in a procedure call".into()),
            Expr::UnaryMinus(inner) => match self.eval_expr(inner)? {
                Variant::Integer(n) => Ok(Variant::Integer(-n)),
                Variant::Float(f) => Ok(Variant::Float(-f)),
                Variant::Currency(value) => value
                    .checked_neg()
                    .map(Variant::Currency)
                    .ok_or_else(|| "Overflow".to_string()),
                // Same documented rule as binary `-`: "If one or both
                // expressions are Null expressions, result is Null."
                Variant::Null => Ok(Variant::Null),
                other => Err(format!("Unary minus on non-numeric: {}", other)),
            },
            Expr::UnaryNot(inner) => {
                // Mirrors And/Or/Xor's own logical-vs-bitwise split (see
                // `eval_binop`): a genuine Boolean gets logical negation: a
                // numeric operand gets a real bitwise complement (`Not 5` is
                // `-6`, not `False`) — VBA's own distinction, not a
                // truthy/falsy coercion.
                let v = self.eval_expr(inner)?;
                match v {
                    Variant::Boolean(b) => Ok(Variant::Boolean(!b)),
                    // Documented on the Not operator page: `Not Null` is
                    // Null — the third row of its own truth table.
                    Variant::Null => Ok(Variant::Null),
                    other => Ok(Variant::Integer(!to_i64_bitwise(&other)?)),
                }
            }
            Expr::BinOp { .. } => unreachable!("handled by eval_expr"),
            Expr::CellRead { row, col } => {
                let r = to_cell_index(self.eval_expr(row)?, "row")?;
                let c = to_cell_index(self.eval_expr(col)?, "col")?;
                // Without formulas there is nothing to settle, and no need to
                // copy the sheet's name.
                if self.xl.formula_cells_present && !self.xl.recalc_pending.is_empty() {
                    let active = self.active_sheet.clone();
                    self.settle_formulas_in(&active, Rect::cell(r, c))?;
                }
                Ok(self.get_cell(r, c))
            }
            Expr::ObjectRead {
                object,
                member,
                args,
            } => self.eval_object_read(object, member, args),
            Expr::WithRangeAddrs { addrs, expr } => {
                let values = self.eval_range_addrs(addrs)?;
                let mut expr = expr.as_ref().clone();
                expr.fill_range_addrs(&values);
                self.eval_expr(&expr)
            }
            Expr::FuncCall { name, args } => {
                // A host collection's default member: `shapes(1)`.
                if self.vba.host.is_some()
                    && !self.vba.user_funcs.contains_key(name)
                    && let Some(id) = self.host_variable(name)
                {
                    return self.host_value(id, "item", args);
                }
                if let Some(property) = name.strip_prefix("__worksheet_") {
                    let sheet = args
                        .first()
                        .ok_or_else(|| "Worksheet property requires a target".to_string())?;
                    return self.eval_worksheet_property(sheet, property);
                }
                if name == "__cell_address" {
                    let [row, col] = args.as_slice() else {
                        return Err("Cells(...) needs a row and a column".to_string());
                    };
                    let r = to_cell_index(self.eval_expr(row)?, "row")?;
                    let c = to_cell_index(self.eval_expr(col)?, "col")?;
                    return Ok(Variant::Str(format!("{}{}", column_letters(c), r).into()));
                }
                if name == "__columns_address" || name == "__rows_address" {
                    let [index] = args.as_slice() else {
                        return Err("Columns(...)/Rows(...) needs one index".to_string());
                    };
                    let index = self.eval_expr(index)?;
                    return Ok(Variant::Str(match (name.as_str(), &index) {
                        // `Columns("B")`, `Columns("B:D")`, `Rows("2:5")`
                        (_, Variant::Str(text)) if text.contains(':') => text.clone(),
                        ("__columns_address", Variant::Str(text)) => {
                            format!("{text}:{text}").into()
                        }
                        ("__columns_address", other) => {
                            let col = column_letters(to_cell_index(other.clone(), "col")?);
                            format!("{col}:{col}").into()
                        }
                        (_, other) => {
                            let row = to_cell_index(other.clone(), "row")?;
                            format!("{row}:{row}").into()
                        }
                    }));
                }
                if name == "__worksheets_count" {
                    return Ok(Variant::Integer(self.xl.sheet_order.len() as i64));
                }
                if name == "__workbooks_count" {
                    return Ok(Variant::Integer(self.workbooks_count()));
                }
                if name == "__active_workbook_name" {
                    if let ObjectRef::HostWorkbook(index) = self.active_workbook_ref() {
                        return self.host_workbook_property(index, "name");
                    }
                    return Ok(Variant::Str(
                        self.xl
                            .loaded_workbook_name
                            .clone()
                            .unwrap_or_default()
                            .into(),
                    ));
                }
                if let Some(func) = name.strip_prefix("wsf_")
                    && (!LEGACY_WSF.contains(&func)
                        || self.has_whole_line_range_arg(args)?
                        || self.reads_ranges(func, args)?)
                {
                    return self.eval_worksheet_function(func, args, true);
                }
                if name == "__is_nothing" {
                    let [object] = args.as_slice() else {
                        return Err("Is Nothing needs one object".to_string());
                    };
                    return Ok(Variant::Boolean(matches!(
                        self.expr_to_object(object)?,
                        ObjectRef::Nothing
                    )));
                }
                if name == "__is_same" {
                    let [lhs, rhs] = args.as_slice() else {
                        return Err("Is needs two objects".to_string());
                    };
                    let lhs = self.expr_to_object(lhs)?;
                    let rhs = self.expr_to_object(rhs)?;
                    return Ok(Variant::Boolean(lhs == rhs));
                }
                if name == "__application_calculate" {
                    self.recalculate_all()?;
                    return Ok(Variant::Empty);
                }
                if name == "__application_run" {
                    return self.application_run(args);
                }
                if name == "__application_ontime" {
                    return self.application_on_time(args);
                }
                if name == "app_inputbox" {
                    return self.eval_input_box(args, true);
                }
                if let Some(func) = name.strip_prefix("app_") {
                    return self.eval_worksheet_function(func, args, false);
                }
                if name == "__workbook_name" {
                    if let Some(workbook) = args.first() {
                        let requested = self.eval_expr(workbook)?;
                        if !self.xl.host_workbooks.is_empty()
                            && let ObjectRef::HostWorkbook(index) =
                                self.workbook_by_item(&requested)?
                        {
                            return self.host_workbook_property(index, "name");
                        }
                        if !self.workbook_matches(&requested) {
                            return Err(format!("Workbook '{}' not found", vba_to_str(&requested)));
                        }
                    }
                    return Ok(Variant::Str(
                        self.xl
                            .loaded_workbook_name
                            .clone()
                            .unwrap_or_default()
                            .into(),
                    ));
                }
                // Looked up once: each lookup hashes the name several times.
                let object = self.object_variable_ref(name.as_str());
                if let Some(ObjectRef::Range(range)) = &object {
                    let item = self.range_default_item(range, args)?;
                    return self.read_range_ref_value(&item);
                }
                // Collection's default member: `items(1)` is the same as
                // `items.Item(1)`. Object variables take precedence over a
                // same-named user Function or scalar array.
                if let Some(ObjectRef::Collection(id)) = object {
                    if args.len() != 1 {
                        return Err(format!(
                            "Collection '{}' Item requires exactly one index or key",
                            name
                        ));
                    }
                    let index = self.eval_expr(&args[0])?;
                    return self.collection_scalar_value(id, &index);
                }
                if let Some(ObjectRef::Dictionary(id)) = object {
                    if args.len() != 1 {
                        return Err(format!(
                            "Dictionary '{}' Item requires exactly one key",
                            name
                        ));
                    }
                    let key = self.eval_expr(&args[0])?;
                    return self.dictionary_scalar_value(id, &key);
                }
                if let Some(id) = self.current_class_instance_id()
                    && self
                        .vba
                        .class_instances
                        .get(&id)
                        .and_then(|instance| self.vba.class_defs.get(&instance.class_name))
                        .is_some_and(|definition| definition.functions.contains_key(name))
                {
                    return self.call_class_func_expr(id, name, args, None);
                }
                // User-defined functions take priority over built-ins
                if let Some(func) = self.vba.user_funcs.get(name).cloned() {
                    return self.call_func_def_exprs(&func, args);
                }
                // Array subscript access on a plain (Range-value-read /
                // formula-array-result / record-array) `Variant::Array` —
                // always 0-based, unchanged from before this round (a real
                // `Dim`-declared array is `Variant::VbaArray`, below).
                if matches!(self.variables.get(name.as_str()), Some(Variant::Array(_))) {
                    let vba_idx = to_f64(
                        &self.eval_expr(
                            args.first()
                                .ok_or_else(|| format!("Array '{}' requires index", name))?,
                        )?,
                    )? as i64;
                    let lower = 0;
                    let internal = vba_idx - lower;
                    let (found, len) = match self.variables.get(name.as_str()) {
                        Some(Variant::Array(arr)) => {
                            let v = if internal >= 0 {
                                arr.get(internal as usize).cloned()
                            } else {
                                None
                            };
                            (v, arr.len())
                        }
                        _ => return Err(format!("'{}' is not an array", name)),
                    };
                    return match found {
                        Some(v) => Ok(v),
                        None => Err(self.array_oob_error(name, vba_idx, lower, len)),
                    };
                }
                // Array subscript access on a real (possibly multi-dim)
                // VBA-declared array: arr(i, j, ...).
                if matches!(
                    self.variables.get(name.as_str()),
                    Some(Variant::VbaArray(_))
                ) {
                    let idx = self.eval_array_indices(args)?;
                    let bounds = match self.variables.get(name.as_str()) {
                        Some(Variant::VbaArray(arr)) => arr.bounds.clone(),
                        _ => return Err(format!("'{}' is not an array", name)),
                    };
                    return match VbaArray::linear_index_for(&bounds, &idx) {
                        Ok(i) => match self.variables.get(name.as_str()) {
                            Some(Variant::VbaArray(arr)) => Ok(arr.elements[i].clone()),
                            _ => Err(format!("'{}' is not an array", name)),
                        },
                        Err(_) => Err(self.vba_array_oob_error_for(name, &idx, &bounds)),
                    };
                }
                if let Some(key) = self.module_variable_key(name) {
                    let idx = self.eval_array_indices(args)?;
                    let bounds = match self.vba.module_variables.get(&key) {
                        Some(Variant::VbaArray(arr)) => arr.bounds.clone(),
                        _ => return Err(format!("'{}' is not an array", name)),
                    };
                    return match VbaArray::linear_index_for(&bounds, &idx) {
                        Ok(i) => match self.vba.module_variables.get(&key) {
                            Some(Variant::VbaArray(arr)) => Ok(arr.elements[i].clone()),
                            _ => Err(format!("'{}' is not an array", name)),
                        },
                        Err(_) => Err(self.vba_array_oob_error_for(name, &idx, &bounds)),
                    };
                }
                self.eval_vba_func(name, args)
            }
            Expr::RangeRead { addr } => {
                let ((r1, c1), (r2, c2)) = self
                    .resolve_range_addr(addr)
                    .ok_or_else(|| format!("RangeRead: invalid address '{}'", addr))?;
                let active = self.active_sheet.clone();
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
                    Ok(self.get_cell(r1, c1))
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
                Ok(self.get_cell((base_r as i64 + ro) as u32, (base_c as i64 + co) as u32))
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
                Ok(self
                    .xl
                    .sheets
                    .get(&key)
                    .and_then(|s| s.get(&(r, c)))
                    .map(|cell| cell.value.clone())
                    .unwrap_or(Variant::Empty))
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
                let cells = self.xl.sheets.get(&key);
                let get = |r: u32, c: u32| {
                    cells
                        .and_then(|s| s.get(&(r, c)))
                        .map(|cell| cell.value.clone())
                        .unwrap_or(Variant::Empty)
                };
                if r1 == r2 && c1 == c2 {
                    Ok(get(r1, c1))
                } else if let Some(limit) = self.max_array_elements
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
            Expr::ActiveSheetRef => Ok(Variant::Str(self.active_sheet.clone().into())),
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
                let sheet = self.active_sheet.clone();
                let result = match (dir, prop) {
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
            // A bare `.member` read — e.g. the right-hand side of
            // `.Value = .Value + 1`. Resolved against the innermost active
            // With target, at whatever depth in the AST it appears.
            Expr::WithDot(fields) => match self.current_with()? {
                WithValue::Object(reference) => match host_object::host_id(&reference) {
                    Some(id) => self.host_path_value(id, fields),
                    None => self.object_member_value(reference, &fields.join("."), &[]),
                },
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
                WithValue::Record(var) => {
                    let mut cur = self.variables.get(&var).cloned().unwrap_or(Variant::Empty);
                    for f in fields {
                        cur = match cur {
                            Variant::Record(m) => m.get(f).cloned().unwrap_or(Variant::Empty),
                            _ => Variant::Empty,
                        };
                    }
                    Ok(cur)
                }
                WithValue::Collection(id) => {
                    if fields.as_slice() == ["count"] {
                        let len = self
                            .vba
                            .collections
                            .get(&id)
                            .ok_or_else(|| OBJECT_NOT_SET.to_string())?
                            .items
                            .len();
                        Ok(Variant::Integer(len as i64))
                    } else {
                        Ok(Variant::Empty)
                    }
                }
                WithValue::Dictionary(id) => {
                    if fields.as_slice() == ["count"] {
                        let len = self
                            .vba
                            .dictionaries
                            .get(&id)
                            .ok_or_else(|| OBJECT_NOT_SET.to_string())?
                            .entries
                            .len();
                        Ok(Variant::Integer(len as i64))
                    } else {
                        Ok(Variant::Empty)
                    }
                }
                WithValue::Class(id, static_type) => {
                    let field = fields
                        .first()
                        .ok_or_else(|| "Class member name is empty".to_string())?;
                    if self
                        .class_property_for(id, field, PropertyKind::Get, static_type.as_deref())
                        .is_ok()
                    {
                        return self.call_property_get_scalar(
                            id,
                            field,
                            &[],
                            static_type.as_deref(),
                        );
                    }
                    let field_def = self
                        .class_field_def(id, field)
                        .cloned()
                        .ok_or_else(|| format!("Class member '{}' not found", field))?;
                    self.enforce_access(id, field, field_def.access)?;
                    self.class_field(id, field)
                        .ok_or_else(|| format!("Class member '{}' not found", field))
                }
                // Worksheet/unmodeled property reads aren't modeled — the
                // same `Empty` an unmodeled `<var>.<field>` read already
                // gives, rather than a new error condition.
                WithValue::Sheet(key) => {
                    match fields.as_slice() {
                        [lists, count] if lists == "listobjects" && count == "count" => self
                            .eval_worksheet_property(
                                &Vm::sheet_key_expr(&key),
                                "listobjects_count",
                            ),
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
                WithValue::Unmodeled => Ok(Variant::Empty),
            },
            Expr::IsNothing(name) => {
                // True for a declared-but-unset object variable and for one
                // explicitly `Set` to Nothing — real VBA can't tell those
                // apart either. A name absent from `object_variables`
                // entirely is reported as Nothing too: in real VBA a
                // non-object operand here is a compile-time type error, and
                // "no live object reference" is the closest true answer
                // elixcee can give without inventing a type error the rest
                // of the VM has no way to raise.
                let value = self.object_variable_ref(name).or_else(|| {
                    self.current_class_instance_id()
                        .and_then(|id| self.class_object_field(id, name))
                });
                Ok(Variant::Boolean(!matches!(
                    value,
                    Some(ObjectRef::Range(_))
                        | Some(ObjectRef::Collection(_))
                        | Some(ObjectRef::Dictionary(_))
                        | Some(ObjectRef::Class(_))
                        | Some(ObjectRef::Worksheet(_))
                        | Some(ObjectRef::Workbook)
                )))
            }
            Expr::CollectionItem { target, index } => {
                if let CollectionTarget::Variable(name) = target
                    && let Some(id) = self.host_variable(name)
                {
                    return self.host_value(id, "item", std::slice::from_ref(index.as_ref()));
                }
                if let Some(range) = self.collection_target_range_ref(target)? {
                    let item =
                        self.range_default_item(&range, std::slice::from_ref(index.as_ref()))?;
                    return self.read_range_ref_value(&item);
                }
                if let Some(id) = self.collection_target_class_id(target)? {
                    let static_type = self.collection_target_static_type(target);
                    return self.call_property_get_scalar(
                        id,
                        "item",
                        std::slice::from_ref(index.as_ref()),
                        static_type.as_deref(),
                    );
                }
                if let Some(id) = self.dictionary_target_id(target)? {
                    let index = self.eval_expr(index)?;
                    return self.dictionary_scalar_value(id, &index);
                }
                let id = self.collection_target_id(target)?;
                let index = self.eval_expr(index)?;
                self.collection_scalar_value(id, &index)
            }
            Expr::ObjectMethodCall {
                target,
                method,
                args,
            } => {
                let reference = self.object_target_ref(target)?;
                if let Some(id) = reference.as_ref().and_then(host_object::host_id) {
                    return self.host_value(id, method, args);
                }
                if let Some(ObjectRef::Dictionary(id)) = reference.as_ref() {
                    return match method.as_str() {
                        "exists" if args.len() == 1 => {
                            let key = self.eval_expr(&args[0])?;
                            let dictionary = self
                                .vba
                                .dictionaries
                                .get(id)
                                .ok_or_else(|| OBJECT_NOT_SET.to_string())?;
                            let key = Self::dictionary_key(key, dictionary.compare_mode)?;
                            Ok(Variant::Boolean(dictionary.position(&key).is_some()))
                        }
                        "removeall" if args.is_empty() => {
                            self.vba
                                .dictionaries
                                .get_mut(id)
                                .ok_or_else(|| OBJECT_NOT_SET.to_string())?
                                .clear();
                            Ok(Variant::Empty)
                        }
                        _ => Err(format!("Dictionary method '{}' is not implemented", method)),
                    };
                }
                if let Some(ObjectRef::Range(range)) = reference.as_ref()
                    && matches!(method.as_str(), "item" | "cells")
                {
                    let item = self.range_default_item(range, args)?;
                    return self.read_range_ref_value(&item);
                }
                if let Some(object @ (ObjectRef::Range(_) | ObjectRef::Worksheet(_))) = reference {
                    return self.object_member_value(object, method, args);
                }
                let Some(ObjectRef::Class(id)) = reference else {
                    return Err(format!(
                        "Object method '{}' requires a class-module instance",
                        method
                    ));
                };
                let static_type = self.object_target_static_type(target);
                if self
                    .class_func_for(id, method, static_type.as_deref())
                    .is_ok()
                {
                    self.call_class_func_expr(id, method, args, static_type.as_deref())
                } else {
                    self.call_property_get_scalar(id, method, args, static_type.as_deref())
                }
            }
            Expr::RecordGet { var, field } => {
                // `x = <var>.Value` where `var` is a `Set`-assigned object
                // variable (Milestone B7c) — see `Stmt::RecordSet`'s
                // matching write-side comment for why this is safe to
                // disambiguate purely by which namespace holds `var`.
                // Looked up once: each lookup hashes the name several times.
                let object = self.object_variable_ref(var);
                if matches!(object, Some(ObjectRef::Nothing)) {
                    return Err(OBJECT_NOT_SET.to_string());
                }
                if let Some(id) = object.as_ref().and_then(host_object::host_id) {
                    return self.host_value(id, field, &[]);
                }
                let class_id = if var == "me" {
                    self.current_class_instance_id()
                } else {
                    match object.as_ref() {
                        Some(ObjectRef::Class(id)) => Some(*id),
                        _ => None,
                    }
                };
                if let Some(id) = class_id {
                    let static_type = if var == "me" {
                        None
                    } else {
                        self.vba
                            .object_variable_types
                            .get(var)
                            .cloned()
                            .or_else(|| {
                                self.module_object_key(var)
                                    .and_then(|key| self.vba.module_object_types.get(&key).cloned())
                            })
                    };
                    if self
                        .class_property_for(id, field, PropertyKind::Get, static_type.as_deref())
                        .is_ok()
                    {
                        return self.call_property_get_scalar(
                            id,
                            field,
                            &[],
                            static_type.as_deref(),
                        );
                    }
                    let field_def = self
                        .class_field_def(id, field)
                        .cloned()
                        .ok_or_else(|| format!("Class member '{}' not found", field))?;
                    self.enforce_access(id, field, field_def.access)?;
                    return self
                        .class_field(id, field)
                        .ok_or_else(|| format!("Class member '{}' not found", field));
                }
                if let Some(ObjectRef::Worksheet(key)) = object.clone() {
                    return self.eval_worksheet_property(&Vm::sheet_key_expr(&key), field);
                }
                if let Some(ObjectRef::HostWorkbook(index)) = object.clone() {
                    return self.host_workbook_property(index, field);
                }
                if var == "activeworkbook"
                    && let ObjectRef::HostWorkbook(index) = self.active_workbook_ref()
                {
                    return self.host_workbook_property(index, field);
                }
                if matches!(object, Some(ObjectRef::Workbook))
                    || matches!(var.as_str(), "thisworkbook" | "activeworkbook")
                {
                    return self.workbook_property(field);
                }
                if let Some(ObjectRef::Range(r)) = object.clone() {
                    return match field.as_str() {
                        "value" | "value2" => self.read_range_ref_value(&r),
                        "address" => Ok(Variant::Str(range_address(&r).into())),
                        "row" => Ok(Variant::Integer(
                            r.single_rect().map_or(0, |area| area.start_row) as i64,
                        )),
                        "column" => Ok(Variant::Integer(
                            r.single_rect().map_or(0, |area| area.start_col) as i64,
                        )),
                        other => self.object_member_value(ObjectRef::Range(r), other, &[]),
                    };
                }
                if let Some(
                    reference @ (ObjectRef::Table(_) | ObjectRef::Rule(_) | ObjectRef::Sort(_)),
                ) = object.clone()
                {
                    return self.object_member_value(reference, field, &[]);
                }
                if let Some(ObjectRef::Collection(id)) = object.clone() {
                    return if field == "count" {
                        let len = self
                            .vba
                            .collections
                            .get(&id)
                            .ok_or_else(|| OBJECT_NOT_SET.to_string())?
                            .items
                            .len();
                        Ok(Variant::Integer(len as i64))
                    } else {
                        Ok(Variant::Empty)
                    };
                }
                if let Some(ObjectRef::Dictionary(id)) = object.clone() {
                    return match field.as_str() {
                        "count" => Ok(Variant::Integer(
                            self.vba
                                .dictionaries
                                .get(&id)
                                .ok_or(OBJECT_NOT_SET)?
                                .entries
                                .len() as i64,
                        )),
                        "comparemode" => Ok(Variant::Integer(
                            self.vba
                                .dictionaries
                                .get(&id)
                                .ok_or(OBJECT_NOT_SET)?
                                .compare_mode,
                        )),
                        "keys" | "items" => self.dictionary_property(id, field),
                        _ => Ok(Variant::Empty),
                    };
                }
                if let Some(Variant::Record(m)) = self.variables.get(var) {
                    return Ok(m.get(field).cloned().unwrap_or(Variant::Empty));
                }
                if let Some(key) = self.module_variable_key(var)
                    && let Some(Variant::Record(m)) = self.vba.module_variables.get(&key)
                {
                    return Ok(m.get(field).cloned().unwrap_or(Variant::Empty));
                }
                Ok(Variant::Empty)
            }
            Expr::RecordGetNested { var, fields } => {
                // `x = <var>.Areas.Count` (Milestone B7c item 3) — same
                // object-variable disambiguation as above.
                self.require_live_object(var)?;
                if let Some(id) = self.host_variable(var) {
                    return self.host_path_value(id, fields);
                }
                if let Some(ObjectRef::Worksheet(key)) = self.object_variable_ref(var)
                    && fields.as_slice() == ["listobjects", "count"]
                {
                    return self
                        .eval_worksheet_property(&Vm::sheet_key_expr(&key), "listobjects_count");
                }
                if let Some(ObjectRef::Range(r)) = self.object_variable_ref(var) {
                    let path = fields.join(".");
                    if FORMAT_PROPERTIES.contains(&path.as_str()) {
                        return self.range_format_read(&r, &path);
                    }
                    if fields.as_slice() == ["parent", "name"] {
                        return Ok(Variant::Str(self.sheet_display_name(&r.sheet).into()));
                    }
                    if fields.len() == 2 && fields[1] == "count" {
                        return match fields[0].as_str() {
                            "areas" => Ok(Variant::Integer(r.areas.len() as i64)),
                            "rows" => Ok(Variant::Integer(
                                r.single_rect().map_or(0, Rect::rows) as i64
                            )),
                            "columns" => Ok(Variant::Integer(
                                r.single_rect().map_or(0, Rect::cols) as i64,
                            )),
                            "cells" => Ok(Variant::Integer(
                                r.single_rect()
                                    .map_or(0, |area| area.rows().saturating_mul(area.cols()))
                                    as i64,
                            )),
                            _ => Ok(Variant::Empty),
                        };
                    }
                    let (last, path) = fields.split_last().expect("nested fields");
                    let mut object = ObjectExpr::Var(var.clone());
                    for member in path {
                        object = ObjectExpr::Nav {
                            base: Box::new(object),
                            member: member.clone(),
                            args: Vec::new(),
                        };
                    }
                    return self.eval_object_read(&object, last, &[]);
                }
                if let Some(ObjectRef::Worksheet(_) | ObjectRef::Table(_)) =
                    self.object_variable_ref(var)
                {
                    let (last, path) = fields.split_last().expect("nested fields");
                    let mut object = ObjectExpr::Var(var.clone());
                    for member in path {
                        object = ObjectExpr::Nav {
                            base: Box::new(object),
                            member: member.clone(),
                            args: Vec::new(),
                        };
                    }
                    return self.eval_object_read(&object, last, &[]);
                }
                // `t.Child.Address`: a class field (or Property Get) holding a
                // Range or Worksheet, read through like a Range variable.
                if fields.len() >= 2
                    && let Some(ObjectRef::Class(_)) = self.object_variable_ref(var)
                {
                    let member = ObjectExpr::Member {
                        target: ObjectTarget::Variable(var.clone()),
                        member: fields[0].clone(),
                    };
                    if let Ok(ObjectRef::Range(_) | ObjectRef::Worksheet(_)) =
                        self.eval_object_expr(&member)
                    {
                        let (last, path) = fields[1..].split_last().expect("nested fields");
                        let mut object = member;
                        for member in path {
                            object = ObjectExpr::Nav {
                                base: Box::new(object),
                                member: member.clone(),
                                args: Vec::new(),
                            };
                        }
                        return self.eval_object_read(&object, last, &[]);
                    }
                }
                if fields.len() == 2
                    && matches!(fields[0].as_str(), "worksheets" | "sheets")
                    && fields[1] == "count"
                {
                    let workbook = match var.as_str() {
                        "thisworkbook" => Some(ObjectRef::Workbook),
                        "activeworkbook" => Some(self.active_workbook_ref()),
                        _ => self.object_variable_ref(var),
                    };
                    match workbook {
                        Some(ObjectRef::Workbook) => {
                            return Ok(Variant::Integer(self.xl.sheet_order.len() as i64));
                        }
                        Some(ObjectRef::HostWorkbook(index)) => {
                            return Ok(Variant::Integer(self.host_workbook_sheet_count(index)));
                        }
                        _ => {}
                    }
                }
                let mut cur = self
                    .variables
                    .get(var)
                    .cloned()
                    .or_else(|| {
                        self.module_variable_key(var)
                            .and_then(|key| self.vba.module_variables.get(&key).cloned())
                    })
                    .unwrap_or(Variant::Empty);
                for f in fields {
                    cur = match cur {
                        Variant::Record(m) => m.get(f).cloned().unwrap_or(Variant::Empty),
                        _ => Variant::Empty,
                    };
                }
                Ok(cur)
            }
            Expr::ArrayRecordGet {
                name,
                indices,
                field,
            } => {
                if let Some(id) = self.host_element(name, indices)? {
                    return self.host_value(id, field, &[]);
                }
                let first = indices.first().ok_or_else(|| {
                    format!(
                        "'{name}().{field}' is not supported: assign the result to a variable first"
                    )
                })?;
                let idx = to_f64(&self.eval_expr(first)?)? as usize;
                let values = self.variables.get(name).or_else(|| {
                    self.module_variable_key(name)
                        .and_then(|key| self.vba.module_variables.get(&key))
                });
                let (found, len) = match values {
                    Some(Variant::Array(arr)) => (arr.get(idx).cloned(), arr.len()),
                    Some(Variant::VbaArray(arr)) => {
                        let found = arr.get(&[idx as i64]).ok().cloned();
                        (found, arr.elements.len())
                    }
                    _ => return Err(format!("'{}' is not an array", name)),
                };
                match found {
                    Some(Variant::Record(m)) => Ok(m.get(field).cloned().unwrap_or(Variant::Empty)),
                    Some(other) => Ok(other),
                    None => Err(self.array_oob_error(name, idx as i64, 0, len)),
                }
            }
        }
    }
}
