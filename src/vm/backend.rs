//! What the VBA language runtime asks of the spreadsheet behind it. The
//! runtime is generic over this trait, so it cannot reach spreadsheet state
//! in any other way.

use super::state::ExcelState;
use super::*;

#[allow(private_interfaces)]
pub trait Backend: Sized {
    fn active_cell_range(vm: &Engine<Self>, row: u32, col: u32) -> RangeRef;
    fn active_sheet_ref(vm: &Engine<Self>) -> ObjectRef;
    fn active_workbook_ref(vm: &Engine<Self>) -> ObjectRef;
    fn check_cell_budget(vm: &Engine<Self>) -> Result<(), String>;
    fn eval_excel_builtin(
        vm: &mut Engine<Self>,
        name: &str,
        vals: &[Variant],
    ) -> Option<Result<Variant, String>>;
    fn eval_excel_call(
        vm: &mut Engine<Self>,
        name: &str,
        args: &[Expr],
    ) -> Result<Option<Variant>, String>;
    fn eval_excel_expr(vm: &mut Engine<Self>, expr: &Expr) -> Result<Variant, String>;
    fn eval_object_expr(vm: &mut Engine<Self>, expr: &ObjectExpr) -> Result<ObjectRef, String>;
    fn eval_object_read(
        vm: &mut Engine<Self>,
        object: &ObjectExpr,
        member: &str,
        args: &[Expr],
    ) -> Result<Variant, String>;
    fn excel_after_entry(vm: &mut Engine<Self>) -> Result<(), String>;
    fn excel_app_property_set(vm: &mut Engine<Self>, property: &str, value: &Variant);
    fn excel_before_entry(vm: &mut Engine<Self>);
    fn excel_before_load(vm: &mut Engine<Self>);
    fn excel_before_run(vm: &mut Engine<Self>);
    fn excel_constant(name: &str) -> Option<Variant>;
    fn excel_items_to_visit(
        vm: &mut Engine<Self>,
        source: &Expr,
    ) -> Result<Vec<CollectionValue>, String>;
    fn excel_method(
        vm: &mut Engine<Self>,
        object: ObjectRef,
        target: &ObjectTarget,
        method: &str,
        args: &[Expr],
    ) -> Result<(), String>;
    fn excel_object_write(
        vm: &mut Engine<Self>,
        reference: ObjectRef,
        path: &str,
        v: Variant,
    ) -> Result<(), String>;
    fn excel_sheets_to_visit(
        vm: &Engine<Self>,
        workbook: Option<&str>,
    ) -> Result<Vec<CollectionValue>, String>;
    fn excel_variable_read(
        vm: &mut Engine<Self>,
        object: Option<&ObjectRef>,
        var: &str,
        field: &str,
    ) -> Option<Result<Variant, String>>;
    fn excel_variable_read_nested(
        vm: &mut Engine<Self>,
        var: &str,
        fields: &[String],
    ) -> Option<Result<Variant, String>>;
    fn excel_variable_write(
        vm: &mut Engine<Self>,
        object: ObjectRef,
        field: &str,
        value: &Expr,
    ) -> Result<(), String>;
    fn excel_variable_write_nested(
        vm: &mut Engine<Self>,
        var: &str,
        fields: &[String],
        v: &Variant,
    ) -> Option<Result<(), String>>;
    fn excel_with_member(
        vm: &mut Engine<Self>,
        value: WithValue,
        fields: &[String],
    ) -> Result<Variant, String>;
    fn excel_with_write(
        vm: &mut Engine<Self>,
        target: WithValue,
        fields: &[String],
        v: Variant,
    ) -> Result<(), String>;
    fn excel_with_write_qualified(
        vm: &mut Engine<Self>,
        member: &WithMember,
        fields: &[String],
        v: &Variant,
    ) -> Result<(), String>;
    fn exec_object_method(
        vm: &mut Engine<Self>,
        object: &ObjectExpr,
        method: &str,
        args: &[Expr],
    ) -> Result<(), String>;
    fn exec_object_property_set(
        vm: &mut Engine<Self>,
        object: &ObjectExpr,
        property: &str,
        value: &Expr,
    ) -> Result<(), String>;
    fn exec_range_stmt(vm: &mut Engine<Self>, stmt: &Stmt) -> Result<(), String>;
    fn exec_sheet_stmt(vm: &mut Engine<Self>, stmt: &Stmt) -> Result<(), String>;
    fn expr_to_object(vm: &mut Engine<Self>, expr: &Expr) -> Result<ObjectRef, String>;
    fn get_cell(vm: &Engine<Self>, row: u32, col: u32) -> Variant;
    fn input_box_range_ref(vm: &mut Engine<Self>, text: &str) -> Result<RangeRef, String>;
    fn object_member_value(
        vm: &mut Engine<Self>,
        object: ObjectRef,
        member: &str,
        args: &[Expr],
    ) -> Result<Variant, String>;
    fn read_range_ref_value(vm: &mut Engine<Self>, r: &RangeRef) -> Result<Variant, String>;
    fn resolve_range_addr(vm: &Engine<Self>, addr: &str) -> Option<((u32, u32), (u32, u32))>;
    fn resolve_sheet_expr(
        vm: &mut Engine<Self>,
        sheet_expr: &Expr,
    ) -> Result<(String, String), String>;
    fn selection_object(vm: &Engine<Self>, name: &str) -> Option<ObjectRef>;
    fn set_calc_mode(vm: &mut Engine<Self>, mode: CalculationMode) -> Result<(), String>;
    fn set_cell_value(
        vm: &mut Engine<Self>,
        row: u32,
        col: u32,
        value: Variant,
    ) -> Result<(), String>;
    fn sheet_key_for_code_name(vm: &Engine<Self>, name: &str) -> Option<String>;
    fn spill_rect_overlaps_range(rect: &SpillRect, r1: u32, c1: u32, r2: u32, c2: u32) -> bool;
    fn workbook_method(
        vm: &mut Engine<Self>,
        workbook: ObjectRef,
        method: &str,
        args: &[Expr],
    ) -> Result<(), String>;
    fn write_range_ref_value(
        vm: &mut Engine<Self>,
        r: &RangeRef,
        is_formula: bool,
        v: &Variant,
    ) -> Result<(), String>;
}

#[allow(private_interfaces)]
impl Backend for ExcelState {
    fn active_cell_range(vm: &Engine<Self>, row: u32, col: u32) -> RangeRef {
        Vm::wrap_ref(vm).active_cell_range(row, col)
    }

    fn active_sheet_ref(vm: &Engine<Self>) -> ObjectRef {
        Vm::wrap_ref(vm).active_sheet_ref()
    }

    fn active_workbook_ref(vm: &Engine<Self>) -> ObjectRef {
        Vm::wrap_ref(vm).active_workbook_ref()
    }

    fn check_cell_budget(vm: &Engine<Self>) -> Result<(), String> {
        Vm::wrap_ref(vm).check_cell_budget()
    }

    fn eval_excel_builtin(
        vm: &mut Engine<Self>,
        name: &str,
        vals: &[Variant],
    ) -> Option<Result<Variant, String>> {
        Vm::wrap(vm).eval_excel_builtin(name, vals)
    }

    fn eval_excel_call(
        vm: &mut Engine<Self>,
        name: &str,
        args: &[Expr],
    ) -> Result<Option<Variant>, String> {
        Vm::wrap(vm).eval_excel_call(name, args)
    }

    fn eval_excel_expr(vm: &mut Engine<Self>, expr: &Expr) -> Result<Variant, String> {
        Vm::wrap(vm).eval_excel_expr(expr)
    }

    fn eval_object_expr(vm: &mut Engine<Self>, expr: &ObjectExpr) -> Result<ObjectRef, String> {
        Vm::wrap(vm).eval_object_expr(expr)
    }

    fn eval_object_read(
        vm: &mut Engine<Self>,
        object: &ObjectExpr,
        member: &str,
        args: &[Expr],
    ) -> Result<Variant, String> {
        Vm::wrap(vm).eval_object_read(object, member, args)
    }

    fn excel_after_entry(vm: &mut Engine<Self>) -> Result<(), String> {
        Vm::wrap(vm).excel_after_entry()
    }

    fn excel_app_property_set(vm: &mut Engine<Self>, property: &str, value: &Variant) {
        Vm::wrap(vm).excel_app_property_set(property, value)
    }

    fn excel_before_entry(vm: &mut Engine<Self>) {
        Vm::wrap(vm).excel_before_entry()
    }

    fn excel_before_load(vm: &mut Engine<Self>) {
        Vm::wrap(vm).excel_before_load()
    }

    fn excel_before_run(vm: &mut Engine<Self>) {
        Vm::wrap(vm).excel_before_run()
    }

    fn excel_constant(name: &str) -> Option<Variant> {
        excel_eval::excel_constant(name)
    }

    fn excel_items_to_visit(
        vm: &mut Engine<Self>,
        source: &Expr,
    ) -> Result<Vec<CollectionValue>, String> {
        Vm::wrap(vm).excel_items_to_visit(source)
    }

    fn excel_method(
        vm: &mut Engine<Self>,
        object: ObjectRef,
        target: &ObjectTarget,
        method: &str,
        args: &[Expr],
    ) -> Result<(), String> {
        Vm::wrap(vm).excel_method(object, target, method, args)
    }

    fn excel_object_write(
        vm: &mut Engine<Self>,
        reference: ObjectRef,
        path: &str,
        v: Variant,
    ) -> Result<(), String> {
        Vm::wrap(vm).excel_object_write(reference, path, v)
    }

    fn excel_sheets_to_visit(
        vm: &Engine<Self>,
        workbook: Option<&str>,
    ) -> Result<Vec<CollectionValue>, String> {
        Vm::wrap_ref(vm).excel_sheets_to_visit(workbook)
    }

    fn excel_variable_read(
        vm: &mut Engine<Self>,
        object: Option<&ObjectRef>,
        var: &str,
        field: &str,
    ) -> Option<Result<Variant, String>> {
        Vm::wrap(vm).excel_variable_read(object, var, field)
    }

    fn excel_variable_read_nested(
        vm: &mut Engine<Self>,
        var: &str,
        fields: &[String],
    ) -> Option<Result<Variant, String>> {
        Vm::wrap(vm).excel_variable_read_nested(var, fields)
    }

    fn excel_variable_write(
        vm: &mut Engine<Self>,
        object: ObjectRef,
        field: &str,
        value: &Expr,
    ) -> Result<(), String> {
        Vm::wrap(vm).excel_variable_write(object, field, value)
    }

    fn excel_variable_write_nested(
        vm: &mut Engine<Self>,
        var: &str,
        fields: &[String],
        v: &Variant,
    ) -> Option<Result<(), String>> {
        Vm::wrap(vm).excel_variable_write_nested(var, fields, v)
    }

    fn excel_with_member(
        vm: &mut Engine<Self>,
        value: WithValue,
        fields: &[String],
    ) -> Result<Variant, String> {
        Vm::wrap(vm).excel_with_member(value, fields)
    }

    fn excel_with_write(
        vm: &mut Engine<Self>,
        target: WithValue,
        fields: &[String],
        v: Variant,
    ) -> Result<(), String> {
        Vm::wrap(vm).excel_with_write(target, fields, v)
    }

    fn excel_with_write_qualified(
        vm: &mut Engine<Self>,
        member: &WithMember,
        fields: &[String],
        v: &Variant,
    ) -> Result<(), String> {
        Vm::wrap(vm).excel_with_write_qualified(member, fields, v)
    }

    fn exec_object_method(
        vm: &mut Engine<Self>,
        object: &ObjectExpr,
        method: &str,
        args: &[Expr],
    ) -> Result<(), String> {
        Vm::wrap(vm).exec_object_method(object, method, args)
    }

    fn exec_object_property_set(
        vm: &mut Engine<Self>,
        object: &ObjectExpr,
        property: &str,
        value: &Expr,
    ) -> Result<(), String> {
        Vm::wrap(vm).exec_object_property_set(object, property, value)
    }

    fn exec_range_stmt(vm: &mut Engine<Self>, stmt: &Stmt) -> Result<(), String> {
        Vm::wrap(vm).exec_range_stmt(stmt)
    }

    fn exec_sheet_stmt(vm: &mut Engine<Self>, stmt: &Stmt) -> Result<(), String> {
        Vm::wrap(vm).exec_sheet_stmt(stmt)
    }

    fn expr_to_object(vm: &mut Engine<Self>, expr: &Expr) -> Result<ObjectRef, String> {
        Vm::wrap(vm).expr_to_object(expr)
    }

    fn get_cell(vm: &Engine<Self>, row: u32, col: u32) -> Variant {
        Vm::wrap_ref(vm).get_cell(row, col)
    }

    fn input_box_range_ref(vm: &mut Engine<Self>, text: &str) -> Result<RangeRef, String> {
        Vm::wrap(vm).input_box_range_ref(text)
    }

    fn object_member_value(
        vm: &mut Engine<Self>,
        object: ObjectRef,
        member: &str,
        args: &[Expr],
    ) -> Result<Variant, String> {
        Vm::wrap(vm).object_member_value(object, member, args)
    }

    fn read_range_ref_value(vm: &mut Engine<Self>, r: &RangeRef) -> Result<Variant, String> {
        Vm::wrap(vm).read_range_ref_value(r)
    }

    fn resolve_range_addr(vm: &Engine<Self>, addr: &str) -> Option<((u32, u32), (u32, u32))> {
        Vm::wrap_ref(vm).resolve_range_addr(addr)
    }

    fn resolve_sheet_expr(
        vm: &mut Engine<Self>,
        sheet_expr: &Expr,
    ) -> Result<(String, String), String> {
        Vm::wrap(vm).resolve_sheet_expr(sheet_expr)
    }

    fn selection_object(vm: &Engine<Self>, name: &str) -> Option<ObjectRef> {
        Vm::wrap_ref(vm).selection_object(name)
    }

    fn set_calc_mode(vm: &mut Engine<Self>, mode: CalculationMode) -> Result<(), String> {
        Vm::wrap(vm).set_calc_mode(mode)
    }

    fn set_cell_value(
        vm: &mut Engine<Self>,
        row: u32,
        col: u32,
        value: Variant,
    ) -> Result<(), String> {
        Vm::wrap(vm).set_cell_value(row, col, value)
    }

    fn sheet_key_for_code_name(vm: &Engine<Self>, name: &str) -> Option<String> {
        Vm::wrap_ref(vm).sheet_key_for_code_name(name)
    }

    fn spill_rect_overlaps_range(rect: &SpillRect, r1: u32, c1: u32, r2: u32, c2: u32) -> bool {
        spill::spill_rect_overlaps_range(rect, r1, c1, r2, c2)
    }

    fn workbook_method(
        vm: &mut Engine<Self>,
        workbook: ObjectRef,
        method: &str,
        args: &[Expr],
    ) -> Result<(), String> {
        Vm::wrap(vm).workbook_method(workbook, method, args)
    }

    fn write_range_ref_value(
        vm: &mut Engine<Self>,
        r: &RangeRef,
        is_formula: bool,
        v: &Variant,
    ) -> Result<(), String> {
        Vm::wrap(vm).write_range_ref_value(r, is_formula, v)
    }
}
