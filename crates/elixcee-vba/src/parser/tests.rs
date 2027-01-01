use super::*;

fn parse_body(code: &str) -> Vec<Stmt> {
    parse(code)
        .unwrap()
        .subs
        .into_iter()
        .next()
        .unwrap()
        .body
        .into_iter()
        .map(|s| s.stmt)
        .collect()
}

#[test]
fn test_empty_sub() {
    let prog = parse("Sub MySub()\nEnd Sub\n").unwrap();
    assert_eq!(prog.subs[0].name, "mysub");
    assert!(prog.subs[0].body.is_empty());
}
#[test]
fn test_variable_assignment_integer() {
    let body = parse_body("Sub MySub()\n    a = 10\nEnd Sub\n");
    assert_eq!(
        body,
        vec![Stmt::Assignment {
            var: "a".into(),
            value: Expr::Integer(10)
        }]
    );
}
#[test]
// 3.14 is an arbitrary decimal test value for float-literal assignment, not π.
#[allow(clippy::approx_constant)]
fn test_variable_assignment_float() {
    let body = parse_body("Sub MySub()\n    x = 3.14\nEnd Sub\n");
    assert_eq!(
        body,
        vec![Stmt::Assignment {
            var: "x".into(),
            value: Expr::Float(3.14)
        }]
    );
}
#[test]
fn test_variable_assignment_string() {
    let body = parse_body("Sub MySub()\n    msg = \"hello\"\nEnd Sub\n");
    assert_eq!(
        body,
        vec![Stmt::Assignment {
            var: "msg".into(),
            value: Expr::Str("hello".into())
        }]
    );
}
#[test]
fn test_cell_write_integer() {
    let body = parse_body("Sub MySub()\n    Cells(1, 1).Value = 42\nEnd Sub\n");
    assert_eq!(
        body,
        vec![Stmt::CellWrite {
            row: Expr::Integer(1),
            col: Expr::Integer(1),
            value: Expr::Integer(42)
        }]
    );
}

#[test]
fn test_cell_write_accepts_value2_as_value_compatible_alias() {
    let body = parse_body("Sub MySub()\n    Cells(1, 1).Value2 = 42\nEnd Sub\n");
    assert_eq!(
        body,
        vec![Stmt::CellWrite {
            row: Expr::Integer(1),
            col: Expr::Integer(1),
            value: Expr::Integer(42)
        }]
    );
}
#[test]
fn test_cell_write_var_ref() {
    let body = parse_body("Sub MySub()\n    a = 10\n    Cells(1, 1).Value = a\nEnd Sub\n");
    assert_eq!(
        body[1],
        Stmt::CellWrite {
            row: Expr::Integer(1),
            col: Expr::Integer(1),
            value: Expr::Var("a".into())
        }
    );
}
#[test]
fn test_case_insensitive_keywords() {
    let prog = parse("SUB MYSUB()\n    A = 10\n    CELLS(1, 1).VALUE = A\nEND SUB\n").unwrap();
    assert_eq!(prog.subs[0].name, "mysub");
}
#[test]
fn test_comment_ignored() {
    let body = parse_body("Sub MySub()\n    ' comment\n    a = 10\nEnd Sub\n");
    assert_eq!(
        body,
        vec![Stmt::Assignment {
            var: "a".into(),
            value: Expr::Integer(10)
        }]
    );
}
#[test]
fn test_multiple_subs() {
    let prog =
        parse("Sub First()\n    a = 1\nEnd Sub\n\nSub Second()\n    b = 2\nEnd Sub\n").unwrap();
    assert_eq!(prog.subs.len(), 2);
}
#[test]
fn test_arithmetic_expr() {
    let body = parse_body("Sub MySub()\n    a = 1 + 2\nEnd Sub\n");
    assert_eq!(
        body,
        vec![Stmt::Assignment {
            var: "a".into(),
            value: Expr::BinOp {
                op: VbaBinOp::Add,
                lhs: Box::new(Expr::Integer(1)),
                rhs: Box::new(Expr::Integer(2))
            },
        }]
    );
}
#[test]
fn test_precedence_mul_over_add() {
    let body = parse_body("Sub MySub()\n    a = 1 + 2 * 3\nEnd Sub\n");
    assert_eq!(
        body,
        vec![Stmt::Assignment {
            var: "a".into(),
            value: Expr::BinOp {
                op: VbaBinOp::Add,
                lhs: Box::new(Expr::Integer(1)),
                rhs: Box::new(Expr::BinOp {
                    op: VbaBinOp::Mul,
                    lhs: Box::new(Expr::Integer(2)),
                    rhs: Box::new(Expr::Integer(3))
                }),
            },
        }]
    );
}
#[test]
fn test_for_loop() {
    let body = parse_body("Sub MySub()\n    For i = 1 To 3\n        a = i\n    Next i\nEnd Sub\n");
    assert!(matches!(body[0], Stmt::For { .. }));
}
#[test]
fn test_for_loop_step() {
    let body =
        parse_body("Sub MySub()\n    For i = 0 To 10 Step 2\n        a = i\n    Next i\nEnd Sub\n");
    if let Stmt::For { step, .. } = &body[0] {
        assert_eq!(*step, Some(Expr::Integer(2)));
    }
}
#[test]
fn test_if_no_else() {
    let body = parse_body("Sub MySub()\n    If a > 0 Then\n        b = 1\n    End If\nEnd Sub\n");
    assert!(matches!(&body[0], Stmt::If { else_body, .. } if else_body.is_empty()));
}
#[test]
fn test_if_with_else() {
    let body = parse_body(
        "Sub MySub()\n    If a > 0 Then\n        b = 1\n    Else\n        b = 0\n    End If\nEnd Sub\n",
    );
    if let Stmt::If {
        then_body,
        else_body,
        ..
    } = &body[0]
    {
        assert_eq!(then_body.len(), 1);
        assert_eq!(else_body.len(), 1);
    }
}
#[test]
fn test_single_line_if_no_else() {
    let body = parse_body("Sub MySub()\n    If a > m Then m = a\n    n = 1\nEnd Sub\n");
    assert!(matches!(&body[0], Stmt::If { .. }));
    if let Stmt::If {
        then_body,
        else_body,
        ..
    } = &body[0]
    {
        assert_eq!(then_body.len(), 1);
        assert!(else_body.is_empty());
        assert!(matches!(&then_body[0].stmt, Stmt::Assignment { var, .. } if var == "m"));
    }
    // The statement on the line after the single-line If must still parse.
    assert_eq!(body.len(), 2);
    assert!(matches!(&body[1], Stmt::Assignment { var, .. } if var == "n"));
}
#[test]
fn test_single_line_if_with_else() {
    let body = parse_body("Sub MySub()\n    If a > 0 Then b = 1 Else b = 0\nEnd Sub\n");
    if let Stmt::If {
        then_body,
        else_body,
        ..
    } = &body[0]
    {
        assert_eq!(then_body.len(), 1);
        assert_eq!(else_body.len(), 1);
        assert!(matches!(&then_body[0].stmt, Stmt::Assignment { .. }));
        assert!(matches!(&else_body[0].stmt, Stmt::Assignment { .. }));
    } else {
        panic!("expected Stmt::If");
    }
}
#[test]
fn test_comparison_expr() {
    let body = parse_body("Sub MySub()\n    x = a > 5\nEnd Sub\n");
    assert_eq!(
        body,
        vec![Stmt::Assignment {
            var: "x".into(),
            value: Expr::BinOp {
                op: VbaBinOp::Gt,
                lhs: Box::new(Expr::Var("a".into())),
                rhs: Box::new(Expr::Integer(5))
            },
        }]
    );
}
#[test]
fn test_unary_minus() {
    let body = parse_body("Sub MySub()\n    a = -1\nEnd Sub\n");
    assert_eq!(
        body,
        vec![Stmt::Assignment {
            var: "a".into(),
            value: Expr::UnaryMinus(Box::new(Expr::Integer(1)))
        }]
    );
}
#[test]
fn test_do_while_loop() {
    let body = parse_body(
        "Sub MySub()\n    x = 0\n    Do While x < 3\n        x = x + 1\n    Loop\nEnd Sub\n",
    );
    assert!(matches!(
        &body[1],
        Stmt::DoLoop {
            pre_cond: Some((false, _)),
            ..
        }
    ));
}
#[test]
fn test_do_until_loop() {
    let body = parse_body(
        "Sub MySub()\n    x = 0\n    Do Until x >= 3\n        x = x + 1\n    Loop\nEnd Sub\n",
    );
    assert!(matches!(
        &body[1],
        Stmt::DoLoop {
            pre_cond: Some((true, _)),
            ..
        }
    ));
}
#[test]
fn test_do_loop_while() {
    let body = parse_body(
        "Sub MySub()\n    x = 0\n    Do\n        x = x + 1\n    Loop While x < 3\nEnd Sub\n",
    );
    assert!(matches!(
        &body[1],
        Stmt::DoLoop {
            pre_cond: None,
            post_cond: Some((false, _)),
            ..
        }
    ));
}
#[test]
fn test_select_case() {
    let body = parse_body(
        "Sub MySub()\n    Select Case x\n        Case 1\n            a = 1\n        Case 2, 3\n            a = 23\n        Case Else\n            a = 0\n    End Select\nEnd Sub\n",
    );
    assert!(matches!(&body[0], Stmt::SelectCase { .. }));
    if let Stmt::SelectCase {
        cases, else_body, ..
    } = &body[0]
    {
        assert_eq!(cases.len(), 2);
        assert_eq!(else_body.len(), 1);
    }
}
#[test]
fn test_dim_is_noop() {
    let body = parse_body("Sub MySub()\n    Dim x As Integer\n    x = 42\nEnd Sub\n");
    assert_eq!(
        body[0],
        Stmt::DimRecord {
            var: "x".to_string(),
            type_name: "integer".to_string()
        }
    );
}
#[test]
fn test_dim_multi_declarator_all_builtin() {
    let body = parse_body("Sub MySub()\n    Dim a As Integer, b As String\n    a = 1\nEnd Sub\n");
    assert_eq!(
        body[0],
        Stmt::DimMulti(vec![
            Stmt::DimRecord {
                var: "a".to_string(),
                type_name: "integer".to_string()
            },
            Stmt::DimRecord {
                var: "b".to_string(),
                type_name: "string".to_string()
            },
        ])
    );
}
#[test]
fn test_dim_multi_declarator_mixed_record_type() {
    // The exact shape called out in CHANGELOG.md's Known limitations as
    // unparseable before this fix: a built-in-typed declarator followed
    // by a user-defined-typed one on the same `Dim`.
    let body = parse_body("Sub MySub()\n    Dim a As Integer, b As MyType\n    a = 1\nEnd Sub\n");
    assert_eq!(
        body[0],
        Stmt::DimMulti(vec![
            Stmt::DimRecord {
                var: "a".to_string(),
                type_name: "integer".to_string()
            },
            Stmt::DimRecord {
                var: "b".to_string(),
                type_name: "mytype".to_string()
            },
        ])
    );
}

#[test]
fn test_module_qualified_udt_name_is_preserved() {
    let body = parse_body("Sub MySub()\n    Dim p As Types.Point\nEnd Sub\n");
    assert_eq!(
        body[0],
        Stmt::DimRecord {
            var: "p".to_string(),
            type_name: "types.point".to_string(),
        }
    );
}
#[test]
fn test_dim_multi_declarator_three_way_with_array() {
    let body = parse_body(
        "Sub MySub()\n    Dim a As Integer, b(3) As Integer, c As MyType\n    a = 1\nEnd Sub\n",
    );
    assert_eq!(
        body[0],
        Stmt::DimMulti(vec![
            Stmt::DimRecord {
                var: "a".to_string(),
                type_name: "integer".to_string()
            },
            Stmt::DimArray {
                name: "b".to_string(),
                sizes: vec![ArrayDim {
                    lower: None,
                    upper: Expr::Integer(3)
                }]
            },
            Stmt::ArrayElementType {
                name: "b".to_string(),
                type_name: "integer".to_string()
            },
            Stmt::DimRecord {
                var: "c".to_string(),
                type_name: "mytype".to_string()
            },
        ])
    );
}

#[test]
fn dim_array_explicit_lo_to_hi_parses() {
    let body = parse_body("Sub MySub()\n    Dim arr(2 To 8)\n    a = 1\nEnd Sub\n");
    assert_eq!(
        body[0],
        Stmt::DimArray {
            name: "arr".to_string(),
            sizes: vec![ArrayDim {
                lower: Some(Expr::Integer(2)),
                upper: Expr::Integer(8)
            }],
        }
    );
}

#[test]
fn dim_array_empty_parens_parses_as_a_zero_dimension_declarator() {
    let body = parse_body("Sub MySub()\n    Dim arr()\n    a = 1\nEnd Sub\n");
    assert_eq!(
        body[0],
        Stmt::DimArray {
            name: "arr".to_string(),
            sizes: vec![]
        }
    );
}

#[test]
fn redim_explicit_lo_to_hi_parses() {
    let body = parse_body("Sub MySub()\n    ReDim arr(2 To 8)\n    a = 1\nEnd Sub\n");
    assert_eq!(
        body[0],
        Stmt::ReDim {
            name: "arr".to_string(),
            sizes: vec![ArrayDim {
                lower: Some(Expr::Integer(2)),
                upper: Expr::Integer(8)
            }],
            preserve: false,
        }
    );
}

#[test]
fn erase_parses_as_its_own_statement() {
    let body = parse_body("Sub MySub()\n    Erase arr\n    a = 1\nEnd Sub\n");
    assert_eq!(
        body[0],
        Stmt::Erase {
            name: "arr".to_string()
        }
    );
}
#[test]
fn test_dim_fixed_length_string_trailing_syntax_is_tolerated() {
    // `As String * 10`'s fixed-length suffix isn't modeled by
    // `parse_dim_declarator`, but it must still be tolerated (consumed,
    // not left for `eat_stmt_end()` to choke on) the same way a
    // single-declarator `Dim` always tolerated unmodeled trailing
    // syntax on its own line, before the comma loop existed.
    let body = parse_body("Sub MySub()\n    Dim s As String * 10\n    s = \"hi\"\nEnd Sub\n");
    assert_eq!(
        body[0],
        Stmt::DimBare {
            var: "s".to_string()
        }
    );
}
#[test]
fn test_dim_fixed_length_string_mixed_with_comma_declarator() {
    let body =
        parse_body("Sub MySub()\n    Dim s As String * 10, i As Integer\n    i = 1\nEnd Sub\n");
    assert_eq!(
        body[0],
        Stmt::DimMulti(vec![
            Stmt::DimBare {
                var: "s".to_string()
            },
            Stmt::DimRecord {
                var: "i".to_string(),
                type_name: "integer".to_string()
            },
        ])
    );
}
#[test]
fn test_with_block() {
    let body = parse_body(
        "Sub MySub()\n    With Sheet1\n        .Cells(1, 1).Value = 99\n    End With\nEnd Sub\n",
    );
    // `With Sheet1` is a bare-identifier target — `WithTarget::Var`,
    // resolved at runtime (it may name a Set-assigned object variable
    // or a UDT record; the parser can't tell).
    let body_len = match &body[0] {
        Stmt::With {
            target: WithTarget::Var(v),
            body,
        } if v == "sheet1" => body.len(),
        other => panic!(
            "expected With {{ target: Var(\"sheet1\") }}, got {:?}",
            other
        ),
    };
    assert_eq!(body_len, 1);
}

#[test]
fn test_with_udt_field_read_without_assignment_is_unsupported() {
    let body = parse_body("Sub MySub()\n    With p\n        .Field\n    End With\nEnd Sub\n");
    let inner = match &body[0] {
        Stmt::With { body, .. } => body,
        other => panic!("expected With, got {:?}", other),
    };
    assert_eq!(
        inner[0].stmt,
        Stmt::Unsupported {
            reason: "With-block '.field' read without assignment has no effect".to_string()
        }
    );
}

#[test]
fn test_with_unrecognized_dot_method_is_unsupported() {
    let body = parse_body(
        "Sub MySub()\n    With Sheets(\"Sheet1\")\n        .Foo\n    End With\nEnd Sub\n",
    );
    let inner = match &body[0] {
        Stmt::WithSheet { body, .. } => body,
        other => panic!("expected WithSheet, got {:?}", other),
    };
    assert_eq!(
        inner[0].stmt,
        Stmt::Unsupported {
            reason: "With-block '.foo' read without assignment has no effect".to_string()
        }
    );
}

#[test]
fn test_with_non_identifier_dotted_statement_is_unsupported() {
    // `.42` tokenizes as Dot, Int(42) — a non-identifier after the dot.
    let body = parse_body("Sub MySub()\n    With p\n        .42\n    End With\nEnd Sub\n");
    let inner = match &body[0] {
        Stmt::With { body, .. } => body,
        other => panic!("expected With, got {:?}", other),
    };
    assert_eq!(
        inner[0].stmt,
        Stmt::Unsupported {
            reason: "With-block dotted statement is not recognized and was skipped".to_string()
        }
    );
}
#[test]
fn test_func_call_in_expr() {
    let body = parse_body("Sub MySub()\n    a = Len(\"hello\")\nEnd Sub\n");
    assert!(
        matches!(&body[0], Stmt::Assignment { value: Expr::FuncCall { name, .. }, .. } if name == "len")
    );
}
#[test]
fn test_bool_literal() {
    let body = parse_body("Sub MySub()\n    a = True\n    b = False\nEnd Sub\n");
    assert_eq!(
        body[0],
        Stmt::Assignment {
            var: "a".into(),
            value: Expr::Bool(true)
        }
    );
    assert_eq!(
        body[1],
        Stmt::Assignment {
            var: "b".into(),
            value: Expr::Bool(false)
        }
    );
}
#[test]
fn test_unary_not() {
    let body = parse_body("Sub MySub()\n    a = Not True\nEnd Sub\n");
    assert!(matches!(
        &body[0],
        Stmt::Assignment {
            value: Expr::UnaryNot(_),
            ..
        }
    ));
}
#[test]
fn test_dot_function_name() {
    // Handled in formula parser; VBA parser test
    let _ = parse("Sub MySub()\n    a = 1\nEnd Sub\n").unwrap();
}
#[test]
fn test_elseif_chain() {
    let body = parse_body(
        "Sub MySub()\n    If x > 10 Then\n        a = 1\n    ElseIf x > 5 Then\n        a = 2\n    Else\n        a = 3\n    End If\nEnd Sub\n",
    );
    assert!(matches!(&body[0], Stmt::If { .. }));
    if let Stmt::If { else_body, .. } = &body[0] {
        assert!(matches!(else_body[0].stmt, Stmt::If { .. }));
    }
}
#[test]
fn test_exit_for() {
    let body =
        parse_body("Sub MySub()\n    For i = 1 To 10\n        Exit For\n    Next i\nEnd Sub\n");
    if let Stmt::For { body, .. } = &body[0] {
        assert_eq!(body[0].stmt, Stmt::ExitFor);
    }
}
#[test]
fn test_on_error_resume_next() {
    let body = parse_body("Sub MySub()\n    On Error Resume Next\n    a = 1\nEnd Sub\n");
    assert_eq!(body[0], Stmt::OnError { resume_next: true });
}
#[test]
fn test_for_each() {
    let body = parse_body(
        "Sub MySub()\n    For Each cell In Range(\"A1:A5\")\n        x = 1\n    Next cell\nEnd Sub\n",
    );
    assert!(matches!(&body[0], Stmt::ForEach { var, .. } if var == "cell"));
}
#[test]
fn test_collection_construction_methods_and_iteration_parse() {
    let body = parse_body(concat!(
        "Sub MySub()\n",
        "    Dim items As New Collection\n",
        "    items.Add \"alpha\", \"first\"\n",
        "    items.Add Item:=\"zero\", Before:=1\n",
        "    x = items.Item(\"first\")\n",
        "    y = items(1)\n",
        "    items.Remove Index:=\"first\"\n",
        "    For Each item In items\n",
        "        y = item\n",
        "    Next item\n",
        "End Sub\n",
    ));
    assert!(matches!(
        &body[0],
        Stmt::DimObjectNew {
            var,
            type_name,
            value: ObjectExpr::NewCollection
        } if var == "items" && type_name == "collection"
    ));
    assert!(matches!(
        &body[1],
        Stmt::CollectionAdd {
            target: CollectionTarget::Variable(collection),
            key: Some(_),
            ..
        } if collection == "items"
    ));
    assert!(matches!(
        &body[2],
        Stmt::CollectionAdd {
            target: CollectionTarget::Variable(collection),
            before: Some(_),
            ..
        } if collection == "items"
    ));
    assert!(matches!(
        &body[3],
        Stmt::Assignment {
            value: Expr::CollectionItem {
                target: CollectionTarget::Variable(collection),
                ..
            },
            ..
        } if collection == "items"
    ));
    assert!(matches!(
        &body[4],
        Stmt::Assignment {
            value: Expr::FuncCall { name, .. },
            ..
        } if name == "items"
    ));
    assert!(matches!(
        &body[5],
        Stmt::CollectionRemove {
            target: CollectionTarget::Variable(collection),
            ..
        } if collection == "items"
    ));
    assert!(matches!(
        &body[6],
        Stmt::ForEach {
            source: ForEachSource::ObjectVar(collection),
            ..
        } if collection == "items"
    ));
}
#[test]
fn test_collection_object_item_and_with_members_parse() {
    let body = parse_body(concat!(
        "Sub MySub()\n",
        "    Set fromExplicit = items.Item(1)\n",
        "    Set fromDefault = items(\"key\")\n",
        "    With items\n",
        "        .Add fromExplicit, \"object\"\n",
        "        n = .Count\n",
        "        v = .Item(1)\n",
        "        Set fromWith = .Item(\"object\")\n",
        "        .Remove 1\n",
        "    End With\n",
        "End Sub\n",
    ));
    assert!(matches!(
        &body[0],
        Stmt::Set {
            value: ObjectExpr::CollectionItem {
                target: CollectionTarget::Variable(name),
                ..
            },
            ..
        } if name == "items"
    ));
    assert!(matches!(
        &body[1],
        Stmt::Set {
            value: ObjectExpr::CollectionItem {
                target: CollectionTarget::Variable(name),
                ..
            },
            ..
        } if name == "items"
    ));
    let Stmt::With {
        body: with_body, ..
    } = &body[2]
    else {
        panic!("expected With statement");
    };
    assert!(matches!(
        &with_body[0].stmt,
        Stmt::CollectionAdd {
            target: CollectionTarget::CurrentWith,
            ..
        }
    ));
    assert!(matches!(
        &with_body[1].stmt,
        Stmt::Assignment {
            value: Expr::WithDot(fields),
            ..
        } if fields == &["count"]
    ));
    assert!(matches!(
        &with_body[2].stmt,
        Stmt::Assignment {
            value: Expr::CollectionItem {
                target: CollectionTarget::CurrentWith,
                ..
            },
            ..
        }
    ));
    assert!(matches!(
        &with_body[3].stmt,
        Stmt::Set {
            value: ObjectExpr::CollectionItem {
                target: CollectionTarget::CurrentWith,
                ..
            },
            ..
        }
    ));
    assert!(matches!(
        &with_body[4].stmt,
        Stmt::CollectionRemove {
            target: CollectionTarget::CurrentWith,
            ..
        }
    ));
}
#[test]
fn test_collection_object_item_can_be_a_direct_with_target() {
    let body = parse_body(concat!(
        "Sub MySub()\n",
        "    With parent.Item(1)\n",
        "        n = .Count\n",
        "    End With\n",
        "End Sub\n",
    ));
    assert!(matches!(
        &body[0],
        Stmt::With {
            target: WithTarget::Object(ObjectExpr::CollectionItem {
                target: CollectionTarget::Variable(name),
                ..
            }),
            ..
        } if name == "parent"
    ));
}

#[test]
fn call_collection_add_and_remove_parse_to_collection_statements() {
    let body = parse_body(concat!(
        "Sub MySub()\n",
        "    Call items.Add(1, \"one\")\n",
        "    Call items.Remove(\"one\")\n",
        "End Sub\n",
    ));
    assert!(matches!(
        &body[0],
        Stmt::CollectionAdd {
            target: CollectionTarget::Variable(name),
            key: Some(_),
            ..
        } if name == "items"
    ));
    assert!(matches!(
        &body[1],
        Stmt::CollectionRemove {
            target: CollectionTarget::Variable(name),
            ..
        } if name == "items"
    ));
}

#[test]
fn exported_class_module_captures_fields_and_methods() {
    let program = parse(concat!(
        "VERSION 1.0 CLASS\n",
        "BEGIN\n",
        "  MultiUse = -1\n",
        "END\n",
        "Attribute VB_Name = \"Counter\"\n",
        "Private total As Long\n",
        "Public Sub Add(value)\n",
        "    total = total + value\n",
        "End Sub\n",
        "Public Function Current()\n",
        "    Current = total\n",
        "End Function\n",
    ))
    .unwrap();
    assert!(program.is_class_module);
    assert_eq!(program.module_name.as_deref(), Some("Counter"));
    assert_eq!(
        program.class_fields,
        vec![ClassFieldDef {
            name: "total".to_string(),
            type_name: Some("long".to_string()),
            access: AccessModifier::Private,
            array_dims: vec![],
            is_array: false,
            with_events: false,
        }]
    );
    assert_eq!(program.subs[0].name, "add");
    assert_eq!(program.funcs[0].name, "current");
    assert!(program.module_diagnostics.is_empty());
}

#[test]
fn class_method_statement_and_expression_calls_parse() {
    let body = parse_body(concat!(
        "Sub MySub()\n",
        "    Call item.Increment(2)\n",
        "    Call item.Reset\n",
        "    value = item.Current()\n",
        "    With item\n",
        "        .Increment 3\n",
        "        inside = .Current()\n",
        "    End With\n",
        "End Sub\n",
    ));
    assert!(matches!(&body[0], Stmt::ObjectMethodCall { method, .. } if method == "increment"));
    assert!(
        matches!(&body[1], Stmt::ObjectMethodCall { method, args, .. } if method == "reset" && args.is_empty())
    );
    assert!(
        matches!(&body[2], Stmt::Assignment { value: Expr::ObjectMethodCall { method, .. }, .. } if method == "current")
    );
    let Stmt::With { body, .. } = &body[3] else {
        panic!("expected With");
    };
    assert!(
        matches!(&body[0].stmt, Stmt::ObjectMethodCall { method, .. } if method == "increment")
    );
    assert!(
        matches!(&body[1].stmt, Stmt::Assignment { value: Expr::ObjectMethodCall { method, .. }, .. } if method == "current")
    );
}
#[test]
fn test_call_stmt() {
    let body = parse_body("Sub MySub()\n    Call MySub2(1, 2)\nEnd Sub\n");
    assert!(
        matches!(&body[0], Stmt::CallSub { name, args } if name == "mysub2" && args.len() == 2)
    );
}
#[test]
fn test_call_stmt_no_parens_zero_args() {
    // `Call Name` (no parens) is valid VBA for a zero-argument call —
    // the parens in `Call name [(argumentlist)]` are optional.
    let body = parse_body("Sub MySub()\n    Call MySub2\nEnd Sub\n");
    assert!(
        matches!(&body[0], Stmt::CallSub { name, args } if name == "mysub2" && args.is_empty())
    );
}
#[test]
fn test_call_stmt_no_parens_followed_by_another_statement() {
    // A parenless `Call` must still correctly hand off statement
    // termination to the caller — regression guard against consuming
    // too much (or too little) of the line.
    let body = parse_body("Sub MySub()\n    Call MySub2\n    x = 1\nEnd Sub\n");
    assert!(
        matches!(&body[0], Stmt::CallSub { name, args } if name == "mysub2" && args.is_empty())
    );
    assert!(matches!(&body[1], Stmt::Assignment { var, .. } if var == "x"));
}
#[test]
fn test_func_def_parsed() {
    let prog = parse("Function Add(a, b)\n    Add = a + b\nEnd Function\n").unwrap();
    assert_eq!(prog.funcs.len(), 1);
    assert_eq!(prog.funcs[0].name, "add");
    assert_eq!(prog.funcs[0].params, vec!["a", "b"]);
}
#[test]
fn test_sub_with_params() {
    let prog =
        parse("Sub Fill(startRow As Long, endRow As Long)\n    a = startRow\nEnd Sub\n").unwrap();
    assert_eq!(prog.subs[0].params, vec!["startrow", "endrow"]);
}

#[test]
fn byval_and_byref_param_modifiers_are_preserved_as_metadata() {
    // Regression: the parser used to discard the passing mode entirely.
    // The VM still uses the legacy value-binding path until V1 alias
    // binding lands, but the AST now retains enough information to avoid
    // silently losing the VBA declaration's meaning.
    let prog =
        parse("Sub Foo(ByVal x As Integer, ByRef y As String)\n    a = x\nEnd Sub\n").unwrap();
    assert_eq!(prog.subs[0].params, vec!["x", "y"]);
    assert_eq!(
        prog.subs[0].param_modes,
        vec![ParamMode::ByVal, ParamMode::ByRef]
    );
}

#[test]
fn optional_parameter_preserves_its_default_expression() {
    let prog = parse("Sub Foo(Optional x As Integer = 3)\n    a = x\nEnd Sub\n").unwrap();
    assert!(matches!(
        prog.subs[0].param_modes[0],
        ParamMode::OptionalByRef(Some(Expr::Integer(3)))
    ));
}

#[test]
fn paramarray_parameter_is_retained_as_a_variable_arity_marker() {
    let prog = parse("Sub Foo(ParamArray items())\n    a = 1\nEnd Sub\n").unwrap();
    assert!(matches!(prog.subs[0].param_modes[0], ParamMode::ParamArray));
}

#[test]
fn named_procedure_arguments_are_kept_in_the_call_ast() {
    let prog = parse(
            "Sub Foo(first As Integer, second As Integer)\n    a = first + second\nEnd Sub\nSub Main()\n    Call Foo(second:=2, first:=1)\nEnd Sub\n",
        )
        .unwrap();
    assert!(matches!(
        prog.subs[1].body[0].stmt,
        Stmt::CallSub { ref args, .. }
            if matches!(&args[0], Expr::NamedArg { name, .. } if name == "second")
    ));
}

// ── Module-level declarations and access modifiers ─────────────────────────

#[test]
fn test_option_explicit_ignored() {
    let prog = parse("Option Explicit\nSub MySub()\n    a = 1\nEnd Sub\n").unwrap();
    assert_eq!(prog.subs[0].name, "mysub");
    assert!(prog.option_explicit);
}

#[test]
fn test_option_base_is_captured_and_does_not_disrupt_parsing() {
    let prog = parse("Option Base 1\nOption Explicit\nSub MySub()\n    a = 1\nEnd Sub\n").unwrap();
    assert_eq!(prog.subs.len(), 1);
    assert_eq!(prog.option_base, 1);
}

#[test]
fn test_option_base_defaults_to_zero_when_absent() {
    let prog = parse("Sub MySub()\n    a = 1\nEnd Sub\n").unwrap();
    assert_eq!(prog.option_base, 0);
    assert!(!prog.option_explicit);
    assert_eq!(prog.option_compare, OptionCompare::Legacy);
}

#[test]
fn test_option_compare_is_captured() {
    let binary = parse("Option Compare Binary\nSub MySub()\nEnd Sub\n").unwrap();
    assert_eq!(binary.option_compare, OptionCompare::Binary);
    let text = parse("Option Compare Text\nSub MySub()\nEnd Sub\n").unwrap();
    assert_eq!(text.option_compare, OptionCompare::Text);
}

#[test]
fn standard_module_variables_are_separate_from_class_fields() {
    let program =
        parse("Private counter As Long\nSub Main()\n    counter = counter + 1\nEnd Sub\n").unwrap();
    assert_eq!(program.module_variables.len(), 1);
    assert_eq!(program.module_variables[0].name, "counter");
    assert!(program.class_fields.is_empty());
}

#[test]
fn standard_module_array_dimensions_are_preserved() {
    let program = parse("Private values(1 To 3, 2) As Long\nSub Main()\nEnd Sub\n").unwrap();
    assert_eq!(program.module_variables.len(), 1);
    assert_eq!(program.module_variables[0].array_dims.len(), 2);
    assert!(program.module_variables[0].is_array);
}

#[test]
fn test_public_sub() {
    let prog = parse("Public Sub MySub()\n    a = 1\nEnd Sub\n").unwrap();
    assert_eq!(prog.subs[0].name, "mysub");
    assert_eq!(prog.subs[0].body.len(), 1);
}

#[test]
fn test_private_sub() {
    let prog = parse("Private Sub MySub()\n    a = 1\nEnd Sub\n").unwrap();
    assert_eq!(prog.subs[0].name, "mysub");
}

#[test]
fn test_public_function() {
    let prog = parse("Public Function Add(a, b)\n    Add = a + b\nEnd Function\n").unwrap();
    assert_eq!(prog.funcs[0].name, "add");
}

#[test]
fn test_private_function() {
    let prog = parse("Private Function Sq(x)\n    Sq = x * x\nEnd Function\n").unwrap();
    assert_eq!(prog.funcs[0].name, "sq");
}

#[test]
fn test_module_level_dim_ignored() {
    // Module-level Dim (outside Sub) is skipped
    let prog =
        parse("Option Explicit\nDim counter As Long\nSub MySub()\n    counter = 1\nEnd Sub\n")
            .unwrap();
    assert_eq!(prog.subs[0].name, "mysub");
}

#[test]
fn test_module_level_const_with_modifier_is_parsed() {
    let prog = parse("Public Const MAX_RETRIES = 5\nSub MySub()\n    a = 1\nEnd Sub\n").unwrap();
    assert!(prog.module_diagnostics.is_empty());
    assert_eq!(prog.module_constants.len(), 1);
    assert_eq!(prog.module_constants[0].name, "max_retries");
}

#[test]
fn test_module_level_bare_const_is_parsed() {
    let prog = parse("Const MAX_RETRIES = 5\nSub MySub()\n    a = 1\nEnd Sub\n").unwrap();
    assert!(prog.module_diagnostics.is_empty());
    assert_eq!(prog.module_constants.len(), 1);
}

#[test]
fn test_module_level_unrecognized_line_is_flagged() {
    let prog =
        parse("Declare Function Foo Lib \"x.dll\" ()\nSub MySub()\n    a = 1\nEnd Sub\n").unwrap();
    assert_eq!(prog.module_diagnostics.len(), 1);
    assert_eq!(
        prog.module_diagnostics[0].0,
        "Module-level statement starting with 'declare' is not recognized and was skipped"
    );
}

#[test]
fn test_module_level_plain_public_declaration_is_not_flagged() {
    // Group A parity with the Sub-level case: no separate module scope
    // exists (`Vm::variables` is one flat namespace), so a plain
    // declaration with no value is a harmless no-op, not a gap.
    let prog = parse("Public x As Long\nSub MySub()\n    x = 1\nEnd Sub\n").unwrap();
    assert!(prog.module_diagnostics.is_empty());
}

#[test]
fn test_module_level_bare_dim_is_not_flagged() {
    let prog = parse("Dim counter As Long\nSub MySub()\n    counter = 1\nEnd Sub\n").unwrap();
    assert!(prog.module_diagnostics.is_empty());
}

#[test]
fn test_attribute_ignored() {
    let prog = parse("Attribute VB_Name = \"Module1\"\nSub MySub()\n    a = 1\nEnd Sub\n").unwrap();
    assert_eq!(prog.subs.len(), 1);
}

#[test]
fn test_vb_name_attribute_is_captured_as_module_name() {
    let prog = parse("Attribute VB_Name = \"Module1\"\nSub MySub()\n    a = 1\nEnd Sub\n").unwrap();
    assert_eq!(prog.module_name, Some("Module1".to_string()));
}

#[test]
fn test_module_name_is_none_without_vb_name_attribute() {
    let prog = parse("Sub MySub()\n    a = 1\nEnd Sub\n").unwrap();
    assert_eq!(prog.module_name, None);
}

#[test]
fn test_other_attribute_lines_still_ignored_alongside_vb_name() {
    let prog = parse(
            "Attribute VB_Name = \"Module1\"\nAttribute VB_GlobalNameSpace = False\nSub MySub()\n    a = 1\nEnd Sub\n",
        )
        .unwrap();
    assert_eq!(prog.module_name, Some("Module1".to_string()));
    assert_eq!(prog.subs.len(), 1);
}

// ── Debug.Print and statement-level modifiers ─────────────────────────────

#[test]
fn test_debug_print_is_retained() {
    let body = parse_body("Sub MySub()\n    Debug.Print \"hello\"\n    a = 1\nEnd Sub\n");
    assert_eq!(body.len(), 2);
    assert_eq!(
        body[0],
        Stmt::DebugPrint {
            values: vec![Expr::Str("hello".into())]
        }
    );
    assert_eq!(
        body[1],
        Stmt::Assignment {
            var: "a".into(),
            value: Expr::Integer(1)
        }
    );
}

#[test]
fn test_debug_assert_is_retained_for_host_policy() {
    let body = parse_body("Sub MySub()\n    Debug.Assert x > 0\n    a = 1\nEnd Sub\n");
    assert!(matches!(body[0], Stmt::DebugAssert { .. }));
    assert_eq!(
        body[1],
        Stmt::Assignment {
            var: "a".into(),
            value: Expr::Integer(1)
        }
    );
}

// ── Stmt::Unsupported: unrecognized constructs preserve *why*, distinct
// from Stmt::Dim's intentional no-op (see test_static_dim_inside_sub and
// test_dim_is_noop below, which are untouched by this) ──────────────────

#[test]
fn test_unknown_debug_member_reason_is_specific() {
    let body = parse_body("Sub MySub()\n    Debug.Trace x > 0\nEnd Sub\n");
    assert_eq!(
        body[0],
        Stmt::Unsupported {
            reason: "unknown Debug member".into()
        }
    );
}

#[test]
fn test_entirerow_unknown_method_reason() {
    let body = parse_body("Sub MySub()\n    Range(\"A1\").EntireRow.Foo\nEnd Sub\n");
    assert_eq!(
        body[0],
        Stmt::Unsupported {
            reason: "EntireRow/EntireColumn.foo is not implemented".into()
        }
    );
}

#[test]
fn test_range_unknown_property_reason() {
    let body = parse_body("Sub MySub()\n    Range(\"A1\").Foo = True\nEnd Sub\n");
    assert_eq!(
        body[0],
        Stmt::Unsupported {
            reason: "Range property/method 'foo' is not implemented".into()
        }
    );
}

#[test]
fn test_sheets_unknown_method_reason() {
    let body = parse_body("Sub MySub()\n    Sheets.Foo\nEnd Sub\n");
    assert_eq!(
        body[0],
        Stmt::Unsupported {
            reason: "Sheets.foo is not implemented".into()
        }
    );
}

#[test]
fn test_sheets_indexed_unknown_method_reason() {
    let body = parse_body("Sub MySub()\n    Sheets(\"Sheet1\").Foo\nEnd Sub\n");
    assert_eq!(
        body[0],
        Stmt::Unsupported {
            reason: "Sheets(...).foo is not implemented".into()
        }
    );
}

#[test]
fn test_array_field_read_without_assignment_reason() {
    let body = parse_body("Sub MySub()\n    arr(0).Name\nEnd Sub\n");
    assert_eq!(
        body[0],
        Stmt::Unsupported {
            reason: "'arr(...).name' read without assignment has no effect".into()
        }
    );
}

#[test]
fn test_record_field_read_without_assignment_reason() {
    let body = parse_body("Sub MySub()\n    p.Refresh\n    p.a.b\nEnd Sub\n");
    assert_eq!(
        body[0],
        Stmt::ObjectMethodCall {
            target: ObjectTarget::Variable("p".into()),
            method: "refresh".into(),
            args: vec![],
        }
    );
    assert_eq!(
        body[1],
        Stmt::Unsupported {
            reason: "'p.a.b' read without assignment has no effect".into()
        }
    );
}

#[test]
fn test_bare_ident_statement_reason() {
    let body = parse_body(
        "Sub MySub()\n    Foo\n    Fill 1, , \"x\", n:=2\n    Open \"f\" For Input As #1\nEnd Sub\n",
    );
    assert_eq!(
        body[0],
        Stmt::BareCall {
            name: "foo".into(),
            args: vec![]
        }
    );
    assert_eq!(
        body[1],
        Stmt::BareCall {
            name: "fill".into(),
            args: vec![
                Expr::Integer(1),
                Expr::OmittedArg,
                Expr::Str("x".into()),
                Expr::NamedArg {
                    name: "n".into(),
                    value: Box::new(Expr::Integer(2)),
                },
            ]
        }
    );
    // A statement whose arguments are not an expression list keeps the
    // skip-and-report behavior.
    assert!(matches!(body[2], Stmt::Unsupported { .. }), "{:?}", body[2]);
    assert_eq!(
        bare_statement_reason("foo"),
        "'foo' as a bare statement (no Call keyword or parentheses) is not supported and was skipped"
    );
}

#[test]
fn call_arguments_may_omit_positional_slots() {
    let body = parse_body("Sub MySub()\n    Call F(1, , 3, )\n    x = G(, 2)\nEnd Sub\n");
    assert_eq!(
        body[0],
        Stmt::CallSub {
            name: "f".into(),
            args: vec![
                Expr::Integer(1),
                Expr::OmittedArg,
                Expr::Integer(3),
                Expr::OmittedArg
            ]
        }
    );
    assert!(matches!(
        &body[1],
        Stmt::Assignment { value: Expr::FuncCall { args, .. }, .. }
            if args == &vec![Expr::OmittedArg, Expr::Integer(2)]
    ));
}

#[test]
fn for_each_accepts_an_expression_source() {
    let body = parse_body(
        "Sub MySub()\n    For Each v In Array(1, 2)\n    Next v\n    For Each p In Split(s, \",\")\n    Next\nEnd Sub\n",
    );
    assert!(matches!(
        &body[0],
        Stmt::ForEach { source: ForEachSource::Expr(Expr::FuncCall { name, .. }), .. } if name == "array"
    ));
    assert!(matches!(
        &body[1],
        Stmt::ForEach { source: ForEachSource::Expr(Expr::FuncCall { name, .. }), .. } if name == "split"
    ));
}

#[test]
fn test_static_dim_inside_sub() {
    let body = parse_body("Sub MySub()\n    Static counter As Long\n    counter = 1\nEnd Sub\n");
    assert_eq!(
        body[0],
        Stmt::StaticDecl {
            declaration: Box::new(Stmt::DimRecord {
                var: "counter".into(),
                type_name: "long".into()
            })
        }
    );
    assert_eq!(
        body[1],
        Stmt::Assignment {
            var: "counter".into(),
            value: Expr::Integer(1)
        }
    );
}

#[test]
fn test_mixed_module_preamble() {
    // Real-world VBA module preamble
    let code = concat!(
        "Option Explicit\n",
        "Option Base 1\n",
        "Attribute VB_Name = \"DataModule\"\n",
        "Private counter As Long\n",
        "\n",
        "Public Sub ProcessData()\n",
        "    counter = 0\n",
        "End Sub\n",
        "\n",
        "Private Function Helper(x)\n",
        "    Debug.Print \"helper called\"\n",
        "    Helper = x * 2\n",
        "End Function\n",
    );
    let prog = parse(code).unwrap();
    assert_eq!(prog.subs.len(), 1);
    assert_eq!(prog.subs[0].name, "processdata");
    assert_eq!(prog.funcs.len(), 1);
    assert_eq!(prog.funcs[0].name, "helper");
}

// ── On Error GoTo / labels / GoTo ─────────────────────────────────────────

#[test]
fn test_on_error_goto_label() {
    let body =
        parse_body("Sub MySub()\n    On Error GoTo ErrH\n    a = 1\nErrH:\n    b = 2\nEnd Sub\n");
    assert_eq!(body[0], Stmt::OnErrorGoTo("errh".into()));
    assert_eq!(
        body[1],
        Stmt::Assignment {
            var: "a".into(),
            value: Expr::Integer(1)
        }
    );
    assert_eq!(body[2], Stmt::Label("errh".into()));
    assert_eq!(
        body[3],
        Stmt::Assignment {
            var: "b".into(),
            value: Expr::Integer(2)
        }
    );
}

#[test]
fn test_on_error_goto_zero() {
    let body = parse_body("Sub MySub()\n    On Error GoTo 0\n    a = 1\nEnd Sub\n");
    assert_eq!(body[0], Stmt::OnError { resume_next: false });
}

#[test]
fn err_clear_parses() {
    let body = parse_body("Sub MySub()\n    Err.Clear\nEnd Sub\n");
    assert_eq!(body, vec![Stmt::ErrClear]);
}

#[test]
fn err_raise_number_only_parses() {
    let body = parse_body("Sub MySub()\n    Err.Raise 5\nEnd Sub\n");
    assert_eq!(
        body,
        vec![Stmt::ErrRaise {
            number: Expr::Integer(5),
            source: None,
            description: None,
            help_file: None,
            help_context: None,
        }]
    );
}

#[test]
fn err_raise_skips_source_with_a_bare_comma() {
    let body = parse_body("Sub MySub()\n    Err.Raise 513, , \"custom text\"\nEnd Sub\n");
    assert_eq!(
        body,
        vec![Stmt::ErrRaise {
            number: Expr::Integer(513),
            source: None,
            description: Some(Expr::Str("custom text".into())),
            help_file: None,
            help_context: None,
        }]
    );
}

#[test]
fn err_raise_with_source_and_description_parses() {
    let body =
        parse_body("Sub MySub()\n    Err.Raise 513, \"MySource\", \"custom text\"\nEnd Sub\n");
    assert_eq!(
        body,
        vec![Stmt::ErrRaise {
            number: Expr::Integer(513),
            source: Some(Expr::Str("MySource".into())),
            description: Some(Expr::Str("custom text".into())),
            help_file: None,
            help_context: None,
        }]
    );
}

#[test]
fn err_raise_with_all_five_positional_arguments_parses() {
    let body = parse_body(
        "Sub MySub()\n    Err.Raise 513, \"MySource\", \"custom text\", \"help.chm\", 100\nEnd Sub\n",
    );
    assert_eq!(
        body,
        vec![Stmt::ErrRaise {
            number: Expr::Integer(513),
            source: Some(Expr::Str("MySource".into())),
            description: Some(Expr::Str("custom text".into())),
            help_file: Some(Expr::Str("help.chm".into())),
            help_context: Some(Expr::Integer(100)),
        }]
    );
}

#[test]
fn err_raise_skips_help_file_with_a_bare_comma() {
    let body = parse_body(
        "Sub MySub()\n    Err.Raise 513, \"MySource\", \"custom text\", , 100\nEnd Sub\n",
    );
    assert_eq!(
        body,
        vec![Stmt::ErrRaise {
            number: Expr::Integer(513),
            source: Some(Expr::Str("MySource".into())),
            description: Some(Expr::Str("custom text".into())),
            help_file: None,
            help_context: Some(Expr::Integer(100)),
        }]
    );
}

#[test]
fn err_source_help_file_help_context_parse_as_expressions() {
    let body = parse_body(concat!(
        "Sub MySub()\n",
        "    s = Err.Source\n",
        "    h = Err.HelpFile\n",
        "    c = Err.HelpContext\n",
        "End Sub\n",
    ));
    assert_eq!(
        body,
        vec![
            Stmt::Assignment {
                var: "s".into(),
                value: Expr::ErrSource
            },
            Stmt::Assignment {
                var: "h".into(),
                value: Expr::ErrHelpFile
            },
            Stmt::Assignment {
                var: "c".into(),
                value: Expr::ErrHelpContext
            },
        ]
    );
}

#[test]
fn err_number_and_description_parse_as_expressions() {
    let body = parse_body("Sub MySub()\n    n = Err.Number\n    d = Err.Description\nEnd Sub\n");
    assert_eq!(
        body,
        vec![
            Stmt::Assignment {
                var: "n".into(),
                value: Expr::ErrNumber
            },
            Stmt::Assignment {
                var: "d".into(),
                value: Expr::ErrDescription
            },
        ]
    );
}

#[test]
fn a_bare_err_variable_is_unaffected_by_err_object_parsing() {
    // No `.Number`/`.Description`/`.Clear`/`.Raise` suffix — an
    // ordinary variable assignment, same as any other identifier.
    let body = parse_body("Sub MySub()\n    err = 1\nEnd Sub\n");
    assert_eq!(
        body,
        vec![Stmt::Assignment {
            var: "err".into(),
            value: Expr::Integer(1)
        }]
    );
}

#[test]
fn test_goto_stmt() {
    let body = parse_body("Sub MySub()\n    GoTo Done\nDone:\n    a = 1\nEnd Sub\n");
    assert_eq!(body[0], Stmt::GoTo("done".into()));
    assert_eq!(body[1], Stmt::Label("done".into()));
}

#[test]
fn test_resume_next_stmt() {
    let body = parse_body("Sub MySub()\n    Resume Next\nEnd Sub\n");
    assert_eq!(
        body[0],
        Stmt::Resume {
            next: true,
            label: None
        }
    );
}

// ── Multi-module resolution (Milestone B2) ─────────────────────────────

fn module(name: &str, src: &str) -> (String, Program) {
    (name.to_string(), parse(src).unwrap())
}

#[test]
fn resolve_entrypoint_bare_name_found() {
    let modules = vec![module("module1", "Sub Foo()\n    a = 1\nEnd Sub\n")];
    assert!(matches!(
        resolve_entrypoint(&modules, "Foo"),
        EntrypointResolution::Found(sub) if sub.name == "foo"
    ));
}

#[test]
fn resolve_entrypoint_bare_name_not_found() {
    let modules = vec![module("module1", "Sub Foo()\n    a = 1\nEnd Sub\n")];
    assert!(matches!(
        resolve_entrypoint(&modules, "Bar"),
        EntrypointResolution::NotFound
    ));
}

#[test]
fn resolve_entrypoint_bare_name_across_modules() {
    let modules = vec![
        module("module1", "Sub Foo()\n    a = 1\nEnd Sub\n"),
        module("module2", "Sub Bar()\n    a = 1\nEnd Sub\n"),
    ];
    assert!(matches!(
        resolve_entrypoint(&modules, "Bar"),
        EntrypointResolution::Found(sub) if sub.name == "bar"
    ));
}

#[test]
fn resolve_entrypoint_qualified_found() {
    let modules = vec![
        module("module1", "Sub Foo()\n    a = 1\nEnd Sub\n"),
        module("module2", "Sub Foo()\n    a = 2\nEnd Sub\n"),
    ];
    assert!(matches!(
        resolve_entrypoint(&modules, "Module2.Foo"),
        EntrypointResolution::Found(sub) if sub.name == "foo"
    ));
}

#[test]
fn resolve_entrypoint_qualified_unknown_module() {
    let modules = vec![module("module1", "Sub Foo()\n    a = 1\nEnd Sub\n")];
    assert!(matches!(
        resolve_entrypoint(&modules, "NoSuchModule.Foo"),
        EntrypointResolution::NotFound
    ));
}

#[test]
fn resolve_entrypoint_qualified_unknown_sub_in_known_module() {
    let modules = vec![module("module1", "Sub Foo()\n    a = 1\nEnd Sub\n")];
    assert!(matches!(
        resolve_entrypoint(&modules, "Module1.Bar"),
        EntrypointResolution::NotFound
    ));
}

#[test]
fn no_sub_collisions_across_disjoint_modules() {
    let modules = vec![
        module("module1", "Sub Foo()\n    a = 1\nEnd Sub\n"),
        module("module2", "Sub Bar()\n    a = 1\nEnd Sub\n"),
    ];
    assert!(find_cross_module_sub_collisions(&modules).is_empty());
}

#[test]
fn one_sub_collision_across_two_modules() {
    let modules = vec![
        module("module1", "Sub Foo()\n    a = 1\nEnd Sub\n"),
        module("module2", "Sub Foo()\n    a = 2\nEnd Sub\n"),
    ];
    let collisions = find_cross_module_sub_collisions(&modules);
    assert_eq!(collisions.len(), 1);
    assert_eq!(collisions[0].0, "foo");
    let mut mods = collisions[0].1.clone();
    mods.sort();
    assert_eq!(mods, vec!["module1".to_string(), "module2".to_string()]);
}

#[test]
fn sub_collision_spanning_three_modules() {
    let modules = vec![
        module("module1", "Sub Foo()\n    a = 1\nEnd Sub\n"),
        module("module2", "Sub Foo()\n    a = 2\nEnd Sub\n"),
        module("module3", "Sub Foo()\n    a = 3\nEnd Sub\n"),
    ];
    let collisions = find_cross_module_sub_collisions(&modules);
    assert_eq!(collisions.len(), 1);
    assert_eq!(collisions[0].1.len(), 3);
}

#[test]
fn func_collisions_are_a_separate_namespace_from_subs() {
    // A Sub and a Function sharing a name across modules is not a
    // collision — Subs and Funcs are separate namespaces, as within a
    // single module today.
    let modules = vec![
        module("module1", "Sub Foo()\n    a = 1\nEnd Sub\n"),
        module("module2", "Function Foo()\n    Foo = 1\nEnd Function\n"),
    ];
    assert!(find_cross_module_sub_collisions(&modules).is_empty());
    assert!(find_cross_module_func_collisions(&modules).is_empty());
}

#[test]
fn type_collisions_are_case_insensitive_across_modules() {
    let left = module("left", "Type Point\n    X As Long\nEnd Type\n");
    let right = module("right", "Type point\n    Y As Long\nEnd Type\n");
    let collisions = find_cross_module_type_collisions(&[left, right]);
    assert_eq!(collisions.len(), 1);
    assert_eq!(collisions[0].0, "point");
    let mut modules = collisions[0].1.clone();
    modules.sort();
    assert_eq!(modules, vec!["left".to_string(), "right".to_string()]);
}

#[test]
fn type_collisions_detect_duplicate_declarations_in_one_module() {
    let program =
        parse("Type Point\n    X As Long\nEnd Type\nType point\n    Y As Long\nEnd Type\n")
            .unwrap();
    assert_eq!(find_type_collisions(&program), vec!["point".to_string()]);
}

#[test]
fn one_func_collision_across_two_modules() {
    let modules = vec![
        module("module1", "Function Foo()\n    Foo = 1\nEnd Function\n"),
        module("module2", "Function Foo()\n    Foo = 2\nEnd Function\n"),
    ];
    let collisions = find_cross_module_func_collisions(&modules);
    assert_eq!(collisions.len(), 1);
    assert_eq!(collisions[0].0, "foo");
}

// ── Milestone B7c: Set / object references ───────────────────────────────

#[test]
fn set_range_literal_parses_to_stmt_set_with_a_range_lit_object_expr() {
    let body = parse_body("Sub MySub()\n    Set rng = Range(\"A1:B2\")\nEnd Sub\n");
    assert_eq!(
        body,
        vec![Stmt::Set {
            var: "rng".into(),
            value: ObjectExpr::RangeLit("A1:B2".into())
        }]
    );
}

#[test]
fn set_from_another_object_variable_parses_to_object_expr_var() {
    let body = parse_body("Sub MySub()\n    Set a = Range(\"A1\")\n    Set b = a\nEnd Sub\n");
    assert_eq!(
        body[1],
        Stmt::Set {
            var: "b".into(),
            value: ObjectExpr::Var("a".into())
        }
    );
}

#[test]
fn set_union_of_two_range_literals_parses_to_object_expr_union() {
    let body =
        parse_body("Sub MySub()\n    Set u = Union(Range(\"A1:A2\"), Range(\"C1:C2\"))\nEnd Sub\n");
    assert_eq!(
        body,
        vec![Stmt::Set {
            var: "u".into(),
            value: ObjectExpr::Union(vec![
                ObjectExpr::RangeLit("A1:A2".into()),
                ObjectExpr::RangeLit("C1:C2".into()),
            ]),
        }]
    );
}

#[test]
fn set_areas_index_parses_to_object_expr_area() {
    let body =
        parse_body("Sub MySub()\n    Set u = Range(\"A1,C1\")\n    Set a = u.Areas(1)\nEnd Sub\n");
    assert_eq!(
        body[1],
        Stmt::Set {
            var: "a".into(),
            value: ObjectExpr::Area(
                Box::new(ObjectExpr::Var("u".into())),
                Box::new(Expr::Integer(1))
            ),
        }
    );
}

#[test]
fn set_specialcells_parses_type_and_optional_value_expressions() {
    let body = parse_body(
        "Sub MySub()\n    Set u = Range(\"A1:A3\")\n    Set v = u.SpecialCells(xlCellTypeConstants, xlNumbers + xlTextValues)\nEnd Sub\n",
    );
    assert_eq!(
        body[1],
        Stmt::Set {
            var: "v".into(),
            value: ObjectExpr::SpecialCells {
                base: Box::new(ObjectExpr::Var("u".into())),
                cell_type: Box::new(Expr::Var("xlcelltypeconstants".into())),
                value: Some(Box::new(Expr::BinOp {
                    lhs: Box::new(Expr::Var("xlnumbers".into())),
                    op: VbaBinOp::Add,
                    rhs: Box::new(Expr::Var("xltextvalues".into())),
                })),
            },
        }
    );
}

#[test]
fn set_specialcells_accepts_vba_named_arguments() {
    let body = parse_body(
        "Sub MySub()\n    Set u = Range(\"A1:A3\")\n    Set v = u.SpecialCells(Type:=xlCellTypeConstants, Value:=xlTextValues)\nEnd Sub\n",
    );
    assert!(matches!(
        &body[1],
        Stmt::Set {
            value: ObjectExpr::SpecialCells {
                cell_type,
                value: Some(value),
                ..
            },
            ..
        } if **cell_type == Expr::Var("xlcelltypeconstants".into())
            && **value == Expr::Var("xltextvalues".into())
    ));
}

#[test]
fn set_with_an_unrecognized_rhs_degrades_to_unsupported_not_a_parse_error() {
    // `CreateObject(...)` isn't a modeled object expression — this must
    // stay a soft no-op (see `parse_set`'s doc comment), not a hard
    // parse error that would take down an otherwise-parseable module.
    let body = parse_body(
        "Sub MySub()\n    Set d = CreateObject(\"Scripting.FileSystemObject\")\nEnd Sub\n",
    );
    assert!(matches!(body[0], Stmt::Unsupported { .. }), "{:?}", body[0]);

    let body = parse_body("Sub MySub()\n    Set d = GetObject(\"book.xlsx\")\nEnd Sub\n");
    assert!(matches!(body[0], Stmt::Unsupported { .. }), "{:?}", body[0]);
}

#[test]
fn range_object_copy_with_destination_parses_to_range_object_copy() {
    let body = parse_body(
        "Sub MySub()\n    Set rng = Range(\"A1\")\n    rng.Copy Destination:=Range(\"B1\")\nEnd Sub\n",
    );
    assert_eq!(
        body[1],
        Stmt::RangeObjectCopy {
            var: "rng".into(),
            dst: Some("B1".into())
        }
    );
}

#[test]
fn bare_range_object_copy_has_no_destination() {
    let body = parse_body("Sub MySub()\n    Set rng = Range(\"A1\")\n    rng.Copy\nEnd Sub\n");
    assert_eq!(
        body[1],
        Stmt::RangeObjectCopy {
            var: "rng".into(),
            dst: None
        }
    );
}

// ── Milestone B7c item 6: ThisWorkbook / ActiveWorkbook / ActiveSheet ────

#[test]
fn activesheet_cell_write_parses_to_sheet_cell_write_with_activesheetref() {
    let body = parse_body("Sub MySub()\n    ActiveSheet.Cells(1, 1).Value = 5\nEnd Sub\n");
    assert_eq!(
        body,
        vec![Stmt::SheetCellWrite {
            sheet: Expr::ActiveSheetRef,
            row: Expr::Integer(1),
            col: Expr::Integer(1),
            value: Expr::Integer(5),
        }]
    );
}

/// `Worksheets("Data")` with the workbook qualifier kept, so the VM
/// looks the sheet up in that workbook (another workbook can be active).
fn qualified_data_sheet(workbook: &str) -> Expr {
    Expr::WorkbookQualifiedSheet {
        workbook: Box::new(Expr::Var(workbook.into())),
        sheet: Box::new(Expr::Str("Data".into())),
    }
}

#[test]
fn thisworkbook_worksheets_cell_write_keeps_the_workbook_qualifier() {
    let body = parse_body(
        "Sub MySub()\n    ThisWorkbook.Worksheets(\"Data\").Cells(1, 1).Value = 5\nEnd Sub\n",
    );
    assert_eq!(
        body,
        vec![Stmt::SheetCellWrite {
            sheet: qualified_data_sheet("thisworkbook"),
            row: Expr::Integer(1),
            col: Expr::Integer(1),
            value: Expr::Integer(5),
        }]
    );
}

#[test]
fn activeworkbook_worksheets_range_read_keeps_the_workbook_qualifier() {
    let body = parse_body(
        "Sub MySub()\n    x = ActiveWorkbook.Worksheets(\"Data\").Range(\"A1\").Value\nEnd Sub\n",
    );
    assert_eq!(
        body,
        vec![Stmt::Assignment {
            var: "x".into(),
            value: Expr::SheetRangeRead {
                sheet: Box::new(qualified_data_sheet("activeworkbook")),
                addr: "A1".into(),
            },
        }]
    );
}

#[test]
fn a_bare_activesheet_without_a_dot_is_not_captured_by_the_activesheet_grammar() {
    // `Set ws = ActiveSheet` binds the active Worksheet object.
    let body = parse_body("Sub MySub()\n    Set ws = ActiveSheet\nEnd Sub\n");
    assert_eq!(
        body,
        vec![Stmt::Set {
            var: "ws".into(),
            value: active_sheet_object()
        }]
    );
}

// ── Phase 2C items 7/8: object-variable sheet/workbook qualifiers ────────

#[test]
fn object_var_range_write_parses_to_range_write_with_objectvarsheet() {
    let body = parse_body("Sub MySub()\n    ws.Range(\"A1\").Value = 5\nEnd Sub\n");
    assert_eq!(
        body,
        vec![Stmt::SheetRangeWrite {
            sheet: Expr::ObjectVarSheet("ws".into()),
            addr: "A1".into(),
            is_formula: false,
            value: Expr::Integer(5),
        }]
    );
}

#[test]
fn object_var_cells_read_parses_to_sheet_cell_read_with_objectvarsheet() {
    let body = parse_body("Sub MySub()\n    x = ws.Cells(1, 1).Value\nEnd Sub\n");
    assert_eq!(
        body,
        vec![Stmt::Assignment {
            var: "x".into(),
            value: Expr::SheetCellRead {
                sheet: Box::new(Expr::ObjectVarSheet("ws".into())),
                row: Box::new(Expr::Integer(1)),
                col: Box::new(Expr::Integer(1)),
            },
        }]
    );
}

#[test]
fn object_var_worksheets_write_keeps_the_workbook_qualifier() {
    let body =
        parse_body("Sub MySub()\n    wb.Worksheets(\"Data\").Cells(1, 1).Value = 5\nEnd Sub\n");
    assert_eq!(
        body,
        vec![Stmt::SheetCellWrite {
            sheet: qualified_data_sheet("wb"),
            row: Expr::Integer(1),
            col: Expr::Integer(1),
            value: Expr::Integer(5),
        }]
    );
}

// A prior review round found the `.Worksheets(`/`.Sheets(` branches
// above missing the immediate-`(` guard their `.Range(`/`.Cells(`
// siblings already had — without it, any paren-less `<var>.Worksheets`/
// `<var>.Sheets` (a real, if unmodeled, VBA read — `wb.Worksheets.
// Count`) or a UDT field literally named "worksheets"/"sheets" would
// hit a hard `expected LParen` parse error instead of falling through
// to the pre-existing generic `RecordGet`/`RecordSet` no-op path. These
// pin the fix; they don't need to assert *what* the fallback parses to,
// only that it doesn't error, matching this file's existing "confirms
// the parser doesn't error out on it" precedent just above.
#[test]
fn paren_less_worksheets_property_falls_back_instead_of_erroring() {
    let _ = parse("Sub MySub()\n    x = wb.Worksheets.Count\nEnd Sub\n").unwrap();
    let _ = parse("Sub MySub()\n    wb.Sheets.Add\nEnd Sub\n").unwrap();
}

#[test]
fn udt_field_literally_named_sheets_still_round_trips() {
    let body = parse_body("Sub MySub()\n    p.sheets = 5\nEnd Sub\n");
    assert_eq!(
        body,
        vec![Stmt::RecordSet {
            var: "p".into(),
            field: "sheets".into(),
            value: Expr::Integer(5)
        }]
    );
}

// ── `:` statement separator ──────────────────────────────────────────
// Real VBA's multi-statement-per-line form. Handled in the parser (the
// tokenizer's own `Tok::Colon`), never as a pre-tokenize string rewrite
// of `:` to a newline — which would corrupt `MsgBox "10:30"`, break the
// `label:` declaration form, and mangle a single-line `If`'s own
// Then/Else boundary. Each of those three is pinned below.

#[test]
fn colon_separates_two_statements_on_one_line() {
    let body = parse_body("Sub MySub()\n    a = 1: b = 2\nEnd Sub\n");
    assert_eq!(
        body,
        vec![
            Stmt::Assignment {
                var: "a".into(),
                value: Expr::Integer(1)
            },
            Stmt::Assignment {
                var: "b".into(),
                value: Expr::Integer(2)
            },
        ]
    );
}

#[test]
fn colon_separates_three_statements_on_one_line() {
    let body = parse_body("Sub MySub()\n    a = 1: b = 2: c = 3\nEnd Sub\n");
    assert_eq!(body.len(), 3);
    assert_eq!(
        body[2],
        Stmt::Assignment {
            var: "c".into(),
            value: Expr::Integer(3)
        }
    );
}

#[test]
fn colon_inside_a_string_literal_is_not_a_separator() {
    // The load-bearing case against a naive `:`→newline pre-rewrite.
    let body = parse_body("Sub MySub()\n    MsgBox \"10:30\": a = 1\nEnd Sub\n");
    assert_eq!(
        body,
        vec![
            Stmt::MsgBox {
                message: Expr::Str("10:30".into())
            },
            Stmt::Assignment {
                var: "a".into(),
                value: Expr::Integer(1)
            },
        ]
    );
}

#[test]
fn label_followed_by_a_statement_on_the_same_line() {
    let body = parse_body("Sub MySub()\n    label1: a = 1\nEnd Sub\n");
    assert_eq!(
        body,
        vec![
            Stmt::Label("label1".into()),
            Stmt::Assignment {
                var: "a".into(),
                value: Expr::Integer(1)
            },
        ]
    );
}

#[test]
fn a_bare_label_on_its_own_line_still_parses_as_just_a_label() {
    let body = parse_body("Sub MySub()\n    errh:\n    a = 1\nEnd Sub\n");
    assert_eq!(
        body,
        vec![
            Stmt::Label("errh".into()),
            Stmt::Assignment {
                var: "a".into(),
                value: Expr::Integer(1)
            },
        ]
    );
}

#[test]
fn single_line_if_then_takes_a_colon_separated_statement_list() {
    // Microsoft's own worked example shape: every colon-separated
    // statement after `Then` belongs to the Then branch.
    let body = parse_body("Sub MySub()\n    If x > 10 Then a = 1: b = 2: c = 3\nEnd Sub\n");
    match &body[0] {
        Stmt::If {
            then_body,
            else_body,
            ..
        } => {
            assert_eq!(then_body.len(), 3);
            assert!(else_body.is_empty());
        }
        other => panic!("expected If, got {:?}", other),
    }
}

#[test]
fn single_line_if_else_takes_everything_after_else_on_the_line() {
    let body = parse_body("Sub MySub()\n    If x Then a = 1 Else b = 2: c = 3\nEnd Sub\n");
    match &body[0] {
        Stmt::If {
            then_body,
            else_body,
            ..
        } => {
            assert_eq!(then_body.len(), 1);
            assert_eq!(else_body.len(), 2);
        }
        other => panic!("expected If, got {:?}", other),
    }
}

#[test]
fn colon_separated_statements_keep_their_own_distinct_spans() {
    // Not collapsed into one span: an error on the second statement must
    // point at the second statement, exactly as a newline-separated one
    // would (`SourceSpan` accuracy is what `--json`'s `location` reports).
    let sub = parse("Sub MySub()\n    a = 1: b = 2\nEnd Sub\n")
        .unwrap()
        .subs
        .into_iter()
        .next()
        .unwrap();
    assert_ne!(sub.body[0].span.start, sub.body[1].span.start);
    // `b` starts after `a = 1: ` on the same line.
    assert!(sub.body[1].span.start > sub.body[0].span.start);
}

#[test]
fn colon_terminates_a_block_construct_header_and_body() {
    let body = parse_body("Sub MySub()\n    For i = 1 To 3: a = i: Next i\nEnd Sub\n");
    match &body[0] {
        Stmt::For { body, .. } => assert_eq!(body.len(), 1),
        other => panic!("expected For, got {:?}", other),
    }
}

#[test]
fn trailing_colon_after_then_still_parses_as_a_block_if() {
    let body = parse_body("Sub MySub()\n    If x Then:\n    a = 1\n    End If\nEnd Sub\n");
    match &body[0] {
        Stmt::If { then_body, .. } => assert_eq!(then_body.len(), 1),
        other => panic!("expected block If, got {:?}", other),
    }
}

#[test]
fn named_argument_colon_equals_is_not_a_statement_separator() {
    // `:=` tokenizes as `Tok::ColonEq`, never `Tok::Colon`.
    let body =
        parse_body("Sub MySub()\n    Range(\"A1\").Copy Destination:=Range(\"B1\")\nEnd Sub\n");
    assert_eq!(body.len(), 1);
}

#[test]
fn integer_literal_wider_than_i64_falls_back_to_float_instead_of_panicking() {
    // Found by fuzz_vba_parser: a decimal literal too large for i64 used to
    // panic in tokenize() via `s.parse().unwrap()` on a `PosOverflow` error —
    // a crash on ordinary (if unusual) source text, not just adversarial
    // bytes.
    let body = parse_body("Sub MySub()\n    a = 99999999999999999999\nEnd Sub\n");
    assert_eq!(
        body,
        vec![Stmt::Assignment {
            var: "a".into(),
            value: Expr::Float(99999999999999999999.0),
        }]
    );
}

#[test]
fn parser_limits_reject_excessive_source_length() {
    let error = parse(&"x".repeat(MAX_VBA_SOURCE_BYTES + 1)).unwrap_err();
    assert!(error.contains("source is too long"));
}

#[test]
fn parser_limits_reject_excessive_identifier_length() {
    let identifier = "a".repeat(MAX_VBA_IDENTIFIER_CHARS + 1);
    let error = parse(&format!("Sub {identifier}()\nEnd Sub\n")).unwrap_err();
    assert!(error.contains("identifier is too long"));
}

#[test]
fn parser_limits_reject_excessive_token_count() {
    let source = format!(
        "Sub X()\n{}\nEnd Sub\n",
        (0..(MAX_VBA_TOKENS / 3 + 1))
            .map(|_| "a = 1")
            .collect::<Vec<_>>()
            .join("\n")
    );
    let error = parse(&source).unwrap_err();
    assert!(error.contains("too many tokens"));
}

#[test]
fn class_properties_types_access_and_implements_are_preserved() {
    let program = parse(concat!(
        "VERSION 1.0 CLASS\n",
        "Attribute VB_Name = \"Holder\"\n",
        "Implements IReadable\n",
        "Private child As Child\n",
        "Public Property Get Item() As Child\n",
        "    Set Item = child\n",
        "End Property\n",
        "Friend Property Set Item(ByVal value As Child)\n",
        "    Set child = value\n",
        "End Property\n",
    ))
    .unwrap();
    assert_eq!(program.implements, vec!["ireadable"]);
    assert_eq!(program.class_fields[0].type_name.as_deref(), Some("child"));
    assert_eq!(program.class_fields[0].access, AccessModifier::Private);
    assert_eq!(program.properties.len(), 2);
    assert_eq!(program.properties[0].kind, PropertyKind::Get);
    assert_eq!(program.properties[0].return_type.as_deref(), Some("child"));
    assert_eq!(program.properties[1].kind, PropertyKind::Set);
    assert_eq!(program.properties[1].access, AccessModifier::Friend);
    assert_eq!(
        program.properties[1].param_types,
        vec![Some("child".to_string())]
    );
}

#[test]
fn a_nested_single_line_if_takes_the_rest_of_the_line() {
    let program =
        parse("Sub T()\nIf a Then If b Then c = 1: Exit Sub Else c = 2\nd = 3\nEnd Sub\n").unwrap();
    let body = &program.subs[0].body;
    assert_eq!(body.len(), 2);
    let Stmt::If {
        then_body,
        else_body,
        ..
    } = &body[0].stmt
    else {
        panic!("not an If: {:?}", body[0].stmt);
    };
    assert!(else_body.is_empty());
    assert_eq!(then_body.len(), 1);
    let Stmt::If {
        then_body,
        else_body,
        ..
    } = &then_body[0].stmt
    else {
        panic!("inner is not an If");
    };
    assert_eq!((then_body.len(), else_body.len()), (2, 1));
}
