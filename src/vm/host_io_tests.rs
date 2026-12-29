//! `InputBox` and `Dir` through a workbook-backed `Vm`.

use super::*;

mod tests {
    use super::*;
    use crate::parser;

    fn messages(vm: &mut Vm, body: &str) -> Result<Vec<String>, String> {
        let program = parser::parse(&format!("Sub T()\n{body}\nEnd Sub\n"))?;
        vm.run_sub(&program, "t")?;
        Ok(vm.take_messages())
    }

    #[test]
    fn input_box_returns_default_when_unanswered() {
        let mut vm = Vm::new();
        let out = messages(
            &mut vm,
            "MsgBox \"[\" & InputBox(\"Name?\") & \"]\"\n\
             MsgBox InputBox(\"Name?\", \"Title\", \"dflt\")\n\
             MsgBox InputBox(Prompt:=\"Name?\", Default:=\"named\")\n\
             x = Application.InputBox(\"n?\", Type:=1)\n\
             MsgBox TypeName(x) & \" \" & x\n\
             MsgBox Application.InputBox(\"n?\", Default:=5, Type:=1)",
        )
        .unwrap();
        assert_eq!(out, ["[]", "dflt", "named", "Boolean False", "5"]);
    }

    #[test]
    fn input_box_uses_queued_answers_then_handler() {
        let mut vm = Vm::new();
        vm.input_box_responses = ["first".to_string(), "42".to_string()].into();
        let out = messages(
            &mut vm,
            "MsgBox InputBox(\"a\", Default:=\"d\")\n\
             x = Application.InputBox(\"n\", Type:=1)\n\
             MsgBox TypeName(x) & \" \" & (x + 1)\n\
             MsgBox InputBox(\"b\", Default:=\"d\")",
        )
        .unwrap();
        assert_eq!(out, ["first", "Double 43", "d"]);

        vm.input_box_handler = Some(Arc::new(|request: &InputBoxRequest| {
            if request.application {
                InputBoxResponse::Cancel
            } else {
                InputBoxResponse::Text(format!("{}!", request.prompt))
            }
        }));
        let out = messages(
            &mut vm,
            "MsgBox InputBox(\"hi\")\n\
             If Application.InputBox(\"n\", Type:=1) = False Then MsgBox \"cancel\"",
        )
        .unwrap();
        assert_eq!(out, ["hi!", "cancel"]);
    }

    #[test]
    fn application_input_box_rejects_bad_numbers_and_ranges() {
        let mut vm = Vm::new();
        vm.input_box_responses = ["abc".to_string()].into();
        let err = messages(&mut vm, "x = Application.InputBox(\"n\", Type:=1)").unwrap_err();
        assert!(err.contains("not a valid number"), "{err}");
        let err = messages(&mut vm, "Set r = Application.InputBox(\"r\", Type:=8)").unwrap_err();
        assert!(err.contains("Object required"), "{err}");
        vm.input_box_responses = ["not a range".to_string()].into();
        let err = messages(&mut vm, "Set r = Application.InputBox(\"r\", Type:=8)").unwrap_err();
        assert!(err.contains("not a valid range"), "{err}");
    }

    #[test]
    fn application_input_box_type_8_returns_a_range() {
        let mut vm = Vm::new();
        vm.ensure_sheet("sheet1");
        vm.ensure_sheet("data");
        vm.input_box_responses = ["'Data'!$B$2:$C$3".to_string(), "A1".to_string()].into();
        let out = messages(
            &mut vm,
            "Worksheets(\"data\").Range(\"B2\").Value = 9\n\
             Range(\"A1\").Value = 4\n\
             Set r = Application.InputBox(\"Pick\", Type:=8)\n\
             MsgBox r.Address & \" \" & r.Count & \" \" & r.Cells(1, 1).Value\n\
             MsgBox Application.InputBox(\"Pick\", Type:=8)\n\
             Set d = Application.InputBox(\"Pick\", Default:=\"C1\", Type:=8)\n\
             MsgBox d.Address\n\
             Dim n As Range\n\
             On Error Resume Next\n\
             Set n = Application.InputBox(\"Pick\", Type:=8)\n\
             On Error GoTo 0\n\
             If n Is Nothing Then MsgBox \"cancelled\"",
        )
        .unwrap();
        assert_eq!(out, ["$B$2:$C$3 4 9", "4", "$C$1", "cancelled"]);
    }

    #[test]
    fn type_name_of_objects_workbook_path_and_sheet_variable_delete() {
        let mut vm = Vm::new();
        vm.ensure_sheet("sheet1");
        vm.ensure_sheet("data");
        let out = messages(
            &mut vm,
            "Set ws = Worksheets(\"data\")\n\
             Set r = Range(\"A1\")\n\
             Range(\"A1\").Value = 1\n\
             MsgBox TypeName(ws) & \" \" & TypeName(r) & \" \" & TypeName(ActiveSheet) & \" \" & TypeName(ThisWorkbook) & \" \" & TypeName(Range(\"A1\").Value) & \" \" & TypeName(r.Offset(1))\n\
             MsgBox \"[\" & ThisWorkbook.Path & \"]\"\n\
             ws.Delete\n\
             MsgBox Worksheets.Count",
        )
        .unwrap();
        assert_eq!(
            out,
            ["Worksheet Range Worksheet Workbook Long Range", "[]", "1"]
        );
    }

    #[test]
    fn dir_is_blocked_by_default_even_under_on_error() {
        let mut vm = Vm::new();
        let err = messages(
            &mut vm,
            "On Error Resume Next\nf = Dir(\"*\")\nMsgBox \"after\"",
        )
        .unwrap_err();
        assert!(
            err.starts_with("SECURITY: blocked external VBA effect: Dir"),
            "{err}"
        );
    }

    #[test]
    fn dir_lists_matches_inside_the_allowed_directory() {
        let root = std::env::temp_dir().join(format!("elixcee_dir_test_{}", std::process::id()));
        let _ = std::fs::remove_dir_all(&root);
        std::fs::create_dir_all(root.join("sub")).unwrap();
        for name in [
            "b.XLSX",
            "a.xlsx",
            "c.csv",
            ".hidden.xlsx",
            "sub/inner.xlsx",
        ] {
            std::fs::write(root.join(name), b"").unwrap();
        }
        let mut vm = Vm::new();
        vm.allow_dir(&root).unwrap();
        let out = messages(
            &mut vm,
            "f = Dir(\"*.xlsx\")\n\
             Do While f <> \"\"\n\
             MsgBox f\n\
             f = Dir\n\
             Loop\n\
             MsgBox \"[\" & Dir(\"sub\\*.xlsx\") & \"|\" & Dir(\"c.csv\") & \"|\" & Dir(\"none\\*\") & \"]\"\n\
             MsgBox Dir(\"s*\", vbDirectory)",
        )
        .unwrap();
        assert_eq!(out, ["a.xlsx", "b.XLSX", "[inner.xlsx|c.csv|]", "sub"]);

        for escape in ["..\\*", "/etc/*", "sub/../../*"] {
            let err = messages(&mut vm, &format!("f = Dir(\"{escape}\")")).unwrap_err();
            assert!(
                err.contains("outside the allowed directory"),
                "{escape}: {err}"
            );
        }
        vm.disallow_dir();
        assert!(messages(&mut vm, "f = Dir(\"*\")").is_err());
        let _ = std::fs::remove_dir_all(&root);
    }

    #[test]
    fn sheet_code_names_resolve_to_worksheets() {
        let mut vm = Vm::new();
        vm.ensure_sheet("sheet1");
        vm.ensure_sheet("data");
        vm.xl.sheet_code_names_loaded = true;
        vm.xl
            .sheet_code_names
            .insert("data".to_string(), "shData".to_string());
        let out = messages(
            &mut vm,
            "shData.Range(\"A1\").Value = 5\n\
             shData.Cells(2, 1).Value = 6\n\
             MsgBox shData.Name & \" \" & shData.CodeName & \" \" & shData.Range(\"A1\").Value\n\
             With shData\n\
             MsgBox .Cells(.Rows.Count, 1).End(xlUp).Row & \" \" & .Range(\"A1\").Offset(1, 0).Value\n\
             End With\n\
             Sheet1.Range(\"B1\").Value = 7\n\
             MsgBox Sheet1.CodeName & \" \" & Sheet1.Range(\"B1\").Value\n\
             shData.Name = \"Renamed\"\n\
             MsgBox shData.Name\n\
             Set ws = Worksheets.Add\n\
             MsgBox ws.CodeName",
        )
        .unwrap();
        assert_eq!(
            out,
            ["data shData 5", "2 6", "Sheet1 7", "Renamed", "Sheet2"]
        );
    }

    #[test]
    fn a_variable_shadows_a_code_name_and_unknown_names_still_fail() {
        let mut vm = Vm::new();
        vm.ensure_sheet("sheet1");
        vm.ensure_sheet("data");
        let out = messages(
            &mut vm,
            "Set Sheet1 = Worksheets(\"data\")\nMsgBox Sheet1.Name",
        )
        .unwrap();
        assert_eq!(out, ["data"]);
        assert!(messages(&mut vm, "Sheet9.Range(\"A1\").Value = 1").is_err());
    }

    #[test]
    fn wildcards_follow_dos_rules() {
        let m = |t: &str, p: &str| {
            dir_wildcard_match(
                &t.chars().collect::<Vec<_>>(),
                &p.chars().collect::<Vec<_>>(),
            )
        };
        assert!(m("a.xlsx", "*.xlsx"));
        assert!(!m("a.xlsm", "*.xlsx"));
        assert!(m("readme", "*.*"));
        assert!(m("ab1.csv", "ab?.csv"));
        assert!(!m("ab12.csv", "ab?.csv"));
    }
}

mod more_tests {
    use super::*;
    use crate::parser;

    fn messages(vm: &mut Vm, body: &str) -> Result<Vec<String>, String> {
        let program = parser::parse(&format!("Sub T()\n{body}\nEnd Sub\n"))?;
        vm.run_sub(&program, "t")?;
        Ok(vm.take_messages())
    }

    #[test]
    fn cancel_and_typed_answers_per_input_type() {
        let mut vm = Vm::new();
        vm.input_box_handler = Some(Arc::new(|request: &InputBoxRequest| {
            match request.prompt.as_str() {
                "cancel" => InputBoxResponse::Cancel,
                "bool" => InputBoxResponse::Text("TRUE".into()),
                "boolnum" => InputBoxResponse::Text("0".into()),
                "badbool" => InputBoxResponse::Text("maybe".into()),
                "text" => InputBoxResponse::Text("12".into()),
                "range" => InputBoxResponse::Text("A1:A2".into()),
                _ => InputBoxResponse::Default,
            }
        }));
        vm.set_cell_value(1, 1, Variant::Integer(5)).unwrap();
        let out = messages(
            &mut vm,
            "MsgBox \"[\" & InputBox(\"cancel\") & \"]\"\n\
             MsgBox Application.InputBox(\"cancel\")\n\
             MsgBox Application.InputBox(\"cancel\", Type:=8)\n\
             MsgBox Application.InputBox(\"bool\", Type:=4)\n\
             MsgBox Application.InputBox(\"boolnum\", Type:=4)\n\
             MsgBox TypeName(Application.InputBox(\"text\", Type:=2))\n\
             MsgBox TypeName(Application.InputBox(\"text\"))\n\
             MsgBox Application.InputBox(\"other\", Default:=7, Type:=8)\n\
             MsgBox InputBox(\"other\", Default:=7)",
        )
        .unwrap();
        assert_eq!(
            out,
            [
                "[]", "False", "False", "True", "False", "String", "String", "7", "7"
            ]
        );
        let err = messages(&mut vm, "x = Application.InputBox(\"badbool\", Type:=4)").unwrap_err();
        assert!(err.contains("not a valid Boolean"), "{err}");
        let err = messages(&mut vm, "x = InputBox(\"a\", Bogus:=1)").unwrap_err();
        assert!(err.contains("unknown argument"), "{err}");
    }

    #[test]
    fn dir_argument_errors() {
        let mut vm = Vm::new();
        let err = messages(&mut vm, "x = Dir(\"a\", 0, 1)").unwrap_err();
        assert!(
            err.contains("at most 2 arguments") || err.contains("Dir"),
            "{err}"
        );
        let err = messages(&mut vm, "x = Dir()").unwrap_err();
        assert!(!err.is_empty());
    }
}
