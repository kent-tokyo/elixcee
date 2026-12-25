//! Protocol and tool error paths, driven in process.

use elixcee_mcp::{Config, Server, variant_to_json};
use serde_json::{Value, json};

fn server(name: &str) -> (Server, std::path::PathBuf) {
    let dir = std::env::temp_dir().join(format!("elixcee-mcp-p-{}-{}", name, std::process::id()));
    let _ = std::fs::remove_dir_all(&dir);
    std::fs::create_dir_all(&dir).unwrap();
    let config = Config::new(std::slice::from_ref(&dir)).unwrap();
    (Server::new(config), dir)
}

/// Call a tool and return `(structuredContent, isError)`.
fn call(server: &mut Server, name: &str, args: Value) -> (Value, bool) {
    let reply = server
        .handle_message(json!({
            "jsonrpc": "2.0", "id": 1, "method": "tools/call",
            "params": { "name": name, "arguments": args },
        }))
        .unwrap();
    let result = &reply["result"];
    assert!(result.is_object(), "{name}: {reply}");
    (
        result["structuredContent"].clone(),
        result["isError"].as_bool().unwrap(),
    )
}

fn ok(server: &mut Server, name: &str, args: Value) -> Value {
    let (value, is_error) = call(server, name, args);
    assert!(!is_error, "{name}: {value}");
    value
}

fn err(server: &mut Server, name: &str, args: Value, needle: &str) -> Value {
    let (value, is_error) = call(server, name, args);
    assert!(is_error, "{name}: {value}");
    let message = value["error"].as_str().unwrap();
    assert!(
        message.contains(needle),
        "{name}: {message} (wanted {needle})"
    );
    value
}

#[test]
fn json_rpc_edges() {
    let (mut s, _) = server("rpc");
    assert!(s.handle_line("{").unwrap().contains("-32700"));
    assert!(s.handle_line("[]").unwrap().contains("-32600"));
    assert!(s.handle_line("3").unwrap().contains("-32600"));
    // A batch of notifications gets no reply at all.
    assert!(
        s.handle_line(r#"[{"method":"notifications/initialized"}]"#)
            .is_none()
    );
    let batch = s
        .handle_line(
            r#"[{"id":1,"method":"resources/list"},{"id":2,"method":"prompts/list"},{"id":3}]"#,
        )
        .unwrap();
    let batch: Value = serde_json::from_str(&batch).unwrap();
    assert_eq!(batch.as_array().unwrap().len(), 3);
    assert!(s.handle_line(r#"{"result":1}"#).is_none());

    let init = s
        .handle_message(
            json!({"id":1,"method":"initialize","params":{"protocolVersion":"1999-01-01"}}),
        )
        .unwrap();
    assert_ne!(init["result"]["protocolVersion"], "1999-01-01");
    for params in [
        json!({}),
        json!({"name":"x","arguments":[1]}),
        json!({"name":"no_such_tool","arguments":null}),
    ] {
        let reply = s
            .handle_message(json!({"id":1,"method":"tools/call","params":params}))
            .unwrap();
        assert_eq!(reply["error"]["code"], -32602, "{reply}");
    }
    assert!(Config::new(&[]).is_err());
    assert!(Config::new(&["/no/such/dir".into()]).is_err());
}

#[test]
fn argument_validation() {
    let (mut s, root) = server("args");
    let created = ok(
        &mut s,
        "create_workbook",
        json!({ "sheets": ["Sheet1", "O'Brien data"] }),
    );
    let id = created["workbook_id"].clone();
    for (args, needle) in [
        (json!({"sheets":[1]}), "list of names"),
        (json!({"sheets":"A"}), "list of names"),
        (json!({"sheets":[" "]}), "must not be empty"),
    ] {
        err(&mut s, "create_workbook", args, needle);
    }
    err(&mut s, "read_range", json!({}), "workbook_id is required");
    err(
        &mut s,
        "read_range",
        json!({"workbook_id":1}),
        "must be a string",
    );
    err(
        &mut s,
        "read_range",
        json!({"workbook_id":"zz"}),
        "no open workbook",
    );
    err(
        &mut s,
        "read_range",
        json!({"workbook_id":id,"include_formulas":"y"}),
        "true or false",
    );
    err(
        &mut s,
        "read_range",
        json!({"workbook_id":id,"sheet":"Nope"}),
        "",
    );
    for range in ["1A", "A0", "ABCD1", "A1:zz", "?"] {
        err(
            &mut s,
            "read_range",
            json!({"workbook_id":id,"range":range}),
            "A1 cell or range",
        );
    }
    err(
        &mut s,
        "read_range",
        json!({"workbook_id":id,"range":"A1:Z1000"}),
        "read it in parts",
    );
    let empty = ok(&mut s, "read_range", json!({"workbook_id":id}));
    assert_eq!(empty["range"], Value::Null);

    for (args, needle) in [
        (json!({"workbook_id":id,"cell":"A1"}), "list of rows"),
        (
            json!({"workbook_id":id,"cell":"A1","values":[1]}),
            "each row",
        ),
        (
            json!({"workbook_id":id,"cell":"A1","values":[]}),
            "values is empty",
        ),
        (
            json!({"workbook_id":id,"cell":"A1","values":[[[1]]]}),
            "cell value",
        ),
        (
            json!({"workbook_id":id,"cell":"XFD1","values":[[1,2]]}),
            "past the last",
        ),
        (
            json!({"workbook_id":id,"cell":"zzzz","values":[[1]]}),
            "A1 cell",
        ),
        (
            json!({"workbook_id":id,"cell":"A1","values":[["=SUM("]]}),
            "A1",
        ),
    ] {
        err(&mut s, "write_range", args, needle);
    }
    let big: Vec<Vec<u8>> = vec![vec![1; 200]; 60];
    err(
        &mut s,
        "write_range",
        json!({"workbook_id":id,"cell":"A1","values":big}),
        "the limit is",
    );

    ok(
        &mut s,
        "write_range",
        json!({"workbook_id":id,"cell":"'O''Brien data'!$B$2","values":[[1.5,true,null,"x"]],"recalculate":false}),
    );
    let read = ok(
        &mut s,
        "read_range",
        json!({"workbook_id":id,"range":"'O''Brien data'!E2:B2"}),
    );
    assert_eq!(read["values"], json!([[1.5, true, null, "x"]]));
    ok(&mut s, "recalculate", json!({"workbook_id":id}));

    for (args, needle) in [
        (
            json!({"code":"Sub A()\nEnd Sub","macro":"A","timeout_ms":0}),
            "greater than zero",
        ),
        (
            json!({"code":"Sub A()\nEnd Sub","macro":"A","timeout_ms":-1}),
            "non-negative",
        ),
        (
            json!({"code":"Sub A()\nEnd Sub","macro":"A","inputs":[1]}),
            "list of strings",
        ),
        (
            json!({"code":"Sub A()\nEnd Sub","macro":"A","inputs":"x"}),
            "list of strings",
        ),
        (
            json!({"code":"Sub A()\nEnd Sub","macro":"A","workbook_id":"zz"}),
            "no open workbook",
        ),
        (
            json!({"code":"Sub A()\nEnd Sub","macro":"A","workbooks":["nope.xlsx"]}),
            "cannot open",
        ),
    ] {
        err(&mut s, "run_vba", args, needle);
    }

    for (path, needle) in [
        ("/", "no file name"),
        ("a.csv", "writes .xlsx"),
        ("nope/a.xlsx", "cannot use folder"),
        ("/tmp/a.xlsx", "outside the folders"),
    ] {
        err(
            &mut s,
            "save_workbook",
            json!({"workbook_id":id,"path":path}),
            needle,
        );
    }
    std::fs::create_dir_all(root.join("d.xlsx")).unwrap();
    err(
        &mut s,
        "save_workbook",
        json!({"workbook_id":id,"path":"d.xlsx","overwrite":true}),
        "not a regular file",
    );

    ok(&mut s, "close_workbook", json!({"workbook_id":id}));
    err(
        &mut s,
        "close_workbook",
        json!({"workbook_id":id}),
        "no open workbook",
    );
}

#[test]
fn vba_options_capacity_and_values() {
    let (mut s, root) = server("vba");
    let code = "Sub A()\n  Range(\"A1\").Value = InputBox(\"q\")\n  Range(\"A2\").Value = 2.5\n  Range(\"A3\").Value = DateSerial(2024, 1, 2)\n  Range(\"A4\").Value = CVErr(2007)\n  MsgBox \"hi\"\n  On Error Resume Next\n  ActiveSheet.NoSuchThing = 1\nEnd Sub\n";
    let ran = ok(
        &mut s,
        "run_vba",
        json!({"code":code,"macro":"A","inputs":["typed"],"allow_dir":".","timeout_ms":5000}),
    );
    assert_eq!(ran["changed_cells"][0]["value"], "typed", "{ran}");
    let id = ran["workbook_id"].clone();

    // Removing a value counts as a change.
    let cleared = ok(
        &mut s,
        "run_vba",
        json!({"workbook_id":id,"code":"Sub B()\n  Rows(1).Delete\nEnd Sub\n","macro":"B"}),
    );
    assert!(cleared["changed_count"].as_u64().unwrap() >= 1, "{cleared}");

    let failed = err(
        &mut s,
        "run_vba",
        json!({"code":"Sub C()\n  Kill \"/etc/hostname\"\nEnd Sub\n","macro":"C","fail_on_unsupported":true}),
        "",
    );
    assert!(failed["termination_class"].is_string(), "{failed}");

    ok(
        &mut s,
        "save_workbook",
        json!({"workbook_id":id,"path":"host.xlsx"}),
    );
    ok(
        &mut s,
        "run_vba",
        json!({"code":"Sub D()\nEnd Sub\n","macro":"D","workbooks":["host.xlsx"]}),
    );
    std::fs::write(root.join("bad.xlsx"), b"PK\x03\x04 broken").unwrap();
    err(&mut s, "open_workbook", json!({"path":"bad.xlsx"}), "");
    err(
        &mut s,
        "open_workbook",
        json!({"path":"host.xlsx","sheet":"Nope"}),
        "",
    );
    let checked = call(&mut s, "validate_workbook", json!({"path":"bad.xlsx"}));
    assert!(checked.1 || checked.0["ok"] == false, "{checked:?}");

    while !call(&mut s, "create_workbook", json!({})).1 {}
    err(
        &mut s,
        "open_workbook",
        json!({"path":"host.xlsx"}),
        "close_workbook",
    );
    // With no room left a macro still runs, but its workbook is not kept.
    let ran = ok(
        &mut s,
        "run_vba",
        json!({"code":"Sub D()\nEnd Sub\n","macro":"D"}),
    );
    assert!(ran["workbook_id"].is_null());

    use elixcee::vm::Variant;
    assert_eq!(
        variant_to_json(&Variant::Float(f64::INFINITY)),
        json!("inf")
    );
    assert_eq!(variant_to_json(&Variant::Null), Value::Null);
    assert_eq!(
        variant_to_json(&Variant::Array(vec![Variant::Integer(1)].into())),
        json!([1])
    );
}
