//! Summaries, goal seek, paging and the formula guard.

use elixcee_mcp::{Config, Server};
use serde_json::{Value, json};

fn server(config: impl FnOnce(&mut Config)) -> (Server, Value) {
    let root = std::env::temp_dir().join(format!("elixcee-mcp-a-{}", std::process::id()));
    std::fs::create_dir_all(&root).unwrap();
    let mut c = Config::new(std::slice::from_ref(&root)).unwrap();
    config(&mut c);
    let mut s = Server::new(c);
    let id =
        reply(&mut s, "create_workbook", json!({}))["result"]["structuredContent"]["workbook_id"]
            .clone();
    (s, id)
}

fn reply(server: &mut Server, name: &str, args: Value) -> Value {
    server
        .handle_message(json!({
            "jsonrpc": "2.0", "id": 1, "method": "tools/call",
            "params": { "name": name, "arguments": args },
        }))
        .unwrap()
}

fn ok(server: &mut Server, id: &Value, name: &str, mut args: Value) -> Value {
    args["workbook_id"] = id.clone();
    let reply = reply(server, name, args);
    assert_eq!(reply["result"]["isError"], false, "{name}: {reply}");
    reply["result"]["structuredContent"].clone()
}

fn err(server: &mut Server, id: &Value, name: &str, mut args: Value, needle: &str) {
    args["workbook_id"] = id.clone();
    let reply = reply(server, name, args);
    assert_eq!(reply["result"]["isError"], true, "{name}: {reply}");
    let message = reply["result"]["structuredContent"]["error"]
        .as_str()
        .unwrap();
    assert!(message.contains(needle), "{name}: {message}");
}

#[test]
fn summarizes_tables() {
    let (mut s, id) = server(|_| {});
    ok(
        &mut s,
        &id,
        "write_range",
        json!({"cell":"A1","values":[
        ["region","product","qty"],
        ["east","a",1],["west","a",5],["east","b",2],["east","a",4]]}),
    );
    let out = ok(
        &mut s,
        &id,
        "summarize_range",
        json!({
        "group_by":["region"],
        "totals":[{"column":"qty","agg":"sum"},{"column":"product","agg":"distinct"},
                  {"column":"qty","agg":"avg"},{"column":"qty","agg":"max"},
                  {"column":"qty","agg":"min"},{"column":"product","agg":"count"}],
        "sort_by":0}),
    );
    assert_eq!(out["columns"][2], "sum(qty)");
    assert_eq!(
        out["rows"][0],
        json!(["east", 3, 7, 2, 2.3333333333333335, 4, 1, 3])
    );
    assert_eq!(out["rows"][1][0], "west");
    for (op, value, rows) in [
        ("=", json!("a"), 3),
        ("!=", json!("a"), 1),
        ("contains", json!("A"), 3),
    ] {
        let out = ok(
            &mut s,
            &id,
            "summarize_range",
            json!({"where":[{"column":"product","op":op,"value":value}]}),
        );
        assert_eq!(out["matched_rows"], rows, "{op}");
    }
    for (op, rows) in [(">", 2), (">=", 3), ("<", 1), ("<=", 2)] {
        let out = ok(
            &mut s,
            &id,
            "summarize_range",
            json!({"range":"A1:C100","where":[{"column":"qty","op":op,"value":2}]}),
        );
        assert_eq!(out["matched_rows"], rows, "{op}");
    }
    err(
        &mut s,
        &id,
        "summarize_range",
        json!({"group_by":["zz"]}),
        "headers are",
    );
    err(
        &mut s,
        &id,
        "summarize_range",
        json!({"totals":[{"column":"qty","agg":"x"}]}),
        "unknown aggregate",
    );
    err(
        &mut s,
        &id,
        "summarize_range",
        json!({"where":[{"column":"qty","op":"~","value":1}]}),
        "operator",
    );
}

#[test]
fn seeks_goals() {
    let (mut s, id) = server(|_| {});
    ok(
        &mut s,
        &id,
        "write_range",
        json!({"cell":"A1","values":[[2,"=A1*A1+1"]]}),
    );
    let out = ok(
        &mut s,
        &id,
        "goal_seek",
        json!({"cell":"B1","target":50,"changing_cell":"A1"}),
    );
    assert!((out["value"].as_f64().unwrap() - 7.0).abs() < 1e-6, "{out}");
    err(
        &mut s,
        &id,
        "goal_seek",
        json!({"cell":"A1","target":1,"changing_cell":"C1"}),
        "formula",
    );
    err(
        &mut s,
        &id,
        "goal_seek",
        json!({"cell":"B1","target":0,"changing_cell":"A1"}),
        "no value",
    );
    err(
        &mut s,
        &id,
        "goal_seek",
        json!({"cell":"B1","target":1,"changing_cell":"B1"}),
        "must not",
    );
}

#[test]
fn pages_and_renders_markdown() {
    let (mut s, id) = server(|c| c.max_cells = 6);
    ok(
        &mut s,
        &id,
        "write_range",
        json!({"cell":"A1","values":[["a|b",1],["x",2]]}),
    );
    ok(
        &mut s,
        &id,
        "write_range",
        json!({"cell":"A3","values":[["y",3],["z",4]]}),
    );
    let out = ok(&mut s, &id, "read_range", json!({}));
    assert_eq!(out["range"], "A1:B3");
    assert_eq!(out["next_range"], "A4:B4");
    let out = ok(
        &mut s,
        &id,
        "read_range",
        json!({"range":"A1:B2","max_rows":1,"format":"markdown"}),
    );
    assert_eq!(out["next_range"], "A2:B2");
    assert_eq!(
        out["markdown"],
        "|   | A | B |\n|---|---|---|\n| 1 | a\\|b | 1 |"
    );
    err(
        &mut s,
        &id,
        "read_range",
        json!({"format":"xml"}),
        "unknown format",
    );
    err(
        &mut s,
        &id,
        "read_range",
        json!({"max_rows":0}),
        "greater than zero",
    );
}

#[test]
fn refuses_external_formulas() {
    let (mut s, id) = server(|_| {});
    let bad = "=WEBSERVICE(\"http://example.com\")";
    err(
        &mut s,
        &id,
        "write_range",
        json!({"cell":"A1","values":[[bad]]}),
        "off by default",
    );
    err(
        &mut s,
        &id,
        "set_name",
        json!({"name":"x","refers_to":"[b.xlsx]S!A1"}),
        "another workbook",
    );
    err(
        &mut s,
        &id,
        "add_rule",
        json!({"range":"A1","kind":"conditional_format",
        "format":{"rule":"formula","formula1":bad}}),
        "off by default",
    );
    ok(
        &mut s,
        &id,
        "write_range",
        json!({"cell":"A1","values":[["zzz"]]}),
    );
    err(
        &mut s,
        &id,
        "find_cells",
        json!({"query":"zzz","replace":bad}),
        "off by default",
    );

    let (mut s, id) = server(|c| c.allow_external_formulas = true);
    ok(
        &mut s,
        &id,
        "write_range",
        json!({"cell":"A1","values":[[bad]],"recalculate":false}),
    );
}

#[test]
fn offers_only_chosen_tools() {
    let (mut s, _) = server(|c| c.tools = vec!["create_workbook".into(), "read_range".into()]);
    let list = s
        .handle_message(json!({"jsonrpc":"2.0","id":1,"method":"tools/list"}))
        .unwrap();
    assert_eq!(list["result"]["tools"].as_array().unwrap().len(), 2);
    assert_eq!(
        reply(&mut s, "write_range", json!({}))["error"]["code"],
        -32602
    );
}
