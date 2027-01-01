//! PivotTables and sparklines in the saved package.

use elixcee_mcp::{Config, Server};
use serde_json::{Value, json};

fn reply(server: &mut Server, name: &str, args: Value) -> Value {
    server
        .handle_message(json!({
            "jsonrpc": "2.0", "id": 1, "method": "tools/call",
            "params": { "name": name, "arguments": args },
        }))
        .unwrap()["result"]
        .clone()
}

fn ok(server: &mut Server, name: &str, args: Value) -> Value {
    let result = reply(server, name, args);
    assert_eq!(result["isError"], false, "{name}: {result}");
    result["structuredContent"].clone()
}

fn err(server: &mut Server, name: &str, args: Value, needle: &str) {
    let result = reply(server, name, args);
    assert_eq!(result["isError"], true, "{name}: {result}");
    let message = result["structuredContent"]["error"].as_str().unwrap();
    assert!(message.contains(needle), "{name}: {message}");
}

#[test]
fn pivot_and_sparklines_survive_save_and_reopen() {
    let root = std::env::temp_dir().join(format!("elixcee-mcp-pv-{}", std::process::id()));
    let _ = std::fs::remove_dir_all(&root);
    std::fs::create_dir_all(&root).unwrap();
    let mut s = Server::new(Config::new(std::slice::from_ref(&root)).unwrap());
    let id = ok(&mut s, "create_workbook", json!({}))["workbook_id"].clone();
    ok(
        &mut s,
        "write_range",
        json!({"workbook_id":id,"cell":"A1","values":[
        ["region","q1","q2"],["east",1,2],["west",3,4],["East",5,6]]}),
    );
    let out = ok(
        &mut s,
        "create_pivot_table",
        json!({"workbook_id":id,"source":"A1:C4",
        "row_field":"region","target":"Sum!A1",
        "values":[{"column":"q1"},{"column":"q2","agg":"max"},{"column":"q1","agg":"count"},
                  {"column":"q1","agg":"average"},{"column":"q1","agg":"min"}]}),
    );
    assert_eq!(out["items"], 2);
    let cells = ok(
        &mut s,
        "read_range",
        json!({"workbook_id":id,"range":"Sum!A2:C4"}),
    )["values"]
        .clone();
    assert_eq!(
        cells,
        json!([["east", 6, 6], ["west", 3, 4], ["Grand Total", 9, 6]])
    );
    ok(
        &mut s,
        "add_sparklines",
        json!({"workbook_id":id,"data":"B2:C4","location":"D2:D4"}),
    );
    ok(
        &mut s,
        "add_sparklines",
        json!({"workbook_id":id,"data":"B2:C4","location":"B6:C6","type":"column"}),
    );
    err(
        &mut s,
        "add_sparklines",
        json!({"workbook_id":id,"data":"B2:C4","location":"D2:D3"}),
        "one column",
    );
    err(
        &mut s,
        "create_pivot_table",
        json!({"workbook_id":id,"source":"A1:C4","row_field":"zz",
        "target":"X!A1","values":[{"column":"q1"}]}),
        "headers are",
    );
    err(
        &mut s,
        "create_pivot_table",
        json!({"workbook_id":id,"source":"A1:C4","row_field":"region",
        "target":"Sum!A1","values":[{"column":"q1"}]}),
        "not empty",
    );
    err(
        &mut s,
        "save_workbook",
        json!({"workbook_id":id,"path":"p.csv"}),
        ".xlsx and .xlsm only",
    );
    ok(
        &mut s,
        "save_workbook",
        json!({"workbook_id":id,"path":"p.xlsx"}),
    );
    let path = root.join("p.xlsx");
    let findings = ok(&mut s, "validate_workbook", json!({"path":path}));
    assert_eq!(findings["findings"], json!([]), "{findings}");
    let again = ok(&mut s, "open_workbook", json!({"path":path}))["workbook_id"].clone();
    ok(
        &mut s,
        "save_workbook",
        json!({"workbook_id":again,"path":"q.xlsx"}),
    );
    let mut names = Vec::new();
    let mut zip = zip::ZipArchive::new(std::fs::File::open(root.join("q.xlsx")).unwrap()).unwrap();
    for i in 0..zip.len() {
        names.push(zip.by_index(i).unwrap().name().unwrap().into_owned());
    }
    assert!(
        names.iter().any(|n| n == "xl/pivotTables/pivotTable1.xml"),
        "{names:?}"
    );
}

#[test]
fn rollback_and_fork_keep_pending_pivots_in_step() {
    let mut s = Server::new(Config::new(&[std::env::temp_dir()]).unwrap());
    let id = ok(&mut s, "create_workbook", json!({}))["workbook_id"].clone();
    ok(
        &mut s,
        "write_range",
        json!({"workbook_id":id,"cell":"A1","values":[["k","v"],["a",1]]}),
    );
    ok(&mut s, "create_checkpoint", json!({"workbook_id":id}));
    ok(
        &mut s,
        "create_pivot_table",
        json!({"workbook_id":id,"source":"A1:B2","row_field":"k",
               "values":[{"column":"v"}],"target":"Sum!A1"}),
    );
    let insert = json!({"workbook_id":id,"operation":"insert_rows","index":1});
    err(
        &mut s,
        "edit_structure",
        insert.clone(),
        "save the workbook first",
    );
    ok(
        &mut s,
        "rollback",
        json!({"workbook_id":id,"checkpoint":"cp1"}),
    );
    ok(&mut s, "edit_structure", insert);
}
