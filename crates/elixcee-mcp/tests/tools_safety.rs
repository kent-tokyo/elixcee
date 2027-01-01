//! Checkpoints, rollback, forks and diffs.

use elixcee_mcp::{Config, Server};
use serde_json::{Value, json};

fn call(server: &mut Server, name: &str, args: Value) -> (Value, bool) {
    let reply = server
        .handle_message(json!({
            "jsonrpc": "2.0", "id": 1, "method": "tools/call",
            "params": { "name": name, "arguments": args },
        }))
        .unwrap();
    let result = &reply["result"];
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

#[test]
fn edits_can_be_reviewed_and_taken_back() {
    let dir = std::env::temp_dir().join(format!("elixcee-mcp-safety-{}", std::process::id()));
    std::fs::create_dir_all(&dir).unwrap();
    let mut s = Server::new(Config::new(std::slice::from_ref(&dir)).unwrap());
    let id = ok(&mut s, "create_workbook", json!({}))["workbook_id"].clone();
    ok(
        &mut s,
        "write_range",
        json!({"workbook_id": id, "cell": "A1", "values": [[2, "=A1*2"]]}),
    );
    ok(&mut s, "create_checkpoint", json!({"workbook_id": id}));

    // Same result, different formula.
    let written = ok(
        &mut s,
        "write_range",
        json!({"workbook_id": id, "cell": "B1", "values": [["=A1+2"]]}),
    );
    assert_eq!(written["changes"]["counts"], json!({"formula": 1}));
    let diff = ok(
        &mut s,
        "diff_workbook",
        json!({"workbook_id": id, "checkpoint": "cp1"}),
    );
    assert_eq!(diff["changes"][0]["before"], "=A1*2");
    assert_eq!(diff["changes"][0]["after"], "=A1+2");

    let fork = ok(
        &mut s,
        "fork_workbook",
        json!({"workbook_id": id, "checkpoint": "cp1"}),
    )["workbook_id"]
        .clone();
    let between = ok(
        &mut s,
        "diff_workbook",
        json!({"workbook_id": id, "other_workbook_id": fork}),
    );
    assert_eq!(between["total"], 1);

    let undone = ok(
        &mut s,
        "rollback",
        json!({"workbook_id": id, "checkpoint": "cp1"}),
    );
    assert_eq!(undone["undone"], json!({"formula": 1}));
    let same = ok(
        &mut s,
        "diff_workbook",
        json!({"workbook_id": id, "checkpoint": "cp1"}),
    );
    assert_eq!(same["total"], 0);

    for (args, needle) in [
        (
            json!({"workbook_id": id, "checkpoint": "nope"}),
            "there are: cp1",
        ),
        (json!({"workbook_id": id}), "has no file"),
    ] {
        let (value, is_error) = call(&mut s, "diff_workbook", args);
        assert!(
            is_error && value["error"].as_str().unwrap().contains(needle),
            "{value}"
        );
    }
    let run = ok(
        &mut s,
        "run_vba",
        json!({"workbook_id": id, "macro": "M", "code": "Sub M()\nRange(\"B1\").Formula = \"=A1+2\"\nEnd Sub"}),
    );
    assert_eq!(run["changed_count"], 0);
    assert_eq!(run["diff"]["counts"], json!({"formula": 1}));
    let _ = std::fs::remove_dir_all(&dir);
}

#[test]
fn structure_is_inspected_edited_and_verified() {
    let dir = std::env::temp_dir().join(format!("elixcee-mcp-review-{}", std::process::id()));
    std::fs::create_dir_all(&dir).unwrap();
    let mut s = Server::new(Config::new(std::slice::from_ref(&dir)).unwrap());
    let id = ok(&mut s, "create_workbook", json!({}))["workbook_id"].clone();
    ok(
        &mut s,
        "write_range",
        json!({"workbook_id": id, "cell": "A1", "values": [
            ["item", "qty"], ["a", 1], ["b", 2], [null, "=SUM(B2:B3)"]
        ]}),
    );
    let outline = ok(&mut s, "inspect_workbook", json!({"workbook_id": id}));
    assert_eq!(outline["sheets"][0]["blocks"][0]["total_row"], 4);
    let trace = ok(
        &mut s,
        "trace_cell",
        json!({"workbook_id": id, "cell": "B2"}),
    );
    assert_eq!(trace["dependents"][0]["at"], "B4");
    let audit = ok(&mut s, "audit_workbook", json!({"workbook_id": id}));
    assert_eq!(audit["total"], 0);
    ok(&mut s, "create_checkpoint", json!({"workbook_id": id}));

    // A row just above the total would be left out of it.
    let insert = json!({"workbook_id": id, "operation": "insert_rows", "index": 4});
    let (refused, is_error) = call(&mut s, "edit_structure", insert.clone());
    assert!(is_error);
    assert_eq!(
        refused["impact"]["warnings"][0]["code"],
        "insert_at_range_edge"
    );
    let mut preview = insert.clone();
    preview["dry_run"] = json!(true);
    assert_eq!(ok(&mut s, "edit_structure", preview)["applied"], false);
    let inside = ok(
        &mut s,
        "edit_structure",
        json!({"workbook_id": id, "operation": "insert_rows", "index": 3}),
    );
    assert_eq!(inside["applied"], true);

    let checked = ok(
        &mut s,
        "verify_workbook",
        json!({"workbook_id": id, "no_errors": true, "expect": [
            {"cell": "B5", "value": 3, "formula": "=SUM(B2:B4)"}
        ]}),
    );
    assert_eq!(checked["passed"], true, "{checked}");
    ok(
        &mut s,
        "rollback",
        json!({"workbook_id": id, "checkpoint": "cp1"}),
    );
    ok(
        &mut s,
        "write_range",
        json!({"workbook_id": id, "cell": "B2", "values": [[10]]}),
    );
    let verdict = |s: &mut Server, allowed: Value| {
        ok(
            s,
            "verify_workbook",
            json!({"workbook_id": id, "checkpoint": "cp1", "allowed_changes": allowed}),
        )
    };
    assert_eq!(verdict(&mut s, json!(["B2"]))["passed"], true);
    assert_eq!(verdict(&mut s, json!([]))["failures"][0]["at"], "B2");
    let _ = std::fs::remove_dir_all(&dir);
}

#[test]
fn formulas_are_suggested_from_the_column() {
    let dir = std::env::temp_dir().join(format!("elixcee-mcp-suggest-{}", std::process::id()));
    std::fs::create_dir_all(&dir).unwrap();
    let mut s = Server::new(Config::new(std::slice::from_ref(&dir)).unwrap());
    let id = ok(&mut s, "create_workbook", json!({}))["workbook_id"].clone();
    ok(
        &mut s,
        "write_range",
        json!({"workbook_id": id, "cell": "A1", "values": [[1, "=A1*2"], [2, "=A2*2"], [3]]}),
    );
    let found = ok(
        &mut s,
        "suggest_formula",
        json!({"workbook_id": id, "cell": "B3"}),
    );
    assert_eq!(found["suggestions"][0]["formula"], "=A3*2");
    assert!(found["context"].as_str().unwrap().contains("B2:=A2*2"));
    let _ = std::fs::remove_dir_all(&dir);
}
