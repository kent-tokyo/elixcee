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
