//! Charts, pictures and stored VBA.

use elixcee_mcp::{Config, Server};
use serde_json::{Value, json};

fn server(name: &str) -> (Server, std::path::PathBuf) {
    let root = std::env::temp_dir().join(format!("elixcee-mcp-m-{name}-{}", std::process::id()));
    let _ = std::fs::remove_dir_all(&root);
    std::fs::create_dir_all(&root).unwrap();
    let config = Config::new(std::slice::from_ref(&root)).unwrap();
    (Server::new(config), root)
}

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

/// A 1x1 PNG.
const PNG: &[u8] = &[
    0x89, b'P', b'N', b'G', 13, 10, 26, 10, 0, 0, 0, 13, b'I', b'H', b'D', b'R', 0, 0, 0, 1, 0, 0,
    0, 1, 8, 6, 0, 0, 0, 0x1f, 0x15, 0xc4, 0x89, 0, 0, 0, 10, b'I', b'D', b'A', b'T', 0x78, 0x9c,
    0x63, 0, 1, 0, 0, 5, 0, 1, 0x0d, 0x0a, 0x2d, 0xb4, 0, 0, 0, 0, b'I', b'E', b'N', b'D', 0xae,
    0x42, 0x60, 0x82,
];

#[test]
fn charts_and_pictures() {
    let (mut s, root) = server("charts");
    std::fs::write(root.join("p.png"), PNG).unwrap();
    let id = ok(&mut s, "create_workbook", json!({}))["workbook_id"].clone();
    ok(
        &mut s,
        "write_range",
        json!({"workbook_id":id,"cell":"A1",
        "values":[["m","v"],["a",1],["b",2]]}),
    );
    for kind in ["bar", "line", "pie"] {
        ok(
            &mut s,
            "add_chart",
            json!({"workbook_id":id,"type":kind,"anchor":"E2","title":"T",
            "series":[{"values":"B2:B3","categories":"Sheet1!A2:A3","name":"v"}]}),
        );
    }
    ok(
        &mut s,
        "insert_image",
        json!({"workbook_id":id,"path":"p.png","cell":"B8","width_px":10}),
    );
    err(
        &mut s,
        "add_chart",
        json!({"workbook_id":id,"type":"odd","anchor":"E2",
        "series":[{"values":"B2:B3"}]}),
        "chart_type",
    );
    err(
        &mut s,
        "add_chart",
        json!({"workbook_id":id,"type":"bar","anchor":"E2","series":[]}),
        "1 to 50",
    );
    err(&mut s, "read_images", json!({"workbook_id":id}), "no file");
    ok(
        &mut s,
        "save_workbook",
        json!({"workbook_id":id,"path":"c.xlsx"}),
    );
    let path = root.join("c.xlsx");
    assert_eq!(
        ok(&mut s, "validate_workbook", json!({"path":path}))["findings"],
        json!([])
    );
    let result = reply(&mut s, "read_images", json!({"workbook_id":id}));
    assert_eq!(result["structuredContent"]["total"], 1, "{result}");
    assert_eq!(result["structuredContent"]["returned"][0]["cell"], "B8");
    assert_eq!(result["content"][1]["type"], "image");
    assert_eq!(result["content"][1]["mimeType"], "image/png");
    assert!(result["structuredContent"].get("_images").is_none());
}

#[test]
fn stored_vba() {
    let (mut s, root) = server("vba");
    let fixture = concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/../../compat/oracle-excel-com/fixtures/pristine/fixture2_vba_macro.xlsm"
    );
    std::fs::copy(fixture, root.join("m.xlsm")).unwrap();
    let id = ok(&mut s, "open_workbook", json!({"path":"m.xlsm"}))["workbook_id"].clone();
    let modules = ok(&mut s, "read_vba", json!({"workbook_id":id}))["modules"].clone();
    let standard = modules
        .as_array()
        .unwrap()
        .iter()
        .find(|m| m["source"].as_str().unwrap().contains("Sub "))
        .unwrap_or_else(|| panic!("{modules}"))
        .clone();
    let source = standard["source"].as_str().unwrap();
    let name = source
        .lines()
        .find_map(|l| {
            l.trim()
                .strip_prefix("Sub ")
                .or(l.trim().strip_prefix("Public Sub "))
        })
        .unwrap_or_else(|| panic!("{source}"))
        .split('(')
        .next()
        .unwrap()
        .to_string();
    ok(&mut s, "run_vba", json!({"workbook_id":id,"macro":name}));
    err(
        &mut s,
        "read_vba",
        json!({"workbook_id":id,"module":"nope"}),
        "no such module",
    );
    err(&mut s, "run_vba", json!({"macro":"x"}), "give code");
    let empty = ok(&mut s, "create_workbook", json!({}))["workbook_id"].clone();
    err(
        &mut s,
        "run_vba",
        json!({"workbook_id":empty,"macro":"x"}),
        "no file",
    );
}
