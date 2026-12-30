//! End-to-end tests: drive the real `elixcee-mcp` binary over stdio the way
//! an MCP client does.

use std::io::{BufRead, BufReader, Write};
use std::path::{Path, PathBuf};
use std::process::{Child, ChildStdin, ChildStdout, Command, Stdio};

use serde_json::{Value, json};

struct Client {
    child: Child,
    stdin: Option<ChildStdin>,
    stdout: BufReader<ChildStdout>,
    next_id: u64,
}

impl Client {
    fn start(root: &Path, extra: &[&str]) -> Client {
        let mut child = Command::new(env!("CARGO_BIN_EXE_elixcee-mcp"))
            .arg("--root")
            .arg(root)
            .args(extra)
            .stdin(Stdio::piped())
            .stdout(Stdio::piped())
            .stderr(Stdio::inherit())
            .spawn()
            .expect("start elixcee-mcp");
        let stdin = child.stdin.take();
        let stdout = BufReader::new(child.stdout.take().unwrap());
        let mut client = Client {
            child,
            stdin,
            stdout,
            next_id: 1,
        };
        let init = client.request(
            "initialize",
            json!({
                "protocolVersion": "2025-06-18",
                "capabilities": {},
                "clientInfo": { "name": "test", "version": "0" }
            }),
        );
        assert_eq!(init["result"]["protocolVersion"], "2025-06-18");
        assert_eq!(init["result"]["serverInfo"]["name"], "elixcee-mcp");
        client.notify("notifications/initialized");
        client
    }

    fn send(&mut self, message: &Value) {
        let stdin = self.stdin.as_mut().unwrap();
        writeln!(stdin, "{message}").unwrap();
        stdin.flush().unwrap();
    }

    fn notify(&mut self, method: &str) {
        self.send(&json!({ "jsonrpc": "2.0", "method": method }));
    }

    fn request(&mut self, method: &str, params: Value) -> Value {
        let id = self.next_id;
        self.next_id += 1;
        self.send(&json!({ "jsonrpc": "2.0", "id": id, "method": method, "params": params }));
        let mut line = String::new();
        self.stdout.read_line(&mut line).unwrap();
        let reply: Value = serde_json::from_str(&line).expect("reply is JSON");
        assert_eq!(reply["id"], id, "reply matches request: {reply}");
        reply
    }

    /// Call a tool; returns (structuredContent, isError).
    fn call(&mut self, name: &str, arguments: Value) -> (Value, bool) {
        let reply = self.request(
            "tools/call",
            json!({ "name": name, "arguments": arguments }),
        );
        let result = &reply["result"];
        assert!(result.is_object(), "tools/call {name} failed: {reply}");
        let text = result["content"][0]["text"].as_str().unwrap();
        let parsed: Value = serde_json::from_str(text).unwrap();
        assert_eq!(parsed, result["structuredContent"]);
        (parsed, result["isError"].as_bool().unwrap())
    }

    fn ok(&mut self, name: &str, arguments: Value) -> Value {
        let (value, is_error) = self.call(name, arguments);
        assert!(!is_error, "{name} failed: {value}");
        value
    }
}

impl Drop for Client {
    fn drop(&mut self) {
        // Closing stdin ends the server normally.
        drop(self.stdin.take());
        let _ = self.child.wait();
    }
}

fn temp_root(name: &str) -> PathBuf {
    let dir = std::env::temp_dir().join(format!("elixcee-mcp-{}-{}", name, std::process::id()));
    let _ = std::fs::remove_dir_all(&dir);
    std::fs::create_dir_all(&dir).unwrap();
    dir
}

#[test]
fn lists_tools_and_answers_ping() {
    let root = temp_root("list");
    let mut client = Client::start(&root, &[]);
    let tools = client.request("tools/list", json!({}));
    let names: Vec<&str> = tools["result"]["tools"]
        .as_array()
        .unwrap()
        .iter()
        .map(|t| t["name"].as_str().unwrap())
        .collect();
    for expected in [
        "open_workbook",
        "read_range",
        "write_range",
        "recalculate",
        "run_vba",
        "check_vba",
        "save_workbook",
    ] {
        assert!(names.contains(&expected), "missing {expected}: {names:?}");
    }
    assert_eq!(client.request("ping", json!({}))["result"], json!({}));
    let unknown = client.request("no/such", json!({}));
    assert_eq!(unknown["error"]["code"], -32601);
}

#[test]
fn edits_recalculates_saves_and_reopens() {
    let root = temp_root("edit");
    let mut client = Client::start(&root, &[]);
    let created = client.ok("create_workbook", json!({ "sheets": ["Data", "Summary"] }));
    let id = created["workbook_id"].as_str().unwrap().to_string();
    let sheets: Vec<&str> = created["sheets"]
        .as_array()
        .unwrap()
        .iter()
        .map(|s| s["name"].as_str().unwrap())
        .collect();
    assert_eq!(sheets, ["Data", "Summary"]);

    client.ok(
        "write_range",
        json!({ "workbook_id": id, "cell": "A1", "values": [[1, 2], [3, "=A1+B1+A2"]] }),
    );
    client.ok(
        "write_range",
        json!({ "workbook_id": id, "cell": "Summary!B2", "values": [["=SUM(Data!A1:B2)", "'=not a formula"]] }),
    );
    let read = client.ok(
        "read_range",
        json!({ "workbook_id": id, "range": "A1:B2", "include_formulas": true }),
    );
    assert_eq!(read["values"], json!([[1, 2], [3, 6]]));
    assert_eq!(read["formulas"], json!([[null, null], [null, "=A1+B1+A2"]]));
    let summary = client.ok(
        "read_range",
        json!({ "workbook_id": id, "sheet": "Summary" }),
    );
    assert_eq!(summary["range"], "A1:C2");
    assert_eq!(summary["values"][1], json!([null, 12, "=not a formula"]));

    // Changing an input updates dependents after the automatic recalc.
    client.ok(
        "write_range",
        json!({ "workbook_id": id, "cell": "A1", "values": [[10]] }),
    );
    let summary = client.ok(
        "read_range",
        json!({ "workbook_id": id, "range": "Summary!B2" }),
    );
    assert_eq!(summary["values"], json!([[30]]));

    let saved = client.ok(
        "save_workbook",
        json!({ "workbook_id": id, "path": "out.xlsx" }),
    );
    assert!(root.join("out.xlsx").exists(), "{saved}");
    let (again, is_error) = client.call(
        "save_workbook",
        json!({ "workbook_id": id, "path": "out.xlsx" }),
    );
    assert!(
        is_error && again["error"].as_str().unwrap().contains("overwrite"),
        "{again}"
    );
    client.ok(
        "save_workbook",
        json!({ "workbook_id": id, "path": "out.xlsx", "overwrite": true }),
    );

    let opened = client.ok(
        "open_workbook",
        json!({ "path": "out.xlsx", "sheet": "Summary" }),
    );
    assert_eq!(opened["active_sheet"], "Summary");
    let reopened = opened["workbook_id"].as_str().unwrap();
    let value = client.ok(
        "read_range",
        json!({ "workbook_id": reopened, "range": "B2" }),
    );
    assert_eq!(value["values"], json!([[30]]));
    let listed = client.ok("list_workbooks", json!({}));
    assert_eq!(listed["workbooks"].as_array().unwrap().len(), 2);

    let checked = client.ok("validate_workbook", json!({ "path": "out.xlsx" }));
    assert_eq!(checked["ok"], true, "{checked}");
}

#[test]
fn runs_vba_on_a_copy_and_keeps_only_successful_changes() {
    let root = temp_root("vba");
    let mut client = Client::start(&root, &[]);
    let id = client.ok("create_workbook", json!({}))["workbook_id"]
        .as_str()
        .unwrap()
        .to_string();
    let code = "Sub Fill()\n  Dim i As Integer\n  For i = 1 To 3\n    Cells(i, 1).Value = i * 10\n  Next i\n  Range(\"B1\").Formula = \"=SUM(A1:A3)\"\n  Debug.Print \"done\"\nEnd Sub\n\nSub Boom()\n  Range(\"A1\").Value = 999\n  Err.Raise 5\nEnd Sub\n";
    let ran = client.ok(
        "run_vba",
        json!({ "workbook_id": id, "code": code, "macro": "Fill" }),
    );
    assert_eq!(ran["changed_count"], 4, "{ran}");
    let read = client.ok("read_range", json!({ "workbook_id": id, "range": "A1:B3" }));
    assert_eq!(read["values"], json!([[10, 60], [20, null], [30, null]]));

    let (failed, is_error) = client.call(
        "run_vba",
        json!({ "workbook_id": id, "code": code, "macro": "Boom" }),
    );
    assert!(is_error, "{failed}");
    assert_eq!(failed["workbook_changed"], false);
    let read = client.ok("read_range", json!({ "workbook_id": id, "range": "A1" }));
    assert_eq!(read["values"], json!([[10]]), "failed macro left no trace");

    let (parse, is_error) = client.call("run_vba", json!({ "code": "Sub X(\n", "macro": "X" }));
    assert!(is_error);
    assert_eq!(parse["termination_class"], "parse_error");

    let (slow, is_error) = client.call(
        "run_vba",
        json!({ "code": "Sub Spin()\n  Do\n  Loop\nEnd Sub\n", "macro": "Spin", "timeout_ms": 200 }),
    );
    assert!(is_error);
    // Whichever guard trips first: the time limit or the VM's instruction budget.
    assert!(
        matches!(
            slow["termination_class"].as_str(),
            Some("timeout" | "limit_exceeded")
        ),
        "{slow}"
    );

    let checked = client.ok("check_vba", json!({ "code": code, "entry": "Missing" }));
    assert_eq!(checked["ok"], false, "{checked}");
}

#[test]
fn stays_inside_its_roots() {
    let root = temp_root("roots");
    let outside = temp_root("roots-outside");
    let mut client = Client::start(&root, &[]);
    let id = client.ok("create_workbook", json!({}))["workbook_id"]
        .as_str()
        .unwrap()
        .to_string();
    let escape = outside.join("x.xlsx");
    for path in ["../x.xlsx".to_string(), escape.display().to_string()] {
        let (error, is_error) =
            client.call("save_workbook", json!({ "workbook_id": id, "path": path }));
        assert!(is_error, "{error}");
    }
    assert!(!escape.exists());
    let (error, is_error) = client.call("open_workbook", json!({ "path": "/etc/hostname" }));
    assert!(is_error, "{error}");
    let (error, is_error) = client.call(
        "save_workbook",
        json!({ "workbook_id": id, "path": "notes.txt" }),
    );
    assert!(is_error, "{error}");
}

#[test]
fn read_only_mode_hides_save() {
    let root = temp_root("ro");
    let mut client = Client::start(&root, &["--read-only"]);
    let tools = client.request("tools/list", json!({}));
    assert!(
        !tools["result"]["tools"]
            .as_array()
            .unwrap()
            .iter()
            .any(|t| t["name"] == "save_workbook")
    );
    let reply = client.request(
        "tools/call",
        json!({ "name": "save_workbook", "arguments": { "workbook_id": "wb1", "path": "a.xlsx" } }),
    );
    assert_eq!(reply["error"]["code"], -32602);
}

fn run(args: &[&str], input: &str) -> std::process::Output {
    let mut child = Command::new(env!("CARGO_BIN_EXE_elixcee-mcp"))
        .args(args)
        .stdin(Stdio::piped())
        .stdout(Stdio::piped())
        .stderr(Stdio::piped())
        .spawn()
        .unwrap();
    // The server may exit on a bad option before reading anything.
    let _ = child.stdin.take().unwrap().write_all(input.as_bytes());
    child.wait_with_output().unwrap()
}

#[test]
fn command_line_options() {
    let version = run(&["--version"], "");
    assert!(String::from_utf8_lossy(&version.stdout).starts_with("elixcee-mcp "));
    let help = run(&["-h"], "");
    assert!(String::from_utf8_lossy(&help.stdout).contains("--read-only"));
    for bad in [
        &["--nope"][..],
        &["--root"],
        &["--root="],
        &["--read-only=yes"],
        &["--max-cells", "0"],
        &["--timeout-ms", "x"],
        &["--root", "/no/such/folder/here"],
    ] {
        let out = run(bad, "");
        assert_eq!(out.status.code(), Some(2), "{bad:?}");
        assert!(String::from_utf8_lossy(&out.stderr).starts_with("elixcee-mcp: "));
    }
    let root = temp_root("registry-root");
    let root_flag = format!("--root={}", root.display());
    let out = run(
        &["--read-only", &root_flag],
        "{\"jsonrpc\":\"2.0\",\"id\":1,\"method\":\"tools/list\"}\n",
    );
    assert!(out.status.success());
    let reply: Value = serde_json::from_slice(&out.stdout).unwrap();
    let tools = reply["result"]["tools"].as_array().unwrap();
    assert!(tools.iter().any(|t| t["name"] == "read_range"));
    assert!(!tools.iter().any(|t| t["name"] == "save_workbook"));
    // MCPB clients fill in a checkbox as "true" or "false".
    for (flag, can_save) in [("--read-only=true", false), ("--read-only=false", true)] {
        let out = run(
            &[&root_flag, flag],
            "{\"jsonrpc\":\"2.0\",\"id\":1,\"method\":\"tools/list\"}\n",
        );
        assert!(out.status.success());
        let listed = String::from_utf8_lossy(&out.stdout).contains("\"save_workbook\"");
        assert_eq!(listed, can_save, "{flag}");
    }
    // Defaults to the current directory; blank lines are ignored.
    let out = run(
        &[
            "--max-cells",
            "5",
            "--timeout-ms",
            "120000",
            "--max-workbooks",
            "2",
        ],
        "\n  \n{\"jsonrpc\":\"2.0\",\"id\":1,\"method\":\"ping\"}\n",
    );
    assert!(out.status.success());
    assert!(String::from_utf8_lossy(&out.stdout).contains("\"id\":1"));
}

#[test]
fn unreadable_input_ends_with_an_error() {
    let mut child = Command::new(env!("CARGO_BIN_EXE_elixcee-mcp"))
        .stdin(Stdio::piped())
        .stdout(Stdio::null())
        .stderr(Stdio::piped())
        .spawn()
        .unwrap();
    child
        .stdin
        .take()
        .unwrap()
        .write_all(&[0xff, b'\n'])
        .unwrap();
    let out = child.wait_with_output().unwrap();
    assert_eq!(out.status.code(), Some(2));
}
