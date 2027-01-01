//! The editing tools, checked through the saved file.

use elixcee_mcp::{Config, Server};
use serde_json::{Value, json};

struct Fixture {
    server: Server,
    root: std::path::PathBuf,
    id: Value,
}

impl Fixture {
    fn new(name: &str) -> Self {
        let root =
            std::env::temp_dir().join(format!("elixcee-mcp-t-{name}-{}", std::process::id()));
        let _ = std::fs::remove_dir_all(&root);
        std::fs::create_dir_all(&root).unwrap();
        let config = Config::new(std::slice::from_ref(&root)).unwrap();
        let mut server = Server::new(config);
        let id = call(&mut server, "create_workbook", json!({})).0["workbook_id"].clone();
        Fixture { server, root, id }
    }

    fn call(&mut self, name: &str, mut args: Value) -> (Value, bool) {
        if args.get("workbook_id").is_none() {
            args["workbook_id"] = self.id.clone();
        }
        call(&mut self.server, name, args)
    }

    fn ok(&mut self, name: &str, args: Value) -> Value {
        let (value, is_error) = self.call(name, args);
        assert!(!is_error, "{name}: {value}");
        value
    }

    fn err(&mut self, name: &str, args: Value, needle: &str) {
        let (value, is_error) = self.call(name, args);
        assert!(is_error, "{name}: {value}");
        let message = value["error"].as_str().unwrap();
        assert!(
            message.contains(needle),
            "{name}: {message} (wanted {needle})"
        );
    }

    fn values(&mut self, range: &str) -> Value {
        self.ok("read_range", json!({ "range": range }))["values"].clone()
    }

    fn write(&mut self, cell: &str, values: Value) {
        self.ok("write_range", json!({ "cell": cell, "values": values }));
    }

    /// Save, reopen and return the new workbook id.
    fn reopen(&mut self, file: &str) -> Value {
        self.ok("save_workbook", json!({ "path": file }));
        let path = self.root.join(file);
        let valid = call(
            &mut self.server,
            "validate_workbook",
            json!({ "path": path }),
        )
        .0;
        assert_eq!(valid["findings"], json!([]), "{valid}");
        call(&mut self.server, "open_workbook", json!({ "path": path })).0["workbook_id"].clone()
    }
}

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

#[test]
fn sheets() {
    let mut f = Fixture::new("sheets");
    let add = |f: &mut Fixture, args: Value| f.ok("manage_sheets", args)["sheets"].clone();
    add(&mut f, json!({"action":"add","sheet":"Data"}));
    f.write("Data!A1", json!([[1]]));
    add(
        &mut f,
        json!({"action":"copy","sheet":"Data","new_name":"Copy"}),
    );
    add(
        &mut f,
        json!({"action":"rename","sheet":"Copy","new_name":"Backup"}),
    );
    let names = add(&mut f, json!({"action":"move","sheet":"Backup","index":0}));
    assert_eq!(names, json!(["Backup", "Sheet1", "Data"]));
    add(&mut f, json!({"action":"hide","sheet":"Data"}));
    add(&mut f, json!({"action":"show","sheet":"Data"}));
    add(
        &mut f,
        json!({"action":"tab_color","sheet":"Data","color":"#FF0000"}),
    );
    let names = add(&mut f, json!({"action":"delete","sheet":"Sheet1"}));
    assert_eq!(names, json!(["Backup", "Data"]));
    f.err(
        "manage_sheets",
        json!({"action":"add","sheet":"data"}),
        "already exists",
    );
    f.err(
        "manage_sheets",
        json!({"action":"rename","sheet":"Data"}),
        "new_name",
    );
    f.err(
        "manage_sheets",
        json!({"action":"zap","sheet":"Data"}),
        "unknown action",
    );
    let id = f.reopen("sheets.xlsx");
    let read = f.ok("read_range", json!({"workbook_id":id,"range":"Backup!A1"}));
    assert_eq!(read["values"], json!([[1]]));
}

#[test]
fn format_and_layout() {
    let mut f = Fixture::new("format");
    f.write("A1", json!([["Name", "Amount"], ["a", 1234.5]]));
    f.ok(
        "format_range",
        json!({
            "range": "A1:B1",
            "font": {"bold": true, "size": 14, "color": "#112233", "name": "Arial"},
            "fill": "#FFFF00",
            "border": {"all": {"style": "thin"}},
            "alignment": {"horizontal": "center", "wrap_text": true},
            "locked": false,
        }),
    );
    f.ok(
        "format_range",
        json!({"range": "B2", "number_format": "#,##0.00"}),
    );
    f.ok("format_range", json!({"range": "D1:E1", "merge": true}));
    f.ok("format_range", json!({"range": "D1:E1", "merge": false}));
    f.ok("format_range", json!({"range": "F1:G1", "merge": true}));
    f.ok(
        "set_sheet_layout",
        json!({
            "column_widths": {"A": 20, "B:C": 12},
            "row_heights": {"1": 30},
            "hide_columns": "H:I",
            "show_columns": "I",
            "hide_rows": "9:10",
            "show_rows": "10",
            "freeze": "B2",
            "autofilter": "A1:B2",
            "view": {"zoom": 120, "show_grid_lines": false},
            "page_setup": {"orientation": 2},
            "protect": {"password": "x", "allow": ["sort"]},
        }),
    );
    f.err("format_range", json!({"range": "A1"}), "nothing to change");
    f.err(
        "format_range",
        json!({"range": "A1:Z1000", "fill": "#000000"}),
        "limit",
    );
    f.err(
        "format_range",
        json!({"range": "A1", "fill": "red"}),
        "not a color",
    );
    f.err("set_sheet_layout", json!({}), "nothing to change");
    f.err(
        "set_sheet_layout",
        json!({"column_widths": {"A": 999}}),
        "0 to 255",
    );
    f.reopen("format.xlsx");
}

#[test]
fn edit_and_find() {
    let mut f = Fixture::new("edit");
    f.write("A1", json!([["item", "qty"], ["b", 2], ["a", 1], ["c", 3]]));
    f.write("C2", json!([["=B2*10"]]));
    f.ok(
        "edit_range",
        json!({"action":"copy","range":"C2","to":"C3"}),
    );
    assert_eq!(f.values("C3"), json!([[10]]));
    f.ok(
        "edit_range",
        json!({"action":"move","range":"C2:C3","to":"E2"}),
    );
    assert_eq!(f.values("E2:E3"), json!([[20], [10]]));
    f.ok(
        "edit_range",
        json!({"action":"sort","range":"A1:B4","by":[{"column":"A"}],"header":true}),
    );
    assert_eq!(f.values("A2:A4"), json!([["a"], ["b"], ["c"]]));
    f.ok(
        "edit_range",
        json!({"action":"sort","range":"A2:B4","by":[{"column":"B","descending":true}]}),
    );
    assert_eq!(f.values("B2:B4"), json!([[3], [2], [1]]));
    f.ok("manage_sheets", json!({"action":"add","sheet":"Other"}));
    f.ok(
        "edit_range",
        json!({"action":"copy","range":"A1:B2","to":"Other!A1"}),
    );
    assert_eq!(f.values("Other!A1:B2"), json!([["item", "qty"], ["c", 3]]));
    f.ok("edit_range", json!({"action":"clear","range":"A1:B1"}));
    assert_eq!(f.values("A1:B1"), json!([[null, null]]));
    f.ok(
        "edit_range",
        json!({"action":"clear","range":"A2","what":"all"}),
    );

    let found = f.ok("find_cells", json!({"query":"C","sheet":"Sheet1"}));
    assert_eq!(found["replaced"], 0);
    let changed = f.ok("find_cells", json!({"query":"b","replace":"B!"}));
    assert!(changed["replaced"].as_u64().unwrap() >= 1, "{changed}");
    let formulas = f.ok(
        "find_cells",
        json!({"query":"*10","replace":"*100","in_formulas":true}),
    );
    assert!(formulas["replaced"].as_u64().unwrap() >= 1, "{formulas}");

    f.err(
        "edit_range",
        json!({"action":"sort","range":"A1:B2"}),
        "sort needs by",
    );
    f.err(
        "edit_range",
        json!({"action":"sort","range":"A1:B2","by":[{"column":"Z"}]}),
        "not in",
    );
    f.err(
        "edit_range",
        json!({"action":"move","range":"A1","to":"Other!A1"}),
        "one sheet",
    );
    f.err(
        "edit_range",
        json!({"action":"copy","range":"A1:B2","to":"XFD1"}),
        "edge",
    );
}

#[test]
fn rules_tables_names_notes() {
    let mut f = Fixture::new("rules");
    f.write("A1", json!([["kind", "score"], ["x", 1], ["y", 2]]));
    f.ok(
        "add_rule",
        json!({"range":"A2:A3","kind":"validation",
        "validation":{"type":"list","formula1":"\"x,y\"","prompt":"pick","error":"no"}}),
    );
    for format in [
        json!({"rule":"cell_is","operator":"greaterThan","formula1":"1","fill_color":"#FF0000"}),
        json!({"rule":"formula","formula1":"=$B2>1","bold":true}),
        json!({"rule":"contains_text","text":"x","italic":true}),
        json!({"rule":"duplicates","underline":true}),
        json!({"rule":"unique","font_color":"#00FF00"}),
        json!({"rule":"top","rank":1,"bold":true}),
        json!({"rule":"below_average","bold":true}),
        json!({"rule":"color_scale","colors":["#FF0000","#00FF00"]}),
        json!({"rule":"data_bar"}),
    ] {
        f.ok(
            "add_rule",
            json!({"range":"B2:B3","kind":"conditional_format","format":format}),
        );
    }
    f.ok(
        "set_table",
        json!({"range":"A1:B3","name":"Scores","style":"TableStyleMedium2"}),
    );
    f.ok(
        "set_name",
        json!({"name":"Total","refers_to":"Sheet1!$B$2:$B$3"}),
    );
    f.write("D1", json!([["=SUM(Total)"]]));
    assert_eq!(f.values("D1"), json!([[3]]));
    f.ok(
        "set_note",
        json!({"cell":"A1","comment":"hi","author":"me","url":"https://example.com","tooltip":"t"}),
    );
    f.ok("set_note", json!({"cell":"B1","location":"Sheet1!A1"}));
    f.err(
        "set_note",
        json!({"cell":"A1","url":"file:///etc/passwd"}),
        "must start with",
    );
    f.err("set_note", json!({"cell":"A1"}), "give comment");
    f.err("set_name", json!({"name":"nope"}), "no defined name");
    f.err(
        "set_table",
        json!({"range":"A1:B3","name":"Again"}),
        "overlaps",
    );
    f.err(
        "add_rule",
        json!({"range":"A1","kind":"validation","validation":{"type":"odd"}}),
        "unknown validation",
    );
    f.err(
        "add_rule",
        json!({"range":"A1","kind":"conditional_format","format":{"rule":"odd"}}),
        "unknown format",
    );
    f.reopen("rules.xlsx");
    f.ok("set_name", json!({"name":"Total"}));
}
