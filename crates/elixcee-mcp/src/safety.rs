//! Checkpoints, forks and diffs, so that an assistant's edits can be
//! reviewed and taken back.

use elixcee::analysis::{self, DiffReport};
use elixcee::reader;
use elixcee::vm::Vm;
use serde_json::{Map, Value, json};

use super::tools::pivot::Extras;
use super::{
    Server, ToolError, ToolResult, opt_str, path_string, req_str, save_workbook_verified, tools,
};

/// Most checkpoints one workbook keeps.
const MAX_CHECKPOINTS: usize = 20;
/// Most cells all checkpoints together hold (a checkpoint is a full copy).
const MAX_CHECKPOINT_CELLS: usize = 5_000_000;
/// How many differences a reply lists.
const MAX_DIFF_LISTED: usize = 200;

/// A diff as JSON, listing at most `limit` changes.
pub(super) fn diff_json(before: &mut Vm, after: &mut Vm, limit: usize) -> Result<Value, ToolError> {
    report_json(analysis::diff(before, after), limit)
}

fn report_json(mut report: DiffReport, limit: usize) -> Result<Value, ToolError> {
    report.changes.truncate(limit);
    let mut value: Value =
        serde_json::from_str(&report.to_json()).map_err(|e| format!("internal error: {e}"))?;
    if let Value::Object(map) = &mut value {
        map.remove("schema_version");
        map.remove("ok");
    }
    Ok(value)
}

fn cell_count(vm: &Vm) -> usize {
    vm.sheet_titles()
        .iter()
        .filter_map(|t| vm.get_sheet_cells(&t.to_lowercase()))
        .map(|cells| cells.len())
        .sum()
}

impl Server {
    pub(super) fn create_checkpoint(&mut self, args: &Map<String, Value>) -> ToolResult {
        let held: usize = self
            .workbooks
            .values()
            .flat_map(|w| &w.checkpoints)
            .map(|(_, vm, _)| cell_count(vm))
            .sum();
        let name = opt_str(args, "name")?.map(str::to_string);
        let workbook = self.workbook_mut(args)?;
        let name = name.unwrap_or_else(|| {
            let taken = |n: &String| workbook.checkpoints.iter().any(|(c, ..)| c == n);
            (1..)
                .map(|i| format!("cp{i}"))
                .find(|n| !taken(n))
                .unwrap_or_default()
        });
        if workbook.checkpoints.iter().any(|(c, ..)| *c == name) {
            return Err(format!("a checkpoint named '{name}' already exists").into());
        }
        if workbook.checkpoints.len() >= MAX_CHECKPOINTS {
            return Err(format!(
                "this workbook already has {MAX_CHECKPOINTS} checkpoints; close it or reuse one"
            )
            .into());
        }
        let cells = cell_count(&workbook.vm);
        if held + cells > MAX_CHECKPOINT_CELLS {
            return Err(format!(
                "checkpoints would hold {} cells, over the limit of {MAX_CHECKPOINT_CELLS}",
                held + cells
            )
            .into());
        }
        workbook
            .checkpoints
            .push((name.clone(), workbook.vm.fork(), workbook.extras.clone()));
        let names: Vec<&String> = workbook.checkpoints.iter().map(|(n, ..)| n).collect();
        Ok(json!({ "ok": true, "checkpoint": name, "checkpoints": names }))
    }

    pub(super) fn rollback(&mut self, args: &Map<String, Value>) -> ToolResult {
        let name = req_str(args, "checkpoint")?.to_string();
        let workbook = self.workbook_mut(args)?;
        let (vm, extras) = checkpoint(&workbook.checkpoints, &name)?;
        let (mut restored, extras) = (vm.fork(), extras.clone());
        let undone = diff_json(&mut restored, &mut workbook.vm, 0)?;
        workbook.vm = restored;
        workbook.extras = extras;
        Ok(json!({ "ok": true, "checkpoint": name, "undone": undone["counts"] }))
    }

    pub(super) fn fork_workbook(&mut self, args: &Map<String, Value>) -> ToolResult {
        self.ensure_capacity()?;
        let from = opt_str(args, "checkpoint")?.map(str::to_string);
        let workbook = self.workbook(args)?;
        let (vm, extras) = match &from {
            Some(name) => checkpoint(&workbook.checkpoints, name)?,
            None => (&workbook.vm, &workbook.extras),
        };
        let (vm, extras) = (vm.fork(), extras.clone());
        let path = workbook.path.clone();
        let id = self.insert(vm, path);
        if let Some(copy) = self.workbooks.get_mut(&id) {
            copy.extras = extras;
        }
        Ok(self.describe(&id))
    }

    pub(super) fn diff_workbook(&mut self, args: &Map<String, Value>) -> ToolResult {
        let against = opt_str(args, "checkpoint")?;
        let other = opt_str(args, "other_workbook_id")?;
        let workbook = self.workbook(args)?;
        let (mut before, described) = match (against, other) {
            (Some(_), Some(_)) => {
                return Err("give checkpoint or other_workbook_id, not both".into());
            }
            (Some(name), None) => (
                checkpoint(&workbook.checkpoints, name)?.0.fork(),
                format!("checkpoint {name}"),
            ),
            (None, Some(id)) => (
                self.workbooks
                    .get(id)
                    .ok_or_else(|| format!("no open workbook '{id}'"))?
                    .vm
                    .fork(),
                id.to_string(),
            ),
            (None, None) => {
                let path = workbook
                    .path
                    .as_ref()
                    .ok_or("this workbook has no file; give checkpoint or other_workbook_id")?;
                let mut vm = Vm::new();
                vm.print_msgbox = false;
                let options = reader::ReadOptions {
                    max_work_units: Some(reader::DEFAULT_READ_MAX_WORK_UNITS),
                    timeout_ms: Some(self.config.max_timeout_ms),
                    cancellation: None,
                    external_links: reader::ExternalLinksPolicy::Preserve,
                    limits: reader::ReadLimits::default(),
                };
                vm.load_workbook_file_with_options(&path_string(path)?, &options)?;
                (vm, "the file on disk".to_string())
            }
        };
        let mut after = workbook.vm.fork();
        let mut report = analysis::diff(&mut before, &mut after);
        // Against the file on disk, also compare what saving now would write.
        let mut package_checked = false;
        if against.is_none() && other.is_none() {
            let path = path_string(workbook.path.as_ref().ok_or("this workbook has no file")?)?;
            let extension = std::path::Path::new(&path)
                .extension()
                .and_then(|e| e.to_str())
                .unwrap_or_default()
                .to_lowercase();
            if matches!(extension.as_str(), "xlsx" | "xlsm") {
                let saved = std::env::temp_dir().join(format!(
                    "elixcee-diff-{}-{}.{extension}",
                    std::process::id(),
                    self.next_id
                ));
                let saved_text = path_string(&saved)?;
                let built = save_workbook_verified(&workbook.vm, &saved_text)
                    .map_err(ToolError::from)
                    .and_then(|()| tools::pivot::apply(&saved, &workbook.extras));
                if built.is_ok() {
                    package_checked = analysis::diff_packages(&mut report, &path, &saved_text);
                }
                let _ = std::fs::remove_file(&saved);
            }
        }
        let mut out = report_json(report, MAX_DIFF_LISTED)?;
        out["package_checked"] = json!(package_checked);
        out["before"] = json!(described);
        Ok(out)
    }
}

pub(super) fn checkpoint<'a>(
    checkpoints: &'a [(String, Vm, Extras)],
    name: &str,
) -> Result<(&'a Vm, &'a Extras), ToolError> {
    checkpoints
        .iter()
        .find(|(n, ..)| n == name)
        .map(|(_, vm, extras)| (vm, extras))
        .ok_or_else(|| {
            let names: Vec<&str> = checkpoints.iter().map(|(n, ..)| n.as_str()).collect();
            format!(
                "no checkpoint '{name}' (there are: {})",
                if names.is_empty() {
                    "none".to_string()
                } else {
                    names.join(", ")
                }
            )
            .into()
        })
}

/// The `tools/list` entries for this module.
pub(super) fn tool_definitions() -> Vec<Value> {
    let workbook_id = json!({ "type": "string", "description": "Id of an open workbook." });
    let checkpoint = json!({ "type": "string", "description": "Checkpoint name." });
    let tool = |name: &str,
                title: &str,
                description: &str,
                properties: Value,
                required: Value,
                read_only: bool| {
        json!({
            "name": name,
            "title": title,
            "description": description,
            "inputSchema": { "type": "object", "properties": properties, "required": required },
            "annotations": { "readOnlyHint": read_only, "destructiveHint": name == "rollback", "openWorldHint": false }
        })
    };
    vec![
        tool(
            "create_checkpoint",
            "Create checkpoint",
            "Remember the workbook as it is now, so that rollback can return to it and \
             diff_workbook can show what changed since. Take one before editing.",
            json!({ "workbook_id": workbook_id, "name": checkpoint }),
            json!(["workbook_id"]),
            false,
        ),
        tool(
            "rollback",
            "Roll back to checkpoint",
            "Restore a checkpoint, discarding later changes. The checkpoint stays.",
            json!({ "workbook_id": workbook_id, "checkpoint": checkpoint }),
            json!(["workbook_id", "checkpoint"]),
            false,
        ),
        tool(
            "fork_workbook",
            "Fork workbook",
            "Copy an open workbook, or one of its checkpoints, under a new workbook_id, to try \
             an alternative without touching the original. Compare the two with diff_workbook.",
            json!({ "workbook_id": workbook_id, "checkpoint": checkpoint }),
            json!(["workbook_id"]),
            false,
        ),
        tool(
            "diff_workbook",
            "Compare workbooks",
            "List what changed: values, formulas, types, number formats, styles, sheets, \
             names, merges, tables and hidden rows or columns, each separately. Compares with \
             a checkpoint, with another open workbook, or (neither given) with the file on \
             disk. A formula change is listed even when its result is the same.",
            json!({
                "workbook_id": workbook_id,
                "checkpoint": checkpoint,
                "other_workbook_id": { "type": "string", "description": "Compare as: other = before, workbook_id = after." }
            }),
            json!(["workbook_id"]),
            true,
        ),
    ]
}
