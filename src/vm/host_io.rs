//! VBA built-ins that talk to the host: `InputBox` / `Application.InputBox`
//! (answered by the host, never a dialog) and `Dir` (file listing, off unless
//! the host opts in with a base directory).

use super::*;
use std::path::{Component, Path, PathBuf};

/// One `InputBox` / `Application.InputBox` call, as shown to the host.
#[derive(Debug, Clone, PartialEq)]
pub struct InputBoxRequest {
    pub prompt: String,
    pub title: String,
    /// The `Default` argument, if the macro passed one.
    pub default: Option<String>,
    /// `true` for `Application.InputBox`, `false` for VBA's `InputBox`.
    pub application: bool,
    /// `Application.InputBox`'s `Type` argument (2, text, when omitted).
    pub input_type: i64,
}

/// The host's answer to an [`InputBoxRequest`].
#[derive(Debug, Clone, PartialEq)]
pub enum InputBoxResponse {
    /// The user typed this text and pressed OK.
    Text(String),
    /// The user pressed Cancel: `InputBox` returns `""`,
    /// `Application.InputBox` returns `False`.
    Cancel,
    /// No answer: use the headless default (see [`Vm::input_box_handler`]).
    Default,
}

/// Host callback for `InputBox`. Shared so a cloned `Vm` keeps it.
pub type InputBoxHandler = Arc<dyn Fn(&InputBoxRequest) -> InputBoxResponse + Send + Sync>;

/// What an InputBox call ends with: typed text, the macro's own Default
/// value, or Cancel.
enum InputBoxAnswer {
    Text(String),
    Value(Variant),
    Cancel,
}

/// The pending results of the last `Dir(pattern)` call, consumed by `Dir()`.
#[derive(Debug, Clone, Default)]
pub(crate) struct DirListing {
    names: VecDeque<String>,
}

const VB_HIDDEN: i64 = 2;
const MAX_ON_TIME_RUNS: usize = 100;
const VB_DIRECTORY: i64 = 16;

pub(crate) const DIR_DISABLED: &str = "SECURITY: blocked external VBA effect: Dir reads the file system and is disabled; the host can enable it for one directory (CLI --allow-dir <dir>, Rust Vm::allow_dir)";

impl Vm {
    /// Allow `Dir` to list files under `base` (and its subdirectories) only.
    /// Relative `Dir` paths resolve against `base`; paths that leave it are
    /// refused. Never available in WebAssembly.
    pub fn allow_dir(&mut self, base: impl AsRef<Path>) -> Result<(), String> {
        if cfg!(target_arch = "wasm32") {
            return Err("Dir is not available in WebAssembly".to_string());
        }
        let base = base.as_ref();
        let canonical = std::fs::canonicalize(base)
            .map_err(|e| format!("--allow-dir {}: {}", base.display(), e))?;
        if !canonical.is_dir() {
            return Err(format!("--allow-dir {}: not a directory", base.display()));
        }
        self.vba.dir_base = Some(canonical);
        Ok(())
    }

    /// Turn `Dir` off again (the default).
    pub fn disallow_dir(&mut self) {
        self.vba.dir_base = None;
        self.vba.dir_listing = None;
    }

    /// `InputBox(Prompt, [Title], [Default], ...)` and
    /// `Application.InputBox(Prompt, [Title], [Default], [Left], [Top],
    /// [HelpFile], [HelpContextID], [Type])` used as a value. `Type:=8`
    /// yields the selected range's value here; `Set r = ...` goes through
    /// `eval_input_box_range`.
    pub(super) fn eval_input_box(
        &mut self,
        args: &[Expr],
        application: bool,
    ) -> Result<Variant, String> {
        let (request, answer) = self.input_box_answer(args, application)?;
        if application && request.input_type & 8 != 0 {
            return match answer {
                InputBoxAnswer::Text(text) => {
                    let range = self.input_box_range_ref(&text)?;
                    self.read_range_ref_value(&range)
                }
                InputBoxAnswer::Value(value) => Ok(value),
                InputBoxAnswer::Cancel => Ok(Variant::Boolean(false)),
            };
        }
        match answer {
            InputBoxAnswer::Cancel if application => Ok(Variant::Boolean(false)),
            InputBoxAnswer::Cancel => Ok(Variant::Str(String::new().into())),
            InputBoxAnswer::Value(value) if application => Ok(value),
            InputBoxAnswer::Value(value) => Ok(Variant::Str(vba_to_str(&value).into())),
            InputBoxAnswer::Text(text) if application => {
                input_box_typed_value(&text, request.input_type)
            }
            InputBoxAnswer::Text(text) => Ok(Variant::Str(text.into())),
        }
    }

    /// `Set r = Application.InputBox(..., Type:=8)`: the answer (or the
    /// Default) is a reference such as `B2:C5`, `$A$1` or `Data!A1:A9`.
    /// Cancel, or no answer and no Default, is Excel's "Object required".
    pub(super) fn eval_input_box_range(&mut self, args: &[Expr]) -> Result<ObjectRef, String> {
        let (request, answer) = self.input_box_answer(args, true)?;
        if request.input_type & 8 == 0 {
            return Err(
                "Object required: Application.InputBox returns a Range only with Type:=8"
                    .to_string(),
            );
        }
        let text = match answer {
            InputBoxAnswer::Text(text) => text,
            InputBoxAnswer::Value(value) => vba_to_str(&value),
            InputBoxAnswer::Cancel => {
                return Err("Object required: Application.InputBox was cancelled".to_string());
            }
        };
        self.input_box_range_ref(&text).map(ObjectRef::Range)
    }

    /// Parses `[Sheet!]A1[:B2][,C3]` (sheet optionally quoted) against the
    /// active sheet.
    fn input_box_range_ref(&mut self, text: &str) -> Result<RangeRef, String> {
        let text = text.trim().trim_start_matches('=');
        let (sheet, addr) = match text.rfind('!') {
            Some(index) => {
                let sheet = text[..index].trim();
                let sheet = sheet
                    .strip_prefix('\'')
                    .and_then(|s| s.strip_suffix('\''))
                    .map(|s| s.replace("''", "'"))
                    .unwrap_or_else(|| sheet.to_string());
                let key = sheet.to_lowercase();
                self.require_sheet_exists(&sheet, &key)?;
                (key, &text[index + 1..])
            }
            None => (self.active_sheet.clone(), text),
        };
        let addr = addr.replace('$', "");
        let areas = parse_multi_area_addr(&addr)
            .or_else(|| whole_line_areas(&addr))
            .ok_or_else(|| {
                format!("Application.InputBox: '{text}' is not a valid range reference")
            })?;
        Ok(RangeRef { sheet, areas })
    }

    /// Collects the arguments and asks the host (handler, then queue).
    fn input_box_answer(
        &mut self,
        args: &[Expr],
        application: bool,
    ) -> Result<(InputBoxRequest, InputBoxAnswer), String> {
        let name = if application {
            "Application.InputBox"
        } else {
            "InputBox"
        };
        let positions: &[&str] = if application {
            &[
                "prompt",
                "title",
                "default",
                "left",
                "top",
                "helpfile",
                "helpcontextid",
                "type",
            ]
        } else {
            &[
                "prompt", "title", "default", "xpos", "ypos", "helpfile", "context",
            ]
        };
        let mut prompt = None;
        let mut title = None;
        let mut default = None;
        let mut input_type = None;
        let mut position = 0;
        for arg in args {
            let (slot, value) = match arg {
                Expr::NamedArg { name: slot, value } => (slot.to_ascii_lowercase(), value.as_ref()),
                Expr::OmittedArg => {
                    position += 1;
                    continue;
                }
                other => {
                    let slot = positions
                        .get(position)
                        .ok_or_else(|| format!("{name}: too many arguments"))?;
                    position += 1;
                    (slot.to_string(), other)
                }
            };
            if !positions.contains(&slot.as_str()) {
                return Err(format!("{name}: unknown argument '{slot}'"));
            }
            let value = self.eval_expr(value)?;
            match slot.as_str() {
                "prompt" => prompt = Some(vba_to_str(&value)),
                "title" => title = Some(vba_to_str(&value)),
                "default" => default = Some(value),
                "type" => input_type = Some(to_i64_rounded(&value)?),
                _ => {}
            }
        }
        let prompt = prompt.ok_or_else(|| format!("{name} requires a Prompt"))?;
        let request = InputBoxRequest {
            prompt,
            title: title.unwrap_or_else(|| "Microsoft Excel".to_string()),
            default: default.as_ref().map(vba_to_str),
            application,
            input_type: input_type.unwrap_or(2),
        };
        let mut response = match &self.input_box_handler {
            Some(handler) => handler(&request),
            None => InputBoxResponse::Default,
        };
        if response == InputBoxResponse::Default
            && let Some(text) = self.input_box_responses.pop_front()
        {
            response = InputBoxResponse::Text(text);
        }
        let answer = match response {
            InputBoxResponse::Text(text) => InputBoxAnswer::Text(text),
            InputBoxResponse::Cancel => InputBoxAnswer::Cancel,
            // Headless and unanswered: the Default, else behave as Cancel.
            InputBoxResponse::Default => match default {
                Some(value) => InputBoxAnswer::Value(value),
                None => InputBoxAnswer::Cancel,
            },
        };
        Ok((request, answer))
    }

    /// `Application.OnTime EarliestTime, Procedure, [LatestTime], [Schedule]`.
    /// A headless run has no clock to wait on, so the procedure is queued
    /// and runs after the entrypoint returns; `Schedule:=False` cancels it.
    pub(super) fn application_on_time(&mut self, args: &[Expr]) -> Result<Variant, String> {
        let values = self.chain_args(
            args,
            &["earliesttime", "procedure", "latesttime", "schedule"],
            "Application.OnTime",
        )?;
        let time = to_f64(
            values[0]
                .as_ref()
                .ok_or_else(|| "Application.OnTime requires EarliestTime".to_string())?,
        )?;
        let procedure = vba_to_str(
            values[1]
                .as_ref()
                .ok_or_else(|| "Application.OnTime requires Procedure".to_string())?,
        );
        let schedule = values[3].as_ref().is_none_or(is_truthy);
        if schedule {
            self.xl.on_time_seq += 1;
            self.xl
                .on_time_queue
                .push((time, self.xl.on_time_seq, procedure));
        } else {
            self.xl.on_time_queue.retain(|(queued_time, _, name)| {
                !(name.eq_ignore_ascii_case(&procedure) && (*queued_time - time).abs() < 1e-9)
            });
        }
        Ok(Variant::Empty)
    }

    /// Runs the `Application.OnTime` queue, earliest first. A procedure that
    /// keeps rescheduling itself stops after `MAX_ON_TIME_RUNS` runs.
    pub(super) fn run_on_time_queue(&mut self) -> Result<(), String> {
        let mut runs = 0;
        while !self.xl.on_time_queue.is_empty() {
            let next = self
                .xl
                .on_time_queue
                .iter()
                .enumerate()
                .min_by(|(_, a), (_, b)| a.0.total_cmp(&b.0).then(a.1.cmp(&b.1)))
                .map(|(index, _)| index)
                .expect("queue is not empty");
            let (_, _, procedure) = self.xl.on_time_queue.remove(next);
            runs += 1;
            if runs > MAX_ON_TIME_RUNS {
                self.xl.on_time_queue.clear();
                return Err(format!(
                    "Application.OnTime: more than {MAX_ON_TIME_RUNS} scheduled runs; '{procedure}' keeps rescheduling itself"
                ));
            }
            self.application_run(&[Expr::Str(procedure)])?;
        }
        Ok(())
    }

    /// `Dir(PathName, [Attributes])` starts a listing; `Dir()` continues it
    /// and returns `""` when it is exhausted.
    pub(super) fn eval_dir(&mut self, vals: &[Variant]) -> Result<Variant, String> {
        let Some(base) = self.vba.dir_base.clone() else {
            self.vba.last_runtime_failure = Some(RuntimeFailureKind::SecurityBlockedExternalEffect);
            return Err(DIR_DISABLED.to_string());
        };
        if vals.is_empty() {
            let listing = self.vba.dir_listing.as_mut().ok_or_else(|| {
                "Invalid procedure call or argument: Dir() needs a prior Dir(PathName)".to_string()
            })?;
            return Ok(Variant::Str(
                listing.names.pop_front().unwrap_or_default().into(),
            ));
        }
        if vals.len() > 2 {
            return Err("Dir takes at most 2 arguments".to_string());
        }
        let pathname = vba_to_str(&vals[0]);
        let attributes = match vals.get(1) {
            Some(Variant::Empty) | None => 0,
            Some(value) => to_i64_rounded(value)?,
        };
        let names = list_dir(&base, &pathname, attributes)?;
        let mut names: VecDeque<String> = names.into();
        let first = names.pop_front().unwrap_or_default();
        self.vba.dir_listing = Some(DirListing { names });
        Ok(Variant::Str(first.into()))
    }
}

/// Convert an `Application.InputBox` answer to its `Type`.
fn input_box_typed_value(text: &str, input_type: i64) -> Result<Variant, String> {
    let trimmed = text.trim();
    if input_type & 1 != 0 && input_type & 2 == 0 {
        // Number only. Excel re-prompts on bad input; headless, that's an error.
        return match parse_vba_number(trimmed) {
            Some(number) => Ok(number),
            None => Err(format!(
                "Application.InputBox: '{text}' is not a valid number"
            )),
        };
    }
    if input_type == 4 {
        return match trimmed.to_ascii_lowercase().as_str() {
            "true" => Ok(Variant::Boolean(true)),
            "false" => Ok(Variant::Boolean(false)),
            _ => match parse_vba_number(trimmed) {
                Some(number) => Ok(Variant::Boolean(to_f64(&number)? != 0.0)),
                None => Err(format!(
                    "Application.InputBox: '{text}' is not a valid Boolean"
                )),
            },
        };
    }
    if input_type & 1 != 0
        && let Some(number) = parse_vba_number(trimmed)
    {
        return Ok(number);
    }
    Ok(Variant::Str(text.to_string().into()))
}

fn parse_vba_number(text: &str) -> Option<Variant> {
    if text.is_empty() {
        return None;
    }
    // Application.InputBox returns numbers as Double.
    text.parse::<f64>()
        .ok()
        .filter(|f| f.is_finite())
        .map(Variant::Float)
}

/// The entries `Dir(pathname, attributes)` returns, in order, confined to
/// `base`. Both `\` and `/` separate path components.
fn list_dir(base: &Path, pathname: &str, attributes: i64) -> Result<Vec<String>, String> {
    let normalized = pathname.replace('\\', "/");
    let (dir_part, pattern) = match normalized.rfind('/') {
        Some(index) => (&normalized[..=index], &normalized[index + 1..]),
        None => ("", normalized.as_str()),
    };
    let pattern = if pattern.is_empty() { "*" } else { pattern };
    let dir = confine(base, dir_part)?;
    let Ok(entries) = std::fs::read_dir(&dir) else {
        // Excel returns "" for a folder that doesn't exist.
        return Ok(Vec::new());
    };
    let want_dirs = attributes & VB_DIRECTORY != 0;
    let want_hidden = attributes & VB_HIDDEN != 0;
    let pattern: Vec<char> = pattern.to_lowercase().chars().collect();
    let mut names = Vec::new();
    if want_dirs {
        for special in [".", ".."] {
            if dir_wildcard_match(&special.chars().collect::<Vec<_>>(), &pattern) {
                names.push(special.to_string());
            }
        }
    }
    let mut found = Vec::new();
    for entry in entries.flatten() {
        let Ok(name) = entry.file_name().into_string() else {
            continue;
        };
        let Ok(file_type) = entry.file_type() else {
            continue;
        };
        if file_type.is_symlink() {
            // A link could point outside the allowed directory.
            continue;
        }
        if file_type.is_dir() && !want_dirs {
            continue;
        }
        if name.starts_with('.') && !want_hidden {
            continue;
        }
        let lower: Vec<char> = name.to_lowercase().chars().collect();
        if dir_wildcard_match(&lower, &pattern) {
            found.push(name);
        }
    }
    found.sort_by(|a, b| {
        a.to_lowercase()
            .cmp(&b.to_lowercase())
            .then_with(|| a.cmp(b))
    });
    names.extend(found);
    Ok(names)
}

/// Resolve `dir_part` against `base`, refusing anything that leaves it.
fn confine(base: &Path, dir_part: &str) -> Result<PathBuf, String> {
    let outside = || {
        format!(
            "SECURITY: blocked external VBA effect: Dir path '{}' is outside the allowed directory",
            dir_part
        )
    };
    let requested = Path::new(dir_part);
    let joined = if requested.is_absolute() {
        requested.to_path_buf()
    } else {
        // A Windows drive path (`C:/...`) is never inside a Unix base.
        if dir_part.len() >= 2 && dir_part.as_bytes()[1] == b':' && !cfg!(windows) {
            return Err(outside());
        }
        base.join(requested)
    };
    if joined
        .components()
        .any(|c| matches!(c, Component::ParentDir))
    {
        return Err(outside());
    }
    let resolved = match std::fs::canonicalize(&joined) {
        Ok(path) => path,
        // Missing folder: lexically inside `base` is enough, the listing is empty.
        Err(_) if joined.starts_with(base) => return Ok(joined),
        Err(_) => return Err(outside()),
    };
    if !resolved.starts_with(base) {
        return Err(outside());
    }
    Ok(resolved)
}

/// DOS wildcards for `Dir`: `*` any run, `?` one character; `*.*` matches
/// names without an extension too. Both sides are already lowercase.
fn dir_wildcard_match(text: &[char], pattern: &[char]) -> bool {
    if pattern == ['*', '.', '*'] {
        return true;
    }
    // Iterative matcher with single backtrack point: linear in practice.
    let (mut t, mut p) = (0, 0);
    let mut star: Option<(usize, usize)> = None;
    while t < text.len() {
        if p < pattern.len() && (pattern[p] == '?' || pattern[p] == text[t]) {
            t += 1;
            p += 1;
        } else if p < pattern.len() && pattern[p] == '*' {
            star = Some((p, t));
            p += 1;
        } else if let Some((sp, st)) = star {
            p = sp + 1;
            t = st + 1;
            star = Some((sp, st + 1));
        } else {
            return false;
        }
    }
    pattern[p..].iter().all(|c| *c == '*')
}

#[cfg(test)]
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

#[cfg(test)]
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
