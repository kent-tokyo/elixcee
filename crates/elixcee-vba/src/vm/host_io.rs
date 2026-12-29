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
    /// No answer: use the headless default (see `Vm::input_box_handler`).
    Default,
}

/// Host callback for `InputBox`. Shared so a cloned `Vm` keeps it.
pub type InputBoxHandler = Arc<dyn Fn(&InputBoxRequest) -> InputBoxResponse + Send + Sync>;

/// What an InputBox call ends with: typed text, the macro's own Default
/// value, or Cancel.
#[doc(hidden)]
pub enum InputBoxAnswer {
    Text(String),
    Value(Variant),
    Cancel,
}

/// The pending results of the last `Dir(pattern)` call, consumed by `Dir()`.
#[derive(Debug, Clone, Default)]
#[doc(hidden)]
pub struct DirListing {
    names: VecDeque<String>,
}

const VB_HIDDEN: i64 = 2;
const VB_DIRECTORY: i64 = 16;

#[doc(hidden)]
pub const DIR_DISABLED: &str = "SECURITY: blocked external VBA effect: Dir reads the file system and is disabled; the host can enable it for one directory (CLI --allow-dir <dir>, Rust Vm::allow_dir)";

impl<X: Backend> Engine<X> {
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
    #[doc(hidden)]
    pub fn eval_input_box(&mut self, args: &[Expr], application: bool) -> Result<Variant, String> {
        let (request, answer) = self.input_box_answer(args, application)?;
        if application && request.input_type & 8 != 0 {
            return match answer {
                InputBoxAnswer::Text(text) => {
                    let range = X::input_box_range_ref(self, &text)?;
                    X::read_range_ref_value(self, &range)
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

    /// Collects the arguments and asks the host (handler, then queue).
    #[doc(hidden)]
    pub fn input_box_answer(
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

    /// `Dir(PathName, [Attributes])` starts a listing; `Dir()` continues it
    /// and returns `""` when it is exhausted.
    #[doc(hidden)]
    pub fn eval_dir(&mut self, vals: &[Variant]) -> Result<Variant, String> {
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
#[doc(hidden)]
pub fn dir_wildcard_match(text: &[char], pattern: &[char]) -> bool {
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
