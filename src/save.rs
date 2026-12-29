//! Save entry points and atomic output.

use super::*;

/// Save all sheets in `vm` to a file. Supports `.xlsx` and `.ods`.
pub fn save_workbook(vm: &Vm, path: &str) -> Result<(), String> {
    save_workbook_impl(vm, path)
}

/// Save a headless batch result only after the generated workbook passes
/// elixcee's own reader roundtrip. This is the safe boundary for callers that
/// must not publish an artifact that the same runtime cannot reopen.
pub fn save_workbook_verified(vm: &Vm, path: &str) -> Result<(), String> {
    save_workbook_verified_impl(vm, path)
}

/// Save an XLSX without the final filesystem durability barrier. Intended for
/// disposable/cache outputs; durable callers should use [`save_workbook`].
pub fn save_workbook_fast(vm: &Vm, path: &str) -> Result<(), String> {
    save_workbook_impl_with_sync(vm, path, false)
}

/// Write `vm` as an uncompressed `.xlsx` that is only read back and deleted.
#[cfg(not(target_family = "wasm"))]
pub(super) fn save_scratch_xlsx(vm: &Vm, path: &str) -> Result<(), String> {
    save_xlsx_impl(vm, path, false, false, true)
}

pub(super) fn save_workbook_impl(vm: &Vm, path: &str) -> Result<(), String> {
    save_workbook_impl_with_sync(vm, path, true)
}

pub(super) fn save_workbook_impl_with_sync(vm: &Vm, path: &str, sync: bool) -> Result<(), String> {
    validate_output_extension(path)?;
    if is_opendocument_path(path) {
        return save_ods_impl(vm, path);
    }
    if is_binary_workbook_path(path) {
        return save_binary_impl(vm, path);
    }
    #[cfg(not(target_family = "wasm"))]
    if let Some(format) = TextFormat::for_path(path) {
        return save_text_impl(vm, path, format);
    }
    save_xlsx_impl(vm, path, sync, false, false)
}

/// Save a batch output and require the package to be readable by elixcee's own
/// headless reader before publishing it. Ordinary saves retain their lower-overhead path.
pub(super) fn save_workbook_verified_impl(vm: &Vm, path: &str) -> Result<(), String> {
    validate_output_extension(path)?;
    if is_opendocument_path(path) {
        return save_ods_impl(vm, path);
    }
    if is_binary_workbook_path(path) {
        return save_binary_impl(vm, path);
    }
    #[cfg(not(target_family = "wasm"))]
    if let Some(format) = TextFormat::for_path(path) {
        return save_text_impl(vm, path, format);
    }
    save_xlsx_impl(vm, path, true, true, false)
}

/// Keep the file-format contract explicit: the writer must not silently emit
/// an XLSX payload under an unrelated extension.
pub(super) fn validate_output_extension(path: &str) -> Result<(), String> {
    let supported = std::path::Path::new(path)
        .extension()
        .and_then(|extension| extension.to_str())
        .map(|extension| {
            extension.eq_ignore_ascii_case("xlsx")
                || extension.eq_ignore_ascii_case("xlsm")
                || extension.eq_ignore_ascii_case("xltx")
                || extension.eq_ignore_ascii_case("xltm")
                || extension.eq_ignore_ascii_case("ods")
                || extension.eq_ignore_ascii_case("ots")
                || extension.eq_ignore_ascii_case("fods")
                || extension.eq_ignore_ascii_case("xlsb")
                || extension.eq_ignore_ascii_case("xls")
                || extension.eq_ignore_ascii_case("xlt")
                || (cfg!(not(target_family = "wasm"))
                    && [
                        "csv", "tsv", "tab", "txt", "html", "htm", "xml", "json", "jsonl",
                        "ndjson", "md", "markdown", "dbf", "slk", "dif",
                    ]
                    .iter()
                    .any(|known| extension.eq_ignore_ascii_case(known)))
        })
        .unwrap_or(false);
    if supported {
        Ok(())
    } else {
        Err(
            "unsupported output extension; use .xlsx, .xlsm, .xltx, .xltm, .xlsb, .xls, .xlt, .ods, .ots, .fods, .csv, .tsv, .tab, .txt, .html, .htm, .xml, .json, .jsonl, .ndjson, .md, .markdown, .dbf, .slk, or .dif"
                .to_string(),
        )
    }
}

/// Refuse to follow an existing symbolic link anywhere in the output path.
/// Saving is a caller-authorized write, but silently following a link could
/// redirect that write outside the intended destination (including during an
/// in-place save). Missing paths are allowed; the writer creates them normally.
pub(super) fn reject_symlink_output(path: &str) -> Result<(), String> {
    let mut current = std::path::PathBuf::new();
    let system_temp_dir = std::env::temp_dir();
    let canonical_system_temp_dir = system_temp_dir.canonicalize().ok();
    for component in std::path::Path::new(path).components() {
        current.push(component);
        match std::fs::symlink_metadata(&current) {
            Ok(metadata) if metadata.file_type().is_symlink() => {
                // macOS commonly exposes /tmp as a system-managed symlink to
                // /private/tmp (and /var as an alias for /private/var). These
                // are platform-managed aliases on the route to temp_dir(),
                // not caller-controlled redirects. Preserve normal temp-file
                // behavior while still rejecting every other path component.
                let is_standard_unix_temp_alias =
                    cfg!(unix) && current == std::path::Path::new("/tmp");
                let is_system_temp_alias = is_standard_unix_temp_alias
                    || (system_temp_dir.starts_with(&current)
                        && current
                            .canonicalize()
                            .ok()
                            .zip(canonical_system_temp_dir.as_ref())
                            .map(|(canonical_current, temp)| temp.starts_with(&canonical_current))
                            .unwrap_or(false));
                if !is_system_temp_alias {
                    return Err("refusing to overwrite a symbolic-link output path".to_string());
                }
            }
            Ok(_) => {}
            // Once a component is missing, no later component can be an
            // existing symlink in this output path; the writer will create it.
            Err(error) if error.kind() == std::io::ErrorKind::NotFound => return Ok(()),
            Err(error) => return Err(format!("cannot inspect output path: {error}")),
        }
    }
    Ok(())
}

/// Write an output artifact beside its destination and publish it with a
/// rename only after the complete byte stream has been flushed and synced.
/// Keeping the temporary file in the same directory preserves rename's
/// atomicity on platforms that support replacing an existing file atomically.
pub(super) fn write_output_atomically(path: &str, data: &[u8]) -> Result<(), String> {
    let (temporary, file) = create_atomic_output_temp(path)?;
    write_and_publish(path, temporary, file, data)
}

fn write_and_publish(
    path: &str,
    temporary: std::path::PathBuf,
    file: std::fs::File,
    data: &[u8],
) -> Result<(), String> {
    use std::io::Write;

    // Close the file before cleanup or rename.
    let write_result = {
        let mut file = file;
        file.write_all(data)
            .and_then(|_| file.flush())
            .and_then(|_| file.sync_all())
    };
    if let Err(error) = write_result {
        let _ = std::fs::remove_file(&temporary);
        return Err(format!("cannot write temporary output: {error}"));
    }
    publish_atomic_output(path, &temporary)
}

pub(super) fn create_atomic_output_temp(
    path: &str,
) -> Result<(std::path::PathBuf, std::fs::File), String> {
    create_output_temp(path, 0o600)
}

/// Like [`write_output_atomically`], for plain exports (`repair`, CSV/TSV): a
/// new file gets the usual permissions, and a destination that is not a
/// regular file (a pipe, a device) is written to directly.
pub(crate) fn replace_output(path: &str, data: &[u8]) -> Result<(), String> {
    reject_symlink_output(path)?;
    if std::fs::metadata(path).is_ok_and(|metadata| !metadata.is_file()) {
        return std::fs::write(path, data).map_err(|error| error.to_string());
    }
    let (temporary, file) = create_output_temp(path, 0o666)?;
    write_and_publish(path, temporary, file, data)
}

/// `new_mode` (Unix, before the umask) applies when `path` does not exist; an
/// existing file's permissions are kept.
fn create_output_temp(
    path: &str,
    #[cfg_attr(not(unix), allow(unused_variables))] new_mode: u32,
) -> Result<(std::path::PathBuf, std::fs::File), String> {
    use std::fs::OpenOptions;

    reject_symlink_output(path)?;

    let output = std::path::Path::new(path);
    let parent = output.parent().unwrap_or_else(|| std::path::Path::new("."));
    let existing_permissions = match std::fs::symlink_metadata(output) {
        Ok(metadata) if metadata.file_type().is_file() => {
            if metadata.permissions().readonly() {
                return Err("refusing to overwrite a read-only output path".to_string());
            }
            Some(metadata.permissions())
        }
        _ => None,
    };
    let filename = output
        .file_name()
        .ok_or_else(|| "output path must name a file".to_string())?
        .to_string_lossy();
    let extension = output
        .extension()
        .and_then(|extension| extension.to_str())
        .unwrap_or("tmp");
    let prefix = format!(".{filename}.elixcee-tmp-{}", std::process::id());

    for attempt in 0..100u32 {
        let temporary = parent.join(format!("{prefix}-{attempt}.{extension}"));
        let mut options = OpenOptions::new();
        options.write(true).create_new(true);
        #[cfg(unix)]
        {
            use std::os::unix::fs::OpenOptionsExt;
            // Not wider than the file it replaces, even before
            // `set_permissions` below.
            options.mode(if existing_permissions.is_some() {
                0o600
            } else {
                new_mode
            });
        }
        let file = match options.open(&temporary) {
            Ok(file) => file,
            Err(error) if error.kind() == std::io::ErrorKind::AlreadyExists => continue,
            Err(error) => return Err(format!("cannot create temporary output: {error}")),
        };

        if let Some(permissions) = existing_permissions.as_ref()
            && let Err(error) = file.set_permissions(permissions.clone())
        {
            let _ = std::fs::remove_file(&temporary);
            return Err(format!("cannot set temporary output permissions: {error}"));
        }
        return Ok((temporary, file));
    }

    Err("cannot allocate a unique temporary output path".to_string())
}

pub(super) fn publish_atomic_output(path: &str, temporary: &std::path::Path) -> Result<(), String> {
    let output = std::path::Path::new(path);
    // std::fs::rename supports replacement on Windows too. Never delete the
    // destination first: failure must leave the original output intact.
    let result = reject_symlink_output(path)
        .and_then(|_| std::fs::rename(temporary, output).map_err(|error| error.to_string()));
    if let Err(error) = result {
        let _ = std::fs::remove_file(temporary);
        return Err(format!("cannot publish output: {error}"));
    }
    Ok(())
}
