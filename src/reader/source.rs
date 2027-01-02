//! Where a workbook is read from: a file, or bytes already in memory.

use std::borrow::Cow;
use std::fmt;
use std::fs::File;
use std::io::{Cursor, Read, Seek, SeekFrom};
use std::path::Path;

use super::ReadBudget;

/// The input of every format reader. Its `Display` names it in errors.
#[derive(Clone, Copy)]
pub(crate) enum Source<'a> {
    /// A file; the path need not be UTF-8.
    Path(&'a Path),
    Bytes(&'a [u8]),
}

impl<'a> Source<'a> {
    pub(crate) fn path(path: &'a (impl AsRef<Path> + ?Sized)) -> Self {
        Self::Path(path.as_ref())
    }

    /// The file name's extension, if it has one that is UTF-8.
    pub(super) fn extension(&self) -> Option<&'a str> {
        match self {
            Self::Path(path) => path.extension()?.to_str(),
            Self::Bytes(_) => None,
        }
    }

    /// The sheet name for a source that names no sheet: the file stem, or
    /// `Sheet1` for bytes.
    pub(super) fn sheet_name(&self) -> String {
        match self {
            Self::Path(path) => super::foreign::sheet_name_from_path(path),
            Self::Bytes(_) => "Sheet1".to_string(),
        }
    }

    pub(super) fn open(&self) -> Result<SourceReader<'a>, String> {
        Ok(match *self {
            Self::Path(path) => SourceReader::File(File::open(path).map_err(|e| e.to_string())?),
            Self::Bytes(bytes) => SourceReader::Bytes(Cursor::new(bytes)),
        })
    }

    pub(super) fn len(&self) -> Result<u64, String> {
        match self {
            Self::Path(path) => Ok(std::fs::metadata(path).map_err(|e| e.to_string())?.len()),
            Self::Bytes(bytes) => Ok(bytes.len() as u64),
        }
    }

    /// The whole content, without a size check.
    pub(super) fn read(&self) -> Result<Cow<'a, [u8]>, String> {
        Ok(match *self {
            Self::Path(path) => Cow::Owned(std::fs::read(path).map_err(|e| e.to_string())?),
            Self::Bytes(bytes) => Cow::Borrowed(bytes),
        })
    }

    /// The whole content, charged to `budget`.
    pub(super) fn read_all(&self, budget: &mut ReadBudget) -> Result<Cow<'a, [u8]>, String> {
        let size = self.len()?;
        if size > budget.limits.max_zip_total_bytes {
            return Err(format!(
                "{self} is too large ({size} bytes; maximum is {})",
                budget.limits.max_zip_total_bytes
            ));
        }
        budget.charge(size, &self.to_string())?;
        self.read()
    }
}

impl fmt::Display for Source<'_> {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            Self::Path(path) => path.display().fmt(f),
            Self::Bytes(_) => f.write_str("the workbook data"),
        }
    }
}

/// An open [`Source`].
pub(super) enum SourceReader<'a> {
    File(File),
    Bytes(Cursor<&'a [u8]>),
}

impl Read for SourceReader<'_> {
    fn read(&mut self, out: &mut [u8]) -> std::io::Result<usize> {
        match self {
            Self::File(file) => file.read(out),
            Self::Bytes(bytes) => bytes.read(out),
        }
    }
}

impl Seek for SourceReader<'_> {
    fn seek(&mut self, to: SeekFrom) -> std::io::Result<u64> {
        match self {
            Self::File(file) => file.seek(to),
            Self::Bytes(bytes) => bytes.seek(to),
        }
    }
}
