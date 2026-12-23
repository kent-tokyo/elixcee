//! Read limits, options and the per-read work budget.

use super::*;

/// Limits and cancellation controls for a workbook read.
///
/// `max_work_units` accounts for every ZIP entry's declared decompressed bytes
/// plus a fixed per-entry parsing allowance. This is deliberately conservative:
/// it rejects a combination of many individually legal entries before XML/model
/// construction begins. `cancellation` is shared with the caller and can be
/// flipped from another thread while a read is in progress.
pub const DEFAULT_READ_MAX_WORK_UNITS: u64 = 2 * 1024 * 1024 * 1024;

/// Policy for workbook-level OOXML external-link relationships.
///
/// The reader never follows external URLs. `Preserve` keeps the relationship
/// available for a round-trip save; `Reject` fails closed before workbook
/// model construction when an external-link relationship is present.
#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
pub enum ExternalLinksPolicy {
    #[default]
    Preserve,
    Reject,
    Drop,
}

#[derive(Clone)]
pub struct ReadOptions {
    pub max_work_units: Option<u64>,
    pub timeout_ms: Option<u64>,
    pub cancellation: Option<Arc<AtomicBool>>,
    pub external_links: ExternalLinksPolicy,
    /// Size limits on the package and its XML (defaults keep a hostile file
    /// from exhausting memory; raise them to read very large sheets).
    pub limits: ReadLimits,
}

/// Size limits the reader enforces before and while it parses a workbook.
///
/// The defaults admit any workbook of ordinary size. A sheet of a million
/// rows by eight columns needs larger ones, for example:
///
/// ```
/// use elixcee::reader::{ReadLimits, ReadOptions};
/// let options = ReadOptions {
///     limits: ReadLimits {
///         max_zip_entry_bytes: 1 << 30,
///         max_xml_elements: 64_000_000,
///         max_xml_attributes: 128_000_000,
///         max_sheet_cells: 20_000_000,
///         ..ReadLimits::default()
///     },
///     ..ReadOptions::default()
/// };
/// assert!(options.validate().is_ok());
/// ```
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub struct ReadLimits {
    /// Largest uncompressed size of one ZIP entry (default 256 MiB).
    pub max_zip_entry_bytes: u64,
    /// Largest uncompressed size of all ZIP entries together (default 1 GiB).
    pub max_zip_total_bytes: u64,
    /// Most elements in one XML part (default 16 million).
    pub max_xml_elements: usize,
    /// Most attributes in one XML part (default 32 million).
    pub max_xml_attributes: usize,
    /// Most non-empty cells in one sheet (default 5 million).
    pub max_sheet_cells: usize,
    /// Most entries in the shared-strings table (default 1 million).
    pub max_shared_strings: usize,
    /// Largest total text of the shared-strings table (default 256 MiB).
    pub max_shared_strings_bytes: usize,
    /// Largest total text of one sheet's cells once each cell holds its own
    /// copy of its shared string (default 1 GiB). A small file whose cells
    /// all point at one huge shared string would otherwise expand to many
    /// gigabytes.
    pub max_sheet_text_bytes: usize,
}

impl Default for ReadLimits {
    fn default() -> Self {
        Self {
            max_zip_entry_bytes: ZIP_ENTRY_MAX_BYTES,
            max_zip_total_bytes: ZIP_MAX_TOTAL_BYTES,
            max_xml_elements: XML_MAX_ELEMENTS,
            max_xml_attributes: XML_MAX_ATTRIBUTES,
            max_sheet_cells: SHEET_MAX_CELLS,
            max_shared_strings: SHARED_STRINGS_MAX_COUNT,
            max_shared_strings_bytes: SHARED_STRINGS_MAX_TOTAL_BYTES,
            max_sheet_text_bytes: SHEET_MAX_TEXT_BYTES,
        }
    }
}

impl ReadLimits {
    pub(super) fn validate(&self) -> Result<(), String> {
        for (name, value) in [
            ("max_zip_entry_bytes", self.max_zip_entry_bytes),
            ("max_zip_total_bytes", self.max_zip_total_bytes),
            ("max_xml_elements", self.max_xml_elements as u64),
            ("max_xml_attributes", self.max_xml_attributes as u64),
            ("max_sheet_cells", self.max_sheet_cells as u64),
            ("max_shared_strings", self.max_shared_strings as u64),
            (
                "max_shared_strings_bytes",
                self.max_shared_strings_bytes as u64,
            ),
            ("max_sheet_text_bytes", self.max_sheet_text_bytes as u64),
        ] {
            if value == 0 {
                return Err(format!("{name} must be greater than zero"));
            }
        }
        Ok(())
    }
}

pub(super) fn workbook_has_external_link_relationship(xml: &str) -> bool {
    !xlsx_rels(xml, "/externalLink").is_empty()
}

impl Default for ReadOptions {
    fn default() -> Self {
        Self {
            max_work_units: Some(DEFAULT_READ_MAX_WORK_UNITS),
            timeout_ms: None,
            cancellation: None,
            external_links: ExternalLinksPolicy::Preserve,
            limits: ReadLimits::default(),
        }
    }
}

impl ReadOptions {
    pub fn validate(&self) -> Result<(), String> {
        if self.max_work_units == Some(0) {
            return Err("max_work_units must be greater than zero".to_string());
        }
        if self.timeout_ms == Some(0) {
            return Err("read timeout_ms must be greater than zero".to_string());
        }
        self.limits.validate()
    }
}

pub(super) struct ReadBudget {
    pub(super) max_work_units: Option<u64>,
    pub(super) deadline: Option<Instant>,
    pub(super) cancellation: Option<Arc<AtomicBool>>,
    pub(super) consumed: u64,
    pub(super) limits: ReadLimits,
}

impl ReadBudget {
    pub(super) fn new(options: &ReadOptions) -> Result<Self, String> {
        options.validate()?;
        Ok(Self {
            max_work_units: options.max_work_units,
            deadline: options
                .timeout_ms
                .map(|ms| Instant::now() + Duration::from_millis(ms)),
            cancellation: options.cancellation.clone(),
            consumed: 0,
            limits: options.limits,
        })
    }

    pub(super) fn check(&self) -> Result<(), String> {
        if self
            .cancellation
            .as_ref()
            .is_some_and(|flag| flag.load(Ordering::Relaxed))
        {
            return Err("READER_CANCELED: workbook read was canceled".to_string());
        }
        if self
            .deadline
            .is_some_and(|deadline| Instant::now() >= deadline)
        {
            return Err("READER_TIMEOUT: workbook read exceeded its deadline".to_string());
        }
        Ok(())
    }

    /// Event-by-event checks are needed only when the caller supplied a
    /// deadline or cancellation flag. The work-unit limit is charged before
    /// XML parsing, so the default path need not branch on this for every
    /// token in a large worksheet.
    pub(super) fn needs_event_checks(&self) -> bool {
        self.deadline.is_some() || self.cancellation.is_some()
    }

    pub(super) fn charge(&mut self, bytes: u64, entry_name: &str) -> Result<(), String> {
        self.check()?;
        let units = bytes.saturating_add(4096);
        self.consumed = self
            .consumed
            .checked_add(units)
            .ok_or_else(|| "READER_WORK_BUDGET: work counter overflowed".to_string())?;
        if let Some(max) = self.max_work_units
            && self.consumed > max
        {
            return Err(format!(
                "READER_WORK_BUDGET: workbook read exceeded max_work_units at {entry_name} ({} > {max})",
                self.consumed
            ));
        }
        Ok(())
    }
}
