//! Messages, tracing and runtime failure evidence.

use super::*;

impl<X: Backend> Engine<X> {
    /// Drain and return every MsgBox message recorded since the last call
    /// (or since `run_sub` started, since `run_sub` clears the log first).
    pub fn take_messages(&mut self) -> Vec<String> {
        std::mem::take(&mut self.vba.msgbox_log)
    }

    /// Statements the last run reached but does not model, so they had no
    /// effect, in first-reached order. Empty means no effect was dropped.
    /// Kept until the next run starts.
    pub fn skipped_statements(&self) -> &[SkippedStatement] {
        &self.vba.skipped
    }

    /// Distinct skipped statements that did not fit in
    /// `skipped_statements()` (more than `MAX_SKIPPED_STATEMENTS`).
    pub fn skipped_overflow(&self) -> u64 {
        self.vba.skipped_overflow
    }

    /// Handle a statement the runtime does not model: refuse it when it is a
    /// blocked external effect, fail when `fail_on_unsupported` is set, and
    /// otherwise record it as skipped.
    #[doc(hidden)]
    pub fn skip_unsupported(&mut self, reason: &str) -> Result<(), String> {
        if self.reject_blocked_external_effects && is_blocked_external_effect(reason) {
            self.vba.last_runtime_failure = Some(RuntimeFailureKind::SecurityBlockedExternalEffect);
            return Err(format!("SECURITY: blocked external VBA effect: {}", reason));
        }
        if self.fail_on_unsupported {
            self.vba.last_runtime_failure = Some(RuntimeFailureKind::UnsupportedConstruct);
            return Err(format!("{}{}", UNSUPPORTED_PREFIX, reason));
        }
        let span = self.vba.current_span;
        if let Some(entry) = self
            .vba
            .skipped
            .iter_mut()
            .find(|e| e.span == span && e.reason == reason)
        {
            entry.count += 1;
        } else if self.vba.skipped.len() < MAX_SKIPPED_STATEMENTS {
            self.vba.skipped.push(SkippedStatement {
                reason: reason.to_string(),
                span,
                count: 1,
            });
        } else {
            self.vba.skipped_overflow += 1;
        }
        Ok(())
    }

    /// Drain `Debug.Print` records. Each record represents one statement and
    /// joins its comma-separated fields with a tab. No stdout is written.
    pub fn take_debug_output(&mut self) -> Vec<String> {
        self.vba.debug_output_bytes = 0;
        self.vba.debug_output_truncated = false;
        std::mem::take(&mut self.vba.debug_output)
    }

    /// Enable a bounded execution trace. The caller supplies stable identity
    /// values (for example a job id and SHA-256 of the source bundle).
    /// Trace records never contain cell values or formulas.
    pub fn enable_trace(
        &mut self,
        execution_id: impl Into<String>,
        source_hash: impl Into<String>,
        max_events: usize,
    ) {
        self.vba.trace_events.clear();
        self.vba.trace_execution_id = Some(execution_id.into());
        self.vba.trace_source_hash = Some(source_hash.into());
        self.vba.trace_max_events = max_events.max(1);
        self.vba.trace_max_bytes = DEFAULT_MAX_TRACE_BYTES;
        self.vba.trace_bytes = 0;
        self.vba.trace_truncated = false;
    }

    /// Enable tracing with independent event and byte budgets. The byte
    /// budget protects callers from large procedure names or diagnostic
    /// details even when the event count remains small.
    pub fn enable_trace_with_limits(
        &mut self,
        execution_id: impl Into<String>,
        source_hash: impl Into<String>,
        max_events: usize,
        max_bytes: usize,
    ) {
        self.vba.trace_events.clear();
        self.vba.trace_execution_id = Some(execution_id.into());
        self.vba.trace_source_hash = Some(source_hash.into());
        self.vba.trace_max_events = max_events.max(1);
        self.vba.trace_max_bytes = max_bytes.max(1);
        self.vba.trace_bytes = 0;
        self.vba.trace_truncated = false;
    }

    /// Disable tracing and discard records collected so far.
    pub fn disable_trace(&mut self) {
        self.vba.trace_events.clear();
        self.vba.trace_execution_id = None;
        self.vba.trace_source_hash = None;
        self.vba.trace_bytes = 0;
        self.vba.trace_truncated = false;
    }

    /// Drain the opt-in execution trace.
    pub fn take_trace(&mut self) -> Vec<TraceEvent> {
        self.vba.trace_truncated = false;
        self.vba.trace_bytes = 0;
        std::mem::take(&mut self.vba.trace_events)
    }

    /// Record a host-controlled phase boundary in the opt-in trace. The
    /// detail is supplied by the host rather than containing paths, values, or
    /// formulas, so file-processing integrations can expose lifecycle order
    /// without leaking workbook contents.
    pub fn trace_phase(&mut self, kind: &str, detail: &str) {
        self.record_trace(kind, None, detail.to_string());
    }

    /// Whether [`Self::record_trace`] keeps anything, so that hot paths can
    /// skip building its text.
    #[doc(hidden)]
    pub fn tracing(&self) -> bool {
        self.vba.trace_execution_id.is_some() && !self.vba.trace_truncated
    }

    #[doc(hidden)]
    pub fn record_trace(&mut self, kind: &str, span: Option<SourceSpan>, detail: String) {
        let (Some(execution_id), Some(source_hash)) = (
            self.vba.trace_execution_id.clone(),
            self.vba.trace_source_hash.clone(),
        ) else {
            return;
        };
        if self.vba.trace_truncated {
            return;
        }
        if self.vba.trace_events.len() >= self.vba.trace_max_events {
            let truncated = TraceEvent {
                sequence: self.vba.trace_events.len() as u64,
                execution_id,
                source_hash,
                kind: "truncated".to_string(),
                procedure: self
                    .vba
                    .call_stack
                    .last()
                    .map(|frame| frame.procedure_name.clone()),
                span,
                detail: "trace event limit reached".to_string(),
            };
            self.vba.trace_bytes = self
                .vba
                .trace_bytes
                .saturating_add(Self::trace_event_size(&truncated));
            self.vba.trace_events.push(truncated);
            self.vba.trace_truncated = true;
            return;
        }
        let event = TraceEvent {
            sequence: self.vba.trace_events.len() as u64,
            execution_id,
            source_hash,
            kind: kind.to_string(),
            procedure: self
                .vba
                .call_stack
                .last()
                .map(|frame| frame.procedure_name.clone()),
            span,
            detail,
        };
        let event_bytes = Self::trace_event_size(&event);
        if self.vba.trace_bytes.saturating_add(event_bytes) > self.vba.trace_max_bytes {
            self.vba.trace_truncated = true;
            return;
        }
        self.vba.trace_bytes = self.vba.trace_bytes.saturating_add(event_bytes);
        self.vba.trace_events.push(event);
    }

    #[doc(hidden)]
    pub fn trace_event_size(event: &TraceEvent) -> usize {
        event.execution_id.len()
            + event.source_hash.len()
            + event.kind.len()
            + event.procedure.as_deref().map_or(0, str::len)
            + event.detail.len()
            + std::mem::size_of::<TraceEvent>()
    }

    #[doc(hidden)]
    pub fn record_debug_output(&mut self, record: String) {
        if self.vba.debug_output_truncated {
            return;
        }
        let record_bytes = record.len();
        if self.vba.debug_output.len() >= MAX_DEBUG_OUTPUT_RECORDS
            || self.vba.debug_output_bytes.saturating_add(record_bytes) > MAX_DEBUG_OUTPUT_BYTES
        {
            self.vba
                .debug_output
                .push("[Debug.Print output truncated]".to_string());
            self.vba.debug_output_truncated = true;
            return;
        }
        self.vba.debug_output_bytes = self.vba.debug_output_bytes.saturating_add(record_bytes);
        self.vba.debug_output.push(record);
    }

    /// Span of the statement that was executing the last time `exec_stmt`
    /// ran — i.e. where a runtime error happened, if `run_sub` just
    /// returned one. `None` if no statement has executed yet.
    pub fn current_span(&self) -> Option<SourceSpan> {
        self.vba.current_span
    }

    /// Drain the structured category for the most recent uncaught execution
    /// failure. The plain `String` returned by `run_sub` remains unchanged.
    pub fn take_runtime_failure(&mut self) -> Option<RuntimeFailureKind> {
        self.vba.last_runtime_failure.take()
    }

    /// Drain structured evidence for the most recent user-procedure argument
    /// binding failure, if any.
    pub fn take_argument_failure(&mut self) -> Option<ArgumentFailure> {
        self.vba.last_argument_failure.take()
    }

    /// Drain the structured `Err` state captured by the most recent failed
    /// run, if any.
    pub fn take_error_evidence(&mut self) -> Option<ErrorEvidence> {
        self.vba.last_error_evidence.take()
    }

    /// Set the VBA-compatible event switch. Event handlers are opt-in in the
    /// headless runtime and are not inferred from cell mutations.
    pub fn set_enable_events(&mut self, enabled: bool) {
        self.enable_events = enabled;
    }

    /// Return the current VBA-compatible event switch.
    pub fn enable_events(&self) -> bool {
        self.enable_events
    }
}
