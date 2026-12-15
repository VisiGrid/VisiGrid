//! Cell editing and caret blinking functionality
//!
//! Handles:
//! - Starting/confirming edits
//! - Multi-edit (applying edits to multiple cells)
//! - Text manipulation (backspace, delete, insert)
//! - Caret blinking animation
//! - Verified mode (deterministic recalc)

use gpui::*;
use crate::app::{Spreadsheet, EditorSurface, is_smoke_recalc_enabled};
use crate::mode::Mode;

impl Spreadsheet {
    // =========================================================================
    // Edit Mode Management
    // =========================================================================

    /// Enter formula mode with clean state. Called from every path that
    /// transitions into Formula mode (initial char, start_edit, recompute).
    ///
    /// Cross-sheet references inserted via navigation will be prefixed with the
    /// target sheet name. `formula_home_sheet` must be set before calling this.
    fn enter_formula_mode(&mut self) {
        self.mode = Mode::Formula;
        self.formula_nav_mode = crate::mode::FormulaNavMode::Point;
        self.formula_nav_manual_override = None;
        self.formula_ref_cell = None;
        self.formula_ref_end = None;
        self.formula_ref_sheet = None;
        // formula_home_sheet is set by the caller (start_edit, insert_char) before this
    }

    /// Reset formula/edit transient state. Called on every exit from edit mode.
    fn reset_edit_state(&mut self) {
        self.text_edit_caret_mode = false;
        self.clear_edit_marks();
        self.formula_nav_mode = crate::mode::FormulaNavMode::Point;
        self.formula_nav_manual_override = None;
        self.formula_ref_cell = None;
        self.formula_ref_end = None;
        self.formula_home_sheet = None;
        self.formula_edit_cell = None;
        self.table_edit_target = None;
        self.formula_ref_sheet = None;
        self.formula_cross_sheet_name = None;
    }

    /// Forget any selection and any IME composition that belonged to a previous edit.
    ///
    /// Called by every path that starts or ends an edit, including the ones that assign
    /// `edit_value` and `mode` directly instead of going through `start_edit`. A range
    /// left over from an earlier buffer would otherwise point into the new one, and the
    /// IME handler would treat it as a live composition or selection.
    pub(crate) fn clear_edit_marks(&mut self) {
        self.edit_selection_anchor = None;
        self.edit_marked_range = None;
    }

    /// Recompute edit mode based on current edit buffer content.
    /// Call this after every edit buffer change to keep mode in sync.
    /// - If edit buffer starts with '=' or '+', mode is Formula (ref-pick enabled)
    /// - Otherwise, mode is Edit (plain text)
    pub(crate) fn recompute_edit_mode(&mut self) {
        if !self.mode.is_editing() {
            return; // Only relevant when editing
        }

        let is_formula = self.edit_value.starts_with('=') || self.edit_value.starts_with('+');
        let should_be_formula = is_formula;
        let currently_formula = self.mode.is_formula();

        if should_be_formula && !currently_formula {
            // Transition Edit -> Formula
            self.enter_formula_mode();
        } else if !should_be_formula && currently_formula {
            // Transition Formula -> Edit (user deleted the '=')
            self.mode = Mode::Edit;
            // Clear formula-specific state
            self.formula_ref_cell = None;
            self.formula_ref_end = None;
            self.formula_highlighted_refs.clear();
        }
    }

    // =========================================================================
    // Editing
    // =========================================================================

    pub fn start_edit(&mut self, cx: &mut Context<Self>) {
        if self.mode.is_editing() {
            self.text_edit_caret_mode = true;
            cx.notify();
            return;
        }

        // Block editing during preview mode
        if self.table_cell_edit_guard(cx) { return; }

        // Clear copy/cut border overlay when entering edit mode
        self.clipboard_visual_range = None;

        let (mut row, mut col) = self.view_state.active_cell();
        if self.table_edit_target.is_some() { row = self.row_view.view_to_data(row); }

        // If on a merge-hidden cell, redirect selection to the merge origin
        let merge_redirect = self.sheet(cx).get_merge(row, col)
            .filter(|m| m.start != (row, col))
            .map(|m| (m.start, m.end));
        if let Some((origin, end)) = merge_redirect {
            row = origin.0;
            col = origin.1;
            self.view_state.set_range((row, col), end);
        }

        // Block editing spill receivers - show message and redirect to parent
        if let Some((parent_row, parent_col)) = self.sheet(cx).get_spill_parent(row, col) {
            let parent_ref = self.cell_ref_at(parent_row, parent_col);
            self.status_message = Some(format!("Cannot edit spill range. Edit {} instead.", parent_ref));
            cx.notify();
            return;
        }
        if self.block_if_pivot(row, col, row, col, "edit", cx) { return; }

        self.text_edit_caret_mode = true;
        self.edit_original = self.sheet(cx).get_raw(row, col);
        self.edit_value = self.edit_text_at(row, col, cx);
        self.edit_cursor = self.edit_value.len();  // Cursor at end (byte offset)
        self.edit_scroll_x = 0.0;
        self.edit_scroll_dirty = true;  // Trigger scroll update to show caret
        self.formula_bar_cache_dirty = true;  // Rebuild hit-test cache
        self.formula_bar_scroll_x = 0.0;
        self.active_editor = EditorSurface::Cell;  // Default to cell editor
        self.clear_edit_marks();

        // Debug assert: cursor must be valid
        debug_assert!(
            self.edit_cursor <= self.edit_value.len(),
            "edit_cursor {} exceeds edit_value.len() {}",
            self.edit_cursor, self.edit_value.len()
        );

        // Record home sheet and cell for cross-sheet formula references
        self.formula_home_sheet = Some(self.wb(cx).active_sheet_index());
        self.formula_edit_cell = Some(self.view_state.active_cell());

        // Set mode based on content: Formula if starts with '=' or '+', else Edit
        let is_formula = self.edit_value.starts_with('=') || self.edit_value.starts_with('+');
        if is_formula {
            self.enter_formula_mode();
        } else {
            self.mode = Mode::Edit;
        }

        // Parse and highlight formula references if editing a formula
        // Clear color map for fresh edit session
        self.clear_formula_ref_colors();
        if is_formula {
            self.update_formula_refs(cx);
            // F2 on existing formula: start in Caret mode (user wants to edit text).
            // Set the manual override so auto-switch doesn't flip to Point when
            // cursor passes an operator. Override clears on buffer mutation (typing).
            self.formula_nav_mode = crate::mode::FormulaNavMode::Caret;
            self.formula_nav_manual_override = Some(crate::mode::FormulaNavMode::Caret);
        } else {
            self.formula_highlighted_refs.clear();
        }

        self.start_caret_blink(cx);
        cx.notify();
    }

    pub fn start_edit_clear(&mut self, cx: &mut Context<Self>) {
        if self.mode.is_editing() { return; }
        self.text_edit_caret_mode = false;

        // Block editing during preview mode
        if self.table_cell_edit_guard(cx) { return; }

        // Clear copy/cut border overlay when entering edit mode
        self.clipboard_visual_range = None;

        let (mut row, mut col) = self.view_state.active_cell();
        if self.table_edit_target.is_some() { row = self.row_view.view_to_data(row); }

        // If on a merge-hidden cell, redirect selection to the merge origin
        let merge_redirect = self.sheet(cx).get_merge(row, col)
            .filter(|m| m.start != (row, col))
            .map(|m| (m.start, m.end));
        if let Some((origin, end)) = merge_redirect {
            row = origin.0;
            col = origin.1;
            self.view_state.set_range((row, col), end);
        }

        // Block editing spill receivers - show message and redirect to parent
        if let Some((parent_row, parent_col)) = self.sheet(cx).get_spill_parent(row, col) {
            let parent_ref = self.cell_ref_at(parent_row, parent_col);
            self.status_message = Some(format!("Cannot edit spill range. Edit {} instead.", parent_ref));
            cx.notify();
            return;
        }
        if self.block_if_pivot(row, col, row, col, "edit", cx) { return; }

        self.edit_original = self.sheet(cx).get_raw(row, col);
        self.edit_value = String::new();
        self.edit_cursor = 0;
        self.edit_scroll_x = 0.0;
        self.edit_scroll_dirty = true;  // Trigger scroll update
        self.formula_bar_cache_dirty = true;  // Rebuild hit-test cache
        self.formula_bar_scroll_x = 0.0;
        self.active_editor = EditorSurface::Cell;  // Default to cell editor
        self.clear_edit_marks();
        // Record home sheet and cell for cross-sheet formula references
        self.formula_home_sheet = Some(self.wb(cx).active_sheet_index());
        self.formula_edit_cell = Some(self.view_state.active_cell());
        // Clear formula state - fresh edit session with empty buffer
        self.clear_formula_ref_colors();
        self.formula_highlighted_refs.clear();
        self.formula_ref_cell = None;
        self.formula_ref_end = None;
        self.mode = Mode::Edit;
        self.start_caret_blink(cx);
        cx.notify();
    }

    /// Commit edit and move down (Enter, or Down arrow in Edit mode)
    ///
    /// Multi-edit: If multiple cells selected, applies to all (the "wow" moment).
    /// Single cell: commits and moves down.
    ///
    /// # Commit-on-Arrow Policy (Excel-like fast data entry)
    ///
    /// Direct entry commits on arrows. Explicit text editing uses Left/Right
    /// for the caret; Enter/Tab still commit and navigate.
    /// In Mode::Formula: Arrow keys do ref-picking (Option A), NOT commit.
    pub fn confirm_edit(&mut self, cx: &mut Context<Self>) {
        // Excel semantics: Enter commits ONLY the active cell, even with a
        // multi-cell selection. Applying to the whole selection is the
        // explicit Ctrl+Enter path (confirm_edit_in_place) — plain Enter
        // one keystroke after Ctrl+A must never rewrite the sheet (#5).
        self.confirm_edit_and_move(1, 0, cx);  // Enter moves down
    }

    /// Commit edit and move up (Shift+Enter, or Up arrow in Edit mode)
    ///
    /// See `confirm_edit` for commit-on-arrow policy.
    pub fn confirm_edit_up(&mut self, cx: &mut Context<Self>) {
        self.confirm_edit_and_move(-1, 0, cx);  // Shift+Enter moves up
    }

    /// Commit any pending edit without moving the cursor.
    /// Call this before file operations (Save, Export) to ensure unsaved edits are captured.
    pub fn commit_pending_edit(&mut self, cx: &mut Context<Self>) {
        if !self.mode.is_editing() {
            return;
        }
        if self.table_edit_target.is_some() {
            self.commit_current_edit(cx);
            return;
        }
        if self.block_if_previewing_cell(cx) { return; }

        // Restore home sheet for cross-sheet formula editing
        self.restore_formula_home_sheet(cx);

        let (row, col) = self.view_state.active_cell();
        let old_value = self.edit_original.clone();
        if self.edit_value == old_value {
            self.cancel_edit(cx);
            return;
        }


        if self.commit_table_header(row, col, &self.edit_value.clone(), cx).is_some() {
            self.cancel_edit(cx);
            return;
        }

        // Convert leading + to = for formulas (Excel compatibility)
        let mut new_value = if self.edit_value.starts_with('+') {
            format!("={}", &self.edit_value[1..])
        } else {
            self.edit_value.clone()
        };

        // Auto-close unmatched parentheses (Excel compatibility)
        if new_value.starts_with('=') {
            let open_count = new_value.chars().filter(|&c| c == '(').count();
            let close_count = new_value.chars().filter(|&c| c == ')').count();
            if open_count > close_count {
                for _ in 0..(open_count - close_count) {
                    new_value.push(')');
                }
            }
        }

        let Some((new_value, literal)) = self.typed_edit_value(new_value, &old_value, cx) else {
            self.cancel_edit(cx);
            return;
        };

        match if literal { None } else { self.commit_calculated_value(row, col, &new_value, cx).or_else(|| self.commit_table_append_value(row, col, &new_value, cx)) } {
            Some(false) => { self.cancel_edit(cx); return; }
            Some(true) => {}
            None if literal => {
                if !self.commit_literal_text(&[(row, col)], &new_value, cx) { self.cancel_edit(cx); return; }
            }
            None => {
                self.record_change(cx, self.sheet_index(cx), row, col, old_value, new_value.clone());
                self.set_cell_value(row, col, &new_value, cx);
            }
        }  // Use helper that updates dep graph
        self.mode = Mode::Navigation;
        self.reset_edit_state();
        self.edit_value.clear();
        self.edit_original.clear();
        self.bump_cells_rev();
        self.is_modified = true;
        // Clear formula state
        self.formula_ref_start_cursor = 0;
        self.formula_highlighted_refs.clear();
        // Non-Enter commit breaks tab chain (Save/Export path)
        self.tab_chain_origin_col = None;

        // Smoke mode: trigger full ordered recompute for dogfooding
        self.maybe_smoke_recalc(cx);

        // Auto-clear invalid marker if cell is now valid (Phase 6C)
        if self.invalid_cells.contains_key(&(row, col)) {
            use visigrid_engine::validation::ValidationResult;
            let result = self.wb(cx).validate_cell(self.sheet_index(cx), row, col);
            if matches!(result, ValidationResult::Valid) {
                self.clear_cell_invalid(row, col);
            }
        }
    }

    /// Check for newly-detected cycles after a cell edit or recalc and show
    /// the cycle banner if needed. This is the single hook that ensures the
    /// "Turn on iterative calculation..." button appears regardless of whether
    /// cycles were introduced via file import, manual editing, or Lua scripting.
    /// Say so when an edit's recalc could not settle a spill chain: the
    /// values on screen are stale and nothing else marks them.
    pub(crate) fn surface_incremental_recalc_problems(&mut self, cx: &mut Context<Self>) {
        let errors = self.wb_mut(cx, |wb| wb.take_incremental_errors());
        if let Some(first) = errors.first() {
            self.status_message = Some(format!("Recalc incomplete: {}", first.error));
        }
    }

    pub(crate) fn maybe_show_cycle_banner(&mut self, cx: &App) {
        if self.should_show_cycle_banner(cx) && !self.cycle_banner.visible {
            self.cycle_banner.show_force();
        }
    }

    /// Run full ordered recompute if enabled (smoke mode or verified mode).
    ///
    /// - Smoke mode (VISIGRID_RECALC=full): Logs to file for dogfooding
    /// - Verified mode: Updates last_recalc_report for status bar display
    pub(crate) fn maybe_smoke_recalc(&mut self, cx: &mut Context<Self>) {
        let smoke_enabled = is_smoke_recalc_enabled();

        // Skip if neither mode is active or we're already in a recalc
        if (!smoke_enabled && !self.verified_mode) || self.in_smoke_recalc {
            return;
        }

        self.in_smoke_recalc = true;
        let report = self.wb_mut(cx, |wb| wb.recompute_full_ordered());

        // Store report for verified mode status bar
        if self.verified_mode {
            self.last_recalc_report = Some(report.clone());
        }

        // Smoke mode logging
        if smoke_enabled {
            let log_line = report.log_line();

            // On Linux/macOS: print to stderr (visible in terminal)
            #[cfg(not(target_os = "windows"))]
            eprintln!("{}", log_line);

            // On all platforms: also write to file (Windows GUI apps don't have stderr)
            use std::io::Write;
            let log_path = dirs::home_dir()
                .map(|p| p.join("smoke.log"))
                .unwrap_or_else(|| std::path::PathBuf::from("smoke.log"));
            if let Ok(mut f) = std::fs::OpenOptions::new()
                .create(true)
                .append(true)
                .open(&log_path)
            {
                let _ = writeln!(f, "{}", log_line);
            }
        }

        self.in_smoke_recalc = false;
    }

    /// Toggle verified mode on/off.
    /// Turn vim-style navigation on or off, and say which it now is.
    ///
    /// Reachable from the command palette because the preferences panel was
    /// the only way in: a user filed an issue asking for vim keybindings while
    /// running a build that had them, having searched and not found the
    /// toggle. A feature nobody can find is indistinguishable from one that
    /// does not exist.
    pub fn toggle_vim_mode(&mut self, cx: &mut Context<Self>) {
        use crate::settings::{Setting, SettingsStore};

        let enabled = !self.vim_mode_enabled(cx);
        cx.update_global::<SettingsStore, _>(|store, _| {
            store.user_settings_mut().navigation.vim_mode = Setting::Value(enabled);
            store.save();
        });
        self.status_message = Some(if enabled {
            "Vim mode on — h j k l to move, i to edit, gg to jump home".to_string()
        } else {
            "Vim mode off".to_string()
        });
        cx.notify();
    }

    pub fn toggle_verified_mode(&mut self, cx: &mut Context<Self>) {
        self.verified_mode = !self.verified_mode;
        if self.verified_mode {
            // Run initial recalc when enabling
            self.in_smoke_recalc = true;
            let report = self.wb_mut(cx, |wb| wb.recompute_full_ordered());
            self.last_recalc_report = Some(report);
            self.in_smoke_recalc = false;
            self.status_message = Some("Verified mode enabled".to_string());
        } else {
            self.last_recalc_report = None;
            self.status_message = Some("Verified mode disabled".to_string());
        }
        cx.notify();
    }

    // =========================================================================
    // Semantic Approval (Fingerprint Boundary)
    // =========================================================================

    /// Approve the current semantic state.
    ///
    /// This captures the current fingerprint as the "known-good" state.
    /// Future changes to formulas, values, or metadata will invalidate approval.
    /// Formatting changes (bold, colors, column widths) do NOT affect approval.
    ///
    /// If already approved and drifted, shows a confirmation dialog first.
    pub fn approve_model(&mut self, note: Option<String>, cx: &mut Context<Self>) {
        // If drifted from a previous approval, show confirmation
        if self.verification_status(cx) == crate::app::VerificationStatus::Drifted {
            self.approval_label_input.clear();
            self.approval_confirm_visible = true;
            cx.notify();
            return;
        }

        self.approve_model_confirmed(note, cx);
    }

    /// Approve without confirmation (called directly or after confirmation).
    pub fn approve_model_confirmed(&mut self, label: Option<String>, cx: &mut Context<Self>) {
        // Compute the current semantic fingerprint
        let fingerprint = visigrid_io::native::compute_semantic_fingerprint(self.wb(cx));

        // Update the persisted semantic verification
        self.semantic_verification = visigrid_io::native::SemanticVerification {
            fingerprint: Some(fingerprint.clone()),
            label: label.clone(),
            timestamp: Some(chrono::Utc::now().to_rfc3339()),
        };

        // Save to file if we have a path
        if let Some(ref path) = self.current_file {
            if let Err(e) = visigrid_io::native::save_semantic_verification(path, &self.semantic_verification) {
                self.status_message = Some(format!("Approved but save failed: {}", e));
                cx.notify();
                return;
            }
        }

        // Track history state for "why drifted" dialog
        self.approved_fingerprint = Some(self.history.fingerprint());
        self.approval_history_len = self.history.undo_count();

        self.approval_confirm_visible = false;
        self.approval_drift_visible = false;
        self.approval_label_input.clear();

        let msg = if let Some(ref l) = label {
            format!("Verified ✓ ({})", l)
        } else {
            "Verified ✓".to_string()
        };
        self.status_message = Some(msg);
        cx.notify();
    }

    /// Cancel the approval confirmation dialog.
    pub fn cancel_approval_confirm(&mut self, cx: &mut Context<Self>) {
        self.approval_confirm_visible = false;
        self.approval_label_input.clear();
        cx.notify();
    }

    /// Clear the approved state.
    pub fn clear_approval(&mut self, cx: &mut Context<Self>) {
        self.semantic_verification = visigrid_io::native::SemanticVerification::default();
        self.approved_fingerprint = None;
        self.approval_history_len = 0;
        self.approval_confirm_visible = false;
        self.approval_drift_visible = false;

        // Clear from file if we have a path
        if let Some(ref path) = self.current_file {
            let _ = visigrid_io::native::save_semantic_verification(path, &self.semantic_verification);
        }

        self.status_message = Some("Verification cleared".to_string());
        cx.notify();
    }

    /// Show the "Why drifted?" panel.
    pub fn show_approval_drift(&mut self, cx: &mut Context<Self>) {
        self.approval_drift_visible = true;
        cx.notify();
    }

    /// Hide the "Why drifted?" panel.
    pub fn hide_approval_drift(&mut self, cx: &mut Context<Self>) {
        self.approval_drift_visible = false;
        cx.notify();
    }

    /// Get the current verification status by comparing expected vs current fingerprint.
    pub fn verification_status(&self, cx: &Context<Self>) -> crate::app::VerificationStatus {
        match &self.semantic_verification.fingerprint {
            None => crate::app::VerificationStatus::Unverified,
            Some(expected) => {
                let current = visigrid_io::native::compute_semantic_fingerprint(self.wb(cx));
                if current == *expected {
                    crate::app::VerificationStatus::Verified
                } else {
                    crate::app::VerificationStatus::Drifted
                }
            }
        }
    }

    /// Get expected and current semantic fingerprints for display in drift dialog.
    pub fn semantic_fingerprint_comparison(&self, cx: &Context<Self>) -> Option<(String, String)> {
        self.semantic_verification.fingerprint.as_ref().map(|expected| {
            let current = visigrid_io::native::compute_semantic_fingerprint(self.wb(cx));
            (expected.clone(), current)
        })
    }

    /// Legacy: Get the current approval status (alias for verification_status).
    pub fn approval_status(&self) -> crate::app::ApprovalStatus {
        // Note: Can't compute here without cx, so fall back to history-based check
        match &self.approved_fingerprint {
            None => crate::app::ApprovalStatus::Unverified,
            Some(approved) => {
                let current = self.history.fingerprint();
                if current == *approved {
                    crate::app::ApprovalStatus::Verified
                } else {
                    crate::app::ApprovalStatus::Drifted
                }
            }
        }
    }

    /// Check if the current state matches the approved fingerprint.
    pub fn is_verified(&self, cx: &Context<Self>) -> bool {
        self.verification_status(cx) == crate::app::VerificationStatus::Verified
    }

    /// Get a display string for the verification status.
    pub fn verification_display(&self, cx: &Context<Self>) -> String {
        match self.verification_status(cx) {
            crate::app::VerificationStatus::Unverified => String::new(),
            crate::app::VerificationStatus::Verified => {
                if let Some(ref label) = self.semantic_verification.label {
                    format!("Verified ✓ ({})", label)
                } else {
                    "Verified ✓".to_string()
                }
            }
            crate::app::VerificationStatus::Drifted => {
                if let Some(ref label) = self.semantic_verification.label {
                    format!("Drifted ⚠ (expected {})", label)
                } else {
                    "Drifted ⚠".to_string()
                }
            }
        }
    }

    /// Count the number of semantic changes since approval (for history-based diff).
    pub fn approval_drift_count(&self) -> (usize, usize) {
        if self.approved_fingerprint.is_none() {
            return (0, 0);
        }

        let current = self.history.fingerprint();
        if self.approved_fingerprint.as_ref() == Some(&current) {
            return (0, 0);
        }

        let entries = self.history.display_entries();
        let mut action_count = 0;
        let mut cell_count = 0;

        for entry in entries.iter().skip(self.approval_history_len) {
            if !entry.is_undoable {
                continue;
            }
            action_count += 1;
            cell_count += entry.affected_cells.len();
        }

        (action_count, cell_count)
    }

    /// Get a summary of what changed since approval (for the drift dialog).
    /// Returns a list of (action_label, affected_range, details) tuples.
    pub fn approval_drift_changes(&self) -> Vec<(String, Option<String>, Vec<(String, String, String)>)> {
        if self.approval_status() != crate::app::ApprovalStatus::Drifted {
            return vec![];
        }

        // Get history entries since approval
        let entries = self.history.display_entries();
        let mut changes = vec![];

        // Show entries after the approval point
        for entry in entries.iter().skip(self.approval_history_len) {
            if !entry.is_undoable {
                continue; // Skip redo entries
            }

            let label = entry.label.clone();
            let location = entry.location.clone();

            // Get cell-level changes if available
            let cell_changes: Vec<(String, String, String)> = entry.affected_cells
                .iter()
                .take(5) // Limit to 5 cells to keep it readable
                .map(|(row, col, old, new)| {
                    // Convert column index to letter (A, B, ... Z, AA, AB, ...)
                    let col_letter = {
                        let mut s = String::new();
                        let mut n = *col;
                        loop {
                            s.insert(0, (b'A' + (n % 26) as u8) as char);
                            if n < 26 { break; }
                            n = n / 26 - 1;
                        }
                        s
                    };
                    let addr = format!("{}{}", col_letter, row + 1);
                    (addr, old.clone(), new.clone())
                })
                .collect();

            changes.push((label, location, cell_changes));
        }

        changes
    }

    /// Force full recalculation of all formulas (F9 - Excel muscle memory).
    ///
    /// In Excel, F9 recalculates all formulas in all open workbooks.
    /// VisiGrid uses automatic recalc, so this is primarily useful for:
    /// - Refreshing volatile functions (NOW, TODAY, RAND, etc.)
    /// - Forcing recalc after external data changes
    /// - Verifying formula results match expectations
    /// Recompute everything. Custom functions and =LUA cells are answered by
    /// the formula adapter installed at startup, which the engine consults on
    /// every path; this is the ordinary full recalc with the time spent in Lua
    /// accounted in the report.
    ///
    /// The load path used to call `recompute_full_ordered` directly, with no
    /// handler, so opening a .sheet containing a custom function turned every
    /// such cell into "Unknown function" until someone pressed F9. That
    /// asymmetry is gone: the handler is process-wide.
    pub fn recompute_with_custom_fns(&mut self, cx: &mut Context<Self>) -> visigrid_engine::recalc::RecalcReport {
        self.wb_mut(cx, crate::scripting::lua_formulas::recompute)
    }


    pub fn recalculate(&mut self, cx: &mut Context<Self>) {
        if self.block_if_previewing(cx) { return; }
        self.in_smoke_recalc = true;

        // Same recompute the load path uses, so F9 and opening a file cannot
        // disagree about whether custom functions are in play.
        let report = self.recompute_with_custom_fns(cx);

        self.in_smoke_recalc = false;

        // Build informative status message
        let cells = report.cells_recomputed;
        let ms = report.duration_ms;
        let verified_suffix = if self.verified_mode { " · Verified" } else { "" };
        let msg = if cells == 0 {
            format!("Recalculated · no formulas{}", verified_suffix)
        } else if ms == 0 {
            format!("Recalculated · {} cells · <1 ms{}", cells, verified_suffix)
        } else {
            format!("Recalculated · {} cells · {} ms{}", cells, ms, verified_suffix)
        };
        self.status_message = Some(msg);

        // Profiler: refresh when panel is open or capture-next is armed
        if self.profiler_visible || self.profiler_capture_next {
            let hotspots = report.hotspot_analysis(self.workbook.read(cx).dep_graph(), 20);
            self.profiler_report = Some(report.clone());
            self.profiler_hotspots = hotspots;
            if self.profiler_capture_next {
                self.profiler_capture_next = false;
                self.profiler_visible = true;
                self.inspector_visible = false;
            }
        }

        // Always store the report so cycle detection works outside verified mode
        self.last_recalc_report = Some(report);

        // Show cycle banner if cycles were newly detected
        self.maybe_show_cycle_banner(cx);

        cx.notify();
    }

    /// Run a full recalc and capture the profiling report.
    ///
    /// Opens the profiler panel with results. Includes Lua timing if custom
    /// functions are registered (GUI-layer best-effort for v1).
    pub fn profile_next_recalc(&mut self, cx: &mut Context<Self>) {
        self.in_smoke_recalc = true;

        let report = self.recompute_with_custom_fns(cx);
        debug_assert!(
            report.phase_lua_total_us <= report.phase_eval_us + 1000,
            "Lua total {}us > eval phase {}us",
            report.phase_lua_total_us, report.phase_eval_us,
        );
        self.in_smoke_recalc = false;

        // Compute hotspot analysis
        let hotspots = report.hotspot_analysis(self.workbook.read(cx).dep_graph(), 20);
        self.profiler_report = Some(report);
        self.profiler_hotspots = hotspots;

        // Open profiler panel
        self.profiler_visible = true;
        self.inspector_visible = false;

        cx.notify();
    }

    /// Reload custom functions from `functions.lua` and recalculate.
    pub fn reload_custom_functions(&mut self, cx: &mut Context<Self>) {
        let status = crate::scripting::lua_formulas::reload();
        match status.error {
            None => {
                let count = status.function_count;
                let mut msg = format!("Loaded {} custom function{}", count, if count == 1 { "" } else { "s" });
                if !status.warnings.is_empty() {
                    msg.push_str(&format!(" ({})", status.warnings.join(", ")));
                }
                self.status_message = Some(msg);
                self.recalculate(cx);
            }
            Some(e) => {
                self.status_message = Some(format!("Custom functions error: {}", e));
            }
        }
        cx.notify();
    }

    /// Commit edit and move right (Right arrow in Edit mode)
    ///
    /// # Commit-on-Arrow Policy (Excel-like fast data entry)
    ///
    /// Direct entry commits on arrows. Explicit text editing uses Left/Right
    /// for the caret; Enter/Tab still commit and navigate.
    /// This enables fast grid data entry without pressing Enter after each cell.
    ///
    /// In Mode::Formula: Arrow keys do ref-picking (Option A), NOT commit.
    /// Exit formula mode with Enter (confirm) or Escape (cancel).
    pub fn confirm_edit_and_move_right(&mut self, cx: &mut Context<Self>) {
        self.confirm_edit_and_move(0, 1, cx);
    }

    /// Commit edit and move left (Left arrow in Edit mode)
    ///
    /// See `confirm_edit_and_move_right` for commit-on-arrow policy.
    pub fn confirm_edit_and_move_left(&mut self, cx: &mut Context<Self>) {
        self.confirm_edit_and_move(0, -1, cx);
    }

    /// Tab commit-and-move-right: in a multi-cell primary selection (with no
    /// additional selections), cycles the active cell right/down inside the range
    /// without collapsing it. On a single cell (or with additional selections),
    /// records the tab-chain origin column, commits, and moves right.
    pub fn confirm_edit_and_tab_right(&mut self, cx: &mut Context<Self>) {
        if self.can_cycle_in_selection() {
            self.tab_chain_origin_col = None;
            if self.mode.is_editing() && !self.commit_current_edit(cx) { return; }
            self.cycle_in_selection(true, true, cx);
            return;
        }
        if self.tab_chain_origin_col.is_none() {
            self.tab_chain_origin_col = Some(self.view_state.active_cell().1);
        }
        self.confirm_edit_and_move(0, 1, cx);
    }

    /// Shift+Tab commit-and-move-left: cycles backward inside a multi-cell
    /// primary selection, or records tab-chain origin and moves left.
    pub fn confirm_edit_and_tab_left(&mut self, cx: &mut Context<Self>) {
        if self.can_cycle_in_selection() {
            self.tab_chain_origin_col = None;
            if self.mode.is_editing() && !self.commit_current_edit(cx) { return; }
            self.cycle_in_selection(true, false, cx);
            return;
        }
        if self.tab_chain_origin_col.is_none() {
            self.tab_chain_origin_col = Some(self.view_state.active_cell().1);
        }
        self.confirm_edit_and_move(0, -1, cx);
    }

    /// Enter key: in a multi-cell primary selection (with no additional
    /// selections), commits any active-cell edit and cycles the active cell
    /// down/right inside the preserved range. On a single cell (or with
    /// additional selections), confirms and moves down with tab-chain return.
    pub fn confirm_edit_enter(&mut self, cx: &mut Context<Self>) {
        if self.can_cycle_in_selection() {
            self.tab_chain_origin_col = None;
            if self.mode.is_editing() && !self.commit_current_edit(cx) { return; }
            self.cycle_in_selection(false, true, cx);
            return;
        }
        if let Some(origin_col) = self.tab_chain_origin_col.take() {
            // Commit the edit if currently editing
            if self.mode.is_editing() && !self.commit_current_edit(cx) { return; }
            // Move to next row at the origin column
            let (row, _) = self.active_view_state().active_cell();
            self.grow_grid_for_down(cx);
            let new_row = self.next_visible_row(row, 1);
            self.close_validation_dropdown(
                crate::validation_dropdown::DropdownCloseReason::SelectionChanged,
                cx,
            );
            // Snap to merge origin if landing on a merged cell
            let (final_row, final_col) = if let Some(merge) = self.sheet(cx).get_merge(new_row, origin_col) {
                merge.start
            } else {
                (new_row, origin_col)
            };
            self.active_view_state_mut().select_cell(final_row, final_col);
            self.ensure_visible(cx);
        } else {
            self.confirm_edit(cx);
        }
    }

    /// Shift+Enter key: cycles backward inside a multi-cell primary selection,
    /// or confirms edit and moves up with tab-chain return.
    pub fn confirm_edit_up_enter(&mut self, cx: &mut Context<Self>) {
        if self.can_cycle_in_selection() {
            self.tab_chain_origin_col = None;
            if self.mode.is_editing() && !self.commit_current_edit(cx) { return; }
            self.cycle_in_selection(false, false, cx);
            return;
        }
        if let Some(origin_col) = self.tab_chain_origin_col.take() {
            if self.mode.is_editing() && !self.commit_current_edit(cx) { return; }
            let (row, _) = self.active_view_state().active_cell();
            let new_row = self.next_visible_row(row, -1);
            self.close_validation_dropdown(
                crate::validation_dropdown::DropdownCloseReason::SelectionChanged,
                cx,
            );
            // Snap to merge origin if landing on a merged cell
            let (final_row, final_col) = if let Some(merge) = self.sheet(cx).get_merge(new_row, origin_col) {
                merge.start
            } else {
                (new_row, origin_col)
            };
            self.active_view_state_mut().select_cell(final_row, final_col);
            self.ensure_visible(cx);
        } else {
            self.confirm_edit_up(cx);
        }
    }

    /// Ctrl+Enter: Multi-edit commit / Fill selection / Open link
    ///
    /// Behavior (Excel muscle memory):
    /// - If editing: apply edit to ALL selected cells with formula shifting
    /// - If navigation + multi-selection: fill selection from primary cell
    /// - If navigation + single cell + link: open link
    /// - If navigation + single cell + no link: start editing
    ///
    /// Multi-edit semantics:
    /// - Applies edited value to all cells in primary selection AND additional_selections
    /// - For formulas: shifts relative references for each target cell
    ///   (e.g., =A1 typed at B2, applied to C3, becomes =B2)
    /// - Absolute references ($A$1) are preserved unchanged
    /// - One undo step for all changes
    pub fn confirm_edit_in_place(&mut self, cx: &mut Context<Self>) {
        if crate::table_filter_ui::has_table_criteria(self.wb(cx)) {
            if self.is_multi_selection() {
                self.fill_table_selection(cx);
            } else if self.mode.is_editing() { self.commit_current_edit(cx); }
            else { self.start_edit(cx); }
            return;
        }
        if !self.mode.is_editing() {
            // Navigation mode: fill selection or open link
            if self.is_multi_selection() {
                // Multi-selection: fill from primary cell (Excel Ctrl+Enter)
                self.fill_selection_from_primary(cx);
                return;
            }
            // Single cell: try to open link, else start editing
            if self.try_open_link(cx) {
                return;
            }
            self.start_edit(cx);
            return;
        }

        if !self.is_multi_selection() {
            let (r,c) = self.view_state.active_cell();
            let r = self.row_view.view_to_data(r);
            let range = visigrid_engine::table::TableRange { start_row:r, end_row:r, start_col:c, end_col:c };
            if (self.edit_value.starts_with('=') && self.sheet(cx).table_at(r,c).is_some()) || matches!(self.wb(cx).table_append_target(self.sheet(cx).id, range), Ok(Some(_))) {
                self.commit_current_edit(cx); return;
            }
        }
        let (header_view_row, header_col) = self.view_state.active_cell();
        if !self.is_multi_selection() && self.sheet(cx).table_header_at(self.row_view.view_to_data(header_view_row), header_col).is_some() {
            self.commit_current_edit(cx);
            return;
        }
        if self.block_selection_table_headers("fill", cx) { return; }

        // Convert leading + to = for formulas (Excel compatibility)
        let mut base_value = if self.edit_value.starts_with('+') {
            format!("={}", &self.edit_value[1..])
        } else {
            self.edit_value.clone()
        };

        // Auto-close unmatched parentheses (Excel compatibility)
        if base_value.starts_with('=') {
            let open_count = base_value.chars().filter(|&c| c == '(').count();
            let close_count = base_value.chars().filter(|&c| c == ')').count();
            if open_count > close_count {
                for _ in 0..(open_count - close_count) {
                    base_value.push(')');
                }
            }
        }

        let (base_value, literal) = match visigrid_engine::number_locale::typed_input(&base_value, crate::settings::number_locale(cx)) {
            visigrid_engine::number_locale::TypedInput::Raw(value) => (value, false),
            visigrid_engine::number_locale::TypedInput::Text(text) => (text, true),
        };

        let is_formula = base_value.starts_with('=');
        let primary_cell = self.view_state.active_cell();  // Base cell for formula reference shifting

        // Collect all target cells from primary selection and additional_selections
        let mut target_cells: Vec<(usize, usize)> = Vec::new();

        // Primary selection rectangle
        let ((min_row, min_col), (max_row, max_col)) = self.selection_range();
        for row in min_row..=max_row {
            for col in min_col..=max_col {
                target_cells.push((row, col));
            }
        }

        // Additional selections (Ctrl+Click)
        for (start, end) in &self.view_state.additional_selections {
            let end = end.unwrap_or(*start);
            let min_r = start.0.min(end.0);
            let max_r = start.0.max(end.0);
            let min_c = start.1.min(end.1);
            let max_c = start.1.max(end.1);
            for row in min_r..=max_r {
                for col in min_c..=max_c {
                    // Avoid duplicates (primary selection might overlap)
                    if !target_cells.contains(&(row, col)) {
                        target_cells.push((row, col));
                    }
                }
            }
        }

        if literal {
            // Text that would read back as a number: written as text, with
            // its own cell-image history (see commit_literal_text).
            let cells: Vec<_> = target_cells.iter().copied()
                .filter(|&(r, c)| self.sheet(cx).get_spill_parent(r, c).is_none())
                .collect();
            self.commit_literal_text(&cells, &base_value, cx);
            self.cancel_edit(cx);
            return;
        }

        let mut changes = Vec::new();

        // Apply to all target cells
        for (row, col) in &target_cells {
            // Skip spill receivers
            if self.sheet(cx).get_spill_parent(*row, *col).is_some() {
                continue;
            }

            let old_value = self.sheet(cx).get_raw(*row, *col);

            // For formulas, shift relative references based on delta from primary cell
            let new_value = if is_formula {
                let delta_row = *row as i32 - primary_cell.0 as i32;
                let delta_col = *col as i32 - primary_cell.1 as i32;
                self.adjust_formula_refs(&base_value, delta_row, delta_col)
            } else {
                base_value.clone()
            };

            if new_value != old_value {
                changes.push(crate::history::CellChange {
                    row: *row,
                    col: *col,
                    old_value,
                    new_value,
                });
            }
        }

        // Apply all changes (batched to defer recalc until all cells set)
        let sheet_index = self.sheet_index(cx);
        self.workbook.update(cx, |wb, _| wb.begin_batch());
        for change in &changes {
            self.set_cell_value(change.row, change.col, &change.new_value, cx);
        }
        self.end_batch_and_broadcast(cx);

        // Record batch for undo
        let had_changes = !changes.is_empty();
        if had_changes {
            self.record_batch(cx, sheet_index, changes);
        }

        // Exit edit mode
        self.mode = Mode::Navigation;
        self.reset_edit_state();
        self.edit_value.clear();
        self.edit_original.clear();
        self.formula_highlighted_refs.clear();
        self.clear_formula_ref_colors();
        self.autocomplete_visible = false;
        self.bump_cells_rev();
        self.is_modified |= had_changes;
        self.maybe_smoke_recalc(cx);

        // Show cycle banner if this edit introduced circular references
        self.maybe_show_cycle_banner(cx);
        self.surface_incremental_recalc_problems(cx);

        // Invalidate trace cache (dependencies may have changed)
        if had_changes {
            self.invalidate_trace_if_needed(cx);
        }

        cx.notify();
    }

    pub fn cancel_edit(&mut self, cx: &mut Context<Self>) {
        // Restore home sheet for cross-sheet formula editing
        self.restore_formula_home_sheet(cx);
        self.mode = Mode::Navigation;
        self.reset_edit_state();
        self.edit_value.clear();
        self.edit_original.clear();
        self.formula_highlighted_refs.clear();
        self.clear_formula_ref_colors();
        self.autocomplete_visible = false;
        self.tab_chain_origin_col = None;  // Escape breaks tab chain
        self.stop_caret_blink();
        cx.notify();
    }

    // =========================================================================
    // Caret Blinking
    // =========================================================================

    /// Start the caret blink timer. Called when entering edit mode.
    pub fn start_caret_blink(&mut self, cx: &mut Context<Self>) {
        use std::time::Duration;

        self.caret_visible = true;
        self.caret_last_activity = std::time::Instant::now();

        // Cancel any existing blink task
        self.caret_blink_task = None;

        // Spawn repeating blink task
        let task = cx.spawn(async move |this, cx| {
            let blink_interval = Duration::from_millis(530);
            let idle_delay = Duration::from_millis(500);

            loop {
                // Wait for blink interval
                smol::Timer::after(blink_interval).await;

                // Update caret visibility
                let should_continue = this.update(cx, |this, cx| {
                    // Don't blink if not editing (cell or sheet rename)
                    let is_sheet_renaming = this.renaming_sheet.is_some() && !this.sheet_rename_select_all;
                    if !this.mode.is_editing() && !is_sheet_renaming {
                        return false;
                    }

                    // Don't blink if there's a text selection (cell edit only)
                    if this.edit_selection_anchor.is_some() {
                        this.caret_visible = true;
                        cx.notify();
                        return true;
                    }

                    // Don't blink during active typing (wait for idle)
                    if this.caret_last_activity.elapsed() < idle_delay {
                        this.caret_visible = true;
                        cx.notify();
                        return true;
                    }

                    // Toggle visibility
                    this.caret_visible = !this.caret_visible;
                    cx.notify();
                    true
                });

                match should_continue {
                    Ok(true) => continue,
                    _ => break,
                }
            }
        });

        self.caret_blink_task = Some(task);
    }

    /// Stop the caret blink timer. Called when leaving edit mode.
    pub fn stop_caret_blink(&mut self) {
        self.caret_blink_task = None;
        self.caret_visible = true;
    }

    /// Reset caret activity timestamp. Called on text edits and cursor moves.
    /// Keeps caret visible and resets the idle timer.
    pub fn reset_caret_activity(&mut self) {
        self.caret_visible = true;
        self.caret_last_activity = std::time::Instant::now();
    }

    // =========================================================================
    // Text Manipulation
    // =========================================================================

    /// Delete selected text and return true if there was a selection
    pub(crate) fn delete_edit_selection(&mut self) -> bool {
        if let Some((start_byte, end_byte)) = self.edit_selection_range() {
            // start_byte and end_byte are already byte offsets
            let start_byte = start_byte.min(self.edit_value.len());
            let end_byte = end_byte.min(self.edit_value.len());
            self.edit_value.replace_range(start_byte..end_byte, "");
            self.edit_cursor = start_byte;
            self.edit_selection_anchor = None;
            true
        } else {
            false
        }
    }

    pub fn backspace(&mut self, cx: &mut Context<Self>) {
        if self.mode.is_editing() {
            // Text edit: clear ref_target and suppression so autocomplete can reopen
            if self.mode.is_formula() {
                self.formula_ref_cell = None;
                self.formula_ref_end = None;
            }
            self.autocomplete_suppressed = false;
            self.autocomplete_selected = 0;
            self.reset_caret_activity();

            // If there's a selection, delete it
            if self.delete_edit_selection() {
                // Recompute mode (deleting '=' at start should exit formula mode)
                self.recompute_edit_mode();
                // Update highlighted refs for formulas
                if self.mode.is_formula() {
                    self.update_formula_refs(cx);
                    self.clear_formula_nav_override();
                    self.update_formula_nav_mode();
                }
                self.edit_scroll_dirty = true;
                self.formula_bar_cache_dirty = true;
                self.update_autocomplete(cx);
                cx.notify();
                return;
            }
            // Otherwise delete char before cursor (byte-indexed)
            if self.edit_cursor > 0 {
                let prev_byte = self.prev_char_boundary(self.edit_cursor);
                let curr_byte = self.edit_cursor.min(self.edit_value.len());
                self.edit_value.replace_range(prev_byte..curr_byte, "");
                self.edit_cursor = prev_byte;
                // Recompute mode (deleting '=' at start should exit formula mode)
                self.recompute_edit_mode();
                // Update highlighted refs for formulas
                if self.mode.is_formula() {
                    self.update_formula_refs(cx);
                    self.clear_formula_nav_override();
                    self.update_formula_nav_mode();
                }
                self.edit_scroll_dirty = true;
                self.formula_bar_cache_dirty = true;
                self.update_autocomplete(cx);
                cx.notify();
            }
        }
    }

    pub fn delete_char(&mut self, cx: &mut Context<Self>) {
        if self.mode.is_editing() {
            // Text edit: clear ref_target and suppression so autocomplete can reopen
            if self.mode.is_formula() {
                self.formula_ref_cell = None;
                self.formula_ref_end = None;
            }
            self.autocomplete_suppressed = false;
            self.autocomplete_selected = 0;
            self.reset_caret_activity();

            // If there's a selection, delete it
            if self.delete_edit_selection() {
                // Recompute mode (deleting '=' at start should exit formula mode)
                self.recompute_edit_mode();
                // Update highlighted refs for formulas
                if self.mode.is_formula() {
                    self.update_formula_refs(cx);
                    self.clear_formula_nav_override();
                    self.update_formula_nav_mode();
                }
                self.edit_scroll_dirty = true;
                self.formula_bar_cache_dirty = true;
                self.update_autocomplete(cx);
                cx.notify();
                return;
            }
            // Otherwise delete char at cursor (byte-indexed)
            let len = self.edit_value.len();
            if self.edit_cursor < len {
                let curr_byte = self.edit_cursor;
                let next_byte = self.next_char_boundary(curr_byte);
                self.edit_value.replace_range(curr_byte..next_byte, "");
                // Cursor stays at same byte position (deleted forward)
                // Recompute mode (deleting '=' at start should exit formula mode)
                self.recompute_edit_mode();
                // Update highlighted refs for formulas
                if self.mode.is_formula() {
                    self.update_formula_refs(cx);
                    self.clear_formula_nav_override();
                    self.update_formula_nav_mode();
                }
                self.edit_scroll_dirty = true;
                self.formula_bar_cache_dirty = true;
                self.update_autocomplete(cx);
                cx.notify();
            }
        }
    }

    pub fn insert_char(&mut self, c: char, cx: &mut Context<Self>) {
        if crate::table_filter_ui::has_table_criteria(self.wb(cx)) && !self.mode.is_editing() {
            self.start_edit_clear(cx);
            if !self.mode.is_editing() { return; }
        }
        if self.mode.is_editing() {
            // In Formula mode, typing an operator finalizes the current reference
            if self.mode.is_formula() && self.formula_ref_cell.is_some() {
                if Self::is_formula_operator(c) {
                    self.finalize_formula_reference();
                } else {
                    // Non-operator character: clear ref_target since we're typing, not navigating
                    self.formula_ref_cell = None;
                    self.formula_ref_end = None;
                }
            }

            // Delete selection if any (replaces selected text)
            self.delete_edit_selection();

            // Insert at cursor byte position
            let byte_idx = self.edit_cursor.min(self.edit_value.len());
            self.edit_value.insert(byte_idx, c);
            self.edit_cursor = byte_idx + c.len_utf8();  // Advance by byte length of char

            // Recompute mode: typing '=' at start should transition to Formula mode
            self.recompute_edit_mode();

            // Update highlighted refs for formulas
            if self.mode.is_formula() {
                self.update_formula_refs(cx);
                // Buffer mutation clears F2 override, then auto-switch based on caret
                self.clear_formula_nav_override();
                self.update_formula_nav_mode();
            }

            // Text edit: clear suppression so autocomplete can reopen
            self.autocomplete_suppressed = false;
            self.autocomplete_selected = 0;

            // Reset caret blink (keep visible while typing)
            self.reset_caret_activity();

            // Mark scroll/cache dirty
            self.edit_scroll_dirty = true;
            self.formula_bar_cache_dirty = true;

            // Update autocomplete for formulas
            self.update_autocomplete(cx);
        } else {
            // Start editing with this character — clear copy/cut border overlay
            self.clipboard_visual_range = None;

            let (row, col) = self.view_state.active_cell();

            // Block editing spill receivers
            if let Some((parent_row, parent_col)) = self.sheet(cx).get_spill_parent(row, col) {
                let parent_ref = self.cell_ref_at(parent_row, parent_col);
                self.status_message = Some(format!("Cannot edit spill range. Edit {} instead.", parent_ref));
                cx.notify();
                return;
            }
            if self.block_if_pivot(row, col, row, col, "edit", cx) { return; }

            self.edit_original = self.sheet(cx).get_raw(row, col);
            self.clear_edit_marks();
            self.edit_value = c.to_string();
            self.edit_cursor = c.len_utf8();  // Byte offset after first char

            // Record home sheet and cell for cross-sheet formula references
            self.formula_home_sheet = Some(self.wb(cx).active_sheet_index());
            self.formula_edit_cell = Some((row, col));

            // Enter Formula mode if starting with = or +
            if c == '=' || c == '+' {
                self.enter_formula_mode();
            } else {
                self.mode = Mode::Edit;
            }

            // Mark scroll/cache dirty
            self.edit_scroll_dirty = true;
            self.formula_bar_cache_dirty = true;
            self.formula_bar_scroll_x = 0.0;
            self.text_edit_caret_mode = false;
            self.active_editor = EditorSurface::Cell;

            // Start caret blinking
            self.start_caret_blink(cx);

            // Update autocomplete for formulas
            self.update_autocomplete(cx);
        }
        cx.notify();
    }

    /// Check if character is a formula operator that finalizes a reference
    fn is_formula_operator(c: char) -> bool {
        matches!(c, '+' | '-' | '*' | '/' | '^' | '&' | '=' | '<' | '>' | ',' | '(' | ')' | ':' | ';')
    }

    /// Finalize the current formula reference (clear the active reference state)
    pub(crate) fn finalize_formula_reference(&mut self) {
        self.formula_ref_cell = None;
        self.formula_ref_end = None;
    }

    // =========================================================================
    // Edit Movement and Link Opening
    // =========================================================================

    /// Commit the current edit without moving the cursor or changing selection.
    /// Returns true if an edit was actually committed (was in editing mode).
    /// Used by `confirm_edit_and_move` and `confirm_edit_enter`.
    /// If we navigated to another sheet for cross-sheet ref picking,
    /// switch back to the home sheet and restore the edit cell position.
    pub(crate) fn restore_formula_home_sheet(&mut self, cx: &mut Context<Self>) {
        if let Some(home_sheet) = self.formula_home_sheet {
            let current = self.wb(cx).active_sheet_index();
            if current != home_sheet {
                self.activate_sheet(home_sheet, cx);
            }
            if let Some(edit_cell) = self.formula_edit_cell {
                if self.view_state.active_cell() != edit_cell {
                    self.view_state.set_single_cell(edit_cell);
                }
            }
        }
    }

    /// Commit the in-progress edit without moving the selection.
    ///
    /// pub(crate) so the Escape handler can reach it: vim mode commits in
    /// place there, where the spreadsheet default abandons the edit.
    pub(crate) fn commit_current_edit(&mut self, cx: &mut Context<Self>) -> bool {
        if !self.mode.is_editing() {
            return false;
        }

        if self.table_edit_target.is_some() { return self.commit_table_cell_edit(cx); }
        if self.block_if_previewing_cell(cx) { return false; }
        // Restore home sheet for cross-sheet formula editing
        self.restore_formula_home_sheet(cx);

        // Clear copy/cut border overlay on edit commit
        self.clipboard_visual_range = None;

        let (row, col) = self.view_state.active_cell();
        let old_value = self.edit_original.clone();
        if self.edit_value == old_value {
            self.cancel_edit(cx);
            return true;
        }


        if let Some(success) = self.commit_table_header(row, col, &self.edit_value.clone(), cx) {
            let tab_origin = self.tab_chain_origin_col;
            self.cancel_edit(cx);
            if success { self.tab_chain_origin_col = tab_origin; }
            return success;
        }

        // Convert leading + to = for formulas (Excel compatibility)
        let mut new_value = if self.edit_value.starts_with('+') {
            format!("={}", &self.edit_value[1..])
        } else {
            self.edit_value.clone()
        };

        // Auto-close unmatched parentheses (Excel compatibility)
        if new_value.starts_with('=') {
            let open_count = new_value.chars().filter(|&c| c == '(').count();
            let close_count = new_value.chars().filter(|&c| c == ')').count();
            if open_count > close_count {
                for _ in 0..(open_count - close_count) {
                    new_value.push(')');
                }
            }
        }

        // Capture raw edit value before clearing for percent auto-format check
        let raw_edit = self.edit_value.clone();

        let Some((new_value, literal)) = self.typed_edit_value(new_value, &old_value, cx) else {
            self.cancel_edit(cx);
            return true;
        };

        match if literal { None } else { self.commit_calculated_value(row, col, &new_value, cx).or_else(|| self.commit_table_append_value(row, col, &new_value, cx)) } {
            Some(false) => { self.cancel_edit(cx); return false; }
            Some(true) => {}
            None if literal => {
                if !self.commit_literal_text(&[(row, col)], &new_value, cx) { self.cancel_edit(cx); return false; }
            }
            None => {
                self.record_change(cx, self.sheet_index(cx), row, col, old_value, new_value.clone());
                self.set_cell_value(row, col, &new_value, cx);
            }
        }

        // Auto-apply Percent format when user typed "X%" and cell format is General
        if raw_edit.trim().ends_with('%') {
            let current_fmt = self.sheet(cx).get_format(row, col).number_format.clone();
            if matches!(current_fmt, visigrid_engine::cell::NumberFormat::General) {
                let fmt = visigrid_engine::cell::NumberFormat::Percent { decimals: 0 };
                self.with_active_sheet_mut(cx, |s| s.set_number_format(row, col, fmt));
            }
        }

        self.mode = Mode::Navigation;
        self.reset_edit_state();
        self.edit_value.clear();
        self.edit_original.clear();
        self.bump_cells_rev();
        self.is_modified = true;
        // Clear formula reference state
        self.formula_ref_start_cursor = 0;
        // Clear formula highlighting state
        self.formula_highlighted_refs.clear();
        self.clear_formula_ref_colors();
        // Close autocomplete
        self.autocomplete_visible = false;
        // Reset editor surface
        self.active_editor = EditorSurface::Cell;
        // Stop caret blinking
        self.stop_caret_blink();

        // Smoke mode: trigger full ordered recompute for dogfooding
        self.maybe_smoke_recalc(cx);

        // Show cycle banner if this edit introduced circular references
        self.maybe_show_cycle_banner(cx);
        self.surface_incremental_recalc_problems(cx);

        cx.notify();

        true
    }

    fn commit_table_cell_edit(&mut self, cx: &mut Context<Self>) -> bool {
        if self.block_if_previewing_only(cx) { return false; }
        let Some((sheet, row, col, revision)) = self.table_edit_target else { return false; };
        if self.wb(cx).revision() != revision {
            self.status_message = Some("The workbook changed while editing. Cancel this edit and try again.".into());
            cx.notify();
            return false;
        }
        self.restore_formula_home_sheet(cx);
        if self.sheet_index(cx) != sheet { return false; }
        self.sync_table_view(cx);
        if let Some(view_row) = self.row_view.data_to_view(row) {
            if self.view_state.active_cell() != (view_row, col) {
                self.view_state.set_single_cell((view_row, col));
            }
        }
        if self.edit_value == self.edit_original { self.cancel_edit(cx); return true; }
        let mut value = if self.edit_value.starts_with('+') { format!("={}", &self.edit_value[1..]) } else { self.edit_value.clone() };
        if value.starts_with('=') {
            let missing = value.matches('(').count().saturating_sub(value.matches(')').count());
            value.extend(std::iter::repeat_n(')', missing));
        }
        let original = self.edit_original.clone();
        let Some((value, literal)) = self.typed_edit_value(value, &original, cx) else { self.cancel_edit(cx); return true; };
        let mut write = crate::table_edit::TableCellWrite::value(row, col, value);
        write.literal_text = literal;
        if self.edit_value.trim().ends_with('%') && matches!(self.sheet(cx).get_format(row,col).number_format, visigrid_engine::cell::NumberFormat::General) {
            let mut format = self.sheet(cx).get_format(row,col).clone();
            format.number_format = visigrid_engine::cell::NumberFormat::Percent { decimals: 0 };
            write.format = Some(format);
        }
        match self.try_typed_table_append(&write, cx) {
            Some(false) => return false,
            Some(true) => {},
            None => { if !self.apply_table_cell_writes(vec![write], "Edit cell", cx) { return false; } }
        }
        let still_visible = self.row_view.data_to_view(row).is_some_and(|r| self.row_view.is_view_row_visible(r));
        self.formula_edit_cell = None;
        let tab_origin = self.tab_chain_origin_col;
        self.cancel_edit(cx);
        self.tab_chain_origin_col = tab_origin;
        self.maybe_show_cycle_banner(cx);
        // A filtered-out record already moved focus to its nearest visible
        // neighbor. Suppress a second Enter/Tab move that would skip that record.
        still_visible
    }

    fn confirm_edit_and_move(&mut self, dr: i32, dc: i32, cx: &mut Context<Self>) {
        if !self.mode.is_editing() {
            // Not editing - just move (Excel behavior)
            self.move_selection(dr, dc, cx);
            return;
        }

        if !self.commit_current_edit(cx) { return; }

        // Move after confirming
        self.move_selection(dr, dc, cx);
    }

    /// Fill selection from primary cell (Ctrl+Enter in navigation mode with multi-selection)
    ///
    /// Excel muscle memory: select range, type in first cell, Ctrl+Enter fills all.
    /// This is the navigation-mode equivalent - fills from existing primary cell content.
    fn fill_selection_from_primary(&mut self, cx: &mut Context<Self>) {
        use crate::history::CellChange;
        use visigrid_engine::provenance::MutationOp;

        // Only merges inside the selected areas get in the way.
        for ((r0, c0), (r1, c1)) in self.all_selection_ranges() {
            if self.block_if_merges_in("fill selection", (r0, c0, r1, c1), cx) { return; }
        }
        if self.block_if_selection_in_pivot("fill", cx) { return; }
        if self.block_selection_table_headers("fill", cx) { return; }

        let primary_cell = self.view_state.active_cell();
        let base_value = self.sheet(cx).get_raw(primary_cell.0, primary_cell.1);

        let is_formula = base_value.starts_with('=');

        // Collect all target cells (excluding primary cell itself)
        let mut target_cells: Vec<(usize, usize)> = Vec::new();

        // Primary selection rectangle
        let ((min_row, min_col), (max_row, max_col)) = self.selection_range();
        for row in min_row..=max_row {
            for col in min_col..=max_col {
                if (row, col) != primary_cell {
                    target_cells.push((row, col));
                }
            }
        }

        // Additional selections (Ctrl+Click)
        for (start, end) in &self.view_state.additional_selections {
            let end = end.unwrap_or(*start);
            let min_r = start.0.min(end.0);
            let max_r = start.0.max(end.0);
            let min_c = start.1.min(end.1);
            let max_c = start.1.max(end.1);
            for row in min_r..=max_r {
                for col in min_c..=max_c {
                    if (row, col) != primary_cell && !target_cells.contains(&(row, col)) {
                        target_cells.push((row, col));
                    }
                }
            }
        }

        if target_cells.is_empty() {
            return;
        }

        let mut changes = Vec::new();
        let mut filled_count = 0;
        let mut skipped_spill = 0;

        self.wb_mut(cx, |wb| wb.begin_batch());
        for (row, col) in &target_cells {
            // Skip spill receivers
            if self.sheet(cx).get_spill_parent(*row, *col).is_some() {
                skipped_spill += 1;
                continue;
            }

            let old_value = self.sheet(cx).get_raw(*row, *col);

            // For formulas, shift relative references based on delta from primary cell
            let new_value = if is_formula {
                let delta_row = *row as i32 - primary_cell.0 as i32;
                let delta_col = *col as i32 - primary_cell.1 as i32;
                self.adjust_formula_refs(&base_value, delta_row, delta_col)
            } else {
                base_value.clone()
            };

            if old_value != new_value {
                changes.push(CellChange {
                    row: *row,
                    col: *col,
                    old_value,
                    new_value: new_value.clone(),
                });
            }
            self.set_cell_value(*row, *col, &new_value, cx);
            filled_count += 1;
        }
        self.end_batch_and_broadcast(cx);

        let sheet_id = self.sheet(cx).id;
        let sheet_name = self.sheet(cx).name.clone();
        if !changes.is_empty() {
            let provenance = MutationOp::MultiEdit {
                sheet: sheet_id,
                cells: target_cells.clone(),
                value: base_value.clone(),
            }.to_provenance(&sheet_name);
            self.record_batch_with_provenance(cx, self.sheet_index(cx), changes, Some(provenance));
            self.bump_cells_rev();
            self.is_modified = true;

            // Smoke mode: trigger full ordered recompute for dogfooding
            self.maybe_smoke_recalc(cx);
        }

        self.view_state.additional_selections.clear();

        // Status message with optional spill skip note
        let status = if skipped_spill > 0 {
            format!("Filled {} cells (skipped {} spill)", filled_count, skipped_spill)
        } else {
            format!("Filled {} cells", filled_count)
        };
        self.status_message = Some(status);
        cx.notify();
    }

    /// Try to open a detected link in the current cell.
    /// Returns true if a link was found and opened, false otherwise.
    pub fn try_open_link(&mut self, cx: &mut Context<Self>) -> bool {
        use crate::links;

        // Guard: only open links from single-cell selection
        if self.is_multi_selection() {
            return false;
        }

        // Guard: debounce - ignore if already opening a link
        if self.link_open_in_flight {
            return false;
        }

        let (row, col) = self.view_state.active_cell();
        let cell_value = self.sheet(cx).get_display(row, col);

        if let Some(target) = links::detect_link(&cell_value) {
            let open_string = target.open_string();
            let target_desc = match &target {
                links::LinkTarget::Url(_) => "Opening URL...",
                links::LinkTarget::Email(_) => "Opening email...",
                links::LinkTarget::Path(_) => "Opening file...",
            };

            // Mark as in-flight
            self.link_open_in_flight = true;

            // Open asynchronously to avoid blocking the UI
            cx.spawn(async move |this, cx| {
                let result = open::that(&open_string);

                let _ = this.update(cx, |this, cx| {
                    this.link_open_in_flight = false;
                    this.status_message = Some(match result {
                        Ok(()) => format!("Opened: {}", open_string),
                        Err(e) => format!("Couldn't open link: {}", e),
                    });
                    cx.notify();
                });
            }).detach();

            self.status_message = Some(target_desc.to_string());
            cx.notify();
            true
        } else {
            false
        }
    }

    /// Detect link in current cell (for status bar hint)
    pub fn detected_link(&self, cx: &App) -> Option<crate::links::LinkTarget> {
        let (row, col) = self.view_state.active_cell();
        let cell_value = self.sheet(cx).get_display(row, col);
        crate::links::detect_link(&cell_value)
    }
}

impl Spreadsheet {
    /// Copy formula from cell above (Ctrl+')
    pub fn copy_formula_above(&mut self, cx: &mut Context<Self>) {
        if self.block_if_previewing(cx) { return; }
        let (row, col) = self.view_state.active_cell();
        if row == 0 {
            self.status_message = Some("No cell above".to_string());
            cx.notify();
            return;
        }
        let source = self.sheet(cx).get_raw(row - 1, col);
        if source.is_empty() {
            self.status_message = Some("Cell above is empty".to_string());
            cx.notify();
            return;
        }
        let new_value = if source.starts_with('=') {
            self.adjust_formula_refs(&source, 1, 0)
        } else {
            source
        };
        let old_value = self.sheet(cx).get_raw(row, col);
        self.set_cell_value(row, col, &new_value, cx);
        self.record_change(cx, self.sheet_index(cx), row, col, old_value, new_value);
        self.is_modified = true;
        self.status_message = Some("Copied formula from above".to_string());
        cx.notify();
    }
    /// Copy display value from cell above (Ctrl+Shift+")
    pub fn copy_value_above(&mut self, cx: &mut Context<Self>) {
        if self.block_if_previewing(cx) { return; }
        let (row, col) = self.view_state.active_cell();
        if row == 0 {
            self.status_message = Some("No cell above".to_string());
            cx.notify();
            return;
        }
        let display = self.sheet(cx).get_display(row - 1, col);
        if display.is_empty() {
            self.status_message = Some("Cell above is empty".to_string());
            cx.notify();
            return;
        }
        let old_value = self.sheet(cx).get_raw(row, col);
        self.set_cell_value(row, col, &display, cx);
        self.record_change(cx, self.sheet_index(cx), row, col, old_value, display);
        self.is_modified = true;
        self.status_message = Some("Copied value from above".to_string());
        cx.notify();
    }
}

impl Spreadsheet {
    /// The text the editor starts with for a cell: the stored input, with a
    /// number written in the user's decimal separator.
    pub(crate) fn edit_text_at(&self, row: usize, col: usize, cx: &App) -> String {
        self.sheet(cx).get_edit_text(row, col, crate::settings::number_locale(cx))
    }

    /// The editor's value as invariant cell input, and whether it must be
    /// stored as literal text. With a decimal comma, `1,5` becomes `1.5` and
    /// `1.5` stays text. None when the edit means what the cell already holds,
    /// so committing a number unchanged is a no-op.
    pub(crate) fn typed_edit_value(&self, value: String, original: &str, cx: &App) -> Option<(String, bool)> {
        use visigrid_engine::number_locale::{typed_input, TypedInput};
        match typed_input(&value, crate::settings::number_locale(cx)) {
            TypedInput::Raw(raw) if raw != value && raw == original => None,
            TypedInput::Raw(raw) => Some((raw, false)),
            TypedInput::Text(text) => Some((text, true)),
        }
    }

    /// Store `text` as text in each cell. Ordinary edits replay their input
    /// string on undo/redo, which would read `1.5` back as a number, so this
    /// goes through the cell-image history instead.
    pub(crate) fn commit_literal_text(&mut self, cells: &[(usize, usize)], text: &str, cx: &mut Context<Self>) -> bool {
        if self.cloud_live_enabled() {
            self.status_message = Some(format!(
                "\"{text}\" is not a number with the decimal comma. Type it with a comma, or set Preferences > Decimal separator to Point."
            ));
            cx.notify();
            return false;
        }
        let writes = cells
            .iter()
            .map(|&(row, col)| {
                let mut write = crate::table_edit::TableCellWrite::value(row, col, text.to_string());
                write.literal_text = true;
                write
            })
            .collect();
        self.apply_table_cell_writes(writes, "Edit cell", cx)
    }
}
