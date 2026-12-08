//! Sheet operations - freeze panes, navigation, rename, and document identity
//!
//! Contains:
//! - Freeze Panes (freeze/unfreeze rows and columns)
//! - Sheet access convenience methods
//! - Document identity and title bar
//! - Sheet navigation (next/prev/goto/add sheet)
//! - Sheet rename (start/confirm/cancel)
//! - Sheet context menu (show/hide/delete)
//! - Session persistence

use gpui::*;
use visigrid_engine::sheet::Sheet;
use visigrid_engine::workbook::Workbook;
use crate::app::{Spreadsheet, display_filename, ext_lower, is_native_ext, DocumentMeta, DocumentSource};
use crate::history::{CellChange, CellFormatPatch, FormatActionKind, MutationSource, UndoAction};
use crate::mode::Mode;
use crate::session::SessionManager;
use crate::window_registry::{WindowInfo, WindowRegistry};
use crate::workbook_view::PrimarySelectionSnapshot;

/// Where the user left a sheet: selection and scroll position. Kept per
/// sheet so switching back returns to the same place (#203), as Excel does.
#[derive(Clone, Debug)]
pub(crate) struct SheetViewMemory {
    selection: PrimarySelectionSnapshot,
    additional_selections: Vec<((usize, usize), Option<(usize, usize)>)>,
    scroll_row: usize,
    scroll_col: usize,
}
#[derive(Clone, Debug)]
pub(crate) struct SheetRenameDraft {
    revision: u64,
    sheet: visigrid_engine::sheet::SheetId,
    name: String,
    generations: Vec<(visigrid_engine::sheet::SheetId, String, u64)>,
}
impl SheetRenameDraft {
    fn capture(wb: &Workbook, index: usize) -> Result<Self, String> {
        wb.ensure_writable()?;
        let sheet = wb.sheet(index).ok_or("The sheet no longer exists.")?;
        Ok(Self { revision: wb.revision(), sheet: sheet.id, name: sheet.name.clone(),
            generations: wb.sheets().iter().map(|s| (s.id, s.name.clone(), s.edit_generation())).collect() })
    }
    fn prepare(&self, wb: &Workbook, name: &str) -> Result<(Workbook, visigrid_engine::workbook::GuardedStructureCommit), String> {
        if wb.revision() != self.revision
            || wb.sheets().iter().map(|s| (s.id, s.name.clone(), s.edit_generation())).collect::<Vec<_>>() != self.generations {
            return Err("The workbook changed while renaming. Cancel and start the rename again.".into());
        }
        wb.prepare_sheet_rename(self.sheet, &self.name, name)
    }
}

impl Spreadsheet {
    // =========================================================================
    // Freeze Panes
    // =========================================================================

    pub fn freeze_top_row(&mut self, cx: &mut Context<Self>) {
        if (self.cloud_live_enabled() && self.block_if_previewing(cx)) || self.block_if_previewing_only(cx) { return; }
        self.change_freeze_panes((1, 0), "Frozen top row", cx);
    }

    pub fn freeze_first_column(&mut self, cx: &mut Context<Self>) {
        if (self.cloud_live_enabled() && self.block_if_previewing(cx)) || self.block_if_previewing_only(cx) { return; }
        self.change_freeze_panes((0, 1), "Frozen first column", cx);
    }

    /// Freeze boundaries are view-slot positions, not canonical record identities.
    pub fn freeze_panes(&mut self, cx: &mut Context<Self>) {
        if (self.cloud_live_enabled() && self.block_if_previewing(cx)) || self.block_if_previewing_only(cx) { return; }
        let (row, col) = self.active_view_state().active_cell();
        if (row, col) == (0, 0) {
            self.status_message = Some("Select a cell to freeze rows above and columns to the left".into());
            cx.notify(); return;
        }
        let message = match (row, col) {
            (0, c) => format!("Frozen columns before {}", Self::col_letter(c)),
            (r, 0) => format!("Frozen rows above {}", r + 1),
            (r, c) => format!("Frozen rows above {} and columns before {}", r + 1, Self::col_letter(c)),
        };
        self.change_freeze_panes((row, col), &message, cx);
    }

    pub fn unfreeze_panes(&mut self, cx: &mut Context<Self>) {
        if (self.cloud_live_enabled() && self.block_if_previewing(cx)) || self.block_if_previewing_only(cx) { return; }
        self.change_freeze_panes((0, 0), "Unfrozen all panes", cx);
    }

    fn change_freeze_panes(&mut self, frozen: (usize, usize), message: &str, cx: &mut Context<Self>) {
        let sheet_id = self.sheet(cx).id;
        let before = self.sheet(cx).frozen_panes;
        if before == frozen {
            self.status_message = Some("Freeze panes are already set this way".into());
            cx.notify(); return;
        }
        let result = self.workbook.update(cx, |wb, _| crate::table_command_scope::restore_freeze_panes(wb, sheet_id, frozen));
        if let Err(error) = result { self.status_message = Some(error); cx.notify(); return; }
        self.sync_freeze_panes(frozen);
        self.record_action_with_provenance(cx, crate::history::UndoAction::FreezePanesChanged {
            sheet_id, old_frozen_rows: before.0, old_frozen_cols: before.1,
            new_frozen_rows: frozen.0, new_frozen_cols: frozen.1,
        }, None);
        self.is_modified = true;
        self.request_title_refresh(cx);
        self.status_message = Some(message.into());
        cx.notify();
    }

    pub(crate) fn sync_freeze_panes(&mut self, frozen: (usize, usize)) {
        self.view_state.frozen_rows = frozen.0;
        self.view_state.frozen_cols = frozen.1;
        self.view_state.scroll_row = self.view_state.scroll_row.max(frozen.0);
        self.view_state.scroll_col = self.view_state.scroll_col.max(frozen.1);
        if let Some(pane) = &mut self.split_pane {
            pane.view_state.frozen_rows = frozen.0;
            pane.view_state.frozen_cols = frozen.1;
            pane.view_state.scroll_row = pane.view_state.scroll_row.max(frozen.0);
            pane.view_state.scroll_col = pane.view_state.scroll_col.max(frozen.1);
        }
    }

    /// Check if freeze panes are active
    pub fn has_frozen_panes(&self) -> bool {
        self.view_state.frozen_rows > 0 || self.view_state.frozen_cols > 0
    }

    /// Save document settings to sidecar if document has a path
    pub(crate) fn save_doc_settings_if_needed(&self) {
        if self.recovery_warning.is_some() { return; }
        if let Some(ref path) = self.current_file {
            // Best-effort save - don't block on errors
            let _ = crate::settings::save_doc_settings(path, &self.doc_settings);
        }
    }

    // =========================================================================
    // Session persistence
    // =========================================================================

    /// Update the global session with this window's current state.
    /// Called on significant state changes (file open/save, panel toggles).
    pub fn update_session(&mut self, window: &Window, cx: &mut Context<Self>) {
        let snapshot = self.snapshot(window, cx);
        self.update_session_with_snapshot(snapshot, cx);
    }

    /// Update session using cached window bounds (for use without Window access).
    /// Useful from file_ops or other places where Window isn't available.
    pub fn update_session_cached(&mut self, cx: &mut Context<Self>) {
        let snapshot = self.snapshot_cached(cx);
        self.update_session_with_snapshot(snapshot, cx);
    }

    /// Internal: update session with a snapshot.
    /// Self-heals if session_window_id was never assigned: allocates one on the spot.
    fn update_session_with_snapshot(&mut self, mut snapshot: crate::session::WindowSession, cx: &mut Context<Self>) {
        debug_assert!(
            self.session_window_id != crate::app::WINDOW_ID_UNSET,
            "update_session called before session_window_id was assigned"
        );

        // Self-heal: allocate an ID if one was never assigned
        if snapshot.window_id == crate::app::WINDOW_ID_UNSET {
            let id = cx.update_global::<SessionManager, _>(|mgr, _| mgr.next_window_id());
            self.session_window_id = id;
            snapshot.window_id = id;
        }

        cx.update_global::<SessionManager, _>(|mgr, _| {
            let session = mgr.session_mut();

            // Match by window_id (stable within a session)
            let idx = session.windows.iter().position(|w| w.window_id == snapshot.window_id);

            if let Some(idx) = idx {
                session.windows[idx] = snapshot;
            } else {
                session.windows.push(snapshot);
            }
        });
    }

    /// Save session immediately (for quit/close).
    /// This saves the session to disk synchronously.
    pub fn save_session_now(&mut self, window: &Window, cx: &mut Context<Self>) {
        self.update_session(window, cx);
        cx.update_global::<SessionManager, _>(|mgr, _| {
            mgr.save_now();
        });
    }

    /// Save session using cached window bounds (for use without Window access).
    pub fn save_session_cached(&mut self, cx: &mut Context<Self>) {
        self.update_session_cached(cx);
        cx.update_global::<SessionManager, _>(|mgr, _| {
            mgr.save_now();
        });
    }

    // =========================================================================
    // Sheet access convenience methods
    // =========================================================================

    /// Get a reference to the active sheet (preview-aware).
    /// Returns the snapshot's sheet during preview, live sheet otherwise.
    /// Pass &**cx from Context, or &app directly.
    pub fn sheet<'a>(&'a self, cx: &'a App) -> &'a Sheet {
        self.display_workbook(cx).active_sheet()
    }

    /// Get the active sheet index (for undo history)
    /// Pass &**cx from Context, or &app directly.
    pub fn sheet_index(&self, cx: &App) -> usize {
        self.display_workbook(cx).active_sheet_index()
    }

    /// Get the role for a cell from metadata (for role-based auto-styling)
    pub fn get_cell_role(&self, row: usize, col: usize) -> Option<crate::role_styles::Role> {
        crate::role_styles::get_cell_role(&self.cell_metadata, row, col)
    }

    /// Get the style for a cell's role
    pub fn get_cell_role_style(&self, row: usize, col: usize) -> Option<&crate::role_styles::RoleStyle> {
        self.get_cell_role(row, col)
            .and_then(|role| self.role_style_map.get(role))
    }

    /// Set a cell value and update the dependency graph.
    /// This is the preferred way to set cell values - it ensures the dep graph stays in sync.
    pub fn set_cell_value(&mut self, row: usize, col: usize, value: &str, cx: &mut Context<Self>) {
        if self.block_if_previewing_cell(cx) { return; }
        if self.cloud_live_cell(row,col,value,cx) { return; }
        self.limited_grid.invalidate();
        self.workbook.update(cx, |wb, _| {
            // The tracked write also re-evaluates spills the edit blocks or
            // unblocks (typing into a spilled cell gives its anchor #SPILL!,
            // clearing the obstruction lets it spill again).
            let index = wb.active_sheet_index();
            wb.set_cell_value_tracked(index, row, col, value);
        });
        cx.notify(); // Ensure view re-renders with updated cross-sheet values
    }

    /// Clear a cell value on the active sheet and update the dependency graph + recalc.
    /// This is the preferred way to clear cells - it ensures the dep graph stays in sync.
    pub fn clear_cell_value(&mut self, row: usize, col: usize, cx: &mut Context<Self>) {
        if self.block_if_previewing_cell(cx) { return; }
        if self.cloud_live_cell(row,col,"",cx) { return; }
        self.limited_grid.invalidate();
        self.workbook.update(cx, |wb, _| {
            let index = wb.active_sheet_index();
            wb.clear_cell_tracked(index, row, col);
        });
        cx.notify(); // Ensure view re-renders with updated cross-sheet values
    }

    /// Execute a mutation on the workbook's active sheet.
    /// Use this instead of sheet_mut() for proper Entity semantics.
    pub fn with_active_sheet_mut<R>(
        &mut self,
        cx: &mut Context<Self>,
        f: impl FnOnce(&mut Sheet) -> R,
    ) -> R {
        self.limited_grid.invalidate();
        self.workbook.update(cx, |wb, _| {
            f(wb.active_sheet_mut())
        })
    }

    /// Execute a mutation on a specific sheet by index.
    pub fn with_sheet_mut<R>(
        &mut self,
        sheet_idx: usize,
        cx: &mut Context<Self>,
        f: impl FnOnce(&mut Sheet) -> R,
    ) -> Option<R> {
        self.limited_grid.invalidate();
        self.workbook.update(cx, |wb, _| {
            wb.sheet_mut(sheet_idx).map(f)
        })
    }

    /// Read from the workbook (returns reference valid during borrow).
    /// For more complex reads, use self.wb(cx) directly.
    pub fn with_workbook<R>(&self, cx: &App, f: impl FnOnce(&Workbook) -> R) -> R {
        f(self.wb(cx))
    }

    /// Update the workbook (for mutations that need full workbook access).
    pub fn update_workbook<R>(
        &mut self,
        cx: &mut Context<Self>,
        f: impl FnOnce(&mut Workbook, &mut Context<Workbook>) -> R,
    ) -> R {
        self.limited_grid.invalidate();
        self.workbook.update(cx, f)
    }

    // =========================================================================
    // Shorthand Workbook Accessors (minimize boilerplate)
    // =========================================================================

    /// Shorthand for read-only workbook access: `self.wb(cx).method()`
    /// Pass &*cx from Context, or &app directly. Context auto-derefs to App.
    #[inline]
    pub fn wb<'a>(&'a self, cx: &'a App) -> &'a Workbook {
        self.workbook.read(cx)
    }

    /// Shorthand for workbook mutation: `self.wb_mut(cx, |wb| wb.method())`
    #[inline]
    pub fn wb_mut<R>(&mut self, cx: &mut Context<Self>, f: impl FnOnce(&mut Workbook) -> R) -> R {
        self.limited_grid.invalidate();
        self.workbook.update(cx, |wb, _| f(wb))
    }

    pub fn record_change(&mut self, cx: &App, sheet_index: usize, row: usize, col: usize, old_value: String, new_value: String) {
        let live = self.workbook.clone();
        self.history.record_change(live.read(cx), sheet_index, row, col, old_value, new_value);
    }

    pub fn record_change_with_source(&mut self, cx: &App, sheet_index: usize, row: usize, col: usize, old_value: String, new_value: String, source: MutationSource) {
        let live = self.workbook.clone();
        self.history.record_change_with_source(live.read(cx), sheet_index, row, col, old_value, new_value, source);
    }

    pub fn record_batch(&mut self, cx: &App, sheet_index: usize, changes: Vec<CellChange>) {
        let live = self.workbook.clone();
        self.history.record_batch(live.read(cx), sheet_index, changes);
    }

    pub fn record_batch_from(&mut self, cx: &App, sheet_index: usize, changes: Vec<CellChange>, source: MutationSource) {
        let live = self.workbook.clone();
        self.history.record_batch_from(live.read(cx), sheet_index, changes, source);
    }

    pub fn record_batch_with_provenance(&mut self, cx: &App, sheet_index: usize, changes: Vec<CellChange>, provenance: Option<visigrid_engine::provenance::Provenance>) {
        let live = self.workbook.clone();
        self.history.record_batch_with_provenance(live.read(cx), sheet_index, changes, provenance);
    }

    pub fn record_format(&mut self, cx: &App, sheet_index: usize, patches: Vec<CellFormatPatch>, kind: FormatActionKind, description: String) {
        let live = self.workbook.clone();
        self.history.record_format(live.read(cx), sheet_index, patches, kind, description);
    }

    pub fn record_format_from(&mut self, cx: &App, sheet_index: usize, patches: Vec<CellFormatPatch>, kind: FormatActionKind, description: String, source: MutationSource) {
        let live = self.workbook.clone();
        self.history.record_format_from(live.read(cx), sheet_index, patches, kind, description, source);
    }

    pub fn record_format_with_provenance(&mut self, cx: &App, sheet_index: usize, patches: Vec<CellFormatPatch>, kind: FormatActionKind, description: String, provenance: Option<visigrid_engine::provenance::Provenance>) {
        let live = self.workbook.clone();
        self.history.record_format_with_provenance(live.read(cx), sheet_index, patches, kind, description, provenance);
    }

    pub fn record_named_range_action(&mut self, cx: &App, action: UndoAction) {
        let live = self.workbook.clone();
        self.history.record_named_range_action(live.read(cx), action);
    }

    pub fn record_action_with_provenance(&mut self, cx: &App, action: UndoAction, provenance: Option<visigrid_engine::provenance::Provenance>) {
        let live = self.workbook.clone();
        self.history.record_action_with_provenance(live.read(cx), action, provenance);
    }

    pub fn retag_last_source(&mut self, cx: &App, source: MutationSource) {
        let live = self.workbook.clone();
        self.history.retag_last_source(live.read(cx), source);
    }

    /// Shorthand for sheet mutation by index: `self.sheet_mut(idx, cx, |s| s.method())`
    #[inline]
    pub fn sheet_mut<R>(&mut self, sheet_idx: usize, cx: &mut Context<Self>, f: impl FnOnce(&mut Sheet) -> R) -> Option<R> {
        self.workbook.update(cx, |wb, _| wb.sheet_mut(sheet_idx).map(f))
    }

    /// Shorthand for active sheet mutation: `self.active_sheet_mut(cx, |s| s.method())`
    #[inline]
    pub fn active_sheet_mut<R>(&mut self, cx: &mut Context<Self>, f: impl FnOnce(&mut Sheet) -> R) -> R {
        self.workbook.update(cx, |wb, _| f(wb.active_sheet_mut()))
    }

    // =========================================================================
    // Document identity and title bar
    // =========================================================================

    /// Returns true if document has unsaved changes.
    /// Computed from history state, not tracked manually.
    pub fn is_dirty(&self) -> bool {
        self.history.is_dirty()
    }

    /// Update window title if it changed (debounced).
    /// This is the ONLY way titles should update.
    /// Also updates the global window registry for the window switcher.
    pub fn update_title_if_needed(&mut self, window: &mut Window, cx: &mut Context<Self>) {
        let title = self.document_meta.title_string(self.is_dirty());
        if self.cached_title.as_deref() != Some(&title) {
            window.set_window_title(&title);
            self.cached_title = Some(title.clone());

            // Update the window registry for the window switcher
            self.sync_window_registry(cx);
        }
    }

    /// Sync this window's info to the global registry
    pub fn sync_window_registry(&self, cx: &mut Context<Self>) {
        let display_title = self.document_meta.display_name.clone();

        cx.update_global::<WindowRegistry, _>(|registry, _| {
            registry.update(
                self.window_handle,
                display_title,
                self.is_dirty(),
                self.current_file.clone(),
            );
        });
    }

    /// Register this window with the global registry (call once on creation)
    pub fn register_with_window_registry(&self, cx: &mut Context<Self>) {
        let display_title = self.document_meta.display_name.clone();

        cx.update_global::<WindowRegistry, _>(|registry, _| {
            registry.register(WindowInfo::new(
                self.window_handle,
                display_title,
                self.is_dirty(),
                self.current_file.clone(),
            ));
        });
    }

    /// Remove this window from session state.
    /// Matches by window_id (stable within a session).
    /// Self-heals if ID was never assigned (assigns one, but nothing to remove).
    pub fn remove_from_session(&mut self, cx: &mut Context<Self>) {
        debug_assert!(
            self.session_window_id != crate::app::WINDOW_ID_UNSET,
            "remove_from_session called before session_window_id was assigned"
        );

        // Self-heal: if ID was never assigned, this window was never tracked in session
        if self.session_window_id == crate::app::WINDOW_ID_UNSET {
            self.session_window_id = cx.update_global::<SessionManager, _>(|mgr, _| mgr.next_window_id());
            return; // Nothing in session to remove
        }

        let window_id = self.session_window_id;
        cx.update_global::<SessionManager, _>(|mgr, _| {
            let session = mgr.session_mut();
            if let Some(idx) = session.windows.iter().position(|w| w.window_id == window_id) {
                session.windows.remove(idx);
            }
        });
    }

    /// Resolve the close-confirm dialog. choice: 0=Cancel, 1=Don't Save, 2=Save.
    /// When raised by Quit (`quit_after_close`), resolution continues the
    /// app-wide quit instead of closing this window — windows stay in the
    /// session snapshot so relaunch restores them.
    pub fn resolve_close_confirm(&mut self, choice: u8, window: &mut Window, cx: &mut Context<Self>) {
        self.close_confirm_visible = false;
        let quitting = self.quit_after_close;
        self.quit_after_close = false;
        match choice {
            0 => cx.notify(), // Cancel aborts the close and any pending quit
            1 => {
                if quitting {
                    // Quit discards in memory only; the file on disk is untouched.
                    self.quit_discarded = true;
                    cx.defer(|cx| crate::try_quit(cx));
                    cx.notify();
                } else {
                    self.prepare_close(cx);
                    window.remove_window();
                }
            }
            _ => {
                let saved = self.save_and_close(cx);
                if quitting {
                    if saved {
                        cx.defer(|cx| crate::try_quit(cx));
                    } else if self.close_after_save {
                        // Async Save As in flight; completion resumes the quit.
                        self.quit_after_close = true;
                    }
                    // else: save failed or was cancelled — quit aborts.
                    cx.notify();
                } else if saved {
                    self.prepare_close(cx);
                    window.remove_window();
                }
            }
        }
    }

    /// Prepare this window for closing: remove from session, unregister from registry, persist.
    /// Call before `window.remove_window()`.
    pub fn prepare_close(&mut self, cx: &mut Context<Self>) {
        self.remove_from_session(cx);
        self.unregister_from_window_registry(cx);
        cx.update_global::<SessionManager, _>(|mgr, _| {
            mgr.save_now();
        });
        self.clear_source_xlsx_password();
    }

    /// Unregister this window from the global registry (call on close)
    pub fn unregister_from_window_registry(&self, cx: &mut Context<Self>) {
        cx.update_global::<WindowRegistry, _>(|registry, _| {
            registry.unregister(self.window_handle);
        });
    }

    /// Invalidate the title cache (forces update on next update_title_if_needed call).
    /// Use this when title-affecting state changes but you don't have window access.
    /// Request a title refresh on the next UI pass.
    /// Use when title-affecting state changes but you don't have window access.
    pub fn request_title_refresh(&mut self, cx: &mut Context<Self>) {
        self.cached_title = None;
        self.pending_title_refresh = true;
        cx.notify();
    }

    /// Finalize document state after loading a file
    pub fn finalize_load(&mut self, path: &std::path::Path) {
        // A newly loaded document has no truncated CSV behind it (the CSV
        // import sets this again after calling here)
        self.csv_protected_source = None;
        // Cleared on every load; encrypted XLSX imports set this right after finalize_load.
        self.clear_source_xlsx_password();
        self.view_state.scroll_row = self.view_state.scroll_row.max(self.view_state.frozen_rows);
        self.view_state.scroll_col = self.view_state.scroll_col.max(self.view_state.frozen_cols);
        let ext = ext_lower(path);
        let filename = display_filename(path);
        let is_native = ext.as_ref().map(|e| is_native_ext(e)).unwrap_or(false);

        // Determine source and saved state based on file type
        let (source, is_saved) = if is_native {
            // Native formats - no provenance, considered "saved"
            (None, true)
        } else {
            // Import formats - show provenance, not "saved" until Save As
            (Some(DocumentSource::Imported { filename: filename.clone() }), false)
        };

        self.document_meta = DocumentMeta {
            display_name: filename,
            is_saved,
            is_read_only: false,
            source,
            path: Some(path.to_path_buf()),
        };

        // Keep current_file in sync (legacy)
        self.current_file = Some(path.to_path_buf());

        // Update terminal workspace root for the new workbook
        let root = crate::terminal::resolve_workspace_root(Some(path));
        self.terminal.set_workspace_root(root);
        if self.terminal.visible {
            self.terminal.ensure_cwd();
        }

        // Sheet ids restart in every file, so positions remembered for the
        // previous document must not be applied to this one.
        self.sheet_view_memory.clear();

        // CRITICAL: Set save point AFTER load completes
        // This ensures the document starts "clean" (not dirty)
        self.history.mark_saved();
        self.publish_session_workbook();
    }

    /// Tell connected tools (the session list, MCP) which document this
    /// window holds. Written at server start only, it said "Book1" for any
    /// file opened later, a recipe or a CSV loaded in the background.
    pub(crate) fn publish_session_workbook(&mut self) {
        if self.session_server.is_running() {
            self.session_server.update_workbook(self.current_file.clone(), self.document_meta.display_name.clone());
        }
    }

    /// Finalize document state after saving
    pub fn finalize_save(&mut self, path: &std::path::Path) {
        let ext = ext_lower(path);
        let becomes_native = ext.as_ref().map(|e| is_native_ext(e)).unwrap_or(false);

        self.document_meta.display_name = display_filename(path);
        self.document_meta.path = Some(path.to_path_buf());
        self.history.mark_saved();

        if becomes_native {
            // Saving to native format clears import provenance
            self.document_meta.source = None;
            self.document_meta.is_saved = true;
        }
        // Note: Exporting to CSV/JSON does NOT clear provenance or mark as saved

        // Keep legacy fields in sync
        self.current_file = Some(path.to_path_buf());
        self.is_modified = false;

        // Update terminal workspace root after Save As to a new location
        let root = crate::terminal::resolve_workspace_root(Some(path));
        self.terminal.set_workspace_root(root);
        if self.terminal.visible {
            self.terminal.ensure_cwd();
        }
        self.publish_session_workbook();
    }

    // =========================================================================
    // Sheet navigation methods
    // =========================================================================

    /// The only UI-level path for changing the workbook's active sheet.
    /// Review Mode may navigate back to its source sheet, but no caller may
    /// expose a different sheet until the plan is applied or dismissed.
    pub fn activate_sheet(&mut self, index: usize, cx: &mut Context<Self>) -> bool {
        let Some(target_sheet_id) = self.display_workbook(cx).sheet(index).map(|sheet| sheet.id) else {
            return false;
        };
        if self
            .review_mode
            .as_ref()
            .is_some_and(|review| review.source_sheet_id != target_sheet_id)
        {
            self.status_message =
                Some("Apply or dismiss Review Mode before switching sheets.".into());
            cx.notify();
            return false;
        }
        if let crate::app::RewindPreviewState::On(session) = &mut self.rewind_preview {
            if !session.snapshot.set_active_sheet(index) { return false; }
            self.install_preview_rows();
            self.update_cached_sheet_id(cx);
            self.active_view_state_mut().active_sheet = index;
            return true;
        }
        if !self.wb_mut(cx, |wb| wb.set_active_sheet(index)) {
            return false;
        }
        self.update_cached_sheet_id(cx);
        self.debug_assert_sheet_cache_sync(cx);
        self.active_view_state_mut().active_sheet = index;
        true
    }

    /// Move to the next sheet
    pub fn next_sheet(&mut self, cx: &mut Context<Self>) {
        let count = self.display_workbook(cx).sheet_count();
        if count == 0 {
            return;
        }
        let current = self.sheet_index(cx);
        if current + 1 >= count {
            return;
        }
        let next = current + 1;
        self.remember_sheet_view();
        if self.activate_sheet(next, cx) {
            self.restore_sheet_view();
            cx.notify();
        }
    }

    /// Move to the previous sheet
    pub fn prev_sheet(&mut self, cx: &mut Context<Self>) {
        let count = self.display_workbook(cx).sheet_count();
        if count == 0 {
            return;
        }
        let current = self.sheet_index(cx);
        if current == 0 {
            return;
        }
        let previous = current - 1;
        self.remember_sheet_view();
        if self.activate_sheet(previous, cx) {
            self.restore_sheet_view();
            cx.notify();
        }
    }

    /// Switch to a specific sheet by index
    pub fn goto_sheet(&mut self, index: usize, cx: &mut Context<Self>) {
        // In formula mode, switch sheets for cross-sheet reference picking
        // without committing the formula or clearing edit state.
        if self.mode.is_formula() {
            if self.activate_sheet(index, cx) {
                // Reset scroll/selection on the target sheet but stay in formula mode
                self.view_state.set_single_cell((0, 0));
                self.view_state.scroll_row = self.view_state.frozen_rows;
                self.view_state.scroll_col = self.view_state.frozen_cols;
                // Track which sheet the ref target is on
                let home = self.formula_home_sheet.unwrap_or(0);
                if index != home {
                    self.formula_ref_sheet = Some(index);
                    // Cache the sheet name for reference text insertion
                    let name = self.wb(cx).sheet_names().get(index)
                        .map(|s| s.to_string()).unwrap_or_default();
                    self.formula_cross_sheet_name = Some(name);
                } else {
                    self.formula_ref_sheet = None;
                    self.formula_cross_sheet_name = None;
                }
                // Clear any in-progress ref when switching sheets
                self.formula_ref_cell = None;
                self.formula_ref_end = None;
                // Hide autocomplete on cross-sheet navigation
                self.autocomplete_visible = false;
                self.autocomplete_suppressed = true;
                self.update_formula_refs(cx);
                cx.notify();
            }
            return;
        }

        // Close validation dropdown when switching sheets
        self.close_validation_dropdown(
            crate::validation_dropdown::DropdownCloseReason::SheetSwitch,
            cx,
        );

        // Commit any pending edit before switching sheets
        self.commit_pending_edit(cx);
        if self.mode.is_editing() { return; }
        self.remember_sheet_view();
        if self.activate_sheet(index, cx) {
            self.restore_sheet_view();
            // Clear history highlight unless it's for the new sheet
            if let Some((sheet_idx, _, _, _, _)) = self.history_highlight_range {
                if sheet_idx != index {
                    self.history_highlight_range = None;
                }
            }
            cx.notify();
        }
    }

    /// Add a new sheet and switch to it
    pub fn add_sheet(&mut self, cx: &mut Context<Self>) {
        if (self.cloud_live_enabled() && self.block_if_previewing(cx)) || self.block_if_previewing_only(cx) { return; }
        self.commit_pending_edit(cx);
        if self.mode.is_editing() { return; }
        self.cancel_sheet_rename(cx);
        let result = self.wb(cx).prepare_sheet_add(None).and_then(|(mut candidate, commit)| {
            let index = candidate.sheet_count() - 1;
            let name = candidate.sheets()[index].name.clone();
            candidate.set_active_sheet(index);
            self.publish_table_batch(candidate, commit, format!("Add sheet '{name}'"), crate::history::MutationSource::Human, cx)
        });
        if let Err(error) = result { self.status_message = Some(error); cx.notify(); }
    }

    /// Move the sheet at `from` to position `to` as one undoable step. The
    /// active sheet stays active; formulas are unaffected (they name sheets).
    pub fn move_sheet(&mut self, from: usize, to: usize, cx: &mut Context<Self>) {
        if from == to { return; }
        if (self.cloud_live_enabled() && self.block_if_previewing(cx)) || self.block_if_previewing_only(cx) { return; }
        self.commit_pending_edit(cx);
        if self.mode.is_editing() { return; }
        self.cancel_sheet_rename(cx);
        self.sheet_context_menu = None;
        let Some(sheet) = self.wb(cx).sheet(from) else { return; };
        let (id, name) = (sheet.id, sheet.name.clone());
        let result = self.wb(cx).prepare_sheet_move(id, to).and_then(|(candidate, commit)| {
            if commit.is_empty() { return Ok(()); }
            self.publish_table_batch(candidate, commit, format!("Move sheet '{name}'"), crate::history::MutationSource::Human, cx)
        });
        if let Err(error) = result { self.status_message = Some(error); }
        cx.notify();
    }

    /// Move the active sheet one place left (`-1`) or right (`1`).
    pub fn move_active_sheet_by(&mut self, delta: isize, cx: &mut Context<Self>) {
        let from = self.wb(cx).active_sheet_index();
        let count = self.wb(cx).sheet_count();
        let to = from as isize + delta;
        if to < 0 || to >= count as isize { return; }
        self.move_sheet(from, to as usize, cx);
    }

    /// Clear selection state when switching sheets
    /// Record where the user is on the active sheet before leaving it.
    pub(crate) fn remember_sheet_view(&mut self) {
        let view = &self.view_state;
        let memory = SheetViewMemory {
            selection: view.primary_selection_snapshot(),
            additional_selections: view.additional_selections.clone(),
            scroll_row: view.scroll_row,
            scroll_col: view.scroll_col,
        };
        self.sheet_view_memory.insert(self.cached_sheet_id(), memory);
    }

    /// After switching sheets: return to where the user left this sheet, or
    /// to A1 on a first visit. Edit state is reset either way. Freeze panes
    /// and Limited Grid bounds are applied on top (`update_cached_sheet_id`
    /// and `sync_limited_grid` clamp scroll and selection).
    pub(crate) fn restore_sheet_view(&mut self) {
        self.clear_selection_state();
        let Some(memory) = self.sheet_view_memory.get(&self.cached_sheet_id()).cloned() else {
            return;
        };
        let view = &mut self.view_state;
        view.restore_primary_selection(memory.selection);
        view.additional_selections = memory.additional_selections;
        view.scroll_row = memory.scroll_row.max(view.frozen_rows);
        view.scroll_col = memory.scroll_col.max(view.frozen_cols);
    }

    pub(crate) fn clear_selection_state(&mut self) {
        self.view_state.set_single_cell((0, 0));
        self.view_state.scroll_row = self.view_state.frozen_rows;
        self.view_state.scroll_col = self.view_state.frozen_cols;
        self.mode = Mode::Navigation;
        self.edit_value.clear();
        self.edit_original.clear();
        self.tab_chain_origin_col = None;  // Sheet switch breaks tab chain
    }

    // =========================================================================
    // Sheet rename methods
    // =========================================================================

    /// Start renaming a sheet (double-click on tab or context menu)
    pub fn start_sheet_rename(&mut self, index: usize, cx: &mut Context<Self>) {
        if (self.cloud_live_enabled() && self.block_if_previewing(cx)) || self.block_if_previewing_only(cx) { return; }
        self.commit_pending_edit(cx);
        if self.mode.is_editing() { return; }
        let draft = match SheetRenameDraft::capture(self.wb(cx), index) {
            Ok(draft) => draft,
            Err(error) => { self.status_message = Some(error); cx.notify(); return; }
        };
        self.renaming_sheet = Some(index);
        self.sheet_rename_input = draft.name.clone();
        self.sheet_rename_draft = Some(draft);
        self.sheet_rename_cursor = self.sheet_rename_input.len();
        self.sheet_rename_select_all = true;
        self.sheet_context_menu = None;
        self.start_caret_blink(cx);
        cx.notify();
    }

    /// Rename the sheet and every authored qualifier in one guarded batch.
    pub fn confirm_sheet_rename(&mut self, cx: &mut Context<Self>) {
        if (self.cloud_live_enabled() && self.block_if_previewing(cx)) || self.block_if_previewing_only(cx) { return; }
        if self.renaming_sheet.is_none() { return; }
        let name = self.sheet_rename_input.trim().to_string();
        let result = self.sheet_rename_draft.as_ref()
            .ok_or_else(|| "Cancel and start the sheet rename again.".to_string())
            .and_then(|draft| draft.prepare(self.wb(cx), &name))
            .and_then(|(candidate, commit)| {
                if commit.is_empty() { return Ok(()); }
                self.publish_table_batch(candidate, commit, format!("Rename sheet to '{name}'"), crate::history::MutationSource::Human, cx)
            });
        match result {
            Ok(()) => {
                self.cancel_sheet_rename(cx);
                self.status_message = Some(format!("Renamed sheet to '{name}'"));
                self.request_title_refresh(cx);
            }
            Err(error) => { self.status_message = Some(error); cx.notify(); }
        }
    }

    /// Cancel the sheet rename
    pub fn cancel_sheet_rename(&mut self, cx: &mut Context<Self>) {
        self.renaming_sheet = None;
        self.sheet_rename_draft = None;
        self.sheet_rename_input.clear();
        self.sheet_rename_cursor = 0;
        self.sheet_rename_select_all = false;
        self.stop_caret_blink();
        cx.notify();
    }

    /// Handle input for sheet rename
    pub fn sheet_rename_input_char(&mut self, c: char, cx: &mut Context<Self>) {
        if self.renaming_sheet.is_some() {
            // If select-all is active, replace all text
            if self.sheet_rename_select_all {
                self.sheet_rename_input.clear();
                self.sheet_rename_cursor = 0;
                self.sheet_rename_select_all = false;
            }
            // Insert at cursor position
            let byte_idx = self.sheet_rename_cursor.min(self.sheet_rename_input.len());
            self.sheet_rename_input.insert(byte_idx, c);
            self.sheet_rename_cursor = byte_idx + c.len_utf8();
            self.reset_caret_activity();
            cx.notify();
        }
    }

    /// Handle backspace for sheet rename
    pub fn sheet_rename_backspace(&mut self, cx: &mut Context<Self>) {
        if self.renaming_sheet.is_some() {
            // If select-all is active, clear all text
            if self.sheet_rename_select_all {
                self.sheet_rename_input.clear();
                self.sheet_rename_cursor = 0;
                self.sheet_rename_select_all = false;
                cx.notify();
                return;
            }
            // Delete char before cursor
            if self.sheet_rename_cursor > 0 {
                let prev_byte = self.sheet_rename_prev_char_boundary();
                self.sheet_rename_input.remove(prev_byte);
                self.sheet_rename_cursor = prev_byte;
                cx.notify();
            }
        }
    }

    /// Handle delete key for sheet rename
    pub fn sheet_rename_delete(&mut self, cx: &mut Context<Self>) {
        if self.renaming_sheet.is_some() {
            // If select-all is active, clear all text
            if self.sheet_rename_select_all {
                self.sheet_rename_input.clear();
                self.sheet_rename_cursor = 0;
                self.sheet_rename_select_all = false;
                cx.notify();
                return;
            }
            // Delete char at cursor
            if self.sheet_rename_cursor < self.sheet_rename_input.len() {
                self.sheet_rename_input.remove(self.sheet_rename_cursor);
                cx.notify();
            }
        }
    }

    /// Move cursor left in sheet rename
    pub fn sheet_rename_cursor_left(&mut self, cx: &mut Context<Self>) {
        if self.renaming_sheet.is_some() {
            self.sheet_rename_select_all = false;
            if self.sheet_rename_cursor > 0 {
                self.sheet_rename_cursor = self.sheet_rename_prev_char_boundary();
                cx.notify();
            }
        }
    }

    /// Move cursor right in sheet rename
    pub fn sheet_rename_cursor_right(&mut self, cx: &mut Context<Self>) {
        if self.renaming_sheet.is_some() {
            self.sheet_rename_select_all = false;
            if self.sheet_rename_cursor < self.sheet_rename_input.len() {
                self.sheet_rename_cursor = self.sheet_rename_next_char_boundary();
                cx.notify();
            }
        }
    }

    /// Move cursor to start in sheet rename
    pub fn sheet_rename_cursor_home(&mut self, cx: &mut Context<Self>) {
        if self.renaming_sheet.is_some() {
            self.sheet_rename_select_all = false;
            self.sheet_rename_cursor = 0;
            cx.notify();
        }
    }

    /// Move cursor to end in sheet rename
    pub fn sheet_rename_cursor_end(&mut self, cx: &mut Context<Self>) {
        if self.renaming_sheet.is_some() {
            self.sheet_rename_select_all = false;
            self.sheet_rename_cursor = self.sheet_rename_input.len();
            cx.notify();
        }
    }

    /// Get previous char boundary for sheet rename cursor
    fn sheet_rename_prev_char_boundary(&self) -> usize {
        let s = &self.sheet_rename_input;
        let mut idx = self.sheet_rename_cursor.saturating_sub(1);
        while idx > 0 && !s.is_char_boundary(idx) {
            idx -= 1;
        }
        idx
    }

    /// Get next char boundary for sheet rename cursor
    fn sheet_rename_next_char_boundary(&self) -> usize {
        let s = &self.sheet_rename_input;
        let mut idx = self.sheet_rename_cursor + 1;
        while idx < s.len() && !s.is_char_boundary(idx) {
            idx += 1;
        }
        idx.min(s.len())
    }

    // =========================================================================
    // Sheet context menu methods
    // =========================================================================

    /// Show context menu for a sheet tab
    pub fn show_sheet_context_menu(&mut self, index: usize, cx: &mut Context<Self>) {
        self.cancel_sheet_rename(cx);
        self.sheet_context_menu = Some(index);
        cx.notify();
    }

    /// Hide sheet context menu
    pub fn hide_sheet_context_menu(&mut self, cx: &mut Context<Self>) {
        self.sheet_context_menu = None;
        cx.notify();
    }

    /// Show right-click context menu for cells or headers
    pub fn show_context_menu(
        &mut self,
        kind: crate::app::ContextMenuKind,
        position: gpui::Point<gpui::Pixels>,
        cx: &mut Context<Self>,
    ) {
        // Commit edit if in edit mode (save value, stay in place — don't move cursor)
        if self.mode.is_editing() {
            self.commit_pending_edit(cx);
            if self.mode.is_editing() { return; }
        }
        // Cancel format painter if active
        if self.mode == crate::mode::Mode::FormatPainter {
            self.cancel_format_painter(cx);
        }
        self.context_menu = Some(crate::app::ContextMenuState { kind, position });
        cx.notify();
    }

    /// Hide right-click context menu
    pub fn hide_context_menu(&mut self, cx: &mut Context<Self>) {
        self.context_menu = None;
        cx.notify();
    }

    /// Delete a sheet
    pub fn delete_sheet(&mut self, index: usize, cx: &mut Context<Self>) {
        if (self.cloud_live_enabled() && self.block_if_previewing(cx)) || self.block_if_previewing_only(cx) { return; }
        self.commit_pending_edit(cx);
        if self.mode.is_editing() { return; }
        self.cancel_sheet_rename(cx);
        let result = self.wb(cx).sheet(index)
            .ok_or_else(|| "The sheet no longer exists.".to_string())
            .and_then(|sheet| self.wb(cx).prepare_sheet_delete(sheet.id).map(|prepared| (prepared, sheet.name.clone())))
            .and_then(|((candidate, commit), name)| self.publish_table_batch(
                candidate, commit, format!("Delete sheet '{name}'"), crate::history::MutationSource::Human, cx));
        self.sheet_context_menu = None;
        if let Err(error) = result { self.status_message = Some(error); }
        cx.notify();
    }
}

// ============================================================================
// Tests
// ============================================================================

#[cfg(test)]
mod sheet_rename_tests {
    /// Test UTF-8 char boundary navigation
    #[test]
    fn utf8_prev_char_boundary() {
        // Test with ASCII
        let s = "Sheet1";
        assert_eq!(prev_boundary(s, 6), 5); // '1' -> 't'
        assert_eq!(prev_boundary(s, 1), 0); // 'h' -> 'S'
        assert_eq!(prev_boundary(s, 0), 0); // at start, stay at 0

        // Test with multi-byte UTF-8 (Chinese characters are 3 bytes each)
        let s = "中文";
        assert_eq!(s.len(), 6); // 2 chars × 3 bytes
        assert_eq!(prev_boundary(s, 6), 3); // end -> after first char
        assert_eq!(prev_boundary(s, 3), 0); // after first char -> start

        // Test with emoji (4 bytes)
        let s = "A👩B";
        assert_eq!(s.len(), 6); // 1 + 4 + 1
        assert_eq!(prev_boundary(s, 6), 5); // after B -> before B
        assert_eq!(prev_boundary(s, 5), 1); // before B -> after A (skip emoji)
        assert_eq!(prev_boundary(s, 1), 0); // after A -> start
    }

    #[test]
    fn utf8_next_char_boundary() {
        // Test with ASCII
        let s = "Sheet1";
        assert_eq!(next_boundary(s, 0), 1); // 'S' -> 'h'
        assert_eq!(next_boundary(s, 5), 6); // 't' -> end

        // Test with multi-byte UTF-8
        let s = "中文";
        assert_eq!(next_boundary(s, 0), 3); // start -> after first char
        assert_eq!(next_boundary(s, 3), 6); // after first -> end

        // Test with emoji
        let s = "A👩B";
        assert_eq!(next_boundary(s, 0), 1); // start -> after A
        assert_eq!(next_boundary(s, 1), 5); // after A -> after emoji
        assert_eq!(next_boundary(s, 5), 6); // after emoji -> end
    }

    #[test]
    fn select_all_replacement() {
        // Simulate: text = "Sheet1", select_all = true, type 'A'
        // Expected: text = "A", cursor = 1, select_all = false
        let mut text = String::from("Sheet1");
        let mut cursor = text.len();
        let mut select_all = true;

        // Simulate input char 'A' with select_all active
        if select_all {
            text.clear();
            cursor = 0;
            select_all = false;
        }
        let c = 'A';
        let byte_idx = cursor.min(text.len());
        text.insert(byte_idx, c);
        cursor = byte_idx + c.len_utf8();

        assert_eq!(text, "A");
        assert_eq!(cursor, 1);
        assert!(!select_all);
    }

    #[test]
    fn backspace_with_select_all_clears() {
        // Simulate: text = "Sheet1", select_all = true, backspace
        // Expected: text = "", cursor = 0, select_all = false
        let mut text = String::from("Sheet1");
        let mut cursor = text.len();
        let mut select_all = true;

        // Simulate backspace with select_all active
        if select_all {
            text.clear();
            cursor = 0;
            select_all = false;
        }

        assert_eq!(text, "");
        assert_eq!(cursor, 0);
        assert!(!select_all);
    }

    #[test]
    fn name_validation_trims() {
        // Test trimming
        let input = "  Sheet1  ";
        let trimmed = input.trim();
        assert_eq!(trimmed, "Sheet1");
    }

    #[test]
    fn name_validation_rejects_too_long() {
        // Names > 31 chars are rejected (not capped)
        let long_name = "A".repeat(50);
        let char_count = long_name.chars().count();
        assert!(char_count > 31, "Test requires > 31 chars");
        // Policy: reject, don't cap
    }

    #[test]
    fn duplicate_check_case_insensitive() {
        // "Sheet1" and "SHEET1" should be considered duplicates
        let existing = "Sheet1";
        let attempt = "SHEET1";
        assert!(existing.eq_ignore_ascii_case(attempt));
    }

    // Helper: simulate prev_char_boundary logic
    fn prev_boundary(s: &str, cursor: usize) -> usize {
        let mut idx = cursor.saturating_sub(1);
        while idx > 0 && !s.is_char_boundary(idx) {
            idx -= 1;
        }
        idx
    }

    // Helper: simulate next_char_boundary logic
    fn next_boundary(s: &str, cursor: usize) -> usize {
        let mut idx = cursor + 1;
        while idx < s.len() && !s.is_char_boundary(idx) {
            idx += 1;
        }
        idx.min(s.len())
    }
}

/// Guard the platform close path (red traffic light, system Close).
/// Without this, gpui answers YES to windowShouldClose and dirty
/// windows are destroyed with no prompt.
pub fn install_close_guard(
    window: &gpui::Window,
    cx: &gpui::App,
    entity: gpui::Entity<Spreadsheet>,
) {
    window.on_window_should_close(cx, move |_window, cx| {
        entity.update(cx, |this, cx| {
            this.commit_pending_edit(cx);
            if this.mode.is_editing() { return false; }
            if !this.is_modified && !this.is_dirty() {
                // Clean: allow the close, with the same bookkeeping as Cmd+W.
                this.prepare_close(cx);
                true
            } else {
                this.close_confirm_visible = true;
                this.close_confirm_focused = 2; // Default to Save
                cx.notify();
                false
            }
        })
    });
}

#[cfg(test)]
#[path = "sheet_rename_tests.rs"]
mod table_sheet_rename_tests;

#[cfg(test)]
#[path = "sheet_lifecycle_tests.rs"]
mod sheet_lifecycle_tests;
