use gpui::*;
use std::collections::HashMap;
use std::path::{Path, PathBuf};
use std::time::{Duration, Instant};
use visigrid_engine::workbook::Workbook;
use visigrid_io::{csv, json, native, parquet, xlsx};

use crate::app::{Spreadsheet, DocumentMeta, ext_lower};
use crate::settings::{load_doc_settings, save_doc_settings, DocumentSettings};

/// Imports keep their existing calculation/display defaults. Restore only the
/// new desktop view settings from the source document's sidecar.
fn load_import_view_settings(path: &Path) -> DocumentSettings {
    let saved = load_doc_settings(path);
    let mut settings = DocumentSettings::default();
    settings.display.limited_grid = saved.display.limited_grid;
    settings.display.sheet_extents = saved.display.sheet_extents;
    settings
}

// Finder-launched apps often have `/` as their working directory. Never use
// that as the default save/export destination for a new workbook.
fn default_save_directory() -> PathBuf {
    dirs::document_dir().filter(|p| p.is_dir())
        .or_else(|| dirs::home_dir().filter(|p| p.is_dir()))
        .unwrap_or_else(std::env::temp_dir)
}

/// Delay before showing the import overlay (prevents flash for fast imports)
const OVERLAY_DELAY_MS: u64 = 150;

pub(crate) enum ExcelProtection {
    KeepPassword,
    Unprotected,
    /// Protect the export with a password chosen for it. On success the window
    /// keeps it as the workbook's password for later exports.
    NewPassword(visigrid_io::xlsx_crypto::Zeroizing<String>),
}

/// Choices in the Keep Password prompt, in button order. Tab then Enter
/// picks Export Unprotected, as before Change Password was added.
pub(crate) const EXCEL_EXPORT_CHOICES: [(&str, &str); 4] = [
    ("keep-password", "Keep Password"),
    ("export-plain", "Export Unprotected"),
    ("change-password", "Change Password..."),
    ("cancel-export", "Cancel"),
];
pub(crate) const EXCEL_EXPORT_CANCEL: usize = 3;

pub(crate) struct ExcelExportPrompt {
    path: PathBuf,
    review: crate::xlsx_export::ExportReview,
    pub(crate) focused: usize,
}

impl Spreadsheet {
    pub(crate) fn clear_source_xlsx_password(&mut self) {
        self.source_xlsx_password = None;
        self.excel_export_prompt = None;
        self.excel_new_password = None;
        if matches!(self.mode, crate::mode::Mode::ExcelExportPassword | crate::mode::Mode::ExcelNewPassword) {
            self.mode = crate::mode::Mode::Navigation;
        }
    }

    pub(crate) fn has_source_xlsx_password(&self) -> bool {
        self.source_xlsx_password.is_some()
    }

    /// Replace the current workbook in-place with a blank workbook.
    ///
    /// WARNING: This is destructive - it discards all unsaved changes without
    /// confirmation. Use `NewWindow` action (Ctrl+N) instead for safe behavior
    /// that opens a new window.
    ///
    /// This method exists for:
    /// - Internal use (e.g., after explicit user confirmation)
    /// - "New in This Window" menu item (if exposed)
    pub fn new_in_place(&mut self, cx: &mut Context<Self>) {
        self.cloud_live_stop();
        self.cloud_identity = None;
        self.cloud_sync_state = crate::cloud::CloudSyncState::Local;
        if self.block_if_previewing_only(cx) { return; }
        if self.comment_editor.is_some() { self.close_comment(cx); }
        self.cancel_duckdb_import(cx);
        self.wb_mut(cx, |wb| *wb = Workbook::new());
        self.update_cached_sheet_id(cx);  // Keep per-sheet sizing cache in sync
        self.debug_assert_sheet_cache_sync(cx);
        // Clear first so a notice from this capture is not wiped.
        self.history.clear();
        self.capture_base_workbook(cx); // Capture base state for replay
        self.rewind_preview = crate::app::RewindPreviewState::Off; // Reset preview state
        self.cycle_banner.reset_for_new_file();
        self.current_file = None;
        self.clear_source_xlsx_password();
        self.is_modified = false;

        // Reset terminal workspace to fallback (unsaved workbook)
        let root = crate::terminal::resolve_workspace_root(None);
        self.terminal.set_workspace_root(root);
        if self.terminal.visible {
            self.terminal.ensure_cwd();
        }
        self.doc_settings = DocumentSettings::default();  // Reset doc settings
        self.view_state.set_single_cell((0, 0));
        self.view_state.scroll_row = self.view_state.frozen_rows;
        self.view_state.scroll_col = self.view_state.frozen_cols;
        self.bump_cells_rev();  // Invalidate cell search cache

        // Reset document meta for new document
        self.document_meta = DocumentMeta::default();
        self.request_title_refresh(cx);

        self.status_message = Some("New workbook created".to_string());
        cx.notify();
    }

    pub fn open_file(&mut self, cx: &mut Context<Self>) {
        let options = PathPromptOptions {
            files: true,
            directories: false,
            multiple: false,
            prompt: Some("Open".into()),
        };

        let future = cx.prompt_for_paths(options);
        cx.spawn(async move |this, cx| {
            if let Ok(Ok(Some(paths))) = future.await {
                if let Some(path) = paths.first() {
                    let path = path.clone();
                    let _ = this.update(cx, |this, cx| {
                        this.load_file(&path, cx);
                    });
                }
            }
        })
        .detach();
    }

    pub fn load_file(&mut self, path: &PathBuf, cx: &mut Context<Self>) {
        if self.block_if_previewing_only(cx) { return; }
        self.load_file_with_recovery(path, false, cx);
    }

    pub(crate) fn confirm_table_recovery(&mut self, cx: &mut Context<Self>) {
        if let Some((path, _)) = self.pending_table_recovery.take() {
            self.load_file_with_recovery(&path, true, cx);
        }
    }

    pub(crate) fn block_read_only_recovery(&mut self, cx: &mut Context<Self>) -> bool {
        if self.recovery_warning.is_some() {
            self.status_message = Some("Read-only recovery: editing, Save, Save As and export are disabled. Close this window to leave recovery.".into());
            cx.notify();
            true
        } else { false }
    }

    fn load_file_with_recovery(&mut self, path: &PathBuf, recovery: bool, cx: &mut Context<Self>) {
        if self.comment_editor.is_some() {
            self.status_message = Some("Save or cancel the comment before opening another workbook".into());
            cx.notify();
            return;
        }
        if self.block_if_previewing_only(cx) { return; }
        self.cloud_live_stop();
        self.cancel_duckdb_import(cx);
        let extension = path.extension().and_then(|s| s.to_str()).unwrap_or("");
        let ext_lower = extension.to_lowercase();

        if ext_lower == "duckdb" {
            self.start_duckdb_import(path, cx);
            return;
        }

        // An import recipe opens as the Table it produces. Other TOML files
        // (Cargo.toml, a config file) are not recipes: say so, don't run them
        if ext_lower == "toml" {
            let named_recipe = path.file_name().and_then(|n| n.to_str()).is_some_and(|n| n.to_lowercase().ends_with(".recipe.toml"));
            match visigrid_io::recipe::Recipe::load(path) {
                Ok(_) => self.open_recipe(path, cx),
                Err(e) if named_recipe => {
                    self.status_message = Some(format!("Couldn't open the recipe: {e}"));
                    cx.notify();
                }
                Err(_) => {
                    let name = path.file_name().and_then(|n| n.to_str()).unwrap_or("This file");
                    self.status_message = Some(format!("{name} is not an import recipe. VisiGrid opens .recipe.toml files saved from the recipe builder."));
                    cx.notify();
                }
            }
            return;
        }

        // A JSON export (an API response, JSON Lines) has no sheet layout to
        // open: it loads through an import recipe, so open the builder on it
        if matches!(ext_lower.as_str(), "json" | "jsonl" | "ndjson") {
            self.new_recipe_from_file(path, None, cx);
            return;
        }

        // Excel files import in the background, for everyone. The
        // synchronous path froze the window for the length of the import and
        // told the user to buy a licence to stop it.
        if matches!(ext_lower.as_str(), "xlsx" | "xls" | "xlsb" | "xlsm" | "ods") {
            self.start_excel_import(path, cx);
            return;
        }

        // CSV/TSV/Parquet: background import (large files can freeze the UI)
        if matches!(ext_lower.as_str(), "csv" | "tsv" | "parquet") {
            self.start_csv_import(path, &ext_lower, cx);
            return;
        }

        // Remaining formats: synchronous load
        let load_start = Instant::now();
        let result: Result<Workbook, String> = match ext_lower.as_str() {
            // .vgrid is the advertised native extension; same container.
            "sheet" | "vgrid" => {
                if recovery {
                    native::load_workbook_for_recovery(path).map(|(wb, _)| wb)
                } else {
                    match native::load_workbook(path) {
                        Ok(wb) => Ok(wb),
                        Err(error) => {
                            if let Ok((_, Some(issue))) = native::load_workbook_for_recovery(path) {
                                self.pending_table_recovery = Some((path.clone(), issue));
                                cx.notify();
                                return;
                            }
                            Err(error)
                        }
                    }
                }
            },
            _ => Err(format!("Unknown file type: {}", extension)),
        };

        match result {
            Ok(workbook) => {
                self.recovery_warning = workbook.read_only_reason().map(str::to_owned);
                self.wb_mut(cx, |wb| *wb = workbook);
                // Rebuild dependency graph and recompute all formulas
                // This ensures formula cells have computed values, not just raw text
                //
                // With custom functions when this build has them: without the
                // handler, a sheet using one showed "Unknown function" until
                // somebody pressed F9, and this pass also discarded the values
                // the loader had kept precisely because they could not be
                // recomputed.
                if self.recovery_warning.is_none() {
                    self.wb_mut(cx, |wb| wb.rebuild_dep_graph());
                    self.recompute_with_custom_fns(cx);
                }
                self.update_cached_sheet_id(cx);  // Keep per-sheet sizing cache in sync
                self.debug_assert_sheet_cache_sync(cx);
                self.rewind_preview = crate::app::RewindPreviewState::Off;
                self.import_result = None;
                self.import_filename = None;
                self.import_source_dir = None;
                // Load document settings from sidecar file
                self.doc_settings = load_doc_settings(path);

                // Load column widths and row heights for .sheet files
                if ext_lower == "sheet" {
                    let layout = native::load_layout(path);
                    self.apply_sheet_layout(layout, cx);
                } else {
                    self.col_widths.clear();
                    self.row_heights.clear();
                }

                // Load semantic verification info for .sheet files
                if extension == "sheet" {
                    self.semantic_verification = visigrid_io::native::load_semantic_verification(path)
                        .unwrap_or_default();
                    // If file has expected fingerprint, track history state for drift diff
                    if self.semantic_verification.fingerprint.is_some() {
                        self.approved_fingerprint = Some(self.history.fingerprint());
                        self.approval_history_len = 0;
                    }
                }

                // Wire calculation settings to engine
                let auto = self.recovery_warning.is_none() && self.doc_settings.calculation.mode
                    .resolve(crate::settings::CalculationMode::Automatic)
                    != crate::settings::CalculationMode::Manual;
                let iterative = self.doc_settings.calculation.enable_iterative_calc.resolve(false);
                let max_iters = self.doc_settings.calculation.max_iterations.resolve(100);
                let tolerance = self.doc_settings.calculation.iteration_tolerance.resolve(1e-9);
                self.wb_mut(cx, |wb| {
                    wb.set_auto_recalc(auto);
                    wb.set_iterative_enabled(iterative);
                    wb.set_iterative_max_iters(max_iters);
                    wb.set_iterative_tolerance(tolerance);
                });

                self.view_state.set_single_cell((0, 0));
                self.view_state.scroll_row = self.view_state.frozen_rows;
                self.view_state.scroll_col = self.view_state.frozen_cols;
                // Fingerprint above still sees the history this file was opened with.
                self.history.clear();
                self.capture_base_workbook(cx);
                self.bump_cells_rev();
                self.add_recent_file(path);

                // Set up document identity (this also sets current_file, is_modified, save_point)
                self.finalize_load(path);
                self.request_title_refresh(cx);

                // A reservation belongs to the file that made it.
                self.cloud_reserved_revision = None;

                // Load cloud identity (for .sheet files)
                if ext_lower == "sheet" {
                    match crate::cloud::load_cloud_identity(path) {
                        Ok(Some(identity)) => {
                            self.cloud_identity = Some(identity);
                            self.cloud_sync_state = crate::cloud::CloudSyncState::Synced;
                            self.cloud_live_start(cx);
                        }
                        Ok(None) => {
                            self.cloud_identity = None;
                            self.cloud_sync_state = crate::cloud::CloudSyncState::Local;
                        }
                        Err(_) => {
                            self.cloud_identity = None;
                            self.cloud_sync_state = crate::cloud::CloudSyncState::Local;
                        }
                    }
                }

                // Load hub link and cell metadata (for .sheet files)
                if ext_lower == "sheet" {
                    match crate::hub::load_hub_link(path) {
                        Ok(Some(link)) => {
                            self.hub_link = Some(link);
                            self.hub_status = crate::hub::HubStatus::Idle; // Will check on first sync
                        }
                        Ok(None) => {
                            self.hub_link = None;
                            self.hub_status = crate::hub::HubStatus::Unlinked;
                        }
                        Err(_) => {
                            self.hub_link = None;
                            self.hub_status = crate::hub::HubStatus::Unlinked;
                        }
                    }

                    // Load cell metadata for role-based auto-styling
                    match visigrid_io::native::load_cell_metadata(path) {
                        Ok(meta) => {
                            // Convert BTreeMap to HashMap for faster lookup
                            self.cell_metadata = meta.into_iter()
                                .map(|(k, v)| (k, v.into_iter().collect()))
                                .collect();

                            // Auto-fit columns for agent-built sheets with metadata
                            if !self.cell_metadata.is_empty() {
                                self.auto_fit_all_data_columns(cx);
                            }
                        }
                        Err(_) => {
                            self.cell_metadata.clear();
                        }
                    }
                    // Load attached scripts and run records
                    self.attached_scripts = visigrid_io::native::load_scripts(path)
                        .unwrap_or_default();
                    self.loaded_run_records = visigrid_io::native::load_run_records(path)
                        .unwrap_or_default();
                    self.pending_run_records.clear();
                } else {
                    self.hub_link = None;
                    self.hub_status = crate::hub::HubStatus::Unlinked;
                    self.cell_metadata.clear();
                    self.attached_scripts.clear();
                    self.loaded_run_records.clear();
                    self.pending_run_records.clear();
                }
                // Update session with new file path
                self.update_session_cached(cx);

                let named_count = self.wb(cx).list_named_ranges().len();

                let duration_ms = load_start.elapsed().as_millis();
                let duration_str = if duration_ms >= 1000 {
                    format!("{:.2}s", duration_ms as f64 / 1000.0)
                } else {
                    format!("{}ms", duration_ms)
                };
                let filename = path.file_name()
                    .and_then(|n| n.to_str())
                    .unwrap_or("file");
                let status = if named_count > 0 {
                    format!("Opened {} in {} ({} named ranges)", filename, duration_str, named_count)
                } else {
                    format!("Opened {} in {}", filename, duration_str)
                };
                self.status_message = Some(status);
            }
            Err(e) => {
                self.status_message = Some(format!("Error opening file: {}", e));
            }
        }
        cx.notify();
    }

    /// Start background Excel import with delayed overlay
    fn start_excel_import(&mut self, path: &PathBuf, cx: &mut Context<Self>) {
        self.start_excel_import_with_password(path, xlsx::ImportOptions::default(), cx);
    }

    pub(crate) fn start_excel_import_with_password(
        &mut self,
        path: &PathBuf,
        options: xlsx::ImportOptions,
        cx: &mut Context<Self>,
    ) {
        if self.block_if_previewing_only(cx) { return; }
        let filename = path.file_name()
            .and_then(|n| n.to_str())
            .map(|s| s.to_string())
            .unwrap_or_else(|| "file".to_string());
        let source_dir = path.parent().map(|p| p.to_path_buf());

        // Set up import state
        self.import_in_progress = true;
        self.import_overlay_visible = false;
        self.import_started_at = Some(Instant::now());
        self.cycle_banner.reset_for_new_file();
        self.status_message = Some(format!("Importing {}...", filename));

        // Clone what we need for async tasks
        let path_for_import = path.clone();
        let path_for_recent = path.clone();
        let filename_for_completion = filename.clone();

        cx.notify();

        // Task A: Delayed overlay trigger
        // Show overlay only if import takes longer than OVERLAY_DELAY_MS
        cx.spawn(async move |this, cx| {
            cx.background_executor().timer(Duration::from_millis(OVERLAY_DELAY_MS)).await;
            let _ = this.update(cx, |this, cx| {
                if this.import_in_progress {
                    this.import_overlay_visible = true;
                    cx.notify();
                }
            });
        })
        .detach();

        // Task B: Actual import (runs in background)
        cx.spawn(async move |this, cx| {
            // Do the import on background thread
            let (import_result, mut retry_options) = cx.background_executor()
                .spawn(async move {
                    let result = xlsx::import_with_options_typed(&path_for_import, &options);
                    (result, options)
                })
                .await;

            // Update UI on main thread
            let _ = this.update(cx, |this, cx| {
                this.import_in_progress = false;
                this.import_overlay_visible = false;

                let duration_ms = this.import_started_at
                    .map(|t| t.elapsed().as_millis())
                    .unwrap_or(0);

                match import_result {
                    Ok((workbook, mut result)) => {
                        if this.block_if_previewing_only(cx) { return; }
                        // Atomic swap: replace entire workbook (wrap in Entity)
                        this.workbook = cx.new(|_| workbook);
                        this.update_cached_sheet_id(cx);  // Keep per-sheet sizing cache in sync
                        this.debug_assert_sheet_cache_sync(cx);
                        this.rewind_preview = crate::app::RewindPreviewState::Off;
                        this.import_filename = Some(filename_for_completion.clone());
                        this.import_source_dir = source_dir;
                        this.doc_settings = load_import_view_settings(&path_for_recent);
                        this.view_state.set_single_cell((0, 0));
                        this.view_state.scroll_row = this.view_state.frozen_rows;
                        this.view_state.scroll_col = this.view_state.frozen_cols;
                        this.history.clear();
                        this.capture_base_workbook(cx); // Capture base state for replay
                        this.bump_cells_rev();
                        this.add_recent_file(&path_for_recent);

                        // Set up document identity (XLSX is native per spec)
                        this.finalize_load(&path_for_recent);
                        if result.was_encrypted {
                            this.source_xlsx_password = retry_options.password.take();
                        }
                        this.password_prompt = None;
                        this.request_title_refresh(cx);

                        // Build status message with timing
                        let duration_str = if duration_ms >= 1000 {
                            format!("{:.2}s", duration_ms as f64 / 1000.0)
                        } else {
                            format!("{}ms", duration_ms)
                        };

                        let total_errors = result.recalc_errors + result.recalc_circular;
                        let status = if total_errors > 0 {
                            format!(
                                "Opened {} in {} \u{2014} {} errors (Import Report)",
                                filename_for_completion, duration_str, total_errors
                            )
                        } else {
                            format!(
                                "Opened {} in {} \u{2014} 0 errors",
                                filename_for_completion, duration_str
                            )
                        };

                        // Store the duration we measured (more accurate than import's internal timing
                        // since it includes workbook construction)
                        result.import_duration_ms = duration_ms;
                        let has_recalc_errors = result.recalc_errors > 0 || result.recalc_circular > 0;

                        // Apply imported column widths and row heights
                        this.apply_imported_layouts(&result, cx);

                        this.import_result = Some(result);
                        this.status_message = Some(status);

                        // Show cycle banner if applicable
                        if this.should_show_cycle_banner(cx) {
                            this.cycle_banner.show_force();
                        }

                        // Auto-show import report when recalc errors are detected
                        if has_recalc_errors {
                            this.show_import_report(cx);
                        }
                    }
                    Err(xlsx::ImportError::PasswordRequired) => {
                        this.status_message = Some(format!("Password required for {}", filename_for_completion));
                        this.show_password_prompt(
                            path_for_recent,
                            filename_for_completion,
                            retry_options,
                            None,
                            None,
                            cx,
                        );
                    }
                    Err(xlsx::ImportError::IncorrectPassword) => {
                        this.status_message = Some("Incorrect password".to_string());
                        this.show_password_prompt(
                            path_for_recent,
                            filename_for_completion,
                            retry_options,
                            None,
                            Some("Incorrect password. Please try again.".to_string()),
                            cx,
                        );
                    }
                    Err(e) => {
                        this.password_prompt = None;
                        this.import_result = None;
                        this.import_filename = None;
                        this.import_source_dir = None;
                        this.status_message = Some(format!("Import failed: {}", e));
                    }
                }

                cx.notify();
            });
        })
        .detach();
    }

    /// Start background CSV/TSV/Parquet import with delayed overlay
    fn start_csv_import(&mut self, path: &PathBuf, ext: &str, cx: &mut Context<Self>) {
        self.start_delimited_import(path, ext, None, None, cx);
    }

    /// Re-import a CSV/TSV with explicit settings (the import dialog, the
    /// banner's "Evaluate formulas"). None: saved settings for its columns,
    /// else the defaults.
    ///
    /// `approved_formulas`: the formulas the user approved (a
    /// `CsvImport::formulas_digest`). Formulas are evaluated only when the
    /// file's formulas are exactly those; otherwise they stay text and the
    /// banner asks again.
    pub fn start_csv_import_with(&mut self, path: &PathBuf, options: Option<csv::CsvOptions>, approved_formulas: Option<u64>, cx: &mut Context<Self>) {
        let ext = path.extension().and_then(|e| e.to_str()).unwrap_or("csv").to_lowercase();
        self.start_delimited_import(path, &ext, options, approved_formulas, cx);
    }

    fn start_delimited_import(&mut self, path: &PathBuf, ext: &str, explicit: Option<csv::CsvOptions>, approved_formulas: Option<u64>, cx: &mut Context<Self>) {
        if self.block_if_previewing_only(cx) { return; }
        let filename = path.file_name()
            .and_then(|n| n.to_str())
            .map(|s| s.to_string())
            .unwrap_or_else(|| "file".to_string());

        // Set up import state
        self.import_in_progress = true;
        self.import_overlay_visible = false;
        self.import_started_at = Some(Instant::now());
        self.import_filename = Some(filename.clone());
        self.status_message = Some(format!("Importing {}...", filename));

        let path_for_import = path.clone();
        let path_for_recent = path.clone();
        let filename_for_completion = filename.clone();
        let ext = ext.to_string();

        cx.notify();

        // Task A: Delayed overlay trigger
        cx.spawn(async move |this, cx| {
            cx.background_executor().timer(Duration::from_millis(OVERLAY_DELAY_MS)).await;
            let _ = this.update(cx, |this, cx| {
                if this.import_in_progress {
                    this.import_overlay_visible = true;
                    cx.notify();
                }
            });
        })
        .detach();

        // Task B: Actual import (runs in background)
        cx.spawn(async move |this, cx| {
            let import_result = cx.background_executor()
                .spawn(async move {
                    // A Parquet file bigger than a sheet loads what fits;
                    // the note says so rather than letting rows vanish.
                    // So does a CSV: what it kept as text, and what did not fit.
                    let (sheet, note, csv_doc) = match ext.as_str() {
                        "parquet" => {
                            let imported = parquet::import(&path_for_import)?;
                            let note = imported.truncation_message();
                            (imported.sheet, note, None)
                        }
                        _ => {
                            // Explicit settings, else ones saved for these
                            // column names, else the defaults
                            let (options, saved) = match explicit {
                                Some(options) => (options, false),
                                None => match crate::csv_import_ui::saved_options_for(&path_for_import) {
                                    Some(options) => (options, true),
                                    None => (csv::CsvOptions { delimiter: (ext == "tsv").then_some(b'\t'), ..Default::default() }, false),
                                },
                            };
                            let mut options = options;
                            let mut imported = csv::import_report(&path_for_import, &options)?;
                            // Evaluate only the formulas the user approved. If the
                            // file now holds others, read it again with them as text.
                            let formulas_changed = options.evaluate_formulas
                                && approved_formulas != Some(imported.formulas_digest);
                            if formulas_changed {
                                options.evaluate_formulas = false;
                                imported = csv::import_report(&path_for_import, &options)?;
                            }
                            let doc = crate::csv_import_ui::CsvDocState::new(
                                path_for_import.clone(), options, &imported, saved, approved_formulas, formulas_changed,
                            );
                            // The banner carries the details; the status bar the summary
                            let note = Some(doc.summary.clone());
                            (imported.sheet, note, Some(doc))
                        }
                    };
                    let mut workbook = Workbook::from_sheets(vec![sheet], 0);
                    workbook.rebuild_dep_graph();
                    workbook.recompute_full_ordered();
                    Ok::<(Workbook, Option<String>, Option<crate::csv_import_ui::CsvDocState>), String>((workbook, note, csv_doc))
                })
                .await;

            // Update UI on main thread
            let _ = this.update(cx, |this, cx| {
                this.import_in_progress = false;
                this.import_overlay_visible = false;

                let duration_ms = this.import_started_at
                    .map(|t| t.elapsed().as_millis())
                    .unwrap_or(0);

                match import_result {
                    Ok((workbook, note, csv_doc)) => {
                        if this.block_if_previewing_only(cx) { return; }
                        let is_csv = csv_doc.is_some();
                        this.csv_doc = csv_doc;
                        this.workbook = cx.new(|_| workbook);
                        this.update_cached_sheet_id(cx);
                        this.debug_assert_sheet_cache_sync(cx);
                        this.rewind_preview = crate::app::RewindPreviewState::Off;
                        this.import_result = None;
                        this.import_filename = Some(filename_for_completion.clone());
                        this.import_source_dir = None;
                        this.doc_settings = load_import_view_settings(&path_for_recent);
                        this.col_widths.clear();
                        this.row_heights.clear();
                        this.view_state.set_single_cell((0, 0));
                        this.view_state.scroll_row = this.view_state.frozen_rows;
                        this.view_state.scroll_col = this.view_state.frozen_cols;
                        this.history.clear();
                        this.capture_base_workbook(cx);
                        this.bump_cells_rev();
                        this.add_recent_file(&path_for_recent);

                        this.finalize_load(&path_for_recent);
                        this.request_title_refresh(cx);
                        // A CSV whose rows did not all fit must never be written over
                        if let Some(doc) = this.csv_doc.as_ref().filter(|d| d.truncated()) {
                            this.csv_protected_source = Some((doc.path.clone(), doc.rows_in_file - doc.rows_loaded));
                        }

                        // Clear hub link (CSV/Parquet have no hub metadata)
                        this.hub_link = None;
                        this.hub_status = crate::hub::HubStatus::Unlinked;
                        this.cell_metadata.clear();

                        // Update session with new file path
                        this.update_session_cached(cx);

                        let duration_str = if duration_ms >= 1000 {
                            format!("{:.2}s", duration_ms as f64 / 1000.0)
                        } else {
                            format!("{}ms", duration_ms)
                        };
                        this.status_message = Some(match note {
                            Some(note) if is_csv => format!("Opened {} in {} · {}", filename_for_completion, duration_str, note),
                            Some(note) => format!("Opened {} in {}. {}", filename_for_completion, duration_str, note),
                            None => format!("Opened {} in {}", filename_for_completion, duration_str),
                        });
                    }
                    Err(e) => {
                        this.import_result = None;
                        this.import_filename = None;
                        this.import_source_dir = None;
                        this.status_message = Some(format!("Error opening file: {}", e));
                    }
                }

                cx.notify();
            });
        })
        .detach();
    }

    /// Install a completed value-only import. Called only after successful
    /// materialization; previews and cancelled imports never reach this path.
    pub(crate) fn finish_table_import(&mut self, workbook: Workbook, path: &std::path::Path, cx: &mut Context<Self>) {
        self.cancel_duckdb_import(cx);
        self.workbook = cx.new(|_| workbook);
        self.update_cached_sheet_id(cx);
        self.debug_assert_sheet_cache_sync(cx);
        self.rewind_preview = crate::app::RewindPreviewState::Off;
        self.cycle_banner.reset_for_new_file();
        self.import_result = None;
        self.import_filename = path.file_name().map(|n| n.to_string_lossy().into_owned());
        self.import_source_dir = path.parent().map(|p| p.to_owned());
        self.doc_settings = load_import_view_settings(path);
        self.col_widths.clear();
        self.row_heights.clear();
        self.view_state.select_cell(0, 0);
        self.view_state.active_sheet = 0;
        self.view_state.scroll_row = 0;
        self.view_state.scroll_col = 0;
        self.view_state.frozen_rows = 0;
        self.view_state.frozen_cols = 0;
        self.history.clear();
        self.capture_base_workbook(cx);
        self.bump_cells_rev();
        self.add_recent_file(&path.to_path_buf());
        self.finalize_load(path);
        self.request_title_refresh(cx);
        self.hub_link = None;
        self.hub_status = crate::hub::HubStatus::Unlinked;
        self.cell_metadata.clear();
        self.update_session_cached(cx);
    }

    pub fn reimport_with_freeze(&mut self, cx: &mut Context<Self>) {
        if self.block_if_previewing_only(cx) { return; }
        let Some(path) = self.current_file.clone() else { return; };
        let current_sheet = self.wb(cx).active_sheet_index();
        self.import_result = None; // hide dialog
        self.mode = crate::mode::Mode::Navigation;
        self.status_message = Some("Re-importing with Freeze Cycle Values...".to_string());
        cx.notify();

        let options = xlsx::ImportOptions { freeze_cycles: true, ..Default::default() };

        self.start_excel_import_with_options(&path, options, current_sheet, cx);
    }

    /// Enable iterative calculation and recompute all formulas in-place.
    /// No reimport — just toggles the workbook setting and recalcs.
    pub fn enable_iteration_and_recalc(&mut self, cx: &mut Context<Self>) {
        if self.block_if_previewing(cx) { return; }
        let max_iters = self.doc_settings.calculation.max_iterations.resolve(100);
        let tolerance = self.doc_settings.calculation.iteration_tolerance.resolve(1e-9);

        let report = self.wb_mut(cx, |wb| {
            wb.set_iterative_enabled(true);
            wb.set_iterative_max_iters(max_iters);
            wb.set_iterative_tolerance(tolerance);
            wb.rebuild_dep_graph();
            wb.recompute_full_ordered()
        });
        self.last_recalc_report = Some(report);

        // Persist to doc settings
        self.doc_settings.calculation.enable_iterative_calc = crate::settings::Setting::Value(true);
        if let Some(path) = &self.current_file {
            let _ = save_doc_settings(path, &self.doc_settings);
        }

        // Show banner with iteration result (force — user just acted)
        self.cycle_banner.show_force();

        // Close import report if open
        if self.mode == crate::mode::Mode::ImportReport {
            self.mode = crate::mode::Mode::Navigation;
        }

        self.status_message = Some("Iterative calculation enabled".to_string());
        self.is_modified = true;
        cx.notify();
    }

    /// Start background Excel import with options and optional sheet restore
    pub(crate) fn start_excel_import_with_options(
        &mut self,
        path: &PathBuf,
        options: xlsx::ImportOptions,
        restore_sheet: usize,
        cx: &mut Context<Self>,
    ) {
        if self.block_if_previewing_only(cx) { return; }
        let filename = path.file_name()
            .and_then(|n| n.to_str())
            .map(|s| s.to_string())
            .unwrap_or_else(|| "file".to_string());
        let source_dir = path.parent().map(|p| p.to_path_buf());

        self.import_in_progress = true;
        self.import_overlay_visible = false;
        self.import_started_at = Some(Instant::now());
        self.cycle_banner.reset_for_new_file();
        self.status_message = Some(format!("Importing {}...", filename));

        let path_for_import = path.clone();
        let path_for_recent = path.clone();
        let filename_for_completion = filename.clone();

        cx.notify();

        // Delayed overlay trigger
        cx.spawn(async move |this, cx| {
            cx.background_executor().timer(Duration::from_millis(OVERLAY_DELAY_MS)).await;
            let _ = this.update(cx, |this, cx| {
                if this.import_in_progress {
                    this.import_overlay_visible = true;
                    cx.notify();
                }
            });
        })
        .detach();

        // Actual import
        cx.spawn(async move |this, cx| {
            let (import_result, mut retry_options) = cx.background_executor()
                .spawn(async move {
                    let result = xlsx::import_with_options_typed(&path_for_import, &options);
                    (result, options)
                })
                .await;

            let _ = this.update(cx, |this, cx| {
                this.import_in_progress = false;
                this.import_overlay_visible = false;

                let duration_ms = this.import_started_at
                    .map(|t| t.elapsed().as_millis())
                    .unwrap_or(0);

                match import_result {
                    Ok((workbook, mut result)) => {
                        if this.block_if_previewing_only(cx) { return; }
                        this.workbook = cx.new(|_| workbook);
                        this.update_cached_sheet_id(cx);
                        this.debug_assert_sheet_cache_sync(cx);
                        this.rewind_preview = crate::app::RewindPreviewState::Off;
                        this.import_filename = Some(filename_for_completion.clone());
                        this.import_source_dir = source_dir;
                        this.doc_settings = load_import_view_settings(&path_for_recent);
                        this.view_state.set_single_cell((0, 0));
                        this.view_state.scroll_row = this.view_state.frozen_rows;
                        this.view_state.scroll_col = this.view_state.frozen_cols;
                        this.history.clear();
                        this.capture_base_workbook(cx);
                        this.bump_cells_rev();
                        this.add_recent_file(&path_for_recent);

                        this.finalize_load(&path_for_recent);
                        if result.was_encrypted {
                            this.source_xlsx_password = retry_options.password.take();
                        }
                        this.password_prompt = None;
                        this.request_title_refresh(cx);

                        // Restore sheet selection
                        if restore_sheet < this.wb(cx).sheet_count() {
                            this.activate_sheet(restore_sheet, cx);
                        }

                        let duration_str = if duration_ms >= 1000 {
                            format!("{:.2}s", duration_ms as f64 / 1000.0)
                        } else {
                            format!("{}ms", duration_ms)
                        };

                        let total_errors = result.recalc_errors + result.recalc_circular;
                        let freeze_note = if result.freeze_applied {
                            format!(" ({} cycles frozen)", result.cycles_frozen)
                        } else {
                            String::new()
                        };
                        let status = if total_errors > 0 {
                            format!("Opened {} in {} \u{2014} {} errors{}",
                                filename_for_completion, duration_str, total_errors, freeze_note)
                        } else {
                            format!("Opened {} in {} \u{2014} 0 errors{}",
                                filename_for_completion, duration_str, freeze_note)
                        };

                        result.import_duration_ms = duration_ms;
                        let show_report = result.recalc_errors > 0
                            || result.recalc_circular > 0
                            || result.freeze_applied;

                        this.apply_imported_layouts(&result, cx);

                        this.import_result = Some(result);
                        this.status_message = Some(status);

                        // Show cycle banner if applicable
                        if this.should_show_cycle_banner(cx) {
                            this.cycle_banner.show_force();
                        }

                        if show_report {
                            this.show_import_report(cx);
                        }
                    }
                    Err(xlsx::ImportError::PasswordRequired) => {
                        this.status_message = Some(format!("Password required for {}", filename_for_completion));
                        this.show_password_prompt(
                            path_for_recent,
                            filename_for_completion,
                            retry_options,
                            Some(restore_sheet),
                            None,
                            cx,
                        );
                    }
                    Err(xlsx::ImportError::IncorrectPassword) => {
                        this.status_message = Some("Incorrect password".to_string());
                        this.show_password_prompt(
                            path_for_recent,
                            filename_for_completion,
                            retry_options,
                            Some(restore_sheet),
                            Some("Incorrect password. Please try again.".to_string()),
                            cx,
                        );
                    }
                    Err(e) => {
                        this.password_prompt = None;
                        this.import_result = None;
                        this.import_filename = None;
                        this.import_source_dir = None;
                        this.status_message = Some(format!("Import failed: {}", e));
                    }
                }

                cx.notify();
            });
        })
        .detach();
    }

    fn apply_imported_layouts(&mut self, result: &xlsx::ImportResult, cx: &mut Context<Self>) {
        // These layouts belong to the newly replaced workbook. Sheet IDs may
        // be reused, and absent dimensions/hidden axes mean defaults, not that
        // the previous workbook's layout should survive.
        self.col_widths.clear();
        self.row_heights.clear();
        self.hidden_rows.clear();
        self.hidden_cols.clear();
        self.view_state.scroll_row = self.view_state.scroll_row.max(self.view_state.frozen_rows);
        self.view_state.scroll_col = self.view_state.scroll_col.max(self.view_state.frozen_cols);
        for (sheet_idx, layout) in result.imported_layouts.iter().enumerate() {
            if layout.col_widths.is_empty()
                && layout.row_heights.is_empty()
                && layout.hidden_rows.is_empty()
                && layout.hidden_cols.is_empty()
            {
                continue;
            }
            // Get the SheetId for this sheet index
            let sheet_id = match self.wb(cx).sheet(sheet_idx) {
                Some(s) => s.id,
                None => continue,
            };

            // Column widths use the shared converter rather than a local
            // formula. This used to compute `width * 7 + 5`, which double-counts
            // the padding: the xlsx `width` attribute already includes it, so
            // every imported column came in 5px wider here than the same file
            // converted through the CLI. One conversion, one place.
            if !layout.col_widths.is_empty() {
                let widths = self.col_widths.entry(sheet_id).or_insert_with(HashMap::new);
                for (&col, &excel_width) in &layout.col_widths {
                    let px_width = visigrid_io::xlsx::excel_width_to_pixels(excel_width);
                    // Deliberately not `clamp`. These come from the file:
                    // `width="NaN"` parses to a real NaN, and `max()` folds it
                    // to the minimum while `clamp` would propagate it.
                    // Keep imported dimensions finite.
                    #[allow(clippy::manual_clamp)]
                    let clamped = px_width.max(20.0).min(500.0);
                    // Preserve explicit sizes even when they match the app default.
                    widths.insert(col, clamped);
                }
            }

            // Apply row heights: Excel points * (96/72) → pixels at 96 DPI
            if !layout.row_heights.is_empty() {
                let heights = self.row_heights.entry(sheet_id).or_insert_with(HashMap::new);
                for (&row, &excel_height) in &layout.row_heights {
                    let px_height = visigrid_io::xlsx::excel_height_to_pixels(excel_height);
                    // Deliberately not `clamp`. These come from the file:
                    // `width="NaN"` parses to a real NaN, and `max()` folds it
                    // to the minimum while `clamp` would propagate it.
                    // Keep imported dimensions finite.
                    #[allow(clippy::manual_clamp)]
                    let clamped = px_height.max(12.0).min(200.0);
                    heights.insert(row, clamped);
                }
            }

            // Hidden rows and columns. Without this the import parses the flag
            // and then throws it away at the last step, so a hidden scratch
            // column still arrives visible in the app — the whole point of
            // carrying it.
            if !layout.hidden_rows.is_empty() {
                self.hidden_rows
                    .entry(sheet_id)
                    .or_default()
                    .extend(layout.hidden_rows.iter().copied());
            }
            if !layout.hidden_cols.is_empty() {
                self.hidden_cols
                    .entry(sheet_id)
                    .or_default()
                    .extend(layout.hidden_cols.iter().copied());
            }
        }
    }

    pub fn save(&mut self, cx: &mut Context<Self>) {
        if self.block_read_only_recovery(cx) { return; }
        // Commit any pending edit so it's included in the save
        self.commit_pending_edit(cx);
        if self.mode.is_editing() { return; }

        if let Some(path) = &self.current_file.clone() {
            // Only save directly for VisiGrid native formats (.sheet, .vgrid).
            // For imported formats (csv, xlsx, xls, ods, etc.), redirect to Save As
            // so the user explicitly chooses a .sheet path instead of silently overwriting
            // the original file in an incompatible format.
            let ext = ext_lower(path).unwrap_or_default();
            if matches!(ext.as_str(), "sheet" | "vgrid") {
                self.save_to_path(path, cx);
            } else {
                self.save_as(cx);
            }
        } else {
            self.save_as(cx);
        }
    }

    /// Save the workbook and return whether the save can proceed synchronously.
    /// Returns true if file was saved (has existing path), false if Save As dialog is needed.
    /// Used by close-with-save flow to know if window can be closed immediately.
    pub fn save_and_close(&mut self, cx: &mut Context<Self>) -> bool {
        if self.block_read_only_recovery(cx) { return false; }
        // Commit any pending edit so it's included in the save
        self.commit_pending_edit(cx);
        if self.mode.is_editing() { return false; }

        if let Some(path) = &self.current_file.clone() {
            let ext = ext_lower(path).unwrap_or_default();
            if matches!(ext.as_str(), "sheet" | "vgrid") {
                // Native format - save synchronously
                self.save_to_path(path, cx)
            } else {
                // Non-native format - redirect to Save As
                self.close_after_save = true;
                self.save_as(cx);
                false
            }
        } else {
            // File is untitled - need Save As dialog
            // Set flag so window closes after save completes
            self.close_after_save = true;
            self.save_as(cx);
            false // Can't close immediately, async save in progress
        }
    }

    pub fn save_as(&mut self, cx: &mut Context<Self>) {
        if self.block_read_only_recovery(cx) { return; }
        // Commit any pending edit so it's included in the save
        self.commit_pending_edit(cx);
        if self.mode.is_editing() { return; }

        // For directory: prefer current file location, then import source, then Documents or the home folder
        let directory = self.current_file.as_ref()
            .and_then(|p| p.parent())
            .map(|p| p.to_path_buf())
            .or_else(|| self.import_source_dir.clone())
            .unwrap_or_else(default_save_directory);

        // For filename: use current file name but default to .sheet for non-native formats
        let suggested_name = self.current_file.as_ref()
            .and_then(|p| {
                let name = p.file_name()?.to_str()?;
                let ext = p.extension().and_then(|e| e.to_str()).unwrap_or("");
                // If already a VisiGrid native format, keep the name as-is
                if matches!(ext.to_lowercase().as_str(), "sheet" | "vgrid") {
                    Some(name.to_string())
                } else {
                    // Non-native format (xlsx, csv, etc.) — suggest .sheet
                    let stem = p.file_stem().and_then(|s| s.to_str()).unwrap_or("untitled");
                    Some(format!("{}.sheet", stem))
                }
            })
            .or_else(|| {
                // Convert import filename to .sheet extension
                self.import_filename.as_ref().map(|name| {
                    let stem = std::path::Path::new(name)
                        .file_stem()
                        .and_then(|s| s.to_str())
                        .unwrap_or("untitled");
                    format!("{}.sheet", stem)
                })
            })
            .unwrap_or_else(|| "untitled.sheet".to_string());

        let warn_unencrypted = self.has_source_xlsx_password();
        let window_handle = self.window_handle;
        let future = cx.prompt_for_new_path(&directory, Some(&suggested_name));
        cx.spawn(async move |this, cx| {
            if let Ok(Ok(Some(path))) = future.await {
                if warn_unencrypted {
                    let prompt_rx = window_handle
                        .update(cx, |_, window, cx| {
                            window.prompt(
                                PromptLevel::Warning,
                                "Save unencrypted copy?",
                                Some("This workbook was opened from a password-protected Excel file. Saving will write an unencrypted copy to disk. File > Export to Excel lets you keep the password."),
                                &["Save Unencrypted", "Cancel"],
                                cx,
                            )
                        })
                        .ok();
                    let confirmed = match prompt_rx {
                        Some(rx) => matches!(rx.await, Ok(0)),
                        None => false,
                    };
                    if !confirmed {
                        let _ = this.update(cx, |this, cx| {
                            this.close_after_save = false;
                            this.quit_after_close = false;
                            this.status_message = Some("Save cancelled".to_string());
                            cx.notify();
                        });
                        return;
                    }
                }
                let close_result = this.update(cx, |this, cx| {
                    let saved = this.save_to_path(&path, cx);
                    // Check if we should close after save (from save_and_close flow)
                    let should_close = this.close_after_save && saved;
                    this.close_after_save = false;  // Reset flag
                    if should_close {
                        if this.quit_after_close {
                            // Saved as part of Quit: keep the window open in
                            // the session; continue the app-wide quit.
                            this.quit_after_close = false;
                            cx.defer(|cx| crate::try_quit(cx));
                            None
                        } else {
                            this.prepare_close(cx);
                            Some(this.window_handle)
                        }
                    } else {
                        this.quit_after_close = false; // save failed: abort quit
                        None
                    }
                }).ok().flatten();

                // Close window if save_and_close was in progress
                if let Some(window_handle) = close_result {
                    let _ = window_handle.update(cx, |_, window, _| {
                        window.remove_window();
                    });
                }
            } else {
                // User cancelled Save As - reset close_after_save flag
                let _ = this.update(cx, |this, _cx| {
                    this.close_after_save = false;
                    this.quit_after_close = false;
                });
            }
        })
        .detach();
    }

    fn save_to_path(&mut self, path: &PathBuf, cx: &mut Context<Self>) -> bool {
        if self.block_read_only_recovery(cx) { return false; }
        if let Some(refusal) = self.csv_overwrite_refusal(path) {
            self.status_message = Some(refusal);
            cx.notify();
            return false;
        }
        let extension = path.extension().and_then(|s| s.to_str()).unwrap_or("sheet");

        // Persist pivots' stale flags, so a reopened workbook never claims
        // results are current after its source was edited.
        self.workbook.update(cx, |wb, _| {
            wb.update_pivot_staleness();
        });

        // For .sheet files, use full save (workbook + scripts + run records)
        // For CSV, use sheet-level export (named ranges not supported in CSV)
        let result = match extension.to_lowercase().as_str() {
            "csv" => csv::export(self.sheet(cx), path),
            _ => {
                // Convert HashMap<String, HashMap<String, String>> → BTreeMap<String, BTreeMap<String, String>>
                let metadata: visigrid_io::native::CellMetadata = self.cell_metadata.iter()
                    .map(|(k, v)| (k.clone(), v.iter().map(|(k2, v2)| (k2.clone(), v2.clone())).collect()))
                    .collect();
                let all_run_records: Vec<_> = self.loaded_run_records.iter()
                    .chain(self.pending_run_records.iter())
                    .cloned()
                    .collect();
                native::save_workbook_full(
                    self.wb(cx),
                    &metadata,
                    &self.attached_scripts,
                    &all_run_records,
                    path,
                )
            }
        };

        let saved = result.is_ok();
        match result {
            Ok(()) => {
                // Save column widths and row heights for .sheet files
                if extension.to_lowercase() != "csv" {
                    let layout = self.build_sheet_layout(cx);
                    if let Err(e) = native::save_layout(path, &layout) {
                        eprintln!("Warning: failed to save layout: {}", e);
                    }
                }

                // Update document identity (handles current_file, is_modified, save_point)
                self.finalize_save(path);
                self.clear_source_xlsx_password();
                self.request_title_refresh(cx);

                // Merge pending run records into loaded (now persisted)
                if !self.pending_run_records.is_empty() {
                    self.loaded_run_records.append(&mut self.pending_run_records);
                }

                // Re-save hub_link if present (save_workbook recreates file fresh)
                if let Some(ref link) = self.hub_link {
                    if let Err(e) = crate::hub::save_hub_link(path, link) {
                        // Log but don't fail the save
                        eprintln!("Warning: failed to preserve hub link: {}", e);
                    }
                }

                // Re-save cloud_identity if present (save_workbook recreates file fresh)
                if let Some(ref identity) = self.cloud_identity {
                    if let Err(e) = crate::cloud::save_cloud_identity(path, identity) {
                        eprintln!("Warning: failed to preserve cloud identity: {}", e);
                    }
                }

                // Save document settings to sidecar file
                // (best-effort - don't fail the whole save if sidecar fails)
                let _ = save_doc_settings(path, &self.doc_settings);

                // Update session with new file path
                self.update_session_cached(cx);

                // Cloud sync: schedule upload if cloud-backed
                if self.cloud_identity.is_some() {
                    self.cloud_schedule_upload(cx);
                }

                let named_count = self.wb(cx).list_named_ranges().len();
                let status = if named_count > 0 {
                    format!("Saved: {} ({} named ranges)", path.display(), named_count)
                } else {
                    format!("Saved: {}", path.display())
                };
                self.status_message = Some(status);
            }
            Err(e) => {
                self.status_message = Some(format!("Error saving file: {}", e));
                let detail = format!("{}\n\n{}\n\nYour changes are still open. Use Save As to choose another location.", path.display(), e);
                let handle = self.window_handle;
                cx.defer(move |cx| {
                    let _ = handle.update(cx, |_, window, cx| {
                        let _ = window.prompt(PromptLevel::Critical, "Could not save workbook", Some(&detail), &["OK"], cx);
                    });
                });
            }
        }
        cx.notify();
        saved
    }

    pub fn export_csv(&mut self, cx: &mut Context<Self>) {
        if self.block_read_only_recovery(cx) { return; }
        self.export_delimited(cx, "csv", csv::export);
    }

    pub fn export_tsv(&mut self, cx: &mut Context<Self>) {
        if self.block_read_only_recovery(cx) { return; }
        self.export_delimited(cx, "tsv", csv::export_tsv);
    }

    pub fn export_json(&mut self, cx: &mut Context<Self>) {
        if self.block_read_only_recovery(cx) { return; }
        self.export_delimited(cx, "json", json::export);
    }

    /// Export workbook to Excel (.xlsx) format
    /// This is a presentation snapshot - not a round-trip format.
    pub fn export_xlsx(&mut self, cx: &mut Context<Self>) {
        self.start_xlsx_export(false, cx);
    }

    /// Export to Excel protected with a password chosen now: sets a password on
    /// a workbook that has none, or replaces the one it was opened with (#184).
    pub fn export_xlsx_with_password(&mut self, cx: &mut Context<Self>) {
        self.start_xlsx_export(true, cx);
    }

    fn start_xlsx_export(&mut self, set_password: bool, cx: &mut Context<Self>) {
        self.pending_xlsx_export_set_password = set_password;
        if self.block_read_only_recovery(cx) { return; }
        self.commit_pending_edit(cx);
        if self.mode.is_editing() { return; }
        let layouts = self.build_export_layouts(cx);
        let review = match crate::xlsx_export::ExportReview::new(self.wb(cx), &layouts) {
            Ok(review) => review,
            Err(error) => { self.status_message = Some(error); cx.notify(); return; }
        };
        if !review.needs_review() {
            self.export_xlsx_reviewed(review, set_password, cx);
            return;
        }
        self.pending_xlsx_export = Some(review);
        self.lua_console.visible = false;
        self.mode = crate::mode::Mode::ExportReport;
        cx.notify();
    }

    pub(crate) fn confirm_xlsx_export(&mut self, cx: &mut Context<Self>) {
        let Some(review) = self.pending_xlsx_export.take() else { return; };
        self.hide_export_report(cx);
        let set_password = std::mem::take(&mut self.pending_xlsx_export_set_password);
        self.export_xlsx_reviewed(review, set_password, cx);
    }

    pub(crate) fn select_xlsx_export_order(&mut self, order: xlsx::ExportOrder, cx: &mut Context<Self>) {
        if let Some(review) = &mut self.pending_xlsx_export { review.select(order); }
        cx.notify();
    }

    fn export_xlsx_reviewed(&mut self, review: crate::xlsx_export::ExportReview, set_password: bool, cx: &mut Context<Self>) {
        self.pending_xlsx_export = None;
        if self.block_read_only_recovery(cx) { return; }
        let directory = self.current_file.as_ref()
            .and_then(|p| p.parent())
            .map(|p| p.to_path_buf())
            .or_else(|| self.import_source_dir.clone())
            .unwrap_or_else(default_save_directory);

        let base_name = self.current_file.as_ref()
            .and_then(|p| p.file_stem())
            .and_then(|n| n.to_str())
            .or_else(|| {
                self.import_filename.as_ref()
                    .and_then(|name| std::path::Path::new(name).file_stem())
                    .and_then(|s| s.to_str())
            })
            .unwrap_or("export");
        let suggested_name = format!("{}.xlsx", base_name);

        let protected_source = self.has_source_xlsx_password();
        let workbook_id = self.workbook.entity_id();
        let window_handle = self.window_handle;
        let future = cx.prompt_for_new_path(&directory, Some(&suggested_name));
        cx.spawn(async move |this, cx| {
            let Ok(Ok(Some(path))) = future.await else { return; };
            let _ = window_handle.update(cx, |_, window, cx| this.update(cx, |this, cx| {
                // A path picker can outlive the document that requested it.
                if this.workbook.entity_id() != workbook_id || this.has_source_xlsx_password() != protected_source {
                    this.status_message = Some("The workbook changed. Export again.".into());
                    cx.notify();
                    return;
                }
                if set_password {
                    this.show_new_excel_password(path, review, window, cx);
                } else if protected_source {
                    this.excel_export_prompt = Some(ExcelExportPrompt { path, review, focused: 0 });
                    this.mode = crate::mode::Mode::ExcelExportPassword;
                    window.focus(&this.focus_handle, cx);
                    cx.notify();
                } else {
                    this.write_reviewed_xlsx(&path, &review, ExcelProtection::Unprotected, cx);
                }
            }));
        })
        .detach();
    }

    pub(crate) fn finish_excel_export_prompt(&mut self, choice: usize, cx: &mut Context<Self>) {
        let Some(prompt) = self.excel_export_prompt.take() else { return; };
        self.mode = crate::mode::Mode::Navigation;
        let protection = match choice {
            0 => ExcelProtection::KeepPassword,
            1 => ExcelProtection::Unprotected,
            2 => {
                let ExcelExportPrompt { path, review, .. } = prompt;
                self.excel_new_password = Some(crate::views::password_dialog::NewExcelPasswordState::new(path, review));
                self.mode = crate::mode::Mode::ExcelNewPassword;
                cx.notify();
                return;
            }
            _ => {
                self.status_message = Some("Export cancelled".into());
                cx.notify();
                return;
            }
        };
        self.write_reviewed_xlsx(&prompt.path, &prompt.review, protection, cx);
    }

    pub(crate) fn write_reviewed_xlsx(
        &mut self,
        path: &Path,
        review: &crate::xlsx_export::ExportReview,
        protection: ExcelProtection,
        cx: &mut Context<Self>,
    ) {
        if self.block_read_only_recovery(cx) { return; }
        let layouts = self.build_export_layouts(cx);
        if let Err(error) = review.check_current(self.wb(cx), &layouts) {
            self.status_message = Some(error);
            cx.notify();
            return;
        }

        let write = || -> Result<xlsx::ExportResult, String> {
            if matches!(protection, ExcelProtection::Unprotected) && !self.has_source_xlsx_password() {
                return xlsx::export_with_order(self.wb(cx), path, Some(&layouts), review.order());
            }
            let start = Instant::now();
            let (bytes, mut report) = xlsx::export_to_buffer_with_order(self.wb(cx), Some(&layouts), review.order())?;
            let bytes = match &protection {
                ExcelProtection::KeepPassword => {
                    let password = self.source_xlsx_password.as_ref().ok_or("The source password is no longer available.")?;
                    visigrid_io::xlsx_crypto::encrypt_ooxml(&bytes, password).map_err(|e| e.to_string())?
                }
                ExcelProtection::NewPassword(password) => {
                    visigrid_io::xlsx_crypto::encrypt_ooxml(&bytes, password).map_err(|e| e.to_string())?
                }
                ExcelProtection::Unprotected => bytes,
            };
            visigrid_print::pdf::save_atomic(path, &bytes).map_err(|e| format!("Failed to save XLSX file: {e}"))?;
            report.export_duration_ms = start.elapsed().as_millis();
            Ok(report)
        };
        match write() {
            Ok(report) => {
                let mut status = format!("Exported to {}", path.display());
                match protection {
                    ExcelProtection::KeepPassword => status.push_str(" (password protected)"),
                    ExcelProtection::NewPassword(password) => {
                        // Later exports from this window offer Keep Password with it.
                        self.source_xlsx_password = Some(password);
                        status.push_str(" (password protected with the new password)");
                    }
                    ExcelProtection::Unprotected => {}
                }
                if let Some(warning) = report.warning_summary() {
                    status.push_str(&format!(" ({})", warning));
                }
                self.status_message = Some(status);
                if report.has_warnings() {
                    self.export_filename = Some(path.file_name().and_then(|n| n.to_str()).unwrap_or("file.xlsx").to_string());
                    self.export_result = Some(report);
                    self.show_export_report(cx);
                } else {
                    self.export_result = None;
                    self.export_filename = None;
                }
            }
            Err(error) => {
                self.status_message = Some(format!("Export failed: {error}"));
                self.export_result = None;
                self.export_filename = None;
            }
        }
        cx.notify();
    }

    /// Export history as a deterministic Lua provenance script.
    /// Phase 9A: allows history to be replayed, audited, or shared.
    pub fn export_provenance(&mut self, cx: &mut Context<Self>) {
        if self.block_read_only_recovery(cx) { return; }
        use crate::provenance::{export_script, ExportOptions};

        let directory = self.current_file.as_ref()
            .and_then(|p| p.parent())
            .map(|p| p.to_path_buf())
            .unwrap_or_else(default_save_directory);

        let base_name = self.current_file.as_ref()
            .and_then(|p| p.file_stem())
            .and_then(|n| n.to_str())
            .unwrap_or("history");
        let suggested_name = format!("{}_provenance.lua", base_name);

        // Capture data needed for export
        let entries: Vec<_> = self.history.canonical_entries().to_vec();
        let fingerprint = self.history.fingerprint();
        let workbook_name = self.current_file.as_ref()
            .and_then(|p| p.file_name())
            .and_then(|n| n.to_str())
            .map(|s| s.to_string());

        let warn_unencrypted = self.has_source_xlsx_password();
        let window_handle = self.window_handle;
        let future = cx.prompt_for_new_path(&directory, Some(&suggested_name));
        cx.spawn(async move |this, cx| {
            if let Ok(Ok(Some(path))) = future.await {
                if warn_unencrypted {
                    let prompt_rx = window_handle
                        .update(cx, |_, window, cx| {
                            window.prompt(
                                PromptLevel::Warning,
                                "Export unencrypted copy?",
                                Some("This workbook was opened from a password-protected Excel file. Exporting will write an unencrypted copy to disk."),
                                &["Export Unencrypted", "Cancel"],
                                cx,
                            )
                        })
                        .ok();
                    let confirmed = match prompt_rx {
                        Some(rx) => matches!(rx.await, Ok(0)),
                        None => false,
                    };
                    if !confirmed {
                        let _ = this.update(cx, |this, cx| {
                            this.status_message = Some("Export cancelled".to_string());
                            cx.notify();
                        });
                        return;
                    }
                }
                let _ = this.update(cx, |this, cx| {
                    let options = ExportOptions {
                        include_header: true,
                        include_fingerprint: true,
                        sheet_filter: None, // Export all sheets
                    };

                    let script = export_script(
                        &entries,
                        fingerprint,
                        workbook_name.as_deref(),
                        &options,
                    );

                    match std::fs::write(&path, &script) {
                        Ok(()) => {
                            let action_count = entries.len();
                            this.status_message = Some(format!(
                                "Exported {} actions to {}",
                                action_count,
                                path.display()
                            ));
                        }
                        Err(e) => {
                            this.status_message = Some(format!("Export failed: {}", e));
                        }
                    }
                    cx.notify();
                });
            }
        })
        .detach();
    }

    /// Build ExportLayout for each sheet (column widths, row heights)
    fn build_export_layouts(&self, cx: &App) -> Vec<xlsx::ExportLayout> {
        let mut layouts = Vec::new();
        let wb = self.wb(cx);

        for sheet_idx in 0..wb.sheet_count() {
            let mut layout = xlsx::ExportLayout::default();

            // Get the sheet's ID for per-sheet storage lookup
            if let Some(sheet) = wb.sheets().get(sheet_idx) {
                let sheet_id = sheet.id;

                // Copy column widths for this specific sheet
                if let Some(sheet_widths) = self.col_widths.get(&sheet_id) {
                    for (col, width) in sheet_widths {
                        layout.col_widths.insert(*col, *width);
                    }
                }

                // Copy row heights for this specific sheet
                if let Some(sheet_heights) = self.row_heights.get(&sheet_id) {
                    for (row, height) in sheet_heights {
                        layout.row_heights.insert(*row, *height);
                    }
                }
            }

            if let Some(sheet) = wb.sheet(sheet_idx) {
                let (rows, cols) = if sheet_idx == wb.active_sheet_index() {
                    (self.view_state.frozen_rows, self.view_state.frozen_cols)
                } else { sheet.frozen_panes };
                layout.frozen_rows = rows;
                layout.frozen_cols = cols;
            }

            // AutoFilter state (only on active sheet — per-sheet filter persistence not yet implemented)
            if sheet_idx == wb.active_sheet_index() && !self.table_view_installed && self.filter_state.is_enabled() {
                layout.autofilter_range = self.filter_state.filter_range;

                let mask = self.row_view.visible_mask();
                for (data_row, &visible) in mask.iter().enumerate() {
                    if !visible {
                        layout.hidden_rows.push(data_row);
                    }
                }
            }

            layouts.push(layout);
        }

        layouts
    }

    fn export_delimited<F>(&mut self, cx: &mut Context<Self>, ext: &'static str, export_fn: F)
    where
        F: Fn(&visigrid_engine::sheet::Sheet, &std::path::Path) -> Result<(), String> + Send + 'static,
    {
        // Commit any pending edit so it's included in the export
        self.commit_pending_edit(cx);
        if self.mode.is_editing() { return; }

        let directory = self.current_file.as_ref()
            .and_then(|p| p.parent())
            .map(|p| p.to_path_buf())
            .unwrap_or_else(default_save_directory);

        let base_name = self.current_file.as_ref()
            .and_then(|p| p.file_stem())
            .and_then(|n| n.to_str())
            .unwrap_or("export");
        let suggested_name = format!("{}.{}", base_name, ext);

        let warn_unencrypted = self.has_source_xlsx_password();
        let window_handle = self.window_handle;
        let future = cx.prompt_for_new_path(&directory, Some(&suggested_name));
        cx.spawn(async move |this, cx| {
            if let Ok(Ok(Some(path))) = future.await {
                if warn_unencrypted {
                    let prompt_rx = window_handle
                        .update(cx, |_, window, cx| {
                            window.prompt(
                                PromptLevel::Warning,
                                "Export unencrypted copy?",
                                Some("This workbook was opened from a password-protected Excel file. Exporting will write an unencrypted copy to disk."),
                                &["Export Unencrypted", "Cancel"],
                                cx,
                            )
                        })
                        .ok();
                    let confirmed = match prompt_rx {
                        Some(rx) => matches!(rx.await, Ok(0)),
                        None => false,
                    };
                    if !confirmed {
                        let _ = this.update(cx, |this, cx| {
                            this.status_message = Some("Export cancelled".to_string());
                            cx.notify();
                        });
                        return;
                    }
                }
                let _ = this.update(cx, |this, cx| {
                    if this.block_read_only_recovery(cx) { return; }
                    if let Some(refusal) = this.csv_overwrite_refusal(&path) {
                        this.status_message = Some(refusal);
                        cx.notify();
                        return;
                    }
                    match export_fn(this.sheet(cx), &path) {
                        Ok(()) => {
                            let note = if this.sheet(cx).tables().is_empty() { "" } else { " · values only; save .sheet to preserve Tables" };
                            this.status_message = Some(format!("Exported: {}{}", path.display(), note));
                        }
                        Err(e) => {
                            this.status_message = Some(format!("Error exporting: {}", e));
                        }
                    }
                    cx.notify();
                });
            }
        })
        .detach();
    }

    /// Add a file to the recent files list
    /// Moves to front if already present, limits to 10 entries
    pub fn add_recent_file(&mut self, path: &PathBuf) {
        const MAX_RECENT: usize = 10;

        // Remove if already present (we'll add to front)
        self.recent_files.retain(|p| p != path);

        // Add to front
        self.recent_files.insert(0, path.clone());

        // Limit size
        self.recent_files.truncate(MAX_RECENT);
    }

    /// Per-sheet presentation state in the visigrid-json layout form, so a
    /// cloud upload is `export_workbook` rather than the SQLite file on disk.
    pub(crate) fn build_json_sheet_layouts(&self, cx: &App) -> Vec<json::SheetLayout> {
        self.wb(cx)
            .sheets()
            .iter()
            .map(|sheet| {
                let mut layout = json::SheetLayout::default();
                if let Some(widths) = self.col_widths.get(&sheet.id) {
                    layout.col_widths = widths.iter().map(|(&k, &v)| (k, v)).collect();
                }
                if let Some(heights) = self.row_heights.get(&sheet.id) {
                    layout.row_heights = heights.iter().map(|(&k, &v)| (k, v)).collect();
                }
                if let Some(rows) = self.hidden_rows.get(&sheet.id) {
                    layout.hidden_rows = rows.iter().copied().collect();
                }
                if let Some(cols) = self.hidden_cols.get(&sheet.id) {
                    layout.hidden_cols = cols.iter().copied().collect();
                }
                layout
            })
            .collect()
    }

    /// Build a SheetLayout from the app's col_widths/row_heights (SheetId-keyed)
    /// mapped to sheet_idx for database storage.
    fn build_sheet_layout(&self, cx: &App) -> native::SheetLayout {
        let mut layout = native::SheetLayout {
            col_widths: HashMap::new(),
            row_heights: HashMap::new(),
            hidden_rows: HashMap::new(),
            hidden_cols: HashMap::new(),
        };

        let sheets = self.wb(cx).sheets();
        for (idx, sheet) in sheets.iter().enumerate() {
            if let Some(widths) = self.col_widths.get(&sheet.id) {
                if !widths.is_empty() {
                    layout.col_widths.insert(idx, widths.clone());
                }
            }
            if let Some(heights) = self.row_heights.get(&sheet.id) {
                if !heights.is_empty() {
                    layout.row_heights.insert(idx, heights.clone());
                }
            }
            if let Some(rows) = self.hidden_rows.get(&sheet.id) {
                if !rows.is_empty() {
                    layout.hidden_rows.insert(idx, rows.iter().copied().collect());
                }
            }
            if let Some(cols) = self.hidden_cols.get(&sheet.id) {
                if !cols.is_empty() {
                    layout.hidden_cols.insert(idx, cols.iter().copied().collect());
                }
            }
        }

        layout
    }

    /// Apply a loaded SheetLayout (sheet_idx-keyed) to the app's col_widths/row_heights
    /// by mapping sheet_idx back to SheetId.
    fn apply_sheet_layout(&mut self, layout: native::SheetLayout, cx: &App) {
        // Collect sheet IDs first to avoid borrow conflict
        let sheet_ids: Vec<(usize, visigrid_engine::sheet::SheetId)> = self.wb(cx).sheets()
            .iter().enumerate().map(|(i, s)| (i, s.id)).collect();

        self.col_widths.clear();
        self.row_heights.clear();
        self.hidden_rows.clear();
        self.hidden_cols.clear();

        for (idx, sheet_id) in sheet_ids {
            if let Some(widths) = layout.col_widths.get(&idx) {
                if !widths.is_empty() {
                    self.col_widths.insert(sheet_id, widths.clone());
                }
            }
            if let Some(heights) = layout.row_heights.get(&idx) {
                if !heights.is_empty() {
                    self.row_heights.insert(sheet_id, heights.clone());
                }
            }
            if let Some(rows) = layout.hidden_rows.get(&idx) {
                if !rows.is_empty() {
                    self.hidden_rows.insert(sheet_id, rows.iter().copied().collect());
                }
            }
            if let Some(cols) = layout.hidden_cols.get(&idx) {
                if !cols.is_empty() {
                    self.hidden_cols.insert(sheet_id, cols.iter().copied().collect());
                }
            }
        }
    }
}

#[cfg(test)]
mod row_roundtrip_tests {
    use crate::app::Spreadsheet;
    use gpui::BorrowAppContext;

    #[gpui::test]
    fn insert_save_reopen_keeps_only_the_shifted_hidden_row(cx: &mut gpui::TestAppContext) {
        cx.update(|cx| {
            crate::settings::init_settings_store(cx);
            crate::load_embedded_fonts(cx);
            cx.set_global(crate::session::SessionManager::new());
            cx.set_global(crate::window_registry::WindowRegistry::new());
        });
        let view = cx.add_window(Spreadsheet::new);
        let dir = tempfile::tempdir().unwrap();
        let path = dir.path().join("hidden-insert.sheet");
        view.update(cx, |app, _, cx| {
            app.session_window_id = cx.update_global::<crate::session::SessionManager, _>(|mgr, _| mgr.next_window_id());
            let id = app.wb(cx).active_sheet_id();
            app.workbook.update(cx, |wb, _| {
                wb.active_sheet_mut().set_manual_hidden_rows([5].into()).unwrap();
                wb.set_cell_value_tracked(0, 5, 0, "hidden record");
            });
            app.hidden_rows.insert(id, [5].into());
            app.insert_rows(1, 1, cx);
            assert_eq!(app.wb(cx).active_sheet().manual_hidden_rows(), [6].into());
            assert!(app.save_to_path(&path, cx), "{:?}", app.status_message);
            // Exercise the synchronous native-open path used by the desktop.
            app.load_file(&path, cx);
            assert_eq!(app.wb(cx).active_sheet().manual_hidden_rows(), [6].into());
            assert_eq!(app.hidden_rows.get(&app.wb(cx).active_sheet_id()), Some(&[6].into()));
            assert_eq!(app.wb(cx).active_sheet().get_raw(6, 0), "hidden record");
        }).unwrap();
    }
}

#[cfg(test)]
mod limited_grid_roundtrip_tests {
    use crate::{app::Spreadsheet, settings::Setting};
    use gpui::BorrowAppContext;

    #[gpui::test]
    fn limited_grid_first_save_and_reopen_restore_sidecar(cx: &mut gpui::TestAppContext) {
        cx.update(|cx| {
            crate::settings::init_settings_store(cx);
            crate::load_embedded_fonts(cx);
            cx.set_global(crate::session::SessionManager::new());
            cx.set_global(crate::window_registry::WindowRegistry::new());
        });
        let view = cx.add_window(Spreadsheet::new);
        let dir = tempfile::tempdir().unwrap();
        let path = dir.path().join("limited.sheet");
        view.update(cx, |app, _, cx| {
            app.session_window_id = cx.update_global::<crate::session::SessionManager, _>(|mgr, _| mgr.next_window_id());
            app.doc_settings.display.limited_grid = Setting::Value(true);
            app.set_cell_value(6, 2, "saved", cx);
            app.grow_grid(5, 2, cx);
            assert!(app.current_file.is_none());
            assert!(app.save_to_path(&path, cx), "{:?}", app.status_message);
            app.doc_settings = Default::default();
            app.load_file(&path, cx);
            app.sync_limited_grid(cx);
            assert!(app.limited_grid_enabled(cx));
            assert_eq!((app.grid_rows(), app.grid_cols()), (25, 13));
            assert_eq!(app.sheet(cx).get_raw(6, 2), "saved");
            app.toggle_limited_grid(cx);
            app.load_file(&path, cx);
            app.sync_limited_grid(cx);
            assert!(!app.limited_grid_enabled(cx));
            assert_eq!((app.grid_rows(), app.grid_cols()), (crate::app::NUM_ROWS, crate::app::NUM_COLS));
            assert_eq!(app.sheet(cx).get_raw(6, 2), "saved");
        }).unwrap();
    }
}

#[cfg(test)]
mod excel_protection_tests {
    use super::{ExcelProtection, Spreadsheet};
    use std::path::{Path, PathBuf};
    use visigrid_io::xlsx;
    use crate::xlsx_export::ExportReview;
    use gpui::{BorrowAppContext, TestAppContext, WindowHandle};
    use visigrid_io::xlsx_crypto::{decrypt_ooxml, is_encrypted_ooxml, CryptoError, Zeroizing};

    fn setup(cx: &mut TestAppContext) -> WindowHandle<Spreadsheet> {
        cx.update(|cx| {
            crate::settings::init_settings_store(cx);
            crate::load_embedded_fonts(cx);
            crate::keybindings::register(cx, crate::settings::ModifierStyle::Platform);
            cx.set_global(crate::session::SessionManager::new());
            cx.set_global(crate::window_registry::WindowRegistry::new());
        });
        let view = cx.add_window(Spreadsheet::new);
        view.update(cx, |app, _, cx| {
            app.session_window_id = cx.update_global::<crate::session::SessionManager, _>(|mgr, _| mgr.next_window_id());
        }).unwrap();
        view
    }

    fn fixture() -> PathBuf {
        Path::new(env!("CARGO_MANIFEST_DIR")).join("../crates/io/tests/fixtures/encrypted_msoffcrypto_agile.xlsx")
    }

    fn enter_password(view: WindowHandle<Spreadsheet>, cx: &mut TestAppContext, password: &str) {
        view.update(cx, |app, _, cx| {
            assert!(app.password_prompt.is_some());
            for c in password.chars() {
                app.password_prompt_insert_char(c, cx);
            }
            app.confirm_password_prompt(cx);
        }).unwrap();
        cx.run_until_parked();
    }

    fn open_protected(view: WindowHandle<Spreadsheet>, cx: &mut TestAppContext) {
        view.update(cx, |app, _, cx| app.load_file(&fixture(), cx)).unwrap();
        cx.run_until_parked();
        enter_password(view, cx, "hunter2");
        view.update(cx, |app, _, _| assert!(app.has_source_xlsx_password())).unwrap();
    }

    fn export(view: WindowHandle<Spreadsheet>, cx: &mut TestAppContext, path: &Path, keys: Option<&str>) {
        view.update(cx, |app, _, cx| app.export_xlsx(cx)).unwrap();
        assert!(cx.did_prompt_for_new_path());
        cx.simulate_new_path_selection(|_| Some(path.to_owned()));
        cx.run_until_parked();
        view.update(cx, |app, _, _| {
            assert_eq!(app.excel_export_prompt.is_some(), keys.is_some());
        }).unwrap();
        if let Some(keys) = keys {
            cx.simulate_keystrokes(view.into(), keys);
            cx.run_until_parked();
        }
    }

    #[gpui::test]
    fn opened_excel_exports_with_its_password_and_current_edits(cx: &mut TestAppContext) {
        let view = setup(cx);
        open_protected(view, cx);
        view.update(cx, |app, window, cx| {
            app.set_cell_value(9, 2, "edited after opening", cx);
            let snapshot = app.snapshot(window, cx);
            assert!(snapshot.file.is_none());
            assert!(snapshot.sheets.is_empty());
            let json = serde_json::to_string(&snapshot).unwrap();
            assert!(!json.contains("hunter2"));
            assert!(!json.contains("encrypted_msoffcrypto"));
        }).unwrap();
        let dir = tempfile::tempdir().unwrap();
        let path = dir.path().join("export.xlsx");
        export(view, cx, &path, Some("enter"));
        let bytes = std::fs::read(&path).unwrap();
        assert!(is_encrypted_ooxml(&bytes));
        assert_eq!(decrypt_ooxml(&bytes, "wrong").unwrap_err(), CryptoError::IncorrectPassword);
        let clear = decrypt_ooxml(&bytes, "hunter2").unwrap();
        let (reopened, _) = xlsx::import_bytes_with_options_typed(&clear, None, &Default::default()).unwrap();
        view.update(cx, |app, _, cx| {
            assert_eq!(app.status_message.as_deref(), Some(format!("Exported to {} (password protected)", path.display()).as_str()));
            let original = app.wb(cx);
            assert_eq!(reopened.sheet_count(), original.sheet_count());
            for (sheet, copy) in original.sheets().iter().zip(reopened.sheets()) {
                assert_eq!(copy.name, sheet.name);
                let values = |sheet: &visigrid_engine::sheet::Sheet| {
                    sheet.cells_iter().map(|((r,c), _)| ((r,c), sheet.get_display(r,c)))
                        .collect::<std::collections::BTreeMap<_,_>>()
                };
                assert_eq!(values(sheet), values(copy));
            }
            assert_eq!(reopened.active_sheet().get_raw(9, 2), "edited after opening");
        }).unwrap();
        export(view, cx, &path, Some("escape"));
        assert_eq!(std::fs::read(&path).unwrap(), bytes);
        export(view, cx, &path, Some("tab enter"));
        assert!(std::fs::read(&path).unwrap().starts_with(b"PK\x03\x04"));
        view.update(cx, |app, _, _| assert!(app.has_source_xlsx_password())).unwrap();
    }

    #[gpui::test]
    fn save_and_replacement_load_forget_the_excel_password(cx: &mut TestAppContext) {
        let view = setup(cx);
        open_protected(view, cx);
        let dir = tempfile::tempdir().unwrap();
        let sheet = dir.path().join("saved.sheet");
        let export_path = dir.path().join("plain.xlsx");
        view.update(cx, |app, _, cx| app.save(cx)).unwrap();
        cx.simulate_new_path_selection(|_| Some(sheet.clone()));
        cx.run_until_parked();
        assert!(cx.pending_prompt().unwrap().1.contains("File > Export to Excel"));
        cx.simulate_prompt_answer("Save Unencrypted");
        cx.run_until_parked();
        assert!(sheet.is_file());
        export(view, cx, &export_path, None);
        assert!(std::fs::read(&export_path).unwrap().starts_with(b"PK\x03\x04"));

        // Exercise the second import path (reimport with calculation options).
        view.update(cx, |app, _, cx| {
            app.start_excel_import_with_options(&fixture(), Default::default(), 0, cx);
        }).unwrap();
        cx.run_until_parked();
        enter_password(view, cx, "hunter2");
        view.update(cx, |app, _, cx| {
            assert!(app.has_source_xlsx_password());
            app.load_file(&sheet, cx);
            assert!(!app.has_source_xlsx_password());
        }).unwrap();
        export(view, cx, &export_path, None);
        assert!(std::fs::read(export_path).unwrap().starts_with(b"PK\x03\x04"));
    }

    #[gpui::test]
    fn wrong_and_cancelled_passwords_are_discarded(cx: &mut TestAppContext) {
        let view = setup(cx);
        view.update(cx, |app, _, cx| app.load_file(&fixture(), cx)).unwrap();
        cx.run_until_parked();
        enter_password(view, cx, "incorrect trial");
        view.update(cx, |app, _, cx| {
            let retry = app.password_prompt.as_ref().unwrap();
            assert!(retry.error.is_some());
            assert!(retry.input.is_empty() && retry.options.password.is_none());
            assert!(!app.has_source_xlsx_password());
            app.password_prompt_insert_char('x', cx);
            app.cancel_password_prompt(cx);
            assert!(app.password_prompt.is_none() && !app.has_source_xlsx_password());
        }).unwrap();
    }

    #[gpui::test]
    fn ordinary_excel_export_uses_the_existing_writer_and_no_password_prompt(cx: &mut TestAppContext) {
        let view = setup(cx);
        let dir = tempfile::tempdir().unwrap();
        let path = dir.path().join("ordinary.xlsx");
        let expected_path = dir.path().join("reference.xlsx");
        view.update(cx, |app, _, cx| {
            app.set_cell_value(0, 0, "ordinary workbook", cx);
            app.set_cell_value(1, 0, "=1+2", cx);
            app.set_col_width(0, 180.0);
            let layouts = app.build_export_layouts(cx);
            xlsx::export_with_order(app.wb(cx), &expected_path, Some(&layouts), xlsx::ExportOrder::Sorted).unwrap();
        }).unwrap();
        export(view, cx, &path, None);
        // Excel ZIPs carry the creation time. Compare their workbook and layout instead.
        let (actual, info) = xlsx::import_with_options_typed(&path, &Default::default()).unwrap();
        let (expected, old_info) = xlsx::import_with_options_typed(&expected_path, &Default::default()).unwrap();
        assert!(!info.was_encrypted);
        assert_eq!(actual.active_sheet().name, expected.active_sheet().name);
        assert_eq!(actual.active_sheet().get_raw(0, 0), expected.active_sheet().get_raw(0, 0));
        assert_eq!(actual.active_sheet().get_raw(1, 0), expected.active_sheet().get_raw(1, 0));
        assert_eq!(info.imported_layouts[0].col_widths, old_info.imported_layouts[0].col_widths);
    }

    /// Export to Excel with Password up to the new-password dialog.
    fn export_with_new_password(view: WindowHandle<Spreadsheet>, cx: &mut TestAppContext, path: &Path) {
        view.update(cx, |app, _, cx| app.export_xlsx_with_password(cx)).unwrap();
        assert!(cx.did_prompt_for_new_path());
        cx.simulate_new_path_selection(|_| Some(path.to_owned()));
        cx.run_until_parked();
        view.update(cx, |app, _, _| {
            assert!(app.excel_new_password.is_some());
            assert_eq!(app.mode, crate::mode::Mode::ExcelNewPassword);
        }).unwrap();
    }

    /// Type into the dialog's fields through the key handler.
    fn type_new_password(view: WindowHandle<Spreadsheet>, cx: &mut TestAppContext, password: &str, confirm: &str) {
        let spaced = |text: &str| text.chars().map(|c| c.to_string()).collect::<Vec<_>>().join(" ");
        cx.simulate_keystrokes(view.into(), &spaced(password));
        cx.simulate_keystrokes(view.into(), "tab");
        cx.simulate_keystrokes(view.into(), &spaced(confirm));
        cx.run_until_parked();
    }

    #[gpui::test]
    fn export_with_password_protects_an_unprotected_workbook(cx: &mut TestAppContext) {
        let view = setup(cx);
        view.update(cx, |app, _, cx| app.set_cell_value(0, 0, "payroll", cx)).unwrap();
        let dir = tempfile::tempdir().unwrap();
        let path = dir.path().join("protected.xlsx");
        export_with_new_password(view, cx, &path);
        type_new_password(view, cx, "s3cret", "s3cret");
        view.update(cx, |app, _, _| {
            let state = app.excel_new_password.as_ref().unwrap();
            assert_eq!(state.password.as_str(), "s3cret");
            assert_eq!(state.confirm.as_str(), "s3cret");
            // Typing went to the dialog, not the cell.
            assert!(app.mode == crate::mode::Mode::ExcelNewPassword);
        }).unwrap();
        cx.simulate_keystrokes(view.into(), "enter");
        cx.run_until_parked();

        let bytes = std::fs::read(&path).unwrap();
        assert!(is_encrypted_ooxml(&bytes));
        let clear = decrypt_ooxml(&bytes, "s3cret").unwrap();
        let (reopened, _) = xlsx::import_bytes_with_options_typed(&clear, None, &Default::default()).unwrap();
        assert_eq!(reopened.active_sheet().get_raw(0, 0), "payroll");
        view.update(cx, |app, _, cx| {
            assert!(app.excel_new_password.is_none());
            assert_eq!(app.mode, crate::mode::Mode::Navigation);
            assert_eq!(app.wb(cx).active_sheet().get_raw(0, 0), "payroll");
            assert!(app.status_message.as_ref().unwrap().contains("password protected with the new password"));
            // The window now treats the workbook as protected with it.
            assert_eq!(app.source_xlsx_password.as_ref().unwrap().as_str(), "s3cret");
        }).unwrap();

        // The next plain Export to Excel offers Keep Password with the new one.
        let again = dir.path().join("again.xlsx");
        export(view, cx, &again, Some("enter"));
        assert!(decrypt_ooxml(&std::fs::read(&again).unwrap(), "s3cret").is_ok());
    }

    #[gpui::test]
    fn change_password_replaces_the_password_a_workbook_was_opened_with(cx: &mut TestAppContext) {
        let view = setup(cx);
        open_protected(view, cx);
        let dir = tempfile::tempdir().unwrap();
        let path = dir.path().join("changed.xlsx");
        // Keep Password, Export Unprotected, Change Password..., Cancel
        export(view, cx, &path, Some("tab tab enter"));
        view.update(cx, |app, _, _| assert!(app.excel_new_password.is_some())).unwrap();
        type_new_password(view, cx, "n3w", "n3w");
        cx.simulate_keystrokes(view.into(), "enter");
        cx.run_until_parked();
        let bytes = std::fs::read(&path).unwrap();
        assert_eq!(decrypt_ooxml(&bytes, "hunter2").unwrap_err(), CryptoError::IncorrectPassword);
        assert!(decrypt_ooxml(&bytes, "n3w").is_ok());
        view.update(cx, |app, _, _| {
            assert_eq!(app.source_xlsx_password.as_ref().unwrap().as_str(), "n3w");
        }).unwrap();
    }

    #[gpui::test]
    fn new_password_dialog_rejects_bad_input_and_cancels_cleanly(cx: &mut TestAppContext) {
        let view = setup(cx);
        let dir = tempfile::tempdir().unwrap();
        let path = dir.path().join("never.xlsx");

        export_with_new_password(view, cx, &path);
        // Empty password
        cx.simulate_keystrokes(view.into(), "enter");
        view.update(cx, |app, _, _| {
            let state = app.excel_new_password.as_ref().unwrap();
            assert_eq!(state.error.as_deref(), Some("Enter a password."));
            assert!(!state.confirm_focused);
        }).unwrap();
        // Mismatch: the confirmation is cleared and focused for retyping
        type_new_password(view, cx, "abc", "abd");
        cx.simulate_keystrokes(view.into(), "enter");
        view.update(cx, |app, _, _| {
            let state = app.excel_new_password.as_ref().unwrap();
            assert_eq!(state.error.as_deref(), Some("The two passwords don't match."));
            assert!(state.confirm.is_empty() && state.confirm_focused);
            assert_eq!(state.password.as_str(), "abc");
        }).unwrap();
        // Over Excel's 255 UTF-16 unit limit
        view.update(cx, |app, _, cx| {
            let long = "x".repeat(256);
            let state = app.excel_new_password.as_mut().unwrap();
            state.password = Zeroizing::new(long.clone());
            state.confirm = Zeroizing::new(long);
            app.confirm_new_excel_password(cx);
            assert_eq!(app.excel_new_password.as_ref().unwrap().error.as_deref(), Some("Use 255 characters or fewer."));
        }).unwrap();
        // Escape cancels without writing or remembering anything
        cx.simulate_keystrokes(view.into(), "escape");
        cx.run_until_parked();
        view.update(cx, |app, _, _| {
            assert!(app.excel_new_password.is_none());
            assert_eq!(app.mode, crate::mode::Mode::Navigation);
            assert!(!app.has_source_xlsx_password());
            assert_eq!(app.status_message.as_deref(), Some("Export cancelled"));
        }).unwrap();
        assert!(!path.exists());
    }

    #[gpui::test]
    fn failed_excel_encryption_preserves_destination(cx: &mut TestAppContext) {
        let view = setup(cx);
        let dir = tempfile::tempdir().unwrap();
        let path = dir.path().join("existing.xlsx");
        std::fs::write(&path, b"existing destination").unwrap();
        view.update(cx, |app, _, cx| {
            // Reader accepts passwords longer than the writer's 255 UTF-16 unit limit.
            app.source_xlsx_password = Some(Zeroizing::new("x".repeat(256)));
            let review = ExportReview::new(app.wb(cx), &app.build_export_layouts(cx)).unwrap();
            app.write_reviewed_xlsx(&path, &review, ExcelProtection::KeepPassword, cx);
            assert!(app.status_message.as_ref().unwrap().contains("Export failed"));
            assert!(app.has_source_xlsx_password());
        }).unwrap();
        assert_eq!(std::fs::read(&path).unwrap(), b"existing destination");
        assert_eq!(std::fs::read_dir(dir.path()).unwrap().count(), 1);
    }
}
