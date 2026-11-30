use gpui::*;
use crate::app::Spreadsheet;
use crate::actions::*;
use crate::mode::InspectorTab;
use crate::formatting::BorderApplyMode;
use crate::search::MenuCategory;

pub(crate) fn bind(
    el: Div,
    cx: &mut Context<Spreadsheet>,
) -> Div {
    el
        // File actions
        // Note: NewWindow (Ctrl+N) is handled at App level in main.rs
        // NewInPlace replaces current workbook (dangerous, not bound by default)
        .on_action(cx.listener(|this, _: &NewInPlace, window, cx| {
            this.new_in_place(cx);
            this.update_title_if_needed(window, cx);
        }))
        .on_action(cx.listener(|this, _: &OpenFile, _, cx| {
            this.open_file(cx);
        }))
        .on_action(cx.listener(|this, _: &Save, _, cx| {
            this.save(cx);
        }))
        .on_action(cx.listener(|this, _: &SaveAs, _, cx| {
            this.save_as(cx);
        }))
        .on_action(cx.listener(|this, _: &ExportCsv, _, cx| {
            this.export_csv(cx);
        }))
        .on_action(cx.listener(|this, _: &ExportTsv, _, cx| {
            this.export_tsv(cx);
        }))
        .on_action(cx.listener(|this, _: &ExportJson, _, cx| {
            this.export_json(cx);
        }))
        .on_action(cx.listener(|this, _: &PrintPreview, window, cx| {
            if this.guard_terminal_focus(window, cx, "PrintPreview") { return; }
            this.print_action(cx);
        }))
        .on_action(cx.listener(|this, _: &ExportPdf, _, cx| {
            this.show_pdf_export(cx);
        }))
        .on_action(cx.listener(|this, _: &ExportXlsx, _, cx| {
            this.export_xlsx(cx);
        }))
        .on_action(cx.listener(|this, _: &ExportXlsxWithPassword, _, cx| {
            this.export_xlsx_with_password(cx);
        }))
        .on_action(cx.listener(|this, _: &ExportProvenance, _, cx| {
            this.export_provenance(cx);
        }))
        // Hub sync actions
        .on_action(cx.listener(|this, _: &HubCheckStatus, _, cx| {
            this.hub_check_status(cx);
        }))
        .on_action(cx.listener(|this, _: &HubPull, _, cx| {
            this.hub_pull(cx);
        }))
        .on_action(cx.listener(|this, _: &HubOpenRemoteAsCopy, _, cx| {
            this.hub_open_remote_as_copy(cx);
        }))
        .on_action(cx.listener(|this, _: &HubUnlink, _, cx| {
            this.hub_unlink(cx);
        }))
        .on_action(cx.listener(|this, _: &HubDiagnostics, _, cx| {
            this.hub_diagnostics(cx);
        }))
        .on_action(cx.listener(|this, _: &HubSignIn, _, cx| {
            this.hub_sign_in(cx);
        }))
        .on_action(cx.listener(|this, _: &HubSignOut, _, cx| {
            this.hub_sign_out(cx);
        }))
        .on_action(cx.listener(|this, _: &HubLink, _, cx| {
            this.hub_show_link_dialog(cx);
        }))
        .on_action(cx.listener(|this, _: &HubPublish, _, cx| {
            this.hub_publish(cx);
        }))
        // Data operations (sort/filter)
        .on_action(cx.listener(|this, _: &SortAscending, window, cx| {
            this.sort_by_current_column(visigrid_engine::filter::SortDirection::Ascending, cx);
            this.update_title_if_needed(window, cx);
        }))
        .on_action(cx.listener(|this, _: &SortDescending, window, cx| {
            this.sort_by_current_column(visigrid_engine::filter::SortDirection::Descending, cx);
            this.update_title_if_needed(window, cx);
        }))
        .on_action(cx.listener(|this, _: &ToggleAutoFilter, _, cx| {
            this.toggle_auto_filter(cx);
        }))
        .on_action(cx.listener(|this, _: &ClearSort, window, cx| {
            this.clear_sort(cx);
            this.update_title_if_needed(window, cx);
        }))
        // Diff results
        .on_action(cx.listener(|this, _: &OpenDiffResults, window, cx| {
            this.open_diff_results(window, cx);
        }))
        // Data validation
        .on_action(cx.listener(|this, _: &ShowDataValidation, _, cx| {
            // TODO: Show data validation dialog
            this.status_message = Some("Data validation dialog not yet implemented".to_string());
            cx.notify();
        }))
        // Insert Formula with AI (Ctrl+Shift+A)
        .on_action(cx.listener(|this, _: &InsertFormula, _, cx| {
            this.show_ask_ai(cx);
        }))
        // Analyze with AI (no longer bound to Ctrl+Shift+E — accessible via command palette)
        .on_action(cx.listener(|this, _: &Analyze, _, cx| {
            this.show_analyze(cx);
        }))
        .on_action(cx.listener(|this, _: &OpenValidationDropdown, _, cx| {
            let (row, col) = this.view_state.active_cell();
            if let Some(id) = this.table_header_button(this.row_view.view_to_data(row), col, cx) {
                let rect = this.cell_rect(row, col);
                let origin = this.grid_layout.grid_body_origin;
                this.open_table_filter(id, col, (origin.0 + rect.x, origin.1 + rect.y + rect.height), cx);
            } else {
                this.open_validation_dropdown(cx);
            }
        }))
        .on_action(cx.listener(|this, _: &AutoSum, _, cx| {
            this.autosum(cx);
        }))
        .on_action(cx.listener(|this, _: &TrimWhitespace, _, cx| {
            this.trim_whitespace(cx);
        }))
        .on_action(cx.listener(|this, _: &TransformUppercase, _, cx| {
            this.apply_transform_pro(crate::transforms::TransformOp::Uppercase, cx);
        }))
        .on_action(cx.listener(|this, _: &TransformLowercase, _, cx| {
            this.apply_transform_pro(crate::transforms::TransformOp::Lowercase, cx);
        }))
        .on_action(cx.listener(|this, _: &TransformTitleCase, _, cx| {
            this.apply_transform_pro(crate::transforms::TransformOp::TitleCase, cx);
        }))
        .on_action(cx.listener(|this, _: &TransformSentenceCase, _, cx| {
            this.apply_transform_pro(crate::transforms::TransformOp::SentenceCase, cx);
        }))
        .on_action(cx.listener(|this, _: &ToggleFormulaView, _, cx| {
            this.toggle_show_formulas(cx);
        }))
        .on_action(cx.listener(|this, _: &ToggleLimitedGrid, _, cx| { this.toggle_limited_grid(cx); }))
        .on_action(cx.listener(|this, _: &ShrinkGridToData, _, cx| { this.shrink_grid_to_data(cx); }))
        .on_action(cx.listener(|this, _: &ToggleGridlines, _, cx| {
            this.toggle_gridlines(cx);
        }))
        .on_action(cx.listener(|this, _: &ToggleShowZeros, _, cx| {
            this.toggle_show_zeros(cx);
        }))
        .on_action(cx.listener(|this, _: &ToggleInspector, _, cx| {
            this.inspector_visible = !this.inspector_visible;
            if this.inspector_visible { this.profiler_visible = false; }
            cx.notify();
        }))
        .on_action(cx.listener(|this, _: &ToggleProfiler, _, cx| {
            this.profiler_visible = !this.profiler_visible;
            if this.profiler_visible { this.inspector_visible = false; }
            cx.notify();
        }))
        .on_action(cx.listener(|this, _: &ProfileNextRecalc, _, cx| {
            this.profile_next_recalc(cx);
        }))
        .on_action(cx.listener(|this, _: &ClearProfiler, _, cx| {
            this.profiler_report = None;
            this.profiler_hotspots = Vec::new();
            cx.notify();
        }))
        .on_action(cx.listener(|this, _: &UseCompactToolbar, window, cx| {
            this.set_toolbar_layout(crate::settings::ToolbarLayout::Compact, window, cx);
        }))
        .on_action(cx.listener(|this, _: &UseRibbonToolbar, window, cx| {
            this.set_toolbar_layout(crate::settings::ToolbarLayout::Ribbon, window, cx);
        }))
        .on_action(cx.listener(|this, _: &ToggleRibbonCollapsed, window, cx| {
            this.toggle_ribbon_collapsed(window, cx);
        }))
        .on_action(cx.listener(|this, _: &ToggleFormatBar, window, cx| {
            this.toggle_toolbar_visibility(window, cx);
        }))
        .on_action(cx.listener(|this, _: &ToggleMinimap, _, cx| {
            this.minimap_visible = !this.minimap_visible;
            cx.notify();
        }))
        .on_action(cx.listener(|this, _: &ToggleZenMode, _, cx| {
            this.zen_mode = !this.zen_mode;
            cx.notify();
        }))
        .on_action(cx.listener(|this, _: &ToggleVerifiedMode, _, cx| {
            this.toggle_verified_mode(cx);
        }))
        .on_action(cx.listener(|this, _: &ToggleVimMode, _, cx| {
            this.toggle_vim_mode(cx);
        }))
        .on_action(cx.listener(|this, _: &Recalculate, _, cx| {
            this.recalculate(cx);
        }))
        .on_action(cx.listener(|this, _: &NavPerfReport, _, cx| {
            let msg = this.nav_perf.report()
                .unwrap_or_else(|| "Nav perf tracking disabled. Set VISIGRID_PERF=nav and restart.".into());
            this.status_message = Some(msg);
            cx.notify();
        }))
        // Zoom
        .on_action(cx.listener(|this, _: &ZoomIn, _, cx| {
            this.zoom_in(cx);
        }))
        .on_action(cx.listener(|this, _: &ZoomOut, _, cx| {
            this.zoom_out(cx);
        }))
        .on_action(cx.listener(|this, _: &ZoomReset, _, cx| {
            this.zoom_reset(cx);
        }))
        .on_action(cx.listener(|this, _: &OpenContextMenu, _, cx| {
            this.open_context_menu(cx);
        }))
        // Freeze panes
        .on_action(cx.listener(|this, _: &FreezeTopRow, _, cx| {
            this.freeze_top_row(cx);
        }))
        .on_action(cx.listener(|this, _: &FreezeFirstColumn, _, cx| {
            this.freeze_first_column(cx);
        }))
        .on_action(cx.listener(|this, _: &FreezePanes, _, cx| {
            this.freeze_panes(cx);
        }))
        .on_action(cx.listener(|this, _: &UnfreezePanes, _, cx| {
            this.unfreeze_panes(cx);
        }))
        // Split view
        .on_action(cx.listener(|this, _: &SplitRight, _, cx| {
            this.split_right(cx);
        }))
        .on_action(cx.listener(|this, _: &CloseSplit, _, cx| {
            this.close_split(cx);
        }))
        .on_action(cx.listener(|this, _: &FocusOtherPane, _, cx| {
            this.focus_other_pane(cx);
        }))
        .on_action(cx.listener(|this, _: &ToggleTrace, _, cx| {
            this.toggle_trace(cx);
        }))
        .on_action(cx.listener(|this, _: &ToggleDebugGridAlignment, _, cx| {
            this.debug_grid_alignment = !this.debug_grid_alignment;
            cx.notify();
        }))
        .on_action(cx.listener(|this, _: &CycleTracePrecedent, window, cx| {
            // Block while validation dropdown or any modal is open
            if this.is_validation_dropdown_open() || this.mode.is_overlay() {
                return;
            }
            let reverse = window.modifiers().shift;
            this.cycle_trace_precedent(reverse, cx);
        }))
        .on_action(cx.listener(|this, _: &CycleTraceDependent, window, cx| {
            // Block while validation dropdown or any modal is open
            if this.is_validation_dropdown_open() || this.mode.is_overlay() {
                return;
            }
            let reverse = window.modifiers().shift;
            this.cycle_trace_dependent(reverse, cx);
        }))
        .on_action(cx.listener(|this, _: &ReturnToTraceSource, _, cx| {
            // Block while validation dropdown or any modal is open
            if this.is_validation_dropdown_open() || this.mode.is_overlay() {
                return;
            }
            this.return_to_trace_source(cx);
        }))
        .on_action(cx.listener(|this, _: &ToggleLuaConsole, window, cx| {
            use crate::app::BottomPanelTab;
            if this.bottom_panel_visible && this.bottom_panel_tab == BottomPanelTab::Lua {
                // Already showing Lua tab — close the panel
                this.bottom_panel_visible = false;
                this.lua_console.visible = false;
                this.terminal.visible = false;
            } else {
                // Open panel and switch to Lua tab
                this.bottom_panel_visible = true;
                this.bottom_panel_tab = BottomPanelTab::Lua;
                this.lua_console.visible = true;
                this.terminal.visible = false;
                if this.lua_console.first_open {
                    this.lua_console.show(); // Triggers first_open hint
                }
                window.focus(&this.console_focus_handle, cx);
            }
            cx.notify();
        }))
        .on_action(cx.listener(|this, _: &CenterAcrossSelection, _, cx| {
            this.center_across_selection_toggle(cx);
        }))
        .on_action(cx.listener(|this, _: &ConvertMergesToCenterAcross, _, cx| {
            this.convert_merges_to_center_across(cx);
        }))
        .on_action(cx.listener(|this, _: &FitColumnWidth, window, cx| {
            this.fit_selection_columns(window, cx);
        }))
        .on_action(cx.listener(|this, _: &ToggleProblems, _window, cx| {
            use crate::app::BottomPanelTab;
            if this.bottom_panel_visible && this.bottom_panel_tab == BottomPanelTab::Problems {
                // Already showing Problems — close the panel
                this.bottom_panel_visible = false;
            } else {
                // Open panel on the Problems tab
                this.bottom_panel_visible = true;
                this.bottom_panel_tab = BottomPanelTab::Problems;
                this.lua_console.visible = false;
                this.terminal.visible = false;
                this.terminal_focused = false;
            }
            cx.notify();
        }))
        .on_action(cx.listener(|this, _: &ToggleTerminal, window, cx| {
            use crate::app::BottomPanelTab;
            if this.bottom_panel_visible && this.bottom_panel_tab == BottomPanelTab::Terminal {
                // Already showing Terminal tab — close the panel
                this.bottom_panel_visible = false;
                this.lua_console.visible = false;
                this.terminal.visible = false;
                this.terminal_focused = false;
            } else {
                // Open panel and switch to Terminal tab
                this.bottom_panel_visible = true;
                this.bottom_panel_tab = BottomPanelTab::Terminal;
                this.lua_console.visible = false;
                this.terminal.visible = true;
                if this.terminal.term.is_none() && !this.terminal.exited {
                    this.spawn_terminal(window, cx);
                } else {
                    // Terminal already running — ensure CWD matches current workspace
                    this.terminal.ensure_cwd();
                }
                this.terminal_focused = true;
                window.focus(&this.terminal_focus_handle, cx);
            }
            cx.notify();
        }))
        .on_action(cx.listener(|this, _: &ToggleScriptView, window, cx| {
            this.script.open = !this.script.open;
            if this.script.open {
                this.script.opened_from_console = false; // keybinding path, not console Expand
                // Copy REPL input if script is empty and input is "worth expanding"
                if this.script.buffer.is_empty()
                    && !this.lua_console.input_buffer.text.is_empty()
                    && (this.lua_console.input_buffer.text.contains('\n')
                        || this.lua_console.input_buffer.text.len() > 80)
                {
                    this.script.buffer.set_text(this.lua_console.input_buffer.text.clone());
                }
                window.focus(&this.script_view_focus_handle, cx);
            } else {
                // Return focus to where user came from
                if this.script.opened_from_console {
                    window.focus(&this.console_focus_handle, cx);
                } else {
                    window.focus(&this.focus_handle, cx);
                }
            }
            cx.notify();
        }))
        .on_action(cx.listener(|this, _: &ShowFormatPanel, _, cx| {
            if this.inspector_visible && this.inspector_tab == InspectorTab::Format {
                // Already on Format tab — escalate to number format editor
                this.open_number_format_editor(cx);
            } else {
                this.inspector_visible = true;
                this.profiler_visible = false;
                this.inspector_tab = InspectorTab::Format;
                cx.notify();
            }
        }))
        .on_action(cx.listener(|this, _: &OpenNumberFormatEditor, _, cx| {
            this.open_number_format_editor(cx);
        }))
        .on_action(cx.listener(|this, _: &ShowHistoryPanel, _, cx| {
            this.inspector_visible = true;
            this.profiler_visible = false;
            this.inspector_tab = InspectorTab::History;
            cx.notify();
        }))
        // Formatting
        .on_action(cx.listener(|this, _: &ToggleBold, window, cx| {
            this.toggle_bold(cx);
            this.update_title_if_needed(window, cx);
        }))
        .on_action(cx.listener(|this, _: &ToggleItalic, window, cx| {
            this.toggle_italic(cx);
            this.update_title_if_needed(window, cx);
        }))
        .on_action(cx.listener(|this, _: &ToggleUnderline, window, cx| {
            this.toggle_underline(cx);
            this.update_title_if_needed(window, cx);
        }))
        .on_action(cx.listener(|this, _: &ToggleStrikethrough, window, cx| {
            this.toggle_strikethrough(cx);
            this.update_title_if_needed(window, cx);
        }))
        .on_action(cx.listener(|this, _: &FormatCurrency, window, cx| {
            this.format_currency(cx);
            this.update_title_if_needed(window, cx);
        }))
        .on_action(cx.listener(|this, _: &FormatPercent, window, cx| {
            this.format_percent(cx);
            this.update_title_if_needed(window, cx);
        }))
        .on_action(cx.listener(|this, _: &FormatDate, window, cx| {
            this.format_date_shortcut(cx);
            this.update_title_if_needed(window, cx);
        }))
        .on_action(cx.listener(|this, _: &FormatNumber, window, cx| {
            this.format_number_shortcut(cx);
            this.update_title_if_needed(window, cx);
        }))
        .on_action(cx.listener(|this, _: &FormatGeneral, window, cx| {
            this.format_general_shortcut(cx);
            this.update_title_if_needed(window, cx);
        }))
        .on_action(cx.listener(|this, _: &FormatScientific, window, cx| {
            this.format_scientific_shortcut(cx);
            this.update_title_if_needed(window, cx);
        }))
        .on_action(cx.listener(|this, _: &FormatTime, window, cx| {
            this.format_time_shortcut(cx);
            this.update_title_if_needed(window, cx);
        }))
        // Background colors
        .on_action(cx.listener(|this, _: &ClearBackground, window, cx| {
            this.set_background_color(None, cx);
            this.update_title_if_needed(window, cx);
        }))
        .on_action(cx.listener(|this, _: &ClearFormatting, window, cx| {
            this.clear_formatting_selection(cx);
            this.update_title_if_needed(window, cx);
        }))
        .on_action(cx.listener(|this, _: &FormatPainter, _, cx| {
            this.start_format_painter(cx);
        }))
        .on_action(cx.listener(|this, _: &FormatPainterLocked, _, cx| {
            this.start_format_painter_locked(cx);
        }))
        .on_action(cx.listener(|this, _: &CopyFormat, _, cx| {
            this.copy_format(cx);
        }))
        .on_action(cx.listener(|this, _: &PasteFormat, _, cx| {
            this.paste_format(cx);
        }))
        .on_action(cx.listener(|this, _: &PasteValuesOrFormat, _, cx| {
            if this.format_painter.is_some() && this.mode != crate::mode::Mode::FormatPainter {
                this.paste_format(cx);
            } else {
                this.paste_values(cx);
            }
        }))
        .on_action(cx.listener(|this, _: &CancelFormatPainter, _, cx| {
            this.cancel_format_painter(cx);
        }))
        .on_action(cx.listener(|this, _: &BackgroundYellow, window, cx| {
            this.set_background_color(Some([255, 255, 0, 255]), cx);
            this.update_title_if_needed(window, cx);
        }))
        .on_action(cx.listener(|this, _: &BackgroundGreen, window, cx| {
            this.set_background_color(Some([198, 239, 206, 255]), cx);
            this.update_title_if_needed(window, cx);
        }))
        .on_action(cx.listener(|this, _: &BackgroundBlue, window, cx| {
            this.set_background_color(Some([189, 215, 238, 255]), cx);
            this.update_title_if_needed(window, cx);
        }))
        .on_action(cx.listener(|this, _: &BackgroundRed, window, cx| {
            this.set_background_color(Some([255, 199, 206, 255]), cx);
            this.update_title_if_needed(window, cx);
        }))
        .on_action(cx.listener(|this, _: &BackgroundOrange, window, cx| {
            this.set_background_color(Some([255, 235, 156, 255]), cx);
            this.update_title_if_needed(window, cx);
        }))
        .on_action(cx.listener(|this, _: &BackgroundPurple, window, cx| {
            this.set_background_color(Some([204, 192, 218, 255]), cx);
            this.update_title_if_needed(window, cx);
        }))
        .on_action(cx.listener(|this, _: &BackgroundGray, window, cx| {
            this.set_background_color(Some([217, 217, 217, 255]), cx);
            this.update_title_if_needed(window, cx);
        }))
        .on_action(cx.listener(|this, _: &BackgroundCyan, window, cx| {
            this.set_background_color(Some([183, 222, 232, 255]), cx);
            this.update_title_if_needed(window, cx);
        }))
        // Borders
        .on_action(cx.listener(|this, _: &BordersAll, window, cx| {
            this.apply_borders(BorderApplyMode::All, cx);
            this.update_title_if_needed(window, cx);
        }))
        .on_action(cx.listener(|this, _: &BordersOutline, window, cx| {
            this.apply_borders(BorderApplyMode::Outline, cx);
            this.update_title_if_needed(window, cx);
        }))
        .on_action(cx.listener(|this, _: &BordersInside, window, cx| {
            this.apply_borders(BorderApplyMode::Inside, cx);
            this.update_title_if_needed(window, cx);
        }))
        .on_action(cx.listener(|this, _: &BordersTop, window, cx| {
            this.apply_borders(BorderApplyMode::Top, cx);
            this.update_title_if_needed(window, cx);
        }))
        .on_action(cx.listener(|this, _: &BordersBottom, window, cx| {
            this.apply_borders(BorderApplyMode::Bottom, cx);
            this.update_title_if_needed(window, cx);
        }))
        .on_action(cx.listener(|this, _: &BordersLeft, window, cx| {
            this.apply_borders(BorderApplyMode::Left, cx);
            this.update_title_if_needed(window, cx);
        }))
        .on_action(cx.listener(|this, _: &BordersRight, window, cx| {
            this.apply_borders(BorderApplyMode::Right, cx);
            this.update_title_if_needed(window, cx);
        }))
        .on_action(cx.listener(|this, _: &BordersClear, window, cx| {
            this.apply_borders(BorderApplyMode::Clear, cx);
            this.update_title_if_needed(window, cx);
        }))
        .on_action(cx.listener(|this, _: &MergeCells, window, cx| {
            this.merge_cells(cx);
            this.update_title_if_needed(window, cx);
        }))
        .on_action(cx.listener(|this, _: &UnmergeCells, window, cx| {
            this.unmerge_cells(cx);
            this.update_title_if_needed(window, cx);
        }))
        // Command palette
        .on_action(cx.listener(|this, _: &ToggleCommandPalette, window, cx| {
            window.focus(&this.focus_handle, cx);
            this.toggle_palette(cx);
        }))
        .on_action(cx.listener(|this, _: &QuickOpen, _, cx| {
            if this.mode.is_editing() || this.mode.is_formula() {
                return;  // Don't steal Ctrl+K during cell editing
            }
            this.show_quick_open(cx);
        }))
        // View actions (for native macOS menus)
        .on_action(cx.listener(|this, _: &ShowAbout, _, cx| {
            this.show_about(cx);
        }))
        .on_action(cx.listener(|this, _: &ShowLicense, _, cx| {
            this.show_license(cx);
        }))
        .on_action(cx.listener(|this, _: &ShowFontPicker, window, cx| {
            this.show_font_picker(window, cx);
        }))
        .on_action(cx.listener(|this, _: &ShowColorPicker, window, cx| {
            this.show_color_picker(crate::color_palette::ColorTarget::Fill, window, cx);
        }))
        .on_action(cx.listener(|this, _: &ShowKeyTips, window, cx| {
            #[cfg(target_os = "macos")]
            this.toggle_keytips(cx);
            #[cfg(not(target_os = "macos"))]
            this.toggle_desktop_keytips(window, cx);
        }))
        .on_action(cx.listener(|this, _: &ShowPreferences, _, cx| {
            this.show_preferences(cx);
        }))
        .on_action(cx.listener(|this, _: &ShowKeyboardShortcuts, _, cx| {
            this.show_shortcuts(cx);
        }))
        .on_action(cx.listener(|this, _: &OpenKeybindings, _, cx| {
            this.open_keybindings(cx);
        }))
        // Window menu actions
        .on_action(cx.listener(|_this, _: &Minimize, window, _cx| {
            window.minimize_window();
        }))
        .on_action(cx.listener(|_this, _: &Zoom, window, _cx| {
            window.zoom_window();
        }))
        .on_action(cx.listener(|_this, _: &BringAllToFront, _window, cx| {
            // Activate the app to bring all windows to front
            cx.activate(true);
        }))
        .on_action(cx.listener(|this, _: &CloseWindow, window, cx| {
            this.commit_pending_edit(cx);
            if this.mode.is_editing() { return; }
            if !this.is_modified && !this.is_dirty() {
                this.prepare_close(cx);
                window.remove_window();
                return;
            }
            this.close_confirm_visible = true;
            this.close_confirm_focused = 2; // Default to Save
            cx.notify();
        }))
        .on_action(cx.listener(|this, _: &Quit, window, cx| {
            // Commit any pending edit before quitting
            this.commit_pending_edit(cx);
            if this.mode.is_editing() { return; }
            // Snapshot this window's state into session before quit
            this.update_session(window, cx);
            // Propagate to global quit handler (saves session and quits)
            cx.propagate();
        }))
        // Menu bar (Alt+letter accelerators)
        .on_action(cx.listener(|this, _: &OpenFileMenu, _, cx| {
            this.toggle_menu(crate::mode::Menu::File, cx);
        }))
        .on_action(cx.listener(|this, _: &OpenEditMenu, _, cx| {
            this.toggle_menu(crate::mode::Menu::Edit, cx);
        }))
        .on_action(cx.listener(|this, _: &OpenViewMenu, _, cx| {
            this.toggle_menu(crate::mode::Menu::View, cx);
        }))
        .on_action(cx.listener(|this, _: &OpenInsertMenu, _, cx| {
            this.toggle_menu(crate::mode::Menu::Insert, cx);
        }))
        .on_action(cx.listener(|this, _: &OpenFormatMenu, _, cx| {
            this.toggle_menu(crate::mode::Menu::Format, cx);
        }))
        .on_action(cx.listener(|this, _: &OpenDataMenu, _, cx| {
            this.toggle_menu(crate::mode::Menu::Data, cx);
        }))
        .on_action(cx.listener(|this, _: &OpenHelpMenu, _, cx| {
            this.toggle_menu(crate::mode::Menu::Help, cx);
        }))
        // Alt accelerators (open Command Palette scoped to menu category)
        // Guarded by should_handle_option_accelerators() to avoid conflicts with
        // macOS character composition (accents, special characters) when typing.
        .on_action(cx.listener(|this, _: &AltFile, _, cx| {
            if this.should_handle_option_accelerators() {
                this.apply_menu_scope(MenuCategory::File, cx);
            }
        }))
        .on_action(cx.listener(|this, _: &AltEdit, _, cx| {
            if this.should_handle_option_accelerators() {
                this.apply_menu_scope(MenuCategory::Edit, cx);
            }
        }))
        .on_action(cx.listener(|this, _: &AltView, _, cx| {
            if this.should_handle_option_accelerators() {
                this.apply_menu_scope(MenuCategory::View, cx);
            }
        }))
        .on_action(cx.listener(|this, _: &AltFormat, _, cx| {
            if this.should_handle_option_accelerators() {
                this.apply_menu_scope(MenuCategory::Format, cx);
            }
        }))
        .on_action(cx.listener(|this, _: &AltData, _, cx| {
            if this.should_handle_option_accelerators() {
                this.apply_menu_scope(MenuCategory::Data, cx);
            }
        }))
        .on_action(cx.listener(|this, _: &AltTools, _, cx| {
            if this.should_handle_option_accelerators() {
                this.apply_menu_scope(MenuCategory::Tools, cx);
            }
        }))
        .on_action(cx.listener(|this, _: &AltHelp, _, cx| {
            if this.should_handle_option_accelerators() {
                this.apply_menu_scope(MenuCategory::Help, cx);
            }
        }))
        // Sheet navigation
        .on_action(cx.listener(|this, _: &NextSheet, _, cx| {
            this.next_sheet(cx);
        }))
        .on_action(cx.listener(|this, _: &MoveSheetLeft, _, cx| {
            this.move_active_sheet_by(-1, cx);
        }))
        .on_action(cx.listener(|this, _: &MoveSheetRight, _, cx| {
            this.move_active_sheet_by(1, cx);
        }))
        .on_action(cx.listener(|this, _: &PrevSheet, _, cx| {
            this.prev_sheet(cx);
        }))
        .on_action(cx.listener(|this, _: &AddSheet, _, cx| {
            this.add_sheet(cx);
        }))
        .on_action(cx.listener(|this, _: &CreateTable, window, cx| { if this.focus_handle.is_focused(window) { this.create_table_dialog(cx); } }))
        .on_action(cx.listener(|this, _: &InsertPivotTable, _, cx| {
            this.insert_pivot_table(cx);
        }))
        .on_action(cx.listener(|this, _: &RefreshPivot, _, cx| {
            // A recipe-backed Table under the cursor refreshes from its recipe
            if !this.table_under_cursor(cx).is_some_and(|t| t.source.is_some()) || !this.refresh_recipe_table(cx) {
                this.refresh_pivot(cx);
            }
        }))
        .on_action(cx.listener(|this, _: &NewImportRecipe, window, cx| {
            this.dispatch_command(crate::search::CommandId::NewRecipe, window, cx);
        }))
        .on_action(cx.listener(|this, _: &EditImportRecipe, window, cx| {
            this.dispatch_command(crate::search::CommandId::EditRecipe, window, cx);
        }))
        .on_action(cx.listener(|this, _: &RefreshRecipeTable, window, cx| {
            this.dispatch_command(crate::search::CommandId::RefreshRecipeTable, window, cx);
        }))
        .on_action(cx.listener(|this, _: &RefreshAllPivots, _, cx| {
            this.refresh_all_pivots(cx);
        }))
        .on_action(cx.listener(|this, _: &EditPivotFields, _, cx| {
            this.edit_pivot_fields(cx);
        }))
        .on_action(cx.listener(|this, _: &DeletePivot, _, cx| {
            this.delete_pivot(cx);
        }))
}
