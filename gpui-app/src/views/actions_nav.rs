use gpui::*;
use crate::app::Spreadsheet;
use crate::actions::*;
use crate::mode::Mode;

pub(crate) fn bind(
    el: Div,
    cx: &mut Context<Spreadsheet>,
) -> Div {
    el
        // Navigation actions (formula mode: insert references, edit mode: move cursor, nav mode: move selection)
        .on_action(cx.listener(|this, _: &MoveUp, window, cx| {
            if this.guard_terminal_focus(window, cx, "MoveUp") { return; }
            if this.rewind_confirm.visible { return; }
            if this.is_previewing() { this.scrub_preview(-1, cx); return; }
            if this.open_menu.is_some() {
                this.menu_highlight_prev(cx);
                return;
            }
            // Format bar editing consumes navigation actions before grid movement.
            // See ConfirmEdit in actions_edit.rs for the full rationale.
            if this.ui.format_bar.size_editing {
                if let Ok(n) = this.ui.format_bar.size_input.parse::<u32>() {
                    let new_size = (n + 1).min(400);
                    this.ui.format_bar.size_input = format!("{}", new_size);
                    this.ui.format_bar.size_replace_next = false;
                    cx.notify();
                }
                return;
            }
            // Let AI dialogs handle their own keys
            if matches!(this.mode, Mode::AISettings | Mode::AiDialog) {
                return;
            }
            // Validation dropdown navigation takes priority
            if this.is_validation_dropdown_open() {
                if let Some(state) = this.validation_dropdown.as_open_mut() {
                    state.move_up();
                    cx.notify();
                }
                return;
            }
            // Lua console: history prev
            if this.lua_console.visible {
                this.lua_console.history_prev();
                cx.notify();
                return;
            }
            // Table completions own Up/Down while visible; dismiss them to
            // resume reference pointing. Keep legacy function-only routing.
            if this.autocomplete_visible && this.autocomplete_suggestions(cx).iter().any(|entry| matches!(entry, crate::autocomplete::AutocompleteEntry::Table(_))) {
                this.autocomplete_up(cx);
                return;
            }
            // Formula mode: Point submode does ref-pick, Caret submode is no-op for Up/Down
            if this.mode.is_formula() {
                if this.formula_is_caret_mode() {
                    // Caret mode: Up/Down are no-op (single-line editor)
                    return;
                }
                this.formula_move_ref(-1, 0, cx);
                return;
            }
            // Autocomplete navigation (Edit mode only, not Formula)
            if this.autocomplete_visible {
                this.autocomplete_up(cx);
                return;
            }
            // Arrow keys break the tab-chain (only Tab/Enter preserve it)
            this.nav_perf.mark_key_action();
            this.tab_chain_origin_col = None;
            match this.mode {
                Mode::Command => this.palette_up(cx),
                Mode::FontPicker => this.font_picker_up(cx),
                Mode::ThemePicker => this.theme_picker_up(cx),
                Mode::Shortcuts => this.shortcuts_scroll_rows(-1.0, cx),
                Mode::CloudOpen => this.cloud_picker_up(cx),
                Mode::PasteSpecial => this.paste_special_up(cx),
                // Edit mode: commit-on-arrow (fast data entry, Excel-like)
                Mode::Edit => this.confirm_edit_up(cx),
                // Any other overlay swallows it. The arms above are the
                // overlays that want Up/Down; everything else is a dialog with
                // the grid behind it, and the selection moving out of sight is
                // the same bug as #9 — you only notice once the dialog closes.
                m if m.is_overlay() => {}
                _ => {
                    // Batch: accumulate for flush at render start
                    this.pending_nav_dy -= 1;
                    cx.notify();
                }
            }
        }))
        .on_action(cx.listener(|this, _: &MoveDown, window, cx| {
            if this.guard_terminal_focus(window, cx, "MoveDown") { return; }
            if this.rewind_confirm.visible { return; }
            if this.is_previewing() { this.scrub_preview(1, cx); return; }
            if this.open_menu.is_some() {
                this.menu_highlight_next(cx);
                return;
            }
            // Format bar editing consumes navigation actions before grid movement.
            if this.ui.format_bar.size_editing {
                if let Ok(n) = this.ui.format_bar.size_input.parse::<u32>() {
                    let new_size = n.saturating_sub(1).max(1);
                    this.ui.format_bar.size_input = format!("{}", new_size);
                    this.ui.format_bar.size_replace_next = false;
                    cx.notify();
                }
                return;
            }
            // Let AI dialogs handle their own keys
            if matches!(this.mode, Mode::AISettings | Mode::AiDialog) {
                return;
            }
            // Validation dropdown navigation takes priority
            if this.is_validation_dropdown_open() {
                if let Some(state) = this.validation_dropdown.as_open_mut() {
                    state.move_down();
                    cx.notify();
                }
                return;
            }
            // Lua console: history next
            if this.lua_console.visible {
                this.lua_console.history_next();
                cx.notify();
                return;
            }
            // Table completions own Up/Down while visible; dismiss them to
            // resume reference pointing. Keep legacy function-only routing.
            if this.autocomplete_visible && this.autocomplete_suggestions(cx).iter().any(|entry| matches!(entry, crate::autocomplete::AutocompleteEntry::Table(_))) {
                this.autocomplete_down(cx);
                return;
            }
            // Formula mode: Point submode does ref-pick, Caret submode is no-op for Up/Down
            if this.mode.is_formula() {
                if this.formula_is_caret_mode() {
                    // Caret mode: Up/Down are no-op (single-line editor)
                    return;
                }
                this.formula_move_ref(1, 0, cx);
                return;
            }
            // Autocomplete navigation (Edit mode only, not Formula)
            if this.autocomplete_visible {
                this.autocomplete_down(cx);
                return;
            }
            // Arrow keys break the tab-chain (only Tab/Enter preserve it)
            this.nav_perf.mark_key_action();
            this.tab_chain_origin_col = None;
            match this.mode {
                Mode::Command => this.palette_down(cx),
                Mode::FontPicker => this.font_picker_down(cx),
                Mode::ThemePicker => this.theme_picker_down(cx),
                Mode::Shortcuts => this.shortcuts_scroll_rows(1.0, cx),
                Mode::CloudOpen => this.cloud_picker_down(cx),
                Mode::PasteSpecial => this.paste_special_down(cx),
                // Edit mode: commit-on-arrow (fast data entry, Excel-like)
                Mode::Edit => this.confirm_edit(cx),
                // Any other overlay swallows it. The arms above are the
                // overlays that want Up/Down; everything else is a dialog with
                // the grid behind it, and the selection moving out of sight is
                // the same bug as #9 — you only notice once the dialog closes.
                m if m.is_overlay() => {}
                _ => {
                    // Batch: accumulate for flush at render start
                    this.pending_nav_dy += 1;
                    cx.notify();
                }
            }
        }))
        .on_action(cx.listener(|this, _: &MoveLeft, window, cx| {
            if this.guard_terminal_focus(window, cx, "MoveLeft") { return; }
            if this.open_menu.is_some() {
                this.menu_switch_prev(cx);
                return;
            }
            // Format bar editing consumes navigation actions before grid movement.
            if this.ui.format_bar.size_editing { return; }
            // Let AI dialogs handle their own keys
            if matches!(this.mode, Mode::AISettings | Mode::AiDialog) {
                return;
            }
            // Lua console: cursor left
            if this.lua_console.visible {
                this.lua_console.cursor_left();
                cx.notify();
                return;
            }
            // Modal modes: capture arrow keys, don't leak to grid
            // List-only modals (no text input): arrows are no-op for left/right
            if matches!(this.mode, Mode::ThemePicker | Mode::FontPicker | Mode::Shortcuts) {
                return;  // No horizontal navigation in vertical lists
            }
            // Add Conditional Format rule field: move caret left
            if this.mode == Mode::AddCondFormat {
                this.cf_input_cursor_left(cx);
                return;
            }
            // Text input modals: move cursor left in the input field
            if matches!(this.mode, Mode::Command | Mode::GoTo | Mode::PasswordPrompt | Mode::Find |
                Mode::RenameSymbol | Mode::CreateNamedRange | Mode::EditDescription |
                Mode::ExtractNamedRange | Mode::License) {
                // These modes handle cursor movement in their on_key_down handlers
                // Just block the event from reaching the grid
                return;
            }
            if this.mode.is_formula() {
                if this.formula_is_caret_mode() {
                    // Caret mode: move cursor in formula text
                    this.move_edit_cursor_left(cx);
                    this.update_edit_scroll(window, cx);
                } else {
                    // Point mode: ref-picking
                    this.formula_move_ref(0, -1, cx);
                }
            } else if this.mode == Mode::Edit && this.text_edit_caret_mode {
                this.move_edit_cursor_left(cx);
                this.update_edit_scroll(window, cx);
            } else if this.mode.is_editing() {
                // Direct entry: commit-on-arrow for fast data entry.
                this.nav_perf.mark_key_action();
                this.tab_chain_origin_col = None;  // Arrow breaks tab chain
                this.confirm_edit_and_move_left(cx);
            } else if this.mode.is_overlay() {
                // An overlay is open: the grid must not move behind it.
                // Placed here rather than at the top of the handler because
                // the branches above belong to dialogs that do want these
                // keys — the validation dropdown and the Lua console among
                // them — and those run first.
                return;
            } else {
                this.nav_perf.mark_key_action();
                this.tab_chain_origin_col = None;  // Arrow breaks tab chain
                // Batch: accumulate for flush at render start
                this.pending_nav_dx -= 1;
                cx.notify();
            }
        }))
        .on_action(cx.listener(|this, _: &MoveRight, window, cx| {
            if this.guard_terminal_focus(window, cx, "MoveRight") { return; }
            if this.open_menu.is_some() {
                this.menu_switch_next(cx);
                return;
            }
            // Format bar editing consumes navigation actions before grid movement.
            if this.ui.format_bar.size_editing { return; }
            // Let AI dialogs handle their own keys
            if matches!(this.mode, Mode::AISettings | Mode::AiDialog) {
                return;
            }
            // Lua console: cursor right
            if this.lua_console.visible {
                this.lua_console.cursor_right();
                cx.notify();
                return;
            }
            // Modal modes: capture arrow keys, don't leak to grid
            // List-only modals (no text input): arrows are no-op for left/right
            if matches!(this.mode, Mode::ThemePicker | Mode::FontPicker | Mode::Shortcuts) {
                return;  // No horizontal navigation in vertical lists
            }
            // Add Conditional Format rule field: move caret right
            if this.mode == Mode::AddCondFormat {
                this.cf_input_cursor_right(cx);
                return;
            }
            // Text input modals: move cursor right in the input field
            if matches!(this.mode, Mode::Command | Mode::GoTo | Mode::PasswordPrompt | Mode::Find |
                Mode::RenameSymbol | Mode::CreateNamedRange | Mode::EditDescription |
                Mode::ExtractNamedRange | Mode::License) {
                // These modes handle cursor movement in their on_key_down handlers
                // Just block the event from reaching the grid
                return;
            }
            if this.mode.is_formula() {
                if this.formula_is_caret_mode() {
                    // Caret mode: move cursor in formula text
                    this.move_edit_cursor_right(cx);
                    this.update_edit_scroll(window, cx);
                } else {
                    // Point mode: ref-picking
                    this.formula_move_ref(0, 1, cx);
                }
            } else if this.mode == Mode::Edit && this.text_edit_caret_mode {
                this.move_edit_cursor_right(cx);
                this.update_edit_scroll(window, cx);
            } else if this.mode.is_editing() {
                // Direct entry: commit-on-arrow for fast data entry.
                this.nav_perf.mark_key_action();
                this.tab_chain_origin_col = None;  // Arrow breaks tab chain
                this.confirm_edit_and_move_right(cx);
            } else if this.mode.is_overlay() {
                // An overlay is open: the grid must not move behind it.
                // Placed here rather than at the top of the handler because
                // the branches above belong to dialogs that do want these
                // keys — the validation dropdown and the Lua console among
                // them — and those run first.
                return;
            } else {
                this.nav_perf.mark_key_action();
                this.tab_chain_origin_col = None;  // Arrow breaks tab chain
                // Batch: accumulate for flush at render start
                this.pending_nav_dx += 1;
                cx.notify();
            }
        }))
        .on_action(cx.listener(|this, _: &JumpUp, _, cx| {
            if this.mode.is_formula() {
                if this.formula_is_caret_mode() {
                    return; // no-op: single-line editor
                }
                this.formula_jump_ref(-1, 0, cx);
            } else if this.mode.is_overlay() {
                // An overlay is open: the grid must not move behind it.
                // Placed here rather than at the top of the handler because
                // the branches above belong to dialogs that do want these
                // keys — the validation dropdown and the Lua console among
                // them — and those run first.
                return;
            } else {
                this.jump_selection(-1, 0, cx);
            }
        }))
        .on_action(cx.listener(|this, _: &JumpDown, _, cx| {
            if this.mode.is_formula() {
                if this.formula_is_caret_mode() {
                    return; // no-op: single-line editor
                }
                this.formula_jump_ref(1, 0, cx);
            } else if this.mode.is_overlay() {
                // An overlay is open: the grid must not move behind it.
                // Placed here rather than at the top of the handler because
                // the branches above belong to dialogs that do want these
                // keys — the validation dropdown and the Lua console among
                // them — and those run first.
                return;
            } else {
                this.jump_selection(1, 0, cx);
            }
        }))
        .on_action(cx.listener(|this, _: &JumpLeft, window, cx| {
            if this.mode.is_formula() {
                if this.formula_is_caret_mode() {
                    this.move_edit_cursor_word_left(cx);
                } else {
                    this.formula_jump_ref(0, -1, cx);
                }
            } else if this.mode == Mode::Edit {
                this.move_edit_cursor_word_left(cx);
            } else if this.mode.is_overlay() {
                // An overlay is open: the grid must not move behind it.
                // Placed here rather than at the top of the handler because
                // the branches above belong to dialogs that do want these
                // keys — the validation dropdown and the Lua console among
                // them — and those run first.
                return;
            } else {
                this.jump_selection(0, -1, cx);
            }
            this.update_edit_scroll(window, cx);
        }))
        .on_action(cx.listener(|this, _: &JumpRight, window, cx| {
            if this.mode.is_formula() {
                if this.formula_is_caret_mode() {
                    this.move_edit_cursor_word_right(cx);
                } else {
                    this.formula_jump_ref(0, 1, cx);
                }
            } else if this.mode == Mode::Edit {
                this.move_edit_cursor_word_right(cx);
            } else if this.mode.is_overlay() {
                // An overlay is open: the grid must not move behind it.
                // Placed here rather than at the top of the handler because
                // the branches above belong to dialogs that do want these
                // keys — the validation dropdown and the Lua console among
                // them — and those run first.
                return;
            } else {
                this.jump_selection(0, 1, cx);
            }
            this.update_edit_scroll(window, cx);
        }))
        .on_action(cx.listener(|this, _: &MoveToStart, _, cx| {
            if this.mode.is_overlay() { return; }
            this.view_state.set_single_cell((0, 0));
            this.view_state.scroll_row = this.view_state.frozen_rows;
            this.view_state.scroll_col = this.view_state.frozen_cols;
            cx.notify();
        }))
        .on_action(cx.listener(|this, _: &MoveToEnd, _, cx| {
            if this.mode.is_overlay() { return; }
            // Excel behavior: Ctrl+End goes to the last used cell, not sheet edge
            let (max_row, max_col) = this.sheet(cx).data_extent();
            this.view_state.set_single_cell((max_row, max_col));
            this.ensure_visible(cx);
        }))
        .on_action(cx.listener(|this, _: &PageUp, window, cx| {
            if this.mode == Mode::ExportPdf { this.pdf_preview_page(-1, cx); return; }
            if this.mode == Mode::Shortcuts { this.shortcuts_scroll_rows(-12.0, cx); return; }
            if this.guard_terminal_focus(window, cx, "PageUp") { return; }
            // Validation dropdown takes priority
            if this.is_validation_dropdown_open() {
                if let Some(state) = this.validation_dropdown.as_open_mut() {
                    state.page_up(10);
                    cx.notify();
                }
                return;
            }
            // Any other overlay: the grid must not page behind it.
            if this.mode.is_overlay() { return; }
            this.page_up(cx);
        }))
        .on_action(cx.listener(|this, _: &PageDown, window, cx| {
            if this.mode == Mode::ExportPdf { this.pdf_preview_page(1, cx); return; }
            if this.mode == Mode::Shortcuts { this.shortcuts_scroll_rows(12.0, cx); return; }
            if this.guard_terminal_focus(window, cx, "PageDown") { return; }
            // Validation dropdown takes priority
            if this.is_validation_dropdown_open() {
                if let Some(state) = this.validation_dropdown.as_open_mut() {
                    state.page_down(10);
                    cx.notify();
                }
                return;
            }
            // Any other overlay: the grid must not page behind it.
            if this.mode.is_overlay() { return; }
            this.page_down(cx);
        }))
        // Selection extension (formula mode: extend range reference)
        .on_action(cx.listener(|this, _: &ExtendUp, _, cx| {
            if this.mode.is_formula() {
                if this.formula_is_caret_mode() {
                    return; // no-op: single-line editor
                }
                this.formula_extend_ref(-1, 0, cx);
            } else if this.mode.is_overlay() {
                // An overlay is open: the grid must not move behind it.
                // Placed here rather than at the top of the handler because
                // the branches above belong to dialogs that do want these
                // keys — the validation dropdown and the Lua console among
                // them — and those run first.
                return;
            } else {
                this.extend_selection(-1, 0, cx);
            }
        }))
        .on_action(cx.listener(|this, _: &ExtendDown, _, cx| {
            if this.mode.is_formula() {
                if this.formula_is_caret_mode() {
                    return; // no-op: single-line editor
                }
                this.formula_extend_ref(1, 0, cx);
            } else if this.mode.is_overlay() {
                // An overlay is open: the grid must not move behind it.
                // Placed here rather than at the top of the handler because
                // the branches above belong to dialogs that do want these
                // keys — the validation dropdown and the Lua console among
                // them — and those run first.
                return;
            } else {
                this.extend_selection(1, 0, cx);
            }
        }))
        .on_action(cx.listener(|this, _: &ExtendLeft, window, cx| {
            if this.mode.is_formula() {
                if this.formula_is_caret_mode() {
                    this.select_edit_cursor_left(cx);
                } else {
                    this.formula_extend_ref(0, -1, cx);
                }
            } else if this.mode == Mode::Edit {
                this.select_edit_cursor_left(cx);
            } else if this.mode.is_overlay() {
                // An overlay is open: the grid must not move behind it.
                // Placed here rather than at the top of the handler because
                // the branches above belong to dialogs that do want these
                // keys — the validation dropdown and the Lua console among
                // them — and those run first.
                return;
            } else {
                this.extend_selection(0, -1, cx);
            }
            this.update_edit_scroll(window, cx);
        }))
        .on_action(cx.listener(|this, _: &ExtendRight, window, cx| {
            if this.mode.is_formula() {
                if this.formula_is_caret_mode() {
                    this.select_edit_cursor_right(cx);
                } else {
                    this.formula_extend_ref(0, 1, cx);
                }
            } else if this.mode == Mode::Edit {
                this.select_edit_cursor_right(cx);
            } else if this.mode.is_overlay() {
                // An overlay is open: the grid must not move behind it.
                // Placed here rather than at the top of the handler because
                // the branches above belong to dialogs that do want these
                // keys — the validation dropdown and the Lua console among
                // them — and those run first.
                return;
            } else {
                this.extend_selection(0, 1, cx);
            }
            this.update_edit_scroll(window, cx);
        }))
        .on_action(cx.listener(|this, _: &ExtendJumpUp, _, cx| {
            if this.mode.is_formula() {
                if this.formula_is_caret_mode() {
                    return; // no-op: single-line editor
                }
                this.formula_extend_jump_ref(-1, 0, cx);
            } else if this.mode.is_overlay() {
                // An overlay is open: the grid must not move behind it.
                // Placed here rather than at the top of the handler because
                // the branches above belong to dialogs that do want these
                // keys — the validation dropdown and the Lua console among
                // them — and those run first.
                return;
            } else {
                this.extend_jump_selection(-1, 0, cx);
            }
        }))
        .on_action(cx.listener(|this, _: &ExtendJumpDown, _, cx| {
            if this.mode.is_formula() {
                if this.formula_is_caret_mode() {
                    return; // no-op: single-line editor
                }
                this.formula_extend_jump_ref(1, 0, cx);
            } else if this.mode.is_overlay() {
                // An overlay is open: the grid must not move behind it.
                // Placed here rather than at the top of the handler because
                // the branches above belong to dialogs that do want these
                // keys — the validation dropdown and the Lua console among
                // them — and those run first.
                return;
            } else {
                this.extend_jump_selection(1, 0, cx);
            }
        }))
        .on_action(cx.listener(|this, _: &ExtendJumpLeft, window, cx| {
            if this.mode.is_formula() {
                if this.formula_is_caret_mode() {
                    this.select_edit_cursor_word_left(cx);
                } else {
                    this.formula_extend_jump_ref(0, -1, cx);
                }
            } else if this.mode == Mode::Edit {
                this.select_edit_cursor_word_left(cx);
            } else if this.mode.is_overlay() {
                // An overlay is open: the grid must not move behind it.
                // Placed here rather than at the top of the handler because
                // the branches above belong to dialogs that do want these
                // keys — the validation dropdown and the Lua console among
                // them — and those run first.
                return;
            } else {
                this.extend_jump_selection(0, -1, cx);
            }
            this.update_edit_scroll(window, cx);
        }))
        .on_action(cx.listener(|this, _: &ExtendJumpRight, window, cx| {
            if this.mode.is_formula() {
                if this.formula_is_caret_mode() {
                    this.select_edit_cursor_word_right(cx);
                } else {
                    this.formula_extend_jump_ref(0, 1, cx);
                }
            } else if this.mode == Mode::Edit {
                this.select_edit_cursor_word_right(cx);
            } else if this.mode.is_overlay() {
                // An overlay is open: the grid must not move behind it.
                // Placed here rather than at the top of the handler because
                // the branches above belong to dialogs that do want these
                // keys — the validation dropdown and the Lua console among
                // them — and those run first.
                return;
            } else {
                this.extend_jump_selection(0, 1, cx);
            }
            this.update_edit_scroll(window, cx);
        }))
        .on_action(cx.listener(|this, _: &ExtendToStart, _, cx| {
            if this.mode.is_formula() || this.mode.is_overlay() { return; }
            this.extend_to_start(cx);
        }))
        .on_action(cx.listener(|this, _: &ExtendToEnd, _, cx| {
            if this.mode.is_formula() || this.mode.is_overlay() { return; }
            this.extend_to_end(cx);
        }))
        .on_action(cx.listener(|this, _: &SelectCurrentRegion, _, cx| {
            if this.mode.is_formula() { return; }
            this.select_current_region(cx);
        }))
        .on_action(cx.listener(|this, _: &SelectAll, window, cx| {
            if this.mode == Mode::Preferences {
                this.ui.cell_size_input.all_selected = true;
                cx.notify();
                return;
            }
            if this.mode == Mode::ColorPicker {
                this.color_picker_select_all(cx);
                return;
            }
            if this.mode == Mode::Edit {
                this.select_all_edit(cx);
            } else if this.mode.is_overlay() {
                return;
            } else {
                this.select_all(cx);
            }
            this.update_edit_scroll(window, cx);
        }))
        .on_action(cx.listener(|this, _: &SelectRowDifferences, _, cx| {
            if !this.mode.is_editing() {
                this.select_row_differences(cx);
            }
        }))
        .on_action(cx.listener(|this, _: &SelectColumnDifferences, _, cx| {
            if !this.mode.is_editing() {
                this.select_column_differences(cx);
            }
        }))
        .on_action(cx.listener(|this, _: &SelectBlanks, _, cx| {
            if !this.mode.is_editing() {
                this.select_blanks(cx);
            }
        }))
        .on_action(cx.listener(|this, _: &SelectRow, _, cx| {
            if !this.mode.is_editing() {
                let row = this.view_state.active_cell().0;
                this.select_row(row, false, cx);
            }
        }))
        .on_action(cx.listener(|this, _: &SelectColumn, _, cx| {
            if !this.mode.is_editing() {
                let col = this.view_state.active_cell().1;
                this.select_col(col, false, cx);
            }
        }))
        // Go To dialog
        .on_action(cx.listener(|this, _: &GoToCell, _, cx| {
            this.show_goto(cx);
        }))
        // Jump to active cell (Ctrl+Backspace)
        .on_action(cx.listener(|this, _: &JumpToActiveCell, _, cx| {
            this.ensure_visible(cx);
            cx.notify();
        }))
        // Find dialog
        .on_action(cx.listener(|this, _: &FindInCells, _, cx| {
            this.show_find(cx);
        }))
        .on_action(cx.listener(|this, _: &FindNext, _, cx| {
            this.find_next(cx);
        }))
        .on_action(cx.listener(|this, _: &FindPrev, _, cx| {
            this.find_prev(cx);
        }))
        .on_action(cx.listener(|this, _: &FindReplace, _, cx| {
            this.show_find_replace(cx);
        }))
        .on_action(cx.listener(|this, _: &ReplaceNext, _, cx| {
            this.replace_next(cx);
        }))
        .on_action(cx.listener(|this, _: &ReplaceAll, _, cx| {
            this.replace_all(cx);
        }))
        // IDE-style navigation (Find References / Go to Precedents)
        .on_action(cx.listener(|this, _: &FindReferences, _, cx| {
            // In edit mode, check if cursor is on a named range
            if this.mode.is_editing() {
                if let Some(name) = this.named_range_at_cursor(cx) {
                    this.show_named_range_references(&name, cx);
                    return;
                }
            }
            // Fall back to cell references
            let (row, col) = this.view_state.active_cell();
            this.show_references(row, col, cx);
        }))
        .on_action(cx.listener(|this, _: &GoToPrecedents, _, cx| {
            // In edit mode, check if cursor is on a named range
            if this.mode.is_editing() {
                if let Some(name) = this.named_range_at_cursor(cx) {
                    this.go_to_named_range_definition(&name, cx);
                    return;
                }
            }
            // Fall back to cell precedents
            let (row, col) = this.view_state.active_cell();
            this.show_precedents(row, col, cx);
        }))
        .on_action(cx.listener(|this, _: &RenameSymbol, _, cx| {
            this.show_rename_symbol(None, cx);
        }))
        .on_action(cx.listener(|this, _: &CreateNamedRange, _, cx| {
            this.show_create_named_range(cx);
        }))
        // Validation failure navigation (F8 / Shift+F8)
        .on_action(cx.listener(|this, _: &NextInvalidCell, _, cx| {
            this.next_invalid_cell(cx);
        }))
        .on_action(cx.listener(|this, _: &PrevInvalidCell, _, cx| {
            this.prev_invalid_cell(cx);
        }))
}
