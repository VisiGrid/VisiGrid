use gpui::*;
use gpui::prelude::FluentBuilder;
use crate::app::{
    Spreadsheet, REF_COLORS, EditorSurface,
    FORMULA_BAR_CELL_REF_WIDTH, FORMULA_BAR_FX_WIDTH, FORMULA_BAR_HEIGHT,
    FORMULA_BAR_EXPAND_WIDTH,
};
use crate::theme::TokenKey;
use crate::formula_context::{tokenize_for_highlight, TokenType, char_index_to_byte_offset};

/// Maximum number of TextRuns to render with syntax highlighting.
/// If exceeded, fall back to plain text to avoid performance issues with complex formulas.
const MAX_RENDER_NODES: usize = 64;

/// Render the formula bar (cell reference + formula/value input)
pub fn render_formula_bar(app: &Spreadsheet, window: &Window, cx: &mut Context<Spreadsheet>) -> impl IntoElement {
    let cell_ref = app.cell_ref();
    let editing = app.mode.is_editing();

    // Map view row to data row for correct value lookup after sort/filter
    let (view_row, view_col) = app.view_state.active_cell();
    let data_row = app.view_to_data(view_row, cx);

    // Get the raw value (without cursor). A number is shown as it would be
    // edited, with the user's decimal separator.
    let locale = crate::settings::number_locale(cx);
    let raw_value = if editing {
        app.edit_value.clone()
    } else if let Some((sheet, endpoint_row)) =
        app.review_endpoint_sheet_row(app.sheet(cx).id, data_row)
    {
        sheet.get_edit_text(endpoint_row, view_col, locale)
    } else {
        app.sheet(cx).get_edit_text(data_row, view_col, locale)
    };

    // Theme colors
    let panel_bg = app.token(TokenKey::PanelBg);
    let formula_bar_bg = app.token(TokenKey::FormulaBarBg);
    let panel_border = app.token(TokenKey::PanelBorder);
    let text_primary = app.token(TokenKey::TextPrimary);
    let text_muted = app.token(TokenKey::TextMuted);
    let selection_bg = app.token(TokenKey::SelectionBg);
    let accent = app.token(TokenKey::Accent);

    // Build the formula display content with scroll offset
    let scroll_x = app.formula_bar_scroll_x;
    let formula_content = build_formula_content(app, window, &raw_value, editing, scroll_x, selection_bg);

    // Check if current cell is frozen (has frozen_formula from cycle freeze)
    let frozen_formula = if !editing {
        app.sheet(cx)
            .get_cell_opt(data_row, view_col)
            .and_then(|c| c.frozen_formula().map(str::to_owned))
    } else {
        None
    };

    // fx button is always visible as a credibility signal (Excel familiarity)
    // Highlighted when editing a formula
    let is_formula_editing = editing && app.edit_value.starts_with('=');

    // Expanded mode: 2.5x height for long formulas
    let bar_height = app.formula_bar_height();

    div()
        .relative()
        .flex_shrink_0()
        .h(px(bar_height))
        .bg(formula_bar_bg)
        .flex()
        .items_center()
        .border_b_1()
        .border_color(if editing { accent } else { panel_border })
        // Cell reference label (name box) - editable, Excel-style
        .child({
            let name_box_editing = app.name_box_editing;
            let name_box_input = app.name_box_input.clone();
            let name_box_focus = app.name_box_focus.clone();
            let name_box_replace_next = app.name_box_replace_next;
            let accent = app.token(TokenKey::Accent);
            let selection_bg = app.token(TokenKey::SelectionBg);
            let caret_visible = app.caret_visible;

            // Display: when selected-all, show highlighted text; otherwise show text with caret
            let display_text: SharedString = if name_box_editing {
                if name_box_replace_next {
                    // Selected all - show plain text (will be highlighted)
                    name_box_input.clone().into()
                } else if caret_visible {
                    // Show blinking caret
                    format!("{}|", name_box_input).into()
                } else {
                    name_box_input.clone().into()
                }
            } else {
                cell_ref.into()
            };

            div()
                .id("name-box")
                .track_focus(&name_box_focus)
                .w(px(FORMULA_BAR_CELL_REF_WIDTH))
                .flex_shrink_0()
                .h(px(28.0))
                .flex()
                .items_center()
                .justify_center()
                .mx_1()
                .border_1()
                .rounded_md()
                .border_color(panel_border)
                .when(name_box_editing, |d| d.border_b_2().border_color(accent))
                .bg(panel_bg)
                .text_color(text_primary)
                .text_sm()
                .font_weight(FontWeight::MEDIUM)
                .font_family("monospace")
                .cursor_text()
                .on_mouse_down(MouseButton::Left, cx.listener(|this, _, window, cx| {
                    if !this.name_box_editing {
                        this.start_name_box_edit(cx);
                        window.focus(&this.name_box_focus, cx);
                    }
                    this.reset_caret_activity();  // Start caret blinking
                }))
                .on_key_down(cx.listener(|this, event: &KeyDownEvent, window, cx| {
                    if !this.name_box_editing {
                        return;
                    }
                    cx.stop_propagation();
                    this.reset_caret_activity();  // Reset caret on keypress
                    match event.keystroke.key.as_str() {
                        "enter" => {
                            this.confirm_name_box(cx);
                            window.focus(&this.focus_handle, cx);
                        }
                        "escape" => {
                            this.cancel_name_box_edit(cx);
                            window.focus(&this.focus_handle, cx);
                        }
                        "backspace" => {
                            this.name_box_backspace(cx);
                        }
                        _ => {
                            if let Some(ch) = &event.keystroke.key_char {
                                // Allow letters and numbers for cell references
                                for c in ch.chars() {
                                    if c.is_ascii_alphanumeric() {
                                        this.name_box_insert_char(c, cx);
                                    }
                                }
                            }
                        }
                    }
                }))
                // Select-all highlight when replace_next is true
                .when(name_box_editing && name_box_replace_next, |d| {
                    d.child(
                        div()
                            .bg(selection_bg)
                            .rounded(px(2.0))
                            .px(px(2.0))
                            .child(display_text.clone())
                    )
                })
                .when(!(name_box_editing && name_box_replace_next), |d| {
                    d.child(display_text.clone())
                })
        })
        // Function button (fx) - always visible as credibility signal
        // Click: start formula editing with '=' inserted
        .child({
            let accent = app.token(TokenKey::Accent);
            let fx_color = if is_formula_editing { accent } else { text_muted };

            div()
                .id("fx-button")
                .w(px(FORMULA_BAR_FX_WIDTH))
                .flex_shrink_0()
                .h(px(28.0))
                .flex()
                .items_center()
                .justify_center()
                .border_r_1()
                .border_color(panel_border)
                .cursor_pointer()
                .text_color(fx_color)
                .text_size(px(16.0))
                .font_family("monospace")
                .hover(|s| s.text_color(text_primary))
                .on_mouse_down(MouseButton::Left, cx.listener(|this, _, _, cx| {
                    // Start editing with '=' if not already editing a formula
                    if !this.mode.is_editing() {
                        this.start_edit(cx);
                    }
                    if !this.edit_value.starts_with('=') {
                        this.edit_value = "=".to_string();
                        this.edit_cursor = 1;
                    }
                    cx.notify();
                }))
                .tooltip(|_window, cx| {
                    cx.new(|_| FxTooltip).into()
                })
                .child("ƒ")
        })
        // Frozen cell indicator — shown when selected cell was frozen during import
        .when(frozen_formula.is_some(), |d| {
            let formula_for_tooltip = frozen_formula.clone().unwrap_or_default();
            d.child(
                div()
                    .id("frozen-indicator")
                    .px(px(4.0))
                    .py(px(1.0))
                    .mx(px(2.0))
                    .rounded_sm()
                    .bg(hsla(0.1, 0.7, 0.5, 0.15))
                    .text_color(hsla(0.1, 0.8, 0.65, 1.0))
                    .text_size(px(10.0))
                    .font_weight(FontWeight::MEDIUM)
                    .cursor_default()
                    .tooltip(move |_window, cx| {
                        let f = formula_for_tooltip.clone();
                        cx.new(move |_| FrozenTooltip { formula: f }).into()
                    })
                    .child("FROZEN")
            )
        })
        // Formula/value input area - clickable to start editing
        .child(
            div()
                .id("formula-bar-input")
                .flex_1()
                .min_w(px(0.0))
                .h(px(bar_height - 10.0))
                .rounded_md()
                .border_1()
                .border_color(if editing { accent } else { panel_border })
                .flex()
                .items_center()
                .px_2()
                .bg(formula_bar_bg)
                .text_sm()
                .overflow_hidden()
                .cursor_text()
                // formula_bar_text_rect is calculated during render in app.rs
                .on_mouse_down(MouseButton::Left, cx.listener(|this, event: &MouseDownEvent, window, cx| {
                    // Clicking on formula bar while renaming sheet: confirm and continue
                    if this.renaming_sheet.is_some() {
                        this.confirm_sheet_rename(cx);
                    }
                    // Start editing if not already
                    if !this.mode.is_editing() {
                        this.start_edit(cx);
                    }

                    this.text_edit_caret_mode = true;

                    // Rebuild cache if needed for hit-testing
                    this.maybe_rebuild_formula_bar_cache(window);

                    // Calculate click position relative to text area start (in window coords)
                    let click_x: f32 = event.position.x.into();
                    let text_left: f32 = this.formula_bar_text_rect.origin.x.into();
                    let x = click_x - text_left - this.formula_bar_scroll_x;
                    let x = x.clamp(0.0, this.formula_bar_text_width);
                    let byte_index = this.byte_index_for_x(x);

                    // Handle click count for word/line selection
                    match event.click_count {
                        2 => {
                            // Double-click: select word
                            let (word_start, word_end) = this.word_bounds_at(byte_index);
                            this.edit_selection_anchor = Some(word_start);
                            this.edit_cursor = word_end;
                            this.formula_bar_drag_anchor = None;  // No drag on double-click
                        }
                        3 => {
                            // Triple-click: select all
                            this.edit_selection_anchor = Some(0);
                            this.edit_cursor = this.edit_value.len();
                            this.formula_bar_drag_anchor = None;  // No drag on triple-click
                        }
                        _ => {
                            // Single click (or more than triple)
                            if event.modifiers.shift && this.edit_selection_anchor.is_some() {
                                // Shift+click: extend selection from anchor to click
                                this.edit_cursor = byte_index;
                                // Keep existing anchor, don't start drag
                                this.formula_bar_drag_anchor = None;
                            } else if event.modifiers.shift {
                                // Shift+click with no anchor: select from cursor to click
                                this.edit_selection_anchor = Some(this.edit_cursor);
                                this.edit_cursor = byte_index;
                                this.formula_bar_drag_anchor = None;
                            } else {
                                // Normal click: place cursor and start drag
                                this.edit_cursor = byte_index;
                                this.edit_selection_anchor = Some(byte_index);
                                this.formula_bar_drag_anchor = Some(byte_index);
                            }
                        }
                    }

                    // Mark as editing in formula bar
                    this.active_editor = EditorSurface::FormulaBar;

                    // Ensure caret is visible
                    this.ensure_formula_bar_caret_visible(window);
                    this.reset_caret_activity();
                    this.refresh_autocomplete_at_caret(cx);

                    cx.notify();
                }))
                .on_mouse_move(cx.listener(|this, event: &MouseMoveEvent, window, cx| {
                    // Only process if we're dragging (mousedown set the anchor)
                    if this.formula_bar_drag_anchor.is_none() {
                        return;
                    }

                    // Rebuild cache if needed
                    this.maybe_rebuild_formula_bar_cache(window);

                    // Calculate position relative to text area
                    let mouse_x: f32 = event.position.x.into();
                    let text_left: f32 = this.formula_bar_text_rect.origin.x.into();
                    let visible_width: f32 = this.formula_bar_text_rect.size.width.into();
                    let text_content_width = this.formula_bar_text_width;
                    let text_right = text_left + visible_width;

                    // Auto-scroll if near edges
                    let edge_margin = 10.0;
                    let scroll_speed = 4.0;
                    if mouse_x < text_left + edge_margin {
                        // Near left edge - scroll to show content on the left
                        this.formula_bar_scroll_x = (this.formula_bar_scroll_x + scroll_speed).min(0.0);
                    } else if mouse_x > text_right - edge_margin {
                        // Near right edge - scroll to show content on the right
                        // Clamp so text end aligns with visible area end (no blank space)
                        let min_scroll = if text_content_width > visible_width {
                            -(text_content_width - visible_width)
                        } else {
                            0.0
                        };
                        this.formula_bar_scroll_x = (this.formula_bar_scroll_x - scroll_speed).max(min_scroll);
                    }

                    // Calculate x position in text coordinates
                    let x = mouse_x - text_left - this.formula_bar_scroll_x;
                    let x = x.clamp(0.0, text_content_width);
                    let byte_index = this.byte_index_for_x(x);

                    // Update cursor (selection extends from anchor to cursor)
                    this.edit_cursor = byte_index;
                    this.reset_caret_activity();
                    this.refresh_autocomplete_at_caret(cx);

                    cx.notify();
                }))
                .on_mouse_up(MouseButton::Left, cx.listener(|this, _event: &MouseUpEvent, _window, cx| {
                    // End drag
                    this.formula_bar_drag_anchor = None;

                    // If cursor == anchor, clear selection (it was just a click, not a drag)
                    if let Some(anchor) = this.edit_selection_anchor {
                        if anchor == this.edit_cursor {
                            this.edit_selection_anchor = None;
                        }
                    }

                    cx.notify();
                }))
                // Note: Removed on_hover handler for hover_function docs.
                // The popup was intrusive and blocked interaction with the formula bar.
                // Function docs are available via autocomplete and signature help while editing.
                .child(formula_content)
        )
        // Inset the control from both the input and window edge; keep it fixed when expanded.
        .child(
            div()
                .w(px(FORMULA_BAR_EXPAND_WIDTH))
                .flex_shrink_0()
                .h_full()
                .pt(px((FORMULA_BAR_HEIGHT - 24.0) / 2.0))
                .px(px(8.0))
                .child(
                    div()
                        .id("formula-bar-expand")
                        .size(px(24.0))
                        .flex()
                        .items_center()
                        .justify_center()
                        .rounded(px(4.0))
                        .border_1()
                        .border_color(if app.formula_bar_expanded {
                            accent.opacity(0.35)
                        } else {
                            text_muted.opacity(0.14)
                        })
                        .bg(if app.formula_bar_expanded {
                            accent.opacity(0.1)
                        } else {
                            transparent_black()
                        })
                        .cursor_pointer()
                        .hover(move |s| s.bg(accent.opacity(0.18)).border_color(accent.opacity(0.5)))
                        .on_mouse_down(MouseButton::Left, cx.listener(|this, _, _, cx| {
                            cx.stop_propagation();
                            this.formula_bar_expanded = !this.formula_bar_expanded;
                            cx.notify();
                        }))
                        .tooltip({
                            move |_, cx| {
                                cx.new(|_| ExpandTooltip {
                                    bg: panel_bg,
                                    border: panel_border,
                                    ink: text_primary,
                                }).into()
                            }
                        })
                        .child(super::chevron::render(
                            if app.formula_bar_expanded { accent } else { text_muted },
                            1.0,
                            app.formula_bar_expanded,
                        ))
                )
        )
        // Note: Autocomplete, signature help, and error popups are rendered at the top level
        // in views/mod.rs to avoid being clipped by the formula bar's fixed height
}

/// Tooltip for formula bar expand button.
struct ExpandTooltip {
    bg: Hsla,
    border: Hsla,
    ink: Hsla,
}

impl Render for ExpandTooltip {
    fn render(&mut self, _window: &mut Window, _cx: &mut Context<Self>) -> impl IntoElement {
        div()
            .px_2()
            .py_1()
            .rounded_sm()
            .bg(self.bg)
            .border_1()
            .border_color(self.border)
            .text_size(px(11.0))
            .text_color(self.ink)
            .child("Expand/collapse formula bar")
    }
}

/// Tooltip for frozen cell indicator — shows original formula and explanation.
struct FrozenTooltip {
    formula: String,
}

impl Render for FrozenTooltip {
    fn render(&mut self, _window: &mut Window, _cx: &mut Context<Self>) -> impl IntoElement {
        div()
            .px_2()
            .py_1()
            .rounded_sm()
            .bg(rgb(0x2d2d2d))
            .border_1()
            .border_color(rgb(0x3d3d3d))
            .text_size(px(11.0))
            .text_color(rgb(0xcccccc))
            .max_w(px(350.0))
            .flex()
            .flex_col()
            .gap(px(2.0))
            .child(
                div()
                    .text_color(hsla(0.1, 0.8, 0.65, 1.0))
                    .font_weight(FontWeight::MEDIUM)
                    .child("Frozen (Excel cached result)")
            )
            .child(
                div()
                    .text_color(rgb(0x999999))
                    .font_family("monospace")
                    .child(self.formula.clone())
            )
    }
}

/// Tooltip for fx button.
struct FxTooltip;

impl Render for FxTooltip {
    fn render(&mut self, _window: &mut Window, _cx: &mut Context<Self>) -> impl IntoElement {
        div()
            .px_2()
            .py_1()
            .rounded_sm()
            .bg(rgb(0x2d2d2d))
            .border_1()
            .border_color(rgb(0x3d3d3d))
            .text_size(px(11.0))
            .text_color(rgb(0xcccccc))
            .child("Insert function")
    }
}

/// Extract the first function from a formula for hover documentation
fn extract_first_function(formula: &str) -> Option<&'static crate::formula_context::FunctionInfo> {
    use crate::formula_context::{tokenize_for_highlight, TokenType, get_function};

    if !formula.starts_with('=') {
        return None;
    }

    let tokens = tokenize_for_highlight(formula);

    for (range, token_type) in tokens {
        if token_type == TokenType::Function {
            let func_name = &formula[range];
            return get_function(func_name);
        }
    }

    None
}

/// Build the formula content with syntax highlighting
fn build_formula_content(app: &Spreadsheet, window: &Window, raw_value: &str, editing: bool, scroll_x: f32, selection_bg: Hsla) -> AnyElement {
    let text_primary = app.token(TokenKey::TextPrimary);

    // Check if we have a selection to render
    let has_selection = editing && app.edit_selection_anchor.is_some();
    let selection_range = if has_selection {
        let anchor = app.edit_selection_anchor.unwrap();
        let cursor = app.edit_cursor;
        Some((anchor.min(cursor), anchor.max(cursor)))
    } else {
        None
    };

    // Only highlight formulas (starting with '=')
    if !raw_value.starts_with('=') {
        // Plain text - caret/selection drawn as overlay, not injected
        let text_str = raw_value.to_string();
        let text_shared: SharedString = text_str.clone().into();
        let text_len = text_shared.len();

        // Shape text once for both selection and caret positioning
        let shaped = window.text_system().shape_line(
            text_shared.clone(),
            px(14.0), // Match .text_sm() which is typically 14px
            &[TextRun {
                len: text_len,
                font: Font::default(),
                color: Hsla::default(),
                background_color: None,
                underline: None,
                strikethrough: None,
            }],
            None,
        );

        return div()
            .relative()
            .overflow_hidden()
            // Selection background (rendered first, behind text)
            .when_some(selection_range, |d, (sel_start, sel_end)| {
                let sel_start = sel_start.min(text_len);
                let sel_end = sel_end.min(text_len);
                let sel_start_x: f32 = shaped.x_for_index(sel_start).into();
                let sel_end_x: f32 = shaped.x_for_index(sel_end).into();
                let visual_start_x = sel_start_x + scroll_x;
                let visual_end_x = sel_end_x + scroll_x;
                let sel_width = (visual_end_x - visual_start_x).max(0.0);

                d.child(
                    div()
                        .absolute()
                        .left(px(visual_start_x))
                        .top(px(2.0))
                        .w(px(sel_width))
                        .h(px(16.0))
                        .bg(selection_bg)
                )
            })
            .child(
                // Scrollable text container
                div()
                    .relative()
                    .left(px(scroll_x))
                    .text_color(text_primary)
                    .child(text_str)
            )
            .when(editing && app.caret_visible && !has_selection, |d| {
                // Draw caret overlay (only when no selection)
                let byte_index = app.edit_cursor.min(text_len);
                let caret_x: f32 = shaped.x_for_index(byte_index).into();
                let visual_caret_x = caret_x + scroll_x;

                d.child(
                    div()
                        .absolute()
                        .left(px(visual_caret_x))
                        .top(px(2.0))
                        .w(px(1.5))
                        .h(px(16.0))
                        .bg(text_primary)
                )
            })
            .into_any_element();
    }

    // Get syntax highlighting tokens
    let tokens = tokenize_for_highlight(raw_value);

    // Get theme colors for each token type
    let color_function = app.token(TokenKey::FormulaFunction);
    let color_cell_ref = app.token(TokenKey::FormulaCellRef);
    let color_number = app.token(TokenKey::FormulaNumber);
    let color_string = app.token(TokenKey::FormulaString);
    let color_boolean = app.token(TokenKey::FormulaBoolean);
    let color_operator = app.token(TokenKey::FormulaOperator);
    let color_parens = app.token(TokenKey::FormulaParens);
    let color_error = app.token(TokenKey::FormulaError);

    // Get formula refs for multi-color cell reference highlighting
    // Uses cached refs to avoid re-parsing on every render
    // When editing: use live formula_highlighted_refs (updated as user types)
    // When not editing: use cached refs (updated in render() when cell/formula changes)
    let formula_refs = if editing {
        &app.formula_highlighted_refs
    } else {
        &app.formula_bar_cache_refs
    };

    // Helper: find FormulaRef color for a token range (returns color if token overlaps a ref)
    let get_ref_color = |token_range: &std::ops::Range<usize>| -> Option<Hsla> {
        for fref in formula_refs {
            // Check if this token's range overlaps with the ref's text_range
            // For exact matches or containment
            if token_range.start >= fref.text_char_range.start && token_range.end <= fref.text_char_range.end {
                return Some(rgb(REF_COLORS[fref.color_index % 8]).into());
            }
        }
        None
    };

    // Map TokenType to color, with override for cell refs using FormulaRef colors
    let get_color = |token_type: &TokenType, token_range: &std::ops::Range<usize>| -> Hsla {
        match token_type {
            TokenType::Function => color_function,
            TokenType::CellRef | TokenType::Range | TokenType::Colon | TokenType::StructuredRef | TokenType::NamedRange => {
                // Use FormulaRef color if available, otherwise default
                get_ref_color(token_range).unwrap_or(color_cell_ref)
            }
            TokenType::Number => color_number,
            TokenType::String => color_string,
            TokenType::Boolean => color_boolean,
            TokenType::Operator | TokenType::Comparison | TokenType::Comma => color_operator,
            TokenType::Paren => color_parens,
            TokenType::Error => color_error,
            _ => text_primary,
        }
    };

    // Build text runs for styled text
    // Note: tokenizer returns char indices, but TextRun.len and string slicing use byte indices.
    // We track both: char indices for token/ref comparison, byte indices for slicing.
    let mut runs: Vec<TextRun> = Vec::new();
    let mut last_end_char = 0usize;  // Char index
    let mut last_end_byte = 0usize;  // Byte index

    // Caret is drawn as overlay, not injected into text
    // This preserves token spans for syntax highlighting
    // edit_cursor is a byte offset
    let cursor_byte = if editing { app.edit_cursor } else { usize::MAX };
    let show_caret = editing && app.caret_visible && app.edit_selection_anchor.is_none();

    // Use raw buffer - caret drawn separately
    let display_text: String = raw_value.to_string();

    let raw_char_count = raw_value.chars().count();

    // Process tokens and build runs
    // Token ranges are in char indices
    // Caret is drawn as overlay, so no cursor adjustments needed
    for (range, token_type) in &tokens {
        // Fill gap before this token (if any) with default color
        if range.start > last_end_char {
            let gap_start_byte = last_end_byte;
            let gap_end_byte = char_index_to_byte_offset(raw_value, range.start);
            let gap_text = &raw_value[gap_start_byte..gap_end_byte];
            let gap_len = gap_text.len();
            if gap_len > 0 {
                runs.push(TextRun {
                    len: gap_len,
                    font: Font::default(),
                    color: text_primary,
                    background_color: None,
                    underline: None,
                    strikethrough: None,
                });
            }
        }

        // Add this token's text run
        let token_start_byte = char_index_to_byte_offset(raw_value, range.start);
        let token_end_byte = char_index_to_byte_offset(raw_value, range.end);
        let token_text = &raw_value[token_start_byte..token_end_byte];
        let token_len = token_text.len();

        if token_len > 0 {
            runs.push(TextRun {
                len: token_len,
                font: Font::default(),
                color: get_color(token_type, range),
                background_color: None,
                underline: None,
                strikethrough: None,
            });
        }

        last_end_char = range.end;
        last_end_byte = token_end_byte;
    }

    // Handle remaining text after last token
    if last_end_char < raw_char_count {
        let remaining = &raw_value[last_end_byte..];
        let remaining_len = remaining.len();
        if remaining_len > 0 {
            runs.push(TextRun {
                len: remaining_len,
                font: Font::default(),
                color: text_primary,
                background_color: None,
                underline: None,
                strikethrough: None,
            });
        }
    }

    // Ensure runs cover the entire display text
    let total_run_len: usize = runs.iter().map(|r| r.len).sum();
    if total_run_len < display_text.len() {
        runs.push(TextRun {
            len: display_text.len() - total_run_len,
            font: Font::default(),
            color: text_primary,
            background_color: None,
            underline: None,
            strikethrough: None,
        });
    }

    // Debug assert: run lengths must sum to text length (prevents caret drift)
    debug_assert_eq!(
        runs.iter().map(|r| r.len).sum::<usize>(),
        display_text.len(),
        "TextRun lengths don't match text length"
    );

    // Span cap: if too many runs, fall back to plain text rendering
    // This prevents performance issues with extremely complex formulas
    if runs.len() > MAX_RENDER_NODES {
        #[cfg(debug_assertions)]
        eprintln!(
            "[formula_bar] Formula too complex to highlight: {} runs (max {})",
            runs.len(),
            MAX_RENDER_NODES
        );

        // Fall back to plain text rendering (same as non-formula path)
        let text_str = raw_value.to_string();
        let text_shared: SharedString = text_str.clone().into();
        let text_len = text_shared.len();

        let shaped = window.text_system().shape_line(
            text_shared.clone(),
            px(14.0),
            &[TextRun {
                len: text_len,
                font: Font::default(),
                color: Hsla::default(),
                background_color: None,
                underline: None,
                strikethrough: None,
            }],
            None,
        );

        return div()
            .relative()
            .overflow_hidden()
            .when_some(selection_range, |d, (sel_start, sel_end)| {
                let sel_start = sel_start.min(text_len);
                let sel_end = sel_end.min(text_len);
                let sel_start_x: f32 = shaped.x_for_index(sel_start).into();
                let sel_end_x: f32 = shaped.x_for_index(sel_end).into();
                let visual_start_x = sel_start_x + scroll_x;
                let visual_end_x = sel_end_x + scroll_x;
                let sel_width = (visual_end_x - visual_start_x).max(0.0);

                d.child(
                    div()
                        .absolute()
                        .left(px(visual_start_x))
                        .top(px(2.0))
                        .w(px(sel_width))
                        .h(px(16.0))
                        .bg(selection_bg)
                )
            })
            .child(
                div()
                    .relative()
                    .left(px(scroll_x))
                    .text_color(text_primary)
                    .child(text_str)
            )
            .when(editing && app.caret_visible && !has_selection, |d| {
                let byte_index = app.edit_cursor.min(text_len);
                let caret_x: f32 = shaped.x_for_index(byte_index).into();
                let visual_caret_x = caret_x + scroll_x;

                d.child(
                    div()
                        .absolute()
                        .left(px(visual_caret_x))
                        .top(px(2.0))
                        .w(px(1.5))
                        .h(px(16.0))
                        .bg(text_primary)
                )
            })
            .into_any_element();
    }

    // Build the styled text element
    let shared_text: SharedString = display_text.clone().into();
    let styled = StyledText::new(shared_text.clone()).with_runs(runs.clone());
    let text_len = display_text.len();

    // Shape text once for both selection and caret positioning
    let shaped = window.text_system().shape_line(
        shared_text,
        px(14.0), // Match .text_sm() which is typically 14px
        &runs,
        None,
    );

    // Render with selection background and/or caret overlay
    div()
        .relative()
        .overflow_hidden()
        // Selection background (rendered first, behind text)
        .when_some(selection_range, |d, (sel_start, sel_end)| {
            let sel_start = sel_start.min(text_len);
            let sel_end = sel_end.min(text_len);
            let sel_start_x: f32 = shaped.x_for_index(sel_start).into();
            let sel_end_x: f32 = shaped.x_for_index(sel_end).into();
            let visual_start_x = sel_start_x + scroll_x;
            let visual_end_x = sel_end_x + scroll_x;
            let sel_width = (visual_end_x - visual_start_x).max(0.0);

            d.child(
                div()
                    .absolute()
                    .left(px(visual_start_x))
                    .top(px(2.0))
                    .w(px(sel_width))
                    .h(px(16.0))
                    .bg(selection_bg)
            )
        })
        .child(
            // Scrollable text container
            div()
                .relative()
                .left(px(scroll_x))
                .child(styled)
        )
        .when(show_caret, |d| {
            // Draw caret overlay (only when no selection)
            let byte_index = cursor_byte.min(text_len);
            debug_assert!(app.edit_cursor <= text_len, "cursor {} > text.len {}", app.edit_cursor, text_len);
            debug_assert!(display_text.is_char_boundary(byte_index), "cursor not on char boundary");

            let caret_x: f32 = shaped.x_for_index(byte_index).into();
            let visual_caret_x = caret_x + scroll_x;

            d.child(
                div()
                    .absolute()
                    .left(px(visual_caret_x))
                    .top(px(2.0))
                    .w(px(1.5))
                    .h(px(16.0))
                    .bg(text_primary)
            )
        })
        .into_any_element()
}

/// Render the autocomplete dropdown popup
pub fn render_autocomplete_popup(
    suggestions: &[crate::autocomplete::AutocompleteEntry],
    selected_index: usize,
    popup_x: f32,
    popup_y: f32,
    panel_bg: Hsla,
    panel_border: Hsla,
    text_primary: Hsla,
    text_muted: Hsla,
    accent: Hsla,
    cx: &mut Context<Spreadsheet>,
) -> impl IntoElement {
    let max_visible = 8;
    let first = selected_index.saturating_sub(max_visible - 1);
    let visible_items = suggestions.iter().enumerate().skip(first).take(max_visible);

    div()
        .absolute()
        .occlude()
        .top(px(popup_y))
        .left(px(popup_x))
        .w(px(380.0))
        .max_h(px((max_visible as f32) * 22.0 + 2.0))
        .bg(panel_bg)
        .border_1()
        .border_color(panel_border)
        .rounded(px(2.0))
        .overflow_hidden()
        .children(
            visible_items.map(|(idx, entry)| {
                let is_selected = idx == selected_index;
                render_autocomplete_item(
                    entry,
                    idx,
                    is_selected,
                    text_primary,
                    text_muted,
                    accent,
                    cx,
                )
            })
        )
}

/// Render a single autocomplete item — terminal-style.
///
/// Non-selected: just the function name (max density).
/// Selected: name + inline signature (contextual detail).
/// Custom functions: right-aligned dim "custom" tag.
fn render_autocomplete_item(
    entry: &crate::autocomplete::AutocompleteEntry,
    idx: usize,
    is_selected: bool,
    text_primary: Hsla,
    text_muted: Hsla,
    accent: Hsla,
    cx: &mut Context<Spreadsheet>,
) -> impl IntoElement {
    // Selection: ~7% accent tint — confident but restrained
    let bg_color = if is_selected {
        Hsla { a: 0.07, ..accent }
    } else {
        hsla(0.0, 0.0, 0.0, 0.0)
    };

    let func_name = entry.name().to_string();
    let is_custom = entry.is_custom();

    // Signature only shown for the selected row
    let signature: Option<String> = if is_selected {
        match entry {
            crate::autocomplete::AutocompleteEntry::BuiltIn(func) => {
                let sig = func.signature;
                if sig.len() > 44 {
                    Some(format!("{}…", &sig[..42]))
                } else {
                    Some(sig.to_string())
                }
            }
            crate::autocomplete::AutocompleteEntry::Custom { .. } => None,
            crate::autocomplete::AutocompleteEntry::Table(s) => Some(s.detail.clone()),
        }
    } else {
        None
    };

    // Name: slightly brighter when selected
    let name_color = if is_selected { text_primary } else { text_muted };

    let mut row = div()
        .flex()
        .items_center()
        .flex_1()
        .overflow_hidden()
        .child(
            div()
                .text_color(name_color)
                .text_size(px(12.0))
                .font_family("monospace")
                .font_weight(if is_selected { FontWeight::MEDIUM } else { FontWeight::NORMAL })
                .child(func_name)
        );

    if let Some(sig) = signature {
        let sig_color = Hsla { a: text_muted.a * 0.55, ..text_muted };
        row = row.child(
            div()
                .ml_2()
                .text_color(sig_color)
                .text_size(px(11.0))
                .font_family("monospace")
                .overflow_hidden()
                .child(sig)
        );
    }

    if is_custom {
        row = row.child(
            div()
                .ml_auto()
                .pl_2()
                .flex_shrink_0()
                .text_color(hsla(0.55, 0.3, 0.50, 0.40))
                .text_size(px(10.0))
                .font_family("monospace")
                .child("custom")
        );
    }

    let base = div()
        .id(ElementId::NamedInteger("ac".into(), idx as u64))
        .flex()
        .items_center()
        .h(px(22.0))
        .cursor_pointer()
        .bg(bg_color)
        .hover(|s| {
            if is_selected {
                s
            } else {
                s.bg(hsla(0.0, 0.0, 1.0, 0.03))
            }
        })
        .on_mouse_down(MouseButton::Left, cx.listener(move |this, _, _, cx| {
            cx.stop_propagation();
            this.autocomplete_selected = idx;
            this.autocomplete_accept(cx);
        }));

    // Selected: 2px accent left rail + slightly less left padding to compensate
    // Non-selected: uniform padding, no rail
    if is_selected {
        base
            .border_l_2()
            .border_color(accent)
            .pl(px(6.0))
            .pr_2()
            .child(row)
    } else {
        base
            .px_2()
            .child(row)
    }
}

/// Render the signature help tooltip
pub fn render_signature_help(
    sig_info: &crate::app::SignatureHelpInfo,
    popup_x: f32,
    popup_y: f32,
    panel_bg: Hsla,
    panel_border: Hsla,
    text_primary: Hsla,
    text_muted: Hsla,
    accent: Hsla,
) -> impl IntoElement {
    let func = sig_info.function;
    let current_arg = sig_info.current_arg;
    let params = func.parameters;

    // Build parameter list with current arg highlighted
    let param_elements: Vec<_> = params.iter().enumerate().map(|(idx, param)| {
        let is_current = idx == current_arg;
        let text_color = if is_current { accent } else { text_muted };
        let font_weight = if is_current { FontWeight::BOLD } else { FontWeight::NORMAL };

        let param_text = if param.optional {
            format!("[{}]", param.name)
        } else if param.repeatable {
            format!("{}...", param.name)
        } else {
            param.name.to_string()
        };

        div()
            .text_color(text_color)
            .text_size(px(12.0))
            .font_weight(font_weight)
            .child(param_text)
    }).collect();

    // Get current parameter description if available
    let current_param_desc = params.get(current_arg).map(|p| p.description);

    // Terminal-style: flat, monospace, minimal chrome — matches autocomplete popup
    div()
        .absolute()
        .top(px(popup_y))
        .left(px(popup_x))
        .bg(panel_bg)
        .border_1()
        .border_color(panel_border)
        .rounded(px(2.0))
        .px_2()
        .py(px(3.0))
        .max_w(px(420.0))
        .flex()
        .flex_col()
        .gap(px(2.0))
        .font_family("monospace")
        // Function signature line
        .child(
            div()
                .flex()
                .items_center()
                .gap(px(1.0))
                .child(
                    div()
                        .text_color(text_primary)
                        .text_size(px(12.0))
                        .font_weight(FontWeight::MEDIUM)
                        .child(format!("{}(", func.name))
                )
                .children(
                    param_elements.into_iter().enumerate().map(|(idx, elem)| {
                        if idx > 0 {
                            div()
                                .flex()
                                .items_center()
                                .child(
                                    div()
                                        .text_color(text_muted)
                                        .text_size(px(12.0))
                                        .child(", ")
                                )
                                .child(elem)
                        } else {
                            div().flex().child(elem)
                        }
                    })
                )
                .child(
                    div()
                        .text_color(text_primary)
                        .text_size(px(12.0))
                        .child(")")
                )
        )
        // Current parameter description — single muted line
        .when_some(current_param_desc, |parent, desc| {
            parent.child(
                div()
                    .text_color(Hsla { a: text_muted.a * 0.7, ..text_muted })
                    .text_size(px(11.0))
                    .child(desc)
            )
        })
}

/// Render the error banner
pub fn render_error_banner(
    error_info: &crate::app::FormulaErrorInfo,
    popup_x: f32,
    popup_y: f32,
    error_bg: Hsla,
    error_text: Hsla,
    panel_border: Hsla,
) -> impl IntoElement {
    div()
        .absolute()
        .top(px(popup_y))
        .left(px(popup_x))
        .bg(error_bg)
        .border_1()
        .border_color(panel_border)
        .rounded(px(2.0))
        .px_2()
        .py(px(3.0))
        .max_w(px(380.0))
        .flex()
        .items_center()
        .gap_1()
        .font_family("monospace")
        .child(
            div()
                .text_color(error_text)
                .text_size(px(12.0))
                .font_weight(FontWeight::BOLD)
                .child("!")
        )
        .child(
            div()
                .text_color(error_text)
                .text_size(px(11.0))
                .child(error_info.message.clone())
        )
}

/// Render the hover documentation popup for a function
pub fn render_hover_docs(
    top: f32,
    func: &'static crate::formula_context::FunctionInfo,
    panel_bg: Hsla,
    panel_border: Hsla,
    text_primary: Hsla,
    text_muted: Hsla,
    accent: Hsla,
) -> impl IntoElement {
    let params = func.parameters;

    // Build parameter descriptions
    let param_descs: Vec<_> = params.iter().map(|param| {
        let name = if param.optional {
            format!("[{}]", param.name)
        } else if param.repeatable {
            format!("{}...", param.name)
        } else {
            param.name.to_string()
        };
        (name, param.description)
    }).collect();

    // Position below the formula bar — flat, terminal-style
    div()
        .absolute()
        .top(px(top))
        .left(px(90.0))
        .bg(panel_bg)
        .border_1()
        .border_color(panel_border)
        .rounded(px(2.0))
        .px_2()
        .py(px(4.0))
        .max_w(px(420.0))
        .flex()
        .flex_col()
        .gap_2()
        // Function name header
        .child(
            div()
                .flex()
                .items_center()
                .gap_2()
                .child(
                    div()
                        .text_color(accent)
                        .text_size(px(14.0))
                        .font_weight(FontWeight::BOLD)
                        .child(func.name)
                )
        )
        // Signature
        .child(
            div()
                .text_color(text_primary)
                .text_size(px(12.0))
                .font_family("monospace")
                .child(func.signature)
        )
        // Description
        .child(
            div()
                .text_color(text_muted)
                .text_size(px(12.0))
                .child(func.description)
        )
        // Parameter list
        .when(!param_descs.is_empty(), |parent| {
            parent.child(
                div()
                    .flex()
                    .flex_col()
                    .gap_1()
                    .mt_1()
                    .border_t_1()
                    .border_color(panel_border)
                    .pt_2()
                    .children(
                        param_descs.into_iter().map(|(name, desc)| {
                            div()
                                .flex()
                                .flex_col()
                                .gap(px(1.0))
                                .child(
                                    div()
                                        .text_color(text_primary)
                                        .text_size(px(11.0))
                                        .font_weight(FontWeight::MEDIUM)
                                        .child(name)
                                )
                                .child(
                                    div()
                                        .text_color(text_muted)
                                        .text_size(px(10.0))
                                        .pl_2()
                                        .child(desc)
                                )
                        })
                    )
            )
        })
}
