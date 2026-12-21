use gpui::*;
use gpui::StyledText;
use gpui::prelude::FluentBuilder;
use crate::app::{Spreadsheet, NUM_COLS, NUM_ROWS, REF_COLORS};
use crate::fill::{FILL_HANDLE_BORDER, FILL_HANDLE_HIT_SIZE, FILL_HANDLE_VISUAL_SIZE, FILL_HANDLE_HOVER_GLOW, FILL_HANDLE_INWARD_OVERLAP};
use crate::formula_refs::RefKey;
use crate::mode::Mode;
use crate::review_mode::{ReviewEndpoint, review_proposal_color};
use crate::settings::{user_settings, Setting};
use crate::split_view::SplitSide;
use crate::theme::TokenKey;
use crate::trace::TraceRole;
use crate::workbook_view::WorkbookViewState;
use super::headers::render_row_header;
use super::formula_bar;
use visigrid_engine::cell::{max_border, Alignment, CellBorder, CellStyle, VerticalAlignment};
use visigrid_engine::formula::eval::Value;
use visigrid_engine::operation_plan::{ChangeCause, ChangeKind};
use visigrid_engine::sheet::Sheet;

/// Create a non-interactive overlay div (absolute-positioned, full cell coverage).
///
/// In gpui, elements without `.id()` do not participate in hit-testing and cannot
/// intercept mouse events. This helper enforces that contract: callers style the
/// returned `Div` but must **never** add `.id()` to it, or it will steal clicks
/// from the cell underneath.
///
/// Used for: user border overlays, trace path overlays, and any visual-only layer
/// that must not interfere with selection, drag, or editing.
fn non_interactive_overlay() -> Div {
    div()
        .absolute()
        .inset_0()
}

#[derive(Clone, Copy)]
enum Edge { Right, Bottom }

/// A cell's bottom or right edge border, taking merges into account: a cell
/// inside a merge contributes the merge's edge only when it's on that edge.
fn edge_of(sheet: &Sheet, row: usize, col: usize, edge: Edge) -> CellBorder {
    match sheet.get_merge(row, col) {
        Some(m) => {
            let (_, right, bottom, _) = sheet.resolve_merge_borders(m);
            match edge {
                Edge::Bottom if row == m.end.0 => bottom,
                Edge::Right if col == m.end.1 => right,
                _ => CellBorder::default(),
            }
        }
        None => {
            let format = sheet.get_format(row, col);
            match edge {
                Edge::Bottom => format.border_bottom,
                Edge::Right => format.border_right,
            }
        }
    }
}

/// Resolve regular-cell border ownership from an immutable review snapshot.
/// Merged-cell borders are owned by the frozen merge overlay instead.
fn frozen_cell_user_borders(
    sheet: &Sheet,
    row: usize,
    col: usize,
    boundary_bottom: bool,
    boundary_right: bool,
) -> (CellBorder, CellBorder, CellBorder, CellBorder) {
    let none = CellBorder::default();
    let own = sheet.get_format(row, col);
    let top = max_border(
        own.border_top,
        if row > 0 {
            sheet.get_format(row - 1, col).border_bottom
        } else {
            none
        },
    );
    let left = max_border(
        own.border_left,
        if col > 0 {
            sheet.get_format(row, col - 1).border_right
        } else {
            none
        },
    );
    let bottom = if boundary_bottom {
        max_border(
            own.border_bottom,
            if row + 1 < NUM_ROWS {
                sheet.get_format(row + 1, col).border_top
            } else {
                none
            },
        )
    } else {
        none
    };
    let right = if boundary_right {
        max_border(
            own.border_right,
            if col + 1 < NUM_COLS {
                sheet.get_format(row, col + 1).border_left
            } else {
                none
            },
        )
    } else {
        none
    };
    (top, right, bottom, left)
}

/// Get the view state for a specific pane.
/// - `None` or `Some(SplitSide::Left)` → main view_state
/// - `Some(SplitSide::Right)` → split_pane.view_state (falls back to main if no split)
fn get_pane_view_state(app: &Spreadsheet, pane_side: Option<SplitSide>) -> &WorkbookViewState {
    match pane_side {
        None | Some(SplitSide::Left) => &app.view_state,
        Some(SplitSide::Right) => app.split_pane.as_ref()
            .map(|p| &p.view_state)
            .unwrap_or(&app.view_state),
    }
}

/// Check if a cell is selected based on the pane's view state.
fn is_selected_in_pane(
    view_state: &WorkbookViewState,
    row: usize,
    col: usize,
) -> bool {
    view_state.is_selected(row, col)
}

/// Get selection borders for a cell based on pane view state.
/// Returns (top, right, bottom, left) indicating which edges need borders.
pub(super) fn selection_borders_for_pane(
    view_state: &WorkbookViewState,
    row: usize,
    col: usize,
) -> (bool, bool, bool, bool) {
    // Check if this cell is selected
    if !view_state.is_selected(row, col) {
        return (false, false, false, false);
    }

    // Only draw borders on selection edges (not interior cell boundaries)
    let above_selected = row > 0 && view_state.is_selected(row - 1, col);
    let below_selected = view_state.is_selected(row + 1, col);
    let left_selected = col > 0 && view_state.is_selected(row, col - 1);
    let right_selected = view_state.is_selected(row, col + 1);

    (
        !above_selected, // top: draw if cell above is NOT selected
        !right_selected, // right: draw if cell to right is NOT selected
        !below_selected, // bottom: draw if cell below is NOT selected
        !left_selected,  // left: draw if cell to left is NOT selected
    )
}

/// Get selection range from view state
fn selection_range_for_pane(view_state: &WorkbookViewState) -> ((usize, usize), (usize, usize)) {
    view_state.primary_range()
}

/// Render the main cell grid with freeze pane support
///
/// When frozen_rows > 0 or frozen_cols > 0, renders 4 regions:
/// 1. Frozen corner (top-left, never scrolls)
/// 2. Frozen rows (top, scrolls horizontally only)
/// 3. Frozen cols (left, scrolls vertically only)
/// 4. Main grid (scrolls both directions)
///
/// The `pane_side` parameter specifies which split pane is being rendered:
/// - `None` = no split view, use main view_state
/// - `Some(SplitSide::Left)` = left pane, use main view_state
/// - `Some(SplitSide::Right)` = right pane, use split_pane.view_state
pub fn render_grid(
    app: &mut Spreadsheet,
    window: &Window,
    cx: &mut Context<Spreadsheet>,
    pane_side: Option<SplitSide>,
) -> AnyElement {
    if !app.limited_grid.enabled {
        return render_grid_cells(app, window, cx, pane_side).into_any_element();
    }
    let view = get_pane_view_state(app, pane_side);
    let rows = app.pane_rows(view);
    let cols = app.pane_cols(view);
    let end_y = rows.frozen.iter().chain(&rows.body).map(|s| s.offset + s.size).fold(0.0_f32, f32::max);
    let end_x = cols.frozen.iter().chain(&cols.body).map(|s| s.offset + s.size).fold(0.0_f32, f32::max);
    let last_row = rows.body.last().or(rows.frozen.last()).map_or(0, |s| s.index + 1);
    let last_col = cols.body.last().or(cols.frozen.last()).map_or(0, |s| s.index + 1);
    let bottom = crate::formatting::plan::visible_rows(&app.row_view, app.display_hidden_rows(), last_row, app.grid_rows() - 1)
        .next().is_none();
    let right = (last_col..app.grid_cols()).all(|c| app.is_col_hidden(c));
    let width = app.metrics.header_w + end_x;
    let bg = app.token(TokenKey::AppBg);
    let strip_bg = app.token(TokenKey::HeaderBg);
    let text = app.token(TokenKey::TextMuted);
    let strip = |id: &'static str, x: f32, y: f32, w: f32, h: f32, add_rows: usize, add_cols: usize, cx: &mut Context<Spreadsheet>| {
        div().id(id).debug_selector(move || match pane_side {
            Some(SplitSide::Left) => format!("{id}-left"),
            Some(SplitSide::Right) => format!("{id}-right"),
            None => id.into(),
        }).absolute().left(px(x)).top(px(y)).w(px(w)).h(px(h))
            .bg(strip_bg).text_color(text).flex().items_center().justify_center().cursor_pointer()
            .child("+")
            .on_mouse_down(MouseButton::Left, cx.listener(move |app, _, _, cx| {
                cx.stop_propagation();
                if app.mode.is_editing() { app.commit_pending_edit(cx); }
                if !app.mode.is_editing() { app.grow_grid(add_rows, add_cols, cx); }
            }))
            .on_mouse_down(MouseButton::Right, cx.listener(|app, event: &MouseDownEvent, _, cx| {
                cx.stop_propagation(); app.show_context_menu(crate::app::ContextMenuKind::GridEdge, event.position, cx);
            }))
    };
    let cells = render_grid_cells(app, window, cx, pane_side);
    // Split-pane parents use block layout. Absolute grid/strip children do not
    // contribute intrinsic height, so explicitly fill the pane in that case.
    div().flex_1().h_full().relative().overflow_hidden().bg(bg)
        .debug_selector(move || match pane_side {
            Some(SplitSide::Left) => "limited-grid-left".into(),
            Some(SplitSide::Right) => "limited-grid-right".into(),
            None => "limited-grid".into(),
        })
        .child(div().absolute().left_0().top_0().w(px(width)).h(px(end_y)).flex().flex_col().overflow_hidden().child(cells))
        .when(bottom, |d| d.child(strip("grid-add-row", 0., end_y, width, 22., 1, 0, cx)))
        .when(right, |d| d.child(strip("grid-add-col", width, 0., 22., end_y, 0, 1, cx)))
        .when(bottom && right, |d| d.child(strip("grid-add-both", width, end_y, 22., 22., 1, 1, cx)))
        .into_any_element()
}

fn render_grid_cells(
    app: &mut Spreadsheet,
    window: &Window,
    cx: &mut Context<Spreadsheet>,
    pane_side: Option<SplitSide>,
) -> impl IntoElement {
    // Verify cached_sheet_id is in sync (debug builds only)
    // This catches desync bugs early - if this fires, a code path changed
    // the active sheet without calling update_cached_sheet_id().
    app.debug_assert_sheet_cache_sync(cx);

    // Get view state based on which pane we're rendering
    let view_state = get_pane_view_state(app, pane_side);
    let scroll_col = view_state.scroll_col.max(view_state.frozen_cols);
    let frozen_rows = view_state.frozen_rows;
    let frozen_cols = view_state.frozen_cols;

    // Suppress cell editor overlay when on a cross-sheet ref-picking sheet
    let on_formula_home_sheet = app.formula_home_sheet
        .map(|home| app.formula_ref_sheet.is_none() || home == app.wb(cx).active_sheet_index())
        .unwrap_or(true);
    let editing = app.mode.is_editing() && on_formula_home_sheet;
    let edit_value = app.edit_value.clone();
    let row_panes = app.pane_rows(view_state);
    let col_panes = app.pane_cols(view_state);
    let total_visible_rows = row_panes.body.len();
    let total_visible_cols = col_panes.body.len();

    // Read show_gridlines from global settings
    let show_gridlines = match &user_settings(cx).appearance.show_gridlines {
        Setting::Value(v) => *v,
        Setting::Inherit => true, // Default to showing gridlines
    };

    // Calculate scrollable region dimensions
    let scrollable_visible_rows = row_panes.body.len();
    let scrollable_visible_cols = col_panes.body.len();

    // Resolve this frame once in view-slot coordinates, skipping both filter
    // and manual hiding. Keep the next row for shared bottom-edge ownership.
    let frame_rows = app.displayed_rows(view_state.scroll_row.max(frozen_rows), scrollable_visible_rows + 1, cx);
    let frame_above = frame_rows.first().and_then(|&(slot, _)|
        crate::pane_layout::row_neighbors(&app.row_view, app.display_hidden_rows(), slot).0);

    // Get divider color for freeze pane separators
    let divider_color = app.token(TokenKey::FreezeDivider);

    // No freeze panes - simple single-region rendering
    if frozen_rows == 0 && frozen_cols == 0 {
        return div()
            .flex_1()
            .overflow_hidden()
            .relative()  // Enable absolute positioning for popup overlay
            .child(
                div()
                    .flex()
                    .flex_col()
                    .children(
                        (0..total_visible_rows).filter_map(|screen_row| {
                            // Get the view_row and data_row for this screen position
                            // This respects both sort order AND filter visibility
                            let at = screen_row;
                            let (view_row, data_row) = *frame_rows.get(at)?;
                            let row_above = at.checked_sub(1).and_then(|j| frame_rows.get(j)).map(|&(_, d)| d).or(frame_above);
                            let row_below = frame_rows.get(at + 1).map(|&(_, d)| d);
                            let is_last_visible_row = screen_row == total_visible_rows - 1;
                            Some(render_row(
                                view_row,
                                data_row,
                                row_above,
                                row_below,
                                scroll_col,
                                total_visible_cols,
                                view_state,
                                pane_side,
                                editing,
                                &edit_value,
                                show_gridlines,
                                is_last_visible_row,
                                app,
                                window,
                                cx,
                            ))
                        })
                    )
            )
            // Merge overlays - unified merged cells drawn above cell grid
            .child(render_merge_overlays(app, window, cx, pane_side))
            // Text spill overlay - draws overflowing text above cell backgrounds
            .child(render_text_spill_overlay(app, window, cx, pane_side))
            // Dashed borders overlay for formula references (above cells, below popups)
            .child(render_formula_ref_borders(app, pane_side))
            // Dashed border overlay for copy/cut visual range
            .child(render_clipboard_border(app, cx, pane_side))
            // Popup overlay layer - positioned relative to grid, not window chrome
            .child(render_popup_overlay(app, cx))
            // Debug: draw 1px reference lines to verify pixel alignment (Cmd+Alt+Shift+G).
            // Red line at x=0 (grid origin), green line at first cell boundary.
            // If these shimmer while scrolling, the origin or cell widths are fractional.
            .when(app.debug_grid_alignment, |d| {
                let first_col_w = app.metrics.col_width(app.col_width(scroll_col));
                d.child(
                    div().absolute().left_0().top_0().w(px(1.0)).h_full()
                        .bg(gpui::rgb(0xff0000))
                ).child(
                    div().absolute().left(px(first_col_w + app.metrics.header_w)).top_0().w(px(1.0)).h_full()
                        .bg(gpui::rgb(0x00ff00))
                )
            })
            .into_any_element();
    }

    // Get metrics for scaled dimensions
    let metrics = &app.metrics;

    // Freeze panes active - render 4 regions
    div()
        .flex_1()
        .overflow_hidden()
        .relative()  // Enable absolute positioning for popup overlay
        .flex()
        .flex_col()
        // Top section: frozen corner + frozen rows
        .when(frozen_rows > 0, |d| {
            d.child(
                div()
                    .flex()
                    .flex_col()
                    .flex_shrink_0()
                    .children(
                        row_panes.frozen.iter().map(|slot| {
                            let view_row = slot.index;
                            let data_row = app.view_to_data(view_row, cx);
                            let row_height = slot.size;
                            let (row_above, row_below) = crate::pane_layout::row_neighbors(&app.row_view, app.display_hidden_rows(), view_row);
                            div()
                                .flex()
                                .flex_shrink_0()
                                .h(px(row_height))
                                // Row header for frozen row
                                .child(render_row_header(app, view_row, cx))
                                // Frozen corner cells (cols 0..frozen_cols)
                                // No viewport boundary edges — dividers separate from scrollable regions
                                .when(frozen_cols > 0, |d| {
                                    d.children(
                                        col_panes.frozen.iter().filter_map(|slot| {
                                            let col = slot.index;
                                            if app.is_col_hidden(col) { return None; }
                                            let col_width = metrics.col_width(app.col_width(col));
                                            Some(render_cell(view_row, data_row, row_above, row_below, col, col_width, row_height, view_state, pane_side, editing, &edit_value, show_gridlines, false, false, app, window, cx))
                                        })
                                    )
                                })
                                // Vertical divider after frozen cols (1px stays constant)
                                .when(frozen_cols > 0, |d| {
                                    d.child(
                                        div()
                                            .w(px(1.0))
                                            .h_full()
                                            .flex_shrink_0()
                                            .bg(divider_color)
                                    )
                                })
                                // Frozen row cells (cols scroll_col..scroll_col+scrollable_visible_cols)
                                // Right boundary at viewport edge; no bottom boundary (divider below)
                                .children(
                                    (0..scrollable_visible_cols).filter_map(|visible_col| {
                                        let col = app.nth_visible_col(visible_col, scroll_col)?;
                                        let col_width = metrics.col_width(app.col_width(col));
                                        let is_last_col = visible_col == scrollable_visible_cols - 1;
                                        Some(render_cell(view_row, data_row, row_above, row_below, col, col_width, row_height, view_state, pane_side, editing, &edit_value, show_gridlines, false, is_last_col, app, window, cx))
                                    })
                                )
                        })
                    )
            )
            // Horizontal divider after frozen rows (1px stays constant)
            .child(
                div()
                    .w_full()
                    .h(px(1.0))
                    .flex_shrink_0()
                    .bg(divider_color)
            )
        })
        // Bottom section: frozen cols + main grid
        .child(
            div()
                .flex_1()
                .overflow_hidden()
                .child(
                    div()
                        .flex()
                        .flex_col()
                        .children(
                            (0..scrollable_visible_rows).filter_map(|screen_row| {
                                // Get the view_row and data_row for this screen position
                                // Account for frozen rows + scroll position in visible index
                                let at = screen_row;
                                let (view_row, data_row) = *frame_rows.get(at)?;
                                let row_above = at.checked_sub(1).and_then(|j| frame_rows.get(j)).map(|&(_, d)| d).or(frame_above);
                                let row_below = frame_rows.get(at + 1).map(|&(_, d)| d);
                                let row_height = row_panes.body[screen_row].size;
                                let is_last_row = screen_row == scrollable_visible_rows - 1;
                                Some(div()
                                    .flex()
                                    .flex_shrink_0()
                                    .h(px(row_height))
                                    // Row header
                                    .child(render_row_header(app, view_row, cx))
                                    // Frozen column cells (cols 0..frozen_cols)
                                    // Bottom boundary at viewport edge; no right boundary (divider separates)
                                    .when(frozen_cols > 0, |d| {
                                        d.children(
                                            col_panes.frozen.iter().filter_map(|slot| {
                                            let col = slot.index;
                                                if app.is_col_hidden(col) { return None; }
                                                let col_width = metrics.col_width(app.col_width(col));
                                                Some(render_cell(view_row, data_row, row_above, row_below, col, col_width, row_height, view_state, pane_side, editing, &edit_value, show_gridlines, is_last_row, false, app, window, cx))
                                            })
                                        )
                                    })
                                    // Vertical divider after frozen cols (1px stays constant)
                                    .when(frozen_cols > 0, |d| {
                                        d.child(
                                            div()
                                                .w(px(1.0))
                                                .h_full()
                                                .flex_shrink_0()
                                                .bg(divider_color)
                                        )
                                    })
                                    // Main grid cells — both bottom and right boundary at viewport edge
                                    .children(
                                        (0..scrollable_visible_cols).filter_map(|visible_col| {
                                            let col = app.nth_visible_col(visible_col, scroll_col)?;
                                            let col_width = metrics.col_width(app.col_width(col));
                                            let is_last_col = visible_col == scrollable_visible_cols - 1;
                                            Some(render_cell(view_row, data_row, row_above, row_below, col, col_width, row_height, view_state, pane_side, editing, &edit_value, show_gridlines, is_last_row, is_last_col, app, window, cx))
                                        })
                                    ))
                            })
                        )
                )
        )
        // Merge overlays - unified merged cells drawn above cell grid
        .child(render_merge_overlays(app, window, cx, pane_side))
        // Text spill overlay - draws overflowing text above cell backgrounds
        .child(render_text_spill_overlay(app, window, cx, pane_side))
        // Dashed borders overlay for formula references (above cells, below popups)
        .child(render_formula_ref_borders(app, pane_side))
        // Dashed border overlay for copy/cut visual range
        .child(render_clipboard_border(app, cx, pane_side))
        // Popup overlay layer - positioned relative to grid, not window chrome
        .child(render_popup_overlay(app, cx))
        .into_any_element()
}

fn render_row(
    view_row: usize,
    data_row: usize,
    row_above: Option<usize>,
    row_below: Option<usize>,
    scroll_col: usize,
    visible_cols: usize,
    view_state: &WorkbookViewState,
    pane_side: Option<SplitSide>,
    editing: bool,
    edit_value: &str,
    show_gridlines: bool,
    is_last_visible_row: bool,
    app: &Spreadsheet,
    window: &Window,
    cx: &mut Context<Spreadsheet>,
) -> impl IntoElement {
    // Use scaled dimensions for rendering (use view_row for consistent row heights)
    let row_height = app.displayed_row_height(view_row);

    div()
        .flex()
        .flex_shrink_0()
        .h(px(row_height))
        .child(render_row_header(app, view_row, cx))
        .children(
            (0..visible_cols).filter_map(|visible_col| {
                let col = app.nth_visible_col(visible_col, scroll_col)?;
                let col_width = app.metrics.col_width(app.col_width(col));
                let is_last_visible_col = visible_col == visible_cols - 1;
                // view_row for selection/display, data_row for cell data access
                Some(render_cell(view_row, data_row, row_above, row_below, col, col_width, row_height, view_state, pane_side, editing, edit_value, show_gridlines, is_last_visible_row, is_last_visible_col, app, window, cx))
            })
        )
}

/// `row_above` / `row_below`: the data rows displayed directly above and
/// below this one. Under a sort or filter (or hidden rows) these aren't
/// the next rows in storage, and shared edges (borders, gridlines, style perimeters)
/// belong to whatever is on screen next to the cell.
fn render_cell(
    view_row: usize,
    data_row: usize,
    row_above: Option<usize>,
    row_below: Option<usize>,
    col: usize,
    col_width: f32,
    _row_height: f32,
    view_state: &WorkbookViewState,
    pane_side: Option<SplitSide>,
    editing: bool,
    edit_value: &str,
    show_gridlines: bool,
    is_last_visible_row: bool,
    is_last_visible_col: bool,
    app: &Spreadsheet,
    window: &Window,
    cx: &mut Context<Spreadsheet>,
) -> AnyElement {
    // Selection uses view_row (what user sees/clicks)
    // Use pane-specific view state for selection checks
    let is_selected = is_selected_in_pane(view_state, view_row, col);
    let is_active = view_state.active_cell() == (view_row, col);
    let is_editing = editing && is_active;
    let is_formula_ref = app.is_formula_ref(view_row, col);
    let formula_ref_color = app.formula_ref_color(view_row, col);  // Color index for multi-color refs
    let is_active_ref_target = app.is_active_ref_target(view_row, col);  // Live ref navigation target
    let is_inspector_hover = app.inspector_hover_cell == Some((view_row, col));  // Hover highlight from inspector

    // Check if cell is in trace path (Phase 3.5b)
    let sheet_id = app.sheet(cx).id;
    let review_change = app.review_change_at_source(sheet_id, data_row, col);
    let review_kind = review_change.map(|change| change.kind);
    let review_cause = review_change.map(|change| change.cause);
    let review_row_deleted = app.review_row_is_deleted(sheet_id, data_row);
    let review_is_focused = app.review_mode.as_ref().is_some_and(|state| {
        state.focused_cell().is_some_and(|(row, focused_col)| {
            row == data_row && (focused_col == col || (review_row_deleted && col == 0))
        })
    });
    let review_endpoint = app
        .review_mode
        .as_ref()
        .map(|state| state.endpoint)
        .unwrap_or(ReviewEndpoint::Before);
    let frozen_review_cell = app.review_endpoint_sheet_row(sheet_id, data_row);
    let (display_sheet, display_data_row, is_frozen_review) = match frozen_review_cell {
        Some((sheet, row)) => (sheet, row, true),
        None => (app.sheet(cx), data_row, false),
    };
    let geometry_sheet = app
        .review_source_sheet(sheet_id)
        .unwrap_or_else(|| app.sheet(cx));
    let review_struck = review_row_deleted
        || (review_endpoint == ReviewEndpoint::After
            && review_kind == Some(ChangeKind::Cleared));
    let trace_position = app.inspector_trace_path.as_ref().and_then(|path| {
        path.iter().position(|cell| {
            cell.sheet == sheet_id && cell.row == view_row && cell.col == col
        }).map(|pos| {
            let is_start = pos == 0;
            let is_end = pos == path.len() - 1;
            (is_start, is_end)
        })
    });

    // Dependency trace highlighting (Alt+T)
    let trace_role = app.trace_role(sheet_id, view_row, col);

    // Check if cell is in history highlight range (Phase 7A)
    let is_history_highlight = app.history_highlight_range.map_or(false, |(sheet_idx, sr, sc, er, ec)| {
        sheet_idx == app.sheet_index(cx)
            && view_row >= sr && view_row <= er
            && col >= sc && col <= ec
    });

    // Check for hint mode and get hint label for this cell
    let hint_label = if app.mode == Mode::Hint {
        app.hint_state.labels.iter()
            .find(|h| h.row == view_row && h.col == col)
            .map(|h| {
                let buffer = &app.hint_state.buffer;
                let matches = h.label.starts_with(buffer);
                let is_unique = app.hint_state.matching_labels().len() == 1 && matches;
                (h.label.clone(), matches, is_unique)
            })
    } else {
        None
    };

    // Merged cell: hidden cells suppress text and block editing
    let is_merge_hidden = geometry_sheet.is_merge_hidden(data_row, col);
    let is_merge_origin = geometry_sheet.is_merge_origin(data_row, col);

    // Merge spacer: overlay handles all rendering for merged cells.
    // Hidden cells always become spacers. Origin cells become spacers unless editing.
    let cell_row = view_row;
    let cell_col = col;
    if is_merge_hidden || (is_merge_origin && !(editing && is_active)) {
        return div()
            .id(ElementId::Name(format!("cell-{}-{}", view_row, col).into()))
            .relative()
            .flex_shrink_0()
            .w(px(col_width))
            .h_full()
            // Keep mouse_move for edge-case drag-through (overlay handles clicks on top)
            .on_mouse_move(cx.listener(move |this, _event: &MouseMoveEvent, _, cx| {
                if this.is_fill_dragging() || this.dragging_selection {
                    this.note_drag_cell(cell_row, cell_col);
                }
                if this.is_fill_dragging() {
                    this.continue_fill_drag(cell_row, cell_col, cx);
                    return;
                }
                if this.dragging_selection {
                    if this.mode.is_formula() {
                        this.formula_continue_drag(cell_row, cell_col, cx);
                    } else {
                        this.continue_drag_selection(cell_row, cell_col, cx);
                    }
                }
            }))
            .into_any_element();
    }

    // Spill state detection - uses data_row (storage)
    let is_spill_parent = display_sheet.is_spill_parent(display_data_row, col);
    let is_spill_receiver = display_sheet.is_spill_receiver(display_data_row, col);
    let has_spill_error = display_sheet.has_spill_error(display_data_row, col);

    // Check for multi-edit preview (shows what each selected cell will receive)
    let multi_edit_preview = app.multi_edit_preview(view_row, col);
    let is_multi_edit_preview = multi_edit_preview.is_some();

    // Cell value: use data_row to access actual storage
    // Merge-hidden cells display nothing (text is shown only at the origin)
    // Effective format = stored format + conditional formatting rules,
    // cached per cell keyed on (cells_rev, cf_rules_rev) so heavy
    // predicates cost once per edit, not once per frame.
    let format = if is_frozen_review {
        let base = display_sheet.get_format(display_data_row, col);
        display_sheet.cond_formats.effective_format(
            display_data_row,
            col,
            &base,
            display_sheet,
        )
    } else {
        app.effective_format_cached(data_row, col, cx)
    };

    // Role-based auto-styling (from agent metadata)
    let role_style = app.get_cell_role_style(data_row, col);

    // Semantic cell style (base layer — explicit formatting overrides per-property)
    let cell_style = resolve_cell_style(app, format.cell_style);

    let table_fill = display_sheet.table_at(display_data_row,col).and_then(|t| {
        if display_data_row == t.range.start_row { Some(app.token(TokenKey::Accent).opacity(0.20)) }
        else if t.totals_row() == Some(display_data_row) { Some(app.token(TokenKey::Accent).opacity(0.12)) }
        else if t.style.banded_rows && (display_data_row-t.range.start_row)%2 == 0 { Some(app.token(TokenKey::Accent).opacity(0.07)) }
        else { None }
    });

    // Fills replace the default grid, including inherited and conditional fills.
    // Keep explicit borders and selection outlines independent of this setting.
    let show_gridlines = show_gridlines
        && format.background_color.is_none()
        && cell_style.fill.is_none()
        && role_style.and_then(|style| style.background).is_none();

    let value = if is_merge_hidden {
        String::new()
    } else if is_editing {
        edit_value.to_string()
    } else if let Some(preview) = multi_edit_preview {
        // Show the preview value for cells in multi-selection during editing
        preview
    } else if app.show_formulas() {
        display_sheet.get_raw(display_data_row, col)
    } else {
        let locale = crate::settings::number_locale(cx);
        let display = display_sheet.get_formatted_display_locale(display_data_row, col, locale);
        // Hide zero values if show_zeros is false
        let display = if !app.show_zeros() && display == "0" {
            String::new()
        } else {
            display
        };

        // Apply role-based number formatting if present
        if let Some(num_format) = role_style.and_then(|rs| rs.number_format) {
            // Try to parse as number for formatting
            let parsed = match locale {
                visigrid_engine::number_locale::NumberLocale::Point => display.parse::<f64>().ok(),
                visigrid_engine::number_locale::NumberLocale::Comma => {
                    visigrid_engine::number_locale::parse_decimal_comma(&display)
                }
            };
            if let Some(n) = parsed {
                locale.localize(&crate::role_styles::format_number_for_display(n, num_format))
            } else {
                display
            }
        } else {
            display
        }
    };

    // NOTE: Text spillover is rendered in a separate overlay pass (render_text_spill_overlay)
    // to avoid z-order issues where adjacent cells' backgrounds cover the spilled text.
    // Cells always clip their own content; spill is drawn on top of all cell backgrounds.

    // Determine border color based on cell state
    // Precedence: selection > ref_target > spill states > formula refs > gridlines
    let border_color = if has_spill_error {
        app.token(TokenKey::SpillBlockedBorder)
    } else if is_spill_parent {
        app.token(TokenKey::SpillBorder)
    } else if is_spill_receiver {
        app.token(TokenKey::SpillReceiverBorder)
    } else if is_active_ref_target && !is_selected && !is_active {
        // Ref target gets accent color ONLY if not also selected (selection wins)
        app.token(TokenKey::Accent)
    } else {
        cell_border(app, is_editing, is_active, is_selected, formula_ref_color)
    };

    let mut cell = div()
        .relative()  // Enable absolute positioning for selection overlay
        .size_full()
        .flex()
        .px_1()
        .overflow_hidden()  // Always clip; spill is rendered in overlay layer
        .bg(if !is_editing && format.background_color.is_none() && cell_style.fill.is_none() && role_style.and_then(|s|s.background).is_none() {
            table_fill.unwrap_or_else(||cell_base_background_with_role(app,is_editing,format.background_color,cell_style.fill,role_style))
        } else { cell_base_background_with_role(app,is_editing,format.background_color,cell_style.fill,role_style) })
        .border_color(border_color);

    if display_sheet.table_at(display_data_row, col).is_some_and(|t| t.totals_row() == Some(display_data_row)) {
        cell = cell.child(non_interactive_overlay().border_t_1()
            .border_color(app.token(TokenKey::Accent).opacity(0.35)));
    }

    // Membership outline for the Table containing the active cell. This is a
    // viewport-only overlay; no borders or fills are stamped into cell storage.
    if !is_frozen_review && !app.is_previewing() {
        if let Some(table) = display_sheet.table_at(display_data_row,col) {
            let (selected_row,selected_col)=view_state.active_cell();
            if table.full_range().contains(app.row_view.view_to_data(selected_row),selected_col) {
                let range=table.full_range();
                cell=cell.child(non_interactive_overlay()
                    .border_color(app.token(TokenKey::Accent).opacity(0.7))
                    .when(display_data_row==range.start_row,|d|d.border_t_1())
                    .when(display_data_row==range.end_row,|d|d.border_b_1())
                    .when(col==range.start_col,|d|d.border_l_1())
                    .when(col==range.end_col,|d|d.border_r_1()));
            }
        }
    }

    if display_sheet.is_calculated_exception(display_data_row, col) {
        cell = cell.child(div().absolute().bottom_0().right_0().w(px(5.0)).h(px(5.0))
            .bg(app.token(TokenKey::Warn).opacity(0.8)));
    }

    if app.sheet(cx).comment(data_row, col).is_some() {
        cell = cell.child(crate::comments::indicator(data_row, col, cx));
    }

    // Background proposals stay quiet: a wash and a slim edge marker show the
    // shape of the plan without resembling a multi-cell selection. The focused
    // review item owns the full outline and short-lived two-pulse treatment.
    if review_change.is_some() || review_row_deleted {
        let review_color = if review_row_deleted || review_kind == Some(ChangeKind::Cleared) {
            app.token(TokenKey::Error)
        } else if review_cause == Some(ChangeCause::Recalculated) {
            app.token(TokenKey::Warn)
        } else {
            review_proposal_color(app)
        };
        let opacity: f32 = if review_endpoint == ReviewEndpoint::After { 0.09 } else { 0.045 };
        let resting_opacity = if review_is_focused {
            (opacity + 0.13).min(0.30)
        } else {
            opacity
        };
        let overlay = non_interactive_overlay().bg(review_color.opacity(resting_opacity));
        cell = if review_is_focused {
            let animation_id = app.review_mode.as_ref()
                .map(|state| ElementId::Name(format!(
                    "review-halo-{}-{data_row}-{col}-{}",
                    state.plan_id.0,
                    state.halo_generation(),
                ).into()))
                .unwrap_or_else(|| ElementId::Name("review-halo".into()));
            cell.child(
                overlay
                    .border_2()
                    .border_color(review_color.opacity(0.94))
                    .with_animation(
                    animation_id,
                    Animation::new(std::time::Duration::from_millis(1100)),
                    move |overlay, delta| {
                        let pulse = (delta * std::f32::consts::TAU * 2.0).sin().abs();
                        overlay
                            .bg(review_color.opacity(resting_opacity + pulse * 0.10))
                            .border_color(review_color.opacity(0.9 + pulse * 0.1))
                    },
                ),
            )
        } else {
            cell.child(overlay)
        };

        if review_is_focused || (!review_row_deleted || col == 0) {
            cell = cell.child(
                div()
                    .absolute()
                    .left_0()
                    .top_0()
                    .bottom_0()
                    .w(px(if review_is_focused { 3.0 } else { 2.0 }))
                    .bg(review_color.opacity(if review_is_focused { 1.0 } else { 0.72 })),
            );
        }

        let marker = match review_kind {
            Some(ChangeKind::Formula) => Some("ƒ"),
            Some(ChangeKind::Cleared) if !review_row_deleted => Some("×"),
            _ if review_row_deleted && col == 0 => Some("-"),
            _ => None,
        };
        if let Some(marker) = marker {
            cell = cell.child(
                div()
                    .absolute()
                    .top_0()
                    .right(px(2.0))
                    .text_size(px(9.0))
                    .font_weight(FontWeight::BOLD)
                    .text_color(review_color)
                    .child(marker)
            );
        }
    }

    // Add selection/formula-ref overlay (semi-transparent, layered on top of cell background)
    // This allows custom background colors to show through the selection highlight
    if !is_editing
        && review_change.is_none()
        && !review_row_deleted
        && (is_active || is_selected || is_formula_ref)
    {
        if let Some(overlay_color) = selection_overlay_color(app, is_active, is_selected, formula_ref_color) {
            cell = cell.child(
                div()
                    .absolute()
                    .inset_0()
                    .bg(overlay_color)
            );
        }
    }

    // Inspector hover highlight (when hovering over a cell reference in the inspector panel)
    if is_inspector_hover && !is_selected && !is_active {
        let hover_color = app.token(TokenKey::Accent).opacity(0.3);
        cell = cell.child(
            div()
                .absolute()
                .inset_0()
                .bg(hover_color)
                .border_2()
                .border_color(app.token(TokenKey::Accent))
        );
    }

    // Trace path highlight (Phase 3.5b - when a trace is active)
    if let Some((is_start, is_end)) = trace_position {
        if !is_selected && !is_active {
            let accent = app.token(TokenKey::Accent);
            // Start/end cells get stronger emphasis
            let (bg_opacity, border_width) = if is_start || is_end {
                (0.25, px(2.0))
            } else {
                (0.12, px(1.0))
            };
            cell = cell.child(
                div()
                    .absolute()
                    .inset_0()
                    .bg(accent.opacity(bg_opacity))
                    .border(border_width)
                    .border_color(accent.opacity(0.6))
            );
        }
    }

    // History highlight (Phase 7A - when a history entry is selected)
    if is_history_highlight && !is_selected && !is_active {
        // Use orange/amber to distinguish from selection (blue) and formula refs (varied)
        let history_color: Hsla = rgb(0xf59e0b).into(); // Amber-500
        cell = cell.child(
            div()
                .absolute()
                .inset_0()
                .bg(history_color.opacity(0.25))
                .border_1()
                .border_color(history_color.opacity(0.7))
        );
    }

    // Dependency trace highlight (Alt+T - shows precedents and dependents)
    // Only show for non-selected, non-active cells to avoid visual clutter
    if !is_selected && !is_active {
        match trace_role {
            TraceRole::Source => {
                // Source cell: strong accent border (selection handles the fill)
                let source_border = app.token(TokenKey::TraceSourceBorder);
                cell = cell.child(
                    div()
                        .absolute()
                        .inset_0()
                        .border_2()
                        .border_color(source_border)
                );
            }
            TraceRole::Precedent => {
                // Precedent (input): themed tint
                let precedent_bg = app.token(TokenKey::TracePrecedentBg);
                cell = cell.child(
                    div()
                        .absolute()
                        .inset_0()
                        .bg(precedent_bg)
                        .border_1()
                        .border_color(precedent_bg.opacity(0.6))
                );
            }
            TraceRole::Dependent => {
                // Dependent (output): themed tint
                let dependent_bg = app.token(TokenKey::TraceDependentBg);
                cell = cell.child(
                    div()
                        .absolute()
                        .inset_0()
                        .bg(dependent_bg)
                        .border_1()
                        .border_color(dependent_bg.opacity(0.6))
                );
            }
            TraceRole::None => {}
        }
    }

    // CenterAcrossSelection span computation:
    // If this cell has text + CenterAcrossSelection, compute the total span width.
    // If this cell is empty + CenterAcrossSelection and a cell to its left spans across it, suppress text.
    // Priority: merge rules win — merged cells never use CenterAcrossSelection.
    let is_in_merge = geometry_sheet.get_merge(data_row, col).is_some();
    let center_across_span = if !is_editing && !is_in_merge && format.alignment == Alignment::CenterAcrossSelection {
        if !value.is_empty() {
            // Source cell: scan right for empty cells with CenterAcrossSelection
            Some(center_across_span_width(
                display_data_row,
                col,
                col_width,
                display_sheet,
                app,
            ))
        } else {
            // Empty cell: check if a source cell to the left spans across us → suppress
            if is_center_across_continuation(display_data_row, col, display_sheet) {
                Some(0.0) // sentinel: continuation cell, suppress text
            } else {
                None // isolated empty CenterAcross cell, render normally
            }
        }
    } else {
        None
    };

    // Apply horizontal alignment
    // When editing, always left-align so caret positioning works correctly
    // General alignment: numbers right-align, text/empty left-aligns (Excel behavior)
    // Role-based alignment overrides General but not explicit Left/Center/Right
    cell = if is_editing {
        // Editing: always left-align for correct caret positioning
        cell.justify_start()
    } else {
        match format.alignment {
            Alignment::General => {
                // Role-based alignment takes precedence for General alignment
                if role_style.map_or(false, |rs| rs.align_right) {
                    cell.justify_end()
                } else if role_style.map_or(false, |rs| rs.align_center) {
                    cell.justify_center()
                } else {
                    // Default General behavior: numbers right, text left
                    let computed = display_sheet.get_computed_value(display_data_row, col);
                    match computed {
                        Value::Number(_) => cell.justify_end(),
                        _ => cell.justify_start(),
                    }
                }
            }
            Alignment::Left => cell.justify_start(),
            Alignment::Center => cell.justify_center(),
            // CenterAcrossSelection: text is positioned by absolute overlay, not flex alignment
            Alignment::CenterAcrossSelection => cell.justify_start(),
            Alignment::Right => cell.justify_end(),
        }
    };

    // Apply vertical alignment
    // When editing, always top-align so caret positioning (fixed top offset) works correctly
    cell = if is_editing {
        cell.items_start()
    } else {
        match format.vertical_alignment {
            VerticalAlignment::Top => cell.items_start(),
            VerticalAlignment::Middle => cell.items_center(),
            VerticalAlignment::Bottom => cell.items_end(),
        }
    };

    // Only right+bottom borders for normal cells (thinner gridlines)
    // For selected cells, only draw outer edges of the selection (not interior borders)
    // For formula refs, only draw outer edges of the range (not interior borders)
    // Spill parent/blocked get 2px border, receiver gets 1px
    cell = if is_editing {
        // Editing and selection share the same strong outline.
        cell.border_2()
    } else if is_selected {
        // Selected cells: selection border on outer edges (accent blue)
        // Use pane-specific view state for selection border calculation
        let (top, right, bottom, left) = selection_borders_for_pane(view_state, view_row, col);
        let mut c = cell;
        if top { c = c.border_t_2(); }
        if right { c = c.border_r_2(); }
        if bottom { c = c.border_b_2(); }
        if left { c = c.border_l_2(); }

        // Interior gridlines (GridLines color via overlay child, since cell border_color
        // is already SelectionBorder for outer edges)
        if show_gridlines {
            let (top_in_merge, left_in_merge, _, _) = if let Some(merge) = geometry_sheet.get_merge(data_row, col) {
                (data_row > merge.start.0, col > merge.start.1, data_row < merge.end.0, col < merge.end.1)
            } else {
                (false, false, false, false)
            };
            // Canonical top+left ownership (same rule as normal cells).
            // Skip edges where selection border is already drawn (!top / !left).
            let need_top = !top && data_row > 0 && !top_in_merge;
            let need_left = !left && col > 0 && !left_in_merge;
            if need_top || need_left {
                c = c.child(
                    non_interactive_overlay()
                        .border_color(app.token(TokenKey::GridLines))
                        .when(need_top, |d| d.border_t_1())
                        .when(need_left, |d| d.border_l_1())
                );
            }
        }
        c
    } else if is_active_ref_target {
        // Active ref target: bright 2px border so user knows exactly where arrow keys are pointing
        // (only if not also selected - selection takes precedence and was handled above)
        let (top, right, bottom, left) = app.ref_target_borders(view_row, col);
        let mut c = cell;
        if top { c = c.border_t_2(); }
        if right { c = c.border_r_2(); }
        if bottom { c = c.border_b_2(); }
        if left { c = c.border_l_2(); }
        c
    } else if has_spill_error || is_spill_parent {
        // 2px solid border for spill parent and blocked cells
        cell.border_2()
    } else if is_spill_receiver {
        // 1px border for spill receivers
        cell.border_1()
    } else {
        // Formula ref borders are drawn as dashed overlays (render_formula_ref_borders)
        // so formula ref cells fall through here for normal gridline/user border handling
        let sheet_has_borders = display_sheet.has_any_borders;

        let has_cell_style_border = cell_style.border.is_some();

        // Fast path: no gridlines, no borders, and no cell style border → skip all Tier 5 work
        if !show_gridlines && !sheet_has_borders && !has_cell_style_border {
            cell
        } else {
            use visigrid_engine::cell::CellBorder;

            // Resolve user borders only when the sheet actually has borders (avoids
            // calling cell_user_borders() on every visible cell every frame for sheets
            // that have never had border formatting).
            let none = CellBorder::default();
            let (border_top, border_right, border_bottom, border_left) = if sheet_has_borders {
                if is_frozen_review {
                    frozen_cell_user_borders(
                        display_sheet,
                        display_data_row,
                        col,
                        is_last_visible_row,
                        is_last_visible_col,
                    )
                } else {
                    app.cell_user_borders(
                        data_row, col, cx, row_above, row_below, is_last_visible_row, is_last_visible_col,
                    )
                }
            } else {
                (none, none, none, none)
            };
            let user_top = border_top.is_set();
            let user_right = border_right.is_set();
            let user_bottom = border_bottom.is_set();
            let user_left = border_left.is_set();
            let has_user_border = user_top || user_right || user_bottom || user_left;

            // Suppress interior gridlines within merged regions (computed once, used by gridlines)
            let (top_in_merge, left_in_merge, bottom_in_merge, right_in_merge) = if let Some(merge) = geometry_sheet.get_merge(data_row, col) {
                (data_row > merge.start.0, col > merge.start.1, data_row < merge.end.0, col < merge.end.1)
            } else {
                (false, false, false, false)
            };

            // Gridlines: draw on edges WITHOUT resolved user borders.
            // Border suppression order per edge: user border → merge interior → boundary.
            let mut c = cell;
            #[cfg(debug_assertions)]
            if show_gridlines {
                app.debug_gridline_cells.set(app.debug_gridline_cells.get() + 1);
            }
            if show_gridlines {
                // A neighboring selection's accent border owns shared edges.
                // Drawing our gridline beside it doubles the line — and the
                // doubled edge visually continues past the selection corner,
                // reading as an "extra border" (#5-adjacent field report).
                let above_selected = view_row > 0 && is_selected_in_pane(view_state, view_row - 1, col);
                let left_selected = col > 0 && is_selected_in_pane(view_state, view_row, col - 1);
                if !user_top && view_row > 0 && !top_in_merge && !above_selected { c = c.border_t_1(); }
                if !user_left && col > 0 && !left_in_merge && !left_selected { c = c.border_l_1(); }
                if !user_bottom && is_last_visible_row && !bottom_in_merge { c = c.border_b_1(); }
                if !user_right && is_last_visible_col && !right_in_merge { c = c.border_r_1(); }
            }

            // User borders: non-interactive overlay so explicit borders render on top of gridlines.
            // Uses non_interactive_overlay() — must never have .id() or it will steal cell events.
            #[cfg(debug_assertions)]
            if has_user_border {
                app.debug_userborder_cells.set(app.debug_userborder_cells.get() + 1);
            }
            if has_user_border {
                // Border color rendering (v1 simplification):
                // Use first non-None color found (top → right → bottom → left), or theme default.
                // Per-edge colors ARE stored and persisted, but rendered uniformly here.
                // Per-edge color rendering may come in a future version.
                let rgba_to_hsla = |rgba: [u8; 4]| -> Hsla {
                    let r = rgba[0] as f32 / 255.0;
                    let g = rgba[1] as f32 / 255.0;
                    let b = rgba[2] as f32 / 255.0;
                    let a = rgba[3] as f32 / 255.0;
                    Rgba { r, g, b, a }.into()
                };
                let border_color = border_top.color
                    .or(border_right.color)
                    .or(border_bottom.color)
                    .or(border_left.color)
                    .map(rgba_to_hsla)
                    .unwrap_or_else(|| app.token(TokenKey::UserBorder));


                c = c.child(
                    non_interactive_overlay()
                        .border_color(border_color)
                        .when(user_top, |d| d.border_t_1())
                        .when(user_right, |d| d.border_r_1())
                        .when(user_bottom, |d| d.border_b_1())
                        .when(user_left, |d| d.border_l_1())
                );
            }

            // Cell style borders: render only on perimeter edges of styled regions.
            // Suppress borders where the neighboring cell shares the same style.
            if let Some(style_border_color) = cell_style.border {
                let cur_style = format.cell_style;
                let (style_above, style_below) = if is_frozen_review {
                    (display_data_row.checked_sub(1), Some(display_data_row + 1))
                } else {
                    (row_above, row_below)
                };
                let neighbor_top = style_above.map_or(CellStyle::None, |r| display_sheet.get_format(r, col).cell_style);
                let neighbor_bottom = style_below.map_or(CellStyle::None, |r| display_sheet.get_format(r, col).cell_style);
                let neighbor_left = if col > 0 { display_sheet.get_format(display_data_row, col - 1).cell_style } else { CellStyle::None };
                let neighbor_right = display_sheet.get_format(display_data_row, col + 1).cell_style;

                let on_top_edge = neighbor_top != cur_style;
                let on_bottom_edge = neighbor_bottom != cur_style;
                let on_left_edge = neighbor_left != cur_style;
                let on_right_edge = neighbor_right != cur_style;

                let style_top = !user_top && on_top_edge;
                let style_right = !user_right && on_right_edge && !cell_style.border_top_only;
                let style_bottom = !user_bottom && on_bottom_edge && !cell_style.border_top_only;
                let style_left = !user_left && on_left_edge && !cell_style.border_top_only;
                if style_top || style_right || style_bottom || style_left {
                    c = c.child(
                        non_interactive_overlay()
                            .border_color(style_border_color)
                            .when(style_top, |d| d.border_t_1())
                            .when(style_right, |d| d.border_r_1())
                            .when(style_bottom, |d| d.border_b_1())
                            .when(style_left, |d| d.border_l_1())
                    );
                }
            }
            c
        }
    };

    let cell_text = if review_struck && !is_selected && !is_editing {
        cell_text_color(app, is_editing, is_selected, is_multi_edit_preview).opacity(0.58)
    } else {
        cell_text_color(app, is_editing, is_selected, is_multi_edit_preview)
    };
    cell = cell
        .text_color(cell_text)
        .text_size(px(app.cell_font_size(None)))
        .font_family(app.cell_font_family(None));

    // Build the text content with selection highlight (caret drawn as overlay)
    if is_editing {
        let edit_font = app.cell_font(&format);
        let edit_size = app.cell_font_size(format.font_size);
        cell = cell.font(edit_font.clone()).text_size(px(edit_size));
        // edit_cursor and selection range are already byte offsets
        let cursor_byte = app.edit_cursor;
        let selection = app.edit_selection_range();

        // Use raw buffer - caret is drawn as overlay, not injected into text
        let display_text: SharedString = value.into();
        let total_bytes = display_text.len();
        let byte_index = cursor_byte.min(total_bytes);

        // Shape text to get caret position for rendering
        // For empty text, use a space as surrogate for baseline metrics
        let text_len = display_text.len();
        let shape_text: SharedString = if text_len == 0 {
            " ".into()
        } else {
            display_text.clone()
        };
        let shape_len = shape_text.len();
        let shaped = window.text_system().shape_line(
            shape_text,
            px(edit_size),
            &[TextRun {
                len: shape_len,
                font: edit_font.clone(),
                color: Hsla::default(),
                background_color: None,
                underline: None,
                strikethrough: None,
            }],
            None,
        );

        // Use persisted scroll offset (computed by ensure_caret_visible in render_grid)
        let padding = 4.0;
        let scroll_x = app.edit_scroll_x;
        let caret_x: f32 = if total_bytes == 0 {
            0.0
        } else {
            shaped.x_for_index(byte_index).into()
        };

        // Create styled text with selection highlighting
        let text_element = if let Some((sel_start_byte, sel_end_byte)) = selection {
            // Selection positions are already byte offsets
            let byte_sel_start = sel_start_byte.min(total_bytes);
            let byte_sel_end = sel_end_byte.min(total_bytes);

            let normal_color = cell_text;
            let selection_bg = app.token(TokenKey::EditorSelectionBg);
            let selection_fg = app.token(TokenKey::EditorSelectionText);

            let mut runs = Vec::new();

            // Before selection
            if byte_sel_start > 0 {
                runs.push(TextRun {
                    len: byte_sel_start,
                    font: edit_font.clone(),
                    color: normal_color,
                    background_color: None,
                    underline: None,
                    strikethrough: None,
                });
            }

            // Selected text
            if byte_sel_end > byte_sel_start {
                runs.push(TextRun {
                    len: byte_sel_end - byte_sel_start,
                    font: edit_font.clone(),
                    color: selection_fg,
                    background_color: Some(selection_bg),
                    underline: None,
                    strikethrough: None,
                });
            }

            // After selection
            if total_bytes > byte_sel_end {
                runs.push(TextRun {
                    len: total_bytes - byte_sel_end,
                    font: edit_font.clone(),
                    color: normal_color,
                    background_color: None,
                    underline: None,
                    strikethrough: None,
                });
            }

            // Debug assert: run lengths must sum to text length (prevents caret drift)
            debug_assert_eq!(
                runs.iter().map(|r| r.len).sum::<usize>(),
                total_bytes,
                "TextRun lengths don't match text length"
            );

            StyledText::new(display_text).with_runs(runs).into_any_element()
        } else {
            // No selection - plain text
            display_text.into_any_element()
        };

        // Wrap text in scrolling container (positioned with scroll offset)
        cell = cell.child(
            div()
                .absolute()
                .top_0()
                .bottom_0()
                .left(px(padding + scroll_x))
                .flex()
                .items_center()
                .child(text_element)
        );

        // Draw caret as overlay rect when visible
        if app.caret_visible && selection.is_none() {
            let caret_color = app.token(TokenKey::TextPrimary);
            let line_height = app.displayed_row_height(view_row) - 4.0;

            // Caret position accounts for scroll offset
            let visual_caret_x = padding + caret_x + scroll_x;

            cell = cell.child(
                div()
                    .absolute()
                    .left(px(visual_caret_x))
                    .top(px(2.0))
                    .w(px(1.5))
                    .h(px(line_height))
                    .bg(caret_color)
            );
        }
    } else {
        // Not editing - show value with formatting using StyledText
        // Text spillover is handled by render_text_spill_overlay() in a separate pass.
        // If this cell will be rendered by the spill overlay, skip text here to avoid double-draw.
        let use_spill_overlay = review_change.is_none()
            && !review_row_deleted
            && should_use_spill_overlay(
                display_data_row,
                col,
                &value,
                col_width,
                format.alignment,
                is_editing,
                display_sheet,
                app,
                window,
            );

        // CenterAcrossSelection: continuation cells suppress text entirely.
        // A source cell whose span reaches past its own column is drawn by
        // the text overlay instead (render_region_text_spill), above the
        // neighbours' backgrounds; drawn here, cells to the right paint over
        // it and a short title centered over them vanishes. Review cells keep
        // the in-cell drawing, as the overlay skips them.
        let cas_overlay_owned = matches!(center_across_span, Some(w) if w > col_width + 0.5)
            && review_change.is_none()
            && !review_row_deleted;
        let suppress_text = matches!(center_across_span, Some(w) if w == 0.0) || cas_overlay_owned;

        if !use_spill_overlay && !suppress_text {
            let text_content: SharedString = value.clone().into();

            // Check if any formatting is applied (font_family IS formatting)
            // Include role-based styling in the check
            let role_has_formatting = role_style.map_or(false, |rs| {
                rs.bold.is_some() || rs.italic.is_some() || rs.text_color.is_some()
            });
            let style_has_formatting = cell_style.bold || cell_style.italic || cell_style.text.is_some();
            let has_formatting = review_struck
                || format.bold
                || format.italic
                || format.underline
                || format.strikethrough
                || format.font_family.is_some()
                || format.font_size.is_some()
                || effective_font_color(&format).is_some()
                || role_has_formatting
                || style_has_formatting;

            // Build styled text element if needed
            let text_element: AnyElement = if has_formatting {
                // Build text style with ALL formatting properties
                let mut text_style = window.text_style();
                text_style.color = cell_text;

                // Automatic text on an explicit fill contrasts with the fill
                // (#22). Lowest precedence: role, cell style and the cell's
                // own font colour below all override it.
                if format.font_color.is_none() && !is_editing && !is_selected && !is_multi_edit_preview {
                    if let Some(rgba) = effective_font_color(&format) {
                        text_style.color = rgba_to_hsla(rgba);
                    }
                }

                // Apply role-based text color if present (overrides default, but format.font_color wins)
                if let Some(role_color) = role_style.and_then(|rs| rs.text_color) {
                    if !is_editing && !is_selected && !is_multi_edit_preview && format.font_color.is_none() {
                        text_style.color = role_color;
                    }
                }

                // Cell style text color (overrides role, but format.font_color wins)
                if let Some(style_color) = cell_style.text {
                    if !is_editing && !is_selected && !is_multi_edit_preview && format.font_color.is_none() {
                        text_style.color = style_color;
                    }
                }

                // Special case: check_result role colors PASS green, FAIL red
                if let Some(role) = app.get_cell_role(data_row, col) {
                    if role == crate::role_styles::Role::CheckResult {
                        if !is_editing && !is_selected && !is_multi_edit_preview {
                            let upper = value.to_uppercase();
                            if upper == "PASS" || upper == "OK" || upper == "YES" || upper == "TRUE" {
                                text_style.color = gpui::hsla(0.35, 0.7, 0.4, 1.0); // green
                            } else if upper == "FAIL" || upper == "ERROR" || upper == "NO" || upper == "FALSE" {
                                text_style.color = gpui::hsla(0.0, 0.7, 0.5, 1.0); // red
                            }
                        }
                    }
                }

                // Bold: format.bold OR cell_style.bold OR role bold
                if format.bold || cell_style.bold || role_style.map_or(false, |rs| rs.bold.unwrap_or(false)) {
                    text_style.font_weight = FontWeight::BOLD;
                }
                if format.italic || cell_style.italic {
                    text_style.font_style = FontStyle::Italic;
                }
                if format.underline {
                    text_style.underline = Some(UnderlineStyle {
                        thickness: px(1.),
                        ..Default::default()
                    });
                }
                if format.strikethrough || review_struck {
                    text_style.strikethrough = Some(StrikethroughStyle {
                        thickness: px(1.),
                        ..Default::default()
                    });
                }
                // Font family must be on text_style for StyledText to use it
                text_style.font_family = app.cell_font_family(format.font_family.as_deref());
                // Selection is a translucent overlay, not a replacement fill.
                // Keep explicit text colours readable on the original fill.
                if let Some(rgba) = format.font_color {
                    if !is_editing && !is_multi_edit_preview {
                        text_style.color = gpui::Hsla::from(gpui::Rgba {
                            r: rgba[0] as f32 / 255.0,
                            g: rgba[1] as f32 / 255.0,
                            b: rgba[2] as f32 / 255.0,
                            a: rgba[3] as f32 / 255.0,
                        });
                    }
                }
                // Red negative: override text color for negative values with Red* styles
                if !is_editing && !is_selected && !is_multi_edit_preview && format.font_color.is_none() {
                    if let visigrid_engine::cell::CellValue::Number(n) = app.sheet(cx).get_cell(data_row, col).value {
                        if format.number_format.should_render_red(n) {
                            text_style.color = gpui::Hsla::from(gpui::rgb(0xCC0000));
                        }
                    }
                }

                let styled = StyledText::new(text_content).with_default_highlights(&text_style, []);
                // Font size: TextRun doesn't carry font_size, so we must set it
                // on a parent div to cascade via the element tree's text style.
                if let Some(size) = format.font_size {
                    div()
                        .text_size(px(app.cell_font_size(Some(size))))
                        .child(styled)
                        .into_any_element()
                } else {
                    styled.into_any_element()
                }
            } else {
                text_content.into_any_element()
            };

            // CenterAcrossSelection source cell: render text centered across the full span
            if let Some(total_width) = center_across_span {
                if total_width > 0.0 {
                    // Absolute overlay that extends across multiple columns, centered
                    cell = cell.child(
                        div()
                            .absolute()
                            .top_0()
                            .bottom_0()
                            .left_0()
                            .w(px(total_width))
                            .flex()
                            .items_center()
                            .justify_center()
                            .overflow_hidden()
                            .child(text_element)
                    );
                } else {
                    cell = cell.child(text_element);
                }
            } else {
                cell = cell.child(text_element);
            }

        }
        // If use_spill_overlay is true, text is rendered by render_text_spill_overlay() instead
    }

    // Add hint badge overlay when in hint mode
    if let Some((label, matches, is_unique)) = hint_label {
        let badge_bg = if is_unique {
            // Unique match - highlight strongly
            app.token(TokenKey::HintBadgeUniqueBg)
        } else if matches {
            // Matches current buffer - brighter
            app.token(TokenKey::HintBadgeMatchBg)
        } else {
            // Doesn't match - muted
            app.token(TokenKey::HintBadgeBg)
        };

        let badge_text = if is_unique {
            app.token(TokenKey::HintBadgeUniqueText)
        } else if matches {
            app.token(TokenKey::HintBadgeMatchText)
        } else {
            app.token(TokenKey::HintBadgeText)
        };

        // Only show if matches or buffer is empty (show all at start)
        if matches || app.hint_state.buffer.is_empty() {
            cell = cell.child(
                div()
                    .absolute()
                    .top_0()
                    .left_0()
                    .px(px(2.0))
                    .py(px(1.0))
                    .bg(badge_bg)
                    .rounded_sm()
                    .text_xs()
                    .font_weight(FontWeight::BOLD)
                    .text_color(badge_text)
                    .child(label)
            );
        }
    }

    if let Some(table_id) = app.table_header_button(display_data_row, col, cx) {
        let spec = display_sheet.table_view_spec().filter(|s| s.table == table_id);
        let field = display_sheet.table_header_at(display_data_row, col).and_then(|t| t.columns.get(col - t.range.start_col)).map(|c| c.id);
        let sort = spec.and_then(|s| s.sort.as_ref()).filter(|s| Some(s.column) == field);
        let filtered = spec.is_some_and(|s| s.filters.iter().any(|f| Some(f.column) == field));
        let direction = sort.map(|s| s.direction);
        let label = display_sheet.get_raw(display_data_row,col);
        let control_width = super::table_header_button::width(direction,filtered,app.metrics.zoom);
        cell = cell.pr(px(control_width + 6.0 * app.metrics.zoom))
            .child(super::table_header_button::render(app,super::table_header_button::HeaderControl {table:table_id,col,field,label,sort:direction,filtered},cx));
    }

    // Check if this cell is in fill preview range
    let is_fill_preview = app.is_fill_preview_cell(view_row, col);

    // Apply fill preview styling: border-only (no fill) for clear action feedback
    // Uses darker/more opaque border than selection to signal "action in progress"
    if is_fill_preview {
        let fill_preview_border = app.token(TokenKey::Accent);
        cell = cell.border_1().border_color(fill_preview_border);
    }

    // Phase 6C: Invalid cell corner triangle (data validation)
    // Small red corner mark in top-right indicates validation failure
    if app.is_cell_invalid(data_row, col) {
        let invalid_color = rgb(0xE53935);  // Material Red 600
        let mark_size = 6.0 * app.metrics.zoom;
        cell = cell.child(
            div()
                .absolute()
                .top_0()
                .right_0()
                .w(px(mark_size))
                .h(px(mark_size))
                .bg(invalid_color)
        );
    }

    // Determine if we should show the fill handle on this cell
    // Excel-style: show fill handle at bottom-right corner of selection
    // - For single cell: show on active cell
    // - For range selection: show on cell at (max_row, max_col)
    // - No additional selections (Ctrl+Click multi-select)
    // - Not editing, not in hint mode
    // - During drag: keep visible at source_end to anchor spatial understanding
    // Use pane-specific view state for selection info
    let is_fill_handle_cell = if app.is_fill_dragging() {
        // During drag: show at source_end (bottom-right of source range)
        app.fill_drag_source_end() == Some((view_row, col))
    } else if view_state.selection_end().is_some() {
        // Range selection: fill handle goes on bottom-right corner
        let ((_min_row, _min_col), (max_row, max_col)) = selection_range_for_pane(view_state);
        view_row == max_row && col == max_col
    } else {
        // Single cell: fill handle goes on active cell
        is_active
    };
    let show_fill_handle = is_fill_handle_cell
        && !is_editing
        && app.mode != Mode::Hint
        && view_state.additional_selections.is_empty();

    // Cell wrapper owns .id() and all mouse handlers. This ensures clicks on sub-pixel
    // border gaps between cells still register — no dead zones. The wrapper has exact
    // pixel dimensions (col_width × row_height) so adjacent wrappers in the flex row
    // are packed with no gaps, eliminating gridline click failures.
    let mut wrapper = div()
        .id(ElementId::Name(format!("cell-{}-{}", view_row, col).into()))
        .relative()
        .flex_shrink_0()
        .w(px(col_width))
        .h_full()
        // TODO: Replace with custom thick-plus cursor if gpui adds custom cursor image support
        .cursor(CursorStyle::Crosshair) // Grid interior = crosshair (Excel convention)
        .child(cell)
        .on_mouse_down(MouseButton::Left, cx.listener(move |this, event: &MouseDownEvent, window, cx| {
            // Clicking the grid means terminal no longer has focus
            this.terminal_focused = false;
            // Don't handle grid clicks when format bar owns focus
            if this.ui.format_bar.is_active(window) {
                // Commit any pending font size edit, then close
                crate::views::format_bar::commit_font_size(this, cx);
                this.ui.format_bar.size_dropdown = false;
                cx.notify();
                return;
            }
            // Clicking on grid while renaming sheet: confirm and continue
            if this.renaming_sheet.is_some() {
                this.confirm_sheet_rename(cx);
            }
            // Don't handle clicks if modal/overlay is visible
            if this.mode.is_overlay() || this.inspector_visible || (this.filter_dropdown_col.is_some() || this.table_filter_dropdown.is_some()) {
                return;
            }
            // Don't handle clicks if we're resizing
            if this.resizing_col.is_some() || this.resizing_row.is_some() {
                return;
            }
            // Don't handle clicks if fill handle drag was just started (child handler fired first)
            if this.is_fill_dragging() {
                return;
            }

            // Activate this pane if we're in split view
            this.activate_pane(pane_side, cx);

            // If clicking a spill receiver, redirect to the spill parent
            let (target_row, target_col) = if let Some((parent_row, parent_col)) = this.sheet(cx).get_spill_parent(cell_row, cell_col) {
                (parent_row, parent_col)
            } else {
                (cell_row, cell_col)
            };

            // If clicking a merged cell, redirect to merge origin and note merge extent
            let (target_row, target_col, merge_end) = if let Some(merge) = this.sheet(cx).get_merge(target_row, target_col) {
                (merge.start.0, merge.start.1, Some(merge.end))
            } else {
                (target_row, target_col, None)
            };

            // Formula mode: clicks insert cell references, drag for range
            if this.mode.is_formula() {
                if event.modifiers.shift {
                    this.formula_shift_click_ref(target_row, target_col, cx);
                } else {
                    // Start drag for range selection in formula mode
                    this.formula_start_drag(target_row, target_col, cx);
                }
                return;
            }

            // Format Painter mode: start drag to select destination range.
            // Format is applied on mouse UP (not down), so user can drag a range first.
            if this.mode == crate::mode::Mode::FormatPainter {
                this.start_drag_selection(target_row, target_col, cx);
                return;
            }

            // If editing, commit the current edit before navigating to another cell
            if this.mode.is_editing() {
                let active = this.active_view_state().active_cell();
                if (target_row, target_col) != active {
                    this.commit_pending_edit(cx);
                    if this.mode.is_editing() { return; }
                }
            }

            // Normal mode handling
            if event.click_count == 2 {
                // Double-click to edit
                this.select_cell(target_row, target_col, false, cx);
                this.start_edit(cx);
                // On macOS, show tip about enabling F2 (since they're using fallback)
                this.maybe_show_f2_tip(cx);
            } else if event.modifiers.shift {
                // Shift+click extends selection
                this.select_cell(target_row, target_col, true, cx);
            } else if event.modifiers.control || event.modifiers.platform {
                // Ctrl+click (or Cmd on Mac) for discontiguous selection
                this.start_ctrl_drag_selection(target_row, target_col, cx);
            } else {
                // Start drag selection
                this.start_drag_selection(target_row, target_col, cx);
            }

            // If the click target is a multi-cell merge, expand selection to cover full region
            if let Some(merge_br) = merge_end {
                if merge_br != (target_row, target_col) {
                    let (anchor_row, anchor_col) = this.active_view_state().active_cell();
                    // Pick the merge corner that, combined with anchor, covers the full region
                    let far_row = if anchor_row <= target_row { merge_br.0 } else { target_row };
                    let far_col = if anchor_col <= target_col { merge_br.1 } else { target_col };
                    this.active_view_state_mut().set_selection_end(Some((far_row, far_col)));
                    cx.notify();
                }
            }
        }))
        .on_mouse_down(MouseButton::Right, cx.listener(move |this, event: &MouseDownEvent, _, cx| {
            // Don't handle right-clicks if modal/overlay is visible
            if this.mode.is_overlay() || this.inspector_visible || (this.filter_dropdown_col.is_some() || this.table_filter_dropdown.is_some()) {
                return;
            }
            // If right-clicking outside current selection, move active cell there
            if !this.is_selected(cell_row, cell_col) {
                this.select_cell(cell_row, cell_col, false, cx);
            }
            this.show_context_menu(
                crate::app::ContextMenuKind::Cell,
                event.position,
                cx,
            );
        }))
        .on_mouse_move(cx.listener(move |this, _event: &MouseMoveEvent, _, cx| {
            // Don't handle if modal/overlay is visible
            if this.inspector_visible || (this.filter_dropdown_col.is_some() || this.table_filter_dropdown.is_some()) {
                return;
            }
            if this.is_fill_dragging() || this.dragging_selection {
                this.note_drag_cell(cell_row, cell_col);
            }
            // Continue fill handle drag if active (priority over selection drag)
            if this.is_fill_dragging() {
                this.continue_fill_drag(cell_row, cell_col, cx);
                return;
            }
            // Continue drag selection if active
            if this.dragging_selection {
                if this.mode.is_formula() {
                    this.formula_continue_drag(cell_row, cell_col, cx);
                } else {
                    this.continue_drag_selection(cell_row, cell_col, cx);
                }
            }
        }))
        .on_mouse_up(MouseButton::Left, cx.listener(move |this, event: &MouseUpEvent, _, cx| {
            // Don't handle if modal/overlay is visible
            if this.inspector_visible || (this.filter_dropdown_col.is_some() || this.table_filter_dropdown.is_some()) {
                return;
            }
            // End fill handle drag if active (commits the fill)
            // Ctrl modifier toggles copy/series behavior
            if this.is_fill_dragging() {
                let ctrl_held = event.modifiers.control || event.modifiers.platform;
                this.end_fill_drag(ctrl_held, cx);
                return;
            }
            // Format Painter: apply format on mouse up (after drag selects destination range)
            if this.mode == crate::mode::Mode::FormatPainter {
                this.end_drag_selection(cx);
                this.apply_format_painter(cx);
                return;
            }
            // End drag selection (works for both normal and formula mode)
            this.end_drag_selection(cx);
        }));

    if crate::comments::previews_enabled(cx) && app.mode.is_navigation() && app.sheet(cx).comment(data_row, col).is_some() {
        wrapper = wrapper.hoverable_tooltip(crate::comments::preview(app, data_row, col, cx));
    }

    // Add fill handle at bottom-right corner of active cell
    // Excel-style: solid dark square that overlaps selection border (corner cap feel)
    if show_fill_handle {
        // Solid dark fill - darker than selection border for contrast
        // Use selection border color darkened, or fall back to accent
        let handle_fill = selection_outline_color(app);
        // Use cell background for border (white on light themes, dark on dark themes)
        let handle_border = app.token(TokenKey::CellBg);
        // Hover glow: subtle accent halo
        let hover_glow = app.token(TokenKey::Accent).opacity(0.25);
        let zoom = app.metrics.zoom;
        let visual_size = FILL_HANDLE_VISUAL_SIZE * zoom;
        let border_width = FILL_HANDLE_BORDER * zoom;
        let hit_size = FILL_HANDLE_HIT_SIZE * zoom;
        let glow_size = FILL_HANDLE_HOVER_GLOW * zoom;
        let inward_overlap = FILL_HANDLE_INWARD_OVERLAP * zoom;

        // Position hit area so visual handle overlaps inward by 1px
        // hit_offset positions the hit area center relative to cell corner
        // Reduce offset to move handle inward
        let hit_offset = (hit_size / 2.0) - inward_overlap;
        let visual_offset = (hit_size - visual_size) / 2.0;
        let glow_offset = visual_offset - glow_size;
        let glow_total_size = visual_size + glow_size * 2.0;

        wrapper = wrapper.child(
            div()
                .id(ElementId::Name(format!("fill-handle-{}-{}", view_row, col).into()))
                .absolute()
                .bottom(px(-hit_offset))
                .right(px(-hit_offset))
                .w(px(hit_size))
                .h(px(hit_size))
                .cursor(CursorStyle::Crosshair)
                // Mouse down on fill handle starts fill drag (preempts selection)
                .on_mouse_down(MouseButton::Left, cx.listener(move |this, _event: &MouseDownEvent, _, cx| {
                    this.start_fill_drag(cx);
                }))
                // Hover glow layer (invisible until hover)
                .child(
                    div()
                        .absolute()
                        .top(px(glow_offset))
                        .left(px(glow_offset))
                        .w(px(glow_total_size))
                        .h(px(glow_total_size))
                        .rounded(px(2.0))
                        .hover(move |style| style.bg(hover_glow))
                )
                // Visual handle: solid, dark, overlaps border like a corner cap
                .child(
                    div()
                        .absolute()
                        .top(px(visual_offset))
                        .left(px(visual_offset))
                        .w(px(visual_size))
                        .h(px(visual_size))
                        .bg(handle_fill)
                        .border_color(handle_border)
                        .border(px(border_width))
                )
        );
    }

    wrapper.into_any_element()
}

/// Resolve alignment for rendering, applying Excel-style General rules.
/// This MUST be used by both normal cell rendering and spill overlay to ensure consistency.
///
/// Excel rules:
/// - Explicit Left/Center/Right: use as-is
/// - General: text → Left, numbers/dates → Right
#[inline]
fn resolved_alignment(alignment: Alignment, is_number: bool) -> Alignment {
    match alignment {
        Alignment::General => {
            if is_number {
                Alignment::Right
            } else {
                Alignment::Left
            }
        }
        explicit => explicit,
    }
}

/// Check if a cell's alignment allows text spillover.
/// Only left-aligned text spills rightward. Center and right-aligned text does not spill.
/// General alignment spills only for non-numeric values (text left-aligns, numbers right-align).
#[inline]
fn should_alignment_spill(alignment: Alignment, is_number: bool) -> bool {
    match resolved_alignment(alignment, is_number) {
        Alignment::Left => true,
        Alignment::Center | Alignment::Right | Alignment::General | Alignment::CenterAcrossSelection => false,
    }
}

/// Compute the total width of a CenterAcrossSelection span starting at (row, col).
/// Scans rightward while adjacent cells are empty AND have CenterAcrossSelection alignment.
/// Returns the total span width in pixels (starting from this cell's width).
fn center_across_span_width(
    row: usize,
    col: usize,
    col_width: f32,
    sheet: &Sheet,
    app: &Spreadsheet,
) -> f32 {
    let mut total_width = col_width;
    let max_col = sheet.cols.min(col + 50); // reasonable scan limit
    let mut check_col = col + 1;
    while check_col < max_col {
        // Stop at merged cells — merge rules take priority over CenterAcross
        if sheet.get_merge(row, check_col).is_some() {
            break;
        }
        let adj_format = sheet.get_format(row, check_col);
        if adj_format.alignment != Alignment::CenterAcrossSelection {
            break;
        }
        let adj_display = sheet.get_formatted_display(row, check_col);
        if !adj_display.is_empty() {
            break; // adjacent cell has content — stop the span
        }
        let adj_width = app.metrics.col_width(app.col_width(check_col));
        total_width += adj_width;
        check_col += 1;
    }
    total_width
}

/// Check if an empty CenterAcrossSelection cell is a "continuation" of a span from the left.
/// Scans leftward for a non-empty cell with CenterAcrossSelection whose span reaches this column.
fn is_center_across_continuation(
    row: usize,
    col: usize,
    sheet: &Sheet,
) -> bool {
    if col == 0 {
        return false;
    }
    let mut check_col = col;
    while check_col > 0 {
        check_col -= 1;
        // Stop at merged cells — merge rules take priority over CenterAcross
        if sheet.get_merge(row, check_col).is_some() {
            return false;
        }
        let fmt = sheet.get_format(row, check_col);
        if fmt.alignment != Alignment::CenterAcrossSelection {
            return false; // hit a non-CenterAcross cell — no span from the left
        }
        let display = sheet.get_formatted_display(row, check_col);
        if !display.is_empty() {
            // Found a source cell. Check if its span reaches our column
            // by re-scanning rightward from the source.
            let mut scan_col = check_col + 1;
            let max_col = sheet.cols.min(check_col + 50);
            while scan_col < max_col && scan_col <= col {
                // Stop at merged cells
                if sheet.get_merge(row, scan_col).is_some() {
                    break;
                }
                let sf = sheet.get_format(row, scan_col);
                if sf.alignment != Alignment::CenterAcrossSelection {
                    break;
                }
                let sd = sheet.get_formatted_display(row, scan_col);
                if !sd.is_empty() {
                    break;
                }
                scan_col += 1;
            }
            return scan_col > col;
        }
        // Empty CenterAcross cell — keep scanning left
    }
    false
}

/// Shared font metrics for deciding which layer owns text and painting it.
fn spill_text_metrics(format: &visigrid_engine::cell::CellFormat, app: &Spreadsheet) -> (Font, f32) {
    let style = resolve_cell_style(app, format.cell_style);
    let mut font = app.cell_font(format);
    font.weight = if format.bold || style.bold { FontWeight::BOLD } else { FontWeight::NORMAL };
    font.style = if format.italic || style.italic { FontStyle::Italic } else { FontStyle::Normal };
    (font, app.cell_font_size(format.font_size))
}

fn measure_spill_text(text: &str, format: &visigrid_engine::cell::CellFormat,
    app: &Spreadsheet, window: &Window) -> f32 {
    let (font, size) = spill_text_metrics(format, app);
    let shared: SharedString = text.to_owned().into();
    let len = shared.len();
    let shaped = window.text_system().shape_line(shared, px(size), &[TextRun {
        len, font, color: Hsla::default(), background_color: None,
        underline: None, strikethrough: None,
    }], None);
    shaped.width.into()
}

/// Calculate how much a cell's text should spill into adjacent cells (Excel-style overflow).
/// Returns Some(extra_pixels) if text should spill, None otherwise.
/// Only left-aligned text (or General alignment for text values) spills rightward.
///
/// # Spill Behavior (Excel-compatible)
/// - Text spills rightward into adjacent empty cells only
/// - Spill stops at the first non-empty cell
/// - Editing cells don't spill (handled by caller)
/// - Numbers never spill (they show #### if too wide, but we don't implement that yet)
fn calculate_text_spill(
    row: usize,
    col: usize,
    text: &str,
    cell_width: f32,
    alignment: Alignment,
    sheet: &Sheet,
    app: &Spreadsheet,
    window: &Window,
) -> Option<f32> {
    // Check if alignment allows spilling
    let is_number = matches!(sheet.get_computed_value(row, col), Value::Number(_));
    if !should_alignment_spill(alignment, is_number) {
        return None;
    }

    if text.is_empty() { return None; }
    let text_width = measure_spill_text(text, &sheet.get_format(row, col), app, window);
    let padding = 8.0; // px_1 = 4px each side
    let available_width = cell_width - padding;

    if text_width <= available_width {
        return None; // Text fits, no spill needed
    }

    // Calculate how many columns we can spill into
    let overflow_needed = text_width - available_width;
    let mut spill_width: f32 = 0.0;
    let mut check_col = col + 1;
    let max_col = col + 10; // Limit spillover to prevent runaway

    while spill_width < overflow_needed && check_col < max_col {
        // Check if adjacent cell is empty
        let adjacent_display = sheet.get_formatted_display(row, check_col);
        if !adjacent_display.is_empty() {
            break; // Adjacent cell has content, stop spilling
        }

        // Add this column's width to spill area
        let adj_col_width = app.metrics.col_width(app.col_width(check_col));
        spill_width += adj_col_width;
        check_col += 1;
    }

    if spill_width > 0.0 {
        Some(spill_width)
    } else {
        None
    }
}

/// Check if a cell's text should be rendered by the spill overlay instead of the normal cell.
/// Use this in render_cell to avoid double-drawing text.
///
/// Returns true if:
/// - Text overflows the cell width
/// - Alignment allows spilling (left-aligned or General for text)
/// - There's at least one adjacent empty cell to spill into
///
/// When this returns true, render_cell should NOT draw the text - the spill overlay will handle it.
///
/// Excel parity: selection does NOT clip overflow — the overlay owns spilling
/// text in every state except editing (the inline editor draws its own text).
/// The overlay renders above per-cell selection tints, so tinted cells show
/// normal-weight text on top of the highlight, exactly like Excel.
/// The overlay's skip condition MUST mirror this predicate or text double-draws
/// (stacked antialiasing reads as faux bold).
#[inline]
fn should_use_spill_overlay(
    data_row: usize,
    col: usize,
    text: &str,
    cell_width: f32,
    alignment: Alignment,
    is_editing: bool,
    sheet: &Sheet,
    app: &Spreadsheet,
    window: &Window,
) -> bool {
    // The inline editor owns text while editing
    if is_editing {
        return false;
    }

    // Check if this cell would spill (text overflows AND can spill into adjacent cells)
    calculate_text_spill(data_row, col, text, cell_width, alignment, sheet, app, window).is_some()
}

/// Returns the base background color for a cell (ignoring selection state).
/// Selection is rendered as a semi-transparent overlay on top.
fn cell_base_background(
    app: &Spreadsheet,
    is_editing: bool,
    custom_bg: Option<[u8; 4]>,
    cell_style_bg: Option<Hsla>,
) -> Hsla {
    if is_editing {
        app.token(TokenKey::EditorBg)
    } else if let Some([r, g, b, a]) = custom_bg {
        Hsla::from(gpui::Rgba {
            r: r as f32 / 255.0,
            g: g as f32 / 255.0,
            b: b as f32 / 255.0,
            a: a as f32 / 255.0,
        })
    } else if let Some(bg) = cell_style_bg {
        bg
    } else {
        app.token(TokenKey::CellBg)
    }
}

/// Resolved cell style properties from a semantic CellStyle.
struct ResolvedCellStyle {
    fill: Option<Hsla>,
    text: Option<Hsla>,
    border: Option<Hsla>,
    border_top_only: bool,
    bold: bool,
    italic: bool,
}

impl ResolvedCellStyle {
    fn none() -> Self {
        Self { fill: None, text: None, border: None, border_top_only: false, bold: false, italic: false }
    }
}

fn resolve_cell_style(app: &Spreadsheet, style: CellStyle) -> ResolvedCellStyle {
    match style {
        CellStyle::None => ResolvedCellStyle::none(),
        CellStyle::Error => ResolvedCellStyle {
            fill: Some(app.token(TokenKey::CellStyleErrorBg)),
            text: Some(app.token(TokenKey::CellStyleErrorText)),
            border: Some(app.token(TokenKey::CellStyleErrorBorder)),
            border_top_only: false,
            bold: false,
            italic: false,
        },
        CellStyle::Warning => ResolvedCellStyle {
            fill: Some(app.token(TokenKey::CellStyleWarningBg)),
            text: Some(app.token(TokenKey::CellStyleWarningText)),
            border: Some(app.token(TokenKey::CellStyleWarningBorder)),
            border_top_only: false,
            bold: false,
            italic: false,
        },
        CellStyle::Success => ResolvedCellStyle {
            fill: Some(app.token(TokenKey::CellStyleSuccessBg)),
            text: Some(app.token(TokenKey::CellStyleSuccessText)),
            border: Some(app.token(TokenKey::CellStyleSuccessBorder)),
            border_top_only: false,
            bold: false,
            italic: false,
        },
        CellStyle::Input => ResolvedCellStyle {
            fill: Some(app.token(TokenKey::CellStyleInputBg)),
            text: Some(app.token(TokenKey::CellStyleInputBorder)),
            border: Some(app.token(TokenKey::CellStyleInputBorder)),
            border_top_only: false,
            bold: false,
            italic: false,
        },
        CellStyle::Total => ResolvedCellStyle {
            fill: Some(app.token(TokenKey::CellStyleTotalBorder).opacity(0.12)),
            text: None,
            border: Some(app.token(TokenKey::CellStyleTotalBorder)),
            border_top_only: true,
            bold: true,
            italic: false,
        },
        CellStyle::Note => ResolvedCellStyle {
            fill: Some(app.token(TokenKey::CellStyleNoteBg)),
            text: Some(app.token(TokenKey::CellStyleNoteText)),
            border: None,
            border_top_only: false,
            bold: false,
            italic: true,
        },
    }
}

/// Returns the base background color for a cell, with role-based styling.
/// Priority: is_editing > custom_bg > cell_style_bg > role_style > default
fn cell_base_background_with_role(
    app: &Spreadsheet,
    is_editing: bool,
    custom_bg: Option<[u8; 4]>,
    cell_style_bg: Option<Hsla>,
    role_style: Option<&crate::role_styles::RoleStyle>,
) -> Hsla {
    if is_editing {
        app.token(TokenKey::EditorBg)
    } else if let Some([r, g, b, a]) = custom_bg {
        Hsla::from(gpui::Rgba {
            r: r as f32 / 255.0,
            g: g as f32 / 255.0,
            b: b as f32 / 255.0,
            a: a as f32 / 255.0,
        })
    } else if let Some(bg) = cell_style_bg {
        bg
    } else if let Some(bg) = role_style.and_then(|rs| rs.background) {
        bg
    } else {
        app.token(TokenKey::CellBg)
    }
}

/// Returns the selection overlay color (semi-transparent) for layering on top of cell background.
/// For formula refs, uses the color index to pick from the rotating palette.
/// Selection ALWAYS takes precedence over formula ref highlighting.
fn selection_overlay_color(app: &Spreadsheet, is_active: bool, is_selected: bool, formula_ref_color: Option<usize>) -> Option<Hsla> {
    // Selection overlay takes precedence over formula ref (user sees their selection clearly)
    let painter_active = app.mode == crate::mode::Mode::FormatPainter;
    if is_active {
        // Active cell gets slightly stronger highlight
        // Format Painter: accent tint so user knows they're about to paint
        let base = if painter_active { app.token(TokenKey::Accent) } else { app.token(TokenKey::SelectionBg) };
        Some(base.opacity(0.5))
    } else if is_selected {
        let base = if painter_active { app.token(TokenKey::Accent) } else { app.token(TokenKey::SelectionBg) };
        Some(base.opacity(0.4))
    } else if let Some(color_idx) = formula_ref_color {
        // Formula reference highlight with per-ref color (semi-transparent)
        Some(ref_color_hsla(color_idx).opacity(0.25))
    } else {
        None
    }
}

/// Get the HSLA color for a formula reference by index (0-7 rotating)
fn ref_color_hsla(color_idx: usize) -> Hsla {
    use crate::app::REF_COLORS;
    let color = REF_COLORS[color_idx % 8];
    rgb(color).into()
}

/// Selection tint may be translucent; the perimeter must stay solid on every cell.
fn selection_outline_color(app: &Spreadsheet) -> Hsla {
    let mut color = app.token(TokenKey::CellBorderFocus);
    color.a = 1.0;
    color
}

fn cell_border(app: &Spreadsheet, is_editing: bool, is_active: bool, is_selected: bool, _formula_ref_color: Option<usize>) -> Hsla {
    // Selection border ALWAYS wins over formula ref (user needs to see what they've selected)
    // Formula ref borders are now drawn as dashed overlays (render_formula_ref_borders)
    if is_editing || is_active {
        app.token(TokenKey::CellBorderFocus)
    } else if is_selected {
        // Format Painter: accent-tinted selection border
        if app.mode == crate::mode::Mode::FormatPainter {
            app.token(TokenKey::Accent)
        } else {
            selection_outline_color(app)
        }
    } else {
        // Formula refs use dashed border overlay, not per-cell solid borders
        app.token(TokenKey::GridLines)
    }
}

fn cell_text_color(app: &Spreadsheet, is_editing: bool, is_selected: bool, is_multi_edit_preview: bool) -> Hsla {
    if is_editing {
        app.token(TokenKey::EditorText)
    } else if is_multi_edit_preview {
        // Show preview text in a muted/dimmed color to distinguish from the active edit cell
        app.token(TokenKey::TextMuted)
    } else if is_selected {
        // Use SelectionText token — most themes match TextPrimary,
        // but VisiCalc uses black for inverse-video on solid green selection
        app.token(TokenKey::SelectionText)
    } else {
        app.token(TokenKey::CellText)
    }
}

/// Render dashed borders around formula reference ranges.
/// Uses canvas to draw dashed rectangles around each unique referenced range.
/// Only renders when in formula edit mode with at least one reference.
/// Only shows in the active pane (where editing is happening).
fn render_formula_ref_borders(app: &Spreadsheet, pane_side: Option<SplitSide>) -> impl IntoElement {
    // Only render in formula edit mode
    if !app.mode.is_formula() && !(app.mode.is_editing() && app.is_formula_content()) {
        return div().into_any_element();
    }

    // Only show formula ref borders in the active pane
    let is_active_pane = match pane_side {
        None => true, // No split, always show
        Some(side) => side == app.split_active_side,
    };
    if !is_active_pane {
        return div().into_any_element();
    }

    let refs = &app.formula_highlighted_refs;
    if refs.is_empty() {
        return div().into_any_element();
    }

    // Collect unique ranges with their color indices
    // We deduplicate by RefKey so each range gets one border
    let mut seen_keys = std::collections::HashSet::new();
    let mut ranges = Vec::new();

    for fref in refs {
        if fref.sheet.is_some_and(|sheet| sheet != app.cached_sheet_id()) { continue; }
        if seen_keys.insert(fref.key.clone()) {
            ranges.push(fref);
        }
    }

    // Each frozen/scrolling region has its own origin and clipping bounds,
    // exactly like cells and merge overlays. cell_rect() only accounts for the
    // scrolling origin and used to paint B3's outline over A2 with frozen A/1.
    let view_state = get_pane_view_state(app, pane_side);
    let header_width = crate::app::HEADER_WIDTH * app.metrics.zoom;
    let mut layers = Vec::new();
    for region in grid_overlay_regions(app, view_state) {
        let mut projected = Vec::new();
        for fref in &ranges {
            if fref.sheet.is_some() && (app.table_view_installed || app.filter_state.sort.is_some()) {
                let visible = app.row_view.visible_rows();
                let first = visible.partition_point(|&r| r < region.row);
                let rows = visible.iter().skip(first).copied().take_while(|r| *r < region.row + region.rows)
                    .filter(|r| app.displayed_row_height(*r) > 0.0);
                let end = fref.end.unwrap_or(fref.start);
                for (start,last) in crate::table_formula_editor::projected_runs(&app.row_view, fref.start.0..end.0 + 1, rows) {
                    projected.push((RefKey::new(start,fref.start.1,last,end.1),fref.color_index));
                }
            } else { projected.push((fref.key.clone(), fref.color_index)); }
        }
        let range_bounds: Vec<(Bounds<Pixels>, Hsla)> = projected.iter()
            .filter_map(|(key, color_idx)| {
                let (x, y, width, height) = formula_ref_rect(
                    key, region,
                    |c| if app.is_col_hidden(c) { 0.0 } else { app.metrics.col_width(app.col_width(c)) },
                    |r| app.displayed_row_height(r),
                )?;
                if width <= 0.0 || height <= 0.0 { return None; }
                let mut color: Hsla = rgb(REF_COLORS[*color_idx % 8]).into();
                color.a = 1.0;
                Some((Bounds { origin: Point::new(px(x), px(y)), size: Size { width: px(width), height: px(height) } }, color))
            }).collect();
        if range_bounds.is_empty() { continue; }
        let borders = canvas(
            move |_bounds, _window, _cx| range_bounds,
            move |canvas_bounds, range_bounds, window, _cx| {
                for (cell_bounds, color) in &range_bounds {
                    window.paint_quad(gpui::quad(
                        Bounds {
                            origin: Point::new(
                                canvas_bounds.origin.x + cell_bounds.origin.x,
                                canvas_bounds.origin.y + cell_bounds.origin.y,
                            ),
                            size: cell_bounds.size,
                        },
                        px(0.0), gpui::transparent_black(), px(2.0), *color,
                        BorderStyle::Dashed,
                    ));
                }
            },
        ).absolute().inset_0().size_full();
        layers.push(overlay_region_container(region, header_width).child(borders));
    }
    div().absolute().inset_0().children(layers).into_any_element()
}

/// Overlay keys use projected slots; visibility and row sizes belong to
/// canonical rows. Hidden slots have no height in the rendered grid.
#[cfg(test)]
fn formula_overlay_row_height(
    slot: usize, projection: Option<&visigrid_engine::filter::RowView>,
    hidden: impl Fn(usize) -> bool, height: impl Fn(usize) -> f32,
) -> f32 {
    let row = if let Some(view) = projection {
        if !view.is_view_row_visible(slot) { return 0.0; }
        view.view_to_data(slot)
    } else { slot };
    if hidden(row) { 0.0 } else { height(row) }
}

/// Preserve offscreen origins: the containing pane clips the original outline
/// rather than inventing a new border along its clipping edge.
fn formula_ref_rect(
    key: &RefKey, region: OverlayRegion,
    col_width: impl Fn(usize) -> f32, row_height: impl Fn(usize) -> f32,
) -> Option<(f32, f32, f32, f32)> {
    let (r1, c1, r2, c2) = match *key {
        RefKey::Cell { row, col } => (row, col, row, col),
        RefKey::Range { r1, c1, r2, c2 } => (r1, c1, r2, c2),
    };
    let range = visigrid_engine::sheet::MergedRegion::new(r1, c1, r2, c2);
    if !range.overlaps_viewport(region.row, region.col, region.rows, region.cols) {
        return None;
    }
    Some(range.pixel_rect(region.row, region.col, col_width, row_height))
}

/// Render the "marching ants" border around the copy/cut source range.
/// Drawn only on the sheet the range was copied from, in a cell-background
/// base with moving accent dashes, so it stays visible on top of the
/// selection border (same color) when the copied range is still selected.
/// Non-interactive (clicks pass through).
fn render_clipboard_border(app: &Spreadsheet, cx: &mut Context<Spreadsheet>, pane_side: Option<SplitSide>) -> impl IntoElement {
    let Some((r1, c1, r2, c2)) = app.clipboard_visual_range else {
        return div().into_any_element();
    };
    if app.clipboard_visual_sheet.is_some_and(|id| id != app.sheet(cx).id) {
        return div().into_any_element();
    }

    // Only show in the active pane (same logic as formula ref borders)
    let is_active_pane = match pane_side {
        None => true,
        Some(side) => side == app.split_active_side,
    };
    if !is_active_pane {
        return div().into_any_element();
    }

    let view_state = get_pane_view_state(app, pane_side);
    let key = RefKey::new(r1, c1, r2, c2);
    let mut ant: Hsla = app.token(TokenKey::SelectionBorder);
    ant.a = 1.0;
    let mut base: Hsla = app.token(TokenKey::CellBg);
    base.a = 1.0;
    let layers: Vec<_> = grid_overlay_regions(app, view_state).into_iter().filter_map(|region| {
        let (x, y, width, height) = formula_ref_rect(&key, region,
            |c| app.displayed_col_width(c), |r| app.displayed_row_height(r))?;
        if width <= 0.0 || height <= 0.0 { return None; }
        let border = canvas(move |_bounds, _window, _cx| (), move |bounds, (), window, _cx| {
            let ox: f32 = bounds.origin.x.into();
            let oy: f32 = bounds.origin.y.into();
            paint_marching_ants(window, ox + x, oy + y, width, height, ant, base);
        }).absolute().inset_0().size_full();
        Some(overlay_region_container(region, app.metrics.header_w).child(border))
    }).collect();
    div().absolute().inset_0().children(layers).into_any_element()
}

/// One clock for every copy border, so the ants move at a steady speed.
fn ants_epoch() -> std::time::Instant {
    static EPOCH: std::sync::OnceLock<std::time::Instant> = std::sync::OnceLock::new();
    *EPOCH.get_or_init(std::time::Instant::now)
}

/// Paint a 2px border whose dashes run clockwise around the rectangle.
fn paint_marching_ants(window: &mut Window, x: f32, y: f32, w: f32, h: f32, ant: Hsla, base: Hsla) {
    const TH: f32 = 2.0;
    const DASH: f32 = 5.0;
    const PERIOD: f32 = 10.0;
    // 24px/s in 2px steps, matching the ~12 Hz redraw timer.
    let phase = ((ants_epoch().elapsed().as_secs_f32() * 12.0).floor() * 2.0) % PERIOD;
    let rect = |rx: f32, ry: f32, rw: f32, rh: f32| Bounds {
        origin: Point::new(px(rx), px(ry)),
        size: Size { width: px(rw), height: px(rh) },
    };
    // Base: the gaps between dashes, so the border reads over a selection.
    for r in [rect(x, y, w, TH), rect(x, y + h - TH, w, TH), rect(x, y, TH, h), rect(x + w - TH, y, TH, h)] {
        window.paint_quad(gpui::fill(r, base));
    }
    // Edges in clockwise order: (start x, start y, dx, dy, length).
    let edges = [
        (x, y, 1.0, 0.0, w),
        (x + w - TH, y, 0.0, 1.0, h),
        (x + w, y + h - TH, -1.0, 0.0, w),
        (x, y + h, 0.0, -1.0, h),
    ];
    let mut offset = 0.0;
    for (sx, sy, dx, dy, len) in edges {
        // First dash start on this edge, in edge coordinates (may be negative).
        let mut d = (phase - offset).rem_euclid(PERIOD) - PERIOD;
        while d < len {
            let (a, b) = (d.max(0.0), (d + DASH).min(len));
            if b > a {
                let (px0, py0) = (sx + dx * a, sy + dy * a);
                let (px1, py1) = (sx + dx * b, sy + dy * b);
                let r = if dy == 0.0 {
                    rect(px0.min(px1), py0, (px1 - px0).abs(), TH)
                } else {
                    rect(px0, py0.min(py1), TH, (py1 - py0).abs())
                };
                window.paint_quad(gpui::fill(r, ant));
            }
            d += PERIOD;
        }
        offset += len;
    }
}

/// Each overlay uses the same four regions and one-pixel dividers as the cell grid.
/// Coordinates inside a region are relative to its own first row/column.
#[derive(Clone, Copy, Debug)]
struct OverlayRegion {
    row: usize,
    col: usize,
    rows: usize,
    cols: usize,
    x: f32,
    y: f32,
    width: Option<f32>,
    height: Option<f32>,
}

#[cfg(test)]
fn overlay_regions(
    view: &WorkbookViewState, rows: usize, cols: usize,
    frozen_width: f32, frozen_height: f32,
) -> Vec<OverlayRegion> {
    let fr = view.frozen_rows;
    let fc = view.frozen_cols;
    let mut regions = Vec::new();
    let xs = if fc == 0 {
        vec![(view.scroll_col, cols, 0.0, None)]
    } else {
        vec![(0, fc, 0.0, Some(frozen_width)),
             (view.scroll_col.max(fc), cols.saturating_sub(fc), frozen_width + 1.0, None)]
    };
    let ys = if fr == 0 {
        vec![(view.scroll_row, rows, 0.0, None)]
    } else {
        vec![(0, fr, 0.0, Some(frozen_height)),
             (view.scroll_row.max(fr), rows.saturating_sub(fr), frozen_height + 1.0, None)]
    };
    for (row, rows, y, height) in ys {
        for &(col, cols, x, width) in &xs {
            if rows > 0 && cols > 0 {
                regions.push(OverlayRegion { row, col, rows, cols, x, y, width, height });
            }
        }
    }
    regions
}

fn grid_overlay_regions(app: &Spreadsheet, view: &WorkbookViewState) -> Vec<OverlayRegion> {
    pane_regions(view, &app.pane_rows(view), &app.pane_cols(view))
}

fn pane_regions(view: &WorkbookViewState, rows: &crate::pane_layout::AxisLayout, cols: &crate::pane_layout::AxisLayout) -> Vec<OverlayRegion> {
    let mut regions = Vec::new();
    let row_bands = [(&rows.frozen, 0, 0.0, Some((rows.body_offset - 1.0).max(0.0))),
        (&rows.body, view.scroll_row.max(view.frozen_rows), rows.body_offset, None)];
    let col_bands = [(&cols.frozen, 0, 0.0, Some((cols.body_offset - 1.0).max(0.0))),
        (&cols.body, view.scroll_col.max(view.frozen_cols), cols.body_offset, None)];
    for (slots, row, y, height) in row_bands {
        let Some(last_row) = slots.last() else { continue; };
        for (slots, col, x, width) in col_bands {
            let Some(last_col) = slots.last() else { continue; };
            regions.push(OverlayRegion { row, col, rows: last_row.index + 1 - row, cols: last_col.index + 1 - col, x, y, width, height });
        }
    }
    regions
}

fn overlay_region_container(region: OverlayRegion, header_width: f32) -> Div {
    let mut layer = div().absolute().left(px(header_width + region.x)).top(px(region.y))
        .overflow_hidden();
    layer = if let Some(width) = region.width { layer.w(px(width)) } else { layer.right_0() };
    if let Some(height) = region.height { layer.h(px(height)) } else { layer.bottom_0() }
}

/// Pre-computed geometry for a visible merge overlay.
struct VisibleMerge {
    origin_row: usize,
    origin_col: usize,
    end_row: usize,
    end_col: usize,
    x: f32,
    y: f32,
    width: f32,
    height: f32,
    /// The merge reaches the last visible row / column, so no cell below /
    /// to the right is drawn to own that shared edge; the merge draws it.
    at_bottom: bool,
    at_right: bool,
}

/// Collect merges that overlap the current viewport.
///
/// Pure geometry — no gpui types. Takes scroll position + viewport size,
/// returns merge regions with their pixel rects.
fn collect_visible_merges(
    app: &Spreadsheet,
    cx: &App,
    scroll_row: usize,
    scroll_col: usize,
    visible_rows: usize,
    visible_cols: usize,
) -> Vec<VisibleMerge> {
    let live_sheet = app.sheet(cx);
    let sheet = app
        .review_source_sheet(live_sheet.id)
        .unwrap_or(live_sheet);
    if sheet.merged_regions.is_empty() {
        return Vec::new();
    }


    // Merges are stored in data rows but drawn among view rows. Under a sort
    // or filter, place each merge where its rows are displayed; one whose rows
    // are hidden, split or reordered can't be drawn as a block, so skip it
    // (sorts and filters refuse to move merged rows, so this is rare).
    let row_view = &app.row_view;
    let remap = row_view.is_filtered() || row_view.is_sorted() || app.has_hidden_rows();

    let mut out = Vec::new();
    for stored in &sheet.merged_regions {
        let shown;
        let merge = if remap {
            let Some(region) = merge_in_slots(stored, row_view, app.display_hidden_rows()) else { continue };
            shown = region;
            &shown
        } else {
            stored
        };
        if !merge.overlaps_viewport(scroll_row, scroll_col, visible_rows, visible_cols) {
            continue;
        }

        // Use pixel_rect for rect computation — same math as col_x_offset/row_y_offset
        // but via the engine's pure geometry method (testable without gpui).
        // Note: col_x_offset applies pixel snapping; we do the same via metrics helpers.
        let (x, y, width, height) = merge.pixel_rect(
            scroll_row,
            scroll_col,
            |c| app.displayed_col_width(c),
            |r| app.displayed_row_height(r),
        );

        out.push(VisibleMerge {
            at_bottom: merge.end.0 + 1 >= scroll_row + visible_rows,
            at_right: merge.end.1 + 1 >= scroll_col + visible_cols,
            origin_row: stored.start.0,
            origin_col: stored.start.1,
            end_row: stored.end.0,
            end_col: stored.end.1,
            x,
            y,
            width,
            height,
        });
    }
    out
}

/// Where a stored merge appears in display order (the visible-row index the
/// grid scrolls by), or None when its rows are hidden, split apart or
/// reordered, so it can't be drawn as one block.
fn merge_in_view(
    stored: &visigrid_engine::sheet::MergedRegion,
    row_view: &visigrid_engine::filter::RowView,
) -> Option<visigrid_engine::sheet::MergedRegion> {
    // O(1) lookups (RowView keeps the inverse of its display order), so
    // mapping every merge each frame stays linear in the number of merges.
    let sv = row_view.visible_index_of_data(stored.start.0)?;
    let ev = row_view.visible_index_of_data(stored.end.0)?;
    (ev >= sv && ev - sv == stored.end.0 - stored.start.0)
        .then(|| visigrid_engine::sheet::MergedRegion::new(sv, stored.start.1, ev, stored.end.1))
}

/// Pane geometry uses view slots with zero extent for hidden rows, rather
/// than visible ranks. Keep #117's constant-time inverse lookup, then recover
/// those slots for the shared geometry used by cells and overlays.
fn merge_in_slots(
    stored: &visigrid_engine::sheet::MergedRegion,
    rows: &visigrid_engine::filter::RowView,
    hidden: Option<&std::collections::BTreeSet<usize>>,
) -> Option<visigrid_engine::sheet::MergedRegion> {
    if hidden.is_some_and(|hidden| hidden.range(stored.start.0..=stored.end.0).next().is_some()) {
        return None;
    }
    let mut displayed = merge_in_view(stored, rows)?;
    displayed.start.0 = rows.nth_visible(displayed.start.0)?;
    displayed.end.0 = rows.nth_visible(displayed.end.0)?;
    Some(displayed)
}

/// Build the gpui element for a single merge overlay.
///
/// Layers (bottom → top): background → selection tint → text → user borders → selection border.
/// Has `.id()` and mouse handlers — this IS the interactive surface for the merge.
fn render_merge_div(
    m: &VisibleMerge,
    app: &Spreadsheet,
    window: &Window,
    cx: &mut Context<Spreadsheet>,
    view_state: &WorkbookViewState,
    pane_side: Option<SplitSide>,
    editing: bool,
    show_gridlines: bool,
    gridline_color: Hsla,
    sel_border_color: Hsla,
    user_border_color: Hsla,
) -> Stateful<Div> {
    let live_sheet = app.sheet(cx);
    let (sheet, display_row) = app
        .review_endpoint_sheet_row(live_sheet.id, m.origin_row)
        .unwrap_or((live_sheet, m.origin_row));
    let format = sheet.get_format(display_row, m.origin_col);
    let merge_cell_style = resolve_cell_style(app, format.cell_style);
    let bg = cell_base_background(app, false, format.background_color, merge_cell_style.fill);
    let is_editing_this = editing && view_state.active_cell() == (m.origin_row, m.origin_col);

    // 1. Background + position
    let mut merge_div = div()
        .id(ElementId::Name(
            format!("merge-{}-{}", m.origin_row, m.origin_col).into()
        ))
        .absolute()
        .left(px(m.x))
        .top(px(m.y))
        .w(px(m.width))
        .h(px(m.height))
        .overflow_hidden()
        .bg(bg)
        .flex();

    // User borders, resolved first: an edge with a border draws no gridline
    // (as for cells), or the border sits a pixel inside the gridline frame.
    let (mut b_top, b_right, b_bottom, mut b_left) =
        sheet.get_merge(display_row, m.origin_col).map_or_else(
            || {
                let format = sheet.get_format(display_row, m.origin_col);
                (
                    format.border_top,
                    format.border_right,
                    format.border_bottom,
                    format.border_left,
                )
            },
            |merge| sheet.resolve_merge_borders(merge),
        );
    // The merge owns its top and left edges, so like an ordinary cell it
    // resolves them against what's beside it: the bottom edge of the row
    // displayed above (across its columns) and the right edge of the column
    // before it. Otherwise a header's bottom rule stops short of a merged
    // cell below it.
    let row_view = &app.row_view;
    let above = row_view.visible_index_of_data(m.origin_row)
        .and_then(|rank| row_view.nth_visible(rank))
        .and_then(|slot| crate::pane_layout::row_neighbors(row_view, app.display_hidden_rows(), slot).0);
    if let Some(a) = above {
        for col in m.origin_col..=m.end_col {
            b_top = max_border(b_top, edge_of(sheet, a, col, Edge::Bottom));
        }
    }
    if m.origin_col > 0 {
        for row in m.origin_row..=m.end_row {
            b_left = max_border(b_left, edge_of(sheet, row, m.origin_col - 1, Edge::Right));
        }
    }
    // Unfilled merges show perimeter gridlines; fills replace the default grid.
    // Same single-ownership rule as cells: a merge draws its top and left
    // edges; the cells below and to the right draw the shared bottom and right
    // edges as their own top/left, unless the merge reaches the viewport edge.
    // Drawing both doubled the line, and drew it inside the merge, a few
    // pixels off the column/row line beside it.
    if show_gridlines && format.background_color.is_none() && merge_cell_style.fill.is_none() {
        merge_div = merge_div.border_color(gridline_color);
        if m.origin_row > 0 && !b_top.is_set() { merge_div = merge_div.border_t_1(); }
        if m.origin_col > 0 && !b_left.is_set() { merge_div = merge_div.border_l_1(); }
        if m.at_bottom && !b_bottom.is_set() { merge_div = merge_div.border_b_1(); }
        if m.at_right && !b_right.is_set() { merge_div = merge_div.border_r_1(); }
    }

    if app.sheet(cx).comment(m.origin_row, m.origin_col).is_some() {
        merge_div = merge_div.child(crate::comments::indicator(m.origin_row, m.origin_col, cx));
    }

    if crate::comments::previews_enabled(cx) && app.mode.is_navigation() && app.sheet(cx).comment(m.origin_row, m.origin_col).is_some() {
        merge_div = merge_div.hoverable_tooltip(crate::comments::preview(app, m.origin_row, m.origin_col, cx));
    }

    // 2. Selection tint
    let is_active = view_state.active_cell() == (m.origin_row, m.origin_col)
        || (view_state.active_cell().0 >= m.origin_row && view_state.active_cell().0 <= m.end_row
            && view_state.active_cell().1 >= m.origin_col && view_state.active_cell().1 <= m.end_col);
    let is_selected = is_merge_in_selection(view_state, m.origin_row, m.origin_col, m.end_row, m.end_col);

    if !is_editing_this {
        if let Some(overlay_color) = selection_overlay_color(app, is_active, is_selected, None) {
            merge_div = merge_div.child(
                div().absolute().inset_0().bg(overlay_color)
            );
        }
    }

    // 3. Text (skip if editing origin — caret renders in inline cell)
    if !is_editing_this {
        let is_number = matches!(
            sheet.get_computed_value(display_row, m.origin_col),
            Value::Number(_)
        );

        merge_div = match format.alignment {
            Alignment::General => {
                if is_number { merge_div.justify_end() } else { merge_div.justify_start() }
            }
            Alignment::Left => merge_div.justify_start(),
            Alignment::Center | Alignment::CenterAcrossSelection => merge_div.justify_center(),
            Alignment::Right => merge_div.justify_end(),
        };

        merge_div = match format.vertical_alignment {
            VerticalAlignment::Top => merge_div.items_start(),
            VerticalAlignment::Middle => merge_div.items_center(),
            VerticalAlignment::Bottom => merge_div.items_end(),
        };

        let value = if app.show_formulas() {
            sheet.get_raw(display_row, m.origin_col)
        } else {
            let display = sheet.get_formatted_display_locale(display_row, m.origin_col, crate::settings::number_locale(cx));
            if !app.show_zeros() && display == "0" {
                String::new()
            } else {
                display
            }
        };

        if !value.is_empty() {
            merge_div = merge_div.px_1().child(
                render_merge_text(&value, &format, app, window)
            );
        }
    }

    // 4. User borders (non-interactive overlay — no .id()); resolved above.
    if !is_selected && !is_active && (b_top.is_set() || b_left.is_set() || (b_right.is_set() && m.at_right) || (b_bottom.is_set() && m.at_bottom)) {
        // Same colour rule as ordinary cells: the first stored edge colour,
        // else the theme's. Merges always used the theme colour, so a grey
        // header rule drew black under a merged header and grey beside it.
        let stored = b_top.color.or(b_right.color).or(b_bottom.color).or(b_left.color);
        let edge_color = stored
            .map(|[r, g, b, a]| -> Hsla { Rgba { r: r as f32 / 255.0, g: g as f32 / 255.0, b: b as f32 / 255.0, a: a as f32 / 255.0 }.into() })
            .unwrap_or(user_border_color);
        merge_div = merge_div.child(
            non_interactive_overlay()
                .border_color(edge_color)
                .when(b_top.is_set(), |d| d.border_t_1())
                // Bottom/right belong to the neighbouring cells (resolved from
                // this merge's edge in cell_user_borders) except at the viewport edge.
                .when(b_right.is_set() && m.at_right, |d| d.border_r_1())
                .when(b_bottom.is_set() && m.at_bottom, |d| d.border_b_1())
                .when(b_left.is_set(), |d| d.border_l_1())
        );
    }

    // 5. Selection border (on top of everything — wins over user borders visually)
    if is_selected || is_active {
        // Replace the merge perimeter rather than nesting another outline inside it.
        merge_div = merge_div.border_2().border_color(sel_border_color);
    }

    // Mouse handlers: the overlay IS the interactive surface for merges.
    let origin_row = m.origin_row;
    let origin_col = m.origin_col;
    let end_row = m.end_row;
    let end_col = m.end_col;

    merge_div
        .cursor(CursorStyle::Crosshair) // Grid interior = crosshair
        .on_mouse_down(MouseButton::Left, cx.listener(move |this, event: &MouseDownEvent, _, cx| {
            if this.renaming_sheet.is_some() {
                this.confirm_sheet_rename(cx);
            }
            if this.mode.is_overlay() || this.inspector_visible || (this.filter_dropdown_col.is_some() || this.table_filter_dropdown.is_some()) {
                return;
            }
            if this.resizing_col.is_some() || this.resizing_row.is_some() {
                return;
            }
            if this.is_fill_dragging() {
                return;
            }

            this.activate_pane(pane_side, cx);

            let target_row = origin_row;
            let target_col = origin_col;
            let merge_end = Some((end_row, end_col));

            if this.mode.is_formula() {
                if event.modifiers.shift {
                    this.formula_shift_click_ref(target_row, target_col, cx);
                } else {
                    this.formula_start_drag(target_row, target_col, cx);
                }
                return;
            }

            if this.mode == crate::mode::Mode::FormatPainter {
                this.start_drag_selection(target_row, target_col, cx);
                return;
            }

            // If editing, commit the current edit before navigating to this merge
            if this.mode.is_editing() {
                let active = this.active_view_state().active_cell();
                if (target_row, target_col) != active {
                    this.commit_pending_edit(cx);
                    if this.mode.is_editing() { return; }
                }
            }

            if event.click_count == 2 {
                this.select_cell(target_row, target_col, false, cx);
                this.start_edit(cx);
                this.maybe_show_f2_tip(cx);
            } else if event.modifiers.shift {
                this.select_cell(target_row, target_col, true, cx);
            } else if event.modifiers.control || event.modifiers.platform {
                this.start_ctrl_drag_selection(target_row, target_col, cx);
            } else {
                this.start_drag_selection(target_row, target_col, cx);
            }

            // Expand selection to cover full merge region
            if let Some(merge_br) = merge_end {
                if merge_br != (target_row, target_col) {
                    let (anchor_row, anchor_col) = this.active_view_state().active_cell();
                    let far_row = if anchor_row <= target_row { merge_br.0 } else { target_row };
                    let far_col = if anchor_col <= target_col { merge_br.1 } else { target_col };
                    this.active_view_state_mut().set_selection_end(Some((far_row, far_col)));
                    cx.notify();
                }
            }
        }))
        .on_mouse_down(MouseButton::Right, cx.listener(move |this, event: &MouseDownEvent, _, cx| {
            if this.mode.is_overlay() || this.inspector_visible || (this.filter_dropdown_col.is_some() || this.table_filter_dropdown.is_some()) { return; }
            this.activate_pane(pane_side, cx);
            this.end_drag_selection(cx);
            this.select_cell(origin_row, origin_col, false, cx);
            this.active_view_state_mut().set_selection_end(Some((end_row, end_col)));
            this.show_context_menu(crate::app::ContextMenuKind::Cell, event.position, cx);
            cx.stop_propagation();
        }))
        .on_mouse_move(cx.listener(move |this, _event: &MouseMoveEvent, _, cx| {
            if this.inspector_visible || (this.filter_dropdown_col.is_some() || this.table_filter_dropdown.is_some()) {
                return;
            }
            if this.is_fill_dragging() || this.dragging_selection {
                this.note_drag_cell(origin_row, origin_col);
            }
            if this.is_fill_dragging() {
                this.continue_fill_drag(origin_row, origin_col, cx);
                return;
            }
            if this.dragging_selection {
                if this.mode.is_formula() {
                    this.formula_continue_drag(origin_row, origin_col, cx);
                } else {
                    this.continue_drag_selection(origin_row, origin_col, cx);
                }
            }
        }))
        .on_mouse_up(MouseButton::Left, cx.listener(move |this, event: &MouseUpEvent, _, cx| {
            if this.inspector_visible || (this.filter_dropdown_col.is_some() || this.table_filter_dropdown.is_some()) {
                return;
            }
            if this.is_fill_dragging() {
                let ctrl_held = event.modifiers.control || event.modifiers.platform;
                this.end_fill_drag(ctrl_held, cx);
                return;
            }
            if this.mode == crate::mode::Mode::FormatPainter {
                this.end_drag_selection(cx);
                this.apply_format_painter(cx);
                return;
            }
            this.end_drag_selection(cx);
        }))
}

/// Render merged cell overlays as absolutely-positioned elements.
///
/// The grid uses flex layout (rows of cells), which cannot support multi-row spans.
/// This overlay renders merged cells on top of the flex grid, covering the full
/// merged region. Origin and hidden cells in the flex grid become transparent
/// spacers (handled by render_cell), and this overlay paints the unified merged cell.
///
/// Z-order: cell grid → merge overlays → text spill → formula refs → popups
///
/// Each merge overlay has .id() and mouse handlers — it IS the interactive surface
/// for merged cells. Without these, clicks and drag selection through merges would break.
fn render_merge_overlays(
    app: &Spreadsheet,
    window: &Window,
    cx: &mut Context<Spreadsheet>,
    pane_side: Option<SplitSide>,
) -> AnyElement {
    let view_state = get_pane_view_state(app, pane_side);
    let editing = app.mode.is_editing();

    let show_gridlines = match &user_settings(cx).appearance.show_gridlines {
        Setting::Value(v) => *v,
        Setting::Inherit => true,
    };

    let regions = grid_overlay_regions(app, view_state);
    let header_width = crate::app::HEADER_WIDTH * app.metrics.zoom;
    let gridline_color = app.token(TokenKey::GridLines);
    let sel_border_color = selection_outline_color(app);
    let user_border_color = app.token(TokenKey::UserBorder);
    let mut layers = Vec::new();
    for region in regions {
        let visible_merges = collect_visible_merges(
            app, cx, region.row, region.col, region.rows, region.cols,
        );
        layers.push(overlay_region_container(region, header_width)
            .cursor(CursorStyle::Crosshair)
            .children(visible_merges.iter().map(|m| {
                render_merge_div(m, app, window, cx, view_state, pane_side, editing,
                    show_gridlines, gridline_color, sel_border_color, user_border_color)
            })));
    }
    div().absolute().inset_0().children(layers).into_any_element()
}

/// Check if a merge region overlaps the current selection.
fn is_merge_in_selection(
    view_state: &WorkbookViewState,
    merge_start_row: usize,
    merge_start_col: usize,
    merge_end_row: usize,
    merge_end_col: usize,
) -> bool {
    let (ar, ac) = view_state.active_cell();
    // Active cell is inside merge
    if ar >= merge_start_row && ar <= merge_end_row && ac >= merge_start_col && ac <= merge_end_col {
        return true;
    }
    // Selection range overlaps merge
    if view_state.is_primary_multi_cell() {
        let ((min_r, min_c), (max_r, max_c)) = view_state.primary_range();
        merge_end_row >= min_r && merge_start_row <= max_r
            && merge_end_col >= min_c && merge_start_col <= max_c
    } else {
        false
    }
}

/// Render formatted text for a merge overlay.
fn render_merge_text(
    value: &str,
    format: &visigrid_engine::cell::CellFormat,
    app: &Spreadsheet,
    window: &Window,
) -> AnyElement {
    let text_content: SharedString = value.to_string().into();
    let cs = resolve_cell_style(app, format.cell_style);
    let has_formatting = format.bold
        || format.italic
        || format.underline
        || format.strikethrough
        || format.font_family.is_some()
        || format.font_size.is_some()
        || effective_font_color(&format).is_some()
        || cs.bold || cs.italic || cs.text.is_some();

    let text_color = app.token(TokenKey::CellText);

    if has_formatting {
        let mut text_style = window.text_style();
        text_style.color = text_color;
        text_style.font_size = px(app.cell_font_size(None)).into();

        // Automatic text on an explicit fill contrasts with it (#22); the
        // cell style and an explicit font colour below override this.
        if format.font_color.is_none() {
            if let Some(rgba) = effective_font_color(&format) {
                text_style.color = rgba_to_hsla(rgba);
            }
        }

        // Cell style text color (explicit font_color wins below)
        if let Some(style_color) = cs.text {
            text_style.color = style_color;
        }

        if format.bold || cs.bold {
            text_style.font_weight = FontWeight::BOLD;
        }
        if format.italic || cs.italic {
            text_style.font_style = FontStyle::Italic;
        }
        if format.underline {
            text_style.underline = Some(UnderlineStyle {
                thickness: px(1.),
                ..Default::default()
            });
        }
        if format.strikethrough {
            text_style.strikethrough = Some(StrikethroughStyle {
                thickness: px(1.),
                ..Default::default()
            });
        }
        text_style.font_family = app.cell_font_family(format.font_family.as_deref());
        if let Some(rgba) = format.font_color {
            text_style.color = gpui::Hsla::from(gpui::Rgba {
                r: rgba[0] as f32 / 255.0,
                g: rgba[1] as f32 / 255.0,
                b: rgba[2] as f32 / 255.0,
                a: rgba[3] as f32 / 255.0,
            });
        }

        let styled = StyledText::new(text_content).with_default_highlights(&text_style, []);
        // TextRun has no size: cascade both explicit and default point sizes.
        div()
            .text_size(px(app.cell_font_size(format.font_size)))
            .child(styled)
            .into_any_element()
    } else {
        div()
            .text_color(text_color)
            .text_size(px(app.cell_font_size(None)))
            .font_family(app.cell_font_family(None))
            .child(text_content)
            .into_any_element()
    }
}

/// Render text that spills into adjacent empty cells (Excel-style overflow).
/// This is a separate overlay pass that draws AFTER all cell backgrounds,
/// ensuring spilled text isn't covered by neighboring cells.
///
/// Key invariants:
/// - Only left-aligned text (or General for text values) spills rightward
/// - Spill stops at first non-empty adjacent cell
/// - Editing cells don't spill (the inline editor owns text); selection
///   does NOT clip spill — Excel parity, overlay paints above selection tints
/// - This is paint-only: no hit testing (clicks go to underlying cells)
///
/// IMPORTANT: Spill text is rendered in a second pass as a paint-only overlay.
/// - Never attach IDs or handlers (hit testing must remain cell-based)
/// - Must render after cell backgrounds and before borders/selections
/// - Only for display mode (never during edit)
/// Breaking this will cause z-order, clipping, or selection bugs.
fn render_text_spill_overlay(
    app: &Spreadsheet,
    window: &Window,
    cx: &App,
    pane_side: Option<SplitSide>,
) -> impl IntoElement {
    let view = get_pane_view_state(app, pane_side);
    let header_width = crate::app::HEADER_WIDTH * app.metrics.zoom;
    div().absolute().inset_0().children(grid_overlay_regions(app, view).into_iter().map(|region| {
        overlay_region_container(region, header_width)
            .child(render_region_text_spill(app, window, cx, pane_side, region))
    }))
}

fn render_region_text_spill(
    app: &Spreadsheet, window: &Window, cx: &App,
    pane_side: Option<SplitSide>, region: OverlayRegion,
) -> AnyElement {
    // Get view state for this pane
    let view_state = get_pane_view_state(app, pane_side);
    let scroll_row = region.row;
    let scroll_col = region.col;
    let visible_rows = region.rows;
    let visible_cols = region.cols;
    let metrics = &app.metrics;

    // Collect spill runs: cells whose text overflows into adjacent empty cells
    // Use HashMap to dedupe by (data_row, col) - prevents double-draw with freeze panes
    struct SpillRun {
        x: f32,           // Screen X position (relative to grid)
        y: f32,           // Screen Y position
        base_width: f32,  // Original cell width (for alignment calculation)
        total_width: f32, // Cell width + spill width (paint region)
        height: f32,      // Cell height
        text: String,
        text_width: f32,  // Shaped text width for alignment
        text_color: Hsla,
        font_size: f32,
        font_family: Option<String>,
        alignment: Alignment, // For text positioning within base_width
        bold: bool,
        italic: bool,
        underline: bool,
    }

    let mut spill_runs: std::collections::HashMap<(usize, usize), SpillRun> = std::collections::HashMap::new();

    // Text colors: normal cells vs cells under the selection tint
    let cell_text = app.token(TokenKey::CellText);
    let selection_text = app.token(TokenKey::SelectionText);

    // Regions contain view-slot spans. Hidden slots consume no pixels.
    let mut next_y = 0.0;
    for view_row in scroll_row..scroll_row.saturating_add(visible_rows) {
        let row_height = app.displayed_row_height(view_row);
        if row_height <= 0.0 { continue; }
        let data_row = app.view_to_data(view_row, cx);
        let y = next_y;
        next_y += row_height;
        for col in scroll_col..scroll_col.saturating_add(visible_cols) {
            if app.is_col_hidden(col) { continue; }
            let sheet_id = app.sheet(cx).id;
            let (display_sheet, display_data_row) = app
                .review_endpoint_sheet_row(sheet_id, data_row)
                .unwrap_or_else(|| (app.sheet(cx), data_row));
            let geometry_sheet = app
                .review_source_sheet(sheet_id)
                .unwrap_or_else(|| app.sheet(cx));

            // Skip only the cell being edited (the inline editor owns its text).
            // MUST mirror should_use_spill_overlay exactly: exactly one layer
            // owns a spilling cell's text in every state, or the two copies
            // stack into faux-bold ("selected rows look bolded" field report).
            // Selection does NOT suppress spill — Excel parity: the overlay
            // paints above per-cell selection tints.
            if app.mode.is_editing() && view_state.active_cell() == (view_row, col) {
                continue;
            }

            // Review cells keep their text clipped inside the cell so markers,
            // strikethrough, and proposed values remain one coherent treatment.
            // The normal cell renderer owns their text during Review Mode.
            if app.review_change_at_source(sheet_id, data_row, col).is_some()
                || app.review_row_is_deleted(sheet_id, data_row)
            {
                continue;
            }

            // GUARD: Merged cells must not enter the spill scan.
            // Merge text is rendered by the merge overlay (render_merge_overlays).
            // If this guard is removed, merge-origin text will be drawn TWICE:
            // once by the overlay and once by the spill layer, causing visual
            // artifacts (double text, wrong z-order, misaligned spill runs).
            // The predicate get_merge() is tested in engine tests:
            //   test_merge_get_merge_covers_all_cells
            //   test_merge_with_text_still_detected_by_get_merge
            if geometry_sheet.get_merge(data_row, col).is_some() {
                continue;
            }

            // Get cell display value
            let display = display_sheet.get_formatted_display_locale(display_data_row, col, crate::settings::number_locale(cx));
            if display.is_empty() {
                continue;
            }

            // Get format and check if alignment allows spilling
            let format = display_sheet.get_format(display_data_row, col);
            let is_number = matches!(
                display_sheet.get_computed_value(display_data_row, col),
                Value::Number(_)
            );

            // Calculate cell width
            let col_width = metrics.col_width(app.col_width(col));

            // Center Across Selection: the overlay draws the title centered
            // over its whole span (MUST mirror cas_overlay_owned in render_cell).
            let cas_span = if format.alignment == Alignment::CenterAcrossSelection {
                let span = center_across_span_width(display_data_row, col, col_width, display_sheet, app);
                if span <= col_width + 0.5 {
                    continue; // No span: the cell draws it, centered in itself
                }
                Some(span)
            } else {
                None
            };

            if cas_span.is_none() && !should_alignment_spill(format.alignment, is_number) {
                continue;
            }

            let text_owned = display.clone();
            let text_width = measure_spill_text(&display, &format, app, window);
            let padding = 8.0; // px_1 = 4px each side
            let available_width = col_width - padding;

            if cas_span.is_none() && text_width <= available_width {
                continue; // Text fits, no spill needed
            }

            // Calculate how many columns we can spill into
            let overflow_needed = text_width - available_width;
            let mut spill_width: f32 = 0.0;
            let mut check_col = col + 1;
            let max_col = col + 10; // Limit spillover

            while cas_span.is_none() && spill_width < overflow_needed && check_col < max_col {
                // Check if adjacent cell is empty
                let adjacent_display =
                    display_sheet.get_formatted_display(display_data_row, check_col);
                if !adjacent_display.is_empty() {
                    break; // Adjacent cell has content, stop spilling
                }

                // Add this column's width to spill area
                let adj_col_width = metrics.col_width(app.col_width(check_col));
                spill_width += adj_col_width;
                check_col += 1;
            }

            if cas_span.is_none() && spill_width <= 0.0 {
                continue; // Can't spill anywhere
            }

            // Calculate X position for this cell
            let mut x: f32 = 0.0;
            for c in scroll_col..col {
                if !app.is_col_hidden(c) { x += metrics.col_width(app.col_width(c)); }
            }

            // Use entry to dedupe - keep first entry for each (data_row, col)
            // This prevents double-draw when freeze panes render same cell in multiple quadrants
            // IMPORTANT: Use resolved_alignment to get the effective alignment (General → Left for text)
            let effective_alignment = resolved_alignment(format.alignment, is_number);
            let spill_cs = resolve_cell_style(app, format.cell_style);
            spill_runs.entry((data_row, col)).or_insert(SpillRun {
                x,
                y,
                // A Center Across title is aligned within its whole span.
                base_width: cas_span.unwrap_or(col_width),
                total_width: cas_span.unwrap_or(col_width + spill_width),
                height: row_height,
                text: text_owned,
                text_width,                      // For alignment calculation
                text_color: if let Some(rgba) = format.font_color {
                    gpui::Hsla::from(gpui::Rgba {
                        r: rgba[0] as f32 / 255.0,
                        g: rgba[1] as f32 / 255.0,
                        b: rgba[2] as f32 / 255.0,
                        a: rgba[3] as f32 / 255.0,
                    })
                } else if let Some(sc) = spill_cs.text {
                    sc
                } else if is_selected_in_pane(view_state, view_row, col) {
                    // Origin cell sits under the selection tint — use the
                    // theme's selection text color (matters for inverse-video
                    // themes like VisiCalc)
                    selection_text
                } else if let Some(rgba) = effective_font_color(&format) {
                    // Automatic text on an explicit fill (#22)
                    rgba_to_hsla(rgba)
                } else {
                    cell_text
                },
                font_size: app.cell_font_size(format.font_size),
                font_family: Some(app.cell_font_family(format.font_family.as_deref()).to_string()),
                alignment: if cas_span.is_some() { Alignment::Center } else { effective_alignment },
                bold: format.bold || spill_cs.bold,
                italic: format.italic || spill_cs.italic,
                underline: format.underline,
            });
        }
    }

    if spill_runs.is_empty() {
        return div().into_any_element();
    }

    // Render spill runs as absolutely positioned divs
    // These sit above cell backgrounds but have no hit testing (paint-only)
    //
    // IMPORTANT: Text is anchored to the ORIGINAL cell (base_width), not the spill area.
    // Spill only extends the paint region, not the alignment reference.
    // - Left-aligned: text starts at left edge of original cell
    // - Center-aligned: text centered within original cell (may extend right)
    // - Right-aligned: text right-aligned within original cell (shouldn't spill, but handle gracefully)
    let padding = 4.0; // Same as px_1() = 4px each side

    // The parent region clips at the frozen dividers and excludes row headers.
    div()
        .absolute()
        .top_0()
        .bottom_0()
        .left_0() // The region container already accounts for headers and frozen panes.
        .right_0()
        .overflow_hidden()       // Clip spills at grid boundary
        .children(
            spill_runs.into_values().map(|run| {
                // Compute text x-offset based on alignment within BASE cell (not spill area)
                // This is the key: text position is calculated as if confined to original cell,
                // but we paint into the extended region.
                // Note: alignment is pre-resolved (General → Left for text), so we only see explicit values.
                let text_x_offset = match run.alignment {
                    Alignment::Left | Alignment::General => {
                        // Left-aligned: start at left edge + padding
                        padding
                    }
                    Alignment::Center | Alignment::CenterAcrossSelection => {
                        // Center within base cell (not spill area) - rare for spillable text
                        let available = run.base_width - (padding * 2.0);
                        padding + ((available - run.text_width) / 2.0).max(0.0)
                    }
                    Alignment::Right => {
                        // Right-aligned within base cell - shouldn't spill, but handle gracefully
                        (run.base_width - padding - run.text_width).max(padding)
                    }
                };

                let mut text_div = div()
                    .absolute()
                    .left(px(run.x))
                    .top(px(run.y))
                    .w(px(run.total_width))
                    .h(px(run.height))
                    .flex()
                    .items_center()
                    .overflow_hidden() // Clip to spill area
                    .text_color(run.text_color)
                    .text_size(px(run.font_size));

                // Use the same family used when deciding text ownership.
                if let Some(family) = run.font_family { text_div = text_div.font_family(family); }
                // Apply formatting
                if run.bold {
                    text_div = text_div.font_weight(FontWeight::BOLD);
                }
                if run.italic {
                    text_div = text_div.italic();
                }
                if run.underline {
                    text_div = text_div.underline();
                }

                // Position text with calculated offset (anchored to base cell)
                text_div.child(
                    div()
                        .pl(px(text_x_offset))
                        .child(run.text)
                )
            })
        )
        .into_any_element()
}

/// Render the popup overlay layer for autocomplete, signature help, and error banners.
/// Popups are positioned relative to the active cell rect in grid coordinates (post-scroll).
/// When editing in formula bar, popup anchors to top of grid (just below formula bar).
fn render_popup_overlay(app: &Spreadsheet, cx: &mut Context<Spreadsheet>) -> impl IntoElement {
    use crate::app::EditorSurface;

    let (viewport_w, viewport_h) = app.viewport_rect();
    let popup_gap = 4.0;

    // Popup dimensions (capped for consistent flip behavior)
    let popup_max_width = 380.0;
    let popup_max_height = 180.0; // 8 rows × 22px + border

    // Determine anchor based on active editor surface
    let (popup_x, popup_y) = match app.active_editor {
        EditorSurface::FormulaBar => {
            // Editing in formula bar: anchor to top of grid (just below formula bar)
            // X: align roughly with formula bar text area (converted to grid coords)
            // Formula bar text starts at FORMULA_BAR_TEXT_LEFT (98px), grid starts at HEADER_WIDTH (50px)
            let x = (crate::app::FORMULA_BAR_TEXT_LEFT - crate::app::HEADER_WIDTH)
                .max(0.0)
                .min((viewport_w - popup_max_width).max(0.0));
            // Y: top of grid with small gap
            let y = popup_gap;
            (x, y)
        }
        EditorSurface::Cell => {
            // Editing in cell: anchor to active cell (existing behavior)
            let cell_rect = app.active_cell_rect();

            // X position: align with cell left, clamped to viewport bounds
            let x = cell_rect.x
                .max(0.0)
                .min((viewport_w - popup_max_width).max(0.0));

            // Y position: prefer below cell, flip above if no room
            let y_below = cell_rect.bottom() + popup_gap;
            let y_above = cell_rect.y - popup_gap - popup_max_height;
            let y_raw = if y_below + popup_max_height <= viewport_h {
                y_below
            } else if y_above >= 0.0 {
                y_above
            } else {
                y_below // No room either way, just show below
            };

            // Final clamp to prevent offscreen rendering
            let y = y_raw
                .max(0.0)
                .min((viewport_h - popup_max_height).max(0.0));

            (x, y)
        }
    };

    // Get theme colors
    let panel_bg = app.token(TokenKey::PanelBg);
    let panel_border = app.token(TokenKey::PanelBorder);
    let text_primary = app.token(TokenKey::TextPrimary);
    let text_muted = app.token(TokenKey::TextMuted);
    let selection_bg = app.token(TokenKey::SelectionBg);
    let accent = app.token(TokenKey::Accent);
    let error_bg = app.token(TokenKey::ErrorBg);
    let error_color = app.token(TokenKey::Error);

    div()
        .absolute()
        .inset_0()
        // Formula autocomplete popup
        .when(app.autocomplete_visible, |div| {
            let suggestions = app.autocomplete_suggestions(cx);
            let selected = app.autocomplete_selected;
            div.child(formula_bar::render_autocomplete_popup(
                &suggestions,
                selected,
                popup_x,
                popup_y,
                panel_bg,
                panel_border,
                text_primary,
                text_muted,
                accent,
                cx,
            ))
        })
        // Formula signature help popup
        .when_some(app.signature_help(), |div, sig_info| {
            div.child(formula_bar::render_signature_help(
                &sig_info,
                popup_x,
                popup_y,
                panel_bg,
                panel_border,
                text_primary,
                text_muted,
                accent,
            ))
        })
        // Formula error banner
        .when_some(app.formula_error(), |div, error_info| {
            div.child(formula_bar::render_error_banner(
                &error_info,
                popup_x,
                popup_y,
                error_bg,
                error_color,
                panel_border,
            ))
        })
}

// Tests for spill logic are in visigrid-engine/src/sheet.rs (test_text_spill_*)
// because the binary crate doesn't support unit tests well.
//

#[cfg(test)]
mod frozen_overlay_tests {
    use super::{overlay_regions, WorkbookViewState};

    #[test]
    fn formula_outline_b3_uses_scrolling_pane_offset_and_frozen_refs_stay_visible() {
        use super::{formula_ref_rect, RefKey};
        let mut view = WorkbookViewState::default();
        view.frozen_rows = 1;
        view.frozen_cols = 1;
        view.scroll_row = 1;
        view.scroll_col = 1;
        let regions = overlay_regions(&view, 20, 12, 210.0, 38.0);
        let b3 = RefKey::Cell { row: 2, col: 1 };
        let widths = |c| if c == 0 { 210.0 } else { 168.0 };
        let heights = |r| if r == 0 { 38.0 } else { 28.0 };
        for region in &regions[..3] {
            assert!(formula_ref_rect(&b3, *region, widths, heights).is_none());
        }
        let pane = regions[3];
        let (x, y, w, h) = formula_ref_rect(&b3, pane, widths, heights).unwrap();
        assert_eq!((pane.x + x, pane.y + y, w, h), (211.0, 67.0, 168.0, 28.0));
        view.scroll_row = 60;
        view.scroll_col = 8;
        let moved = overlay_regions(&view, 20, 12, 210.0, 38.0);
        assert_eq!(formula_ref_rect(&RefKey::Cell { row: 0, col: 0 }, moved[0], widths, heights), Some((0.0, 0.0, 210.0, 38.0)));
        assert!(formula_ref_rect(&b3, moved[3], widths, heights).is_none());
        // A range spanning the freeze boundary retains one original rectangle
        // in each clipped pane instead of shifting its origin into that pane.
        let crossing = RefKey::Range { r1: 0, c1: 0, r2: 2, c2: 1 };
        assert_eq!(formula_ref_rect(&crossing, pane, widths, heights), Some((-210.0, -38.0, 378.0, 94.0)));
    }

    #[test]
    fn formula_outline_skips_filtered_and_manually_hidden_sorted_slots() {
        use super::{formula_overlay_row_height, formula_ref_rect, RefKey};
        let before = crate::table_edit::tests::fixture(true);
        let (hidden, _) = before.prepare_table_row_visibility(before.active_sheet_id(), [3].into()).unwrap();
        let projection = hidden.active_sheet().build_saved_table_view(30).unwrap().unwrap();
        let rows = projection.rows();
        let heights = |slot| formula_overlay_row_height(slot, Some(rows), |row| row == 3, |_| 20.0);
        assert_eq!(heights(3), 0.0); // filter-hidden East record
        assert_eq!(heights(5), 0.0); // manually hidden West record, sorted to slot 5
        assert_eq!(heights(4), 20.0);
        let mut state = WorkbookViewState::default();
        state.scroll_row = 3;
        let region = overlay_regions(&state, 20, 8, 0.0, 0.0)[0];
        let runs = crate::table_formula_editor::projected_runs(rows, 3..7, rows.visible_rows().iter().copied());
        assert_eq!(runs, [(4, 6)]);
        assert_eq!(formula_ref_rect(&RefKey::new(4, 1, 6, 1), region, |_| 100.0, heights), Some((100.0, 0.0, 100.0, 40.0)));
        assert_eq!(formula_ref_rect(&RefKey::Cell { row: 6, col: 1 }, region, |_| 100.0, heights), Some((100.0, 20.0, 100.0, 20.0)));
    }

    #[test]
    fn merges_are_placed_where_their_rows_are_displayed() {
        use super::merge_in_view;
        use visigrid_engine::{filter::RowView, sheet::MergedRegion};
        // A merged total at data row 9 under a table of rows 2..=8.
        let total = MergedRegion::new(9, 0, 9, 1);
        let mut view = RowView::new(12);
        // Filter hides rows 3 and 5: the total moves up two view rows.
        view.apply_filter((0..12).map(|r| r != 3 && r != 5).collect());
        assert_eq!(merge_in_view(&total, &view), Some(MergedRegion::new(7, 0, 7, 1)));
        // A two-row merge with one row hidden can't be drawn as a block.
        let tall = MergedRegion::new(4, 0, 5, 0);
        assert_eq!(merge_in_view(&tall, &view), None);
        // Sorted rows: a merge whose rows stay adjacent and in order follows them;
        // one whose rows were split apart doesn't.
        let mut sorted = RowView::new(6);
        sorted.apply_sort(vec![0, 3, 4, 1, 2, 5]);
        assert_eq!(merge_in_view(&MergedRegion::new(3, 0, 4, 2), &sorted), Some(MergedRegion::new(1, 0, 2, 2)));
        assert_eq!(merge_in_view(&MergedRegion::new(2, 0, 3, 2), &sorted), None);
    }

    #[test]
    fn filtered_merges_use_slots_and_manual_hiding_in_shared_pane_geometry() {
        use super::merge_in_slots;
        use visigrid_engine::{filter::RowView, sheet::MergedRegion};
        let mut rows = RowView::new(12);
        rows.apply_filter((0..12).map(|row| row != 3 && row != 5).collect());
        let total = MergedRegion::new(9, 0, 9, 1);
        // The visible rank is 7; all pane geometry instead uses slot 9,
        // with the filtered and manually hidden rows contributing zero height.
        let displayed = merge_in_slots(&total, &rows, Some(&[2].into())).unwrap();
        assert_eq!(displayed, total);
        assert_eq!(displayed.pixel_rect(0, 0, |_| 100.0, |slot| {
            if rows.is_view_row_visible(slot) && rows.view_to_data(slot) != 2 { 20.0 } else { 0.0 }
        }), (0.0, 120.0, 200.0, 20.0));
        assert_eq!(merge_in_slots(&total, &rows, Some(&[9].into())), None);
        assert_eq!(merge_in_slots(&MergedRegion::new(8, 0, 9, 0), &rows, Some(&[8].into())), None);
        rows.apply_sort(vec![0, 1, 2, 3, 4, 5, 6, 9, 8, 7, 10, 11]);
        assert_eq!(merge_in_slots(&total, &rows, None), Some(MergedRegion::new(7, 0, 7, 1)));
    }

    #[test]
    fn issue17_example2_preserves_merge_and_text_positions() {
        let path = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
            .join("../fixtures/issue17-frozen-overlays.xlsx");
        let (workbook, _) = visigrid_io::xlsx::import(&path).unwrap();
        let sheet = workbook.sheet(1).unwrap();
        assert_eq!(sheet.frozen_panes, (0, 2));
        assert_eq!(sheet.get_formatted_display(8, 9), "FC Standalone UAT");
        assert_eq!(sheet.get_formatted_display(13, 9), "FC Report Imprvmnt");
        let mut view = WorkbookViewState::default();
        view.frozen_cols = 2;
        view.scroll_col = 2;
        let regions = overlay_regions(&view, 20, 13, 192.0, 0.0);
        assert_eq!(regions.len(), 2);
        let frozen = regions[0];
        let scrolling = regions[1];
        let merge = &sheet.merged_regions[0];
        assert_eq!(merge.start, (0, 0));
        assert_eq!(merge.end, (3, 1));
        assert!(merge.overlaps_viewport(frozen.row, frozen.col, frozen.rows, frozen.cols));
        assert!(!merge.overlaps_viewport(scrolling.row, scrolling.col, scrolling.rows, scrolling.cols));
        assert_eq!(merge.pixel_rect(frozen.row, frozen.col, |_| 96.0, |_| 28.0),
                   (0.0, 0.0, 192.0, 112.0));
        // J9 is the tenth column, not H9: include the two frozen columns + divider.
        assert_eq!(scrolling.x + (9 - scrolling.col) as f32 * 96.0, 865.0);
        view.scroll_col = 6;
        let moved = overlay_regions(&view, 20, 13, 192.0, 0.0);
        assert_eq!(moved[0].col, 0);
        assert_eq!(moved[0].x, 0.0);
        assert_eq!(moved[1].x + (9 - moved[1].col) as f32 * 96.0, 481.0);
    }

    #[test]
    fn visible_pane_regions_clip_overlays_at_the_same_hidden_row_and_column_boundaries() {
        use super::{pane_regions, formula_ref_rect, RefKey};
        let mut view = WorkbookViewState::default();
        view.frozen_rows = 4;
        view.frozen_cols = 2;
        view.scroll_row = 5;
        view.scroll_col = 3;
        let row_height = |r| if [1, 3, 5, 7].contains(&r) { 0.0 } else { 20.0 };
        let col_width = |c| if [1, 3].contains(&c) { 0.0 } else { 50.0 };
        let rows = crate::pane_layout::layout(30, 4, 5, 81.0, row_height);
        let cols = crate::pane_layout::layout(8, 2, 3, 151.0, col_width);
        let regions = pane_regions(&view, &rows, &cols);
        assert_eq!(regions.len(), 4);
        let body = regions[3];
        assert_eq!((body.row, body.col, body.rows, body.cols), (5, 3, 4, 3));
        assert_eq!((body.x, body.y), (51.0, 41.0));
        let rect = formula_ref_rect(&RefKey::new(6, 4, 8, 5), body, col_width, row_height).unwrap();
        assert_eq!(rect, (0.0, 0.0, 100.0, 40.0));
        let corner = regions[0];
        assert_eq!((corner.row, corner.col, corner.rows, corner.cols), (0, 0, 3, 1));
        assert_eq!((corner.width, corner.height), (Some(50.0), Some(40.0)));
        assert!(formula_ref_rect(&RefKey::new(6, 4, 8, 5), corner, col_width, row_height).is_none());
    }

    #[test]
    fn frozen_overlay_regions_never_repeat_frozen_cells_in_the_body() {
        let mut view = WorkbookViewState::default();
        view.frozen_rows = 4;
        view.frozen_cols = 2;
        // Imported views and older sessions can still contain zero scroll offsets.
        let regions = overlay_regions(&view, 30, 12, 180.0, 112.0);
        assert_eq!((regions[1].row, regions[1].col), (0, 2));
        assert_eq!((regions[2].row, regions[2].col), (4, 0));
        assert_eq!((regions[3].row, regions[3].col), (4, 2));
        view.ensure_visible(30, 12);
        assert_eq!((view.scroll_row, view.scroll_col), (4, 2));
        view.set_single_cell((60, 20));
        view.ensure_visible(30, 12);
        assert_eq!((view.scroll_row, view.scroll_col), (35, 11));
        view.set_single_cell((0, 0));
        view.ensure_visible(30, 12);
        assert_eq!((view.scroll_row, view.scroll_col), (35, 11),
            "selecting an already visible frozen cell must not move the body");
    }

    #[test]
    fn frozen_overlay_regions_cover_both_axes_and_zoom() {
        let mut view = WorkbookViewState::default();
        view.frozen_rows = 2;
        view.frozen_cols = 2;
        view.scroll_row = 10;
        view.scroll_col = 8;
        // Non-default, zoomed dimensions; dividers remain one pixel.
        let regions = overlay_regions(&view, 20, 12, 310.0, 84.0);
        assert_eq!(regions.len(), 4);
        assert_eq!((regions[0].row, regions[0].col), (0, 0));
        assert_eq!((regions[1].row, regions[1].col, regions[1].x), (0, 8, 311.0));
        assert_eq!((regions[2].row, regions[2].col, regions[2].y), (10, 0, 85.0));
        assert_eq!((regions[3].row, regions[3].col, regions[3].x, regions[3].y), (10, 8, 311.0, 85.0));
        assert_eq!((regions[3].rows, regions[3].cols), (18, 10));
        let plain = overlay_regions(&WorkbookViewState::default(), 20, 12, 0.0, 0.0);
        assert_eq!(plain.len(), 1);
        assert_eq!((plain[0].x, plain[0].y), (0.0, 0.0));
        assert!(plain[0].width.is_none() && plain[0].height.is_none());
    }
}

/// The text colour to paint: the cell's own font colour if it has one;
/// otherwise, on an explicit fill, black or white by the fill's luminance;
/// otherwise `None`, meaning the editor theme's text colour.
///
/// Automatic text (no font colour, which is how Excel's default font now
/// imports, #22) follows the theme. On a filled cell that would put a dark
/// theme's light text on, say, a white fill: workbooks fill cells white on
/// purpose, to hide gridlines. Picking by the fill keeps those readable, and
/// is what "automatic" means against a coloured background.
pub(crate) fn effective_font_color(format: &visigrid_engine::cell::CellFormat) -> Option<[u8; 4]> {
    format.font_color.or_else(|| {
        format
            .background_color
            .filter(|bg| bg[3] > 0)
            .map(contrasting_text_color)
    })
}

fn rgba_to_hsla(rgba: [u8; 4]) -> gpui::Hsla {
    gpui::Hsla::from(gpui::Rgba {
        r: rgba[0] as f32 / 255.0,
        g: rgba[1] as f32 / 255.0,
        b: rgba[2] as f32 / 255.0,
        a: rgba[3] as f32 / 255.0,
    })
}

/// Black or white, whichever contrasts more with `bg` (WCAG luminance).
fn contrasting_text_color(bg: [u8; 4]) -> [u8; 4] {
    fn linear(c: u8) -> f64 {
        let c = c as f64 / 255.0;
        if c <= 0.03928 { c / 12.92 } else { ((c + 0.055) / 1.055).powf(2.4) }
    }
    let l = 0.2126 * linear(bg[0]) + 0.7152 * linear(bg[1]) + 0.0722 * linear(bg[2]);
    // Contrast against black is (l + 0.05) / 0.05, against white 1.05 / (l + 0.05);
    // they are equal at l ≈ 0.179.
    if l > 0.179 { [0, 0, 0, 255] } else { [255, 255, 255, 255] }
}

#[cfg(test)]
mod effective_font_color_tests {
    use super::effective_font_color;
    use visigrid_engine::cell::CellFormat;

    fn fmt(font: Option<[u8; 4]>, fill: Option<[u8; 4]>) -> CellFormat {
        CellFormat { font_color: font, background_color: fill, ..CellFormat::default() }
    }

    #[test]
    fn explicit_font_colour_wins() {
        let red = [200, 0, 0, 255];
        assert_eq!(effective_font_color(&fmt(Some(red), Some([0, 0, 0, 255]))), Some(red));
    }

    #[test]
    fn automatic_text_without_a_fill_follows_the_theme() {
        assert_eq!(effective_font_color(&fmt(None, None)), None);
        assert_eq!(effective_font_color(&fmt(None, Some([255, 255, 255, 0]))), None);
    }

    #[test]
    fn automatic_text_on_a_fill_contrasts_with_it() {
        let black = Some([0, 0, 0, 255]);
        let white = Some([255, 255, 255, 255]);
        assert_eq!(effective_font_color(&fmt(None, Some([255, 255, 255, 255]))), black);
        assert_eq!(effective_font_color(&fmt(None, Some([255, 255, 0, 255]))), black);
        assert_eq!(effective_font_color(&fmt(None, Some([31, 73, 125, 255]))), white);
        assert_eq!(effective_font_color(&fmt(None, Some([0, 0, 0, 255]))), white);
    }
}
