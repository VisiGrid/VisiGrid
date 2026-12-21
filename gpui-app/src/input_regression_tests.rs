//! Issue #173: exercise real key dispatch and the resize/undo path.
use crate::app::Spreadsheet;
use gpui::{TestAppContext, WindowHandle};

fn setup(cx: &mut TestAppContext) -> WindowHandle<Spreadsheet> {
    cx.update(|cx| {
        crate::settings::init_settings_store(cx);
        crate::load_embedded_fonts(cx);
        cx.set_global(crate::session::SessionManager::new());
        cx.set_global(crate::window_registry::WindowRegistry::new());
        crate::keybindings::register(cx, crate::settings::ModifierStyle::Platform);
    });
    cx.add_window(Spreadsheet::new)
}

#[gpui::test]
fn delete_routes_to_cell_contents_or_forward_text_deletion(cx: &mut TestAppContext) {
    let view = setup(cx);
    view.update(cx, |app, window, cx| {
        window.focus(&app.focus_handle, cx);
        app.wb_mut(cx, |wb| {
            wb.set_cell_value_tracked(0, 0, 0, "abc");
            wb.set_cell_value_tracked(0, 1, 0, "keep");
        });
        app.start_edit(cx);
        app.edit_cursor = 1;
        cx.notify();
    })
    .unwrap();
    cx.simulate_keystrokes(view.into(), "delete");
    view.update(cx, |app, _, cx| {
        assert_eq!(app.edit_value, "ac");
        assert_eq!(app.edit_cursor, 1);
        assert_eq!(
            app.sheet(cx).get_raw(0, 0),
            "abc",
            "draft must stay private"
        );
    })
    .unwrap();
    cx.simulate_keystrokes(view.into(), "escape delete");
    view.update(cx, |app, _, cx| {
        assert_eq!(app.sheet(cx).get_raw(0, 0), "");
        assert_eq!(app.sheet(cx).get_raw(1, 0), "keep");
        app.undo(cx);
        assert_eq!(app.sheet(cx).get_raw(0, 0), "abc");
        app.view_state.set_selection_end(Some((1, 0)));
        cx.notify();
    })
    .unwrap();
    cx.simulate_keystrokes(view.into(), "delete");
    view.update(cx, |app, _, cx| {
        assert_eq!(app.sheet(cx).get_raw(0, 0), "");
        assert_eq!(app.sheet(cx).get_raw(1, 0), "");
        app.undo(cx);
        assert_eq!(app.sheet(cx).get_raw(0, 0), "abc");
        assert_eq!(app.sheet(cx).get_raw(1, 0), "keep");
    })
    .unwrap();
}

#[gpui::test]
fn selected_columns_resize_together_and_undo_restores_each_original(cx: &mut TestAppContext) {
    let view = setup(cx);
    view.update(cx, |app, _, cx| {
        let id = app.cached_sheet_id();
        app.view_state.set_range((0, 1), (10, 2));
        app.view_state
            .additional_selections
            .push(((0, 4), Some((10, 4))));
        app.set_col_width(1, 80.);
        app.set_col_width(4, 150.);
        app.metrics.zoom = 2.;
        let untouched = app.col_width(3);
        app.begin_col_resize(1, 100., cx);
        app.update_col_resize(140., cx);
        app.update_col_resize(180., cx);
        app.finish_col_resize(cx);
        for col in [1, 2, 4] {
            assert_eq!(app.col_width(col), 120.);
        }
        assert_eq!(app.col_width(3), untouched);
        assert_eq!(app.history.undo_count(), 1);
        app.undo(cx);
        assert_eq!(app.col_width(1), 80.);
        assert_eq!(app.col_width(4), 150.);
        assert!(
            !app.col_widths[&id].contains_key(&2),
            "restore preference-based width"
        );
        app.redo(cx);
        for col in [1, 2, 4] {
            assert_eq!(app.col_width(col), 120.);
        }
        // Clicking another header boundary must not resize the current selection.
        app.begin_col_resize(6, 100., cx);
        app.update_col_resize(140., cx);
        app.finish_col_resize(cx);
        for col in [1, 2, 4] {
            assert_eq!(app.col_width(col), 120.);
        }
        assert_eq!(app.history.undo_count(), 2);
        let before = app.col_widths.clone();
        app.begin_col_resize(1, 100., cx);
        app.update_col_resize(140., cx);
        app.update_col_resize(100., cx);
        app.finish_col_resize(cx);
        assert_eq!(app.col_widths, before);
        assert_eq!(app.history.undo_count(), 2, "returning to start is a no-op");
    })
    .unwrap();
}

#[gpui::test]
fn selected_rows_resize_together_and_undo_restores_each_original(cx: &mut TestAppContext) {
    let view = setup(cx);
    view.update(cx, |app, _, cx| {
        let id = app.cached_sheet_id();
        app.view_state.set_range((4, 0), (1, 1));
        app.view_state.additional_selections.push(((3, 4), Some((5, 4))));
        app.view_state.additional_selections.push(((7, 4), None));
        app.sheet_row_heights_mut().extend([(1, 30.), (4, 62.), (6, 37.)]);
        app.hidden_rows.entry(id).or_default().insert(2);
        app.row_view = visigrid_engine::filter::RowView::new(10);
        app.row_view.apply_filter((0..10).map(|r| r != 3).collect());
        let originals = app.row_heights.clone();

        app.begin_row_resize(1, 100., cx);
        app.update_row_resize(114., cx);
        app.update_row_resize(120., cx);
        for row in [1, 2, 3, 4, 5, 7] {
            assert_eq!(app.row_height(row), 50.);
        }
        assert_eq!(app.displayed_row_height(2), 0.);
        assert_eq!(app.displayed_row_height(3), 0.);
        app.finish_row_resize(cx);
        assert_eq!(app.row_heights[&id].len(), 7);
        assert_eq!(app.row_height(6), 37.);
        assert_eq!(app.history.undo_count(), 1);
        app.undo(cx);
        assert_eq!(app.row_heights, originals);
        app.redo(cx);
        for row in [1, 2, 3, 4, 5, 7] {
            assert_eq!(app.row_heights[&id][&row], 50.);
        }
    }).unwrap();
}

#[gpui::test]
fn unselected_row_resizes_alone(cx: &mut TestAppContext) {
    let view = setup(cx);
    view.update(cx, |app, _, cx| {
        app.view_state.set_range((1, 0), (4, 2));
        let height = app.row_height(6);
        app.begin_row_resize(6, 80., cx);
        app.update_row_resize(88., cx);
        app.finish_row_resize(cx);
        let heights = &app.row_heights[&app.cached_sheet_id()];
        assert_eq!(heights.len(), 1);
        assert_eq!(heights[&6], height + 8.);
        assert_eq!(app.history.undo_count(), 1);
    }).unwrap();
}

#[gpui::test]
fn zero_distance_row_resize_preserves_default_and_explicit_heights(cx: &mut TestAppContext) {
    let view = setup(cx);
    view.update(cx, |app, _, cx| {
        app.view_state.set_range((0, 0), (2, 0));
        app.sheet_row_heights_mut().insert(1, 48.);
        let before = app.row_heights.clone();
        app.begin_row_resize(0, 100., cx);
        app.finish_row_resize(cx);
        app.begin_row_resize(1, 100., cx);
        app.update_row_resize(130., cx);
        app.update_row_resize(100., cx);
        assert_eq!(app.row_height(1), 48.);
        assert_eq!(app.row_height(0), app.metrics.default_cell_sizes.row_height);
        app.finish_row_resize(cx);
        assert_eq!(app.row_heights, before);
        assert_eq!(app.history.undo_count(), 0);
    }).unwrap();
}

#[gpui::test]
fn row_resize_at_double_zoom_tracks_the_pointer(cx: &mut TestAppContext) {
    let view = setup(cx);
    view.update(cx, |app, _, cx| {
        app.metrics.zoom = 2.;
        app.sheet_row_heights_mut().insert(1, 30.);
        app.begin_row_resize(1, 100., cx);
        app.update_row_resize(140., cx);
        assert_eq!(app.displayed_row_height(1), 100.);
        app.finish_row_resize(cx);
        assert_eq!(app.row_height(1), 50.);
    }).unwrap();
}

#[gpui::test]
fn active_table_view_keeps_its_single_row_resize(cx: &mut TestAppContext) {
    let view = setup(cx);
    view.update(cx, |app, _, cx| {
        app.table_view_installed = true;
        app.view_state.set_range((0, 0), (4, 2));
        let height = app.row_height(1);
        app.begin_row_resize(1, 80., cx);
        app.update_row_resize(88., cx);
        app.finish_row_resize(cx);
        let heights = &app.row_heights[&app.cached_sheet_id()];
        assert_eq!(heights.len(), 1);
        assert_eq!(heights[&1], height + 8.);
    }).unwrap();
}

#[gpui::test]
fn whole_sheet_row_resize_previews_and_commits_only_the_bounded_rows(cx: &mut TestAppContext) {
    let view = setup(cx);
    view.update(cx, |app, _, cx| {
        app.grid_layout.viewport_size.1 = 100.;
        app.wb_mut(cx, |wb| {
            for row in 0..50 {
                wb.set_cell_value_tracked(0, row, 0, "data");
            }
        });
        app.select_all(cx); // Current region, then the whole sheet.
        app.select_all(cx);
        let start = app.row_height(0);
        app.begin_row_resize(0, 100., cx);
        for delta in [10., 15., 20.] {
            app.update_row_resize(100. + delta, cx);
            assert_eq!(app.row_height(49), start + delta);
            assert_eq!(app.row_height(50), start);
            assert_eq!(app.row_height(crate::app::NUM_ROWS - 1), start);
        }
        let id = app.cached_sheet_id();
        assert!(app.row_heights.get(&id).is_none_or(|heights| heights.is_empty()));
        let release = std::time::Instant::now();
        app.finish_row_resize(cx);
        let release = release.elapsed();
        assert_eq!(app.row_heights[&id].len(), 50);
        assert_eq!(app.row_heights[&id][&49], start + 20.);
        assert_eq!(app.status_message.as_deref(), Some("Resized rows 1–50. Empty rows below keep the default height."));
        assert_eq!(app.history.undo_count(), 1);
        let undo = std::time::Instant::now();
        app.undo(cx);
        eprintln!("50-row Ctrl+A resize: mouse-up {release:?}, undo {:?}", undo.elapsed());
        assert!(app.row_heights[&id].is_empty());
    }).unwrap();
}

#[gpui::test]
fn explicit_five_thousand_row_resize_is_not_clipped(cx: &mut TestAppContext) {
    let view = setup(cx);
    view.update(cx, |app, _, cx| {
        app.select_row(0, false, cx);
        app.select_row(4999, true, cx);
        let status = app.status_message.clone();
        app.begin_row_resize(0, 100., cx);
        app.update_row_resize(120., cx);
        app.finish_row_resize(cx);
        let heights = &app.row_heights[&app.cached_sheet_id()];
        assert_eq!(heights.len(), 5000);
        assert!(heights.contains_key(&4999));
        assert_eq!(app.status_message, status);
        assert_eq!(app.history.undo_count(), 1);
    }).unwrap();
}

#[gpui::test]
fn full_column_resize_includes_visible_rows_and_explicit_heights(cx: &mut TestAppContext) {
    let view = setup(cx);
    view.update(cx, |app, _, cx| {
        app.select_col(2, false, cx);
        app.split_right(cx);
        app.split_pane.as_mut().unwrap().view_state.scroll_row = 39;
        app.grid_layout.viewport_size.1 = 1.; // Only row 40 is visible in the right pane.
        app.begin_row_resize(0, 0., cx);
        app.update_row_resize(8., cx);
        app.finish_row_resize(cx);
        let id = app.cached_sheet_id();
        assert_eq!(app.row_heights[&id].len(), 40);
        app.undo(cx);

        app.sheet_row_heights_mut().insert(79, 31.);
        app.begin_row_resize(0, 0., cx);
        app.update_row_resize(8., cx);
        app.finish_row_resize(cx);
        assert_eq!(app.row_heights[&id].len(), 80);
        assert_eq!(app.status_message.as_deref(), Some("Resized rows 1–80. Empty rows below keep the default height."));
        app.undo(cx);
        assert_eq!(app.row_heights[&id].len(), 1);
        assert_eq!(app.row_heights[&id][&79], 31.);
    }).unwrap();
}

#[gpui::test]
fn resize_drops_an_empty_bottom_range_and_keeps_the_dragged_row(cx: &mut TestAppContext) {
    let view = setup(cx);
    view.update(cx, |app, _, cx| {
        app.grid_layout.viewport_size.1 = 1.;
        app.select_row(80, false, cx);
        app.view_state.additional_selections.push(((120, 0), Some((crate::app::NUM_ROWS - 1, 0))));
        app.begin_row_resize(80, 0., cx);
        app.update_row_resize(8., cx);
        app.finish_row_resize(cx);
        let heights = &app.row_heights[&app.cached_sheet_id()];
        assert_eq!(heights.len(), 1);
        assert!(heights.contains_key(&80));
        app.select_col(0, false, cx);
        app.undo(cx);
        app.begin_row_resize(80, 0., cx);
        app.update_row_resize(8., cx);
        app.finish_row_resize(cx);
        assert_eq!(app.row_heights[&app.cached_sheet_id()].len(), 81);
    }).unwrap();
}

#[gpui::test]
fn limited_grid_caps_full_column_resize_at_its_effective_extent(cx: &mut TestAppContext) {
    let view = setup(cx);
    view.update(cx, |app, _, cx| {
        app.doc_settings.display.limited_grid = crate::settings::Setting::Value(true);
        app.sync_limited_grid(cx);
        assert_eq!(app.grid_rows(), 20);
        app.sheet_row_heights_mut().insert(99, 70.);
        app.select_col(2, false, cx);
        assert_eq!(app.view_state.primary_range().1.0, crate::app::NUM_ROWS - 1);
        app.begin_row_resize(0, 0., cx);
        app.update_row_resize(8., cx);
        app.finish_row_resize(cx);
        let heights = &app.row_heights[&app.cached_sheet_id()];
        assert_eq!(heights.len(), 21);
        assert!(heights.contains_key(&19));
        assert_eq!(heights[&99], 70.);
        assert_eq!(app.status_message.as_deref(), Some("Resized rows 1–20. Rows below keep their existing heights."));
        assert_eq!(app.grid_rows(), 20);
    }).unwrap();
}

#[gpui::test]
fn insert_count_starts_selected_and_accepts_default_or_replacement(cx: &mut TestAppContext) {
    use visigrid_engine::structural::Axis;
    let view = setup(cx);
    view.update(cx, |app, window, cx| {
        window.focus(&app.focus_handle, cx);
        app.wb_mut(cx, |wb| { wb.set_cell_value_tracked(0, 0, 0, "original"); });
    }).unwrap();
    cx.simulate_keystrokes(view.into(), "ctrl-shift-enter");
    view.update(cx, |app, window, _| {
        assert!(app.focus_handle.is_focused(window));
        let dialog = app.count_dialog.as_ref().unwrap();
        assert_eq!(dialog.input, "1");
        assert!(dialog.input_selected);
    }).unwrap();
    cx.simulate_keystrokes(view.into(), "enter");
    view.update(cx, |app, _, cx| {
        assert!(app.count_dialog.is_none());
        assert_eq!(app.sheet(cx).get_raw(1, 0), "original");
        assert_eq!(app.history.undo_count(), 1);
        app.undo(cx);
    }).unwrap();
    cx.simulate_keystrokes(view.into(), "ctrl-shift-enter 4");
    view.update(cx, |app, _, _| {
        assert_eq!(app.count_dialog.as_ref().unwrap().input, "4");
        assert!(!app.count_dialog.as_ref().unwrap().input_selected);
    }).unwrap();
    cx.simulate_keystrokes(view.into(), "ctrl-a 5 enter");
    view.update(cx, |app, _, cx| {
        assert_eq!(app.sheet(cx).get_raw(5, 0), "original");
        assert_eq!(app.history.undo_count(), 1);
        app.show_insert_count(Axis::Col, false, cx);
    }).unwrap();
    cx.simulate_keystrokes(view.into(), "backspace enter");
    view.update(cx, |app, _, _| {
        assert!(app.count_dialog.as_ref().unwrap().input.is_empty());
        assert_eq!(app.history.undo_count(), 1);
    }).unwrap();
    cx.simulate_keystrokes(view.into(), "escape");
    view.update(cx, |app, _, cx| app.select_col(2, false, cx)).unwrap();
    cx.simulate_keystrokes(view.into(), "ctrl-shift-enter");
    view.update(cx, |app, _, _| {
        let dialog = app.count_dialog.as_ref().unwrap();
        assert!(matches!(dialog.axis, Axis::Col));
        assert_eq!(dialog.at, 2);
        assert_eq!(dialog.input, "1");
        assert!(dialog.input_selected);
    }).unwrap();
}

#[gpui::test]
fn insert_count_defaults_to_selected_rows_or_columns_and_confirms_once(cx: &mut TestAppContext) {
    use visigrid_engine::structural::Axis;
    let view = setup(cx);
    view.update(cx, |app, window, cx| {
        window.focus(&app.focus_handle, cx);
        app.wb_mut(cx, |wb| { wb.set_cell_value_tracked(0, 10, 10, "marker"); });
    }).unwrap();
    for (axis, after) in [(Axis::Row, false), (Axis::Row, true), (Axis::Col, false), (Axis::Col, true)] {
        view.update(cx, |app, _, cx| {
            match axis {
                Axis::Row => { app.select_row(2, false, cx); app.select_row(4, true, cx); }
                Axis::Col => { app.select_col(2, false, cx); app.select_col(4, true, cx); }
            }
            app.show_insert_count(axis, after, cx);
            let dialog = app.count_dialog.as_ref().unwrap();
            assert_eq!(dialog.input, "3");
            assert!(dialog.input_selected);
        }).unwrap();
        cx.simulate_keystrokes(view.into(), "enter");
        view.update(cx, |app, _, cx| {
            let (row, col) = match axis { Axis::Row => (13, 10), Axis::Col => (10, 13) };
            assert_eq!(app.sheet(cx).get_raw(row, col), "marker");
            assert!(app.count_dialog.is_none());
            assert_eq!(app.history.undo_count(), 1);
            app.undo(cx);
            assert_eq!(app.sheet(cx).get_raw(10, 10), "marker");
        }).unwrap();
    }
    view.update(cx, |app, _, cx| {
        app.select_row(crate::app::NUM_ROWS - 4, false, cx);
        app.select_row(crate::app::NUM_ROWS - 2, true, cx);
        app.show_insert_count(Axis::Row, true, cx);
        let dialog = app.count_dialog.as_ref().unwrap();
        assert_eq!(dialog.input, "3", "preserve the selection even when capacity is smaller");
        assert_eq!(dialog.count(), None, "remaining-capacity validation still applies");
    }).unwrap();
    cx.simulate_keystrokes(view.into(), "enter");
    view.update(cx, |app, _, _| {
        assert!(app.count_dialog.is_some());
        assert_eq!(app.history.undo_count(), 0);
    }).unwrap();
}

#[gpui::test]
fn insert_count_dialog_validates_keys_and_inserts_in_one_undo_step(cx: &mut TestAppContext) {
    use visigrid_engine::structural::Axis;
    let view = setup(cx);
    view.update(cx, |app, window, cx| {
        window.focus(&app.focus_handle, cx);
        app.wb_mut(cx, |wb| { wb.set_cell_value_tracked(0, 1, 0, "original"); });
        app.view_state.set_single_cell((1, 0));
        app.show_insert_count(Axis::Row, false, cx);
    }).unwrap();
    cx.simulate_keystrokes(view.into(), "0 enter");
    view.update(cx, |app, _, cx| {
        assert!(app.count_dialog.is_some());
        assert_eq!(app.history.undo_count(), 0);
        assert_eq!(app.sheet(cx).get_raw(1, 0), "original");
    }).unwrap();
    cx.simulate_keystrokes(view.into(), "backspace 5 enter");
    view.update(cx, |app, _, cx| {
        assert!(app.count_dialog.is_none());
        assert_eq!(app.sheet(cx).get_raw(6, 0), "original");
        assert_eq!(app.history.undo_count(), 1);
        app.undo(cx);
        assert_eq!(app.sheet(cx).get_raw(1, 0), "original");
        app.show_insert_count(Axis::Col, true, cx);
    }).unwrap();
    cx.simulate_keystrokes(view.into(), "3 escape");
    view.update(cx, |app, _, _| { assert!(app.count_dialog.is_none()); assert_eq!(app.history.undo_count(), 0); }).unwrap();
}

#[gpui::test]
fn insert_count_dialog_targets_all_four_sides_and_checks_remaining_capacity(cx: &mut TestAppContext) {
    use visigrid_engine::structural::Axis;
    let view = setup(cx);
    view.update(cx, |app, _, cx| {
        app.view_state.set_range((4, 3), (6, 5));
        for (axis, after, at, capacity) in [
            (Axis::Row, false, 4, crate::app::NUM_ROWS - 4),
            (Axis::Row, true, 7, crate::app::NUM_ROWS - 7),
            (Axis::Col, false, 3, crate::app::NUM_COLS - 3),
            (Axis::Col, true, 6, crate::app::NUM_COLS - 6),
        ] {
            app.show_insert_count(axis, after, cx);
            let d = app.count_dialog.as_mut().unwrap();
            assert_eq!(d.at, at);
            assert_eq!(d.max, capacity);
            assert_eq!(d.input, "3");
            for invalid in [String::new(), "0".into(), "-1".into(), (capacity + 1).to_string(), "9999999999999999999999999".into()] {
                d.input = invalid;
                assert!(d.count().is_none());
            }
            d.input = capacity.to_string();
            assert_eq!(d.count(), Some(capacity));
            d.input = "1".into();
            assert_eq!(d.count(), Some(1));
            app.close_count_dialog(cx);
        }
    }).unwrap();
}

#[gpui::test]
fn header_insert_menu_opens_count_picker_and_button_inserts(cx: &mut TestAppContext) {
    use gpui::{point, px, Modifiers};
    cx.update(|cx| {
        crate::settings::init_settings_store(cx);
        crate::load_embedded_fonts(cx);
        cx.set_global(crate::session::SessionManager::new());
        cx.set_global(crate::window_registry::WindowRegistry::new());
    });
    let (view, vcx) = cx.add_window_view(Spreadsheet::new);
    view.update(vcx, |app, cx| {
        app.select_row(2, false, cx);
        app.select_row(4, true, cx);
        app.show_context_menu(crate::app::ContextMenuKind::RowHeader, point(px(80.), px(200.)), cx);
    });
    vcx.run_until_parked();
    let item = vcx.debug_bounds("ctx-insert-row-below").unwrap().center();
    vcx.simulate_click(item, Modifiers::none());
    vcx.run_until_parked();
    let bounds = vcx.debug_bounds("count-popover").unwrap();
    assert_eq!(bounds.origin, point(px(80.), px(200.)));
    assert!(bounds.size.width <= px(208.) && bounds.size.height <= px(72.));
    view.read_with(vcx, |app, _| {
        let dialog = app.count_dialog.as_ref().expect("row insert dialog");
        assert_eq!(dialog.at, 5);
        assert_eq!(dialog.input, "3");
        assert!(dialog.input_selected);
    });
    vcx.simulate_keystrokes("2");
    view.read_with(vcx, |app, _| {
        assert_eq!(app.count_dialog.as_ref().unwrap().input, "2");
    });
    vcx.run_until_parked();
    let confirm = vcx.debug_bounds("count-confirm").unwrap().center();
    vcx.simulate_click(confirm, Modifiers::none());
    vcx.run_until_parked();
    view.read_with(vcx, |app, _| {
        assert!(app.count_dialog.is_none());
        assert_eq!(app.history.undo_count(), 1);
    });
    view.update(vcx, |app, cx| app.show_insert_count(visigrid_engine::structural::Axis::Row, false, cx));
    vcx.run_until_parked();
    vcx.simulate_click(point(px(500.), px(400.)), Modifiers::none());
    view.read_with(vcx, |app, _| {
        assert!(app.count_dialog.is_none(), "clicking back on the sheet dismisses the popover");
        assert_eq!(app.history.undo_count(), 1, "dismissal does not insert");
    });
}

fn primary_key(cx: &mut TestAppContext, view: WindowHandle<Spreadsheet>, key: &str) {
    let modifier = crate::keybindings::primary_mod_label(crate::settings::ModifierStyle::Platform);
    cx.simulate_keystrokes(
        view.into(),
        &format!("{}-{key}", modifier.to_ascii_lowercase()),
    );
}

fn setup_paste(cx: &mut TestAppContext) -> WindowHandle<Spreadsheet> {
    let view = setup(cx);
    // Keep the copy border's wall-clock animation out of the GPUI test scheduler.
    view.update(cx, |_, window, _| window.activate_window())
        .unwrap();
    cx.run_until_parked();
    gpui::VisualTestContext::from_window(view.into(), cx).deactivate_window();
    view
}

#[gpui::test]
fn range_paste_uses_top_left_in_either_drag_direction_and_undo_restores_cells(
    cx: &mut TestAppContext,
) {
    let view = setup_paste(cx);
    cx.update(|cx| {
        cx.global_mut::<crate::settings::SettingsStore>()
            .user_settings_mut()
            .editing
            .paste_values_by_default = crate::settings::Setting::Value(false);
    });
    view.update(cx, |app, window, cx| {
        window.focus(&app.focus_handle, cx);
        app.wb_mut(cx, |wb| {
            for row in 2..=6 {
                wb.set_cell_value_tracked(0, row, 1, &format!("source {row}"));
                wb.set_cell_value_tracked(0, row, 5, &format!("original {row}"));
            }
        });
        app.view_state.set_range((2, 1), (6, 1));
    })
    .unwrap();
    primary_key(cx, view, "c");

    // A single-cell destination expands to the pasted rectangle.
    view.update(cx, |app, _, _| {
        app.view_state.set_single_cell((2, 5));
    })
    .unwrap();
    primary_key(cx, view, "v");
    view.update(cx, |app, _, cx| {
        assert_eq!(app.sheet(cx).get_raw(6, 5), "source 6");
        assert_eq!(app.view_state.active_cell(), (2, 5));
        assert_eq!(app.view_state.selection_end(), Some((6, 5)));
        app.undo(cx);
    })
    .unwrap();

    for (anchor, end) in [(2, 6), (6, 2)] {
        view.update(cx, |app, _, _| {
            app.view_state.set_range((anchor, 5), (end, 5));
        })
        .unwrap();
        primary_key(cx, view, "v");
        view.update(cx, |app, _, cx| {
            for row in 2..=6 {
                assert_eq!(app.sheet(cx).get_raw(row, 5), format!("source {row}"));
            }
            for row in 7..=10 {
                assert_eq!(app.sheet(cx).get_raw(row, 5), "");
            }
            assert_eq!(app.view_state.active_cell(), (2, 5));
            assert_eq!(app.view_state.selection_end(), Some((6, 5)));
            assert_eq!(app.history.undo_count(), 1);
        })
        .unwrap();
        primary_key(cx, view, "z");
        view.update(cx, |app, _, cx| {
            for row in 2..=6 {
                assert_eq!(app.sheet(cx).get_raw(row, 5), format!("original {row}"));
            }
        })
        .unwrap();
    }
}

#[gpui::test]
fn paste_special_uses_top_left_and_selects_the_source_sized_rectangle(cx: &mut TestAppContext) {
    use visigrid_engine::cell::CellFormat;

    let view = setup_paste(cx);
    view.update(cx, |app, _, cx| {
        app.wb_mut(cx, |wb| {
            wb.set_cell_value_tracked(0, 0, 0, "4");
            wb.set_cell_value_tracked(0, 0, 1, "=A1+1");
            wb.active_sheet_mut().set_format(
                0,
                1,
                CellFormat {
                    bold: true,
                    ..Default::default()
                },
            );
        });
        app.view_state.set_range((0, 0), (0, 1));
        app.copy(cx);
        // Exercise the internal-only paths with the clipboard ID they require.
        let copied = app.internal_clipboard.as_ref().unwrap();
        cx.write_to_clipboard(gpui::ClipboardItem::new_string_with_json_metadata(
            copied.raw_tsv.clone(),
            copied.id.to_string(),
        ));

        // Select H4:F3. Each paste should select exactly F3:G3.
        let select_target = |app: &mut Spreadsheet| {
            app.view_state.set_range((3, 7), (2, 5));
        };
        let check_selection = |app: &Spreadsheet| {
            assert_eq!(app.view_state.active_cell(), (2, 5));
            assert_eq!(app.view_state.selection_end(), Some((2, 6)));
        };
        select_target(app);
        app.paste_values(cx);
        assert_eq!(app.sheet(cx).get_raw(2, 6), "5");
        check_selection(app);
        app.undo(cx);

        select_target(app);
        app.paste_formulas(cx);
        assert_eq!(app.sheet(cx).get_raw(2, 6), "=F3+1");
        check_selection(app);
        app.undo(cx);

        select_target(app);
        app.paste_formats(cx);
        assert!(app.sheet(cx).get_format(2, 6).bold);
        check_selection(app);
    })
    .unwrap();
}

#[gpui::test]
fn one_cell_formula_fallback_fills_selection_while_values_and_formats_use_top_left(cx: &mut TestAppContext) {
    let view = setup_paste(cx);
    view.update(cx, |app, _, cx| {
        // Use the normal contents paste when Paste Formulas falls back.
        cx.global_mut::<crate::settings::SettingsStore>()
            .user_settings_mut()
            .editing
            .paste_values_by_default = crate::settings::Setting::Value(false);
        app.wb_mut(cx, |wb| {
            wb.set_cell_value_tracked(0, 0, 0, "=2+3");
            wb.active_sheet_mut().toggle_bold(0, 0);
            for row in 2..=4 {
                wb.set_cell_value_tracked(0, row, 5, "original");
            }
        });
        app.view_state.set_single_cell((0, 0));
        app.copy(cx);
        let select_target = |app: &mut Spreadsheet| {
            app.view_state.set_range((4, 5), (2, 5));
            app.view_state.additional_selections = vec![((3, 8), None)];
        };
        let check_target = |app: &Spreadsheet, cx: &gpui::App| {
            assert_eq!(app.view_state.active_cell(), (2, 5));
            assert_eq!(app.view_state.selection_end(), None);
            assert!(app.view_state.additional_selections.is_empty());
            for row in 3..=4 {
                assert_eq!(app.sheet(cx).get_raw(row, 5), "original");
                assert!(!app.sheet(cx).get_format(row, 5).bold);
            }
            assert_eq!(app.sheet(cx).get_raw(3, 8), "");
            assert!(!app.sheet(cx).get_format(3, 8).bold);
        };

        let check_fill = |app: &Spreadsheet, cx: &gpui::App, formula: &str| {
            for row in 2..=4 {
                assert_eq!(app.sheet(cx).get_raw(row, 5), formula);
            }
            assert_eq!(app.sheet(cx).get_raw(3, 8), formula);
            assert_eq!(app.view_state.active_cell(), (4, 5));
            assert_eq!(app.view_state.selection_end(), Some((2, 5)));
            assert_eq!(app.view_state.additional_selections.as_slice(), &[((3, 8), None)]);
        };

        // Use the clipboard exactly as Copy produced it.
        select_target(app);
        app.paste_formulas(cx);
        check_fill(app, cx, "=2+3");
        app.undo(cx);

        select_target(app);
        app.paste_values(cx);
        assert_eq!(app.sheet(cx).get_raw(2, 5), "5");
        check_target(app, cx);
        app.undo(cx);

        // Formats requires matching internal clipboard metadata.
        let copied = app.internal_clipboard.as_ref().unwrap();
        cx.write_to_clipboard(gpui::ClipboardItem::new_string_with_json_metadata(
            copied.raw_tsv.clone(),
            copied.id.to_string(),
        ));

        select_target(app);
        app.paste_formats(cx);
        assert!(app.sheet(cx).get_format(2, 5).bold);
        assert_eq!(app.sheet(cx).get_raw(2, 5), "original");
        check_target(app, cx);
        app.undo(cx);

        select_target(app);
        cx.write_to_clipboard(gpui::ClipboardItem::new_string("=8+1".into()));
        app.paste_formulas(cx);
        check_fill(app, cx, "=8+1");
    })
    .unwrap();
}

#[gpui::test]
fn whole_column_jump_right_stops_at_the_end_of_first_row_data(cx: &mut TestAppContext) {
    let view = setup(cx);
    view.update(cx, |app, window, cx| {
        window.focus(&app.focus_handle, cx);
        app.wb_mut(cx, |wb| {
            for col in 1..=3 {
                wb.set_cell_value_tracked(0, 0, col, "1");
            }
            wb.set_cell_value_tracked(0, 0, 5, "after gap");
        });
        app.select_col(1, false, cx);
    })
    .unwrap();
    primary_key(cx, view, "shift-right");
    view.update(cx, |app, _, _| {
        assert_eq!(app.view_state.active_cell(), (0, 1));
        assert_eq!(
            app.view_state.selection_end(),
            Some((crate::app::NUM_ROWS - 1, 3))
        );
    })
    .unwrap();
}

#[gpui::test]
fn one_cell_contents_and_all_preserve_the_selection_they_fill(cx: &mut TestAppContext) {
    let view = setup(cx);
    view.update(cx, |app, _, cx| {
        cx.global_mut::<crate::settings::SettingsStore>()
            .user_settings_mut()
            .editing
            .paste_values_by_default = crate::settings::Setting::Value(false);
        cx.write_to_clipboard(gpui::ClipboardItem::new_string("fill".into()));
        app.view_state.set_range((4, 5), (2, 5));
        app.view_state.additional_selections.push(((3, 8), None));

        for paste in [Spreadsheet::paste, Spreadsheet::paste_all] {
            paste(app, cx);
            for row in 2..=4 {
                assert_eq!(app.sheet(cx).get_raw(row, 5), "fill");
            }
            assert_eq!(app.sheet(cx).get_raw(3, 8), "fill");
            assert_eq!(app.view_state.active_cell(), (4, 5));
            assert_eq!(app.view_state.selection_end(), Some((2, 5)));
            assert_eq!(
                app.view_state.additional_selections.as_slice(),
                &[((3, 8), None)]
            );
            app.undo(cx);
        }
    })
    .unwrap();
}

fn check_perpendicular_jump(
    cx: &mut TestAppContext,
    gap: (usize, usize),
    first: &str,
    first_end: (usize, usize),
    second: &str,
) {
    let view = setup(cx);
    view.update(cx, |app, window, cx| {
        window.focus(&app.focus_handle, cx);
        app.wb_mut(cx, |wb| {
            for row in 0..9 {
                for col in 0..6 {
                    wb.set_cell_value_tracked(0, row, col, "1");
                }
            }
            wb.set_cell_value_tracked(0, gap.0, gap.1, "");
        });
        app.view_state.set_single_cell((8, 5));
    })
    .unwrap();
    primary_key(cx, view, first);
    view.update(cx, |app, _, _| {
        assert_eq!(app.view_state.active_cell(), (8, 5));
        assert_eq!(app.view_state.selection_end(), Some(first_end));
    })
    .unwrap();
    primary_key(cx, view, second);
    view.update(cx, |app, _, _| {
        assert_eq!(app.view_state.active_cell(), (8, 5));
        assert_eq!(app.view_state.selection_end(), Some((0, 0)));
    })
    .unwrap();
}

#[gpui::test]
fn horizontal_jump_extends_along_the_anchor_row(cx: &mut TestAppContext) {
    check_perpendicular_jump(cx, (0, 3), "shift-up", (0, 5), "shift-left");
}

#[gpui::test]
fn vertical_jump_extends_along_the_anchor_column(cx: &mut TestAppContext) {
    check_perpendicular_jump(cx, (3, 0), "shift-left", (8, 0), "shift-up");
}

#[gpui::test]
fn reversed_header_paste_checks_and_renames_from_the_leftmost_header(cx: &mut TestAppContext) {
    use visigrid_engine::table::TableRange;

    let view = setup(cx);
    view.update(cx, |app, _, cx| {
        app.wb_mut(cx, |wb| {
            for (col, name) in ["First", "Second", "Third"].iter().enumerate() {
                wb.set_cell_value_tracked(0, 0, col, name);
            }
            let range = TableRange {
                start_row: 0,
                end_row: 2,
                start_col: 0,
                end_col: 2,
            };
            wb.create_table(wb.active_sheet().id, range, "Orders")
                .unwrap();
        });
        app.view_state.set_range((0, 2), (0, 0));
        cx.write_to_clipboard(gpui::ClipboardItem::new_string("Item\tQty".into()));
        app.paste(cx);
        assert_eq!(app.sheet(cx).get_raw(0, 0), "Item");
        assert_eq!(app.sheet(cx).get_raw(0, 1), "Qty");
        assert_eq!(app.sheet(cx).get_raw(0, 2), "Third");
        assert_eq!(app.view_state.active_cell(), (0, 0));
        assert_eq!(app.view_state.selection_end(), Some((0, 1)));
    })
    .unwrap();
}

#[gpui::test]
fn enter_shift_enter_tab_shift_tab_cycle_2x3_range_and_wrap(cx: &mut TestAppContext) {
    let view = setup(cx);
    view.update(cx, |app, _, cx| {
        let range = ((1, 1), (2, 3));
        app.view_state.set_range((1, 1), (2, 3));

        // Enter: down then next column, wrapping to top-left
        let enter_expected = [(2, 1), (1, 2), (2, 2), (1, 3), (2, 3), (1, 1)];
        for expected in enter_expected {
            app.confirm_edit_enter(cx);
            assert_eq!(app.view_state.active_cell(), expected, "Enter step");
            assert_eq!(app.selection_range(), range, "range preserved on Enter");
        }

        // Shift+Enter: reverse order, wrapping to bottom-right
        let shift_enter_expected = [(2, 3), (1, 3), (2, 2), (1, 2), (2, 1), (1, 1)];
        for expected in shift_enter_expected {
            app.confirm_edit_up_enter(cx);
            assert_eq!(app.view_state.active_cell(), expected, "Shift+Enter step");
            assert_eq!(app.selection_range(), range, "range preserved on Shift+Enter");
        }

        // Tab: right then next row, wrapping to top-left
        let tab_expected = [(1, 2), (1, 3), (2, 1), (2, 2), (2, 3), (1, 1)];
        for expected in tab_expected {
            app.confirm_edit_and_tab_right(cx);
            assert_eq!(app.view_state.active_cell(), expected, "Tab step");
            assert_eq!(app.selection_range(), range, "range preserved on Tab");
        }

        // Shift+Tab: reverse order, wrapping to bottom-right
        let shift_tab_expected = [(2, 3), (2, 2), (2, 1), (1, 3), (1, 2), (1, 1)];
        for expected in shift_tab_expected {
            app.confirm_edit_and_tab_left(cx);
            assert_eq!(app.view_state.active_cell(), expected, "Shift+Tab step");
            assert_eq!(app.selection_range(), range, "range preserved on Shift+Tab");
        }
    })
    .unwrap();
}

#[gpui::test]
fn typing_then_enter_in_range_writes_only_active_cell_and_advances(cx: &mut TestAppContext) {
    let view = setup(cx);
    view.update(cx, |app, _, cx| {
        app.view_state.set_range((1, 1), (2, 2));

        app.start_edit(cx);
        app.edit_value = "alpha".into();
        app.confirm_edit_enter(cx);
        assert_eq!(app.sheet(cx).get_raw(1, 1), "alpha");
        assert_eq!(app.sheet(cx).get_raw(2, 1), "");
        assert_eq!(app.sheet(cx).get_raw(1, 2), "");
        assert_eq!(app.sheet(cx).get_raw(2, 2), "");
        assert_eq!(app.view_state.active_cell(), (2, 1));
        assert_eq!(app.selection_range(), ((1, 1), (2, 2)));

        app.start_edit(cx);
        app.edit_value = "beta".into();
        app.confirm_edit_enter(cx);
        assert_eq!(app.sheet(cx).get_raw(2, 1), "beta");
        assert_eq!(app.sheet(cx).get_raw(1, 2), "");
        assert_eq!(app.view_state.active_cell(), (1, 2));
        assert_eq!(app.selection_range(), ((1, 1), (2, 2)));
    })
    .unwrap();
}

#[gpui::test]
fn cycle_skips_hidden_row_and_hidden_column(cx: &mut TestAppContext) {
    let view = setup(cx);
    view.update(cx, |app, _, cx| {
        let sheet_id = app.sheet(cx).id;
        app.hidden_rows.entry(sheet_id).or_default().insert(2);
        app.hidden_cols.entry(sheet_id).or_default().insert(2);

        app.view_state.set_range((1, 1), (3, 3));

        // Visible cells in (1,1)..=(3,3) are (1,1), (3,1), (1,3), (3,3)
        let enter_expected = [(3, 1), (1, 3), (3, 3), (1, 1)];
        for expected in enter_expected {
            app.confirm_edit_enter(cx);
            assert_eq!(app.view_state.active_cell(), expected);
            assert_eq!(app.selection_range(), ((1, 1), (3, 3)));
        }

        let tab_expected = [(1, 3), (3, 1), (3, 3), (1, 1)];
        for expected in tab_expected {
            app.confirm_edit_and_tab_right(cx);
            assert_eq!(app.view_state.active_cell(), expected);
            assert_eq!(app.selection_range(), ((1, 1), (3, 3)));
        }
    })
    .unwrap();
}

#[gpui::test]
fn cycle_treats_merged_area_as_one_stop_at_origin(cx: &mut TestAppContext) {
    let view = setup(cx);
    view.update(cx, |app, _, cx| {
        app.wb_mut(cx, |wb| {
            wb.active_sheet_mut()
                .add_merge(visigrid_engine::sheet::MergedRegion::new(1, 1, 2, 2))
                .expect("merge 2x2");
        });
        app.view_state.set_range((1, 1), (3, 3));

        // Enter order: (1,1) [merge origin] -> (3,1) -> (3,2) -> (1,3) -> (2,3) -> (3,3) -> (1,1)
        let enter_expected = [(3, 1), (3, 2), (1, 3), (2, 3), (3, 3), (1, 1)];
        for expected in enter_expected {
            app.confirm_edit_enter(cx);
            assert_eq!(app.view_state.active_cell(), expected, "Enter with merge");
            assert_eq!(app.selection_range(), ((1, 1), (3, 3)));
        }

        // Tab order: (1,1) [merge origin] -> (1,3) -> (2,3) -> (3,1) -> (3,2) -> (3,3) -> (1,1)
        let tab_expected = [(1, 3), (2, 3), (3, 1), (3, 2), (3, 3), (1, 1)];
        for expected in tab_expected {
            app.confirm_edit_and_tab_right(cx);
            assert_eq!(app.view_state.active_cell(), expected, "Tab with merge");
            assert_eq!(app.selection_range(), ((1, 1), (3, 3)));
        }
    })
    .unwrap();
}

#[gpui::test]
fn single_cell_enter_and_tab_preserve_tab_chain_return(cx: &mut TestAppContext) {
    let view = setup(cx);
    view.update(cx, |app, _, cx| {
        app.view_state.set_single_cell((1, 1));

        app.confirm_edit_and_tab_right(cx);
        assert_eq!(app.view_state.active_cell(), (1, 2));
        app.confirm_edit_and_tab_right(cx);
        assert_eq!(app.view_state.active_cell(), (1, 3));
        app.confirm_edit_enter(cx);
        assert_eq!(app.view_state.active_cell(), (2, 1), "Enter returns to tab-chain origin column");
        assert_eq!(app.view_state.selection_end(), None);
    })
    .unwrap();
}

#[gpui::test]
fn additional_selections_keep_existing_collapse_behaviour(cx: &mut TestAppContext) {
    let view = setup(cx);
    view.update(cx, |app, _, cx| {
        app.view_state.set_range((1, 1), (2, 2));
        app.view_state.additional_selections.push(((5, 5), None));

        app.confirm_edit_enter(cx);
        assert_eq!(app.view_state.active_cell(), (2, 1));
        assert_eq!(app.view_state.selection_end(), None);
        assert!(app.view_state.additional_selections.is_empty());
    })
    .unwrap();
}

#[gpui::test]
fn arrow_key_after_cycling_collapses_selection(cx: &mut TestAppContext) {
    let view = setup(cx);
    view.update(cx, |app, _, cx| {
        app.view_state.set_range((1, 1), (2, 3));

        app.confirm_edit_enter(cx);
        assert_eq!(app.view_state.active_cell(), (2, 1));
        assert_eq!(app.selection_range(), ((1, 1), (2, 3)));

        app.move_selection(0, 1, cx);
        assert_eq!(app.view_state.active_cell(), (2, 2));
        assert_eq!(app.view_state.selection_end(), None);
        assert!(!app.view_state.is_cycling_in_range());
        assert_eq!(app.selection_range(), ((2, 2), (2, 2)));
    })
    .unwrap();
}

#[gpui::test]
fn shift_arrow_and_shift_click_after_cycling_extend_from_active_cell(cx: &mut TestAppContext) {
    let view = setup(cx);
    view.update(cx, |app, _, cx| {
        app.view_state.set_range((1, 1), (3, 3));
        app.confirm_edit_enter(cx);
        assert_eq!(app.view_state.active_cell(), (2, 1));

        // Shift+Right extends from active cell (2, 1) -> (2, 1)..=(2, 2)
        app.extend_selection(0, 1, cx);
        assert_eq!(app.view_state.active_cell(), (2, 1));
        assert!(!app.view_state.is_cycling_in_range());
        assert_eq!(app.selection_range(), ((2, 1), (2, 2)));

        // Re-select range, cycle to (2, 1), then Shift+Click (2, 3) -> (2, 1)..=(2, 3)
        app.view_state.set_range((1, 1), (3, 3));
        app.confirm_edit_enter(cx);
        assert_eq!(app.view_state.active_cell(), (2, 1));

        app.select_cell(2, 3, true, cx);
        assert_eq!(app.view_state.active_cell(), (2, 1));
        assert!(!app.view_state.is_cycling_in_range());
        assert_eq!(app.selection_range(), ((2, 1), (2, 3)));
    })
    .unwrap();
}

#[gpui::test]
fn paste_after_cycling_still_starts_at_range_top_left(cx: &mut TestAppContext) {
    let view = setup(cx);
    view.update(cx, |app, _, cx| {
        app.view_state.set_range((1, 1), (2, 3));

        // Cycle Enter twice: (1,1) -> (2,1) -> (1,2)
        app.confirm_edit_enter(cx);
        app.confirm_edit_enter(cx);
        assert_eq!(app.view_state.active_cell(), (1, 2));
        assert_eq!(app.selection_range(), ((1, 1), (2, 3)));

        cx.write_to_clipboard(gpui::ClipboardItem::new_string("X\tY".into()));
        app.paste(cx);
        assert_eq!(app.sheet(cx).get_raw(1, 1), "X");
        assert_eq!(app.sheet(cx).get_raw(1, 2), "Y");
        assert_eq!(app.sheet(cx).get_raw(1, 3), "");
    })
    .unwrap();
}

#[gpui::test]
fn cycling_in_whole_column_selection_moves_one_row_and_is_instant(cx: &mut TestAppContext) {
    let view = setup(cx);
    view.update(cx, |app, _, cx| {
        app.select_col(2, false, cx);
        assert_eq!(app.view_state.active_cell(), (0, 2));
        let expected_range = app.selection_range();

        let start = std::time::Instant::now();
        app.confirm_edit_enter(cx);
        let elapsed = start.elapsed();

        assert_eq!(app.view_state.active_cell(), (1, 2));
        assert_eq!(app.selection_range(), expected_range);
        assert!(
            elapsed < std::time::Duration::from_millis(100),
            "whole-column cycling took {:?} (expected O(log N) / instant)",
            elapsed
        );
    })
    .unwrap();
}

#[gpui::test]
fn stale_anchor_after_cycling_named_range_jump(cx: &mut TestAppContext) {
    let view = setup(cx);
    view.update(cx, |app, _, cx| {
        app.wb_mut(cx, |wb| {
            let nr = visigrid_engine::named_range::NamedRange::range("Target", 0, 9, 23, 11, 24);
            wb.named_ranges_mut().set(nr).unwrap();
        });
        app.view_state.set_range((0, 0), (2, 2));
        app.confirm_edit_enter(cx);
        assert_eq!(app.view_state.active_cell(), (1, 0));

        app.jump_to_named_range("Target", cx);
        assert_eq!(app.view_state.active_cell(), (9, 23));
        assert_eq!(app.selection_range(), ((9, 23), (11, 24)));
    })
    .unwrap();
}

#[gpui::test]
fn stale_anchor_after_cycling_goto_merged_cell(cx: &mut TestAppContext) {
    let view = setup(cx);
    view.update(cx, |app, _, cx| {
        app.wb_mut(cx, |wb| {
            wb.active_sheet_mut()
                .add_merge(visigrid_engine::sheet::MergedRegion::new(5, 5, 6, 6))
                .unwrap();
        });
        app.view_state.set_range((0, 0), (2, 2));
        app.confirm_edit_enter(cx);
        assert_eq!(app.view_state.active_cell(), (1, 0));

        app.goto_input = "F6".into();
        app.confirm_goto(cx);
        assert_eq!(app.view_state.active_cell(), (5, 5));
        assert_eq!(app.selection_range(), ((5, 5), (6, 6)));
    })
    .unwrap();
}

#[gpui::test]
fn stale_anchor_after_cycling_fill_down_and_fill_handle(cx: &mut TestAppContext) {
    let view = setup(cx);
    view.update(cx, |app, _, cx| {
        app.wb_mut(cx, |wb| {
            wb.set_cell_value_tracked(0, 0, 0, "10");
            wb.set_cell_value_tracked(0, 4, 4, "1");
            wb.set_cell_value_tracked(0, 5, 4, "2");
        });
        app.view_state.set_range((0, 0), (2, 2));
        app.confirm_edit_enter(cx);
        assert_eq!(app.view_state.active_cell(), (1, 0));

        // Fill Down keeps the primary selection cleanly
        app.fill_down(cx);
        assert_eq!(app.selection_range(), ((0, 0), (2, 2)));
        assert_eq!(app.sheet(cx).get_raw(1, 0), "10");

        // Fill handle drag from E5:E6 down to E8
        app.select_cell(4, 4, false, cx);
        app.select_cell(5, 4, true, cx);
        app.confirm_edit_enter(cx);
        assert_eq!(app.view_state.active_cell(), (5, 4));
        app.start_fill_drag(cx);
        app.continue_fill_drag(7, 4, cx);
        app.end_fill_drag(false, cx);
        assert_eq!(app.selection_range(), ((4, 4), (7, 4)));
        assert_eq!(app.view_state.active_cell(), (4, 4));
    })
    .unwrap();
}

#[gpui::test]
fn stale_anchor_after_cycling_insert_and_delete_rows_and_cols(cx: &mut TestAppContext) {
    let view = setup(cx);
    view.update(cx, |app, _, cx| {
        app.view_state.set_range((0, 0), (2, 2));
        app.confirm_edit_enter(cx);
        assert_eq!(app.view_state.active_cell(), (1, 0));

        app.delete_rows(5, 2, cx);
        assert_eq!(app.view_state.active_cell(), (5, 0));
        assert_eq!(app.selection_range(), ((5, 0), (6, crate::app::NUM_COLS - 1)));

        app.view_state.set_range((0, 0), (2, 2));
        app.confirm_edit_enter(cx);
        app.delete_cols(5, 2, cx);
        assert_eq!(app.view_state.active_cell(), (0, 5));
        assert_eq!(app.selection_range(), ((0, 5), (crate::app::NUM_ROWS - 1, 6)));

        app.view_state.set_range((0, 0), (2, 2));
        app.confirm_edit_enter(cx);
        app.insert_rows(4, 1, cx);
        assert_eq!(app.view_state.active_cell(), (1, 0));
        app.insert_cols(4, 1, cx);
        assert_eq!(app.view_state.active_cell(), (1, 0));
    })
    .unwrap();
}

#[gpui::test]
fn stale_anchor_after_cycling_select_row_col_all(cx: &mut TestAppContext) {
    let view = setup(cx);
    view.update(cx, |app, _, cx| {
        app.view_state.set_range((0, 0), (2, 2));
        app.confirm_edit_enter(cx);

        app.select_row(5, false, cx);
        assert_eq!(app.view_state.active_cell(), (5, 0));
        assert_eq!(app.selection_range(), ((5, 0), (5, crate::app::NUM_COLS - 1)));

        app.confirm_edit_and_tab_right(cx);
        app.select_col(4, false, cx);
        assert_eq!(app.view_state.active_cell(), (0, 4));
        assert_eq!(app.selection_range(), ((0, 4), (crate::app::NUM_ROWS - 1, 4)));

        app.confirm_edit_enter(cx);
        app.select_all(cx);
        assert_eq!(app.view_state.active_cell(), (0, 0));
        assert_eq!(app.selection_range(), ((0, 0), (crate::app::NUM_ROWS - 1, crate::app::NUM_COLS - 1)));
    })
    .unwrap();
}

#[gpui::test]
fn stale_anchor_after_cycling_find_next(cx: &mut TestAppContext) {
    let view = setup(cx);
    view.update(cx, |app, _, cx| {
        app.wb_mut(cx, |wb| {
            wb.set_cell_value_tracked(0, 4, 4, "needle");
        });
        app.view_state.set_range((0, 0), (2, 2));
        app.confirm_edit_enter(cx);

        app.show_find(cx);
        for c in "needle".chars() {
            app.find_insert_char(c, cx);
        }
        app.find_next(cx);
        assert_eq!(app.view_state.active_cell(), (4, 4));
        assert_eq!(app.selection_range(), ((4, 4), (4, 4)));
    })
    .unwrap();
}

#[gpui::test]
fn stale_anchor_after_cycling_undo_redo_selection(cx: &mut TestAppContext) {
    let view = setup(cx);
    view.update(cx, |app, _, cx| {
        app.view_state.set_range((0, 0), (2, 2));
        app.confirm_edit_enter(cx);
        assert_eq!(app.view_state.active_cell(), (1, 0));

        app.delete_rows(5, 2, cx);
        assert_eq!(app.selection_range(), ((5, 0), (6, crate::app::NUM_COLS - 1)));

        app.undo(cx);
        assert_eq!(app.selection_range().0.0, app.view_state.active_cell().0);
        app.redo(cx);
        assert_eq!(app.selection_range().0.0, app.view_state.active_cell().0);
    })
    .unwrap();
}

#[gpui::test]
fn stale_anchor_after_cycling_rewind_preview_enter_and_exit(cx: &mut TestAppContext) {
    let view = setup(cx);
    view.update(cx, |app, _, cx| {
        // Create one history entry at (5, 5)
        app.select_cell(5, 5, false, cx);
        app.start_edit(cx);
        app.edit_value = "42".into();
        app.confirm_edit(cx);

        // Select A1:C3 and cycle to (1, 0)
        app.view_state.set_range((0, 0), (2, 2));
        app.confirm_edit_enter(cx);
        assert_eq!(app.view_state.active_cell(), (1, 0));
        assert_eq!(app.selection_range(), ((0, 0), (2, 2)));

        // Enter rewind preview for entry 0 with a multi-cell highlight range, then exit
        app.selected_history_id = app.history.display_entries().first().map(|e| e.id);
        app.history_highlight_range = Some((0, 5, 5, 6, 6));
        app.enter_preview(cx).unwrap();
        assert_eq!(app.view_state.active_cell(), (5, 5));
        assert_eq!(app.selection_range(), ((5, 5), (6, 6)));
        app.exit_preview(cx);
        assert_eq!(app.view_state.active_cell(), (1, 0));
        assert_eq!(app.selection_range(), ((0, 0), (2, 2)));
        assert!(app.view_state.is_cycling_in_range());
    })
    .unwrap();
}

#[gpui::test]
fn stale_anchor_after_cycling_sheet_switch_and_split_pane(cx: &mut TestAppContext) {
    let view = setup(cx);
    view.update(cx, |app, _, cx| {
        app.wb_mut(cx, |wb| {
            wb.add_sheet();
        });
        app.view_state.set_range((0, 0), (2, 2));
        app.confirm_edit_enter(cx);
        assert_eq!(app.view_state.active_cell(), (1, 0));
        assert_eq!(app.selection_range(), ((0, 0), (2, 2)));

        // Split pane inherits selection independently; moving in split pane doesn't corrupt main
        app.split_right(cx);
        assert_eq!(app.active_view_state().active_cell(), (1, 0));
        assert_eq!(app.selection_range(), ((0, 0), (2, 2)));
        app.move_selection(0, 1, cx);
        assert_eq!(app.selection_range(), ((1, 1), (1, 1)));
        app.close_split(cx);

        // Switching sheets resets selection cleanly
        app.goto_sheet(1, cx);
        assert_eq!(app.view_state.active_cell(), (0, 0));
        assert_eq!(app.selection_range(), ((0, 0), (0, 0)));
    })
    .unwrap();
}

#[gpui::test]
fn stale_anchor_after_cycling_session_save_and_restore(cx: &mut TestAppContext) {
    let view = setup(cx);
    view.update(cx, |app, _, cx| {
        app.session_window_id = 1;
        app.view_state.set_range((0, 0), (2, 2));
        app.confirm_edit_enter(cx);
        assert_eq!(app.view_state.active_cell(), (1, 0));
        assert_eq!(app.selection_range(), ((0, 0), (2, 2)));

        let snap = app.snapshot_cached(cx);
        app.select_cell(8, 8, false, cx);
        app.apply(&snap, cx);
        assert_eq!(app.selection_range(), ((0, 0), (2, 2)));
        assert_eq!(app.view_state.active_cell(), (0, 0));
    })
    .unwrap();
}

/// #203: switching away from a sheet and back returns to the same selection
/// and scroll position; a sheet visited for the first time starts at A1.
#[gpui::test]
fn switching_sheets_keeps_each_sheets_scroll_and_selection(cx: &mut TestAppContext) {
    let view = setup(cx);
    view.update(cx, |app, _, cx| {
        app.wb_mut(cx, |wb| {
            wb.add_sheet();
        });
        app.view_state.set_range((50, 3), (52, 4));
        app.view_state.scroll_row = 40;
        app.view_state.scroll_col = 2;

        // First visit to the second sheet: A1, top-left
        app.goto_sheet(1, cx);
        assert_eq!(app.view_state.active_cell(), (0, 0));
        assert_eq!((app.view_state.scroll_row, app.view_state.scroll_col), (0, 0));
        app.view_state.set_single_cell((7, 5));
        app.view_state.scroll_row = 3;

        // Back to the first sheet: where it was left
        app.goto_sheet(0, cx);
        assert_eq!(app.selection_range(), ((50, 3), (52, 4)));
        assert_eq!((app.view_state.scroll_row, app.view_state.scroll_col), (40, 2));

        // Ctrl+PgDn / Ctrl+PgUp paths remember too
        app.next_sheet(cx);
        assert_eq!(app.view_state.active_cell(), (7, 5));
        assert_eq!(app.view_state.scroll_row, 3);
        app.prev_sheet(cx);
        assert_eq!(app.view_state.active_cell(), (50, 3));
        assert_eq!(app.view_state.scroll_row, 40);
    })
    .unwrap();
}

/// #173: Add Conditional Format rule field supports Left/Right caret movement,
/// mid-string insertion/backspace with multibyte characters, rendered caret
/// positioning, existing-rule cursor initialization, and Enter/Escape handling.
#[gpui::test]
fn cond_format_rule_input_moves_caret_and_edits_at_position(cx: &mut TestAppContext) {
    use gpui::{KeyDownEvent, Keystroke, Modifiers, VisualTestContext};

    let view = setup(cx);
    let mut vcx = VisualTestContext::from_window(view.into(), cx);
    let vcx = &mut vcx;

    let type_text = |vcx: &mut VisualTestContext, text: &str| {
        for ch in text.chars() {
            let s = ch.to_string();
            let key = if ch == ' ' { "space".to_string() } else { s.clone() };
            vcx.simulate_event(KeyDownEvent {
                keystroke: Keystroke {
                    modifiers: Modifiers::none(),
                    key,
                    key_char: Some(s),
                },
                is_held: false,
                prefer_character_input: false,
            });
        }
    };

    view.update(vcx, |app, window, cx| {
        window.focus(&app.focus_handle, cx);
        app.show_add_cond_format(cx);
    })
    .unwrap();
    vcx.run_until_parked();

    // Concrete case from #173: type "=A1>0 -> bold", Left x4, type "é", Right x1, Backspace
    type_text(vcx, "=A1>0 -> bold");
    vcx.run_until_parked();
    let caret_at_end_x = vcx
        .debug_bounds("conditional-format-rule-caret")
        .expect("caret rendered at end")
        .origin
        .x;
    assert!(
        vcx.debug_bounds("conditional-format-rule-after").is_none(),
        "no trailing text when caret is at end"
    );

    vcx.simulate_keystrokes("left left left left");
    vcx.run_until_parked();
    let caret_before_bold_x = vcx
        .debug_bounds("conditional-format-rule-caret")
        .expect("caret rendered before bold")
        .origin
        .x;
    assert!(
        caret_before_bold_x < caret_at_end_x,
        "rendered caret must move left ({caret_before_bold_x:?} < {caret_at_end_x:?})"
    );
    let after_bounds = vcx
        .debug_bounds("conditional-format-rule-after")
        .expect("trailing text rendered after caret");
    assert!(
        after_bounds.origin.x >= caret_before_bold_x,
        "trailing text must render to the right of the caret"
    );

    type_text(vcx, "é");
    vcx.simulate_keystrokes("right backspace");
    vcx.run_until_parked();

    view.read_with(vcx, |app, _| {
        assert_eq!(app.cf_input, "=A1>0 -> éold");
        assert_eq!(app.cf_input_cursor, "=A1>0 -> é".len());
        assert_eq!(
            crate::cond_format_ui::split_rule_input_at_caret(
                &app.cf_input,
                app.cf_input_cursor
            ),
            ("=A1>0 -> é", "old")
        );
    })
    .unwrap();
    let caret_after_e_acute_x = vcx
        .debug_bounds("conditional-format-rule-caret")
        .expect("caret rendered after é")
        .origin
        .x;
    // Move right past "old" (plus extra Right at end to verify safe clamping)
    vcx.simulate_keystrokes("right right right right");
    vcx.run_until_parked();
    let caret_at_new_end_x = vcx
        .debug_bounds("conditional-format-rule-caret")
        .expect("caret rendered at new end")
        .origin
        .x;
    assert!(
        caret_after_e_acute_x < caret_at_new_end_x,
        "rendered caret must sit inside the string before 'old' ({caret_after_e_acute_x:?} < {caret_at_new_end_x:?})"
    );
    view.read_with(vcx, |app, _| {
        assert_eq!(app.cf_input_cursor, app.cf_input.len());
    })
    .unwrap();

    // Move past the start of the string and press Backspace at index 0 (safe no-op)
    for _ in 0..20 {
        vcx.simulate_keystrokes("left");
    }
    vcx.simulate_keystrokes("backspace");
    view.read_with(vcx, |app, _| {
        assert_eq!(app.cf_input, "=A1>0 -> éold");
        assert_eq!(app.cf_input_cursor, 0);
    })
    .unwrap();

    // Escape cancels without adding a rule
    vcx.simulate_keystrokes("escape");
    view.read_with(vcx, |app, cx| {
        assert_eq!(app.mode, crate::mode::Mode::Navigation);
        assert!(app.sheet(cx).cond_formats.is_empty());
    })
    .unwrap();

    // Enter confirms a valid rule, and reopening it for editing starts caret at end
    view.update(vcx, |app, _, cx| app.show_add_cond_format(cx))
        .unwrap();
    type_text(vcx, "=A1>0 -> bold");
    vcx.simulate_keystrokes("enter");
    let rule_id = view
        .read_with(vcx, |app, cx| {
            assert_eq!(app.mode, crate::mode::Mode::Navigation);
            assert_eq!(app.sheet(cx).cond_formats.len(), 1);
            app.sheet(cx).cond_formats.iter().next().unwrap().id
        })
        .unwrap();

    view.update(vcx, |app, _, cx| app.edit_cf_rule(rule_id, cx))
        .unwrap();
    view.read_with(vcx, |app, _| {
        assert_eq!(app.mode, crate::mode::Mode::AddCondFormat);
        assert_eq!(app.cf_input_cursor, app.cf_input.len());
    })
    .unwrap();
}

/// #173: When a conditional-format rule is much wider than the input box,
/// the rendered caret must remain inside the visible input bounds at the end,
/// after moving Left across the viewport to edit near the start, and after
/// moving Right back across the viewport.
#[gpui::test]
fn cond_format_rule_input_keeps_caret_visible_for_wide_rule(cx: &mut TestAppContext) {
    use gpui::{KeyDownEvent, Keystroke, Modifiers, VisualTestContext};

    let view = setup(cx);
    let mut vcx = VisualTestContext::from_window(view.into(), cx);
    let vcx = &mut vcx;

    let type_text = |vcx: &mut VisualTestContext, text: &str| {
        for ch in text.chars() {
            let s = ch.to_string();
            let key = if ch == ' ' { "space".to_string() } else { s.clone() };
            vcx.simulate_event(KeyDownEvent {
                keystroke: Keystroke {
                    modifiers: Modifiers::none(),
                    key,
                    key_char: Some(s),
                },
                is_held: false,
                prefer_character_input: false,
            });
        }
    };

    let assert_caret_inside_input = |vcx: &mut VisualTestContext, label: &str| {
        vcx.run_until_parked();
        let input = vcx
            .debug_bounds("conditional-format-rule-input")
            .expect("input bounds");
        let caret = vcx
            .debug_bounds("conditional-format-rule-caret")
            .expect("caret bounds");
        assert!(
            caret.left() >= input.left() && caret.right() <= input.right(),
            "{label}: caret {caret:?} must lie within input {input:?}"
        );
        (input, caret)
    };

    // ~130-char rule (>2x wider than the ~488px monospace input box).
    let long_predicate =
        "=AND(A1>100, B1>200, C1>300, D1>400, E1>500, F1>600, G1>700, H1>800, I1>900, J1>1000)";
    let long_rule = format!("{long_predicate} -> bold, fg=#B71C1C, bg=#FDE2E2");

    // Create the rule and reopen it for editing so the caret starts at the end.
    view.update(vcx, |app, window, cx| {
        window.focus(&app.focus_handle, cx);
        app.show_add_cond_format(cx);
    })
    .unwrap();
    type_text(vcx, &long_rule);
    vcx.simulate_keystrokes("enter");
    let rule_id = view
        .read_with(vcx, |app, cx| {
            assert_eq!(app.mode, crate::mode::Mode::Navigation);
            app.sheet(cx).cond_formats.iter().next().unwrap().id
        })
        .unwrap();

    view.update(vcx, |app, _, cx| app.edit_cf_rule(rule_id, cx))
        .unwrap();
    let initial_text = view
        .read_with(vcx, |app, _| {
            assert_eq!(app.mode, crate::mode::Mode::AddCondFormat);
            assert_eq!(app.cf_input_cursor, app.cf_input.len());
            app.cf_input.clone()
        })
        .unwrap();
    let char_len = initial_text.chars().count();
    assert!(char_len > 110, "expected wide rule, got {char_len} chars");

    // 1. Caret at end of wide rule must be inside visible input bounds.
    assert_caret_inside_input(vcx, "open at end");

    // 2. Move Left across the entire viewport to just after "=AND(A1>".
    let target_prefix = "=AND(A1>";
    let steps_left = char_len - target_prefix.chars().count();
    for _ in 0..steps_left {
        vcx.simulate_keystrokes("left");
    }
    assert_caret_inside_input(vcx, "after crossing viewport left");

    // Edit there: insert '9' and delete the '1' right after? Or insert '9' then backspace.
    // Let's change "100" -> "900": Right x1 (past '1'), Backspace (removes '1'), type '9'.
    vcx.simulate_keystrokes("right backspace");
    type_text(vcx, "9");
    let expected_after_edit = initial_text.replacen("A1>100", "A1>900", 1);
    view.read_with(vcx, |app, _| {
        assert_eq!(app.cf_input, expected_after_edit);
        assert_eq!(app.cf_input_cursor, "=AND(A1>9".len());
    })
    .unwrap();
    assert_caret_inside_input(vcx, "after editing near start");

    // 3. Move Right back across the viewport to the end: caret must stay visible.
    let steps_right = expected_after_edit.chars().count() - "=AND(A1>9".chars().count();
    for _ in 0..steps_right {
        vcx.simulate_keystrokes("right");
    }
    view.read_with(vcx, |app, _| {
        assert_eq!(app.cf_input_cursor, app.cf_input.len());
    })
    .unwrap();
    assert_caret_inside_input(vcx, "after crossing viewport right back to end");
}

/// #173: Compact Format row creates a rule from `=A1<0` + Bold + Red text
/// without `->` syntax, keeps focus/caret in the dialog, saves and reopens it,
/// adds and clears fill independently, and discards changes on Cancel.
#[gpui::test]
fn cond_format_format_row_creates_reopens_edits_and_cancels_without_syntax(
    cx: &mut TestAppContext,
) {
    use gpui::{KeyDownEvent, Keystroke, Modifiers, VisualTestContext};
    use visigrid_engine::cond_format::CondStyle;

    let view = setup(cx);
    let mut vcx = VisualTestContext::from_window(view.into(), cx);
    let vcx = &mut vcx;

    let type_text = |vcx: &mut VisualTestContext, text: &str| {
        for ch in text.chars() {
            let s = ch.to_string();
            let key = if ch == ' ' { "space".to_string() } else { s.clone() };
            vcx.simulate_event(KeyDownEvent {
                keystroke: Keystroke {
                    modifiers: Modifiers::none(),
                    key,
                    key_char: Some(s),
                },
                is_held: false,
                prefer_character_input: false,
            });
        }
    };

    let click_selector = |vcx: &mut VisualTestContext, selector: &'static str| {
        vcx.run_until_parked();
        let center = vcx
            .debug_bounds(selector)
            .unwrap_or_else(|| panic!("missing debug_bounds({selector})"))
            .center();
        vcx.simulate_click(center, Modifiers::none());
        vcx.run_until_parked();
    };

    // Populate A1=-5 (matches =A1<0) and A2=10 (does not match), select A1:A2.
    view.update(vcx, |app, window, cx| {
        window.focus(&app.focus_handle, cx);
        app.wb_mut(cx, |wb| {
            wb.set_cell_value_tracked(0, 0, 0, "-5");
            wb.set_cell_value_tracked(0, 1, 0, "10");
        });
        app.view_state.set_range((0, 0), (1, 0));
        app.show_add_cond_format(cx);
    })
    .unwrap();
    vcx.run_until_parked();

    // Enter formula without `->` syntax, then choose Bold + Dark Red text.
    type_text(vcx, "=A1<0");
    click_selector(vcx, "cf-format-bold");
    click_selector(vcx, "cf-format-text-color");
    click_selector(vcx, "cf-color-std-0"); // Dark Red #C00000

    // Sample preview and text-clear button exist; fill-clear does not.
    assert!(vcx.debug_bounds("cf-format-preview").is_some());
    assert!(vcx.debug_bounds("cf-format-text-clear").is_some());
    assert!(vcx.debug_bounds("cf-format-fill-clear").is_none());

    // Clicking controls must keep focus in the dialog: arrows move the rule
    // caret rather than the underlying grid selection.
    vcx.simulate_keystrokes("left right");
    vcx.run_until_parked();
    view.read_with(vcx, |app, _| {
        assert_eq!(app.selection_range(), ((0, 0), (1, 0)));
        assert_eq!(app.cf_input, "=A1<0");
        assert_eq!(app.cf_input_cursor, "=A1<0".len());
        assert_eq!(app.cf_preview_matches, Some((1, 2)));
        assert!(app.cf_input_error.is_none());
    })
    .unwrap();

    // Confirm with Enter and verify saved rule.
    vcx.simulate_keystrokes("enter");
    vcx.run_until_parked();
    let rule_id = view
        .read_with(vcx, |app, cx| {
            assert_eq!(app.mode, crate::mode::Mode::Navigation);
            let rules: Vec<_> = app.sheet(cx).cond_formats.iter().collect();
            assert_eq!(rules.len(), 1);
            assert_eq!(rules[0].predicate, "=A1<0");
            match &rules[0].style {
                CondStyle::Inline(ov) => {
                    assert_eq!(ov.bold, Some(true));
                    assert_eq!(ov.font_color, Some(Some([192, 0, 0, 255])));
                    assert_eq!(ov.background_color, None);
                }
                other => panic!("expected Inline style, got {other:?}"),
            }
            rules[0].id
        })
        .unwrap();

    // Reopen saved rule, add a fill color, verify text & fill stay in sync,
    // then clear the fill color independently.
    view.update(vcx, |app, _, cx| app.edit_cf_rule(rule_id, cx))
        .unwrap();
    click_selector(vcx, "cf-format-fill-color");
    click_selector(vcx, "cf-color-std-3"); // Yellow #FFFF00
    assert!(vcx.debug_bounds("cf-format-fill-clear").is_some());
    view.read_with(vcx, |app, _| {
        assert!(app.cf_input.contains("bg=#FFFF00"), "cf_input={}", app.cf_input);
        assert!(app.cf_input.contains("fg=#C00000"), "cf_input={}", app.cf_input);
        assert!(app.cf_input.contains("bold"), "cf_input={}", app.cf_input);
    })
    .unwrap();

    click_selector(vcx, "cf-format-fill-clear");
    assert!(vcx.debug_bounds("cf-format-fill-clear").is_none());
    assert!(vcx.debug_bounds("cf-format-text-clear").is_some());
    view.read_with(vcx, |app, _| {
        assert!(!app.cf_input.contains("bg="), "cf_input={}", app.cf_input);
        assert!(app.cf_input.contains("fg=#C00000"), "cf_input={}", app.cf_input);
        assert!(app.cf_input.contains("bold"), "cf_input={}", app.cf_input);
    })
    .unwrap();

    // Add a fill again and Cancel with Escape: saved rule must remain unchanged.
    click_selector(vcx, "cf-format-fill-color");
    click_selector(vcx, "cf-color-std-4");
    vcx.simulate_keystrokes("escape");
    vcx.run_until_parked();
    view.read_with(vcx, |app, cx| {
        assert_eq!(app.mode, crate::mode::Mode::Navigation);
        let rule = app.sheet(cx).cond_formats.get(rule_id).unwrap();
        match &rule.style {
            CondStyle::Inline(ov) => {
                assert_eq!(ov.bold, Some(true));
                assert_eq!(ov.font_color, Some(Some([192, 0, 0, 255])));
                assert_eq!(ov.background_color, None);
            }
            other => panic!("Cancel must preserve saved rule, got {other:?}"),
        }
    })
    .unwrap();
}

/// #173: Confirming an existing rule without edits preserves Named presets
/// (e.g. `red` -> Error), Inline styles, and `like(ref)` snapshots verbatim.
/// Customizing a rule via Format controls preserves unrelated attributes and
/// materializes presets only on edit.
#[gpui::test]
fn cond_format_format_row_preserves_presets_like_and_unrelated_attributes(
    cx: &mut TestAppContext,
) {
    use gpui::{KeyDownEvent, Keystroke, Modifiers, VisualTestContext};
    use visigrid_engine::cell::CellStyle;
    use visigrid_engine::cond_format::CondStyle;

    let view = setup(cx);
    let mut vcx = VisualTestContext::from_window(view.into(), cx);
    let vcx = &mut vcx;

    let type_text = |vcx: &mut VisualTestContext, text: &str| {
        for ch in text.chars() {
            let s = ch.to_string();
            let key = if ch == ' ' { "space".to_string() } else { s.clone() };
            vcx.simulate_event(KeyDownEvent {
                keystroke: Keystroke {
                    modifiers: Modifiers::none(),
                    key,
                    key_char: Some(s),
                },
                is_held: false,
                prefer_character_input: false,
            });
        }
    };

    let click_selector = |vcx: &mut VisualTestContext, selector: &'static str| {
        vcx.run_until_parked();
        let center = vcx
            .debug_bounds(selector)
            .unwrap_or_else(|| panic!("missing debug_bounds({selector})"))
            .center();
        vcx.simulate_click(center, Modifiers::none());
        vcx.run_until_parked();
    };

    // Format Z1 with italic + blue text for like(Z1).
    view.update(vcx, |app, window, cx| {
        window.focus(&app.focus_handle, cx);
        app.wb_mut(cx, |wb| {
            let mut fmt = wb.sheet(0).unwrap().get_format(0, 25);
            fmt.italic = true;
            fmt.font_color = Some([0, 112, 192, 255]);
            wb.sheet_mut(0).unwrap().set_format(0, 25, fmt);
        });
    })
    .unwrap();

    // Add 3 rules via typed syntax: preset `red`, inline italic+fill, like(Z1).
    for rule_text in [
        "=A1<0 -> red",
        "=A1>0 -> italic, bg=#FDE2E2",
        "=A1=0 -> like(Z1)",
    ] {
        view.update(vcx, |app, _, cx| app.show_add_cond_format(cx))
            .unwrap();
        type_text(vcx, rule_text);
        vcx.simulate_keystrokes("enter");
        vcx.run_until_parked();
    }

    // Clear Z1's format to verify reopening like(Z1) preserves its snapshot.
    view.update(vcx, |app, _, cx| {
        app.wb_mut(cx, |wb| {
            wb.sheet_mut(0)
                .unwrap()
                .set_format(0, 25, Default::default());
        });
    })
    .unwrap();

    let before_rules: Vec<_> = view
        .read_with(vcx, |app, cx| app.sheet(cx).cond_formats.iter().cloned().collect())
        .unwrap();
    assert_eq!(before_rules.len(), 3);
    assert_eq!(before_rules[0].style, CondStyle::Named(CellStyle::Error));
    assert!(matches!(before_rules[1].style, CondStyle::Inline(_)));
    assert!(matches!(before_rules[2].style, CondStyle::Like { .. }));

    // Reopen each rule and confirm without edits: everything preserved verbatim.
    for rule in &before_rules {
        view.update(vcx, |app, _, cx| app.edit_cf_rule(rule.id, cx))
            .unwrap();
        vcx.simulate_keystrokes("enter");
        vcx.run_until_parked();
    }
    let after_noop: Vec<_> = view
        .read_with(vcx, |app, cx| app.sheet(cx).cond_formats.iter().cloned().collect())
        .unwrap();
    assert_eq!(after_noop, before_rules);

    // Edit the inline (italic + fill) rule: toggling Bold preserves italic & fill.
    let inline_id = before_rules[1].id;
    view.update(vcx, |app, _, cx| app.edit_cf_rule(inline_id, cx))
        .unwrap();
    click_selector(vcx, "cf-format-bold");
    vcx.simulate_keystrokes("enter");
    vcx.run_until_parked();
    view.read_with(vcx, |app, cx| {
        let rule = app.sheet(cx).cond_formats.get(inline_id).unwrap();
        match &rule.style {
            CondStyle::Inline(ov) => {
                assert_eq!(ov.bold, Some(true));
                assert_eq!(ov.italic, Some(true));
                assert_eq!(ov.background_color, Some(Some([0xFD, 0xE2, 0xE2, 255])));
            }
            other => panic!("expected Inline with bold+italic+fill, got {other:?}"),
        }
    })
    .unwrap();

    // Edit the Named(Error) preset: toggling Bold converts to explicit Inline
    // while preserving Error's canonical text color, fill color, and borders.
    let preset_id = before_rules[0].id;
    view.update(vcx, |app, _, cx| app.edit_cf_rule(preset_id, cx))
        .unwrap();
    click_selector(vcx, "cf-format-bold");
    vcx.simulate_keystrokes("enter");
    vcx.run_until_parked();
    view.read_with(vcx, |app, cx| {
        let rule = app.sheet(cx).cond_formats.get(preset_id).unwrap();
        let mut expected = CellStyle::Error.resolved();
        expected.bold = Some(true);
        assert_eq!(rule.style, CondStyle::Inline(expected));
    })
    .unwrap();
}

/// #173: Quoted `->` inside a formula string (including Excel-style escaped
/// quotes `""`) must not be mistaken for the rule/style delimiter by either
/// parsing or Format-control edits.
#[gpui::test]
fn cond_format_quoted_arrow_formula_and_escaped_quotes_are_not_truncated(
    cx: &mut TestAppContext,
) {
    use gpui::{KeyDownEvent, Keystroke, Modifiers, VisualTestContext};
    use visigrid_engine::cond_format::CondStyle;

    let view = setup(cx);
    let mut vcx = VisualTestContext::from_window(view.into(), cx);
    let vcx = &mut vcx;

    let type_text = |vcx: &mut VisualTestContext, text: &str| {
        for ch in text.chars() {
            let s = ch.to_string();
            let key = if ch == ' ' { "space".to_string() } else { s.clone() };
            vcx.simulate_event(KeyDownEvent {
                keystroke: Keystroke {
                    modifiers: Modifiers::none(),
                    key,
                    key_char: Some(s),
                },
                is_held: false,
                prefer_character_input: false,
            });
        }
    };

    let click_selector = |vcx: &mut VisualTestContext, selector: &'static str| {
        vcx.run_until_parked();
        let center = vcx
            .debug_bounds(selector)
            .unwrap_or_else(|| panic!("missing debug_bounds({selector})"))
            .center();
        vcx.simulate_click(center, Modifiers::none());
        vcx.run_until_parked();
    };

    // Case 1: `=A1="->"` + click Bold -> save preserves exact predicate.
    view.update(vcx, |app, window, cx| {
        window.focus(&app.focus_handle, cx);
        app.show_add_cond_format(cx);
    })
    .unwrap();
    type_text(vcx, r#"=A1="->""#);
    click_selector(vcx, "cf-format-bold");
    vcx.simulate_keystrokes("enter");
    vcx.run_until_parked();
    view.read_with(vcx, |app, cx| {
        assert_eq!(app.mode, crate::mode::Mode::Navigation);
        let rules: Vec<_> = app.sheet(cx).cond_formats.iter().collect();
        assert_eq!(rules.len(), 1);
        assert_eq!(rules[0].predicate, r#"=A1="->""#);
        match &rules[0].style {
            CondStyle::Inline(ov) => assert_eq!(ov.bold, Some(true)),
            other => panic!("expected Inline bold, got {other:?}"),
        }
    })
    .unwrap();

    // Case 2: Quoted arrow with Excel-style escaped quotes followed by a real
    // style suffix `-> italic`, then click Bold -> both italic and bold kept.
    view.update(vcx, |app, _, cx| app.show_add_cond_format(cx))
        .unwrap();
    type_text(vcx, r#"=A1="say ""->"" hi" -> italic"#);
    click_selector(vcx, "cf-format-bold");
    vcx.simulate_keystrokes("enter");
    vcx.run_until_parked();
    view.read_with(vcx, |app, cx| {
        assert_eq!(app.mode, crate::mode::Mode::Navigation);
        let rules: Vec<_> = app.sheet(cx).cond_formats.iter().collect();
        assert_eq!(rules.len(), 2);
        assert_eq!(rules[1].predicate, r#"=A1="say ""->"" hi""#);
        match &rules[1].style {
            CondStyle::Inline(ov) => {
                assert_eq!(ov.bold, Some(true));
                assert_eq!(ov.italic, Some(true));
            }
            other => panic!("expected Inline bold+italic, got {other:?}"),
        }
    })
    .unwrap();

    // Case 3: Single-quoted sheet name (with doubled apostrophe) and bracketed
    // structured reference containing `->` + click Bold -> save preserves exact predicate.
    for (idx, formula) in [
        "='Sales->West'!A1>0",
        "='O''Brien->West'!A1>0",
        "=SUM(Sales[Cost->Price])>0",
    ]
    .into_iter()
    .enumerate()
    {
        view.update(vcx, |app, _, cx| app.show_add_cond_format(cx))
            .unwrap();
        type_text(vcx, formula);
        click_selector(vcx, "cf-format-bold");
        vcx.simulate_keystrokes("enter");
        vcx.run_until_parked();
        view.read_with(vcx, |app, cx| {
            assert_eq!(app.mode, crate::mode::Mode::Navigation);
            let rules: Vec<_> = app.sheet(cx).cond_formats.iter().collect();
            assert_eq!(rules.len(), 3 + idx);
            assert_eq!(rules[2 + idx].predicate, formula);
            match &rules[2 + idx].style {
                CondStyle::Inline(ov) => assert_eq!(ov.bold, Some(true)),
                other => panic!("expected Inline bold for {formula}, got {other:?}"),
            }
        })
        .unwrap();
    }
}

/// #173: Clicking Bold while the predicate is incomplete (`=A1< -> italic`)
/// must preserve `italic` so finishing the predicate yields both bold and
/// italic. An invalid/incomplete style suffix must never be overwritten from
/// cached state.
#[gpui::test]
fn cond_format_incomplete_predicate_and_invalid_style_preserve_typed_text(
    cx: &mut TestAppContext,
) {
    use gpui::{KeyDownEvent, Keystroke, Modifiers, VisualTestContext};
    use visigrid_engine::cond_format::CondStyle;

    let view = setup(cx);
    let mut vcx = VisualTestContext::from_window(view.into(), cx);
    let vcx = &mut vcx;

    let type_text = |vcx: &mut VisualTestContext, text: &str| {
        for ch in text.chars() {
            let s = ch.to_string();
            let key = if ch == ' ' { "space".to_string() } else { s.clone() };
            vcx.simulate_event(KeyDownEvent {
                keystroke: Keystroke {
                    modifiers: Modifiers::none(),
                    key,
                    key_char: Some(s),
                },
                is_held: false,
                prefer_character_input: false,
            });
        }
    };

    let click_selector = |vcx: &mut VisualTestContext, selector: &'static str| {
        vcx.run_until_parked();
        let center = vcx
            .debug_bounds(selector)
            .unwrap_or_else(|| panic!("missing debug_bounds({selector})"))
            .center();
        vcx.simulate_click(center, Modifiers::none());
        vcx.run_until_parked();
    };

    // Case 1: Type `=A1< -> italic`, click Bold, finish predicate as `=A1<0`, save.
    view.update(vcx, |app, window, cx| {
        window.focus(&app.focus_handle, cx);
        app.show_add_cond_format(cx);
    })
    .unwrap();
    type_text(vcx, "=A1< -> italic");
    click_selector(vcx, "cf-format-bold");

    // Move caret to immediately after `=A1<` and type `0`.
    let steps_left = view
        .read_with(vcx, |app, _| {
            assert!(app.cf_input.contains("italic"), "italic lost: {}", app.cf_input);
            assert!(app.cf_input.contains("bold"), "bold missing: {}", app.cf_input);
            app.cf_input[..app.cf_input_cursor].chars().count() - "=A1<".chars().count()
        })
        .unwrap();
    for _ in 0..steps_left {
        vcx.simulate_keystrokes("left");
    }
    type_text(vcx, "0");
    vcx.simulate_keystrokes("enter");
    vcx.run_until_parked();
    view.read_with(vcx, |app, cx| {
        assert_eq!(app.mode, crate::mode::Mode::Navigation);
        let rules: Vec<_> = app.sheet(cx).cond_formats.iter().collect();
        assert_eq!(rules.len(), 1);
        assert_eq!(rules[0].predicate, "=A1<0");
        match &rules[0].style {
            CondStyle::Inline(ov) => {
                assert_eq!(ov.bold, Some(true));
                assert_eq!(ov.italic, Some(true));
            }
            other => panic!("expected Inline bold+italic, got {other:?}"),
        }
    })
    .unwrap();

    // Case 2: Invalid style suffix (`=A1<0 -> bogus`) + click Bold must keep
    // user's text intact and surface feedback rather than overwriting from cache.
    view.update(vcx, |app, _, cx| app.show_add_cond_format(cx))
        .unwrap();
    type_text(vcx, "=A1<0 -> warning");
    // Now turn warning into an invalid style suffix.
    type_text(vcx, "xyz");
    click_selector(vcx, "cf-format-bold");
    view.read_with(vcx, |app, _| {
        assert_eq!(app.cf_input, "=A1<0 -> warningxyz");
        assert!(app.cf_input_error.is_some(), "expected style error feedback");
    })
    .unwrap();
}

/// Issue #234: the decimal-separator preference changes what cells show and
/// how typed numbers are read; the stored value never changes.
#[gpui::test]
fn decimal_separator_setting_changes_display_and_typed_numbers(cx: &mut TestAppContext) {
    use crate::settings::{NumberLocaleSetting, Setting, SettingsStore};
    use visigrid_engine::cell::{CellValue, NumberFormat};
    let set = |cx: &mut TestAppContext, value: NumberLocaleSetting| {
        cx.update(|cx| {
            cx.global_mut::<SettingsStore>().user_settings_mut().editing.number_locale = Setting::Value(value);
        });
    };
    let view = setup(cx);
    set(cx, NumberLocaleSetting::Comma);
    view.update(cx, |app, _, cx| {
        let number = |app: &Spreadsheet, cx: &gpui::App, row, col| match app.sheet(cx).get_cell(row, col).value {
            CellValue::Number(n) => Some(n),
            _ => None,
        };

        // Typed with a decimal comma: 1,5 is 1.5, 1.234,56 is 1234.56.
        app.select_cell(0, 0, false, cx);
        app.start_edit(cx);
        app.edit_value = "1,5".into();
        app.confirm_edit(cx);
        assert_eq!(number(app, cx, 0, 0), Some(1.5));
        assert_eq!(app.sheet(cx).get_raw(0, 0), "1.5", "stored input stays invariant");
        app.select_cell(1, 0, false, cx);
        app.start_edit(cx);
        app.edit_value = "1.234,56".into();
        app.confirm_edit(cx);
        assert_eq!(number(app, cx, 1, 0), Some(1234.56));

        // Editing shows the comma, and committing it unchanged is a no-op.
        let entries = app.history.display_entries().len();
        app.select_cell(0, 0, false, cx);
        app.start_edit(cx);
        assert_eq!(app.edit_value, "1,5");
        app.confirm_edit(cx);
        assert_eq!(number(app, cx, 0, 0), Some(1.5));
        assert_eq!(app.history.display_entries().len(), entries, "an unchanged commit records nothing");

        // 1.5 is not a number with a decimal comma: it stays text, through undo and redo.
        app.select_cell(2, 0, false, cx);
        app.start_edit(cx);
        app.edit_value = "1.5".into();
        app.confirm_edit(cx);
        assert!(matches!(app.sheet(cx).get_cell(2, 0).value, CellValue::Text(ref t) if t == "1.5"));
        app.undo(cx);
        assert_eq!(app.sheet(cx).get_raw(2, 0), "");
        app.redo(cx);
        assert!(matches!(app.sheet(cx).get_cell(2, 0).value, CellValue::Text(ref t) if t == "1.5"));

        // The grid shows the comma convention for a number format.
        app.with_active_sheet_mut(cx, |s| s.set_number_format(1, 0, NumberFormat::number(2)));
        let locale = crate::settings::number_locale(cx);
        assert_eq!(app.sheet(cx).get_formatted_display_locale(1, 0, locale), "1.234,56");
        assert_eq!(app.sheet(cx).get_edit_text(1, 0, locale), "1234,56");
    })
    .unwrap();

    set(cx, NumberLocaleSetting::Point);
    view.update(cx, |app, _, cx| {
        let locale = crate::settings::number_locale(cx);
        assert_eq!(app.sheet(cx).get_formatted_display_locale(1, 0, locale), "1,234.56");
        assert_eq!(app.sheet(cx).get_edit_text(1, 0, locale), "1234.56");
        // With the point, 1,5 keeps its old meaning: not a number.
        app.select_cell(3, 0, false, cx);
        app.start_edit(cx);
        app.edit_value = "1,5".into();
        app.confirm_edit(cx);
        assert!(matches!(app.sheet(cx).get_cell(3, 0).value, CellValue::Text(_)));
    })
    .unwrap();
}
