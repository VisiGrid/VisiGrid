//! Dates typed or pasted into a cell are stored as dates, as in Excel.
//!
//! `CellValue::from_input` never guesses dates (imports and the CLI rely on
//! that), so a person typing `12/2/2026` used to get text: no date
//! arithmetic, and no date format applied by Format Painter could change how
//! it showed. Entry paths in the app run the text through
//! `parse_date_entry` first, store the serial, and give the cell a date
//! format when its current one would not show a date. The value and the
//! format change undo together.

use gpui::{App, Context};
use visigrid_engine::cell::{parse_date_entry, NumberFormat};

use crate::app::Spreadsheet;
use crate::history::{CellChange, CellFormatPatch, FormatActionKind, UndoAction};

/// Whether a number format already shows a serial as a date.
fn shows_dates(format: &NumberFormat) -> bool {
    match format {
        NumberFormat::Date { .. } | NumberFormat::DateTime => true,
        NumberFormat::Custom(code) => {
            // Ignore [Red]/[$-409] sections and quoted literals, then look
            // for a day or year token.
            let mut plain = String::new();
            let (mut in_bracket, mut in_quote) = (false, false);
            for ch in code.chars() {
                match ch {
                    '"' if !in_bracket => in_quote = !in_quote,
                    '[' if !in_quote => in_bracket = true,
                    ']' if !in_quote => in_bracket = false,
                    c if !in_bracket && !in_quote => plain.push(c.to_ascii_lowercase()),
                    _ => {}
                }
            }
            plain.contains('d') || plain.contains('y')
        }
        _ => false,
    }
}

impl Spreadsheet {
    /// If `text` (typed or pasted by a person) is a date, the value to store
    /// instead (its serial) and the format change the cell needs to show it
    /// as a date, if any.
    pub(crate) fn typed_date_entry(&self, row: usize, col: usize, text: &str, cx: &App) -> Option<(String, Option<CellFormatPatch>)> {
        let (serial, style) = parse_date_entry(text)?;
        let before = self.sheet(cx).get_format(row, col);
        let patch = (!shows_dates(&before.number_format)).then(|| {
            let mut after = before.clone();
            after.number_format = NumberFormat::Date { style };
            CellFormatPatch { remove_cell_on_undo: false, row, col, before, after }
        });
        Some((format!("{}", serial as i64), patch))
    }

    /// Rewrite date text in `changes` to serials, returning the format
    /// changes those cells need.
    pub(crate) fn convert_typed_dates(&self, changes: &mut [CellChange], cx: &App) -> Vec<CellFormatPatch> {
        let mut patches = Vec::new();
        for change in changes.iter_mut() {
            if let Some((stored, patch)) = self.typed_date_entry(change.row, change.col, &change.new_value, cx) {
                change.new_value = stored;
                patches.extend(patch);
            }
        }
        patches
    }

    /// Give cells the date formats from `patches`, and fold the change into
    /// the undo entry recorded since `since` (`History::peek_next_id`).
    pub(crate) fn apply_typed_date_formats(&mut self, since: u64, sheet_index: usize, patches: Vec<CellFormatPatch>, cx: &mut Context<Self>) {
        if patches.is_empty() {
            return;
        }
        let _ = self.with_sheet_mut(sheet_index, cx, |sheet| {
            for patch in &patches {
                sheet.set_format(patch.row, patch.col, patch.after.clone());
            }
        });
        let action = UndoAction::Format {
            sheet_index,
            patches,
            kind: FormatActionKind::NumberFormat,
            description: "Date format".to_string(),
        };
        let live = self.workbook.clone();
        self.history.fold_into_entry_since(live.read(cx), since, action, "Enter date".to_string());
    }

    /// Commit one typed value to a cell with undo: a date is stored as a date.
    pub(crate) fn commit_typed_value(&mut self, row: usize, col: usize, new_value: &str, cx: &mut Context<Self>) {
        let sheet_index = self.sheet_index(cx);
        let old_value = self.sheet(cx).get_raw(row, col);
        let (stored, patch) = self.typed_date_entry(row, col, new_value, cx)
            .unwrap_or_else(|| (new_value.to_string(), None));
        let since = self.history.peek_next_id();
        self.record_change(cx, sheet_index, row, col, old_value, stored.clone());
        self.set_cell_value(row, col, &stored, cx);
        self.apply_typed_date_formats(since, sheet_index, patch.into_iter().collect(), cx);
    }
}

#[cfg(test)]
mod tests {
    use super::shows_dates;
    use visigrid_engine::cell::{DateStyle, NumberFormat};

    #[test]
    fn date_like_formats_are_kept() {
        assert!(shows_dates(&NumberFormat::Date { style: DateStyle::Long }));
        assert!(shows_dates(&NumberFormat::DateTime));
        assert!(shows_dates(&NumberFormat::Custom("mmm d, yyyy".into())));
        assert!(!shows_dates(&NumberFormat::Custom("#,##0.00;[Red]-#,##0.00".into())));
        assert!(!shows_dates(&NumberFormat::Custom("0 \"days\"".into())));
        assert!(!shows_dates(&NumberFormat::General));
        assert!(!shows_dates(&NumberFormat::number(2)));
    }
}

#[cfg(test)]
mod entry_tests {
    use crate::app::Spreadsheet;
    use gpui::{TestAppContext, WindowHandle};
    use visigrid_engine::cell::{date_to_serial, DateStyle, NumberFormat};

    fn setup(cx: &mut TestAppContext) -> WindowHandle<Spreadsheet> {
        cx.update(|cx| {
            crate::settings::init_settings_store(cx);
            crate::load_embedded_fonts(cx);
            cx.set_global(crate::session::SessionManager::new());
            cx.set_global(crate::window_registry::WindowRegistry::new());
            crate::keybindings::register(cx, crate::settings::ModifierStyle::Platform);
        });
        let view = cx.add_window(Spreadsheet::new);
        view.update(cx, |app, window, cx| window.focus(&app.focus_handle, cx)).unwrap();
        view
    }

    /// Type `text` into (row, col) and press Enter through the key handler.
    fn type_into(cx: &mut TestAppContext, view: WindowHandle<Spreadsheet>, row: usize, col: usize, text: &str) {
        view.update(cx, |app, _, cx| {
            app.view_state.set_single_cell((row, col));
            app.start_edit_clear(cx);
            app.edit_value = text.to_string();
            app.edit_cursor = text.len();
        })
        .unwrap();
        cx.simulate_keystrokes(view.into(), "enter");
    }

    fn serial(y: i32, m: u32, d: u32) -> String {
        format!("{}", date_to_serial(y, m, d) as i64)
    }

    #[gpui::test]
    fn typed_dates_become_dates_and_undo_in_one_step(cx: &mut TestAppContext) {
        let view = setup(cx);
        type_into(cx, view, 0, 0, "2026-12-02");
        type_into(cx, view, 1, 0, "12/2/2026");
        type_into(cx, view, 2, 0, "11/5/26");
        view.update(cx, |app, _, cx| {
            let sheet = app.sheet(cx);
            assert_eq!(sheet.get_raw(0, 0), serial(2026, 12, 2));
            assert_eq!(sheet.get_formatted_display(0, 0), "2026-12-02");
            assert_eq!(sheet.get_format(0, 0).number_format, NumberFormat::Date { style: DateStyle::Iso });
            assert_eq!(sheet.get_formatted_display(1, 0), "12/2/2026");
            assert_eq!(sheet.get_raw(2, 0), serial(2026, 11, 5));
            assert_eq!(sheet.get_formatted_display(2, 0), "11/5/2026");

            app.undo(cx);
            let sheet = app.sheet(cx);
            assert_eq!(sheet.get_raw(2, 0), "", "one undo removes the value");
            assert_eq!(sheet.get_format(2, 0).number_format, NumberFormat::General, "and its date format");
            app.redo(cx);
            assert_eq!(app.sheet(cx).get_formatted_display(2, 0), "11/5/2026");
        })
        .unwrap();
    }

    #[gpui::test]
    fn things_that_only_look_like_dates_stay_text(cx: &mut TestAppContext) {
        let view = setup(cx);
        for (row, text) in ["1-2", "1/2", "PN-2026-12", "2/31/2026", "12-2-2026"].iter().enumerate() {
            type_into(cx, view, row, 0, text);
        }
        view.update(cx, |app, _, cx| {
            for (row, text) in ["1-2", "1/2", "PN-2026-12", "2/31/2026", "12-2-2026"].iter().enumerate() {
                assert_eq!(app.sheet(cx).get_raw(row, 0), *text);
                assert_eq!(app.sheet(cx).get_format(row, 0).number_format, NumberFormat::General);
            }
        })
        .unwrap();
    }

    /// The report: Format Painter from a date cell, then a date typed in ISO
    /// form showed as typed. It must take the painted format.
    #[gpui::test]
    fn a_date_typed_into_a_painted_cell_takes_the_painted_format(cx: &mut TestAppContext) {
        let view = setup(cx);
        type_into(cx, view, 11, 10, "11/5/2026");
        view.update(cx, |app, _, cx| {
            app.view_state.set_single_cell((11, 10));
            app.start_format_painter(cx);
            app.view_state.set_single_cell((12, 10));
            app.apply_format_painter(cx);
        })
        .unwrap();
        type_into(cx, view, 12, 10, "2026-12-02");
        view.update(cx, |app, _, cx| {
            let sheet = app.sheet(cx);
            assert_eq!(sheet.get_raw(12, 10), serial(2026, 12, 2));
            assert_eq!(sheet.get_formatted_display(12, 10), "12/2/2026");
            assert_eq!(sheet.get_format(12, 10).number_format, NumberFormat::Date { style: DateStyle::Short });
        })
        .unwrap();
    }

    #[gpui::test]
    fn editing_a_date_shows_the_date_and_keeps_it(cx: &mut TestAppContext) {
        let view = setup(cx);
        type_into(cx, view, 0, 0, "12/2/2026");
        view.update(cx, |app, _, cx| {
            app.view_state.set_single_cell((0, 0));
            app.start_edit(cx);
            assert_eq!(app.edit_value, "12/2/2026");
        })
        .unwrap();
        cx.simulate_keystrokes(view.into(), "enter");
        view.update(cx, |app, _, cx| {
            assert_eq!(app.sheet(cx).get_raw(0, 0), serial(2026, 12, 2));
            assert_eq!(app.sheet(cx).get_formatted_display(0, 0), "12/2/2026");
        })
        .unwrap();
    }

    #[gpui::test]
    fn dates_pasted_from_another_app_become_dates(cx: &mut TestAppContext) {
        let view = setup(cx);
        cx.update(|cx| {
            cx.global_mut::<crate::settings::SettingsStore>()
                .user_settings_mut()
                .editing
                .paste_values_by_default = crate::settings::Setting::Value(false);
        });
        view.update(cx, |app, _, cx| {
            cx.write_to_clipboard(gpui::ClipboardItem::new_string("2026-12-02\tPN-2026-12\n12/3/2026\t7".to_string()));
            app.view_state.set_single_cell((0, 0));
            app.paste(cx);
            let sheet = app.sheet(cx);
            assert_eq!(sheet.get_formatted_display(0, 0), "2026-12-02");
            assert_eq!(sheet.get_raw(0, 1), "PN-2026-12");
            assert_eq!(sheet.get_formatted_display(1, 0), "12/3/2026");
            assert_eq!(sheet.get_raw(1, 1), "7");
            app.undo(cx);
            assert_eq!(app.sheet(cx).get_raw(0, 0), "");
            assert_eq!(app.sheet(cx).get_format(0, 0).number_format, NumberFormat::General);

            cx.write_to_clipboard(gpui::ClipboardItem::new_string("12/4/2026".to_string()));
            app.view_state.set_single_cell((5, 0));
            app.paste_values(cx);
            assert_eq!(app.sheet(cx).get_raw(5, 0), serial(2026, 12, 4));
            assert_eq!(app.sheet(cx).get_formatted_display(5, 0), "12/4/2026");
            app.undo(cx);
            assert_eq!(app.sheet(cx).get_raw(5, 0), "");
            assert_eq!(app.sheet(cx).get_format(5, 0).number_format, NumberFormat::General);
        })
        .unwrap();
    }
}
