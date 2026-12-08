use std::path::PathBuf;

use crate::{app::Spreadsheet, mode::Mode, theme::TokenKey, ui::modal_overlay};
use gpui::prelude::FluentBuilder;
use gpui::*;
use visigrid_io::xlsx::ImportOptions;
use visigrid_io::xlsx_crypto::Zeroizing;

/// In-memory state for opening a password-protected Excel workbook.
/// Cancelling drops and wipes the input. Confirming moves it to the import task.
pub struct PasswordPromptState {
    pub path: PathBuf,
    pub filename: String,
    pub options: ImportOptions,
    pub restore_sheet: Option<usize>,
    pub input: Zeroizing<String>,
    pub error: Option<String>,
    pub show_password: bool,
}

impl PasswordPromptState {
    pub fn new(
        path: PathBuf,
        filename: String,
        mut options: ImportOptions,
        restore_sheet: Option<usize>,
        error: Option<String>,
    ) -> Self {
        options.password = None;
        Self {
            path,
            filename,
            options,
            restore_sheet,
            input: Zeroizing::new(String::new()),
            error,
            show_password: false,
        }
    }
}

/// A new password for an Excel export (#184): typed twice, held only in
/// memory. Cancelling drops and wipes both fields.
pub struct NewExcelPasswordState {
    pub(crate) path: PathBuf,
    pub(crate) review: crate::xlsx_export::ExportReview,
    pub password: Zeroizing<String>,
    pub confirm: Zeroizing<String>,
    /// Typing goes to the confirmation field.
    pub confirm_focused: bool,
    pub show_password: bool,
    pub error: Option<String>,
}

impl NewExcelPasswordState {
    pub(crate) fn new(path: PathBuf, review: crate::xlsx_export::ExportReview) -> Self {
        Self {
            path,
            review,
            password: Zeroizing::new(String::new()),
            confirm: Zeroizing::new(String::new()),
            confirm_focused: false,
            show_password: false,
            error: None,
        }
    }

    fn field_mut(&mut self) -> &mut Zeroizing<String> {
        if self.confirm_focused { &mut self.confirm } else { &mut self.password }
    }

    /// Why the password can't be used yet, if it can't. Excel's limit is 255
    /// UTF-16 code units, the same check `encrypt_ooxml` makes.
    pub(crate) fn problem(&self) -> Option<&'static str> {
        if self.password.is_empty() {
            Some("Enter a password.")
        } else if self.password.encode_utf16().count() > 255 {
            Some("Use 255 characters or fewer.")
        } else if self.password.as_str() != self.confirm.as_str() {
            Some("The two passwords don't match.")
        } else {
            None
        }
    }
}

impl Spreadsheet {
    pub(crate) fn show_new_excel_password(
        &mut self,
        path: PathBuf,
        review: crate::xlsx_export::ExportReview,
        window: &mut Window,
        cx: &mut Context<Self>,
    ) {
        self.excel_new_password = Some(NewExcelPasswordState::new(path, review));
        self.mode = Mode::ExcelNewPassword;
        window.focus(&self.focus_handle, cx);
        cx.notify();
    }

    pub(crate) fn cancel_new_excel_password(&mut self, cx: &mut Context<Self>) {
        self.excel_new_password = None;
        if self.mode == Mode::ExcelNewPassword {
            self.mode = Mode::Navigation;
        }
        self.status_message = Some("Export cancelled".to_string());
        cx.notify();
    }

    pub(crate) fn confirm_new_excel_password(&mut self, cx: &mut Context<Self>) {
        let Some(state) = &mut self.excel_new_password else { return };
        if let Some(problem) = state.problem() {
            // Put the cursor where the fix goes: a mismatch is retyped in the
            // confirmation field, anything else in the password field.
            let mismatch = !state.password.is_empty() && state.password.encode_utf16().count() <= 255;
            if mismatch {
                state.confirm = Zeroizing::new(String::new());
            }
            state.confirm_focused = mismatch;
            state.error = Some(problem.to_string());
            cx.notify();
            return;
        }
        let Some(state) = self.excel_new_password.take() else { return };
        if self.mode == Mode::ExcelNewPassword {
            self.mode = Mode::Navigation;
        }
        let NewExcelPasswordState { path, review, password, .. } = state;
        self.write_reviewed_xlsx(&path, &review, crate::file_ops::ExcelProtection::NewPassword(password), cx);
    }

    pub(crate) fn new_excel_password_insert(&mut self, text: &str, cx: &mut Context<Self>) {
        if let Some(state) = &mut self.excel_new_password {
            state.field_mut().push_str(text);
            state.error = None;
            cx.notify();
        }
    }

    pub(crate) fn new_excel_password_backspace(&mut self, cx: &mut Context<Self>) {
        if let Some(state) = &mut self.excel_new_password {
            state.field_mut().pop();
            state.error = None;
            cx.notify();
        }
    }

    pub(crate) fn new_excel_password_switch_field(&mut self, cx: &mut Context<Self>) {
        if let Some(state) = &mut self.excel_new_password {
            state.confirm_focused = !state.confirm_focused;
            cx.notify();
        }
    }

    pub(crate) fn new_excel_password_toggle_visibility(&mut self, cx: &mut Context<Self>) {
        if let Some(state) = &mut self.excel_new_password {
            state.show_password = !state.show_password;
            cx.notify();
        }
    }

    pub(crate) fn show_password_prompt(
        &mut self,
        path: PathBuf,
        filename: String,
        options: ImportOptions,
        restore_sheet: Option<usize>,
        error: Option<String>,
        cx: &mut Context<Self>,
    ) {
        self.password_prompt = Some(PasswordPromptState::new(
            path,
            filename,
            options,
            restore_sheet,
            error,
        ));
        self.mode = Mode::PasswordPrompt;
        cx.notify();
    }

    pub(crate) fn cancel_password_prompt(&mut self, cx: &mut Context<Self>) {
        self.password_prompt = None;
        if self.mode == Mode::PasswordPrompt {
            self.mode = Mode::Navigation;
        }
        self.status_message = Some("Cancelled opening password-protected workbook".to_string());
        cx.notify();
    }

    pub(crate) fn confirm_password_prompt(&mut self, cx: &mut Context<Self>) {
        let Some(state) = self.password_prompt.take() else {
            return;
        };
        if self.mode == Mode::PasswordPrompt {
            self.mode = Mode::Navigation;
        }
        let mut options = state.options;
        options.password = Some(state.input);
        if let Some(restore_sheet) = state.restore_sheet {
            self.start_excel_import_with_options(&state.path, options, restore_sheet, cx);
        } else {
            self.start_excel_import_with_password(&state.path, options, cx);
        }
    }

    pub(crate) fn password_prompt_insert_char(&mut self, c: char, cx: &mut Context<Self>) {
        if let Some(state) = &mut self.password_prompt {
            state.input.push(c);
            state.error = None;
            cx.notify();
        }
    }

    pub(crate) fn password_prompt_backspace(&mut self, cx: &mut Context<Self>) {
        if let Some(state) = &mut self.password_prompt {
            state.input.pop();
            state.error = None;
            cx.notify();
        }
    }

    pub(crate) fn password_prompt_toggle_visibility(&mut self, cx: &mut Context<Self>) {
        if let Some(state) = &mut self.password_prompt {
            state.show_password = !state.show_password;
            cx.notify();
        }
    }
}

pub fn render_password_dialog(
    app: &Spreadsheet,
    cx: &mut Context<Spreadsheet>,
) -> impl IntoElement {
    let text = app.token(TokenKey::TextPrimary);
    let muted = app.token(TokenKey::TextMuted);
    let border = app.token(TokenKey::PanelBorder);
    let accent = app.token(TokenKey::Accent);
    let error_color = app.token(TokenKey::Error);

    let (filename, display_value, empty, error, show_password) = match &app.password_prompt {
        Some(state) => {
            let empty = state.input.is_empty();
            let display = if state.show_password {
                state.input.as_str().to_string()
            } else {
                "\u{2022}".repeat(state.input.chars().count())
            };
            (
                state.filename.clone(),
                display,
                empty,
                state.error.clone(),
                state.show_password,
            )
        }
        None => (String::new(), String::new(), true, None, false),
    };

    let has_error = error.is_some();

    let content = div()
        .w(px(460.0))
        .p_6()
        .bg(app.token(TokenKey::PanelBg))
        .border_1()
        .border_color(border)
        .rounded_md()
        .shadow_lg()
        .flex()
        .flex_col()
        .gap_5()
        .child(
            div()
                .flex()
                .flex_col()
                .gap_2()
                .child(
                    div()
                        .text_size(px(18.0))
                        .font_weight(FontWeight::SEMIBOLD)
                        .text_color(text)
                        .child("Password required"),
                )
                .child(
                    div()
                        .text_size(px(13.0))
                        .text_color(muted)
                        .child(format!(
                            "Enter the password to open {}.",
                            if filename.is_empty() { "this workbook" } else { &filename }
                        )),
                ),
        )
        .child(
            div()
                .flex()
                .flex_col()
                .gap_2()
                .child(
                    div()
                        .flex()
                        .items_center()
                        .justify_between()
                        .child(
                            div()
                                .text_size(px(12.0))
                                .text_color(muted)
                                .child("Password"),
                        )
                        .child(
                            div()
                                .id("password-toggle-visibility")
                                .px_2()
                                .py_1()
                                .rounded_sm()
                                .bg(app.token(TokenKey::EditorBg))
                                .text_size(px(11.0))
                                .text_color(muted)
                                .cursor_pointer()
                                .on_mouse_down(
                                    MouseButton::Left,
                                    cx.listener(|s, _, _, cx| {
                                        cx.stop_propagation();
                                        s.password_prompt_toggle_visibility(cx);
                                    }),
                                )
                                .child(if show_password { "Hide" } else { "Show" }),
                        ),
                )
                .child(
                    div()
                        .id("password-prompt-input")
                        .h(px(44.0))
                        .px_3()
                        .bg(app.token(TokenKey::EditorBg))
                        .border_1()
                        .rounded_sm()
                        .border_color(if has_error { error_color } else { accent })
                        .flex()
                        .items_center()
                        .overflow_hidden()
                        .cursor_text()
                        .on_mouse_down(
                            MouseButton::Left,
                            cx.listener(|s, _, window, cx| {
                                cx.stop_propagation();
                                window.focus(&s.focus_handle, cx);
                            }),
                        )
                        .child(
                            div()
                                .min_w_0()
                                .overflow_hidden()
                                .text_ellipsis()
                                .text_size(px(16.0))
                                .text_color(text)
                                .child(display_value),
                        )
                        .child(div().w(px(1.0)).h(px(18.0)).flex_shrink_0().bg(accent))
                        .when(empty, |s| {
                            s.child(
                                div()
                                    .ml_1()
                                    .text_size(px(14.0))
                                    .text_color(muted)
                                    .child("Enter password"),
                            )
                        }),
                )
                .child(
                    div()
                        .text_size(px(12.0))
                        .text_color(if has_error { error_color } else { muted })
                        .child(error.unwrap_or_else(|| {
                            "Decrypted in memory only. Password is never saved to disk.".to_string()
                        })),
                ),
        )
        .child(
            div()
                .flex()
                .items_center()
                .justify_end()
                .gap_2()
                .child(
                    div()
                        .id("password-prompt-cancel")
                        .px_4()
                        .py_2()
                        .rounded_sm()
                        .border_1()
                        .border_color(border)
                        .text_size(px(13.0))
                        .text_color(text)
                        .cursor_pointer()
                        .on_mouse_down(
                            MouseButton::Left,
                            cx.listener(|s, _, _, cx| {
                                cx.stop_propagation();
                                s.cancel_password_prompt(cx);
                            }),
                        )
                        .child("Cancel"),
                )
                .child(
                    div()
                        .id("password-prompt-confirm")
                        .px_4()
                        .py_2()
                        .rounded_sm()
                        .bg(accent)
                        .text_size(px(13.0))
                        .font_weight(FontWeight::MEDIUM)
                        .text_color(rgb(0xffffff))
                        .cursor_pointer()
                        .on_mouse_down(
                            MouseButton::Left,
                            cx.listener(|s, _, _, cx| {
                                cx.stop_propagation();
                                s.confirm_password_prompt(cx);
                            }),
                        )
                        .child("Open"),
                ),
        );

    modal_overlay("password-prompt-dialog", |s, cx| s.cancel_password_prompt(cx), content, cx)
}

pub(crate) fn render_export_prompt(
    app: &Spreadsheet,
    focused: usize,
    cx: &mut Context<Spreadsheet>,
) -> impl IntoElement {
    use crate::ui::{Button, DialogFrame, DialogSize, dialog_header_simple};
    let text = app.token(TokenKey::TextPrimary);
    let border = app.token(TokenKey::PanelBorder);
    let choices = crate::file_ops::EXCEL_EXPORT_CHOICES;
    let footer = div().flex().justify_end().gap_2().children(
        choices.into_iter().enumerate().map(|(index, (id, label))| {
            let button = Button::new(id, label);
            let button = if index == focused {
                button.primary(app.token(TokenKey::Accent), app.token(TokenKey::TextInverse))
            } else {
                button.secondary(border, text)
            };
            button.on_mouse_down(MouseButton::Left, cx.listener(move |app, _, _, cx| {
                cx.stop_propagation();
                app.finish_excel_export_prompt(index, cx);
            }))
        }),
    );
    let body = div().text_sm().text_color(text).child(
        "This workbook was opened from a password-protected Excel file. Keeping the password protects the exported file with the same password. Change Password protects it with a new one.",
    );
    modal_overlay("excel-export-password", |app, cx| app.finish_excel_export_prompt(crate::file_ops::EXCEL_EXPORT_CANCEL, cx),
        DialogFrame::new(body, app.token(TokenKey::PanelBg), border)
            .size(DialogSize::Lg)
            .header(dialog_header_simple("Keep the Excel password?", text))
            .footer(footer),
        cx,
    )
}

/// One masked password field in the new-password dialog.
fn password_field(
    app: &Spreadsheet,
    id: &'static str,
    label: &'static str,
    value: &str,
    show: bool,
    focused: bool,
    confirm_field: bool,
    cx: &mut Context<Spreadsheet>,
) -> impl IntoElement {
    let text = app.token(TokenKey::TextPrimary);
    let muted = app.token(TokenKey::TextMuted);
    let accent = app.token(TokenKey::Accent);
    let border = app.token(TokenKey::PanelBorder);
    let display = if show { value.to_string() } else { "\u{2022}".repeat(value.chars().count()) };
    div()
        .flex()
        .flex_col()
        .gap_1()
        .child(div().text_size(px(12.0)).text_color(muted).child(label))
        .child(
            div()
                .id(id)
                .h(px(40.0))
                .px_3()
                .bg(app.token(TokenKey::EditorBg))
                .border_1()
                .rounded_sm()
                .border_color(if focused { accent } else { border })
                .flex()
                .items_center()
                .overflow_hidden()
                .cursor_text()
                .on_mouse_down(
                    MouseButton::Left,
                    cx.listener(move |s, _, window, cx| {
                        cx.stop_propagation();
                        if let Some(state) = &mut s.excel_new_password {
                            state.confirm_focused = confirm_field;
                        }
                        window.focus(&s.focus_handle, cx);
                        cx.notify();
                    }),
                )
                .child(
                    div()
                        .min_w_0()
                        .overflow_hidden()
                        .text_ellipsis()
                        .text_size(px(16.0))
                        .text_color(text)
                        .child(display),
                )
                .when(focused, |d| d.child(div().w(px(1.0)).h(px(18.0)).flex_shrink_0().bg(accent))),
        )
}

pub(crate) fn render_new_excel_password(
    app: &Spreadsheet,
    cx: &mut Context<Spreadsheet>,
) -> impl IntoElement {
    use crate::ui::{Button, DialogFrame, DialogSize, dialog_header_simple};
    let text = app.token(TokenKey::TextPrimary);
    let muted = app.token(TokenKey::TextMuted);
    let border = app.token(TokenKey::PanelBorder);
    let error_color = app.token(TokenKey::Error);
    let Some(state) = app.excel_new_password.as_ref() else { return div().into_any_element() };
    let show = state.show_password;
    let body = div()
        .flex()
        .flex_col()
        .gap_3()
        .child(div().text_sm().text_color(text).child(
            "Anyone opening the exported file in Excel or VisiGrid will need this password. It can't be recovered if it's lost.",
        ))
        .child(password_field(app, "new-excel-password", "Password", &state.password, show, !state.confirm_focused, false, cx))
        .child(password_field(app, "new-excel-password-confirm", "Confirm password", &state.confirm, show, state.confirm_focused, true, cx))
        .child(
            div()
                .flex()
                .items_center()
                .justify_between()
                .child(
                    div()
                        .text_size(px(12.0))
                        .text_color(if state.error.is_some() { error_color } else { muted })
                        .child(state.error.clone().unwrap_or_else(|| "Held in memory only. Never saved to disk.".to_string())),
                )
                .child(
                    div()
                        .id("new-excel-password-visibility")
                        .px_2()
                        .py_1()
                        .rounded_sm()
                        .bg(app.token(TokenKey::EditorBg))
                        .text_size(px(11.0))
                        .text_color(muted)
                        .cursor_pointer()
                        .on_mouse_down(
                            MouseButton::Left,
                            cx.listener(|s, _, _, cx| {
                                cx.stop_propagation();
                                s.new_excel_password_toggle_visibility(cx);
                            }),
                        )
                        .child(if show { "Hide" } else { "Show" }),
                ),
        );
    let footer = div()
        .flex()
        .justify_end()
        .gap_2()
        .child(Button::new("new-excel-password-cancel", "Cancel").secondary(border, text).on_mouse_down(
            MouseButton::Left,
            cx.listener(|s, _, _, cx| {
                cx.stop_propagation();
                s.cancel_new_excel_password(cx);
            }),
        ))
        .child(
            Button::new("new-excel-password-export", "Export")
                .primary(app.token(TokenKey::Accent), app.token(TokenKey::TextInverse))
                .on_mouse_down(
                    MouseButton::Left,
                    cx.listener(|s, _, _, cx| {
                        cx.stop_propagation();
                        s.confirm_new_excel_password(cx);
                    }),
                ),
        );
    modal_overlay(
        "excel-new-password",
        |app, cx| app.cancel_new_excel_password(cx),
        DialogFrame::new(body, app.token(TokenKey::PanelBg), border)
            .size(DialogSize::Lg)
            .header(dialog_header_simple("Password for the Excel file", text))
            .footer(footer),
        cx,
    )
    .into_any_element()
}
