//! Conditional-format rule authoring, with live worksheet preview.

use gpui::{prelude::FluentBuilder, *};

use crate::{
    app::Spreadsheet,
    color_palette::{self, rgba_to_hsla, ColorTarget, STANDARD_COLORS},
    cond_format_ui::{effective_cf_override, format_range_label, split_rule_input_at_caret},
    theme::TokenKey,
    ui::modal_overlay,
};

// Inner visible width of the 560px dialog's rule input:
// 560 - 48 (p_6) - 2 (border_1) - 24 (px_3) - 2 (caret width + margin) = 484px.
const RULE_INPUT_VIEWPORT_WIDTH: f32 = 484.0;

pub(crate) fn render_add_cond_format_dialog(
    app: &Spreadsheet,
    window: &mut Window,
    cx: &mut Context<Spreadsheet>,
) -> impl IntoElement {
    let bg = app.token(TokenKey::PanelBg);
    let input_bg = app.token(TokenKey::EditorBg);
    let border = app.token(TokenKey::PanelBorder);
    let text = app.token(TokenKey::TextPrimary);
    let muted = app.token(TokenKey::TextMuted);
    let error_color = app.token(TokenKey::Error);
    let accent = app.token(TokenKey::Accent);
    let editing = app.cf_draft.as_ref().is_some_and(|d| d.editing.is_some());
    let scope = if editing {
        "Edits apply to the full stored rule, including hidden cells."
    } else if app.cf_target.len() > 1 {
        "Highlight visible selected cells. Separate ranges appear as separate rules."
    } else {
        "Highlight selected cells when a rule is true."
    };
    let cursor = app.cf_input_cursor_clamped();
    let (before_caret, after_caret) = split_rule_input_at_caret(&app.cf_input, cursor);
    let scroll_x = if app.cf_input.is_empty() {
        app.cf_input_scroll_x.set(0.0);
        0.0
    } else {
        let shaped = window.text_system().shape_line(
            app.cf_input.clone().into(),
            px(14.0),
            &[TextRun {
                len: app.cf_input.len(),
                font: font("IBM Plex Mono"),
                color: Hsla::default(),
                background_color: None,
                underline: None,
                strikethrough: None,
            }],
            None,
        );
        let caret_x: f32 = shaped.x_for_index(cursor).into();
        let total_w: f32 = shaped.width.into();
        let mut scroll = app.cf_input_scroll_x.get();
        if caret_x < scroll {
            scroll = caret_x;
        } else if caret_x > scroll + RULE_INPUT_VIEWPORT_WIDTH {
            scroll = caret_x - RULE_INPUT_VIEWPORT_WIDTH;
        }
        let max_scroll = (total_w - RULE_INPUT_VIEWPORT_WIDTH).max(0.0);
        scroll = scroll.clamp(0.0, max_scroll);
        app.cf_input_scroll_x.set(scroll);
        scroll
    };
    let before_caret = before_caret.to_string();
    let after_caret = after_caret.to_string();
    let empty = app.cf_input.trim().is_empty();
    let eff = effective_cf_override(app.cf_style.as_ref());
    let is_bold = eff.bold == Some(true);
    let is_italic = eff.italic == Some(true);
    let text_rgba = eff.font_color.flatten();
    let fill_rgba = eff.background_color.flatten();
    let open_palette = app.cf_color_popover;
    let format_row = render_format_row(
        is_bold,
        is_italic,
        text_rgba,
        fill_rgba,
        open_palette,
        input_bg,
        border,
        text,
        muted,
        accent,
        cx,
    );
    let error = app.cf_input_error.clone();
    let range_label = format_range_label(&app.cf_target);
    let example_ref = app
        .cf_draft
        .as_ref()
        .map(|d| app.cell_ref_at(d.anchor.0, d.anchor.1))
        .unwrap_or_else(|| "A1".into());
    let total: usize = app
        .cf_target
        .iter()
        .map(|r| (r.end_row - r.start_row + 1).saturating_mul(r.end_col - r.start_col + 1))
        .fold(0usize, usize::saturating_add);
    let (feedback_title, feedback_detail, feedback_color) = match (&error, app.cf_preview_matches) {
        (Some(message), _) => ("Check your rule".to_string(), message.clone(), error_color),
        (None, Some((matching, scanned))) => (
            format!("{} of {} cells match", matching, scanned),
            if scanned < total {
                format!(
                    "Live preview on the worksheet · first {} cells checked.",
                    scanned
                )
            } else {
                "Live preview on the worksheet. Add the rule to keep this formatting.".into()
            },
            accent,
        ),
        _ => (
            "Preview appears as you type".into(),
            "Enter a formula and a style to highlight matching cells on the worksheet.".into(),
            muted,
        ),
    };

    let content = div()
        .w(px(560.0))
        .p_6()
        .bg(bg)
        .border_1()
        .border_color(border)
        .rounded_lg()
        .shadow_lg()
        .flex()
        .flex_col()
        .gap_5()
        .on_mouse_down(MouseButton::Left, |_, _, cx| cx.stop_propagation())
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
                        .child(if editing {
                            "Edit conditional formatting"
                        } else {
                            "Conditional formatting"
                        }),
                )
                .child(
                    div()
                        .text_size(px(13.0))
                        .text_color(muted)
                        .whitespace_normal()
                        .child(scope),
                ),
        )
        .child(
            div()
                .flex()
                .items_center()
                .gap_3()
                .px_3()
                .py_2()
                .bg(input_bg)
                .rounded_md()
                .child(
                    div()
                        .text_size(px(12.0))
                        .text_color(muted)
                        .child("Applies to"),
                )
                .child(
                    div()
                        .flex_1()
                        .min_w_0()
                        .text_size(px(13.0))
                        .text_color(text)
                        .font_family("IBM Plex Mono")
                        .whitespace_normal()
                        .child(range_label),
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
                                .font_weight(FontWeight::MEDIUM)
                                .text_color(text)
                                .child("Rule"),
                        )
                        .child(
                            div()
                                .text_size(px(11.0))
                                .text_color(muted)
                                .child("Formula → style"),
                        ),
                )
                .child(
                    div()
                        .id("conditional-format-rule-input")
                        .debug_selector(|| "conditional-format-rule-input".into())
                        .h(px(44.0))
                        .px_3()
                        .bg(input_bg)
                        .border_1()
                        .rounded_md()
                        .border_color(if error.is_some() { error_color } else { accent })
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
                                .flex()
                                .items_center()
                                .flex_shrink_0()
                                .ml(px(-scroll_x))
                                .font_family("IBM Plex Mono")
                                .text_size(px(14.0))
                                .text_color(text)
                                .when(!before_caret.is_empty(), |d| {
                                    d.child(div().whitespace_nowrap().child(before_caret))
                                })
                                .child(
                                    div()
                                        .id("conditional-format-rule-caret")
                                        .debug_selector(|| "conditional-format-rule-caret".into())
                                        .w(px(1.0))
                                        .h(px(18.0))
                                        .flex_shrink_0()
                                        .bg(accent),
                                )
                                .when(!after_caret.is_empty(), |d| {
                                    d.child(
                                        div()
                                            .debug_selector(|| "conditional-format-rule-after".into())
                                            .whitespace_nowrap()
                                            .child(after_caret),
                                    )
                                }),
                        )
                        .when(empty, |d| {
                            d.child(
                                div()
                                    .ml_1()
                                    .text_size(px(14.0))
                                    .font_family("IBM Plex Mono")
                                    .text_color(muted)
                                    .child(format!("={} > 100 -> warning", example_ref)),
                            )
                        }),
                )
                .child(
                    div()
                        .text_size(px(12.0))
                        .text_color(muted)
                        .whitespace_normal()
                        .child(if editing {
                            "Enter a formula and choose formatting below, or type -> style. Relative references start at each range’s top-left cell.".into()
                        } else {
                            format!("Write a formula for {example_ref} (stored address) and choose formatting below, or type -> style.")
                        }),
                ),
        )
        .child(format_row)
        .child(
            div()
                .flex()
                .flex_col()
                .gap_2()
                .text_size(px(12.0))
                .text_color(muted)
                .child(
                    div()
                        .font_weight(FontWeight::MEDIUM)
                        .text_color(text)
                        .child("Style options"),
                )
                .child("warning · success · error · input · total · note")
                .child(div().whitespace_normal().child(
                    "Or use bold, bg=#FFEB3B, fg=#333333, or like(Z1) to copy a cell’s style.",
                )),
        )
        .child(
            div()
                .min_h(px(72.0))
                .px_3()
                .py_3()
                .rounded_md()
                .bg(feedback_color.opacity(0.07))
                .border_1()
                .border_color(feedback_color.opacity(0.18))
                .flex()
                .flex_col()
                .gap_1()
                .child(
                    div()
                        .text_size(px(12.0))
                        .font_weight(FontWeight::MEDIUM)
                        .text_color(feedback_color)
                        .child(feedback_title),
                )
                .child(
                    div()
                        .text_size(px(12.0))
                        .text_color(if error.is_some() { error_color } else { muted })
                        .whitespace_normal()
                        .child(feedback_detail),
                ),
        )
        .child(
            div()
                .flex()
                .items_center()
                .justify_between()
                .pt_4()
                .border_t_1()
                .border_color(border)
                .child(
                    div()
                        .text_size(px(11.0))
                        .text_color(muted)
                        .child("Enter to apply · Esc to cancel"),
                )
                .child(
                    div()
                        .flex()
                        .items_center()
                        .gap_2()
                        .child(
                            div()
                                .id("conditional-format-cancel")
                                .px_3()
                                .py_2()
                                .rounded_md()
                                .text_size(px(13.0))
                                .text_color(text)
                                .cursor_pointer()
                                .hover(move |s| s.bg(input_bg))
                                .on_mouse_down(
                                    MouseButton::Left,
                                    cx.listener(|s, _, _, cx| {
                                        cx.stop_propagation();
                                        s.hide_add_cond_format(cx);
                                    }),
                                )
                                .child("Cancel"),
                        )
                        .child(
                            div()
                                .id("conditional-format-submit")
                                .px_4()
                                .py_2()
                                .rounded_md()
                                .text_size(px(13.0))
                                .font_weight(FontWeight::SEMIBOLD)
                                .bg(if empty { input_bg } else { accent })
                                .text_color(app.token(if empty {
                                    TokenKey::TextDisabled
                                } else {
                                    TokenKey::TextInverse
                                }))
                                .when(!empty, |d| {
                                    d.cursor_pointer()
                                        .hover(move |s| s.bg(accent.opacity(0.85)))
                                })
                                .on_mouse_down(
                                    MouseButton::Left,
                                    cx.listener(move |s, _, _, cx| {
                                        cx.stop_propagation();
                                        if !empty {
                                            s.confirm_add_cond_format(cx);
                                        }
                                    }),
                                )
                                .child(if editing { "Save rule" } else { "Add rule" }),
                        ),
                ),
        );
    modal_overlay(
        "conditional-format-dialog",
        |s, cx| s.hide_add_cond_format(cx),
        content,
        cx,
    )
}

#[allow(clippy::too_many_arguments)]
fn render_format_row(
    is_bold: bool,
    is_italic: bool,
    text_rgba: Option<[u8; 4]>,
    fill_rgba: Option<[u8; 4]>,
    open_palette: Option<ColorTarget>,
    input_bg: Hsla,
    border: Hsla,
    text: Hsla,
    muted: Hsla,
    accent: Hsla,
    cx: &mut Context<Spreadsheet>,
) -> Div {
    let preview_fg = text_rgba.map(rgba_to_hsla).unwrap_or(text);
    let preview_bg = fill_rgba.map(rgba_to_hsla).unwrap_or(input_bg);

    let bold_btn = div()
        .id("cf-format-bold")
        .debug_selector(|| "cf-format-bold".into())
        .h(px(30.0))
        .px_3()
        .rounded_md()
        .border_1()
        .border_color(if is_bold { accent } else { border })
        .bg(if is_bold { accent.opacity(0.16) } else { input_bg })
        .text_size(px(13.0))
        .font_weight(FontWeight::BOLD)
        .text_color(if is_bold { accent } else { text })
        .flex()
        .items_center()
        .justify_center()
        .cursor_pointer()
        .on_mouse_down(
            MouseButton::Left,
            cx.listener(|s, _, window, cx| {
                cx.stop_propagation();
                window.focus(&s.focus_handle, cx);
                s.cf_toggle_bold(cx);
            }),
        )
        .child("B");

    let text_active = open_palette == Some(ColorTarget::Text);
    let text_btn = div()
        .flex()
        .items_center()
        .gap_1()
        .child(
            div()
                .id("cf-format-text-color")
                .debug_selector(|| "cf-format-text-color".into())
                .h(px(30.0))
                .px_2p5()
                .rounded_md()
                .border_1()
                .border_color(if text_active { accent } else { border })
                .bg(input_bg)
                .text_size(px(12.0))
                .text_color(text)
                .flex()
                .items_center()
                .gap_2()
                .cursor_pointer()
                .on_mouse_down(
                    MouseButton::Left,
                    cx.listener(|s, _, window, cx| {
                        cx.stop_propagation();
                        window.focus(&s.focus_handle, cx);
                        s.cf_toggle_color_popover(ColorTarget::Text, cx);
                    }),
                )
                .child("Text")
                .child(render_color_indicator(text_rgba, border, muted)),
        )
        .when(text_rgba.is_some(), |d| {
            d.child(
                div()
                    .id("cf-format-text-clear")
                    .debug_selector(|| "cf-format-text-clear".into())
                    .h(px(30.0))
                    .px_1p5()
                    .rounded_md()
                    .border_1()
                    .border_color(border)
                    .bg(input_bg)
                    .text_size(px(12.0))
                    .text_color(muted)
                    .flex()
                    .items_center()
                    .justify_center()
                    .cursor_pointer()
                    .on_mouse_down(
                        MouseButton::Left,
                        cx.listener(|s, _, window, cx| {
                            cx.stop_propagation();
                            window.focus(&s.focus_handle, cx);
                            s.cf_set_text_color(None, cx);
                        }),
                    )
                    .child("×"),
            )
        });

    let fill_active = open_palette == Some(ColorTarget::Fill);
    let fill_btn = div()
        .flex()
        .items_center()
        .gap_1()
        .child(
            div()
                .id("cf-format-fill-color")
                .debug_selector(|| "cf-format-fill-color".into())
                .h(px(30.0))
                .px_2p5()
                .rounded_md()
                .border_1()
                .border_color(if fill_active { accent } else { border })
                .bg(input_bg)
                .text_size(px(12.0))
                .text_color(text)
                .flex()
                .items_center()
                .gap_2()
                .cursor_pointer()
                .on_mouse_down(
                    MouseButton::Left,
                    cx.listener(|s, _, window, cx| {
                        cx.stop_propagation();
                        window.focus(&s.focus_handle, cx);
                        s.cf_toggle_color_popover(ColorTarget::Fill, cx);
                    }),
                )
                .child("Fill")
                .child(render_color_indicator(fill_rgba, border, muted)),
        )
        .when(fill_rgba.is_some(), |d| {
            d.child(
                div()
                    .id("cf-format-fill-clear")
                    .debug_selector(|| "cf-format-fill-clear".into())
                    .h(px(30.0))
                    .px_1p5()
                    .rounded_md()
                    .border_1()
                    .border_color(border)
                    .bg(input_bg)
                    .text_size(px(12.0))
                    .text_color(muted)
                    .flex()
                    .items_center()
                    .justify_center()
                    .cursor_pointer()
                    .on_mouse_down(
                        MouseButton::Left,
                        cx.listener(|s, _, window, cx| {
                            cx.stop_propagation();
                            window.focus(&s.focus_handle, cx);
                            s.cf_set_fill_color(None, cx);
                        }),
                    )
                    .child("×"),
            )
        });

    let preview = div()
        .id("cf-format-preview")
        .debug_selector(|| "cf-format-preview".into())
        .h(px(30.0))
        .px_3()
        .rounded_md()
        .border_1()
        .border_color(border)
        .bg(preview_bg)
        .text_size(px(13.0))
        .text_color(preview_fg)
        .font_weight(if is_bold {
            FontWeight::BOLD
        } else {
            FontWeight::NORMAL
        })
        .when(is_italic, |d| d.italic())
        .flex()
        .items_center()
        .child("Aa 123");

    let palette = open_palette.map(|target| {
        let current = match target {
            ColorTarget::Text => text_rgba,
            ColorTarget::Fill => fill_rgba,
            ColorTarget::Border => None,
        };
        render_inline_color_palette(target, current, input_bg, border, text, muted, accent, cx)
    });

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
                        .font_weight(FontWeight::MEDIUM)
                        .text_color(text)
                        .child("Format"),
                )
                .child(
                    div()
                        .text_size(px(11.0))
                        .text_color(muted)
                        .child("Sample"),
                ),
        )
        .child(
            div()
                .flex()
                .items_center()
                .justify_between()
                .gap_2()
                .child(
                    div()
                        .flex()
                        .items_center()
                        .gap_2()
                        .child(bold_btn)
                        .child(text_btn)
                        .child(fill_btn),
                )
                .child(preview),
        )
        .when_some(palette, |d, p| d.child(p))
}

fn render_color_indicator(color: Option<[u8; 4]>, border: Hsla, muted: Hsla) -> Div {
    match color {
        Some(rgba) => div()
            .w(px(14.0))
            .h(px(14.0))
            .rounded_sm()
            .border_1()
            .border_color(border)
            .bg(rgba_to_hsla(rgba)),
        None => div()
            .w(px(14.0))
            .h(px(14.0))
            .rounded_sm()
            .border_1()
            .border_color(muted.opacity(0.5))
            .text_size(px(9.0))
            .text_color(muted)
            .flex()
            .items_center()
            .justify_center()
            .child("—"),
    }
}

#[allow(clippy::too_many_arguments)]
fn render_inline_color_palette(
    target: ColorTarget,
    current: Option<[u8; 4]>,
    input_bg: Hsla,
    border: Hsla,
    text: Hsla,
    muted: Hsla,
    accent: Hsla,
    cx: &mut Context<Spreadsheet>,
) -> Stateful<Div> {
    let grid = color_palette::theme_grid();
    let mut theme_rows: Vec<Div> = Vec::with_capacity(6);
    for row_idx in 0..6 {
        let mut row = div().flex().gap(px(3.0));
        for col_idx in 0..10 {
            let rgba = grid[row_idx * 10 + col_idx];
            let selected = current == Some(rgba);
            let id = format!("cf-color-theme-{row_idx}-{col_idx}");
            let selector = id.clone();
            row = row.child(
                div()
                    .id(ElementId::Name(id.into()))
                    .debug_selector(move || selector.clone())
                    .w(px(18.0))
                    .h(px(18.0))
                    .rounded_sm()
                    .border_1()
                    .border_color(if selected { accent } else { border })
                    .bg(rgba_to_hsla(rgba))
                    .cursor_pointer()
                    .on_mouse_down(
                        MouseButton::Left,
                        cx.listener(move |s, _, window, cx| {
                            cx.stop_propagation();
                            window.focus(&s.focus_handle, cx);
                            match target {
                                ColorTarget::Text => s.cf_set_text_color(Some(rgba), cx),
                                ColorTarget::Fill => s.cf_set_fill_color(Some(rgba), cx),
                                ColorTarget::Border => {}
                            }
                        }),
                    ),
            );
        }
        theme_rows.push(row);
    }

    let mut std_row = div().flex().gap(px(3.0));
    for (idx, &rgba) in STANDARD_COLORS.iter().enumerate() {
        let selected = current == Some(rgba);
        let id = format!("cf-color-std-{idx}");
        let selector = id.clone();
        std_row = std_row.child(
            div()
                .id(ElementId::Name(id.into()))
                .debug_selector(move || selector.clone())
                .w(px(18.0))
                .h(px(18.0))
                .rounded_sm()
                .border_1()
                .border_color(if selected { accent } else { border })
                .bg(rgba_to_hsla(rgba))
                .cursor_pointer()
                .on_mouse_down(
                    MouseButton::Left,
                    cx.listener(move |s, _, window, cx| {
                        cx.stop_propagation();
                        window.focus(&s.focus_handle, cx);
                        match target {
                            ColorTarget::Text => s.cf_set_text_color(Some(rgba), cx),
                            ColorTarget::Fill => s.cf_set_fill_color(Some(rgba), cx),
                            ColorTarget::Border => {}
                        }
                    }),
                ),
        );
    }

    let clear_label = match target {
        ColorTarget::Text => "Automatic",
        ColorTarget::Fill => "No Fill",
        ColorTarget::Border => "Automatic",
    };

    div()
        .id("cf-color-palette")
        .debug_selector(|| "cf-color-palette".into())
        .p_2p5()
        .rounded_md()
        .border_1()
        .border_color(border)
        .bg(input_bg)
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
                        .text_size(px(11.0))
                        .font_weight(FontWeight::MEDIUM)
                        .text_color(text)
                        .child(target.title()),
                )
                .child(
                    div()
                        .id("cf-color-clear")
                        .debug_selector(|| "cf-color-clear".into())
                        .px_2()
                        .py_0p5()
                        .rounded_sm()
                        .border_1()
                        .border_color(border)
                        .text_size(px(11.0))
                        .text_color(muted)
                        .cursor_pointer()
                        .on_mouse_down(
                            MouseButton::Left,
                            cx.listener(move |s, _, window, cx| {
                                cx.stop_propagation();
                                window.focus(&s.focus_handle, cx);
                                match target {
                                    ColorTarget::Text => s.cf_set_text_color(None, cx),
                                    ColorTarget::Fill => s.cf_set_fill_color(None, cx),
                                    ColorTarget::Border => {}
                                }
                            }),
                        )
                        .child(clear_label),
                ),
        )
        .child(std_row)
        .child(div().flex().flex_col().gap(px(2.0)).children(theme_rows))
}
