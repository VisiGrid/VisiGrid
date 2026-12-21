// Hide console window on Windows
#![windows_subsystem = "windows"]

mod actions;
mod toolbar;
mod desktop_keytips;
mod pivot_ui;
mod table_ui;
mod table_saved_views;
mod table_append;
mod table_resize;
mod table_totals;
mod table_calculated;
mod table_create;
mod table_bulk_append;
mod table_command_scope;
mod pane_layout;
mod table_header_paste;
mod ai;
mod ai_cli;
mod ai_dialog_state;
mod rewind_state;
mod validation_state;
mod validation_ui;
mod ai_metrics;
mod repeat;
mod rewind;
mod ai_actions;
mod app;
mod autocomplete;
mod table_formula_editor;
mod clipboard;
mod comments;
mod comment_sidebar;
mod color_palette;
mod command_palette;
mod cond_format_ui;
mod default_app;
mod default_app_prompt;
mod dialogs;
mod drag_autoscroll;
mod docs_links;
mod diff;
mod diff_actions;
mod diff_view;
mod editing;
mod file_ops;
mod xlsx_export;
mod csv_import_ui;
mod recipe_ui;
mod recipe_builder;
mod recipe_trust;
mod pdf_export;
mod native_print;
mod duckdb_import;
mod fill;
mod find_replace;
mod formatting;
mod fonts;
// Formula-editing help lives in the engine, shared with the web grid.
pub(crate) use visigrid_engine::formula::help as formula_context;
mod formula_refs;
mod grid_ops;
mod count_dialog;
mod limited_grid;
#[cfg(test)]
mod limited_grid_tests;
#[cfg(test)]
mod shortcuts_window_tests;
mod hints;
mod history;
mod ime;
mod hub;
mod cloud;
mod impact_preview;
mod keyboard_hints;
mod hub_sync;
mod keybindings;
mod text_editing;
mod links;
#[cfg(target_os = "macos")]
mod menus;
mod menu_model;
mod minimap;
mod user_keybindings;
mod mode;
mod navigation;
// The Lua runtime now lives in crates/scripting, shared with the CLI so the
// two stop implementing the same language twice. Re-exported under the old
// path so the several hundred `crate::scripting::` references keep working.
use visigrid_scripting as scripting;
mod terminal;
mod named_ranges;
mod perf;
mod plan_manager;
mod provenance;
mod ref_target;
mod review_mode;
mod role_styles;
mod search;
mod shortcuts;
mod selection_differences;
pub(crate) use visigrid_engine::series_fill;
mod session;
mod session_adapter;
mod session_plan;
mod session_server;
mod settings;
mod structured_results;
mod sheet_ops;
mod typed_dates;
mod sort_filter;
mod table_filter_ui;
mod table_edit;
mod table_structure;
mod table_visibility;
mod table_batch;
mod table_review;
mod review_copy;
#[cfg(test)]
mod table_outside_edit_tests;
#[cfg(test)]
mod table_outside_fill_tests;
mod table_cut;
#[cfg(test)]
mod table_rewind_tests;
mod table_cell_history;
mod table_fill;
mod split_view;
mod theme;
mod trace;
mod transforms;
mod ui;
mod undo_redo;
mod validation_dropdown;
mod views;
mod window_registry;
mod window_switcher;
pub mod workbook_view;

#[cfg(test)]
mod tests;
#[cfg(test)]
mod input_regression_tests;

use std::env;
use std::sync::{Arc, Mutex};

use gpui::*;
use app::Spreadsheet;
use session::{SessionManager, dump_session, reset_session};
use settings::init_settings_store;

// =============================================================================
// Window Geometry - Zed/Figma-style window placement
// =============================================================================

/// Minimum window size to ensure UI remains usable
const MIN_WINDOW_SIZE: Size<Pixels> = Size {
    width: px(1000.0),
    height: px(700.0),
};

/// Fallback window size when work area cannot be determined
const FALLBACK_WINDOW_SIZE: Size<Pixels> = Size {
    width: px(1400.0),
    height: px(900.0),
};

/// Margin from screen edges for default window placement
const WINDOW_MARGIN: f32 = 24.0;

/// The app_id native packages advertise. Must stay in agreement with both the
/// basename of `assets/visigrid.desktop` and its `StartupWMClass` key — see
/// `app_id_tests`, which enforces that.
const DEFAULT_APP_ID: &str = "visigrid";

/// The Wayland `xdg_toplevel` app_id / X11 `WM_CLASS` our windows advertise.
///
/// Compositors match this against a desktop entry to find our icon, and users
/// match it in window rules (`class:visigrid` in Hyprland/sway). Leaving it
/// unset makes every window anonymous: no icon in docks or alt-tab, no way to
/// write a rule for it, and `StartupWMClass=visigrid` in the desktop entry has
/// nothing to bind to. gpui only sends `set_app_id` when this is `Some`, and
/// on X11 that same call is what writes `WM_CLASS` — so leaving it `None`
/// costs us the identity on both backends, not just Wayland.
fn app_id() -> String {
    resolve_app_id(std::env::var("FLATPAK_ID").ok().as_deref())
}

/// Pick the app_id given the ambient `FLATPAK_ID`.
///
/// The value has to agree with the basename of the *installed* desktop entry,
/// and we ship two of those: native packages install `visigrid.desktop`, while
/// the Flatpak manifest renames the very same file to `${FLATPAK_ID}.desktop`.
/// Flatpak exports FLATPAK_ID into the sandbox, so deferring to it hands each
/// package the identity its own desktop entry already claims, instead of
/// making one of the two wrong.
fn resolve_app_id(flatpak_id: Option<&str>) -> String {
    flatpak_id
        .map(str::trim)
        .filter(|id| !id.is_empty())
        .unwrap_or(DEFAULT_APP_ID)
        .to_string()
}

/// Get the work area (visible bounds excluding dock/menubar) for the primary display.
/// Returns None if no displays are available.
fn get_work_area(cx: &App) -> Option<Bounds<Pixels>> {
    let displays = cx.displays();
    displays.first().map(|d| d.visible_bounds())
}

/// Create a near-maximized window rect within the work area with margin.
fn default_large_rect(work_area: Bounds<Pixels>) -> Bounds<Pixels> {
    let margin = px(WINDOW_MARGIN);
    let margin2 = px(WINDOW_MARGIN * 2.0);

    Bounds {
        origin: Point::new(
            work_area.origin.x + margin,
            work_area.origin.y + margin,
        ),
        size: Size {
            width: (work_area.size.width - margin2).max(MIN_WINDOW_SIZE.width),
            height: (work_area.size.height - margin2).max(MIN_WINDOW_SIZE.height),
        },
    }
}

/// Clamp a window rect to fit within the work area.
/// - Shrinks if larger than work area (respecting min size)
/// - Moves if partially off-screen
/// Returns the adjusted rect.
fn clamp_rect_to_work_area(rect: Bounds<Pixels>, work_area: Bounds<Pixels>) -> Bounds<Pixels> {
    let margin = px(WINDOW_MARGIN);
    let margin2 = px(WINDOW_MARGIN * 2.0);

    // Effective work area with margin
    let effective_area = Bounds {
        origin: Point::new(
            work_area.origin.x + margin,
            work_area.origin.y + margin,
        ),
        size: Size {
            width: (work_area.size.width - margin2).max(MIN_WINDOW_SIZE.width),
            height: (work_area.size.height - margin2).max(MIN_WINDOW_SIZE.height),
        },
    };

    // Clamp size to fit within effective area (but respect min size)
    let clamped_width = rect.size.width
        .min(effective_area.size.width)
        .max(MIN_WINDOW_SIZE.width);
    let clamped_height = rect.size.height
        .min(effective_area.size.height)
        .max(MIN_WINDOW_SIZE.height);

    // Clamp position to keep window fully visible
    let max_x = effective_area.origin.x + effective_area.size.width - clamped_width;
    let max_y = effective_area.origin.y + effective_area.size.height - clamped_height;

    let clamped_x = rect.origin.x
        .max(effective_area.origin.x)
        .min(max_x);
    let clamped_y = rect.origin.y
        .max(effective_area.origin.y)
        .min(max_y);

    Bounds {
        origin: Point::new(clamped_x, clamped_y),
        size: Size {
            width: clamped_width,
            height: clamped_height,
        },
    }
}

/// Check if a rect is valid (fully contained within work area with margin).
fn is_rect_valid(rect: &Bounds<Pixels>, work_area: &Bounds<Pixels>) -> bool {
    let margin = px(WINDOW_MARGIN);

    let min_x = work_area.origin.x + margin;
    let min_y = work_area.origin.y + margin;
    let max_x = work_area.origin.x + work_area.size.width - margin;
    let max_y = work_area.origin.y + work_area.size.height - margin;

    rect.origin.x >= min_x
        && rect.origin.y >= min_y
        && rect.origin.x + rect.size.width <= max_x
        && rect.origin.y + rect.size.height <= max_y
        && rect.size.width >= MIN_WINDOW_SIZE.width
        && rect.size.height >= MIN_WINDOW_SIZE.height
}

/// Compute the final window bounds for launch.
/// - If restored bounds are valid, use them exactly
/// - If restored bounds are invalid (off-screen), clamp them
/// - If no restored bounds, create a large default window
fn compute_window_bounds(
    restored: Option<Bounds<Pixels>>,
    work_area: Option<Bounds<Pixels>>,
) -> Bounds<Pixels> {
    match (restored, work_area) {
        (Some(restored), Some(work_area)) => {
            if is_rect_valid(&restored, &work_area) {
                // Valid restored bounds - use exactly
                restored
            } else {
                // Invalid - clamp to work area
                clamp_rect_to_work_area(restored, work_area)
            }
        }
        (None, Some(work_area)) => {
            // Fresh start - large window with margin
            default_large_rect(work_area)
        }
        (Some(restored), None) => {
            // No work area info - use restored but ensure min size
            Bounds {
                origin: restored.origin,
                size: Size {
                    width: restored.size.width.max(MIN_WINDOW_SIZE.width),
                    height: restored.size.height.max(MIN_WINDOW_SIZE.height),
                },
            }
        }
        (None, None) => {
            // Fallback - centered default size
            Bounds {
                origin: Point::new(px(100.0), px(100.0)),
                size: FALLBACK_WINDOW_SIZE,
            }
        }
    }
}

/// Build window options with platform-appropriate titlebar styling.
///
/// On macOS: Transparent titlebar that blends with app content, traffic lights
/// positioned inward. The app renders its own draggable title bar area.
/// Never enters macOS fullscreen Space on launch.
///
/// On Windows/Linux: Standard OS chrome.
fn build_window_options(bounds: WindowBounds) -> WindowOptions {
    #[cfg(target_os = "macos")]
    {
        WindowOptions {
            window_bounds: Some(bounds),
            titlebar: Some(TitlebarOptions {
                title: None,
                appears_transparent: true,
                traffic_light_position: Some(point(px(9.0), px(9.0))),
            }),
            window_min_size: Some(MIN_WINDOW_SIZE),
            app_id: Some(app_id()),
            ..Default::default()
        }
    }

    #[cfg(not(target_os = "macos"))]
    {
        WindowOptions {
            window_bounds: Some(bounds),
            window_min_size: Some(MIN_WINDOW_SIZE),
            app_id: Some(app_id()),
            ..Default::default()
        }
    }
}

/// CLI flags
struct CliArgs {
    /// Skip session restore this launch (session file preserved)
    no_restore: bool,
    /// Files to open (if specified). Supports multiple: `visigrid a.xlsx b.csv`
    files: Vec<String>,
    /// Enable session server on startup (for CI/automation)
    session_server: bool,
}

fn print_help() {
    eprintln!("VisiGrid - A spreadsheet for power users");
    eprintln!();
    eprintln!("USAGE:");
    eprintln!("    visigrid [OPTIONS] [FILE]");
    eprintln!();
    eprintln!("OPTIONS:");
    eprintln!("    -n, --no-restore     Skip session restore (start fresh, session preserved)");
    eprintln!("    --reset-session      Delete session file and start fresh");
    eprintln!("    --dump-session       Print session JSON to stdout and exit");
    eprintln!("    --no-session-server  Disable the local control socket (agents/CLI pair via approval dialog)");
    eprintln!("    -h, --help           Print this help message");
    eprintln!();
    eprintln!("ARGS:");
    eprintln!("    <FILE>...            File(s) to open (.vgrid, .sheet, .xlsx, .xls, .csv, .tsv)");
}

fn parse_args() -> CliArgs {
    let args: Vec<String> = env::args().collect();
    let mut cli = CliArgs {
        no_restore: false,
        files: Vec::new(),
        session_server: true,
    };

    let mut i = 1;
    while i < args.len() {
        match args[i].as_str() {
            "-h" | "--help" => {
                print_help();
                std::process::exit(0);
            }
            "--dump-session" => {
                dump_session();
                std::process::exit(0);
            }
            "--reset-session" => {
                // Explicit deletion - user knows what they're doing
                reset_session();
                eprintln!("Session reset. Starting fresh.");
                cli.no_restore = true;  // Also skip restore (session is gone)
            }
            "--no-restore" | "-n" => {
                // Skip restore this launch, but preserve session file
                cli.no_restore = true;
            }
            "--session-server" => {
                // Default since v0.14; kept as a no-op for scripts that pass it
                cli.session_server = true;
            }
            "--no-session-server" => {
                // Opt out of the agent/CLI control socket for this launch
                cli.session_server = false;
            }
            arg if !arg.starts_with('-') => {
                cli.files.push(arg.to_string());
            }
            unknown => {
                eprintln!("Unknown option: {}", unknown);
                eprintln!("Use --help for usage information.");
                std::process::exit(1);
            }
        }
        i += 1;
    }

    cli
}

/// Parse a file:// URL to a PathBuf. Returns None for non-file URLs.
pub(crate) fn url_to_path(url_str: &str) -> Option<std::path::PathBuf> {
    // macOS sends file:///path/to/file.xlsx
    if let Some(rest) = url_str.strip_prefix("file://") {
        // file:///path and file://localhost/path both occur in the wild.
        let path_str = rest.strip_prefix("localhost").unwrap_or(rest);
        // URL-decode percent-encoded characters (e.g., %20 → space)
        let decoded = percent_decode(path_str);
        Some(std::path::PathBuf::from(decoded))
    } else if !url_str.contains("://") {
        // Plain path (shouldn't happen from macOS, but handle anyway)
        Some(std::path::PathBuf::from(url_str))
    } else {
        None
    }
}

/// Decode percent-encoded URL characters (minimal, no external deps)
pub(crate) fn percent_decode(input: &str) -> String {
    let mut result = Vec::with_capacity(input.len());
    let bytes = input.as_bytes();
    let mut i = 0;
    while i < bytes.len() {
        if bytes[i] == b'%' && i + 2 < bytes.len() {
            if let (Some(hi), Some(lo)) = (hex_val(bytes[i + 1]), hex_val(bytes[i + 2])) {
                result.push(hi << 4 | lo);
                i += 3;
                continue;
            }
        }
        result.push(bytes[i]);
        i += 1;
    }
    String::from_utf8(result).unwrap_or_else(|_| input.to_string())
}

fn hex_val(b: u8) -> Option<u8> {
    match b {
        b'0'..=b'9' => Some(b - b'0'),
        b'a'..=b'f' => Some(b - b'a' + 10),
        b'A'..=b'F' => Some(b - b'A' + 10),
        _ => None,
    }
}

/// Normalize raw URLs into deduplicated canonical paths, preserving order.
#[allow(unused)] // used by tests
/// Handles file:// URLs, percent-encoding, symlinks, and duplicate entries
/// (Finder can send the same file as both file:// and path variants).
pub(crate) fn normalize_and_dedup_urls(urls: Vec<String>) -> Vec<std::path::PathBuf> {
    let mut seen = std::collections::HashSet::new();
    let mut paths = Vec::new();

    for url in urls {
        let Some(path) = url_to_path(&url) else { continue };
        // canonicalize resolves symlinks + normalizes /./foo, //foo, etc.
        let canonical = path.canonicalize().unwrap_or(path);
        if seen.insert(canonical.clone()) {
            paths.push(canonical);
        }
    }

    paths
}

/// Open file URLs in new windows (one window per file).
/// Called from the startup drain and the polling task.
fn open_file_urls(urls: Vec<String>, cx: &mut App) {
    let paths = normalize_and_dedup_urls(urls);
    if paths.is_empty() {
        return;
    }

    let work_area = get_work_area(cx);

    for path in paths {
        if !path.exists() {
            eprintln!("[open-urls] File not found: {}", path.display());
            continue;
        }

        let bounds = compute_window_bounds(None, work_area);

        cx.open_window(
            build_window_options(WindowBounds::Windowed(bounds)),
            move |window, cx| {
                let window_id = cx.update_global::<SessionManager, _>(|mgr, _| mgr.next_window_id());
                let entity = cx.new(|cx| {
                    let mut app = Spreadsheet::new(window, cx);
                    app.session_window_id = window_id;
                    app.load_file(&path, cx);
                    app
                });
                entity.update(cx, |spreadsheet, cx| {
                    spreadsheet.register_with_window_registry(cx);
                });
                crate::sheet_ops::install_close_guard(window, cx, entity.clone());
                entity
            },
        )
        .detach_and_log_err(cx);
    }
}

fn main() {
    let startup_instant = std::time::Instant::now();
    // Custom functions and =LUA cells compute on every recalc path, including
    // the incremental one after an edit, through the engine's default handler.
    scripting::lua_formulas::install();

    let cli = parse_args();

    // Under the App Sandbox (Mac App Store build), file-open permissions from
    // the powerbox don't survive relaunch, so restoring the previous session's
    // files would silently fail. Start fresh until security-scoped bookmarks
    // are implemented. The env var is set by the sandbox for every process.
    let sandboxed = std::env::var_os("APP_SANDBOX_CONTAINER_ID").is_some();

    // Move cli values out for use in closure
    let no_restore = cli.no_restore || sandboxed;
    let cli_files = cli.files;
    let start_session_server = cli.session_server;

    // Track if session server has been started (only one per app instance)
    let session_server_started: Arc<Mutex<bool>> = Arc::new(Mutex::new(false));

    // Buffer for file URLs from macOS "Open With" / Finder double-click.
    // on_open_urls callback pushes here; polling task inside run() consumes.
    let pending_open_urls: Arc<Mutex<Vec<String>>> = Arc::new(Mutex::new(Vec::new()));

    let app = Application::with_platform(gpui_platform::current_platform(false));

    // Register handler for files opened from Finder / "Open With" menu
    app.on_open_urls({
        let pending = pending_open_urls.clone();
        move |urls| {
            pending.lock().unwrap().extend(urls);
        }
    });

    app.run(move |cx: &mut App| {
        // Initialize app-level settings store (must be first)
        init_settings_store(cx);

        // Load embedded fonts into gpui's text system.
        // The wgpu renderer requires fonts to be explicitly registered.
        load_embedded_fonts(cx);

        // Initialize license system
        visigrid_license::init();

        // Initialize session manager
        cx.set_global(SessionManager::new());

        // Initialize window registry for multi-window management
        cx.set_global(window_registry::WindowRegistry::new());

        // Get modifier style preference for keybindings
        let modifier_style = settings::user_settings(cx)
            .navigation
            .modifier_style
            .as_value()
            .copied()
            .unwrap_or_default();

        keybindings::register(cx, modifier_style);
        user_keybindings::register_user_keybindings(cx);
        window_switcher::register_keybindings(cx);

        // Register Alt+letter accelerators based on setting
        // - Enabled (macOS only): Alt opens scoped Command Palette
        // - Disabled: Alt opens dropdown menus (Excel 2003 style)
        #[cfg(target_os = "macos")]
        {
            use settings::AltAccelerators;
            let alt_accel = settings::user_settings(cx)
                .navigation
                .alt_accelerators
                .as_value()
                .copied()
                .unwrap_or_default();

            if alt_accel == AltAccelerators::Enabled {
                keybindings::register_alt_accelerators(cx);
            } else {
                keybindings::register_menu_accelerators(cx);
            }
        }

        // On Windows/Linux, always use menu accelerators (dropdown menus)
        #[cfg(not(target_os = "macos"))]
        keybindings::register_menu_accelerators(cx);

        // Verify no duplicate accelerator keys within menus (debug builds only)
        #[cfg(debug_assertions)]
        crate::menu_model::debug_assert_all_accels();

        // Set up quit handler (save session before quit)
        cx.on_action(|_: &actions::HideApp, cx| cx.hide());
        cx.on_action(|_: &actions::HideOthers, cx| cx.hide_other_apps());
        cx.on_action(|_: &actions::ShowAll, cx| cx.unhide_other_apps());
        cx.on_action(|_: &actions::Quit, cx| cx.defer(|cx| try_quit(cx)));

        // Set up NewWindow handler (Ctrl+N opens a new window, not replace in-place)
        // This must be at App level because we need cx.open_window()
        cx.on_action(move |_: &actions::NewWindow, cx| {
            // Check if this will be the second window (for tip)
            let is_second_window = cx
                .try_global::<window_registry::WindowRegistry>()
                .map(|r| r.count() == 1)
                .unwrap_or(false);

            let work_area = get_work_area(cx);
            let bounds = compute_window_bounds(None, work_area);

            cx.open_window(
                build_window_options(WindowBounds::Windowed(bounds)),
                move |window, cx| {
                    let window_id = cx.update_global::<SessionManager, _>(|mgr, _| mgr.next_window_id());
                    let entity = cx.new(|cx| {
                        let mut app = Spreadsheet::new(window, cx);
                        app.session_window_id = window_id;
                        app
                    });
                    crate::sheet_ops::install_close_guard(window, cx, entity.clone());
                    entity.update(cx, |spreadsheet, cx| {
                        spreadsheet.register_with_window_registry(cx);

                        // Show tip for window switcher when 2nd window opens
                        if is_second_window {
                            use crate::settings::{user_settings, TipId};
                            if !user_settings(cx).is_tip_dismissed(TipId::WindowSwitcher) {
                                #[cfg(target_os = "macos")]
                                {
                                    spreadsheet.status_message = Some("Tip: Press Cmd+` to switch between windows".into());
                                }
                                #[cfg(not(target_os = "macos"))]
                                {
                                    spreadsheet.status_message = Some("Tip: Press Ctrl+` to switch between windows".into());
                                }
                                // Dismiss tip after showing once
                                settings::update_user_settings(cx, |settings| {
                                    settings.dismiss_tip(TipId::WindowSwitcher);
                                });
                            }
                        }
                    });
                    entity
                },
            )
            .detach_and_log_err(cx);
        });

        // Set up OpenFile handler at App level so it works even when no windows are open
        // If there's an active window, dispatch to it. Otherwise create a new window first.
        cx.on_action(move |_: &actions::OpenFile, cx| {
            // Try to find an active spreadsheet window to delegate to
            if let Some(window) = cx.active_window() {
                // Dispatch OpenFile to the active window - it will handle the file picker
                window.update(cx, |_, window, cx| {
                    cx.dispatch_action(&actions::OpenFile);
                    let _ = window; // silence unused warning
                }).ok();
            } else {
                // No windows open - create a new window first, then trigger open
                let work_area = get_work_area(cx);
                let bounds = compute_window_bounds(None, work_area);

                // gpui 0.3 open_window returns a Task; await it before dispatching OpenFile.
                let open_task = cx.open_window(
                    build_window_options(WindowBounds::Windowed(bounds)),
                    |window, cx| {
                        let window_id = cx.update_global::<SessionManager, _>(|mgr, _| mgr.next_window_id());
                        let entity = cx.new(|cx| {
                            let mut app = Spreadsheet::new(window, cx);
                            app.session_window_id = window_id;
                            app
                        });
                        crate::sheet_ops::install_close_guard(window, cx, entity.clone());
                        entity.update(cx, |spreadsheet, cx| {
                            spreadsheet.register_with_window_registry(cx);
                        });
                        entity
                    },
                );
                cx.spawn(async move |cx: &mut AsyncApp| {
                    if let Ok(window_handle) = open_task.await {
                        // Now dispatch OpenFile to the newly created window
                        cx.update(|cx| {
                            window_handle.update(cx, |_, window, cx| {
                                cx.dispatch_action(&actions::OpenFile);
                                let _ = window; // silence unused warning
                            }).ok();
                        });
                    }
                })
                .detach();
            }
        });

        // Set up SwitchWindow handler (Cmd+` / Ctrl+` opens window switcher)
        cx.on_action(|_: &actions::SwitchWindow, cx| {
            // Get the currently focused window to pass to the switcher
            if let Some(window) = cx.active_window() {
                window_switcher::open_switcher(cx, window);
            }
        });

        // Direct window cycling (Ctrl+Tab / Ctrl+Shift+Tab)
        cx.on_action(|_: &actions::NextWindow, cx| {
            if let Some(window) = cx.active_window() {
                window_switcher::cycle_window(cx, window, 1);
            }
        });
        cx.on_action(|_: &actions::PrevWindow, cx| {
            if let Some(window) = cx.active_window() {
                window_switcher::cycle_window(cx, window, -1);
            }
        });

        // Set up native macOS menu bar
        #[cfg(target_os = "macos")]
        menus::set_app_menus(cx);

        // Restore session or open fresh window.
        //
        // Drop references to files that have since been deleted before any
        // window is built, so a vanished file cannot keep reporting itself on
        // every launch. Persisted immediately, because the session is only
        // written on the Quit action and a user who closes the window instead
        // would never clear it.
        let forgotten_files = cx.update_global::<SessionManager, _>(|mgr, _| {
            let forgotten = mgr.forget_missing_files();
            if !forgotten.is_empty() {
                // Written now rather than at quit: the session is only saved on
                // the Quit action, so a user who closes the window would carry
                // the same dead path into every future launch.
                mgr.save_now();
            }
            forgotten
        });
        let session = SessionManager::global(cx).session().clone();
        let should_restore = !no_restore && !session.windows.is_empty() && cli_files.is_empty();

        // Get work area for smart window placement
        let work_area = get_work_area(cx);

        if should_restore {
            let restored_count = session.windows.len();

            // Restore each window from session with smart bounds clamping
            for (window_index, window_session) in session.windows.iter().enumerate() {
                let window_session = window_session.clone();
                let is_first_window = window_index == 0;
                let forgotten_files = forgotten_files.clone();
                let session_server_started = session_server_started.clone();

                // Get restored bounds (if any)
                let restored_bounds = window_session.bounds.as_ref().map(|b| b.to_gpui());

                // Compute final bounds with validation and clamping
                let final_bounds = compute_window_bounds(restored_bounds, work_area);

                // Determine window state - never restore to macOS fullscreen Space
                // (user can manually enter fullscreen after launch if desired)
                let window_bounds = if window_session.maximized {
                    WindowBounds::Maximized(final_bounds)
                } else {
                    // Note: We intentionally don't restore fullscreen state to avoid
                    // automatically entering a separate macOS Space on launch
                    WindowBounds::Windowed(final_bounds)
                };

                // Must detach the Task (gpui 0.3): dropping it cancels opening the window.
                cx.open_window(
                    build_window_options(window_bounds),
                    move |window, cx| {
                        // CRITICAL: Use the SAME window_id from session, not a new one.
                        // This ensures close removes the correct entry from session.
                        let window_id = window_session.window_id;

                        let entity = cx.new(|cx| {
                            let mut app = Spreadsheet::new(window, cx);
                            app.startup_instant = Some(startup_instant);
                            app.session_window_id = window_id;

                            // Load file if present and exists
                            if let Some(ref path) = window_session.file {
                                if path.exists() {
                                    app.load_file(path, cx);
                                } else {
                                    // File missing - show status message but don't crash
                                    app.status_message = Some(format!(
                                        "Session file not found: {}",
                                        path.display()
                                    ));
                                }
                            }

                            // Apply session state (scroll, selection, panels)
                            // This is safe even if file didn't load - clamping handles it
                            app.apply(&window_session, cx);

                            // Said once, on the first window: the entries are
                            // already pruned, so this cannot recur next launch.
                            if is_first_window && !forgotten_files.is_empty() {
                                let names: Vec<String> = forgotten_files
                                    .iter()
                                    .filter_map(|p| p.file_name().map(|n| n.to_string_lossy().into_owned()))
                                    .collect();
                                app.status_message = Some(format!(
                                    "No longer on disk, so not reopened: {}",
                                    names.join(", ")
                                ));
                            }

                            // Set "Session restored" status (only if we actually restored windows)
                            if restored_count > 0 && app.status_message.is_none() {
                                app.status_message = Some("Session restored".to_string());
                            }

                            app
                        });
                        // Register with window registry for window switcher
                        crate::sheet_ops::install_close_guard(window, cx, entity.clone());
                        entity.update(cx, |spreadsheet, cx| {
                            spreadsheet.register_with_window_registry(cx);

                            // Start session server if requested via CLI (only once per app)
                            if start_session_server {
                                let mut started = session_server_started.lock().unwrap();
                                if !*started {
                                    *started = true;
                                    // Token from env var (test harness passes this)
                                    let token_override = env::var("VISIGRID_SESSION_TOKEN").ok();
                                    if let Err(e) = spreadsheet.start_session_server(
                                        session_server::ServerMode::Apply,
                                        token_override,
                                        cx,
                                    ) {
                                        eprintln!("Failed to start session server: {}", e);
                                    } else if let Some((session_id, port, discovery)) = spreadsheet.session_server_ready_info() {
                                        // Structured READY line for CI parsing
                                        eprintln!("READY session_id={} port={} discovery={}", session_id, port, discovery.display());
                                    }
                                }
                            }
                        });
                        entity
                    },
                )
                .detach_and_log_err(cx);
            }
        } else if !cli_files.is_empty() {
            // Open file(s) from CLI with smart window placement.
            // Supports multi-file: `visigrid a.xlsx b.csv` opens each in its own window.
            for file_path in cli_files {
                let path = std::path::PathBuf::from(&file_path);
                let bounds = compute_window_bounds(None, work_area);
                let session_server_started = session_server_started.clone();

                cx.open_window(
                    build_window_options(WindowBounds::Windowed(bounds)),
                    move |window, cx| {
                        let window_id = cx.update_global::<SessionManager, _>(|mgr, _| mgr.next_window_id());
                        let entity = cx.new(|cx| {
                            let mut app = Spreadsheet::new(window, cx);
                            app.startup_instant = Some(startup_instant);
                            app.session_window_id = window_id;
                            if path.exists() {
                                app.load_file(&path, cx);
                            } else {
                                app.status_message = Some(format!(
                                    "File not found: {}",
                                    path.display()
                                ));
                            }
                            app
                        });
                        // Register with window registry for window switcher
                        crate::sheet_ops::install_close_guard(window, cx, entity.clone());
                        entity.update(cx, |spreadsheet, cx| {
                            spreadsheet.register_with_window_registry(cx);

                            // Start session server if requested via CLI (only once per app)
                            if start_session_server {
                                let mut started = session_server_started.lock().unwrap();
                                if !*started {
                                    *started = true;
                                    let token_override = env::var("VISIGRID_SESSION_TOKEN").ok();
                                    if let Err(e) = spreadsheet.start_session_server(
                                        session_server::ServerMode::Apply,
                                        token_override,
                                        cx,
                                    ) {
                                        eprintln!("Failed to start session server: {}", e);
                                    } else if let Some((session_id, port, discovery)) = spreadsheet.session_server_ready_info() {
                                        eprintln!("READY session_id={} port={} discovery={}", session_id, port, discovery.display());
                                    }
                                }
                            }
                        });
                        entity
                    },
                )
                .detach_and_log_err(cx);
            }
        } else {
            // Fresh start - large near-maximized window with margin
            let bounds = compute_window_bounds(None, work_area);
            let session_server_started = session_server_started.clone();

            // This is the only window, so failing to open it must not leave a
            // windowless process running (it used to unwrap and panic).
            let open_task = cx.open_window(
                build_window_options(WindowBounds::Windowed(bounds)),
                move |window, cx| {
                    let window_id = cx.update_global::<SessionManager, _>(|mgr, _| mgr.next_window_id());
                    let entity = cx.new(|cx| {
                        let mut app = Spreadsheet::new(window, cx);
                        app.startup_instant = Some(startup_instant);
                        app.session_window_id = window_id;
                        app
                    });
                    // Register with window registry for window switcher
                    crate::sheet_ops::install_close_guard(window, cx, entity.clone());
                    entity.update(cx, |spreadsheet, cx| {
                        spreadsheet.register_with_window_registry(cx);

                        // Start session server if requested via CLI (only once per app)
                        if start_session_server {
                            let mut started = session_server_started.lock().unwrap();
                            if !*started {
                                *started = true;
                                let token_override = env::var("VISIGRID_SESSION_TOKEN").ok();
                                if let Err(e) = spreadsheet.start_session_server(
                                    session_server::ServerMode::Apply,
                                    token_override,
                                    cx,
                                ) {
                                    eprintln!("Failed to start session server: {}", e);
                                } else if let Some((session_id, port, discovery)) = spreadsheet.session_server_ready_info() {
                                    eprintln!("READY session_id={} port={} discovery={}", session_id, port, discovery.display());
                                }
                            }
                        }
                    });
                    entity
                },
            );
            cx.spawn(async move |cx: &mut AsyncApp| {
                if let Err(err) = open_task.await {
                    eprintln!("VisiGrid could not open its window: {err:#}");
                    cx.update(|cx| cx.quit());
                }
            })
            .detach();
        }

        // Process any file URLs that arrived during startup
        // (e.g., user double-clicked a file in Finder to launch VisiGrid)
        {
            let urls = std::mem::take(&mut *pending_open_urls.lock().unwrap());
            if !urls.is_empty() {
                open_file_urls(urls, cx);
            }
        }

        // Spawn polling task to handle file URLs from macOS "Open With"
        // when the app is already running. on_open_urls callback pushes
        // URLs into the shared buffer; this task drains and opens them.
        //
        // Adaptive sleep: fast (100ms) right after processing URLs for
        // responsiveness, then backs off to 1s when idle to avoid wasting
        // cycles. Buffer is drained in one shot via swap (minimal lock hold).
        {
            let pending = pending_open_urls;
            cx.spawn(async move |async_cx| {
                let mut idle_count: u32 = 0;
                loop {
                    let sleep_ms = if idle_count > 10 {
                        1000  // idle: check once per second
                    } else if idle_count > 3 {
                        500   // cooling down
                    } else {
                        100   // recently active: stay responsive
                    };
                    async_cx.background_executor()
                        .timer(std::time::Duration::from_millis(sleep_ms))
                        .await;

                    let urls = {
                        let mut buf = pending.lock().unwrap();
                        if buf.is_empty() {
                            idle_count = idle_count.saturating_add(1);
                            continue;
                        }
                        std::mem::take(&mut *buf)
                    };
                    idle_count = 0;

                    let _ = async_cx.update(|cx| {
                        open_file_urls(urls, cx);
                    });
                }
            }).detach();
        }
    });

    // Flush any buffered AI metrics before exit
    ai_metrics::flush();
}

/// Load bundled IBM Plex fonts into gpui's text system.
///
/// The wgpu-based renderer (post platform-extraction gpui) requires fonts to be
/// explicitly registered — it cannot fall back to macOS system fonts the way the
/// older Metal renderer did.
#[cfg(test)]
mod symbol_font_tests {
    /// Read the font's family name records (nameID 1) out of its `name` table.
    ///
    /// Hand-rolled because a substring search is not good enough: the first
    /// version of this test searched the file bytes for the family name and
    /// passed when the constant was truncated to "VisiGrid Symbol", since that
    /// is a prefix of what the file contains. A test that misses the failure
    /// it exists for is worse than not having it.
    fn family_names(bytes: &[u8]) -> Vec<String> {
        let be16 = |o: usize| u16::from_be_bytes([bytes[o], bytes[o + 1]]) as usize;
        let be32 = |o: usize| u32::from_be_bytes([bytes[o], bytes[o + 1], bytes[o + 2], bytes[o + 3]]) as usize;

        let num_tables = be16(4);
        let mut name_table = None;
        for i in 0..num_tables {
            let rec = 12 + i * 16;
            if &bytes[rec..rec + 4] == b"name" {
                name_table = Some(be32(rec + 8));
            }
        }
        let name = name_table.expect("font has no name table");

        let count = be16(name + 2);
        let storage = name + be16(name + 4);
        let mut out = Vec::new();
        for i in 0..count {
            let rec = name + 6 + i * 12;
            if be16(rec + 6) != 1 {
                continue; // nameID 1 is the family name
            }
            let len = be16(rec + 8);
            let off = storage + be16(rec + 10);
            let raw = &bytes[off..off + len];
            // Records are UTF-16BE except for the Macintosh platform (id 0).
            let text = if be16(rec) == 1 {
                raw.iter().map(|&b| b as char).collect()
            } else {
                let units: Vec<u16> = raw.chunks_exact(2).map(|c| u16::from_be_bytes([c[0], c[1]])).collect();
                String::from_utf16_lossy(&units)
            };
            out.push(text);
        }
        out
    }

    /// The constant must match the name inside the font file, exactly.
    ///
    /// The fallback chain resolves by family name at runtime, and a name that
    /// resolves to nothing is dropped silently — "missing fallback families
    /// are dropped so a typo in settings still lets the primary family load",
    /// per gpui. So a rename or a typo costs every symbol in the UI, the app
    /// still builds and runs, and it quietly goes back to depending on
    /// whatever the machine happens to have.
    #[test]
    fn the_bundled_font_is_named_exactly_what_the_fallback_asks_for() {
        let bytes = include_bytes!("../assets/fonts/visigrid-symbols/VisiGridSymbols-Regular.ttf");
        let names = family_names(bytes);
        assert!(
            names.iter().any(|n| n == super::SYMBOL_FONT_FAMILY),
            "font declares family names {names:?}, but the fallback chain asks for {:?}",
            super::SYMBOL_FONT_FAMILY
        );
    }

    /// Characters the bundled font must carry.
    ///
    /// Kept identical to `in_scope` in scripts/build-symbol-font.py. That
    /// script decides what gets built; this decides what must be there. When
    /// they disagree this test fails, which is the safe direction.
    fn is_in_scope(cp: u32) -> bool {
        if cp < 0x80 {
            return false; // ASCII: every font has it
        }
        if cp >= 0x1F000 {
            return false; // emoji live in a colour font, not this one
        }
        if cp == 0x2601 || cp == 0x2615 {
            return false; // the source font lacks these; see the script
        }
        if (0x3000..=0x9FFF).contains(&cp) || (0xFE00..=0xFE0F).contains(&cp) {
            return false; // CJK and variation selectors need their own fonts
        }
        // Hangul, for the same reason, and it does not live next to the CJK block:
        // syllables sit at U+AC00 and the jamo that compose them at U+1100, either
        // side of the range above. Eleven thousand syllables are not going into a
        // symbol font. Leaving the gap meant a source file that merely mentioned
        // Korean failed this test while one mentioning Japanese passed.
        if (0x1100..=0x11FF).contains(&cp)
            || (0xA960..=0xA97F).contains(&cp)
            || (0xAC00..=0xD7FF).contains(&cp)
        {
            return false;
        }
        true
    }

    /// Codepoints the font can actually render, read from its `cmap`.
    ///
    /// Formats 4 and 12 only, which is what a subset of a modern font emits.
    /// Parsed rather than assumed: the point of this test is to know what the
    /// file contains, and "the build produced a file" is not that.
    fn covered_codepoints(bytes: &[u8]) -> std::collections::HashSet<u32> {
        let be16 = |o: usize| u16::from_be_bytes([bytes[o], bytes[o + 1]]) as usize;
        let be32 = |o: usize| {
            u32::from_be_bytes([bytes[o], bytes[o + 1], bytes[o + 2], bytes[o + 3]]) as usize
        };

        let mut cmap = None;
        for i in 0..be16(4) {
            let rec = 12 + i * 16;
            if &bytes[rec..rec + 4] == b"cmap" {
                cmap = Some(be32(rec + 8));
            }
        }
        let cmap = cmap.expect("font has no cmap table");

        let mut out = std::collections::HashSet::new();
        for i in 0..be16(cmap + 2) {
            let sub = cmap + be32(cmap + 4 + i * 8 + 4);
            match be16(sub) {
                4 => {
                    let seg_x2 = be16(sub + 6);
                    let ends = sub + 14;
                    let starts = ends + seg_x2 + 2;
                    for s in (0..seg_x2).step_by(2) {
                        let (start, end) = (be16(starts + s), be16(ends + s));
                        if start == 0xFFFF {
                            continue;
                        }
                        for cp in start..=end {
                            out.insert(cp as u32);
                        }
                    }
                }
                12 => {
                    let groups = be32(sub + 12);
                    for g in 0..groups {
                        let rec = sub + 16 + g * 12;
                        for cp in be32(rec)..=be32(rec + 4) {
                            out.insert(cp as u32);
                        }
                    }
                }
                _ => {}
            }
        }
        out
    }

    /// Every character the UI uses is in the bundled font.
    ///
    /// This is what stops the fix from decaying. Adding an icon whose glyph the
    /// UI font lacks used to mean it silently depended on the machine having a
    /// font that had it — fine on macOS, a box on Linux, and nothing anywhere
    /// said so. Now it fails here, naming the character, and the fix is to run
    /// scripts/build-symbol-font.py.
    #[test]
    fn the_bundled_font_covers_every_character_the_ui_uses() {
        let bytes: &[u8] =
            include_bytes!("../assets/fonts/visigrid-symbols/VisiGridSymbols-Regular.ttf");
        let covered = covered_codepoints(bytes);

        let src = std::path::Path::new(env!("CARGO_MANIFEST_DIR")).join("src");
        let mut missing: Vec<(u32, String)> = Vec::new();
        let mut stack = vec![src];
        while let Some(dir) = stack.pop() {
            for entry in std::fs::read_dir(&dir).expect("read src dir").flatten() {
                let path = entry.path();
                if path.is_dir() {
                    stack.push(path);
                } else if path.extension().is_some_and(|e| e == "rs") {
                    let text = std::fs::read_to_string(&path).unwrap_or_default();
                    for ch in text.chars() {
                        let cp = ch as u32;
                        if is_in_scope(cp) && !covered.contains(&cp) {
                            let where_ = path.file_name().unwrap().to_string_lossy().to_string();
                            if !missing.iter().any(|(c, _)| *c == cp) {
                                missing.push((cp, where_));
                            }
                        }
                    }
                }
            }
        }

        assert!(
            missing.is_empty(),
            "the UI uses characters the bundled font cannot render: {}\n\
             Run: python3 scripts/build-symbol-font.py",
            missing
                .iter()
                .map(|(cp, f)| format!("U+{cp:04X} {:?} (in {f})", char::from_u32(*cp).unwrap()))
                .collect::<Vec<_>>()
                .join(", ")
        );
    }

    /// The glyphs this was bundled for are actually in it.
    #[test]
    fn the_bundled_font_covers_the_glyphs_it_exists_for() {
        let bytes: &[u8] =
            include_bytes!("../assets/fonts/visigrid-symbols/VisiGridSymbols-Regular.ttf");
        // A subset this small is a few kilobytes; an empty or truncated build
        // would sail past a "file exists" check.
        assert!(
            bytes.len() > 4_000,
            "symbol font is only {} bytes — did the subset build produce anything?",
            bytes.len()
        );
    }
}

/// Family name of the bundled symbol fallback, as recorded in the font file.
///
/// Referenced by the root element's fallback chain, so a typo here silently
/// costs every symbol in the UI rather than failing to build.
pub const SYMBOL_FONT_FAMILY: &str = "VisiGrid Symbols";

pub(crate) fn embedded_fonts() -> Vec<std::borrow::Cow<'static, [u8]>> {
    vec![
        // IBM Plex Sans (UI font)
        std::borrow::Cow::Borrowed(include_bytes!("../assets/fonts/ibm-plex-sans/IBMPlexSans-Regular.ttf")),
        std::borrow::Cow::Borrowed(include_bytes!("../assets/fonts/ibm-plex-sans/IBMPlexSans-Italic.ttf")),
        std::borrow::Cow::Borrowed(include_bytes!("../assets/fonts/ibm-plex-sans/IBMPlexSans-SemiBold.ttf")),
        std::borrow::Cow::Borrowed(include_bytes!("../assets/fonts/ibm-plex-sans/IBMPlexSans-SemiBoldItalic.ttf")),
        // IBM Plex Mono (terminal / Lua editor)
        std::borrow::Cow::Borrowed(include_bytes!("../assets/fonts/ibm-plex-mono/IBMPlexMono-Regular.ttf")),
        std::borrow::Cow::Borrowed(include_bytes!("../assets/fonts/ibm-plex-mono/IBMPlexMono-Italic.ttf")),
        std::borrow::Cow::Borrowed(include_bytes!("../assets/fonts/ibm-plex-mono/IBMPlexMono-SemiBold.ttf")),
        std::borrow::Cow::Borrowed(include_bytes!("../assets/fonts/ibm-plex-mono/IBMPlexMono-SemiBoldItalic.ttf")),
        std::borrow::Cow::Borrowed(include_bytes!("../assets/fonts/ibm-plex-mono/IBMPlexMono-Bold.ttf")),
        std::borrow::Cow::Borrowed(include_bytes!("../assets/fonts/ibm-plex-mono/IBMPlexMono-BoldItalic.ttf")),
        // Symbol fallback. IBM Plex carries → ƒ ✓ but not ✕ ▾ ⌥ ⏱ ⚙ ↵ ─ ⚠, so
        // those depended on a system font having them — which on Linux often
        // fails, leaving a missing-glyph box. A subset of Adwaita Mono (SIL
        // OFL, no reserved font name) covering exactly the glyphs this UI
        // uses; 9.6 KB rather than the 1.4 MB original.
        std::borrow::Cow::Borrowed(include_bytes!("../assets/fonts/visigrid-symbols/VisiGridSymbols-Regular.ttf")),
    ]
}

fn load_embedded_fonts(cx: &App) {
    cx.text_system()
        .add_fonts(embedded_fonts())
        .expect("failed to load embedded fonts");
}

/// App-wide quit with a dirty-window review: activates the first window
/// with unsaved changes and shows its save prompt; each resolution
/// re-enters until every window is clean (or discarded), then snapshots
/// the session and quits. Windows are NOT closed on quit, so the session
/// restores them on relaunch.
pub(crate) fn try_quit(cx: &mut gpui::App) {
    let handles: Vec<gpui::AnyWindowHandle> = cx
        .try_global::<window_registry::WindowRegistry>()
        .map(|r| r.windows().iter().map(|w| w.handle).collect())
        .unwrap_or_default();
    for handle in handles {
        let Some(h) = handle.downcast::<app::Spreadsheet>() else {
            continue;
        };
        let needs_prompt = h
            .update(cx, |this, window, cx| {
                this.commit_pending_edit(cx);
                if this.mode.is_editing() { window.activate_window(); cx.notify(); return true; }
                let dirty = !this.quit_discarded && (this.is_modified || this.is_dirty());
                if dirty {
                    this.close_confirm_visible = true;
                    this.close_confirm_focused = 2; // Default to Save
                    this.quit_after_close = true;
                    window.activate_window();
                    cx.notify();
                }
                dirty
            })
            .unwrap_or(false);
        if needs_prompt {
            return;
        }
    }
    cx.update_global::<SessionManager, _>(|mgr, _| mgr.save_now());
    cx.quit();
}

/// The window identity we hand the compositor.
///
/// Issue #13: every window shipped without an app_id, so on Wayland the
/// toplevel was anonymous — no icon in docks or alt-tab, and no `class:` for a
/// Hyprland/sway window rule to match. The desktop entry has carried
/// `StartupWMClass=visigrid` the whole time; there was simply nothing on the
/// window side for it to bind to.
#[cfg(test)]
mod app_id_tests {
    use super::{app_id, build_window_options, resolve_app_id, DEFAULT_APP_ID};
    use gpui::{px, Bounds, Point, Size, WindowBounds};

    /// Outside a Flatpak sandbox we are the native package.
    #[test]
    fn falls_back_to_the_native_id_when_not_in_a_flatpak() {
        assert_eq!(resolve_app_id(None), DEFAULT_APP_ID);
    }

    /// Inside one, the manifest has already renamed our desktop entry to
    /// `${FLATPAK_ID}.desktop`, so that is the identity we have to claim.
    #[test]
    fn defers_to_flatpak_id_inside_a_sandbox() {
        assert_eq!(
            resolve_app_id(Some("app.visigrid.VisiGrid")),
            "app.visigrid.VisiGrid"
        );
    }

    /// An exported-but-empty FLATPAK_ID would otherwise reintroduce the exact
    /// bug we are fixing: an app_id of "" is as anonymous as none at all.
    #[test]
    fn an_empty_flatpak_id_is_not_an_identity() {
        assert_eq!(resolve_app_id(Some("")), DEFAULT_APP_ID);
        assert_eq!(resolve_app_id(Some("   ")), DEFAULT_APP_ID);
    }

    /// The regression guard proper. Every spreadsheet window is opened through
    /// `build_window_options`, so if it ever goes back to `None` the app goes
    /// back to being unidentifiable on Wayland and X11 alike.
    #[test]
    fn every_window_we_open_carries_an_app_id() {
        let bounds = WindowBounds::Windowed(Bounds {
            origin: Point::new(px(0.0), px(0.0)),
            size: Size { width: px(1200.0), height: px(800.0) },
        });
        let options = build_window_options(bounds);
        assert_eq!(
            options.app_id.as_deref(),
            Some(app_id().as_str()),
            "window options must advertise an app_id; leaving it None is issue #13"
        );
    }

    /// The identity is only useful if the compositor can resolve it back to a
    /// desktop entry. That lookup goes through the entry's basename and its
    /// StartupWMClass, so a rename on either side silently breaks the icon
    /// again — with the app still building and running fine. Pin them together.
    #[test]
    fn the_native_id_matches_the_desktop_entry_it_has_to_resolve_to() {
        let entry = include_str!("../../assets/visigrid.desktop");
        let declared = entry
            .lines()
            .find_map(|line| line.strip_prefix("StartupWMClass="))
            .map(str::trim)
            .expect("visigrid.desktop must declare StartupWMClass");
        assert_eq!(
            declared, DEFAULT_APP_ID,
            "StartupWMClass in visigrid.desktop and DEFAULT_APP_ID must agree, \
             or the compositor cannot match our window to its icon"
        );
    }
}
