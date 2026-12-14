//! User settings (global, personal, persistent)
//!
//! These settings represent "How do I want spreadsheets to behave?"
//! They apply to every document and persist across sessions.

use serde::{Deserialize, Serialize};

use super::types::{AltAccelerators, DismissedTips, EnterBehavior, ModifierStyle, NumberLocaleSetting, PreferredAiCli, Setting};

/// User-level settings (global, persistent)
///
/// This is the top-level type for user preferences.
/// Stored in `~/.config/visigrid/settings.json`
#[derive(Debug, Clone, Default, Serialize, Deserialize)]
pub struct UserSettings {
    /// Visual appearance preferences
    #[serde(default)]
    pub appearance: AppearanceSettings,

    /// Cell editing behavior
    #[serde(default)]
    pub editing: EditingSettings,

    /// Keyboard navigation preferences
    #[serde(default)]
    pub navigation: NavigationSettings,

    /// Terminal behavior
    #[serde(default)]
    pub terminal: TerminalSettings,

    /// Tips and onboarding state
    #[serde(default)]
    pub tips: DismissedTips,
}

// ============================================================================
// Appearance settings
// ============================================================================

/// Visual appearance preferences
#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct AppearanceSettings {
    /// Personal command surface; malformed fields resolve independently.
    #[serde(default)]
    pub toolbar: super::ToolbarSettings,

    /// Color theme ID
    #[serde(default, skip_serializing_if = "Setting::is_inherit")]
    pub theme_id: Setting<String>,

    /// Default dimensions in logical pixels, before zoom. Explicit sheet sizes win.
    #[serde(default, skip_serializing_if = "Setting::is_inherit")]
    pub default_column_width: Setting<f32>,
    #[serde(default, skip_serializing_if = "Setting::is_inherit")]
    pub default_row_height: Setting<f32>,

    /// Cell font defaults. Sizes are points; explicit workbook formatting wins.
    #[serde(default, skip_serializing_if = "Setting::is_inherit")]
    pub default_font_family: Setting<String>,
    #[serde(default, skip_serializing_if = "Setting::is_inherit")]
    pub default_font_size: Setting<f32>,

    /// Show gridlines by default
    #[serde(default = "default_show_gridlines", skip_serializing_if = "Setting::is_inherit")]
    pub show_gridlines: Setting<bool>,

    #[serde(default, skip_serializing_if = "Setting::is_inherit")]
    pub limited_grid: Setting<bool>,

    /// Show reading previews when hovering over commented cells.
    #[serde(default, skip_serializing_if = "Setting::is_inherit")]
    pub show_comment_previews: Setting<bool>,

    /// Show format bar between formula bar and grid
    #[serde(default = "default_show_format_bar", skip_serializing_if = "Setting::is_inherit")]
    pub show_format_bar: Setting<bool>,
}

fn default_show_gridlines() -> Setting<bool> {
    Setting::Value(true)
}

fn default_show_format_bar() -> Setting<bool> {
    Setting::Value(true)
}

impl Default for AppearanceSettings {
    fn default() -> Self {
        Self {
            toolbar: Default::default(),
            theme_id: Setting::Inherit, // Use app default theme
            default_column_width: Setting::Inherit,
            default_row_height: Setting::Inherit,
            default_font_family: Setting::Inherit,
            default_font_size: Setting::Inherit,
            show_gridlines: Setting::Value(true),
            limited_grid: Setting::Inherit,
            show_format_bar: Setting::Value(true),
            show_comment_previews: Setting::Inherit,
        }
    }
}

// ============================================================================
// Editing settings
// ============================================================================

/// Cell editing behavior preferences
#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct EditingSettings {
    /// What happens after pressing Enter
    #[serde(default = "default_enter_behavior", skip_serializing_if = "Setting::is_inherit")]
    pub enter_behavior: Setting<EnterBehavior>,

    /// Allow typing directly to overwrite cell (vs requiring edit mode)
    #[serde(default = "default_allow_direct_edit", skip_serializing_if = "Setting::is_inherit")]
    pub allow_direct_edit: Setting<bool>,

    /// Ctrl+V pastes values only (Excel's most-requested unshipped setting).
    /// Full paste stays available via Paste Special > All.
    #[serde(default = "default_paste_values_by_default", skip_serializing_if = "Setting::is_inherit")]
    pub paste_values_by_default: Setting<bool>,

    /// Decimal separator for cell display and typed numbers. Inherit means
    /// System: follow the operating system's locale.
    #[serde(default, skip_serializing_if = "Setting::is_inherit")]
    pub number_locale: Setting<NumberLocaleSetting>,
}

fn default_enter_behavior() -> Setting<EnterBehavior> {
    Setting::Value(EnterBehavior::MoveDown)
}

fn default_allow_direct_edit() -> Setting<bool> {
    Setting::Value(true)
}

fn default_paste_values_by_default() -> Setting<bool> {
    Setting::Value(false)
}

impl Default for EditingSettings {
    fn default() -> Self {
        Self {
            enter_behavior: Setting::Value(EnterBehavior::MoveDown),
            allow_direct_edit: Setting::Value(true),
            paste_values_by_default: Setting::Value(false),
            number_locale: Setting::Inherit,
        }
    }
}

// ============================================================================
// Navigation settings
// ============================================================================

/// Keyboard navigation preferences
#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct NavigationSettings {
    /// Tab key moves right and commits (standard spreadsheet behavior)
    /// This is "locked" but shown in UI for documentation
    #[serde(default = "default_tab_moves_right", skip_serializing_if = "Setting::is_inherit")]
    pub tab_moves_right: Setting<bool>,

    /// Enable keyboard hints (Vimium-style 'g' to show jump labels)
    /// When enabled, pressing 'g' in navigation mode shows letter hints on cells.
    /// Type the hint letters to jump directly to that cell.
    #[serde(default, skip_serializing_if = "Setting::is_inherit")]
    pub keyboard_hints: Setting<bool>,

    /// Enable vim-style navigation (hjkl movement, i to edit)
    /// When enabled, letter keys become vim commands instead of starting cell edit.
    /// Press 'i' to enter edit mode (like vim insert).
    #[serde(default, skip_serializing_if = "Setting::is_inherit")]
    pub vim_mode: Setting<bool>,

    /// Keyboard modifier style (macOS only)
    /// "platform" = use Cmd for shortcuts (macOS native)
    /// "ctrl" = use Ctrl for shortcuts (Windows-style, for users switching from Windows)
    /// On Windows/Linux, this setting has no effect.
    #[serde(default = "default_modifier_style", skip_serializing_if = "Setting::is_inherit")]
    pub modifier_style: Setting<ModifierStyle>,

    /// Excel-style Alt menu accelerators (macOS only)
    /// When enabled, Alt+F opens File commands, Alt+E opens Edit, etc.
    /// Requires restart to take effect.
    #[serde(default, skip_serializing_if = "Setting::is_inherit")]
    pub alt_accelerators: Setting<AltAccelerators>,
}

fn default_tab_moves_right() -> Setting<bool> {
    Setting::Value(true)
}

fn default_modifier_style() -> Setting<ModifierStyle> {
    Setting::Value(ModifierStyle::Platform)
}

impl Default for NavigationSettings {
    fn default() -> Self {
        Self {
            tab_moves_right: Setting::Value(true),
            keyboard_hints: Setting::Value(false),
            vim_mode: Setting::Value(false),
            modifier_style: Setting::Value(ModifierStyle::Platform),
            alt_accelerators: Setting::Inherit,  // Disabled by default
        }
    }
}

// ============================================================================
// Terminal settings
// ============================================================================

/// Terminal behavior preferences
#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct TerminalSettings {
    /// Use bracketed paste mode when injecting context into the terminal.
    /// When ON (default), pasted text is wrapped in escape sequences that
    /// prevent shells from executing newlines as commands.
    /// Turn OFF if your terminal shows garbage characters from the escapes.
    #[serde(default = "default_bracketed_paste", skip_serializing_if = "Setting::is_inherit")]
    pub bracketed_paste: Setting<bool>,

    /// Preferred AI CLI when multiple are installed.
    /// "auto" = first found (Claude → Codex → Gemini).
    /// Set to "claude", "codex", or "gemini" to override.
    #[serde(default)]
    pub preferred_ai_cli: PreferredAiCli,

    /// When ON, structured results from vgrid --json commands are automatically
    /// opened as new sheets without showing the affordance bar.
    /// Default OFF — power users can flip it for a faster workflow.
    #[serde(default, skip_serializing_if = "Setting::is_inherit")]
    pub auto_open_structured_results: Setting<bool>,
}

fn default_bracketed_paste() -> Setting<bool> {
    Setting::Value(true)
}

impl Default for TerminalSettings {
    fn default() -> Self {
        Self {
            bracketed_paste: Setting::Value(true),
            preferred_ai_cli: PreferredAiCli::Auto,
            auto_open_structured_results: Setting::Inherit, // default OFF
        }
    }
}
