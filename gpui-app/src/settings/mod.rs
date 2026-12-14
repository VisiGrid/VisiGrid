//! Settings module for VisiGrid
//!
//! This module provides a centralized, strongly-typed settings system with:
//! - `UserSettings`: Personal preferences (global, persistent)
//! - `DocumentSettings`: Per-file settings (stored with document)
//! - `ResolvedSettings`: Runtime truth (merged from user + document + defaults)
//!
//! Key design decisions:
//! - All settings use `Setting<T>` for explicit three-state semantics (Inherit/Value)
//! - Settings are defined in one place - no distributed registration
//! - Files are the organizing principle (user.json, embedded in .vgrid)

mod toolbar;
pub use toolbar::{ToolbarLayout, ToolbarSettings};
mod types;
mod user;
mod document;
mod resolved;
mod persistence;
mod store;
mod fonts;
pub use fonts::*;
mod cell_sizes;
pub use cell_sizes::*;
mod number_locale;
pub use number_locale::*;

pub use types::*;
pub use document::*;
pub use persistence::*;
pub use store::*;

// Re-export UserSettings for internal tests
pub(crate) use user::UserSettings;
