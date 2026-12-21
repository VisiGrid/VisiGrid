use std::sync::Arc;
use serde::{Deserialize, Serialize};

use super::formula::parser::{self, ParsedExpr};

/// Horizontal text alignment
#[derive(Debug, Clone, Copy, Default, Serialize, Deserialize, PartialEq, Hash)]
pub enum Alignment {
    #[default]
    General,  // Auto: numbers right-align, text left-aligns (Excel default)
    Left,
    Center,
    Right,
    /// Center text across selected columns (Excel: Center Across Selection)
    CenterAcrossSelection,
}

/// Vertical text alignment
#[derive(Debug, Clone, Copy, Default, Serialize, Deserialize, PartialEq, Hash)]
pub enum VerticalAlignment {
    Top,
    #[default]
    Middle,
    Bottom,
}

/// Text overflow behavior
#[derive(Debug, Clone, Copy, Default, Serialize, Deserialize, PartialEq, Hash)]
pub enum TextOverflow {
    #[default]
    Clip,       // Text is clipped at cell boundary
    Wrap,       // Text wraps to multiple lines within the cell
    Overflow,   // Text overflows into adjacent empty cells
}

/// Semantic cell style. Base layer — explicit formatting overrides per-property.
/// Style remains attached until explicitly cleared.
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq, Hash, Serialize, Deserialize)]
pub enum CellStyle {
    #[default]
    None,
    Error,
    Warning,
    Success,
    Input,
    Total,
    Note,
}

impl CellStyle {
    /// The concrete properties this semantic style stands for (the light
    /// theme's colours), for readers that cannot draw the style itself: the
    /// xlsx export and the web grid. Explicit properties on a cell win over
    /// these (see [`CellFormat::drawn`]).
    pub fn resolved(self) -> CellFormatOverride {
        fn color(n: u32) -> [u8; 4] {
            [(n >> 16) as u8, (n >> 8) as u8, n as u8, 255]
        }
        let mut result = CellFormatOverride::default();
        let (bg, fg, border) = match self {
            CellStyle::None => return result,
            CellStyle::Error => (0xFEE4E2, 0xB42318, Some(0xD92D20)),
            CellStyle::Warning => (0xFEF0C7, 0xB54708, Some(0xF79009)),
            CellStyle::Success => (0xECFDF3, 0x067647, Some(0x12B76A)),
            CellStyle::Input => (0xEFF8FF, 0x2E90FA, Some(0x2E90FA)),
            CellStyle::Note => {
                result.italic = Some(true);
                (0xF9FAFB, 0x475467, None)
            }
            CellStyle::Total => {
                result.bold = Some(true);
                result.background_color = Some(Some(color(0xE2E3E5)));
                result.border_top = Some(CellBorder { style: BorderStyle::Thin, color: Some(color(0x101828)) });
                return result;
            }
        };
        result.background_color = Some(Some(color(bg)));
        result.font_color = Some(Some(color(fg)));
        if let Some(c) = border {
            let b = Some(CellBorder { style: BorderStyle::Thin, color: Some(color(c)) });
            result.border_left = b;
            result.border_right = b;
            result.border_top = b;
            result.border_bottom = b;
        }
        result
    }

    pub fn from_int(v: i32) -> Self {
        match v {
            1 => Self::Error,
            2 => Self::Warning,
            3 => Self::Success,
            4 => Self::Input,
            5 => Self::Total,
            6 => Self::Note,
            _ => Self::None,
        }
    }

    pub fn to_int(self) -> i32 {
        match self {
            Self::None => 0,
            Self::Error => 1,
            Self::Warning => 2,
            Self::Success => 3,
            Self::Input => 4,
            Self::Total => 5,
            Self::Note => 6,
        }
    }

    pub fn is_none(self) -> bool {
        matches!(self, Self::None)
    }

    pub fn label(self) -> &'static str {
        match self {
            Self::None => "None",
            Self::Error => "Error",
            Self::Warning => "Warning",
            Self::Success => "Success",
            Self::Input => "Input",
            Self::Total => "Total",
            Self::Note => "Note",
        }
    }
}

/// Date format style
#[derive(Debug, Clone, Copy, Default, Serialize, Deserialize, PartialEq, Hash)]
pub enum DateStyle {
    #[default]
    Short,      // 1/18/2026
    Long,       // January 18, 2026
    Iso,        // 2026-01-18
}

/// Negative number display style
#[derive(Debug, Clone, Copy, Default, Serialize, Deserialize, PartialEq, Hash)]
pub enum NegativeStyle {
    #[default]
    Minus,       // -1,234.56
    Parens,      // (1,234.56)
    RedMinus,    // -1,234.56 in red
    RedParens,   // (1,234.56) in red
}

impl NegativeStyle {
    /// True if this style should render the value in red
    pub fn is_red(&self) -> bool {
        matches!(self, NegativeStyle::RedMinus | NegativeStyle::RedParens)
    }

    /// True if this style uses parentheses instead of minus sign
    pub fn uses_parens(&self) -> bool {
        matches!(self, NegativeStyle::Parens | NegativeStyle::RedParens)
    }

    /// Convert to integer for storage (0-3)
    pub fn to_int(&self) -> i32 {
        match self {
            NegativeStyle::Minus => 0,
            NegativeStyle::Parens => 1,
            NegativeStyle::RedMinus => 2,
            NegativeStyle::RedParens => 3,
        }
    }

    /// Convert from integer (0-3), defaults to Minus for unknown values
    pub fn from_int(i: i32) -> Self {
        match i {
            1 => NegativeStyle::Parens,
            2 => NegativeStyle::RedMinus,
            3 => NegativeStyle::RedParens,
            _ => NegativeStyle::Minus,
        }
    }
}

/// Number format type
#[derive(Debug, Clone, Default, Serialize, Deserialize, PartialEq, Hash)]
pub enum NumberFormat {
    #[default]
    General,
    Number {
        decimals: u8,
        #[serde(default)]
        thousands: bool,
        #[serde(default)]
        negative: NegativeStyle,
    },
    Currency {
        decimals: u8,
        #[serde(default)]
        thousands: bool,
        #[serde(default)]
        negative: NegativeStyle,
        #[serde(default)]
        symbol: Option<String>,
    },
    Percent { decimals: u8 },
    Date { style: DateStyle },
    Time,      // HH:MM:SS (fractional day → time of day)
    DateTime,  // Date + Time combined
    /// Raw Excel format code (e.g. "#,##0.00", "$#,##0")
    Custom(String),
}

impl NumberFormat {
    /// UI default Number format: thousands separator on, negative minus
    pub fn number(decimals: u8) -> Self {
        NumberFormat::Number {
            decimals: decimals.min(10),
            thousands: true,
            negative: NegativeStyle::Minus,
        }
    }

    /// UI default Currency format: thousands separator on, negative parens, default $ symbol
    pub fn currency(decimals: u8) -> Self {
        NumberFormat::Currency {
            decimals: decimals.min(10),
            thousands: true,
            negative: NegativeStyle::Parens,
            symbol: None,
        }
    }

    /// Backward-compatible Number format (decoder default): no thousands, negative minus
    pub fn number_compat(decimals: u8) -> Self {
        NumberFormat::Number {
            decimals: decimals.min(10),
            thousands: false,
            negative: NegativeStyle::Minus,
        }
    }

    /// Backward-compatible Currency format (decoder default): no thousands, negative minus
    pub fn currency_compat(decimals: u8) -> Self {
        NumberFormat::Currency {
            decimals: decimals.min(10),
            thousands: false,
            negative: NegativeStyle::Minus,
            symbol: None,
        }
    }

    /// Returns decimals for Number/Currency/Percent, None for others
    pub fn decimals(&self) -> Option<u8> {
        match self {
            NumberFormat::Number { decimals, .. } => Some(*decimals),
            NumberFormat::Currency { decimals, .. } => Some(*decimals),
            NumberFormat::Percent { decimals } => Some(*decimals),
            _ => None,
        }
    }

    /// True when value < 0 and the negative style includes red coloring
    /// (not for a value that displays as zero, which has no minus sign)
    pub fn should_render_red(&self, value: f64) -> bool {
        if value >= 0.0 || shows_zero(&CellValue::format_signed(-value, self)) {
            return false;
        }
        match self {
            NumberFormat::Number { negative, .. } => negative.is_red(),
            NumberFormat::Currency { negative, .. } => negative.is_red(),
            _ => false,
        }
    }
}

/// Border style (line thickness)
#[derive(Debug, Clone, Copy, Default, Serialize, Deserialize, PartialEq, Eq, Hash)]
pub enum BorderStyle {
    #[default]
    None,
    Thin,      // 1px
    Medium,    // 2px
    Thick,     // 3px
}

impl BorderStyle {
    /// Numeric weight for precedence comparison: None(0) < Thin(1) < Medium(2) < Thick(3)
    pub fn weight(self) -> u8 {
        match self {
            BorderStyle::None => 0,
            BorderStyle::Thin => 1,
            BorderStyle::Medium => 2,
            BorderStyle::Thick => 3,
        }
    }
}

/// Border specification for a single cell edge
#[derive(Debug, Clone, Copy, Default, Serialize, Deserialize, PartialEq, Eq, Hash)]
pub struct CellBorder {
    pub style: BorderStyle,
    /// RGBA color. None = black. Stored but normalized to black in v0.2.2.
    pub color: Option<[u8; 4]>,
}

impl CellBorder {
    /// Returns true if this border should be rendered (has a visible style)
    pub fn is_set(&self) -> bool {
        self.style != BorderStyle::None
    }

    /// Creates a thin black border (the only style available in v0.2.2 UI)
    pub fn thin() -> Self {
        Self {
            style: BorderStyle::Thin,
            color: None,
        }
    }
}

/// Returns the winning border for a shared edge (precedence logic).
/// border_a takes precedence if set, otherwise border_b.
pub fn effective_border(border_a: CellBorder, border_b: CellBorder) -> CellBorder {
    if border_a.style != BorderStyle::None {
        border_a
    } else {
        border_b
    }
}

/// Returns the border with the strongest style (None < Thin < Medium < Thick).
/// Used for merged cell edge resolution: scan edge cells, keep the "thickest" border.
pub fn max_border(a: CellBorder, b: CellBorder) -> CellBorder {
    if a.style.weight() >= b.style.weight() { a } else { b }
}

/// Returns the border to actually draw.
/// Style is normalized to Thin (Medium/Thick rendered as Thin to avoid overlay complexity).
/// Color is preserved: None falls back to theme default at render time.
pub fn render_border(border: CellBorder) -> CellBorder {
    if border.style != BorderStyle::None {
        CellBorder {
            style: BorderStyle::Thin,
            color: border.color, // Preserve color
        }
    } else {
        border
    }
}

/// Cell formatting options
#[derive(Debug, Clone, Default, Serialize, Deserialize, PartialEq)]
pub struct CellFormat {
    pub bold: bool,
    pub italic: bool,
    pub underline: bool,
    pub strikethrough: bool,
    pub alignment: Alignment,
    pub vertical_alignment: VerticalAlignment,
    pub text_overflow: TextOverflow,
    pub number_format: NumberFormat,
    pub font_family: Option<String>,  // None = inherit from settings
    /// Font size in points. None = inherit from settings.
    #[serde(default)]
    pub font_size: Option<f32>,
    /// Font color as RGBA. None = inherit from theme.
    #[serde(default)]
    pub font_color: Option<[u8; 4]>,
    /// Background fill color as RGBA. None = transparent/default.
    #[serde(default)]
    pub background_color: Option<[u8; 4]>,
    /// Top edge border
    #[serde(default)]
    pub border_top: CellBorder,
    /// Right edge border
    #[serde(default)]
    pub border_right: CellBorder,
    /// Bottom edge border
    #[serde(default)]
    pub border_bottom: CellBorder,
    /// Left edge border
    #[serde(default)]
    pub border_left: CellBorder,
    /// Semantic cell style. Base layer — explicit formatting overrides per-property.
    #[serde(default)]
    pub cell_style: CellStyle,
}

/// Formats key the intern pool, so they hash and compare exactly.
///
/// `font_size` is the only float, and it is compared and hashed by its bits:
/// two cells asking for 11.0pt share one format. A NaN size would break the
/// reflexivity `Eq` promises, and nothing can produce one — sizes come from a
/// picker, a settings file or an xlsx `sz`, all parsed into finite values.
impl Eq for CellFormat {}

impl std::hash::Hash for CellFormat {
    fn hash<H: std::hash::Hasher>(&self, state: &mut H) {
        self.bold.hash(state);
        self.italic.hash(state);
        self.underline.hash(state);
        self.strikethrough.hash(state);
        self.alignment.hash(state);
        self.vertical_alignment.hash(state);
        self.text_overflow.hash(state);
        self.number_format.hash(state);
        self.font_family.hash(state);
        self.font_size.map(f32::to_bits).hash(state);
        self.font_color.hash(state);
        self.background_color.hash(state);
        self.border_top.hash(state);
        self.border_right.hash(state);
        self.border_bottom.hash(state);
        self.border_left.hash(state);
        self.cell_style.hash(state);
    }
}

impl CellFormat {
    /// This format as a reader without semantic styles should draw it: its
    /// `cell_style`'s colours, bold, italic and borders ([`CellStyle::resolved`])
    /// under its own explicit properties, and no `cell_style`.
    pub fn drawn(&self) -> CellFormat {
        let mut out = self.clone();
        if self.cell_style == CellStyle::None {
            return out;
        }
        let named = self.cell_style.resolved();
        out.cell_style = CellStyle::None;
        if out.background_color.is_none() {
            out.background_color = named.background_color.flatten();
        }
        if out.font_color.is_none() {
            out.font_color = named.font_color.flatten();
        }
        out.bold |= named.bold.unwrap_or(false);
        out.italic |= named.italic.unwrap_or(false);
        for (mine, theirs) in [
            (&mut out.border_top, named.border_top),
            (&mut out.border_right, named.border_right),
            (&mut out.border_bottom, named.border_bottom),
            (&mut out.border_left, named.border_left),
        ] {
            if mine.style == BorderStyle::None {
                if let Some(b) = theirs {
                    *mine = b;
                }
            }
        }
        out
    }

    /// Returns true when every field matches `CellFormat::default()`.
    ///
    /// Used by the native save path to skip persisting cells whose formatting
    /// is identical to the default. If new fields are added to CellFormat,
    /// the derived PartialEq ensures they are automatically included here.
    pub fn is_default(&self) -> bool {
        *self == Self::default()
    }

    /// Returns true if any border edge is set (non-None style).
    pub fn has_any_border(&self) -> bool {
        self.border_top.is_set() || self.border_right.is_set()
            || self.border_bottom.is_set() || self.border_left.is_set()
    }

    /// Merge a CellFormatOverride on top of this base format.
    /// Override fields that are `Some` replace the base; `None` fields keep the base value.
    pub fn merge_override(&self, ovr: &CellFormatOverride) -> CellFormat {
        CellFormat {
            bold: ovr.bold.unwrap_or(self.bold),
            italic: ovr.italic.unwrap_or(self.italic),
            underline: ovr.underline.unwrap_or(self.underline),
            strikethrough: ovr.strikethrough.unwrap_or(self.strikethrough),
            alignment: ovr.alignment.unwrap_or(self.alignment),
            vertical_alignment: ovr.vertical_alignment.unwrap_or(self.vertical_alignment),
            text_overflow: ovr.text_overflow.unwrap_or(self.text_overflow),
            number_format: ovr.number_format.clone().unwrap_or_else(|| self.number_format.clone()),
            font_family: ovr.font_family.clone().unwrap_or_else(|| self.font_family.clone()),
            font_size: ovr.font_size.unwrap_or(self.font_size),
            font_color: ovr.font_color.unwrap_or(self.font_color),
            background_color: ovr.background_color.unwrap_or(self.background_color),
            border_top: ovr.border_top.unwrap_or(self.border_top),
            border_right: ovr.border_right.unwrap_or(self.border_right),
            border_bottom: ovr.border_bottom.unwrap_or(self.border_bottom),
            border_left: ovr.border_left.unwrap_or(self.border_left),
            cell_style: ovr.cell_style.unwrap_or(self.cell_style),
        }
    }
}

/// Partial format override with all-Option fields.
/// Used during XLSX import to represent style deltas.
/// `None` = "not overridden, use base style"; `Some(v)` = "explicitly set to v".
#[derive(Debug, Clone, Default, PartialEq, Serialize, Deserialize)]
pub struct CellFormatOverride {
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub bold: Option<bool>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub italic: Option<bool>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub underline: Option<bool>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub strikethrough: Option<bool>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub alignment: Option<Alignment>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub vertical_alignment: Option<VerticalAlignment>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub text_overflow: Option<TextOverflow>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub number_format: Option<NumberFormat>,
    /// None = not overridden; Some(None) = explicitly inherit; Some(Some(s)) = explicitly set
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub font_family: Option<Option<String>>,
    /// None = not overridden; Some(None) = explicitly inherit; Some(Some(v)) = explicitly set
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub font_size: Option<Option<f32>>,
    /// None = not overridden; Some(None) = explicitly inherit; Some(Some(v)) = explicitly set
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub font_color: Option<Option<[u8; 4]>>,
    /// None = not overridden; Some(None) = explicitly inherit; Some(Some(v)) = explicitly set
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub background_color: Option<Option<[u8; 4]>>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub border_top: Option<CellBorder>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub border_right: Option<CellBorder>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub border_bottom: Option<CellBorder>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub border_left: Option<CellBorder>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub cell_style: Option<CellStyle>,
}

impl CellFormatOverride {
    /// Merge another override into this one. Properties set in `other`
    /// replace properties here; unset properties in `other` leave this
    /// override untouched (later-wins-per-property semantics).
    pub fn merge_from(&mut self, other: &Self) {
        macro_rules! take {
            ($field:ident) => {
                if other.$field.is_some() {
                    self.$field = other.$field.clone();
                }
            };
        }
        take!(bold);
        take!(italic);
        take!(underline);
        take!(strikethrough);
        take!(alignment);
        take!(vertical_alignment);
        take!(text_overflow);
        take!(number_format);
        take!(font_family);
        take!(font_size);
        take!(font_color);
        take!(background_color);
        take!(border_top);
        take!(border_right);
        take!(border_bottom);
        take!(border_left);
        take!(cell_style);
    }

    /// Apply this override's set properties onto a full format.
    pub fn apply_to(&self, format: &mut CellFormat) {
        macro_rules! apply {
            ($field:ident) => {
                if let Some(v) = &self.$field {
                    format.$field = v.clone();
                }
            };
        }
        apply!(bold);
        apply!(italic);
        apply!(underline);
        apply!(strikethrough);
        apply!(alignment);
        apply!(vertical_alignment);
        apply!(text_overflow);
        apply!(number_format);
        apply!(font_family);
        apply!(font_size);
        apply!(font_color);
        apply!(background_color);
        apply!(border_top);
        apply!(border_right);
        apply!(border_bottom);
        apply!(border_left);
        apply!(cell_style);
    }

    /// Convert a full CellFormat into an override where all fields are `Some`.
    pub fn from_format(format: &CellFormat) -> Self {
        Self {
            bold: Some(format.bold),
            italic: Some(format.italic),
            underline: Some(format.underline),
            strikethrough: Some(format.strikethrough),
            alignment: Some(format.alignment),
            vertical_alignment: Some(format.vertical_alignment),
            text_overflow: Some(format.text_overflow),
            number_format: Some(format.number_format.clone()),
            font_family: Some(format.font_family.clone()),
            font_size: Some(format.font_size),
            font_color: Some(format.font_color),
            background_color: Some(format.background_color),
            border_top: Some(format.border_top),
            border_right: Some(format.border_right),
            border_bottom: Some(format.border_bottom),
            border_left: Some(format.border_left),
            cell_style: Some(format.cell_style),
        }
    }
}

#[derive(Debug, Clone, Serialize, Deserialize)]
#[derive(Default)]
pub enum CellValue {
    #[default]
    Empty,
    Text(String),
    Number(f64),
    #[serde(skip)]
    /// The AST is boxed: it is 64 bytes, and every variant of this enum — so
    /// every cell in the workbook, formula or not — was sized to hold it.
    Formula { source: String, ast: Option<Box<ParsedExpr>> },
}


// Excel serial date epoch: December 30, 1899 (day 0)
// Excel has a famous bug: it treats 1900 as a leap year (it wasn't).
// Serial 60 = Feb 29, 1900 in Excel, which doesn't exist in reality.
// We replicate this bug for Excel compatibility.

/// Convert year/month/day to Excel serial date number (1900 date system)
/// Replicates Excel's 1900 leap year bug for compatibility.
pub fn date_to_serial(year: i32, month: u32, day: u32) -> f64 {
    // Handle the fake Feb 29, 1900
    if year == 1900 && month == 2 && day == 29 {
        return 60.0;
    }

    // Calculate days from 1900-01-01 (serial 1)
    let mut serial: i64 = 0;

    // Add days for complete years from 1900 to year-1
    for y in 1900..year {
        serial += if is_leap_year(y) { 366 } else { 365 };
    }

    // Add days for complete months in the current year
    let days_in_month = days_in_month_for_year(year);
    for m in 1..month {
        serial += days_in_month[(m - 1) as usize] as i64;
    }

    // Add days in current month
    serial += day as i64;

    // Excel's bug: dates on or after March 1, 1900 are off by 1
    // because Excel thinks Feb 29, 1900 existed (serial 60)
    // So we add 1 to account for the fake leap day
    if year > 1900 || (year == 1900 && month >= 3) {
        serial += 1;
    }

    serial as f64
}

/// Convert Excel serial date number to (year, month, day) (1900 date system)
/// Handles Excel's 1900 leap year bug for compatibility.
pub fn serial_to_date(serial: f64) -> (i32, u32, u32) {
    let serial = serial.floor() as i64;

    // Handle special cases
    if serial < 1 {
        return (1900, 1, 1);
    }

    // Excel's fake Feb 29, 1900
    if serial == 60 {
        return (1900, 2, 29);
    }

    // For serials > 60, we need to subtract 1 to account for the fake leap day
    // before doing the real calendar math
    let adjusted_serial = if serial > 60 { serial - 1 } else { serial };

    // Now convert using correct calendar (where 1900 is NOT a leap year)
    let mut remaining = adjusted_serial - 1; // serial 1 = Jan 1, 1900
    let mut year = 1900i32;

    // Find the year
    loop {
        let days_in_year = if is_leap_year(year) { 366 } else { 365 };
        if remaining < days_in_year {
            break;
        }
        remaining -= days_in_year;
        year += 1;
    }

    // Find the month
    let days_in_month = days_in_month_for_year(year);
    let mut month = 1u32;
    for &days in &days_in_month {
        if remaining < days as i64 {
            break;
        }
        remaining -= days as i64;
        month += 1;
    }

    let day = (remaining + 1) as u32;
    (year, month, day)
}

/// Check if a year is a leap year (correct Gregorian calendar)
fn is_leap_year(year: i32) -> bool {
    (year % 4 == 0 && year % 100 != 0) || (year % 400 == 0)
}

/// Get days in each month for a given year
fn days_in_month_for_year(year: i32) -> [u8; 12] {
    if is_leap_year(year) {
        [31, 29, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31]
    } else {
        [31, 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31]
    }
}

/// Convert from 1904 date system serial to 1900 date system serial
/// Mac Excel uses 1904 system; Windows Excel uses 1900 system.
/// The difference is 1462 days.
pub fn serial_1904_to_1900(serial_1904: f64) -> f64 {
    // 1904 system has epoch Jan 1, 1904
    // 1900 system has epoch Jan 1, 1900 (with the fake Feb 29)
    // The difference is 1462 days
    serial_1904 + 1462.0
}

/// Format an f64 for display/editing with limited significant digits.
///
/// Float64 has ~15-17 significant decimal digits of precision. We limit
/// display to 15 significant digits to avoid showing "false precision" -
/// digits that can't actually be modified because they exceed float64's
/// representable precision. This matches Excel's behavior.
pub fn format_f64_display(n: f64) -> String {
    // Handle special cases
    if !n.is_finite() {
        return n.to_string();
    }
    if n == 0.0 {
        return "0".to_string();
    }

    // For integers that fit in i64, show without decimal
    if n.fract() == 0.0 && n.abs() < 1e15 {
        return format!("{}", n as i64);
    }

    // Format with 15 significant digits (float64 precision limit)
    // Using {:.*} with precision based on magnitude
    let abs = n.abs();
    let magnitude = abs.log10().floor() as i32;

    // Calculate decimal places needed for 15 significant digits
    // For 1234.5, magnitude=3, we want 15-4=11 decimals
    // For 0.001234, magnitude=-3, we want 15-(-2)=17 decimals (but cap at 15)
    let decimal_places = (14 - magnitude).clamp(0, 15) as usize;

    let formatted = format!("{:.*}", decimal_places, n);

    // Trim trailing zeros after decimal point, but keep at least one decimal
    // if there was a decimal point
    if formatted.contains('.') {
        let trimmed = formatted.trim_end_matches('0');
        if trimmed.ends_with('.') {
            trimmed.trim_end_matches('.').to_string()
        } else {
            trimmed.to_string()
        }
    } else {
        formatted
    }
}

/// Format a serial date according to style
pub fn format_date(serial: f64, style: DateStyle) -> String {
    let (year, month, day) = serial_to_date(serial);

    match style {
        DateStyle::Short => format!("{}/{}/{}", month, day, year),
        DateStyle::Long => {
            let month_name = match month {
                1 => "January", 2 => "February", 3 => "March", 4 => "April",
                5 => "May", 6 => "June", 7 => "July", 8 => "August",
                9 => "September", 10 => "October", 11 => "November", 12 => "December",
                _ => "Unknown",
            };
            format!("{} {}, {}", month_name, day, year)
        }
        DateStyle::Iso => format!("{:04}-{:02}-{:02}", year, month, day),
    }
}

/// Format the time portion of a serial (fractional part)
/// Time is stored as fraction of a day: 0.5 = 12:00:00, 0.25 = 6:00:00
pub fn format_time(serial: f64) -> String {
    let fraction = serial.fract().abs();
    let total_seconds = (fraction * 86400.0).round() as u32; // 86400 = 24*60*60

    let hours = total_seconds / 3600;
    let minutes = (total_seconds % 3600) / 60;
    let seconds = total_seconds % 60;

    format!("{:02}:{:02}:{:02}", hours, minutes, seconds)
}

/// Convert time components to serial fraction
pub fn time_to_serial(hours: u32, minutes: u32, seconds: u32) -> f64 {
    let total_seconds = hours * 3600 + minutes * 60 + seconds;
    total_seconds as f64 / 86400.0
}

/// Format a number using a raw Excel format code string.
///
/// Covers common finance patterns:
/// - `#,##0` / `#,##0.00` → thousands separator with decimals
/// - `(#,##0.00)` → negative parentheses
/// - `$#,##0` / `$#,##0.00` → dollar + thousands
/// - `0%` / `0.00%` → percent
/// - Unknown codes → plain formatted number
pub fn format_with_custom_code(n: f64, code: &str) -> String {
    // Step 1: Strip quoted literal text from the format code.
    // Excel wraps literal characters in double quotes: "$"#,##0 or #,##0.00" USD"
    // Also handle backslash-escaped single characters: \$ → $
    // We extract prefix/suffix literals and a clean numeric pattern.
    let clean_code = strip_format_quotes(code);

    // Strip accounting padding characters (_ and *) and surrounding whitespace
    // _ followed by a char means "leave space equal to that char's width" → strip both
    // * followed by a char means "repeat that char to fill" → strip both
    let clean = strip_accounting_padding(&clean_code);

    // Check for multi-section format (positive;negative;zero)
    // Must split carefully: semicolons inside quotes were already resolved above
    let section = if clean.contains(';') {
        let sections: Vec<&str> = clean.split(';').collect();
        if n < 0.0 && sections.len() >= 2 {
            sections[1].trim()
        } else if n == 0.0 && sections.len() >= 3 {
            sections[2].trim()
        } else {
            sections[0].trim()
        }
    } else {
        clean.as_str()
    };

    // Detect negative parentheses pattern: e.g. "(#,##0.00)" or "($#,##0.00)"
    let (use_parens, inner) = if section.starts_with('(') && section.ends_with(')') {
        (true, &section[1..section.len() - 1])
    } else {
        (false, section)
    };

    // Split into: prefix literals, numeric pattern, suffix literals
    // e.g. "$#,##0.00 USD" → prefix="$", pattern="#,##0.00", suffix=" USD"
    let (prefix, pattern, suffix) = split_format_parts(inner);

    // Detect percent suffix (in the numeric pattern or suffix)
    let (is_percent, pattern, suffix) = if pattern.ends_with('%') {
        (true, &pattern[..pattern.len() - 1], suffix)
    } else if suffix.starts_with('%') {
        (true, pattern, &suffix[1..])
    } else {
        (false, pattern, suffix)
    };

    // If pattern has no number format characters (#, 0), treat as literal text
    if !pattern.contains('#') && !pattern.contains('0') {
        return section.to_string();
    }

    let value = if is_percent { n * 100.0 } else { n.abs() };

    // Count decimal places from pattern
    let decimals = if let Some(dot_pos) = pattern.find('.') {
        pattern[dot_pos + 1..].chars().take_while(|&c| c == '0' || c == '#').count()
    } else {
        0
    };

    // Check for thousands separator
    let use_thousands = pattern.contains(',');

    // Format the number
    let formatted_num = if use_thousands {
        format_with_thousands(value, decimals)
    } else {
        format!("{:.*}", decimals, value)
    };

    // Assemble result with prefix and suffix
    let pct = if is_percent { "%" } else { "" };
    let abs_result = format!("{}{}{}{}", prefix, formatted_num, pct, suffix);

    if use_parens && n < 0.0 {
        format!("({})", abs_result)
    } else if !use_parens && n < 0.0 && !is_percent {
        format!("-{}", abs_result)
    } else {
        abs_result
    }
}

/// Strip double-quoted literal text and backslash-escaped characters from a format code.
/// Replaces "text" with the literal text (no quotes) and \c with c.
fn strip_format_quotes(code: &str) -> String {
    let mut result = String::with_capacity(code.len());
    let mut chars = code.chars().peekable();
    while let Some(c) = chars.next() {
        match c {
            '"' => {
                // Consume everything until closing quote
                for inner in chars.by_ref() {
                    if inner == '"' {
                        break;
                    }
                    result.push(inner);
                }
            }
            '\\' => {
                // Next character is a literal
                if let Some(escaped) = chars.next() {
                    result.push(escaped);
                }
            }
            _ => result.push(c),
        }
    }
    result
}

/// Strip accounting padding characters: _X (space for width of X) and *X (repeat X to fill).
/// Both consume the next character after them.
fn strip_accounting_padding(code: &str) -> String {
    let mut result = String::with_capacity(code.len());
    let mut chars = code.chars().peekable();
    while let Some(c) = chars.next() {
        match c {
            '_' | '*' => {
                // Skip the next character (the padding/fill character)
                chars.next();
            }
            _ => result.push(c),
        }
    }
    result.trim().to_string()
}

/// Split a format section into prefix literals, numeric pattern, and suffix literals.
/// The numeric pattern is the portion containing #, 0, comma, dot.
/// Everything before the first format char is prefix; everything after the last is suffix.
/// e.g. "$#,##0.00 USD" → ("$", "#,##0.00", " USD")
fn split_format_parts(section: &str) -> (&str, &str, &str) {
    let format_chars = |c: char| matches!(c, '#' | '0' | ',' | '.');

    let first = section.find(format_chars);
    let last = section.rfind(format_chars);

    match (first, last) {
        (Some(f), Some(l)) => {
            let prefix = &section[..f];
            let pattern = &section[f..=l];
            let suffix = &section[l + 1..];
            (prefix, pattern, suffix)
        }
        _ => {
            // No format characters found — treat entire section as literal
            (section, "", "")
        }
    }
}

/// Whether a formatted value is zero: no digit other than 0 in it.
fn shows_zero(formatted: &str) -> bool {
    !formatted.bytes().any(|b| (b'1'..=b'9').contains(&b))
}

fn group_integer_digits(raw: &str) -> String {
    let mut result = String::with_capacity(raw.len() + raw.len() / 3);
    for (i, ch) in raw.chars().enumerate() {
        if i > 0 && (raw.len() - i).is_multiple_of(3) {
            result.push(',');
        }
        result.push(ch);
    }
    result
}

/// Format an absolute value with optional thousands grouping.
/// Decimals clamped to 0..=10.
fn format_grouped(abs: f64, decimals: u8, thousands: bool) -> String {
    if !abs.is_finite() {
        return abs.to_string();
    }
    let abs = abs.abs();
    let decimals = decimals.min(10) as u32;

    // Above 2^52, every finite f64 is already an exact integer (ULP >= 1.0),
    // so rounding is a no-op and fractional digits are always zeros.
    // Fixed precision zero produces the exact integer decimal digits across
    // the full finite f64 range without shortest-round-trip rounding,
    // scientific notation, or integer-cast saturation.
    const EXACT_INTEGER_THRESHOLD: f64 = 4_503_599_627_370_496.0; // 2^52
    let (int_raw, frac_part) = if abs >= EXACT_INTEGER_THRESHOLD {
        (format!("{abs:.0}"), 0)
    } else {
        let scale = 10_u64.pow(decimals);
        let scaled = (abs * scale as f64).round();
        // Keep the existing scaled-then-rounded path while `scaled` stays
        // within f64's exact integer range (<= 2^53), preserving rounding for
        // ordinary values. When scaling would lose precision or overflow i64
        // (e.g. 1e9 at 10 decimals), split integer and fractional parts first.
        const MAX_EXACT_SCALED: f64 = 9_007_199_254_740_992.0; // 2^53
        let (int_part, frac_part) = if scaled <= MAX_EXACT_SCALED {
            let scaled = scaled as u64;
            (scaled / scale, scaled % scale)
        } else {
            let mut int_part = abs.trunc() as u64;
            let mut frac_part = (abs.fract() * scale as f64).round() as u64;
            if frac_part >= scale {
                int_part += 1;
                frac_part -= scale;
            }
            (int_part, frac_part)
        };
        (int_part.to_string(), frac_part)
    };

    let int_str = if thousands {
        group_integer_digits(&int_raw)
    } else {
        int_raw
    };

    if decimals == 0 {
        int_str
    } else {
        format!("{}.{:0>width$}", int_str, frac_part, width = decimals as usize)
    }
}

/// Format a number with thousands separators
fn format_with_thousands(n: f64, decimals: usize) -> String {
    let abs = n.abs();
    let integer_part = abs.trunc() as u64;
    let int_str = integer_part.to_string();

    // Insert commas every 3 digits from the right
    let mut with_commas = String::with_capacity(int_str.len() + int_str.len() / 3);
    for (i, ch) in int_str.chars().enumerate() {
        if i > 0 && (int_str.len() - i).is_multiple_of(3) {
            with_commas.push(',');
        }
        with_commas.push(ch);
    }

    if decimals > 0 {
        let frac = abs.fract();
        let frac_str = format!("{:.*}", decimals, frac);
        // frac_str is like "0.12", take everything after the dot
        let dot_pos = frac_str.find('.').unwrap_or(1);
        format!("{}.{}", with_commas, &frac_str[dot_pos + 1..])
    } else {
        with_commas
    }
}

/// Try to parse a date string, returns serial number if successful
pub fn parse_date(input: &str) -> Option<f64> {
    let trimmed = input.trim();

    // Try ISO format: YYYY-MM-DD
    if let Some((year, rest)) = trimmed.split_once('-') {
        if let Some((month, day)) = rest.split_once('-') {
            if let (Ok(y), Ok(m), Ok(d)) = (year.parse::<i32>(), month.parse::<u32>(), day.parse::<u32>()) {
                if (1..=12).contains(&m) && (1..=31).contains(&d) && (1900..=9999).contains(&y) {
                    return Some(date_to_serial(y, m, d));
                }
            }
        }
    }

    // Try US format: M/D/YYYY or MM/DD/YYYY
    if let Some((month, rest)) = trimmed.split_once('/') {
        if let Some((day, year)) = rest.split_once('/') {
            if let (Ok(m), Ok(d), Ok(y)) = (month.parse::<u32>(), day.parse::<u32>(), year.parse::<i32>()) {
                if (1..=12).contains(&m) && (1..=31).contains(&d) && (1900..=9999).contains(&y) {
                    return Some(date_to_serial(y, m, d));
                }
            }
        }
    }

    None
}

/// Recognize a date a person typed or pasted into a cell, the way Excel does
/// on entry: `2026-12-02` (ISO), `12/2/2026` or `12/2/26` (US month first).
/// Returns the serial and the style the date was written in.
///
/// Strict on purpose: the year is required (so `1/2` and `1-2` stay text, as
/// do part numbers), the date must exist (`2/31/2026` stays text) and nothing
/// may surround it. Two-digit years follow Excel: 00–29 are 2000–2029, 30–99
/// are 1930–1999.
pub fn parse_date_entry(input: &str) -> Option<(f64, DateStyle)> {
    fn digits(s: &str, min: usize, max: usize) -> Option<u32> {
        if s.len() < min || s.len() > max || !s.bytes().all(|b| b.is_ascii_digit()) {
            return None;
        }
        s.parse().ok()
    }
    fn valid(y: i32, m: u32, d: u32) -> Option<f64> {
        if !(1900..=9999).contains(&y) || !(1..=12).contains(&m) || d == 0 || (y == 1900 && m == 2 && d == 29) {
            return None;
        }
        let serial = date_to_serial(y, m, d);
        (serial_to_date(serial) == (y, m, d)).then_some(serial)
    }

    let s = input.trim();
    let iso: Vec<&str> = s.split('-').collect();
    if iso.len() == 3 {
        let y = digits(iso[0], 4, 4)? as i32;
        let m = digits(iso[1], 1, 2)?;
        let d = digits(iso[2], 1, 2)?;
        return valid(y, m, d).map(|n| (n, DateStyle::Iso));
    }
    let us: Vec<&str> = s.split('/').collect();
    if us.len() == 3 {
        let m = digits(us[0], 1, 2)?;
        let d = digits(us[1], 1, 2)?;
        let y = match us[2].len() {
            2 => {
                let yy = digits(us[2], 2, 2)? as i32;
                if yy < 30 { 2000 + yy } else { 1900 + yy }
            }
            4 => digits(us[2], 4, 4)? as i32,
            _ => return None,
        };
        return valid(y, m, d).map(|n| (n, DateStyle::Short));
    }
    None
}

/// The text to put in the editor for a number shown as a date, so editing a
/// date shows the date rather than its serial, and committing it unchanged
/// reads back as the same date. `None` when the number is not a whole-day
/// date (a time of day would be lost) or the format is not a date.
pub fn date_edit_text(value: f64, format: &NumberFormat) -> Option<String> {
    let style = match format {
        NumberFormat::Date { style: DateStyle::Iso } => DateStyle::Iso,
        NumberFormat::Date { .. } => DateStyle::Short,
        _ => return None,
    };
    if value.fract() != 0.0 || value < 1.0 || value == 60.0 {
        return None;
    }
    let text = format_date(value, style);
    (parse_date_entry(&text).map(|(n, _)| n) == Some(value)).then_some(text)
}

/// Parse a string that looks like a formatted number with commas, optional currency
/// symbol, optional negative sign or parenthesized negative.
///
/// Accepts: `1,234` · `5,369.89` · `$1,234.56` · `-17,616.16` · `(500)` · `($1,234.56)`
/// Rejects: `ACME, Inc.` · `1,23` (bad grouping) · letters · European format
pub fn try_parse_number(s: &str) -> Option<f64> {
    let s = s.trim();
    if s.is_empty() {
        return None;
    }

    let mut chars = s.as_bytes();
    let mut negative = false;

    // Detect parenthesized negative: (...)
    let parens = chars.first() == Some(&b'(') && chars.last() == Some(&b')');
    if parens {
        chars = &chars[1..chars.len() - 1];
        if chars.is_empty() {
            return None;
        }
        negative = true;
    }

    // Strip leading '$'
    if chars.first() == Some(&b'$') {
        chars = &chars[1..];
        if chars.is_empty() {
            return None;
        }
    }

    // Detect leading '-'
    if chars.first() == Some(&b'-') {
        if negative {
            return None; // both parens and minus
        }
        negative = true;
        chars = &chars[1..];
        if chars.is_empty() {
            return None;
        }
    }

    // Strip '$' after '-' (handle -$1,234)
    if chars.first() == Some(&b'$') {
        chars = &chars[1..];
        if chars.is_empty() {
            return None;
        }
    }

    // Split on '.' — 0 or 1 dots allowed
    let s = std::str::from_utf8(chars).ok()?;
    let mut dot_parts = s.splitn(3, '.');
    let int_part = dot_parts.next()?;
    let frac_part = dot_parts.next(); // None or Some
    if dot_parts.next().is_some() {
        return None; // more than one dot
    }

    // Validate integer part
    if int_part.is_empty() {
        return None;
    }
    let has_commas = int_part.contains(',');
    if has_commas {
        let groups: Vec<&str> = int_part.split(',').collect();
        // First group: 1–3 digits
        let first = groups[0];
        if first.is_empty() || first.len() > 3 {
            return None;
        }
        if !first.bytes().all(|b| b.is_ascii_digit()) {
            return None;
        }
        // Subsequent groups: exactly 3 digits each
        for group in &groups[1..] {
            if group.len() != 3 {
                return None;
            }
            if !group.bytes().all(|b| b.is_ascii_digit()) {
                return None;
            }
        }
    } else {
        if !int_part.bytes().all(|b| b.is_ascii_digit()) {
            return None;
        }
    }

    // Validate fractional part
    if let Some(frac) = frac_part {
        if frac.is_empty() || !frac.bytes().all(|b| b.is_ascii_digit()) {
            return None;
        }
    }

    // Build clean number string and parse
    let mut clean = String::with_capacity(s.len());
    for &b in int_part.as_bytes() {
        if b != b',' {
            clean.push(b as char);
        }
    }
    if let Some(frac) = frac_part {
        clean.push('.');
        clean.push_str(frac);
    }

    let mut n: f64 = clean.parse().ok()?;
    if negative {
        n = -n;
    }
    Some(n)
}

/// Parse text as a spreadsheet number: what `f64::from_str` accepts, minus the words.
///
/// Rust's parser reads "NaN", "inf" and "infinity" as numbers. A spreadsheet does not —
/// in Excel they are text — and letting them through stored a NaN in the cell, which
/// then panicked MEDIAN's sort (#34). Every place that turns cell text into a number
/// goes through this so typed input, range reads and coercion agree.
pub fn parse_finite(s: &str) -> Option<f64> {
    s.parse::<f64>().ok().filter(|n| n.is_finite())
}

/// A number written for another program to read back: the shortest text that
/// parses to exactly the same f64. Whole numbers below 2^53 print as integers;
/// very large or very small magnitudes use E notation so a 1e300 does not become
/// three hundred digits.
pub fn interchange_number(n: f64) -> String {
    if !n.is_finite() {
        return "#NUM!".to_string();
    }
    let a = n.abs();
    if n.fract() == 0.0 && a < 9_007_199_254_740_992.0 {
        return format!("{}", n as i64);
    }
    if a >= 1e21 || (a != 0.0 && a < 1e-6) {
        return format!("{:E}", n);
    }
    format!("{}", n)
}

impl CellValue {
    pub fn from_input(input: &str) -> Self {
        let trimmed = input.trim();

        if trimmed.is_empty() {
            return CellValue::Empty;
        }

        if trimmed.starts_with('=') {
            let ast = parser::parse(trimmed).ok().map(Box::new);
            return CellValue::Formula {
                source: trimmed.to_string(),
                ast,
            };
        }

        // Percent suffix: "1%" → 0.01, " -1,000 % " → -10.0
        if let Some(pct) = trimmed.strip_suffix('%') {
            let pct_clean: String = pct.chars()
                .filter(|c| !c.is_whitespace() && *c != ',')
                .collect();
            if let Some(n) = parse_finite(&pct_clean) {
                return CellValue::Number(n / 100.0);
            }
        }

        // Formatted numbers with commas/currency: "5,369.89", "$1,234.56", "(500)"
        if let Some(n) = try_parse_number(trimmed) {
            return CellValue::Number(n);
        }

        if let Some(num) = parse_finite(trimmed) {
            return CellValue::Number(num);
        }

        CellValue::Text(trimmed.to_string())
    }

    /// Borrow this value as a [`ValueRef`], the storage-independent form.
    pub fn as_ref(&self) -> ValueRef<'_> {
        match self {
            CellValue::Empty => ValueRef::Empty,
            CellValue::Text(s) => ValueRef::Text(s),
            CellValue::Number(n) => ValueRef::Number(*n),
            CellValue::Formula { source, ast } => ValueRef::Formula { source, ast: ast.as_deref() },
        }
    }

    pub fn raw_display(&self) -> String {
        self.as_ref().raw_display()
    }

    /// Check if this cell contains a cycle error (#CYCLE!).
    pub fn is_cycle_error(&self) -> bool {
        self.as_ref().is_cycle_error()
    }

    /// Format a number according to the specified format. A negative value
    /// that rounds to zero at the shown precision displays as zero, with no
    /// minus sign or parentheses: a balanced total that is -2.8e-17 in
    /// floating point, or -0.004 at two decimals, shows 0.00.
    pub fn format_number(n: f64, format: &NumberFormat) -> String {
        if n.is_sign_negative() && !matches!(format, NumberFormat::Date { .. } | NumberFormat::Time | NumberFormat::DateTime) {
            let unsigned = Self::format_signed(-n, format);
            if shows_zero(&unsigned) {
                // A custom code renders it as 0, so a zero section applies:
                // #,##0.00;(#,##0.00);"-" shows "-", as a true 0 does
                return match format {
                    NumberFormat::Custom(_) => Self::format_signed(0.0, format),
                    _ => unsigned,
                };
            }
        }
        Self::format_signed(n, format)
    }

    fn format_signed(n: f64, format: &NumberFormat) -> String {
        match format {
            NumberFormat::General => {
                if n.fract() == 0.0 && n.abs() < 1e15 {
                    format!("{}", n as i64)
                } else {
                    format!("{:.2}", n)
                }
            }
            NumberFormat::Number { decimals, thousands, negative } => {
                let formatted = format_grouped(n.abs(), *decimals, *thousands);
                if n < 0.0 {
                    if negative.uses_parens() {
                        format!("({})", formatted)
                    } else {
                        format!("-{}", formatted)
                    }
                } else {
                    formatted
                }
            }
            NumberFormat::Currency { decimals, thousands, negative, symbol } => {
                let sym = symbol.as_deref().unwrap_or("$");
                let formatted = format_grouped(n.abs(), *decimals, *thousands);
                let prefixed = format!("{}{}", sym, formatted);
                if n < 0.0 {
                    if negative.uses_parens() {
                        format!("({})", prefixed)
                    } else {
                        format!("-{}", prefixed)
                    }
                } else {
                    prefixed
                }
            }
            NumberFormat::Percent { decimals } => {
                format!("{:.*}%", *decimals as usize, n * 100.0)
            }
            NumberFormat::Date { style } => {
                format_date(n, *style)
            }
            NumberFormat::Time => {
                format_time(n)
            }
            NumberFormat::DateTime => {
                let date_part = format_date(n, DateStyle::Short);
                let time_part = format_time(n);
                format!("{} {}", date_part, time_part)
            }
            NumberFormat::Custom(ref code) => {
                // Four empty Excel format sections intentionally hide the value.
                // ssfmt currently treats this valid code as General instead.
                if code.trim() == ";;;" {
                    return String::new();
                }
                // Use ssfmt for full ECMA-376 format code rendering (accounting,
                // multi-section, date/time tokens, etc.). Falls back to our
                // simpler formatter if ssfmt can't parse the code.
                match ssfmt::format_default(n, code) {
                    Ok(s) => s,
                    Err(_) => format_with_custom_code(n, code),
                }
            }
        }
    }

    /// Display value with formatting applied
    pub fn formatted_display(&self, format: &CellFormat) -> String {
        self.as_ref().formatted_display(format)
    }

    pub fn as_number(&self) -> f64 {
        self.as_ref().as_number()
    }

    /// Get the parsed AST for formula cells, if available.
    pub fn formula_ast(&self) -> Option<&parser::ParsedExpr> {
        self.as_ref().formula_ast()
    }
}

/// A stored cell's value, borrowed.
///
/// The storage-independent way to read a value: it names no container, so
/// the cell map behind [`Sheet`](crate::sheet::Sheet) can change shape (#18)
/// without its readers changing. [`CellValue`] is the owned form.
#[derive(Debug, Clone, Copy)]
pub enum ValueRef<'a> {
    Empty,
    Text(&'a str),
    Number(f64),
    Formula { source: &'a str, ast: Option<&'a parser::ParsedExpr> },
}

impl<'a> ValueRef<'a> {
    pub fn raw_display(&self) -> String {
        match *self {
            ValueRef::Empty => String::new(),
            ValueRef::Text(s) => s.to_string(),
            ValueRef::Number(n) => format_f64_display(n),
            ValueRef::Formula { source, .. } => source.to_string(),
        }
    }

    pub fn is_empty(&self) -> bool {
        matches!(self, ValueRef::Empty)
    }

    pub fn is_formula(&self) -> bool {
        matches!(self, ValueRef::Formula { .. })
    }

    /// Check if this cell contains a cycle error (#CYCLE!).
    pub fn is_cycle_error(&self) -> bool {
        matches!(self, ValueRef::Text(s) if *s == "#CYCLE!")
    }

    /// Display value with formatting applied
    pub fn formatted_display(&self, format: &CellFormat) -> String {
        match *self {
            ValueRef::Number(n) => CellValue::format_number(n, &format.number_format),
            _ => self.raw_display(),
        }
    }

    pub fn as_number(&self) -> f64 {
        match *self {
            ValueRef::Number(n) => n,
            ValueRef::Text(s) => parse_finite(s).unwrap_or(0.0),
            _ => 0.0,
        }
    }

    /// Get the parsed AST for formula cells, if available.
    pub fn formula_ast(&self) -> Option<&'a parser::ParsedExpr> {
        match *self {
            ValueRef::Formula { ast, .. } => ast,
            _ => None,
        }
    }

    /// An owned copy. Formulas keep their parsed AST.
    pub fn to_owned_value(&self) -> CellValue {
        match *self {
            ValueRef::Empty => CellValue::Empty,
            ValueRef::Text(s) => CellValue::Text(s.to_string()),
            ValueRef::Number(n) => CellValue::Number(n),
            ValueRef::Formula { source, ast } => CellValue::Formula {
                source: source.to_string(),
                ast: ast.map(|a| Box::new(a.clone())),
            },
        }
    }
}

/// Spill information for a cell that is the source of array spill
#[derive(Debug, Clone, Default)]
pub struct SpillInfo {
    /// The dimensions of the spilled array (rows, cols)
    pub rows: usize,
    pub cols: usize,
}

/// Spill error state - tracks when array formula spill is blocked
#[derive(Debug, Clone, Default)]
pub struct SpillError {
    /// The cell blocking the spill
    pub blocked_by: (usize, usize),
    /// Attempted result dimensions, retained for Excel's rich error metadata.
    pub dimensions: Option<SpillInfo>,
}

/// A traditional cell comment (Excel calls these notes), not a threaded discussion.
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub struct CellComment {
    pub text: String,
    #[serde(default)]
    pub author: String,
}

/// Everything a cell rarely has.
///
/// The original five fields were inline on every cell and cost ~96 of its 304 bytes,
/// paid by all of them so that the few with a spill or an import style could
/// have it. Boxed together, an ordinary cell pays 8.
#[derive(Debug, Clone, Default, Serialize, Deserialize)]
pub struct CellExtras {
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub comment: Option<CellComment>,
    /// Index into workbook.style_table — tracks the base style from XLSX import.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub style_id: Option<u32>,
    /// If this cell receives spill data, points to the parent formula cell.
    #[serde(skip)]
    pub spill_parent: Option<(usize, usize)>,
    /// If this cell has a formula that produces an array, its spill extent.
    #[serde(skip)]
    pub spill_info: Option<SpillInfo>,
    /// If this cell has an array formula that cannot spill, why not.
    #[serde(skip)]
    pub spill_error: Option<SpillError>,
    /// Original formula preserved when a cycle cell was frozen during import.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub frozen_formula: Option<String>,
}

impl CellExtras {
    pub(crate) fn is_empty(&self) -> bool {
        self.comment.is_none()
            && self.style_id.is_none()
            && self.spill_parent.is_none()
            && self.spill_info.is_none()
            && self.spill_error.is_none()
            && self.frozen_formula.is_none()
    }
}

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct Cell {
    pub value: CellValue,
    /// Shared, not owned: a million rows of one banded table have a handful of
    /// distinct formats between them, and this used to store 112 bytes of
    /// identical fields on every one. [`Sheet`](crate::sheet::Sheet) interns
    /// them, so equal formats are one allocation and each cell holds a pointer.
    /// Reads work unchanged through `Deref`; write through the sheet's format
    /// methods, which re-intern.
    pub format: Arc<CellFormat>,
    /// See [`CellExtras`]. `None` for almost every cell; read it through the
    /// accessors so the box stays an implementation detail.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    extras: Option<Box<CellExtras>>,
}

/// The format every unformatted cell points at, so `Cell::default()` costs a
/// refcount bump rather than an allocation.
pub fn default_format() -> Arc<CellFormat> {
    static DEFAULT: std::sync::OnceLock<Arc<CellFormat>> = std::sync::OnceLock::new();
    DEFAULT.get_or_init(|| Arc::new(CellFormat::default())).clone()
}

/// A stored cell, borrowed: what [`Sheet::cells_iter`] and
/// [`Sheet::get_cell_opt`] hand out.
///
/// Readers go through this rather than `&Cell` so the storage behind a sheet
/// is free to stop holding `Cell` structs (#18). For an owned copy, use
/// [`CellRef::to_cell`] or [`Sheet::get_cell`].
///
/// [`Sheet::cells_iter`]: crate::sheet::Sheet::cells_iter
/// [`Sheet::get_cell_opt`]: crate::sheet::Sheet::get_cell_opt
/// [`Sheet::get_cell`]: crate::sheet::Sheet::get_cell
#[derive(Debug, Clone, Copy)]
pub struct CellRef<'a> {
    value: ValueRef<'a>,
    format: &'a Arc<CellFormat>,
    extras: Option<&'a CellExtras>,
}

impl<'a> CellRef<'a> {
    pub(crate) fn new(cell: &'a Cell) -> Self {
        CellRef { value: cell.value.as_ref(), format: &cell.format, extras: cell.extras.as_deref() }
    }

    /// Assemble a view from stored parts, for storage that does not keep
    /// `Cell` structs (#18).
    pub(crate) fn from_parts(
        value: ValueRef<'a>,
        format: &'a Arc<CellFormat>,
        extras: Option<&'a CellExtras>,
    ) -> Self {
        CellRef { value, format, extras }
    }

    pub fn value(&self) -> ValueRef<'a> {
        self.value
    }

    pub fn format(&self) -> &'a CellFormat {
        self.format
    }

    pub fn raw_display(&self) -> String {
        self.value().raw_display()
    }

    pub fn formatted_display(&self) -> String {
        self.value().formatted_display(self.format())
    }

    pub fn comment(&self) -> Option<&'a CellComment> {
        self.extras.and_then(|e| e.comment.as_ref())
    }

    pub fn style_id(&self) -> Option<u32> {
        self.extras.and_then(|e| e.style_id)
    }

    pub fn spill_parent(&self) -> Option<(usize, usize)> {
        self.extras.and_then(|e| e.spill_parent)
    }

    pub fn spill_info(&self) -> Option<&'a SpillInfo> {
        self.extras.and_then(|e| e.spill_info.as_ref())
    }

    pub fn spill_error(&self) -> Option<&'a SpillError> {
        self.extras.and_then(|e| e.spill_error.as_ref())
    }

    pub fn frozen_formula(&self) -> Option<&'a str> {
        self.extras.and_then(|e| e.frozen_formula.as_deref())
    }

    pub fn is_spill_receiver(&self) -> bool {
        self.spill_parent().is_some()
    }

    pub fn is_spill_parent(&self) -> bool {
        self.spill_info().is_some()
    }

    pub fn has_spill_error(&self) -> bool {
        self.spill_error().is_some()
    }

    /// An owned copy of the cell.
    pub fn to_cell(&self) -> Cell {
        Cell {
            value: self.value.to_owned_value(),
            format: Arc::clone(self.format),
            extras: self.extras.map(|e| Box::new(e.clone())),
        }
    }
}

impl Cell {
    pub fn comment(&self) -> Option<&CellComment> {
        self.extras.as_ref().and_then(|e| e.comment.as_ref())
    }

    pub fn set_comment(&mut self, comment: Option<CellComment>) {
        self.with_extras(|e| e.comment = comment);
    }

    /// Same vocabulary as [`CellRef`], so code reads a cell the same way
    /// whether it holds an owned `Cell` or a borrowed view.
    pub fn value(&self) -> ValueRef<'_> {
        self.value.as_ref()
    }

    pub fn format(&self) -> &CellFormat {
        &self.format
    }

    pub fn as_ref(&self) -> CellRef<'_> {
        CellRef::new(self)
    }

    /// Take a cell apart for storage that keeps its pieces separately (#18).
    pub(crate) fn into_parts(self) -> (CellValue, Arc<CellFormat>, Option<CellExtras>) {
        (self.value, self.format, self.extras.map(|e| *e))
    }

    /// Reassemble a cell from stored pieces. Empty extras are dropped, as
    /// every setter does.
    pub(crate) fn from_parts(value: CellValue, format: Arc<CellFormat>, extras: Option<CellExtras>) -> Cell {
        Cell { value, format, extras: extras.filter(|e| !e.is_empty()).map(Box::new) }
    }
}

impl Default for Cell {
    fn default() -> Self {
        Cell {
            value: CellValue::default(),
            format: default_format(),
            extras: None,
        }
    }
}

impl Cell {
    /// An empty cell carrying `format`, for the row/column formats a cell
    /// inherits when it is first materialised.
    pub fn with_format(format: Arc<CellFormat>) -> Self {
        Cell { format, ..Cell::default() }
    }

    pub fn style_id(&self) -> Option<u32> {
        self.extras.as_ref().and_then(|e| e.style_id)
    }

    pub fn set_style_id(&mut self, value: Option<u32>) {
        self.with_extras(|e| e.style_id = value);
    }

    pub fn spill_parent(&self) -> Option<(usize, usize)> {
        self.extras.as_ref().and_then(|e| e.spill_parent)
    }

    pub fn set_spill_parent(&mut self, value: Option<(usize, usize)>) {
        self.with_extras(|e| e.spill_parent = value);
    }

    pub fn spill_info(&self) -> Option<&SpillInfo> {
        self.extras.as_ref().and_then(|e| e.spill_info.as_ref())
    }

    pub fn set_spill_info(&mut self, value: Option<SpillInfo>) {
        self.with_extras(|e| e.spill_info = value);
    }

    pub fn spill_error(&self) -> Option<&SpillError> {
        self.extras.as_ref().and_then(|e| e.spill_error.as_ref())
    }

    pub fn set_spill_error(&mut self, value: Option<SpillError>) {
        self.with_extras(|e| e.spill_error = value);
    }

    pub fn frozen_formula(&self) -> Option<&str> {
        self.extras.as_ref().and_then(|e| e.frozen_formula.as_deref())
    }

    pub fn set_frozen_formula(&mut self, value: Option<String>) {
        self.with_extras(|e| e.frozen_formula = value);
    }

    /// Mutate the extras, allocating the box only if one is needed and
    /// dropping it again when the last field is cleared — so a cell that had a
    /// spill and lost it goes back to costing 8 bytes, and two cells that look
    /// alike compare alike.
    fn with_extras(&mut self, f: impl FnOnce(&mut CellExtras)) {
        let mut extras = self.extras.take().unwrap_or_default();
        f(&mut extras);
        if !extras.is_empty() {
            self.extras = Some(extras);
        }
    }
}


impl Cell {
    pub fn new() -> Self {
        Self::default()
    }

    pub fn set(&mut self, input: &str) {
        self.value = CellValue::from_input(input);
        self.clear_spill_state();
        self.set_frozen_formula(None); // User edit clears freeze provenance
    }

    /// Store text as text, whatever it looks like.
    ///
    /// `set` infers a type from the string, which is correct for something a
    /// person typed: `007` typed into a general cell is 7 in Excel and Sheets
    /// too. It is wrong for a value whose source already declared its type.
    /// An xlsx string cell holding a zip code arrives as characters, and
    /// re-inferring a number from it destroys the leading zeros with no error
    /// and no warning — a plausible number where a postcode used to be.
    ///
    /// Trims to match `from_input`, so ordinary text imports unchanged.
    pub fn set_text(&mut self, text: &str) {
        self.set_text_exact(text.trim());
    }

    /// Preserve an already-typed external string, including significant whitespace.
    pub fn set_text_exact(&mut self, text: &str) {
        self.value = CellValue::Text(text.to_string());
        self.clear_spill_state();
        self.set_frozen_formula(None);
    }

    /// Clear formula runtime/computed state (spill chains, caches).
    /// Does NOT touch frozen_formula — that's provenance metadata managed
    /// separately by freeze_cell() and set().
    pub fn clear_spill_state(&mut self) {
        self.set_spill_parent(None);
        self.set_spill_info(None);
        self.set_spill_error(None);
    }

    /// Check if this cell is receiving spill data from another cell
    pub fn is_spill_receiver(&self) -> bool {
        self.spill_parent().is_some()
    }

    /// Check if this cell is a spill parent (has array formula that spills)
    pub fn is_spill_parent(&self) -> bool {
        self.spill_info().is_some()
    }

    /// Check if this cell has a blocked spill error
    pub fn has_spill_error(&self) -> bool {
        self.spill_error().is_some()
    }
}

#[cfg(test)]
mod tests {
    #[test]
    fn empty_excel_format_sections_hide_numeric_values() {
        for value in [-42.5, 0.0, 42.5] {
            assert_eq!(super::CellValue::format_number(value, &super::NumberFormat::Custom(";;;".into())), "");
        }
    }
    use super::*;

    /// #18 phase 0: every reader now goes through ValueRef, and CellValue
    /// delegates to it, so comparing the two would compare the code with
    /// itself. These outputs were taken from the pre-ValueRef CellValue
    /// (0.37.0) and are asserted literally.
    #[test]
    fn value_ref_matches_the_pre_seam_outputs() {
        let money = CellFormat {
            number_format: NumberFormat::Number { decimals: 2, thousands: true, negative: NegativeStyle::default() },
            ..CellFormat::default()
        };
        // (value, raw_display, formatted_display, as_number, is_cycle_error, has_ast)
        let cases: Vec<(CellValue, &str, &str, f64, bool, bool)> = vec![
            (CellValue::from_input(""), "", "", 0.0, false, false),
            (CellValue::from_input("hello"), "hello", "hello", 0.0, false, false),
            (CellValue::from_input("#CYCLE!"), "#CYCLE!", "#CYCLE!", 0.0, true, false),
            (CellValue::from_input("42"), "42", "42.00", 42.0, false, false),
            (CellValue::from_input("3.45678"), "3.45678", "3.46", 3.45678, false, false),
            (CellValue::from_input("-0.5"), "-0.5", "-0.50", -0.5, false, false),
            (CellValue::from_input("1234567.891"), "1234567.891", "1,234,567.89", 1234567.891, false, false),
            (CellValue::from_input("=A1+B1"), "=A1+B1", "=A1+B1", 0.0, false, true),
            (CellValue::from_input("=SUM(A1:A3)"), "=SUM(A1:A3)", "=SUM(A1:A3)", 0.0, false, true),
            // Invalid formula: kept as a formula, with no AST.
            (CellValue::from_input("=SUM("), "=SUM(", "=SUM(", 0.0, false, false),
            (CellValue::from_input("TRUE"), "TRUE", "TRUE", 0.0, false, false),
            // Numeric-looking text: parses as a number, but is not number-formatted.
            (CellValue::Text("42".into()), "42", "42", 42.0, false, false),
            (CellValue::Text("  7 ".into()), "  7 ", "  7 ", 0.0, false, false),
        ];
        for (owned, raw, formatted, number, cycle, has_ast) in cases {
            let view = owned.as_ref();
            assert_eq!(view.raw_display(), raw, "{owned:?}");
            assert_eq!(view.formatted_display(&money), formatted, "{owned:?}");
            assert_eq!(view.as_number(), number, "{owned:?}");
            assert_eq!(view.is_cycle_error(), cycle, "{owned:?}");
            assert_eq!(view.formula_ast().is_some(), has_ast, "{owned:?}");
            assert_eq!(view.is_formula(), matches!(owned, CellValue::Formula { .. }), "{owned:?}");
            assert_eq!(view.is_empty(), matches!(owned, CellValue::Empty), "{owned:?}");
        }
        // 1e20 displays raw correctly; its thousands-formatted display overflows
        // (a pre-existing formatter bug), so only the raw form is pinned here.
        assert_eq!(CellValue::from_input("1e20").as_ref().raw_display(), "100000000000000000000");
    }

    /// An owned copy of a view is the value it came from, AST included.
    #[test]
    fn value_ref_to_owned_value_preserves_the_ast() {
        for input in ["", "hello", "42", "=A1+B1", "=SUM(A1:A3)*2", "=SUM("] {
            let original = CellValue::from_input(input);
            let copy = original.as_ref().to_owned_value();
            assert_eq!(copy.raw_display(), original.raw_display(), "{input:?}");
            assert_eq!(
                format!("{:?}", copy.formula_ast()),
                format!("{:?}", original.formula_ast()),
                "AST changed for {input:?}"
            );
            assert_eq!(std::mem::discriminant(&copy), std::mem::discriminant(&original), "{input:?}");
        }
    }

    /// Style id, spill parent/info/error and frozen formula live in CellExtras;
    /// CellRef must expose each exactly as the cell holds it.
    #[test]
    fn cell_ref_exposes_extras_metadata() {
        let mut cell = Cell::new();
        cell.set("=SEQUENCE(3)");
        cell.set_style_id(Some(7));
        cell.set_spill_parent(Some((4, 2)));
        cell.set_spill_info(Some(SpillInfo { rows: 3, cols: 1 }));
        cell.set_frozen_formula(Some("=A1+1".to_string()));
        cell.set_spill_error(Some(SpillError { blocked_by: (5, 2), ..Default::default() }));
        let view = cell.as_ref();
        assert_eq!(view.style_id(), Some(7));
        assert_eq!(view.spill_parent(), Some((4, 2)));
        assert_eq!(view.spill_info().map(|i| (i.rows, i.cols)), Some((3, 1)));
        assert_eq!(view.frozen_formula(), Some("=A1+1"));
        assert!(view.is_spill_receiver());
        assert!(view.is_spill_parent());
        assert_eq!(view.spill_error().map(|e| e.blocked_by), Some((5, 2)));
        assert!(view.has_spill_error());

        let plain = Cell::new();
        let view = plain.as_ref();
        assert_eq!(view.style_id(), None);
        assert_eq!(view.spill_parent(), None);
        assert!(view.spill_info().is_none());
        assert!(view.spill_error().is_none());
        assert_eq!(view.frozen_formula(), None);
        assert!(!view.is_spill_receiver() && !view.is_spill_parent() && !view.has_spill_error());
    }

    #[test]
    fn cell_ref_reads_what_the_cell_holds() {
        let mut sheet = crate::sheet::Sheet::new(crate::sheet::SheetId(1), 100, 100);
        sheet.set_value(0, 0, "7");
        sheet.set_value(1, 0, "note");
        sheet.set_value(2, 0, "=A1*2");
        sheet.toggle_bold(1, 0);
        for ((row, col), view) in sheet.cells_iter() {
            let owned = sheet.get_cell(row, col);
            assert_eq!(view.raw_display(), owned.value.raw_display());
            assert_eq!(view.format().bold, owned.format.bold);
            assert_eq!(view.to_cell().value.raw_display(), owned.value.raw_display());
        }
        assert!(sheet.get_cell_opt(1, 0).unwrap().format().bold);
        assert!(sheet.get_cell_opt(2, 0).unwrap().value().is_formula());
        assert!(sheet.get_cell_opt(50, 50).is_none());
    }

    #[test]
    fn test_cellformat_is_default() {
        assert!(CellFormat::default().is_default());
        assert!(!CellFormat { bold: true, ..Default::default() }.is_default());
        assert!(!CellFormat { alignment: Alignment::Left, ..Default::default() }.is_default());
        assert!(!CellFormat { font_family: Some("Arial".into()), ..Default::default() }.is_default());
    }

    #[test]
    fn test_text_overflow_default_is_clip() {
        let format = CellFormat::default();
        assert_eq!(format.text_overflow, TextOverflow::Clip);
    }

    #[test]
    fn test_vertical_alignment_default_is_middle() {
        let format = CellFormat::default();
        assert_eq!(format.vertical_alignment, VerticalAlignment::Middle);
    }

    #[test]
    fn test_cell_format_defaults() {
        let format = CellFormat::default();
        assert!(!format.bold);
        assert!(!format.italic);
        assert!(!format.underline);
        assert!(!format.strikethrough);
        assert_eq!(format.alignment, Alignment::General);
        assert_eq!(format.vertical_alignment, VerticalAlignment::Middle);
        assert_eq!(format.text_overflow, TextOverflow::Clip);
        assert_eq!(format.number_format, NumberFormat::General);
    }

    #[test]
    fn test_text_overflow_equality() {
        assert_eq!(TextOverflow::Clip, TextOverflow::Clip);
        assert_eq!(TextOverflow::Wrap, TextOverflow::Wrap);
        assert_eq!(TextOverflow::Overflow, TextOverflow::Overflow);
        assert_ne!(TextOverflow::Clip, TextOverflow::Wrap);
        assert_ne!(TextOverflow::Clip, TextOverflow::Overflow);
        assert_ne!(TextOverflow::Wrap, TextOverflow::Overflow);
    }

    #[test]
    fn test_vertical_alignment_equality() {
        assert_eq!(VerticalAlignment::Top, VerticalAlignment::Top);
        assert_eq!(VerticalAlignment::Middle, VerticalAlignment::Middle);
        assert_eq!(VerticalAlignment::Bottom, VerticalAlignment::Bottom);
        assert_ne!(VerticalAlignment::Top, VerticalAlignment::Middle);
        assert_ne!(VerticalAlignment::Top, VerticalAlignment::Bottom);
        assert_ne!(VerticalAlignment::Middle, VerticalAlignment::Bottom);
    }

    // Excel date system tests (1900 system with leap year bug)

    #[test]
    fn test_excel_serial_basic_dates() {
        // Excel serial 1 = Jan 1, 1900
        assert_eq!(serial_to_date(1.0), (1900, 1, 1));
        // Excel serial 2 = Jan 2, 1900
        assert_eq!(serial_to_date(2.0), (1900, 1, 2));
        // Jan 31, 1900 = serial 31
        assert_eq!(serial_to_date(31.0), (1900, 1, 31));
        // Feb 1, 1900 = serial 32
        assert_eq!(serial_to_date(32.0), (1900, 2, 1));
    }

    #[test]
    fn test_excel_leap_year_bug() {
        // Excel's famous bug: Feb 29, 1900 = serial 60 (doesn't exist in reality)
        assert_eq!(serial_to_date(60.0), (1900, 2, 29));
        // Feb 28, 1900 = serial 59
        assert_eq!(serial_to_date(59.0), (1900, 2, 28));
        // Mar 1, 1900 = serial 61
        assert_eq!(serial_to_date(61.0), (1900, 3, 1));
    }

    #[test]
    fn test_excel_serial_roundtrip_around_bug() {
        // Test roundtrip for dates around the leap year bug
        assert_eq!(date_to_serial(1900, 2, 28), 59.0);
        assert_eq!(date_to_serial(1900, 2, 29), 60.0); // Fake date
        assert_eq!(date_to_serial(1900, 3, 1), 61.0);

        // Verify roundtrip
        assert_eq!(serial_to_date(date_to_serial(1900, 2, 28)), (1900, 2, 28));
        assert_eq!(serial_to_date(date_to_serial(1900, 2, 29)), (1900, 2, 29));
        assert_eq!(serial_to_date(date_to_serial(1900, 3, 1)), (1900, 3, 1));
    }

    #[test]
    fn test_excel_serial_modern_dates() {
        // Known Excel values for modern dates
        // Jan 1, 2000 = serial 36526
        assert_eq!(serial_to_date(36526.0), (2000, 1, 1));
        assert_eq!(date_to_serial(2000, 1, 1), 36526.0);

        // Jan 1, 2024 = serial 45292
        assert_eq!(serial_to_date(45292.0), (2024, 1, 1));
        assert_eq!(date_to_serial(2024, 1, 1), 45292.0);

        // Dec 31, 2024 = serial 45657
        assert_eq!(serial_to_date(45657.0), (2024, 12, 31));
        assert_eq!(date_to_serial(2024, 12, 31), 45657.0);
    }

    #[test]
    fn test_excel_serial_leap_years() {
        // Feb 29, 2000 (real leap year) = serial 36585
        assert_eq!(serial_to_date(36585.0), (2000, 2, 29));
        assert_eq!(date_to_serial(2000, 2, 29), 36585.0);

        // Feb 29, 2024 (real leap year) = serial 45351
        assert_eq!(serial_to_date(45351.0), (2024, 2, 29));
        assert_eq!(date_to_serial(2024, 2, 29), 45351.0);
    }

    #[test]
    fn test_excel_1904_to_1900_conversion() {
        // 1904 system epoch is Jan 1, 1904
        // In 1904 system, Jan 1, 1904 = serial 0
        // In 1900 system, Jan 1, 1904 = serial 1462
        assert_eq!(serial_1904_to_1900(0.0), 1462.0);

        // Verify the converted date
        assert_eq!(serial_to_date(serial_1904_to_1900(0.0)), (1904, 1, 1));

        // Jan 2, 1904 in 1904 system = serial 1
        // Converted to 1900 system = serial 1463
        assert_eq!(serial_1904_to_1900(1.0), 1463.0);
        assert_eq!(serial_to_date(1463.0), (1904, 1, 2));
    }

    #[test]
    fn test_excel_time_fraction() {
        // Time is the fractional part of the serial
        // 0.5 = noon (12:00:00)
        // 0.25 = 6:00 AM
        // 0.75 = 6:00 PM
        let serial = 45292.5; // Jan 1, 2024 at noon
        let (year, month, day) = serial_to_date(serial);
        assert_eq!((year, month, day), (2024, 1, 1));
        // Fractional part preserved
        assert!((serial.fract() - 0.5).abs() < 0.0001);
    }

    // Border tests

    #[test]
    fn test_border_style_default_is_none() {
        let style = BorderStyle::default();
        assert_eq!(style, BorderStyle::None);
    }

    #[test]
    fn test_cell_border_default_is_no_border() {
        let border = CellBorder::default();
        assert_eq!(border.style, BorderStyle::None);
        assert_eq!(border.color, None);
        assert!(!border.is_set());
    }

    #[test]
    fn test_cell_border_thin() {
        let border = CellBorder::thin();
        assert_eq!(border.style, BorderStyle::Thin);
        assert_eq!(border.color, None);
        assert!(border.is_set());
    }

    #[test]
    fn test_cell_format_border_defaults() {
        let format = CellFormat::default();
        assert!(!format.border_top.is_set());
        assert!(!format.border_right.is_set());
        assert!(!format.border_bottom.is_set());
        assert!(!format.border_left.is_set());
    }

    #[test]
    fn test_effective_border_precedence() {
        let thin = CellBorder::thin();
        let none = CellBorder::default();
        let medium = CellBorder { style: BorderStyle::Medium, color: None };

        // First border takes precedence if set
        assert_eq!(effective_border(thin, none), thin);
        assert_eq!(effective_border(thin, medium), thin);

        // Falls back to second if first is None
        assert_eq!(effective_border(none, thin), thin);
        assert_eq!(effective_border(none, medium), medium);

        // Both None returns None
        assert_eq!(effective_border(none, none), none);
    }

    #[test]
    fn test_max_border_picks_strongest() {
        let none = CellBorder::default();
        let thin = CellBorder::thin();
        let medium = CellBorder { style: BorderStyle::Medium, color: None };
        let thick = CellBorder { style: BorderStyle::Thick, color: None };

        // max_border always picks the stronger style
        assert_eq!(max_border(none, thin), thin);
        assert_eq!(max_border(thin, none), thin);
        assert_eq!(max_border(thin, medium), medium);
        assert_eq!(max_border(medium, thin), medium);
        assert_eq!(max_border(medium, thick), thick);
        assert_eq!(max_border(thick, medium), thick);
        assert_eq!(max_border(none, none), none);
        assert_eq!(max_border(thick, thick), thick);

        // tie-break: first wins (both equal weight)
        let thin_red = CellBorder { style: BorderStyle::Thin, color: Some([255, 0, 0, 255]) };
        assert_eq!(max_border(thin, thin_red), thin); // a wins on tie
    }

    #[test]
    fn test_border_style_weight_ordering() {
        assert!(BorderStyle::None.weight() < BorderStyle::Thin.weight());
        assert!(BorderStyle::Thin.weight() < BorderStyle::Medium.weight());
        assert!(BorderStyle::Medium.weight() < BorderStyle::Thick.weight());
    }

    #[test]
    fn test_render_border_normalizes_to_thin() {
        let thin = CellBorder::thin();
        let medium = CellBorder { style: BorderStyle::Medium, color: None };
        let thick = CellBorder { style: BorderStyle::Thick, color: None };
        let none = CellBorder::default();

        // All non-None styles render as Thin/black
        assert_eq!(render_border(thin), CellBorder { style: BorderStyle::Thin, color: None });
        assert_eq!(render_border(medium), CellBorder { style: BorderStyle::Thin, color: None });
        assert_eq!(render_border(thick), CellBorder { style: BorderStyle::Thin, color: None });

        // None stays None
        assert_eq!(render_border(none), CellBorder { style: BorderStyle::None, color: None });
    }

    #[test]
    fn test_border_style_hashable() {
        use std::collections::HashSet;
        let mut set = HashSet::new();
        set.insert(BorderStyle::None);
        set.insert(BorderStyle::Thin);
        set.insert(BorderStyle::Medium);
        set.insert(BorderStyle::Thick);
        assert_eq!(set.len(), 4);
    }

    #[test]
    fn test_cell_border_hashable() {
        use std::collections::HashSet;
        let mut set = HashSet::new();
        set.insert(CellBorder::default());
        set.insert(CellBorder::thin());
        set.insert(CellBorder { style: BorderStyle::Medium, color: None });
        set.insert(CellBorder { style: BorderStyle::Thin, color: Some([255, 0, 0, 255]) });
        assert_eq!(set.len(), 4);
    }

    // ======== Phase 1A: New fields and format primitives ========

    #[test]
    fn test_cell_format_new_field_defaults() {
        let format = CellFormat::default();
        assert_eq!(format.font_size, None);
        assert_eq!(format.font_color, None);
    }

    #[test]
    fn test_cell_format_serde_backward_compat() {
        // Old .vgrid files won't have font_size, font_color, or style_id.
        // Verify deserialization fills defaults.
        let json = r#"{"bold":true,"italic":false,"underline":false,"strikethrough":false,"alignment":"General","vertical_alignment":"Middle","text_overflow":"Clip","number_format":"General"}"#;
        let format: CellFormat = serde_json::from_str(json).unwrap();
        assert!(format.bold);
        assert_eq!(format.font_size, None);
        assert_eq!(format.font_color, None);
    }

    #[test]
    fn test_cell_style_id_serde_backward_compat() {
        let json = r#"{"value":{"Empty":null},"format":{"bold":false,"italic":false,"underline":false,"strikethrough":false,"alignment":"General","vertical_alignment":"Middle","text_overflow":"Clip","number_format":"General"}}"#;
        let cell: Cell = serde_json::from_str(json).unwrap();
        assert_eq!(cell.style_id(), None);
    }

    #[test]
    fn test_cell_style_id_roundtrip() {
        let mut cell = Cell::default();
        cell.set_style_id(Some(42));
        let json = serde_json::to_string(&cell).unwrap();
        let restored: Cell = serde_json::from_str(&json).unwrap();
        assert_eq!(restored.style_id(), Some(42));
    }

    #[test]
    fn test_merge_override_empty() {
        let base = CellFormat {
            bold: true,
            font_size: Some(14.0),
            font_color: Some([255, 0, 0, 255]),
            ..Default::default()
        };
        let ovr = CellFormatOverride::default();
        let merged = base.merge_override(&ovr);
        assert!(merged.bold);
        assert_eq!(merged.font_size, Some(14.0));
        assert_eq!(merged.font_color, Some([255, 0, 0, 255]));
    }

    #[test]
    fn test_merge_override_replaces_fields() {
        let base = CellFormat {
            bold: true,
            font_size: Some(14.0),
            ..Default::default()
        };
        let ovr = CellFormatOverride {
            bold: Some(false),
            font_size: Some(Some(18.0)),
            font_color: Some(Some([0, 0, 255, 255])),
            ..Default::default()
        };
        let merged = base.merge_override(&ovr);
        assert!(!merged.bold);
        assert_eq!(merged.font_size, Some(18.0));
        assert_eq!(merged.font_color, Some([0, 0, 255, 255]));
    }

    #[test]
    fn test_merge_override_clears_option_fields() {
        let base = CellFormat {
            font_size: Some(14.0),
            font_color: Some([255, 0, 0, 255]),
            ..Default::default()
        };
        // Some(None) means "explicitly reset to inherit"
        let ovr = CellFormatOverride {
            font_size: Some(None),
            font_color: Some(None),
            ..Default::default()
        };
        let merged = base.merge_override(&ovr);
        assert_eq!(merged.font_size, None);
        assert_eq!(merged.font_color, None);
    }

    #[test]
    fn test_from_format_roundtrip() {
        let format = CellFormat {
            bold: true,
            italic: true,
            font_size: Some(16.0),
            font_color: Some([128, 0, 255, 255]),
            number_format: NumberFormat::currency(2),
            ..Default::default()
        };
        let ovr = CellFormatOverride::from_format(&format);
        let base = CellFormat::default();
        let merged = base.merge_override(&ovr);
        assert_eq!(merged, format);
    }

    #[test]
    fn test_has_formatting_font_size() {
        let mut format = CellFormat::default();
        assert!(!format.bold && format.font_size.is_none());
        format.font_size = Some(16.0);
        assert!(format.font_size.is_some());
    }

    #[test]
    fn test_has_formatting_font_color() {
        let mut format = CellFormat::default();
        assert!(format.font_color.is_none());
        format.font_color = Some([255, 0, 0, 255]);
        assert!(format.font_color.is_some());
    }

    #[test]
    fn test_center_across_selection_alignment() {
        let format = CellFormat {
            alignment: Alignment::CenterAcrossSelection,
            ..Default::default()
        };
        assert_eq!(format.alignment, Alignment::CenterAcrossSelection);
        assert_ne!(format.alignment, Alignment::Center);
    }

    #[test]
    fn test_number_format_custom() {
        let nf = NumberFormat::Custom("#,##0.00".to_string());
        assert_eq!(nf, NumberFormat::Custom("#,##0.00".to_string()));
        assert_ne!(nf, NumberFormat::General);
    }

    // ======== Custom number format tests ========

    #[test]
    fn test_custom_format_thousands_no_decimals() {
        assert_eq!(format_with_custom_code(1234567.0, "#,##0"), "1,234,567");
    }

    #[test]
    fn test_custom_format_thousands_two_decimals() {
        assert_eq!(format_with_custom_code(1234567.89, "#,##0.00"), "1,234,567.89");
    }

    #[test]
    fn test_custom_format_currency() {
        assert_eq!(format_with_custom_code(5000.0, "$#,##0"), "$5,000");
    }

    #[test]
    fn test_custom_format_currency_decimals() {
        assert_eq!(format_with_custom_code(1234.5, "$#,##0.00"), "$1,234.50");
    }

    #[test]
    fn test_custom_format_negative_parentheses() {
        assert_eq!(format_with_custom_code(-1234.0, "(#,##0.00)"), "(1,234.00)");
    }

    #[test]
    fn test_custom_format_negative_parentheses_positive() {
        // Positive number should not get parens
        assert_eq!(format_with_custom_code(1234.0, "(#,##0.00)"), "1,234.00");
    }

    #[test]
    fn test_custom_format_percent() {
        assert_eq!(format_with_custom_code(0.15, "0%"), "15%");
    }

    #[test]
    fn test_custom_format_percent_two_decimals() {
        assert_eq!(format_with_custom_code(0.1567, "0.00%"), "15.67%");
    }

    #[test]
    fn test_custom_format_no_thousands() {
        assert_eq!(format_with_custom_code(1234.56, "0.00"), "1234.56");
    }

    #[test]
    fn test_custom_format_zero() {
        assert_eq!(format_with_custom_code(0.0, "#,##0.00"), "0.00");
    }

    #[test]
    fn test_custom_format_negative_currency() {
        assert_eq!(format_with_custom_code(-500.0, "$#,##0.00"), "-$500.00");
    }

    #[test]
    fn test_custom_format_multi_section() {
        // positive;negative;zero format
        let code = "#,##0.00;(#,##0.00);-";
        assert_eq!(format_with_custom_code(1234.5, code), "1,234.50");
        assert_eq!(format_with_custom_code(-1234.5, code), "(1,234.50)");
        assert_eq!(format_with_custom_code(0.0, code), "-");
    }

    #[test]
    fn test_custom_format_quoted_dollar() {
        // Excel stores "$"#,##0 — dollar in quotes
        let code = r##""$"#,##0"##;
        assert_eq!(format_with_custom_code(44100.0, code), "$44,100");
        assert_eq!(format_with_custom_code(1235160.0, code), "$1,235,160");
    }

    #[test]
    fn test_custom_format_quoted_dollar_decimals() {
        let code = r##""$"#,##0.00"##;
        assert_eq!(format_with_custom_code(1234.5, code), "$1,234.50");
    }

    #[test]
    fn test_custom_format_quoted_negative_dollar() {
        // Negative with quoted dollar in parens: ("$"#,##0.00)
        let code = r##""$"#,##0.00;("$"#,##0.00)"##;
        assert_eq!(format_with_custom_code(1234.5, code), "$1,234.50");
        assert_eq!(format_with_custom_code(-1234.5, code), "($1,234.50)");
    }

    #[test]
    fn test_custom_format_quoted_suffix() {
        // Number with quoted suffix: #,##0" USD"
        let code = r##"#,##0" USD""##;
        assert_eq!(format_with_custom_code(5000.0, code), "5,000 USD");
    }

    #[test]
    fn test_custom_format_backslash_escape() {
        // Backslash-escaped literal: \$#,##0
        assert_eq!(format_with_custom_code(5000.0, r#"\$#,##0"#), "$5,000");
    }

    #[test]
    fn test_custom_format_accounting_padding() {
        // Accounting format with _ padding: _("$"* #,##0.00_)
        // The _ and * chars should be stripped, leaving ($#,##0.00)
        let code = r##"_("$"* #,##0.00_)"##;
        assert_eq!(format_with_custom_code(1234.5, code), "$1,234.50");
    }

    // --- ssfmt integration tests (via format_number → NumberFormat::Custom) ---

    #[test]
    fn test_ssfmt_accounting_zero_shows_dash() {
        // Accounting format: zero section should show "-" not "$-??"
        let code = r##"_("$"* #,##0.00_);_("$"* \(#,##0.00\);_("$"* "-"??_);_(@_)"##;
        let result = CellValue::format_number(0.0, &NumberFormat::Custom(code.to_string()));
        // ssfmt should select the zero section and render a dash
        assert!(!result.contains("??"), "zero should not show raw ?? placeholders: got {}", result);
        assert!(result.contains("-"), "zero section should contain a dash: got {}", result);
    }

    #[test]
    fn test_ssfmt_accounting_positive() {
        let code = r##"_("$"* #,##0.00_);_("$"* \(#,##0.00\);_("$"* "-"??_);_(@_)"##;
        let result = CellValue::format_number(1234.5, &NumberFormat::Custom(code.to_string()));
        assert!(result.contains("1,234.50"), "positive value should be formatted: got {}", result);
    }

    #[test]
    fn test_ssfmt_percent_basic() {
        let result = CellValue::format_number(0.1, &NumberFormat::Custom("0%".to_string()));
        assert_eq!(result, "10%");
    }

    #[test]
    fn test_ssfmt_thousands_decimals() {
        let result = CellValue::format_number(1234567.89, &NumberFormat::Custom("#,##0.00".to_string()));
        assert_eq!(result, "1,234,567.89");
    }

    #[test]
    fn test_strip_format_quotes() {
        assert_eq!(strip_format_quotes(r##""$"#,##0"##), "$#,##0");
        assert_eq!(strip_format_quotes(r##"#,##0" USD""##), "#,##0 USD");
        assert_eq!(strip_format_quotes(r##""$"#,##0.00;("$"#,##0.00)"##), "$#,##0.00;($#,##0.00)");
        assert_eq!(strip_format_quotes(r#"\$#,##0"#), "$#,##0");
        assert_eq!(strip_format_quotes("#,##0"), "#,##0"); // no quotes, unchanged
    }

    #[test]
    fn test_split_format_parts() {
        assert_eq!(split_format_parts("$#,##0.00"), ("$", "#,##0.00", ""));
        assert_eq!(split_format_parts("#,##0 USD"), ("", "#,##0", " USD"));
        assert_eq!(split_format_parts("$#,##0.00 USD"), ("$", "#,##0.00", " USD"));
        assert_eq!(split_format_parts("#,##0"), ("", "#,##0", ""));
        // No format chars → treat as literal
        let (p, pat, s) = split_format_parts("-");
        assert_eq!(p, "-");
        assert_eq!(pat, "");
        assert_eq!(s, "");
    }

    // ======== NumberFormat thousands/negative/symbol tests ========

    #[test]
    fn test_number_format_thousands_separator() {
        let fmt = NumberFormat::Number { decimals: 2, thousands: true, negative: NegativeStyle::Minus };
        assert_eq!(CellValue::format_number(1234567.89, &fmt), "1,234,567.89");
    }

    #[test]
    fn test_number_format_negative_styles() {
        let base = |neg: NegativeStyle| NumberFormat::Number { decimals: 2, thousands: true, negative: neg };
        assert_eq!(CellValue::format_number(-1234.56, &base(NegativeStyle::Minus)), "-1,234.56");
        assert_eq!(CellValue::format_number(-1234.56, &base(NegativeStyle::Parens)), "(1,234.56)");
        assert_eq!(CellValue::format_number(-1234.56, &base(NegativeStyle::RedMinus)), "-1,234.56");
        assert_eq!(CellValue::format_number(-1234.56, &base(NegativeStyle::RedParens)), "(1,234.56)");
    }

    #[test]
    fn test_currency_format_custom_symbol() {
        let fmt = NumberFormat::Currency {
            decimals: 2, thousands: true, negative: NegativeStyle::Minus,
            symbol: Some("EUR ".to_string()),
        };
        assert_eq!(CellValue::format_number(1234.50, &fmt), "EUR 1,234.50");
    }

    #[test]
    fn test_currency_default_symbol() {
        let fmt = NumberFormat::Currency {
            decimals: 2, thousands: true, negative: NegativeStyle::Minus,
            symbol: None,
        };
        assert_eq!(CellValue::format_number(1234.50, &fmt), "$1,234.50");
    }

    #[test]
    fn test_number_no_thousands() {
        let fmt = NumberFormat::Number { decimals: 2, thousands: false, negative: NegativeStyle::Minus };
        assert_eq!(CellValue::format_number(1234567.89, &fmt), "1234567.89");
    }

    #[test]
    fn test_should_render_red() {
        let fmt_red_minus = NumberFormat::Number { decimals: 2, thousands: true, negative: NegativeStyle::RedMinus };
        let fmt_red_parens = NumberFormat::Number { decimals: 2, thousands: true, negative: NegativeStyle::RedParens };
        let fmt_minus = NumberFormat::Number { decimals: 2, thousands: true, negative: NegativeStyle::Minus };

        assert!(fmt_red_minus.should_render_red(-1.0));
        assert!(fmt_red_parens.should_render_red(-1.0));
        assert!(!fmt_minus.should_render_red(-1.0));
        assert!(!fmt_red_minus.should_render_red(1.0)); // positive
        assert!(!fmt_red_minus.should_render_red(0.0)); // zero
    }

    #[test]
    fn test_backward_compat_number_defaults() {
        // Old behavior: Number { decimals: 2 } with defaults = no thousands, minus
        let fmt = NumberFormat::number_compat(2);
        assert_eq!(CellValue::format_number(1234.56, &fmt), "1234.56");
        assert_eq!(CellValue::format_number(-1234.56, &fmt), "-1234.56");
    }

    #[test]
    fn test_backward_compat_currency_defaults() {
        let fmt = NumberFormat::currency_compat(2);
        assert_eq!(CellValue::format_number(1234.56, &fmt), "$1234.56");
        assert_eq!(CellValue::format_number(-1234.56, &fmt), "-$1234.56");
    }

    #[test]
    fn test_format_grouped_edge_cases() {
        assert_eq!(format_grouped(0.0, 2, true), "0.00");
        assert_eq!(format_grouped(999.0, 0, true), "999");
        assert_eq!(format_grouped(1000.0, 0, true), "1,000");
        assert_eq!(format_grouped(1000.01, 2, true), "1,000.01");
    }

    #[test]
    fn test_negative_style_int_roundtrip() {
        for i in 0..4 {
            assert_eq!(NegativeStyle::from_int(i).to_int(), i);
        }
        // Unknown values default to Minus (0)
        assert_eq!(NegativeStyle::from_int(99).to_int(), 0);
    }

    #[test]
    fn test_number_format_decimals_helper() {
        assert_eq!(NumberFormat::number(2).decimals(), Some(2));
        assert_eq!(NumberFormat::currency(0).decimals(), Some(0));
        assert_eq!((NumberFormat::Percent { decimals: 3 }).decimals(), Some(3));
        assert_eq!(NumberFormat::General.decimals(), None);
    }

    #[test]
    fn test_currency_negative_parens() {
        let fmt = NumberFormat::Currency {
            decimals: 2, thousands: true, negative: NegativeStyle::Parens,
            symbol: None,
        };
        assert_eq!(CellValue::format_number(-1234.56, &fmt), "($1,234.56)");
        assert_eq!(CellValue::format_number(1234.56, &fmt), "$1,234.56");
    }

    #[test]
    fn test_large_finite_1e20_two_decimals() {
        let fmt_2 = NumberFormat::number(2);
        assert_eq!(
            CellValue::format_number(1e20, &fmt_2),
            "100,000,000,000,000,000,000.00"
        );

        let mut sheet = crate::sheet::Sheet::new(crate::sheet::SheetId(1), 10, 10);
        sheet.set_value(0, 0, "1e20");
        sheet.set_format(0, 0, CellFormat { number_format: fmt_2, ..Default::default() });
        assert_eq!(sheet.get_cell(0, 0).value.as_number(), 1e20);
        assert_eq!(sheet.get_formatted_display(0, 0), "100,000,000,000,000,000,000.00");
    }

    #[test]
    fn test_large_finite_1e9_ten_decimals() {
        let fmt_10 = NumberFormat::number(10);
        assert_eq!(
            CellValue::format_number(1_000_000_000.0, &fmt_10),
            "1,000,000,000.0000000000"
        );

        let mut sheet = crate::sheet::Sheet::new(crate::sheet::SheetId(1), 10, 10);
        sheet.set_value(0, 0, "1000000000");
        sheet.set_format(0, 0, CellFormat { number_format: fmt_10, ..Default::default() });
        assert_eq!(sheet.get_cell(0, 0).value.as_number(), 1_000_000_000.0);
        assert_eq!(sheet.get_formatted_display(0, 0), "1,000,000,000.0000000000");
    }

    #[test]
    fn test_large_finite_currency_and_ungrouped() {
        // Negative Currency with grouping and parens / minus / custom symbol
        let usd_parens = NumberFormat::currency(2);
        assert_eq!(
            CellValue::format_number(-1e20, &usd_parens),
            "($100,000,000,000,000,000,000.00)"
        );

        let eur_minus = NumberFormat::Currency {
            decimals: 2,
            thousands: true,
            negative: NegativeStyle::Minus,
            symbol: Some("EUR ".to_string()),
        };
        assert_eq!(
            CellValue::format_number(-1e20, &eur_minus),
            "-EUR 100,000,000,000,000,000,000.00"
        );

        let red_currency = NumberFormat::Currency {
            decimals: 10,
            thousands: true,
            negative: NegativeStyle::RedParens,
            symbol: None,
        };
        assert_eq!(
            CellValue::format_number(-1_000_000_000.0, &red_currency),
            "($1,000,000,000.0000000000)"
        );
        assert!(red_currency.should_render_red(-1_000_000_000.0));

        // Grouping disabled
        assert_eq!(
            CellValue::format_number(1e20, &NumberFormat::number_compat(2)),
            "100000000000000000000.00"
        );
        assert_eq!(
            CellValue::format_number(1_000_000_000.0, &NumberFormat::number_compat(10)),
            "1000000000.0000000000"
        );
        assert_eq!(
            CellValue::format_number(-1e20, &NumberFormat::currency_compat(2)),
            "-$100000000000000000000.00"
        );
    }

    #[test]
    fn test_large_finite_exact_power_of_two_2_pow_63() {
        // 2^63 is exact in f64 (9,223,372,036,854,775,808), whereas shortest
        // round-trip Display rounds it to 9223372036854776000.
        let pow63 = 2.0_f64.powi(63);
        let fmt_2 = NumberFormat::number(2);

        assert_eq!(
            CellValue::format_number(pow63, &fmt_2),
            "9,223,372,036,854,775,808.00"
        );
        assert_eq!(
            CellValue::format_number(pow63, &NumberFormat::number_compat(0)),
            "9223372036854775808"
        );

        let mut sheet = crate::sheet::Sheet::new(crate::sheet::SheetId(1), 10, 10);
        sheet.set_value(0, 0, "9223372036854775808");
        sheet.set_format(0, 0, CellFormat { number_format: fmt_2, ..Default::default() });
        assert_eq!(sheet.get_cell(0, 0).value.as_number(), pow63);
        assert_eq!(sheet.get_formatted_display(0, 0), "9,223,372,036,854,775,808.00");
    }

    #[test]
    fn test_large_finite_beyond_u128_and_scale_overflow() {
        // 2^130 is exact in f64 and exceeds u128::MAX (~3.4e38), catching any
        // fixed-width integer cast fix without relying on shortest-round-trip digits.
        let pow130 = 2.0_f64.powi(130);
        assert_eq!(
            CellValue::format_number(pow130, &NumberFormat::number(2)),
            "1,361,129,467,683,753,853,853,498,429,727,072,845,824.00"
        );
        assert_eq!(
            CellValue::format_number(pow130, &NumberFormat::number_compat(0)),
            "1361129467683753853853498429727072845824"
        );
        // 1e300 with 10 decimals would overflow f64 if scaled by 1e10
        let formatted_1e300 = CellValue::format_number(1e300, &NumberFormat::number(10));
        let (int_1e300, frac_1e300) = formatted_1e300.split_once('.').unwrap();
        assert_eq!(frac_1e300, "0000000000");
        assert_eq!(int_1e300.replace(',', ""), format!("{:.0}", 1e300_f64));
        assert!(int_1e300.split(',').skip(1).all(|g| g.len() == 3));
        // f64::MAX renders exact integer digits with valid grouping and trailing zeros
        let max_formatted = CellValue::format_number(f64::MAX, &NumberFormat::number(2));
        let (int_max, frac_max) = max_formatted.split_once('.').unwrap();
        assert_eq!(frac_max, "00");
        assert!(int_max.starts_with("179,769,313,486,231,570,814,"));
        assert_eq!(int_max.replace(',', ""), format!("{:.0}", f64::MAX));
        assert!(int_max.split(',').skip(1).all(|g| g.len() == 3));
        // Fractional precision preserved when abs < 2^52 but abs * 10^decimals > 2^53
        assert_eq!(
            CellValue::format_number(1_000_000_000.5, &NumberFormat::number(10)),
            "1,000,000,000.5000000000"
        );
        assert_eq!(
            CellValue::format_number(999_999_999_999_999.875, &NumberFormat::number(2)),
            "999,999,999,999,999.88"
        );
        // Carry from fractional rounding into integer part in the split path
        let near_trillion = 1_000_000_000_000.0 - 2.0_f64.powi(-15);
        assert_eq!(
            CellValue::format_number(near_trillion, &NumberFormat::number(4)),
            "1,000,000,000,000.0000"
        );
    }

    #[test]
    fn test_ordinary_rounding_and_trailing_zeros_preserved() {
        assert_eq!(CellValue::format_number(0.5, &NumberFormat::number(0)), "1");
        assert_eq!(CellValue::format_number(-0.5, &NumberFormat::number(0)), "-1");
        assert_eq!(CellValue::format_number(2.5, &NumberFormat::number(0)), "3");
        assert_eq!(CellValue::format_number(-2.5, &NumberFormat::number(0)), "-3");
        assert_eq!(CellValue::format_number(1.15, &NumberFormat::number(1)), "1.2");
        assert_eq!(CellValue::format_number(999.999, &NumberFormat::number(2)), "1,000.00");
        assert_eq!(CellValue::format_number(0.0, &NumberFormat::number(10)), "0.0000000000");
        assert_eq!(CellValue::format_number(-0.004, &NumberFormat::number(2)), "0.00");
        assert_eq!(CellValue::format_number(-0.005, &NumberFormat::number(2)), "-0.01");
    }

    // ======== Percent input parsing tests ========

    #[test]
    fn test_percent_input_simple() {
        match CellValue::from_input("1%") {
            CellValue::Number(n) => assert!((n - 0.01).abs() < 1e-15),
            other => panic!("expected Number, got {:?}", other),
        }
    }

    #[test]
    fn test_percent_input_50() {
        match CellValue::from_input("50%") {
            CellValue::Number(n) => assert!((n - 0.5).abs() < 1e-15),
            other => panic!("expected Number, got {:?}", other),
        }
    }

    #[test]
    fn test_percent_input_negative() {
        match CellValue::from_input("-1%") {
            CellValue::Number(n) => assert!((n - (-0.01)).abs() < 1e-15),
            other => panic!("expected Number, got {:?}", other),
        }
    }

    #[test]
    fn test_percent_input_thousands() {
        match CellValue::from_input(" -1,000 %") {
            CellValue::Number(n) => assert!((n - (-10.0)).abs() < 1e-15),
            other => panic!("expected Number, got {:?}", other),
        }
    }

    #[test]
    fn test_percent_input_non_numeric_falls_through() {
        match CellValue::from_input("abc%") {
            CellValue::Text(s) => assert_eq!(s, "abc%"),
            other => panic!("expected Text, got {:?}", other),
        }
    }

    #[test]
    // 3.14 and -2.718 here are arbitrary decimals for a number-parsing test,
    // not approximations of PI or E. `clippy::approx_constant` is deny-by-default,
    // so without this a cold `cargo clippy --all-targets` fails rather than warns.
    #[allow(clippy::approx_constant)]
    fn test_try_parse_number() {
        // Basic thousands
        assert_eq!(try_parse_number("1,234"), Some(1234.0));
        assert_eq!(try_parse_number("1,000"), Some(1000.0));
        assert_eq!(try_parse_number("5,369.89"), Some(5369.89));
        assert_eq!(try_parse_number("1,234,567.89"), Some(1234567.89));

        // Currency
        assert_eq!(try_parse_number("$1,234.56"), Some(1234.56));
        assert_eq!(try_parse_number("($1,234.56)"), Some(-1234.56));

        // Negative
        assert_eq!(try_parse_number("-17,616.16"), Some(-17616.16));
        assert_eq!(try_parse_number("(500)"), Some(-500.0));

        // Plain numbers still work
        assert_eq!(try_parse_number("0"), Some(0.0));
        assert_eq!(try_parse_number("42"), Some(42.0));
        assert_eq!(try_parse_number("3.14"), Some(3.14));

        // Rejects
        assert_eq!(try_parse_number("ACME, Inc."), None);
        assert_eq!(try_parse_number("1,23"), None);       // Bad grouping
        assert_eq!(try_parse_number("1,00"), None);        // Bad grouping
        assert_eq!(try_parse_number("1,234.5.6"), None);   // Multiple decimals
        assert_eq!(try_parse_number(""), None);
        assert_eq!(try_parse_number("$"), None);
        assert_eq!(try_parse_number("()"), None);
    }

    #[test]
    fn test_from_input_thousands() {
        match CellValue::from_input("5,369.89") {
            CellValue::Number(n) => assert!((n - 5369.89).abs() < 1e-10),
            other => panic!("expected Number(5369.89), got {:?}", other),
        }
        match CellValue::from_input("$1,234.56") {
            CellValue::Number(n) => assert!((n - 1234.56).abs() < 1e-10),
            other => panic!("expected Number(1234.56), got {:?}", other),
        }
        assert!(matches!(CellValue::from_input("ACME, Inc."), CellValue::Text(_)));
    }

    #[test]
    fn typed_dates_are_recognized_strictly() {
        let serial = date_to_serial(2026, 12, 2);
        assert_eq!(parse_date_entry("2026-12-02"), Some((serial, DateStyle::Iso)));
        assert_eq!(parse_date_entry(" 12/2/2026 "), Some((serial, DateStyle::Short)));
        assert_eq!(parse_date_entry("12/02/26"), Some((serial, DateStyle::Short)));
        assert_eq!(parse_date_entry("1/1/30"), Some((date_to_serial(1930, 1, 1), DateStyle::Short)));
        assert_eq!(parse_date_entry("2/29/2028"), Some((date_to_serial(2028, 2, 29), DateStyle::Short)));
        for text in [
            "1/2", "1-2", "12-2-2026", "2026/12/02", "2/31/2026", "2/29/2027", "13/1/2026",
            "0/1/2026", "1/0/2026", "2026-1-2x", "+1/2/2026", "1/2/026", "1/2/20266",
            "2/29/1900", "1/1/1899", "Q1/2/2026", "PN-2026-12", "", "2026-12-02 10:00",
        ] {
            assert_eq!(parse_date_entry(text), None, "{text:?} must stay text");
        }
    }

    #[test]
    fn date_edit_text_round_trips() {
        let serial = date_to_serial(2026, 12, 2);
        let short = NumberFormat::Date { style: DateStyle::Short };
        let long = NumberFormat::Date { style: DateStyle::Long };
        let iso = NumberFormat::Date { style: DateStyle::Iso };
        assert_eq!(date_edit_text(serial, &short).as_deref(), Some("12/2/2026"));
        assert_eq!(date_edit_text(serial, &long).as_deref(), Some("12/2/2026"));
        assert_eq!(date_edit_text(serial, &iso).as_deref(), Some("2026-12-02"));
        assert_eq!(date_edit_text(serial + 0.5, &short), None, "a time of day would be lost");
        assert_eq!(date_edit_text(serial, &NumberFormat::General), None);
        assert_eq!(date_edit_text(serial, &NumberFormat::DateTime), None);
        assert_eq!(date_edit_text(60.0, &short), None, "Excel's phantom 2/29/1900");
    }
}
