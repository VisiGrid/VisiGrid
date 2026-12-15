//! Resolve the decimal-separator setting to the engine's `NumberLocale`.
//!
//! Only the desktop app's display and typed-input paths call this. The CLI,
//! file I/O, formulas and agent tools never see a locale: the engine functions
//! they use are fixed to the decimal point.

use std::sync::OnceLock;

use gpui::App;
use visigrid_engine::number_locale::NumberLocale;

use super::{user_settings, NumberLocaleSetting};

/// The locale the setting means on this machine.
pub fn resolve_number_locale(setting: NumberLocaleSetting) -> NumberLocale {
    match setting {
        NumberLocaleSetting::Point => NumberLocale::Point,
        NumberLocaleSetting::Comma => NumberLocale::Comma,
        NumberLocaleSetting::System => system_number_locale(),
    }
}

/// The decimal separator the user's settings ask for.
pub fn number_locale(cx: &App) -> NumberLocale {
    let setting = user_settings(cx).editing.number_locale.resolve(NumberLocaleSetting::System);
    resolve_number_locale(setting)
}

/// The operating system's decimal separator, read once per process.
pub fn system_number_locale() -> NumberLocale {
    static DETECTED: OnceLock<NumberLocale> = OnceLock::new();
    *DETECTED.get_or_init(|| system_locale_name().as_deref().map_or(NumberLocale::Point, locale_for_tag))
}

/// The locale name that decides number formatting. On Unix that is
/// LC_ALL, then LC_NUMERIC, then the language sys-locale reports (LANG and
/// friends); elsewhere it is the user's locale as the OS reports it.
fn system_locale_name() -> Option<String> {
    #[cfg(all(unix, not(target_os = "macos")))]
    for var in ["LC_ALL", "LC_NUMERIC"] {
        if let Ok(value) = std::env::var(var) {
            if !value.is_empty() {
                return Some(value);
            }
        }
    }
    sys_locale::get_locale()
}

/// Languages whose usual decimal separator is a comma.
const COMMA_LANGUAGES: &[&str] = &[
    "af", "az", "be", "bg", "bs", "ca", "cs", "da", "de", "el", "es", "et", "eu", "fi", "fo", "fr",
    "gl", "hr", "hu", "hy", "id", "is", "it", "ka", "kk", "ky", "lt", "lv", "mk", "mn", "nb", "nl",
    "nn", "no", "pl", "pt", "ro", "ru", "sk", "sl", "sq", "sr", "sv", "tr", "uk", "uz", "vi",
];

/// Regions that use a point although their language usually uses a comma
/// (Swiss German and Italian, Spanish across most of the Americas).
const POINT_REGIONS: &[&str] = &[
    "de-ch", "de-li", "it-ch", "es-mx", "es-us", "es-pr", "es-do", "es-gt", "es-hn", "es-ni",
    "es-pa", "es-sv", "es-pe",
];

/// Regions that use a comma although their language usually uses a point.
const COMMA_REGIONS: &[&str] = &["en-za"];

/// Map a POSIX (`de_DE.UTF-8`) or BCP 47 (`de-DE`) locale name to a
/// separator. Unknown names, `C` and `POSIX` mean the decimal point.
pub fn locale_for_tag(tag: &str) -> NumberLocale {
    // Strip encoding and modifier: de_DE.UTF-8@euro → de_DE
    let tag = tag.split(['.', '@']).next().unwrap_or("").trim().replace('_', "-").to_ascii_lowercase();
    let mut parts = tag.split('-');
    let language = parts.next().unwrap_or("");
    // The region is the first two-letter (or three-digit) subtag after the
    // language; a script subtag such as `Latn` is skipped.
    let region = parts.find(|p| p.len() == 2 || (p.len() == 3 && p.bytes().all(|b| b.is_ascii_digit())));
    let language_region = region.map(|r| format!("{language}-{r}"));
    if let Some(lr) = &language_region {
        if POINT_REGIONS.contains(&lr.as_str()) {
            return NumberLocale::Point;
        }
        if COMMA_REGIONS.contains(&lr.as_str()) {
            return NumberLocale::Comma;
        }
    }
    if COMMA_LANGUAGES.contains(&language) {
        NumberLocale::Comma
    } else {
        NumberLocale::Point
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use NumberLocale::{Comma, Point};

    #[test]
    fn maps_locale_names() {
        for (tag, expected) in [
            ("de_DE.UTF-8", Comma),
            ("de-DE", Comma),
            ("fr_FR@euro", Comma),
            ("es-ES", Comma),
            ("it", Comma),
            ("pt-BR", Comma),
            ("nl_NL.utf8", Comma),
            ("ru_RU", Comma),
            ("pl-PL", Comma),
            ("sv_SE", Comma),
            ("da-DK", Comma),
            ("nb-NO", Comma),
            ("fi_FI", Comma),
            ("cs_CZ", Comma),
            ("tr-TR", Comma),
            ("sr-Latn-RS", Comma),
            ("en_ZA", Comma),
            ("en_US.UTF-8", Point),
            ("en-GB", Point),
            ("ja-JP", Point),
            ("zh-Hans-CN", Point),
            ("de_CH.UTF-8", Point),
            ("es-MX", Point),
            ("C", Point),
            ("POSIX", Point),
            ("C.UTF-8", Point),
            ("", Point),
        ] {
            assert_eq!(locale_for_tag(tag), expected, "{tag}");
        }
    }

    #[test]
    fn explicit_settings_ignore_the_system() {
        assert_eq!(resolve_number_locale(NumberLocaleSetting::Point), Point);
        assert_eq!(resolve_number_locale(NumberLocaleSetting::Comma), Comma);
        assert_eq!(resolve_number_locale(NumberLocaleSetting::System), system_number_locale());
    }
}
