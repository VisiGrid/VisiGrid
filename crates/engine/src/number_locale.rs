//! Decimal and thousands separators for what a person reads and types.
//!
//! Numbers are stored as f64 and number-format codes in Excel's invariant form
//! (`#,##0.00`). A [`NumberLocale`] changes only text at the edge of the
//! desktop app: how a number is shown and how a number typed into a cell is
//! read. Nothing here is global. Each display or input function that takes a
//! locale has a locale-free twin that means [`NumberLocale::Point`], and file
//! import/export, formulas, fingerprints, the CLI and agent tools only ever
//! call the twin, so no user setting can change what they read or write.

use crate::cell::{interchange_number, parse_finite, split_number_affixes, CellValue};

/// Which character separates the decimals.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, Default)]
pub enum NumberLocale {
    /// `1,234.56`: decimal point, comma thousands. The invariant form.
    #[default]
    Point,
    /// `1.234,56`: decimal comma, point thousands.
    Comma,
}

impl NumberLocale {
    pub fn decimal_separator(self) -> char {
        match self {
            NumberLocale::Point => '.',
            NumberLocale::Comma => ',',
        }
    }

    pub fn thousands_separator(self) -> char {
        match self {
            NumberLocale::Point => ',',
            NumberLocale::Comma => '.',
        }
    }

    /// Rewrite a number formatted with the invariant separators for this
    /// locale. Every `,` and `.` is swapped, so pass only text that is a
    /// formatted number (with its sign, currency symbol or `%`).
    pub fn localize(self, s: &str) -> String {
        match self {
            NumberLocale::Point => s.to_string(),
            NumberLocale::Comma => s.chars().map(swap_separator).collect(),
        }
    }

    /// Like [`localize`](Self::localize), but only a `,` or `.` followed by a
    /// digit is swapped, so literal punctuation around the number survives.
    /// For text rendered from a custom format code.
    pub(crate) fn localize_digits(self, s: &str) -> String {
        match self {
            NumberLocale::Point => s.to_string(),
            NumberLocale::Comma => {
                let chars: Vec<char> = s.chars().collect();
                chars
                    .iter()
                    .enumerate()
                    .map(|(i, &c)| match chars.get(i + 1) {
                        Some(next) if next.is_ascii_digit() => swap_separator(c),
                        _ => c,
                    })
                    .collect()
            }
        }
    }
}

fn swap_separator(c: char) -> char {
    match c {
        ',' => '.',
        '.' => ',',
        other => other,
    }
}

/// A number read with a decimal comma: 1.234,56 → 1234.56, 1,5 → 1.5,
/// -1.234 → -1234. None if the text is not shaped like one: thousands
/// separators must be dots in groups of three, so `1.5` is not a number here.
pub fn parse_decimal_comma(s: &str) -> Option<f64> {
    let t = s.trim();
    let (neg, body) = match t.strip_prefix('-') {
        Some(rest) => (true, rest),
        None => (false, t.strip_prefix('+').unwrap_or(t)),
    };
    let (int_part, frac) = match body.split_once(',') {
        Some((i, f)) if !f.is_empty() && f.bytes().all(|b| b.is_ascii_digit()) => (i, Some(f)),
        Some(_) => return None,
        None => (body, None),
    };
    if int_part.is_empty() {
        return None;
    }
    // Thousands separators are dots in groups of three after the first group.
    let groups: Vec<&str> = int_part.split('.').collect();
    if groups.len() > 1 {
        if groups[0].is_empty() || groups[0].len() > 3 || groups[1..].iter().any(|g| g.len() != 3) {
            return None;
        }
    }
    if !groups.iter().all(|g| g.bytes().all(|b| b.is_ascii_digit())) {
        return None;
    }
    let mut n: f64 = format!("{}.{}", groups.concat(), frac.unwrap_or("0")).parse().ok()?;
    if neg {
        n = -n;
    }
    Some(n)
}

/// A plain decimal-comma number: [`parse_decimal_comma`], or, when the text
/// has no `.` at all, what [`parse_finite`] reads with the comma as the
/// point — `,5`, `1,5e3`, `1e5`. A `.` is only ever a thousands separator.
pub(crate) fn parse_comma_plain(s: &str) -> Option<f64> {
    parse_decimal_comma(s).or_else(|| {
        if s.contains('.') {
            None
        } else {
            parse_finite(&s.replace(',', "."))
        }
    })
}

/// [`try_parse_number`](crate::cell::try_parse_number) for a locale: a typed
/// number with thousands separators, `$`, a minus or parentheses.
pub fn try_parse_number_locale(s: &str, locale: NumberLocale) -> Option<f64> {
    match locale {
        NumberLocale::Point => crate::cell::try_parse_number(s),
        NumberLocale::Comma => {
            let (negative, body) = split_number_affixes(s)?;
            if !body.as_bytes().first()?.is_ascii_digit() {
                return None;
            }
            let n = parse_decimal_comma(body)?;
            Some(if negative { -n } else { n })
        }
    }
}

/// Cell input as the invariant engine should receive it.
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum TypedInput {
    /// Input that `Sheet::set_value` (always [`NumberLocale::Point`]) reads
    /// with the meaning the person gave it.
    Raw(String),
    /// Text that must be stored as text: the invariant reader would turn it
    /// into a number (`1.5` typed with a decimal comma).
    Text(String),
}

/// Translate what a person typed under `locale` into invariant cell input.
///
/// With [`NumberLocale::Point`] the input passes through untouched. With
/// [`NumberLocale::Comma`] a typed number is rewritten with the invariant
/// separators (`1.234,56` → `1234.56`, `(1,5)` → `(1.5)`, `1,5%` → `1.5%`),
/// which reads back to the same f64; formulas pass through unchanged.
pub fn typed_input(input: &str, locale: NumberLocale) -> TypedInput {
    if locale == NumberLocale::Point || input.trim().starts_with('=') {
        return TypedInput::Raw(input.to_string());
    }
    match CellValue::from_input_locale(input, locale) {
        CellValue::Number(n) => {
            let canon: String = input
                .trim()
                .chars()
                .filter(|&c| c != '.')
                .map(|c| if c == ',' { '.' } else { c })
                .collect();
            match CellValue::from_input(&canon) {
                CellValue::Number(m) if m.to_bits() == n.to_bits() => TypedInput::Raw(canon),
                _ => TypedInput::Raw(interchange_number(n)),
            }
        }
        CellValue::Text(text) => match CellValue::from_input(input) {
            CellValue::Text(_) => TypedInput::Raw(input.to_string()),
            _ => TypedInput::Text(text),
        },
        _ => TypedInput::Raw(input.to_string()),
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::cell::{NegativeStyle, NumberFormat};
    use NumberLocale::{Comma, Point};

    fn debug(value: CellValue) -> String {
        format!("{value:?}")
    }

    fn number(input: &str, locale: NumberLocale) -> Option<f64> {
        match CellValue::from_input_locale(input, locale) {
            CellValue::Number(n) => Some(n),
            _ => None,
        }
    }

    #[test]
    fn comma_input_reads_decimal_commas() {
        assert_eq!(number("1,5", Comma), Some(1.5));
        assert_eq!(number("1.234,56", Comma), Some(1234.56));
        assert_eq!(number("1.234.567,891", Comma), Some(1234567.891));
        assert_eq!(number("1.234", Comma), Some(1234.0));
        assert_eq!(number("-1,5", Comma), Some(-1.5));
        assert_eq!(number("-1.234,5", Comma), Some(-1234.5));
        assert_eq!(number("(1.234,56)", Comma), Some(-1234.56));
        assert_eq!(number("$1.234,56", Comma), Some(1234.56));
        assert_eq!(number("-$1,5", Comma), Some(-1.5));
        assert_eq!(number("($1,5)", Comma), Some(-1.5));
        assert_eq!(number(",5", Comma), Some(0.5));
        assert_eq!(number("42", Comma), Some(42.0));
        assert_eq!(number("1e5", Comma), Some(100000.0));
        assert_eq!(number("1,5e3", Comma), Some(1500.0));
        assert_eq!(number("  2,25  ", Comma), Some(2.25));
    }

    #[test]
    fn comma_input_reads_percent() {
        assert_eq!(number("1,5%", Comma), Some(0.015));
        assert_eq!(number("50%", Comma), Some(0.5));
        assert_eq!(number(" -1.000 % ", Comma), Some(-10.0));
        assert_eq!(number("12,5 %", Comma), Some(0.125));
    }

    #[test]
    fn comma_input_keeps_point_numbers_as_text() {
        for text in ["1.5", "1,234.56", "$1,234.56", "1.23", "1.5%", "--5", "1,2,3", "1.2.3", "(-1,5)", "abc", "inf", "NaN"] {
            assert_eq!(
                debug(CellValue::from_input_locale(text, Comma)),
                debug(CellValue::Text(text.trim().to_string())),
                "{text:?} must stay text with a decimal comma",
            );
        }
    }

    #[test]
    fn comma_input_leaves_formulas_alone() {
        match CellValue::from_input_locale("=1.5+2", Comma) {
            CellValue::Formula { source, ast } => {
                assert_eq!(source, "=1.5+2");
                assert!(ast.is_some());
            }
            other => panic!("{other:?}"),
        }
    }

    #[test]
    fn point_input_is_unchanged() {
        let cases = [
            "", "  ", "1,234", "1,5", "1.5", "5,369.89", "$1,234.56", "($1,234.56)", "-17,616.16",
            "(500)", "1%", " -1,000 % ", "1.5%", ".5", "1e5", "1.234,56", "ACME, Inc.", "007",
            "inf", "=SUM(A1:A3)", "text", "-$1,234",
        ];
        for input in cases {
            assert_eq!(
                debug(CellValue::from_input_locale(input, Point)),
                debug(CellValue::from_input(input)),
                "{input:?}",
            );
            assert_eq!(try_parse_number_locale(input, Point), crate::cell::try_parse_number(input));
            assert_eq!(typed_input(input, Point), TypedInput::Raw(input.to_string()));
        }
        // The point reading of the cases the comma reading changes.
        assert_eq!(number("1,5", Point), None);
        assert_eq!(number("1,234", Point), Some(1234.0));
        assert_eq!(number("1.5", Point), Some(1.5));
    }

    #[test]
    fn typed_input_rewrites_comma_numbers_for_the_invariant_reader() {
        let raw = |s: &str| TypedInput::Raw(s.to_string());
        assert_eq!(typed_input("1,5", Comma), raw("1.5"));
        assert_eq!(typed_input("1.234,56", Comma), raw("1234.56"));
        assert_eq!(typed_input("(1.234,56)", Comma), raw("(1234.56)"));
        assert_eq!(typed_input("$1,5", Comma), raw("$1.5"));
        assert_eq!(typed_input("1,5%", Comma), raw("1.5%"));
        assert_eq!(typed_input("42", Comma), raw("42"));
        assert_eq!(typed_input("=1.5+2", Comma), raw("=1.5+2"));
        assert_eq!(typed_input("hello", Comma), raw("hello"));
        assert_eq!(typed_input("", Comma), raw(""));
        assert_eq!(typed_input("1.5", Comma), TypedInput::Text("1.5".into()));
        assert_eq!(typed_input(" 1,234.56 ", Comma), TypedInput::Text("1,234.56".into()));
        for input in ["1,5", "1.234,56", "(1.234,56)", "$1,5", "1,5%", "-0,001", "1,5e3", ",5"] {
            let TypedInput::Raw(raw) = typed_input(input, Comma) else { panic!("{input}") };
            assert_eq!(debug(CellValue::from_input(&raw)), debug(CellValue::from_input_locale(input, Comma)), "{input}");
        }
    }

    fn fmt(n: f64, format: &NumberFormat, locale: NumberLocale) -> String {
        CellValue::format_number_locale(n, format, locale)
    }

    #[test]
    fn comma_display_swaps_separators() {
        let number = NumberFormat::Number { decimals: 2, thousands: true, negative: NegativeStyle::Minus };
        assert_eq!(fmt(1234.5, &number, Comma), "1.234,50");
        assert_eq!(fmt(-1234567.891, &number, Comma), "-1.234.567,89");
        let parens = NumberFormat::Number { decimals: 2, thousands: true, negative: NegativeStyle::Parens };
        assert_eq!(fmt(-1234.5, &parens, Comma), "(1.234,50)");
        let plain = NumberFormat::Number { decimals: 3, thousands: false, negative: NegativeStyle::Minus };
        assert_eq!(fmt(1234.5, &plain, Comma), "1234,500");
        let currency = NumberFormat::Currency { decimals: 2, thousands: true, negative: NegativeStyle::Minus, symbol: None };
        assert_eq!(fmt(-1234.5, &currency, Comma), "-$1.234,50");
        let euro = NumberFormat::Currency { decimals: 2, thousands: true, negative: NegativeStyle::Parens, symbol: Some("€".into()) };
        assert_eq!(fmt(-1234.5, &euro, Comma), "(€1.234,50)");
        assert_eq!(fmt(0.125, &NumberFormat::Percent { decimals: 1 }, Comma), "12,5%");
        assert_eq!(fmt(1.5, &NumberFormat::General, Comma), "1,50");
        assert_eq!(fmt(42.0, &NumberFormat::General, Comma), "42");
        // A negative that rounds to zero still shows zero.
        assert_eq!(fmt(-0.001, &number, Comma), "0,00");
    }

    #[test]
    fn comma_display_handles_custom_codes() {
        let code = |c: &str| NumberFormat::Custom(c.to_string());
        assert_eq!(fmt(1234.5, &code("#,##0.00"), Comma), "1.234,50");
        assert_eq!(fmt(-1234.5, &code("#,##0.00;(#,##0.00)"), Comma), "(1.234,50)");
        assert_eq!(fmt(0.25, &code("0.0%"), Comma), "25,0%");
        assert_eq!(fmt(1234.5, &code("#,##0.00\" EUR\""), Comma), "1.234,50 EUR");
        assert_eq!(fmt(3.0, &code("0\" pcs., approx.\""), Comma), "3 pcs., approx.");
        // Accounting: the same text as point, separators swapped.
        let acct = code("_($* #,##0.00_);_($* (#,##0.00);_($* \"-\"??_);_(@_)");
        assert_eq!(fmt(-1234.5, &acct, Comma), fmt(-1234.5, &acct, Point).replace(',', "#").replace('.', ",").replace('#', "."));
        assert_eq!(fmt(1.5, &code("General"), Comma), "1,5");
        assert_eq!(fmt(0.0, &code(";;;"), Comma), "");
    }

    #[test]
    fn comma_display_leaves_dates_and_times_alone() {
        let serial = 46266.58; // 2026-09-01 13:55
        for format in [
            NumberFormat::Date { style: crate::cell::DateStyle::Short },
            NumberFormat::Date { style: crate::cell::DateStyle::Long },
            NumberFormat::Time,
            NumberFormat::DateTime,
            NumberFormat::Custom("mmm d, yyyy".into()),
            NumberFormat::Custom("dd.mm.yyyy".into()),
            NumberFormat::Custom("h:mm:ss.000".into()),
        ] {
            assert_eq!(fmt(serial, &format, Comma), fmt(serial, &format, Point), "{format:?}");
        }
    }

    #[test]
    fn display_round_trips_through_comma_input() {
        let general = NumberFormat::Number { decimals: 2, thousands: true, negative: NegativeStyle::Minus };
        let parens = NumberFormat::Number { decimals: 2, thousands: true, negative: NegativeStyle::Parens };
        let currency = NumberFormat::Currency { decimals: 2, thousands: true, negative: NegativeStyle::Parens, symbol: None };
        for n in [0.0, 1.5, -1.5, 1234.56, -1234567.25, 0.01, 999999.99] {
            for format in [&general, &parens, &currency, &NumberFormat::Percent { decimals: 2 }] {
                let shown = fmt(n, format, Comma);
                let back = number(&shown, Comma).unwrap_or_else(|| panic!("{shown:?} did not read back"));
                assert!((back - n).abs() < 1e-9, "{n} → {shown:?} → {back}");
            }
            // The editor shows the full value; committing it unchanged is exact.
            let edit = Comma.localize(&crate::cell::format_f64_display(n));
            assert_eq!(number(&edit, Comma), Some(n), "{edit:?}");
        }
    }

    #[test]
    fn point_display_is_unchanged() {
        let formats = [
            NumberFormat::General,
            NumberFormat::Number { decimals: 2, thousands: true, negative: NegativeStyle::Minus },
            NumberFormat::Number { decimals: 0, thousands: false, negative: NegativeStyle::Parens },
            NumberFormat::Currency { decimals: 2, thousands: true, negative: NegativeStyle::Parens, symbol: Some("€".into()) },
            NumberFormat::Percent { decimals: 1 },
            NumberFormat::Time,
            NumberFormat::Custom("#,##0.00;(#,##0.00);\"-\"".into()),
            NumberFormat::Custom("0.0%".into()),
            NumberFormat::Custom("General".into()),
        ];
        for n in [0.0, -0.0, 1.5, -1234.5678, 1e12, -0.004, 0.125] {
            for format in &formats {
                assert_eq!(fmt(n, format, Point), CellValue::format_number(n, format), "{n} {format:?}");
            }
        }
        assert_eq!(CellValue::format_number(1234.5, &formats[1]), "1,234.50");
    }

    #[test]
    fn decimal_comma_parser() {
        assert_eq!(parse_decimal_comma("1.234,56"), Some(1234.56));
        assert_eq!(parse_decimal_comma("1,5"), Some(1.5));
        assert_eq!(parse_decimal_comma("-1.234"), Some(-1234.0));
        assert_eq!(parse_decimal_comma("1.5"), None);
        assert_eq!(parse_decimal_comma("1,"), None);
        assert_eq!(parse_decimal_comma(",5"), None);
        assert_eq!(parse_decimal_comma("1234.567"), None);
    }
}
