// Shared helper functions for formula evaluation

use crate::sheet::SheetRef;
use super::eval::{evaluate, CellLookup, EvalResult, Value, NamedRangeResolution};
use super::parser::{BoundExpr, Expr};

/// Read a single cell's typed value, honoring the sheet the reference points at.
pub(crate) fn read_cell_value<L: CellLookup>(lookup: &L, sheet: &SheetRef, row: usize, col: usize) -> Value {
    match sheet {
        SheetRef::Current => lookup.get_cell_value(row, col),
        SheetRef::Id(id) => lookup.get_value_sheet(*id, row, col),
        SheetRef::RefError { .. } => Value::Empty,
    }
}

/// Compare two Values for sorting
/// Order: Numbers < Text < Empty < Errors (ascending)
pub(crate) fn value_compare(a: &Value, b: &Value) -> std::cmp::Ordering {
    use std::cmp::Ordering;

    // Type ordering: Number=0, Text=1, Boolean=2, Empty=3, Error=4
    fn type_rank(v: &Value) -> u8 {
        match v {
            Value::Number(_) => 0,
            Value::Text(_) => 1,
            Value::Boolean(_) => 2,
            Value::Empty => 3,
            Value::Error(_) => 4,
        }
    }

    let rank_a = type_rank(a);
    let rank_b = type_rank(b);

    if rank_a != rank_b {
        return rank_a.cmp(&rank_b);
    }

    // Same type - compare within type
    match (a, b) {
        (Value::Number(na), Value::Number(nb)) => {
            na.partial_cmp(nb).unwrap_or(Ordering::Equal)
        }
        (Value::Text(sa), Value::Text(sb)) => {
            // Case-insensitive comparison
            sa.to_lowercase().cmp(&sb.to_lowercase())
        }
        (Value::Boolean(ba), Value::Boolean(bb)) => {
            // FALSE < TRUE
            ba.cmp(bb)
        }
        (Value::Error(ea), Value::Error(eb)) => {
            ea.cmp(eb)
        }
        _ => Ordering::Equal, // Empty == Empty
    }
}

// Helper functions for date calculations

/// Convert year/month/day to Excel serial date number
pub(crate) fn date_to_serial(year: i32, month: i32, day: i32) -> f64 {
    // Handle month overflow/underflow
    let mut y = year;
    let mut m = month;
    while m > 12 {
        m -= 12;
        y += 1;
    }
    while m < 1 {
        m += 12;
        y -= 1;
    }

    // Calculate days since Excel epoch (1899-12-30)
    // Using a simplified algorithm
    let a = (14 - m) / 12;
    let y_adj = y + 4800 - a;
    let m_adj = m + 12 * a - 3;

    let jdn = day + (153 * m_adj + 2) / 5 + 365 * y_adj + y_adj / 4 - y_adj / 100 + y_adj / 400 - 32045;

    // Excel epoch JDN (1899-12-30) = 2415019
    (jdn - 2415019) as f64
}

/// Convert Excel serial date number to year/month/day
pub(crate) fn serial_to_date(serial: f64) -> (i32, i32, i32) {
    let serial = serial.floor() as i32;
    let jdn = serial + 2415019; // Convert to Julian Day Number

    // Algorithm to convert JDN to Gregorian date
    let a = jdn + 32044;
    let b = (4 * a + 3) / 146097;
    let c = a - (146097 * b) / 4;
    let d = (4 * c + 3) / 1461;
    let e = c - (1461 * d) / 4;
    let m = (5 * e + 2) / 153;

    let day = e - (153 * m + 2) / 5 + 1;
    let month = m + 3 - 12 * (m / 10);
    let year = 100 * b + d - 4800 + m / 10;

    (year, month, day)
}

/// Get the number of days in a month
pub(crate) fn days_in_month(year: i32, month: i32) -> i32 {
    match month {
        1 | 3 | 5 | 7 | 8 | 10 | 12 => 31,
        4 | 6 | 9 | 11 => 30,
        2 => {
            if (year % 4 == 0 && year % 100 != 0) || (year % 400 == 0) {
                29
            } else {
                28
            }
        }
        _ => 30,
    }
}

/// Try to parse a date string and return Excel serial number.
/// Supports formats:
/// - ISO: "2023-11-07", "2023/11/07"
/// - US: "11/07/2023", "11-07-2023"
/// Returns None if the string doesn't look like a date.
pub fn try_parse_date_string(s: &str) -> Option<f64> {
    let s = s.trim();
    if s.is_empty() {
        return None;
    }

    // Try ISO format: YYYY-MM-DD or YYYY/MM/DD
    if s.len() >= 6 && s.len() <= 10 {
        // Check for ISO pattern (starts with 4-digit year)
        if let Some(sep_pos) = s.find(['-', '/']) {
            if sep_pos == 4 {
                let sep = s.chars().nth(sep_pos).unwrap();
                let parts: Vec<&str> = s.split(sep).collect();
                if parts.len() == 3 {
                    if let (Ok(year), Ok(month), Ok(day)) = (
                        parts[0].parse::<i32>(),
                        parts[1].parse::<i32>(),
                        parts[2].parse::<i32>(),
                    ) {
                        if (1..=12).contains(&month) && (1..=31).contains(&day) && (1900..=9999).contains(&year) {
                            return Some(date_to_serial(year, month, day));
                        }
                    }
                }
            }
        }

        // Try US format: MM/DD/YYYY or MM-DD-YYYY, or with a two-digit year
        // (10/8/26), which Excel reads as 1930-2029: 00-29 is 20xx, 30-99 is 19xx.
        if let Some(sep) = s.chars().find(|&c| c == '/' || c == '-') {
            let parts: Vec<&str> = s.split(sep).collect();
            if parts.len() == 3 && (parts[2].len() == 4 || parts[2].len() == 2) {
                if let (Ok(month), Ok(day), Ok(year)) = (
                    parts[0].parse::<i32>(),
                    parts[1].parse::<i32>(),
                    parts[2].parse::<i32>().map(|y| match (parts[2].len(), y) {
                        (2, 0..=29) => 2000 + y,
                        (2, _) => 1900 + y,
                        _ => y,
                    }),
                ) {
                    if (1..=12).contains(&month) && (1..=31).contains(&day) && (1900..=9999).contains(&year) {
                        return Some(date_to_serial(year, month, day));
                    }
                }
            }
        }
    }

    None
}

/// Round to 15 significant figures — the precision a spreadsheet actually promises.
///
/// Decimal inputs rarely survive binary exactly: 1.005 is stored as 1.00499999999999989,
/// so 1.005 * 100 is 100.49999999999999 and a plain `round()` gives 100, not 101. Snapping
/// the scaled value to 15 significant figures first recovers the decimal the user typed
/// before the rounding decision is made, which is what Excel does.
pub(crate) fn round_to_15_sig(x: f64) -> f64 {
    if x == 0.0 || !x.is_finite() {
        return x;
    }
    format!("{:.14e}", x).parse().unwrap_or(x)
}

#[derive(Clone, Copy)]
pub(crate) enum RoundMode {
    /// ROUND: nearest, halves away from zero.
    Nearest,
    /// ROUNDUP: away from zero.
    AwayFromZero,
    /// ROUNDDOWN and TRUNC: towards zero.
    TowardZero,
}

/// Round `value` to `digits` decimal places (negative digits round left of the point).
///
/// Shared by ROUND, ROUNDUP, ROUNDDOWN and TRUNC, which used to scale and round the raw
/// binary product — ROUNDDOWN(4.35,2) came out 4.34 and ROUNDUP(1.1,2) 1.11.
pub(crate) fn round_to_digits(value: f64, digits: i32, mode: RoundMode) -> f64 {
    if value == 0.0 || !value.is_finite() {
        return value;
    }
    let apply = |x: f64| match mode {
        RoundMode::Nearest => x.round(),
        RoundMode::AwayFromZero => if x >= 0.0 { x.ceil() } else { x.floor() },
        RoundMode::TowardZero => x.trunc(),
    };
    // Past ~308 the factor overflows; no f64 has digits that far out anyway.
    let digits = digits.clamp(-308, 308);
    if digits >= 0 {
        let factor = 10_f64.powi(digits);
        let scaled = value * factor;
        // Asking for more decimals than the value holds changes nothing.
        if !scaled.is_finite() || scaled.abs() >= 1e15 {
            return value;
        }
        apply(round_to_15_sig(scaled)) / factor
    } else {
        // Divide rather than multiply by 10^digits: 0.01 is not exact, 100 is.
        let factor = 10_f64.powi(-digits);
        apply(round_to_15_sig(value / factor)) * factor
    }
}

/// Excel's MOD: the remainder takes the sign of the divisor, n - d*INT(n/d).
///
/// Rust's `%` keeps the sign of the dividend, which gave MOD(-10,3) = -1 instead of 2 —
/// wrong for every "wrap a negative offset into a range" formula. The quotient is snapped
/// to 15 figures so MOD(0.3,0.1) is 0 rather than the 0.0999... left by binary division.
/// The caller handles a zero divisor.
pub(crate) fn excel_mod(n: f64, d: f64) -> f64 {
    let q = round_to_15_sig(n / d).floor();
    let r = n - d * q;
    // What is left below the operands' 15th figure is binary residue, not remainder:
    // 0.3 - 0.1*3 is -5.6e-17.
    if r.abs() <= n.abs().max(d.abs()) * 1e-14 {
        return 0.0;
    }
    let r = round_to_15_sig(r);
    // Snapping can land exactly on the divisor; that is a full turn, i.e. zero.
    if r == d { 0.0 } else { r }
}

/// Next value from the process-wide generator behind RAND and RANDBETWEEN.
///
/// Both used to hash the current clock reading on every call. The browser clock ticks in
/// milliseconds, so every RAND() in one recalculation read the same instant and returned
/// the same number. This is SplitMix64: seeded once from the clock, then advanced on
/// every call, so neighbouring cells get independent values.
pub(crate) fn next_random_u64() -> u64 {
    if let Some(seeded) = crate::timing::seeded_random_u64() {
        return seeded;
    }
    use std::sync::atomic::{AtomicU64, Ordering};
    const GAMMA: u64 = 0x9E37_79B9_7F4A_7C15;
    static STATE: AtomicU64 = AtomicU64::new(0);

    if STATE.load(Ordering::Relaxed) == 0 {
        let seed = (crate::timing::now_since_epoch().as_nanos() as u64) | 1;
        let _ = STATE.compare_exchange(0, seed, Ordering::Relaxed, Ordering::Relaxed);
    }
    let mut z = STATE.fetch_add(GAMMA, Ordering::Relaxed).wrapping_add(GAMMA);
    z = (z ^ (z >> 30)).wrapping_mul(0xBF58_476D_1CE4_E5B9);
    z = (z ^ (z >> 27)).wrapping_mul(0x94D0_49BB_1331_11EB);
    z ^ (z >> 31)
}

/// Uniform in [0, 1): the top 53 bits, so every value is exactly representable.
pub(crate) fn next_random_f64() -> f64 {
    (next_random_u64() >> 11) as f64 / (1u64 << 53) as f64
}

/// Compare two floats for spreadsheet equality.
///
/// Uses a magnitude-relative tolerance rather than a bare `f64::EPSILON` absolute check.
/// `f64::EPSILON` (~2.2e-16) is only meaningful near 1.0: for large values `=` would never
/// hold (rounding error exceeds it) and near zero it is needlessly loose. A relative
/// tolerance tracks the ~15 significant figures a spreadsheet treats as "equal".
pub(crate) fn approx_eq(a: f64, b: f64) -> bool {
    if a == b {
        return true;
    }
    let scale = a.abs().max(b.abs());
    (a - b).abs() <= (scale * 1e-12).max(f64::EPSILON)
}

/// Case-insensitive text match supporting Excel-style wildcards: `*` matches any run of
/// characters, `?` matches exactly one, and `~` escapes the following `*`/`?`/`~` to a
/// literal. With no wildcard characters this is a plain case-insensitive equality.
pub(crate) fn wildcard_match(pattern: &str, text: &str) -> bool {
    if !pattern.contains(['*', '?', '~']) {
        return pattern.eq_ignore_ascii_case(text);
    }

    enum Tok {
        Star,
        AnyOne,
        Lit(char),
    }
    let pchars: Vec<char> = pattern.to_lowercase().chars().collect();
    let mut toks: Vec<Tok> = Vec::with_capacity(pchars.len());
    let mut i = 0;
    while i < pchars.len() {
        match pchars[i] {
            '~' if i + 1 < pchars.len() => {
                toks.push(Tok::Lit(pchars[i + 1]));
                i += 2;
            }
            '*' => {
                toks.push(Tok::Star);
                i += 1;
            }
            '?' => {
                toks.push(Tok::AnyOne);
                i += 1;
            }
            c => {
                toks.push(Tok::Lit(c));
                i += 1;
            }
        }
    }

    let t: Vec<char> = text.to_lowercase().chars().collect();
    let (mut pi, mut ti) = (0usize, 0usize);
    // Backtracking anchor for the most recent `*`.
    let (mut star_pi, mut star_ti): (Option<usize>, usize) = (None, 0);
    while ti < t.len() {
        match toks.get(pi) {
            Some(Tok::Star) => {
                star_pi = Some(pi);
                star_ti = ti;
                pi += 1;
            }
            Some(Tok::AnyOne) => {
                pi += 1;
                ti += 1;
            }
            Some(Tok::Lit(c)) if *c == t[ti] => {
                pi += 1;
                ti += 1;
            }
            _ => match star_pi {
                Some(sp) => {
                    pi = sp + 1;
                    star_ti += 1;
                    ti = star_ti;
                }
                None => return false,
            },
        }
    }
    while matches!(toks.get(pi), Some(Tok::Star)) {
        pi += 1;
    }
    pi == toks.len()
}

/// A parsed SUMIF/COUNTIF-family criterion: an operator and a typed operand.
///
/// Criteria are their own small language (">5", "<>x", "a*"), not a lookup
/// key, so they deliberately do not follow the lookup rule that types must
/// agree: a numeric-looking criterion compares numerically, and an equality
/// criterion such as 23 or "=23" also matches a text cell holding "23", as in
/// Excel. Everything else follows Excel's split by the cell's real type:
///
/// - `<`, `<=`, `>`, `>=` with a number see only number cells; with text they
///   compare text cells case-insensitively. Blanks, logicals and errors never
///   satisfy an ordering.
/// - `<>` is the complement of equality *against number/text/logical/error
///   cells of the operand's type* — so "<>23" counts the text "23", blanks
///   and errors, and only excludes the number 23.
/// - Wildcards (`*`, `?`, `~`) apply to text cells only; "1*" never matches
///   the number 12.
/// - "TRUE"/"FALSE" and error literals ("#N/A") written as text are logical
///   and error operands, matching only logical and error cells (and, for
///   logicals, cells typed TRUE/FALSE, which are stored as text).
/// - A criterion read from an empty cell is 0, so it never matches a blank.
///   An empty criterion ("" or "=") matches blank cells; "" also matches
///   empty text. "<>" matches every cell that is not blank.
///
/// The cell side must be the cell's typed value (`get_typed`): reading it as
/// text and parsing it back cannot tell the number 23 from the text "23".
#[derive(Debug, Clone, PartialEq)]
pub(crate) struct Criterion {
    op: CriterionOp,
    operand: CriterionOperand,
}

#[derive(Debug, Clone, Copy, PartialEq)]
enum CriterionOp { Eq, Ne, Lt, Le, Gt, Ge }

#[derive(Debug, Clone, PartialEq)]
enum CriterionOperand {
    Number(f64),
    Text(String),
    Boolean(bool),
    Error(String),
    /// "" (blank or empty text) when `strict` is false; "=" (blank only) when true.
    Empty { strict: bool },
}

/// The error code an error value starts with ("#DIV/0! detail" → "#DIV/0!").
fn error_code(e: &str) -> &str {
    e.split_whitespace().next().unwrap_or(e)
}

/// The logical a cell typed as TRUE/FALSE stands for (stored as text).
fn text_logical(s: &str) -> Option<bool> {
    if s.eq_ignore_ascii_case("TRUE") {
        Some(true)
    } else if s.eq_ignore_ascii_case("FALSE") {
        Some(false)
    } else {
        None
    }
}

fn parse_error_literal(s: &str) -> Option<String> {
    const CODES: [&str; 10] = [
        "#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A", "#SPILL!", "#CALC!", "#GETTING_DATA",
    ];
    CODES.iter().find(|c| c.eq_ignore_ascii_case(s)).map(|c| c.to_string())
}

impl Criterion {
    pub(crate) fn parse(criteria: &EvalResult) -> Criterion {
        let eq = |operand| Criterion { op: CriterionOp::Eq, operand };
        match criteria {
            EvalResult::Number(n) => eq(CriterionOperand::Number(*n)),
            EvalResult::Boolean(b) => eq(CriterionOperand::Boolean(*b)),
            EvalResult::Error(e) => eq(CriterionOperand::Error(error_code(e).to_string())),
            // A reference to an empty cell is the number 0, as in Excel.
            EvalResult::Empty => eq(CriterionOperand::Number(0.0)),
            EvalResult::Text(s) => Self::parse_text(s),
            other => Self::parse_text(&other.to_text()),
        }
    }

    fn parse_text(s: &str) -> Criterion {
        let (op, rest) = if let Some(r) = s.strip_prefix(">=") {
            (CriterionOp::Ge, r)
        } else if let Some(r) = s.strip_prefix("<=") {
            (CriterionOp::Le, r)
        } else if let Some(r) = s.strip_prefix("<>") {
            (CriterionOp::Ne, r)
        } else if let Some(r) = s.strip_prefix('>') {
            (CriterionOp::Gt, r)
        } else if let Some(r) = s.strip_prefix('<') {
            (CriterionOp::Lt, r)
        } else if let Some(r) = s.strip_prefix('=') {
            (CriterionOp::Eq, r)
        } else {
            (CriterionOp::Eq, s)
        };
        let explicit_op = rest.len() != s.len();
        let trimmed = rest.trim();
        // After an operator, spaces are dropped (">= 5"); without one the
        // criterion is read as written, so " 5" is text, as before and in Excel.
        let operand_text = if explicit_op { trimmed } else { rest };
        let operand = if rest.is_empty() {
            CriterionOperand::Empty { strict: explicit_op && op == CriterionOp::Eq }
        } else if let Some(n) = crate::cell::parse_finite(operand_text) {
            // parse_finite, not str::parse: "inf", "nan" and "1e400" are text.
            CriterionOperand::Number(n)
        } else if let Some(serial) = (operand_text.trim() == operand_text)
            .then(|| try_parse_date_string(operand_text))
            .flatten()
        {
            // ">1/1/2024" compares date serials, so it sees date cells
            // (numbers), never text that happens to spell a date.
            CriterionOperand::Number(serial)
        } else if let Some(b) = text_logical(operand_text) {
            CriterionOperand::Boolean(b)
        } else if let Some(code) = parse_error_literal(operand_text) {
            CriterionOperand::Error(code)
        } else {
            CriterionOperand::Text(operand_text.to_string())
        };
        Criterion { op, operand }
    }

    /// Does the cell holding `value` satisfy this criterion?
    pub(crate) fn matches(&self, value: &Value) -> bool {
        use std::cmp::Ordering;
        use CriterionOperand as O;
        let ordering = |ord: Ordering| match self.op {
            CriterionOp::Lt => ord == Ordering::Less,
            CriterionOp::Le => ord != Ordering::Greater,
            CriterionOp::Gt => ord == Ordering::Greater,
            CriterionOp::Ge => ord != Ordering::Less,
            CriterionOp::Eq | CriterionOp::Ne => unreachable!(),
        };
        match self.op {
            CriterionOp::Eq => self.equals(value),
            CriterionOp::Ne => match &self.operand {
                O::Empty { .. } => !matches!(value, Value::Empty),
                // Only a number cell equal to the operand is excluded; the
                // text "23" is not 23 for "<>", though it is for "=".
                O::Number(n) => !matches!(value, Value::Number(v) if approx_eq(*v, *n)),
                _ => !self.equals(value),
            },
            _ => match (&self.operand, value) {
                (O::Number(n), Value::Number(v)) => v.partial_cmp(n).is_some_and(ordering),
                (O::Text(t), Value::Text(s)) => ordering(s.to_lowercase().cmp(&t.to_lowercase())),
                (O::Boolean(b), Value::Boolean(v)) => ordering(v.cmp(b)),
                // Typed TRUE/FALSE is stored as text; order it as the logical,
                // consistent with equality below.
                (O::Boolean(b), Value::Text(s)) => text_logical(s).is_some_and(|v| ordering(v.cmp(b))),
                _ => false,
            },
        }
    }

    fn equals(&self, value: &Value) -> bool {
        use CriterionOperand as O;
        match (&self.operand, value) {
            (O::Number(n), Value::Number(v)) => approx_eq(*v, *n),
            (O::Number(n), Value::Text(s)) => crate::cell::parse_finite(s.trim()).is_some_and(|v| approx_eq(v, *n)),
            (O::Text(t), Value::Text(s)) => wildcard_match(t, s),
            (O::Boolean(b), Value::Boolean(v)) => b == v,
            // A typed TRUE/FALSE is stored as text (cells hold no logical
            // literal), so that spelling is the logical here. Excel would not
            // match the text "TRUE"; this engine cannot tell the two apart.
            (O::Boolean(b), Value::Text(s)) => text_logical(s) == Some(*b),
            (O::Error(code), Value::Error(e)) => error_code(e).eq_ignore_ascii_case(code),
            (O::Empty { .. }, Value::Empty) => true,
            (O::Empty { strict }, Value::Text(s)) => !strict && s.is_empty(),
            _ => false,
        }
    }
}

/// How COUNTUNIQUE and COUNTUNIQUEIFS tell values apart: text without case,
/// as UNIQUE does; a number and the same digits as text differ, as do TRUE
/// and 1. Blanks and empty text are not values (`None`); an error is the
/// result (`Err`).
pub(crate) fn unique_key(value: Value) -> Result<Option<String>, String> {
    Ok(Some(match value {
        Value::Error(e) => return Err(e),
        Value::Empty => return Ok(None),
        Value::Text(t) if t.is_empty() => return Ok(None),
        // -0 and 0 are one value.
        Value::Number(n) => format!("n{}", if n == 0.0 { 0.0 } else { n }),
        Value::Text(t) => format!("t{}", t.to_lowercase()),
        Value::Boolean(b) => format!("b{b}"),
    }))
}

/// Helper to get text from a cell, handling cross-sheet references
/// A cell's typed value, honouring a sheet reference.
///
/// The counterpart to `get_text_for_sheet`, for callers that need to know
/// whether a cell holds text or a number rather than what it looks like.
pub(crate) fn get_typed_for_sheet<L: CellLookup>(
    lookup: &L,
    sheet: &SheetRef,
    row: usize,
    col: usize,
) -> Result<crate::formula::eval::Value, String> {
    match sheet {
        SheetRef::Current => Ok(lookup.get_typed(row, col)),
        SheetRef::Id(id) => Ok(lookup.get_typed_sheet(*id, row, col)),
        SheetRef::RefError { .. } => Err("#REF!".to_string()),
    }
}

/// An evaluation error as Excel reports it. Engine conversion messages
/// ("Cannot convert 'x' to number") become #VALUE!; error values pass through.
pub(crate) fn excel_error(e: String) -> String {
    if e.starts_with('#') { e } else { "#VALUE!".to_string() }
}

pub(crate) fn get_text_for_sheet<L: CellLookup>(lookup: &L, sheet: &SheetRef, row: usize, col: usize) -> Result<String, String> {
    match sheet {
        SheetRef::Current => Ok(lookup.get_text(row, col)),
        SheetRef::Id(id) => Ok(lookup.get_text_sheet(*id, row, col)),
        SheetRef::RefError { .. } => Err("#REF!".to_string()),
    }
}

pub(crate) fn collect_numbers<L: CellLookup>(args: &[BoundExpr], lookup: &L) -> Result<Vec<f64>, String> {
    collect_numbers_impl(args, lookup, false)
}

/// COUNT ignores error-valued cells in ranges and arrays.
pub(crate) fn collect_count_numbers<L: CellLookup>(args: &[BoundExpr], lookup: &L) -> Result<Vec<f64>, String> {
    collect_numbers_impl(args, lookup, true)
}

fn collect_numbers_impl<L: CellLookup>(args: &[BoundExpr], lookup: &L, ignore_range_errors: bool) -> Result<Vec<f64>, String> {
    let mut values = Vec::new();

    for arg in args {
        match arg {
            Expr::Range { sheet, start_col, start_row, end_col, end_row, .. } => {
                collect_numbers_from_range_sheet(sheet, *start_row, *start_col, *end_row, *end_col, lookup, &mut values, ignore_range_errors)?;
            }
            Expr::NamedRange(name) => {
                // Resolve named range and collect numbers from it
                match lookup.resolve_named_range(name) {
                    None => return Err(format!("#NAME? '{}'", name)),
                    Some(NamedRangeResolution::Cell { row, col }) => {
                        collect_numbers_from_range_sheet(&SheetRef::Current, row, col, row, col, lookup, &mut values, ignore_range_errors)?;
                    }
                    Some(NamedRangeResolution::Range { start_row, start_col, end_row, end_col }) => {
                        collect_numbers_from_range_sheet(&SheetRef::Current, start_row, start_col, end_row, end_col, lookup, &mut values, ignore_range_errors)?;
                    }
                }
            }
            _ => {
                // A function may return a range as an Array (e.g. OFFSET/INDIRECT over a
                // multi-cell region). Flatten its numeric cells like a Range arg does,
                // skipping text/blanks; scalars keep the strict number-or-error behavior.
                match evaluate(arg, lookup) {
                    EvalResult::Array(arr) => {
                        for r in 0..arr.rows() {
                            for c in 0..arr.cols() {
                                match arr.get(r, c) {
                                    // An error inside the array is the result, as with
                                    // an error cell inside a range.
                                    Some(Value::Error(e)) if !ignore_range_errors => return Err(e.clone()),
                                    Some(Value::Empty) if ignore_range_errors => {},
                                    Some(v) => {
                                        if let Ok(n) = EvalResult::from_value(v).to_number() {
                                            values.push(n);
                                        }
                                    }
                                    None => {}
                                }
                            }
                        }
                    }
                    result => {
                        let n = result.to_number()?;
                        values.push(n)
                    },
                }
            }
        }
    }

    Ok(values)
}

/// Collect numbers from a range, supporting cross-sheet references.
fn collect_numbers_from_range_sheet<L: CellLookup>(
    sheet: &SheetRef,
    start_row: usize,
    start_col: usize,
    end_row: usize,
    end_col: usize,
    lookup: &L,
    values: &mut Vec<f64>,
    ignore_errors: bool,
) -> Result<(), String> {
    if let SheetRef::RefError { .. } = sheet {
        return Err("#REF!".to_string());
    }
    let min_row = start_row.min(end_row);
    let max_row = start_row.max(end_row);
    let min_col = start_col.min(end_col);
    let max_col = start_col.max(end_col);
    if ignore_errors {
        lookup.numbers_in_range(sheet, min_row, min_col, max_row, max_col, values)
    } else {
        lookup.checked_numbers_in_range(sheet, min_row, min_col, max_row, max_col, values)
    }
}

pub(crate) fn collect_all_values<L: CellLookup>(args: &[BoundExpr], lookup: &L) -> Vec<EvalResult> {
    let mut values = Vec::new();

    for arg in args {
        match arg {
            Expr::Range { sheet, start_col, start_row, end_col, end_row, .. } => {
                if let Err(e) = collect_all_values_from_range_sheet(sheet, *start_row, *start_col, *end_row, *end_col, lookup, &mut values) {
                    values.push(EvalResult::Error(e));
                }
            }
            Expr::NamedRange(name) => {
                // Resolve named range and collect all values from it
                match lookup.resolve_named_range(name) {
                    None => values.push(EvalResult::Error(format!("#NAME? '{}'", name))),
                    Some(NamedRangeResolution::Cell { row, col }) => {
                        let text = lookup.get_text(row, col);
                        if text.is_empty() {
                            values.push(EvalResult::Text(String::new()));
                        } else if let Ok(n) = text.parse::<f64>() {
                            values.push(EvalResult::Number(n));
                        } else {
                            values.push(EvalResult::Text(text));
                        }
                    }
                    Some(NamedRangeResolution::Range { start_row, start_col, end_row, end_col }) => {
                        collect_all_values_from_range(start_row, start_col, end_row, end_col, lookup, &mut values);
                    }
                }
            }
            _ => match evaluate(arg, lookup) {
                // A computed array — FILTER(...), B2:B9*2 — contributes every element,
                // not just its top-left cell.
                EvalResult::Array(arr) => {
                    for r in 0..arr.rows() {
                        for c in 0..arr.cols() {
                            if let Some(v) = arr.get(r, c) {
                                values.push(EvalResult::from_value(v));
                            }
                        }
                    }
                }
                other => values.push(other),
            },
        }
    }

    values
}

/// Collect all values from a range, supporting cross-sheet references
fn collect_all_values_from_range_sheet<L: CellLookup>(
    sheet: &SheetRef,
    start_row: usize,
    start_col: usize,
    end_row: usize,
    end_col: usize,
    lookup: &L,
    values: &mut Vec<EvalResult>,
) -> Result<(), String> {
    // Check for RefError early
    if let SheetRef::RefError { .. } = sheet {
        return Err("#REF!".to_string());
    }

    let min_row = start_row.min(end_row);
    let max_row = start_row.max(end_row);
    let min_col = start_col.min(end_col);
    let max_col = start_col.max(end_col);

    for r in min_row..=max_row {
        for c in min_col..=max_col {
            let text = get_text_for_sheet(lookup, sheet, r, c)?;
            if text.is_empty() {
                values.push(EvalResult::Text(String::new()));
            } else if let Ok(n) = text.parse::<f64>() {
                values.push(EvalResult::Number(n));
            } else {
                values.push(EvalResult::Text(text));
            }
        }
    }
    Ok(())
}

/// Legacy helper for same-sheet ranges (used by named range resolution)
fn collect_all_values_from_range<L: CellLookup>(
    start_row: usize,
    start_col: usize,
    end_row: usize,
    end_col: usize,
    lookup: &L,
    values: &mut Vec<EvalResult>,
) {
    let _ = collect_all_values_from_range_sheet(
        &SheetRef::Current,
        start_row, start_col, end_row, end_col,
        lookup, values
    );
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn approx_eq_holds_at_large_magnitude() {
        // The old `(a-b).abs() < f64::EPSILON` check could never hold for large values
        // because rounding error exceeds ~2.2e-16. Relative tolerance fixes that.
        let a = 1_000_000_000.0_f64;
        // Rounding-level difference at large magnitude must compare equal — impossible
        // under the old `abs() < f64::EPSILON` (2.2e-16) check.
        assert!(approx_eq(a, a + 1e-4), "rounding-level diff at 1e9 should compare equal");
        assert!(approx_eq(0.1 + 0.2, 0.3), "0.1+0.2 should equal 0.3");
        assert!(approx_eq(0.0, 0.0));
        // Genuinely different values must still be unequal at every magnitude.
        assert!(!approx_eq(1.0, 1.0001), "small clearly-different values stay unequal");
        assert!(!approx_eq(a, a + 100.0), "large clearly-different values stay unequal");
        assert!(!approx_eq(1_000_000_000.0, 1_000_100_000.0));
    }

    #[test]
    fn matches_criteria_numeric_and_wildcards() {
        let num = |n: f64| Value::Number(n);
        let txt = |s: &str| Value::Text(s.to_string());
        let matches_criteria = |v: &Value, c: &Value| {
            Criterion::parse(&EvalResult::from_value(c)).matches(v)
        };

        // Numeric operators
        assert!(matches_criteria(&num(5.0), &txt(">=5")));
        assert!(matches_criteria(&num(5.0), &txt("=5")));
        assert!(!matches_criteria(&num(4.0), &txt(">5")));
        assert!(matches_criteria(&num(4.0), &txt("<>5")));

        // Wildcards: * (any run) and ? (single char), case-insensitive
        assert!(matches_criteria(&txt("Apple"), &txt("app*")));
        assert!(matches_criteria(&txt("banana"), &txt("*ana*")));
        assert!(matches_criteria(&txt("cat"), &txt("c?t")));
        assert!(!matches_criteria(&txt("cart"), &txt("c?t")));
        assert!(!matches_criteria(&txt("Apple"), &txt("*z*")));
        // <> with a wildcard = "not matching"
        assert!(matches_criteria(&txt("Apple"), &txt("<>*z*")));
        assert!(!matches_criteria(&txt("Apple"), &txt("<>app*")));
        // ~ escapes a wildcard to a literal
        assert!(matches_criteria(&txt("a*b"), &txt("a~*b")));
        assert!(!matches_criteria(&txt("axb"), &txt("a~*b")));
    }

    #[test]
    fn test_try_parse_date_string_iso() {
        // ISO format: YYYY-MM-DD
        let serial = try_parse_date_string("2023-11-07").unwrap();
        let (y, m, d) = serial_to_date(serial);
        assert_eq!((y, m, d), (2023, 11, 7));

        // ISO format with slashes
        let serial = try_parse_date_string("2024/08/29").unwrap();
        let (y, m, d) = serial_to_date(serial);
        assert_eq!((y, m, d), (2024, 8, 29));
    }

    #[test]
    fn test_try_parse_date_string_us() {
        // US format: MM/DD/YYYY
        let serial = try_parse_date_string("11/07/2023").unwrap();
        let (y, m, d) = serial_to_date(serial);
        assert_eq!((y, m, d), (2023, 11, 7));

        // US format with dashes
        let serial = try_parse_date_string("08-29-2024").unwrap();
        let (y, m, d) = serial_to_date(serial);
        assert_eq!((y, m, d), (2024, 8, 29));
    }

    #[test]
    fn test_try_parse_date_string_invalid() {
        assert!(try_parse_date_string("hello").is_none());
        assert!(try_parse_date_string("123").is_none());
        assert!(try_parse_date_string("").is_none());
        assert!(try_parse_date_string("13/01/2023").is_none()); // Invalid month for US format when year is last
    }

    #[test]
    fn test_parse_us_date_two_digit_year() {
        // Excel's window: 00-29 is 2000s, 30-99 is 1900s.
        assert_eq!(try_parse_date_string("10/8/26"), try_parse_date_string("10/08/2026"));
        assert_eq!(try_parse_date_string("1/1/00"), try_parse_date_string("01/01/2000"));
        assert_eq!(try_parse_date_string("12/31/29"), try_parse_date_string("12/31/2029"));
        assert_eq!(try_parse_date_string("1/1/30"), try_parse_date_string("01/01/1930"));
        assert_eq!(try_parse_date_string("8-29-24"), try_parse_date_string("08-29-2024"));
        // A three-digit year, or a lone number, is not a date.
        assert!(try_parse_date_string("1/1/202").is_none());
        assert!(try_parse_date_string("13/1/26").is_none());
        assert!(try_parse_date_string("1/1").is_none());
    }

    #[test]
    fn test_date_subtraction() {
        // Test that date subtraction gives correct day count
        let date1 = try_parse_date_string("2023-11-07").unwrap();
        let date2 = try_parse_date_string("2024-08-29").unwrap();
        let days = date2 - date1;
        assert_eq!(days as i32, 296); // 296 days between these dates
    }
}

/// What one argument supplies to a function that walks values: its typed
/// values, row-major, and whether they came from a reference or an array
/// (`bulk`). Excel treats the two kinds differently: inside a reference or an
/// array, text and blanks are skipped by XOR, MODE, LARGE and the like, while
/// a value written directly as an argument is coerced, or is an error.
pub(crate) struct ArgValues {
    pub values: Vec<Value>,
    pub rows: usize,
    pub cols: usize,
    pub bulk: bool,
}

pub(crate) fn arg_values<L: CellLookup>(arg: &BoundExpr, lookup: &L) -> Result<ArgValues, String> {
    fn rect<L: CellLookup>(
        lookup: &L, sheet: &SheetRef, r0: usize, c0: usize, r1: usize, c1: usize,
    ) -> Result<ArgValues, String> {
        if matches!(sheet, SheetRef::RefError { .. }) {
            return Err("#REF!".to_string());
        }
        let (r0, r1) = (r0.min(r1), r0.max(r1));
        let (c0, c1) = (c0.min(c1), c0.max(c1));
        let mut values = Vec::with_capacity((r1 - r0 + 1) * (c1 - c0 + 1));
        for r in r0..=r1 {
            for c in c0..=c1 {
                values.push(read_cell_value(lookup, sheet, r, c));
            }
        }
        Ok(ArgValues { values, rows: r1 - r0 + 1, cols: c1 - c0 + 1, bulk: true })
    }
    match arg {
        Expr::Range { sheet, start_row, start_col, end_row, end_col, .. } => {
            rect(lookup, sheet, *start_row, *start_col, *end_row, *end_col)
        }
        Expr::CellRef { sheet, row, col, .. } => rect(lookup, sheet, *row, *col, *row, *col),
        Expr::WholeRange { .. } => {
            let bounded = super::whole_range::bound_for_evaluation(arg, lookup);
            if matches!(bounded, Expr::WholeRange { .. }) {
                return Ok(ArgValues { values: Vec::new(), rows: 0, cols: 0, bulk: true });
            }
            arg_values(&bounded, lookup)
        }
        Expr::NamedRange(name) => match lookup.resolve_named_range(name) {
            Some(NamedRangeResolution::Range { start_row, start_col, end_row, end_col }) => {
                rect(lookup, &SheetRef::Current, start_row, start_col, end_row, end_col)
            }
            Some(NamedRangeResolution::Cell { row, col }) => rect(lookup, &SheetRef::Current, row, col, row, col),
            None => Err(format!("#NAME? '{}'", name)),
        },
        _ => match evaluate(arg, lookup) {
            EvalResult::Array(a) => {
                let mut values = Vec::with_capacity(a.rows() * a.cols());
                for r in 0..a.rows() {
                    for c in 0..a.cols() {
                        values.push(a.get(r, c).cloned().unwrap_or(Value::Empty));
                    }
                }
                Ok(ArgValues { values, rows: a.rows(), cols: a.cols(), bulk: true })
            }
            other => Ok(ArgValues { values: vec![other.to_value()], rows: 1, cols: 1, bulk: false }),
        },
    }
}
