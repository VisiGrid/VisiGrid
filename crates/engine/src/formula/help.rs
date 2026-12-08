//! Formula Context Analyzer
//!
//! This module provides the single source of truth for formula UI features.
//! All autocomplete, signature help, F4 cycling, and error highlighting
//! route through the `analyze()` function.
//!
//! See docs/gpui/formulas.md for the full specification.

use std::ops::Range;

// ============================================================================
// Core Types
// ============================================================================

/// Describes the editing context at a specific cursor position within a formula.
#[derive(Debug, Clone)]
pub struct FormulaContext {
    /// What kind of position the cursor is in
    pub mode: FormulaEditMode,

    /// Cursor position (char index from start of formula, including '=')
    pub cursor: usize,

    /// If inside a function's argument list, which function
    pub current_function: Option<&'static FunctionInfo>,

    /// If inside argument list, which argument (0-indexed)
    pub current_arg_index: Option<usize>,

    /// The token spanning the cursor position, if any
    pub token_at_cursor: Option<TokenSpan>,

    /// The primary span for operations (F4 cycles this, hover attaches here)
    pub primary_span: Option<Range<usize>>,

    /// What range autocomplete should replace when accepting a suggestion
    pub replace_range: Range<usize>,

    /// Nesting depth of parentheses at cursor
    pub paren_depth: usize,

    /// The identifier text at cursor (for autocomplete filtering)
    pub identifier_text: Option<String>,
}

/// The mode determines what UI behavior is appropriate
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum FormulaEditMode {
    /// Right after '=' with nothing typed
    Start,
    /// Typing a function name (or could be cell ref)
    Identifier,
    /// Inside a function's argument list (after '(' or ',')
    ArgList,
    /// Inside a string literal
    String,
    /// On a cell reference or range
    Reference,
    /// On an operator (+, -, *, /, &, <, >, =)
    Operator,
    /// On a number literal
    Number,
    /// After a complete expression (e.g., after closing paren)
    Complete,
}

/// A token with its position in the formula
#[derive(Debug, Clone)]
pub struct TokenSpan {
    pub token_type: TokenType,
    pub range: Range<usize>,  // Char indices
    pub text: String,
}

/// Token types for syntax highlighting and context detection
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum TokenType {
    Function,
    CellRef,
    Range,
    NamedRange,
    StructuredRef,
    Number,
    String,
    Boolean,
    Operator,
    Comparison,
    Paren,
    Comma,
    Colon,
    Error,
    // Structural tokens
    Whitespace,
    Bang,           // '!' for sheet references
    Percent,        // '%' suffix
    UnaryMinus,     // Leading minus (distinguished from subtraction)
}

// ============================================================================
// Function Metadata
// ============================================================================

/// Information about a formula function
#[derive(Debug, Clone)]
pub struct FunctionInfo {
    pub name: &'static str,
    pub signature: &'static str,
    pub description: &'static str,
    pub category: FunctionCategory,
    pub parameters: &'static [ParameterInfo],
}

/// Parameter information for signature help
#[derive(Debug, Clone)]
pub struct ParameterInfo {
    pub name: &'static str,
    pub description: &'static str,
    pub optional: bool,
    pub repeatable: bool,
}

/// Function categories
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum FunctionCategory {
    Math,
    Logical,
    Text,
    Lookup,
    DateTime,
    Statistical,
    Array,
    Conditional,
    Trigonometry,
    Financial,
}

// ============================================================================
// Function Database (every engine function; see the test below)
// ============================================================================

/// All supported functions with their metadata
pub static FUNCTIONS: &[FunctionInfo] = &[
    // Math (23)
    FunctionInfo {
        name: "SUM",
        signature: "SUM(number1, [number2], ...)",
        description: "Adds all the numbers in a range of cells.",
        category: FunctionCategory::Math,
        parameters: &[
            ParameterInfo { name: "number1", description: "The first number or range to add.", optional: false, repeatable: false },
            ParameterInfo { name: "number2", description: "Additional numbers or ranges to add.", optional: true, repeatable: true },
        ],
    },
    FunctionInfo {
        name: "AVERAGE",
        signature: "AVERAGE(number1, [number2], ...)",
        description: "Returns the average of the arguments.",
        category: FunctionCategory::Math,
        parameters: &[
            ParameterInfo { name: "number1", description: "The first number or range.", optional: false, repeatable: false },
            ParameterInfo { name: "number2", description: "Additional numbers or ranges.", optional: true, repeatable: true },
        ],
    },
    FunctionInfo {
        name: "MIN",
        signature: "MIN(number1, [number2], ...)",
        description: "Returns the smallest value in a set of values.",
        category: FunctionCategory::Math,
        parameters: &[
            ParameterInfo { name: "number1", description: "The first number or range.", optional: false, repeatable: false },
            ParameterInfo { name: "number2", description: "Additional numbers or ranges.", optional: true, repeatable: true },
        ],
    },
    FunctionInfo {
        name: "MAX",
        signature: "MAX(number1, [number2], ...)",
        description: "Returns the largest value in a set of values.",
        category: FunctionCategory::Math,
        parameters: &[
            ParameterInfo { name: "number1", description: "The first number or range.", optional: false, repeatable: false },
            ParameterInfo { name: "number2", description: "Additional numbers or ranges.", optional: true, repeatable: true },
        ],
    },
    FunctionInfo {
        name: "COUNT",
        signature: "COUNT(value1, [value2], ...)",
        description: "Counts the number of cells that contain numbers.",
        category: FunctionCategory::Math,
        parameters: &[
            ParameterInfo { name: "value1", description: "The first value or range.", optional: false, repeatable: false },
            ParameterInfo { name: "value2", description: "Additional values or ranges.", optional: true, repeatable: true },
        ],
    },
    FunctionInfo {
        name: "COUNTA",
        signature: "COUNTA(value1, [value2], ...)",
        description: "Counts the number of non-empty cells.",
        category: FunctionCategory::Math,
        parameters: &[
            ParameterInfo { name: "value1", description: "The first value or range.", optional: false, repeatable: false },
            ParameterInfo { name: "value2", description: "Additional values or ranges.", optional: true, repeatable: true },
        ],
    },
    FunctionInfo {
        name: "ABS",
        signature: "ABS(number)",
        description: "Returns the absolute value of a number.",
        category: FunctionCategory::Math,
        parameters: &[
            ParameterInfo { name: "number", description: "The number to get the absolute value of.", optional: false, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "MROUND",
        signature: "MROUND(number, multiple)",
        description: "Rounds to the nearest multiple, with halfway values rounded away from zero. Nonzero arguments must have the same sign.",
        category: FunctionCategory::Math,
        parameters: &[
            ParameterInfo { name: "number", description: "The number to round.", optional: false, repeatable: false },
            ParameterInfo { name: "multiple", description: "The multiple to round to; zero returns zero.", optional: false, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "ROUND",
        signature: "ROUND(number, num_digits)",
        description: "Rounds a number to a specified number of digits.",
        category: FunctionCategory::Math,
        parameters: &[
            ParameterInfo { name: "number", description: "The number to round.", optional: false, repeatable: false },
            ParameterInfo { name: "num_digits", description: "The number of digits to round to.", optional: false, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "INT",
        signature: "INT(number)",
        description: "Rounds a number down to the nearest integer.",
        category: FunctionCategory::Math,
        parameters: &[
            ParameterInfo { name: "number", description: "The number to round down.", optional: false, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "MOD",
        signature: "MOD(number, divisor)",
        description: "Returns the remainder after division.",
        category: FunctionCategory::Math,
        parameters: &[
            ParameterInfo { name: "number", description: "The number to divide.", optional: false, repeatable: false },
            ParameterInfo { name: "divisor", description: "The number to divide by.", optional: false, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "POWER",
        signature: "POWER(number, power)",
        description: "Returns the result of a number raised to a power.",
        category: FunctionCategory::Math,
        parameters: &[
            ParameterInfo { name: "number", description: "The base number.", optional: false, repeatable: false },
            ParameterInfo { name: "power", description: "The exponent.", optional: false, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "SQRT",
        signature: "SQRT(number)",
        description: "Returns the square root of a number.",
        category: FunctionCategory::Math,
        parameters: &[
            ParameterInfo { name: "number", description: "The number to get the square root of.", optional: false, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "CEILING",
        signature: "CEILING(number, significance)",
        description: "Rounds a number up to the nearest multiple of significance.",
        category: FunctionCategory::Math,
        parameters: &[
            ParameterInfo { name: "number", description: "The number to round.", optional: false, repeatable: false },
            ParameterInfo { name: "significance", description: "The multiple to round to.", optional: false, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "FLOOR",
        signature: "FLOOR(number, significance)",
        description: "Rounds a number down to the nearest multiple of significance.",
        category: FunctionCategory::Math,
        parameters: &[
            ParameterInfo { name: "number", description: "The number to round.", optional: false, repeatable: false },
            ParameterInfo { name: "significance", description: "The multiple to round to.", optional: false, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "PRODUCT",
        signature: "PRODUCT(number1, [number2], ...)",
        description: "Multiplies all the numbers given as arguments.",
        category: FunctionCategory::Math,
        parameters: &[
            ParameterInfo { name: "number1", description: "The first number.", optional: false, repeatable: false },
            ParameterInfo { name: "number2", description: "Additional numbers.", optional: true, repeatable: true },
        ],
    },
    FunctionInfo {
        name: "MEDIAN",
        signature: "MEDIAN(number1, [number2], ...)",
        description: "Returns the median of the given numbers.",
        category: FunctionCategory::Math,
        parameters: &[
            ParameterInfo { name: "number1", description: "The first number or range.", optional: false, repeatable: false },
            ParameterInfo { name: "number2", description: "Additional numbers or ranges.", optional: true, repeatable: true },
        ],
    },
    FunctionInfo {
        name: "LOG",
        signature: "LOG(number, [base])",
        description: "Returns the logarithm of a number to a specified base.",
        category: FunctionCategory::Math,
        parameters: &[
            ParameterInfo { name: "number", description: "The positive number.", optional: false, repeatable: false },
            ParameterInfo { name: "base", description: "The base (default 10).", optional: true, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "LOG10",
        signature: "LOG10(number)",
        description: "Returns the base-10 logarithm of a number.",
        category: FunctionCategory::Math,
        parameters: &[
            ParameterInfo { name: "number", description: "The positive number.", optional: false, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "LN",
        signature: "LN(number)",
        description: "Returns the natural logarithm of a number.",
        category: FunctionCategory::Math,
        parameters: &[
            ParameterInfo { name: "number", description: "The positive number.", optional: false, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "EXP",
        signature: "EXP(number)",
        description: "Returns e raised to the power of a number.",
        category: FunctionCategory::Math,
        parameters: &[
            ParameterInfo { name: "number", description: "The exponent.", optional: false, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "RAND",
        signature: "RAND()",
        description: "Returns a random number between 0 and 1.",
        category: FunctionCategory::Math,
        parameters: &[],
    },
    FunctionInfo {
        name: "RANDBETWEEN",
        signature: "RANDBETWEEN(bottom, top)",
        description: "Returns a random integer between two numbers.",
        category: FunctionCategory::Math,
        parameters: &[
            ParameterInfo { name: "bottom", description: "The smallest integer.", optional: false, repeatable: false },
            ParameterInfo { name: "top", description: "The largest integer.", optional: false, repeatable: false },
        ],
    },

    // Logical (12)
    FunctionInfo {
        name: "IF",
        signature: "IF(logical_test, value_if_true, [value_if_false])",
        description: "Returns one value if a condition is true and another if false.",
        category: FunctionCategory::Logical,
        parameters: &[
            ParameterInfo { name: "logical_test", description: "The condition to test.", optional: false, repeatable: false },
            ParameterInfo { name: "value_if_true", description: "The value if true.", optional: false, repeatable: false },
            ParameterInfo { name: "value_if_false", description: "The value if false.", optional: true, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "AND",
        signature: "AND(logical1, [logical2], ...)",
        description: "Returns TRUE if all arguments are TRUE.",
        category: FunctionCategory::Logical,
        parameters: &[
            ParameterInfo { name: "logical1", description: "The first condition.", optional: false, repeatable: false },
            ParameterInfo { name: "logical2", description: "Additional conditions.", optional: true, repeatable: true },
        ],
    },
    FunctionInfo {
        name: "OR",
        signature: "OR(logical1, [logical2], ...)",
        description: "Returns TRUE if any argument is TRUE.",
        category: FunctionCategory::Logical,
        parameters: &[
            ParameterInfo { name: "logical1", description: "The first condition.", optional: false, repeatable: false },
            ParameterInfo { name: "logical2", description: "Additional conditions.", optional: true, repeatable: true },
        ],
    },
    FunctionInfo {
        name: "NOT",
        signature: "NOT(logical)",
        description: "Reverses the logic of its argument.",
        category: FunctionCategory::Logical,
        parameters: &[
            ParameterInfo { name: "logical", description: "The value to reverse.", optional: false, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "IFERROR",
        signature: "IFERROR(value, value_if_error)",
        description: "Returns a value if an expression results in an error.",
        category: FunctionCategory::Logical,
        parameters: &[
            ParameterInfo { name: "value", description: "The value to check for error.", optional: false, repeatable: false },
            ParameterInfo { name: "value_if_error", description: "The value to return if error.", optional: false, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "ISBLANK",
        signature: "ISBLANK(value)",
        description: "Returns TRUE if the value is blank.",
        category: FunctionCategory::Logical,
        parameters: &[
            ParameterInfo { name: "value", description: "The value to check.", optional: false, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "ISNUMBER",
        signature: "ISNUMBER(value)",
        description: "Returns TRUE if the value is a number.",
        category: FunctionCategory::Logical,
        parameters: &[
            ParameterInfo { name: "value", description: "The value to check.", optional: false, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "ISTEXT",
        signature: "ISTEXT(value)",
        description: "Returns TRUE if the value is text.",
        category: FunctionCategory::Logical,
        parameters: &[
            ParameterInfo { name: "value", description: "The value to check.", optional: false, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "ISERROR",
        signature: "ISERROR(value)",
        description: "Returns TRUE if the value is an error.",
        category: FunctionCategory::Logical,
        parameters: &[
            ParameterInfo { name: "value", description: "The value to check.", optional: false, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "ISNA",
        signature: "ISNA(value)",
        description: "Returns TRUE if the value is the #N/A error.",
        category: FunctionCategory::Logical,
        parameters: &[
            ParameterInfo { name: "value", description: "The value to check.", optional: false, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "IFS",
        signature: "IFS(logical_test1, value_if_true1, [logical_test2, value_if_true2], ...)",
        description: "Checks multiple conditions and returns the first true result.",
        category: FunctionCategory::Logical,
        parameters: &[
            ParameterInfo { name: "logical_test1", description: "First condition.", optional: false, repeatable: false },
            ParameterInfo { name: "value_if_true1", description: "Value if first condition is true.", optional: false, repeatable: false },
            ParameterInfo { name: "logical_test2", description: "Additional conditions.", optional: true, repeatable: true },
        ],
    },
    FunctionInfo {
        name: "SWITCH",
        signature: "SWITCH(expression, value1, result1, [value2, result2], ..., [default])",
        description: "Evaluates an expression against a list of values.",
        category: FunctionCategory::Logical,
        parameters: &[
            ParameterInfo { name: "expression", description: "The value to match.", optional: false, repeatable: false },
            ParameterInfo { name: "value1", description: "First value to match against.", optional: false, repeatable: false },
            ParameterInfo { name: "result1", description: "Result if first value matches.", optional: false, repeatable: false },
            ParameterInfo { name: "default", description: "Default value if no match.", optional: true, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "CHOOSE",
        signature: "CHOOSE(index_num, value1, [value2], ...)",
        description: "Chooses a value from a list based on an index number.",
        category: FunctionCategory::Logical,
        parameters: &[
            ParameterInfo { name: "index_num", description: "The index (1-based).", optional: false, repeatable: false },
            ParameterInfo { name: "value1", description: "The first value.", optional: false, repeatable: false },
            ParameterInfo { name: "value2", description: "Additional values.", optional: true, repeatable: true },
        ],
    },

    // Text (14)
    FunctionInfo {
        name: "CONCATENATE",
        signature: "CONCATENATE(text1, [text2], ...)",
        description: "Joins several text strings into one string.",
        category: FunctionCategory::Text,
        parameters: &[
            ParameterInfo { name: "text1", description: "The first text.", optional: false, repeatable: false },
            ParameterInfo { name: "text2", description: "Additional text.", optional: true, repeatable: true },
        ],
    },
    FunctionInfo {
        name: "CONCAT",
        signature: "CONCAT(text1, [text2], ...)",
        description: "Joins text strings (modern version of CONCATENATE).",
        category: FunctionCategory::Text,
        parameters: &[
            ParameterInfo { name: "text1", description: "The first text or range.", optional: false, repeatable: false },
            ParameterInfo { name: "text2", description: "Additional text or ranges.", optional: true, repeatable: true },
        ],
    },
    FunctionInfo {
        name: "LEFT",
        signature: "LEFT(text, [num_chars])",
        description: "Returns the leftmost characters from a text string.",
        category: FunctionCategory::Text,
        parameters: &[
            ParameterInfo { name: "text", description: "The text string.", optional: false, repeatable: false },
            ParameterInfo { name: "num_chars", description: "Number of characters (default 1).", optional: true, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "RIGHT",
        signature: "RIGHT(text, [num_chars])",
        description: "Returns the rightmost characters from a text string.",
        category: FunctionCategory::Text,
        parameters: &[
            ParameterInfo { name: "text", description: "The text string.", optional: false, repeatable: false },
            ParameterInfo { name: "num_chars", description: "Number of characters (default 1).", optional: true, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "MID",
        signature: "MID(text, start_num, num_chars)",
        description: "Returns characters from the middle of a text string.",
        category: FunctionCategory::Text,
        parameters: &[
            ParameterInfo { name: "text", description: "The text string.", optional: false, repeatable: false },
            ParameterInfo { name: "start_num", description: "The starting position (1-based).", optional: false, repeatable: false },
            ParameterInfo { name: "num_chars", description: "Number of characters.", optional: false, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "LEN",
        signature: "LEN(text)",
        description: "Returns the number of characters in a text string.",
        category: FunctionCategory::Text,
        parameters: &[
            ParameterInfo { name: "text", description: "The text string.", optional: false, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "UPPER",
        signature: "UPPER(text)",
        description: "Converts text to uppercase.",
        category: FunctionCategory::Text,
        parameters: &[
            ParameterInfo { name: "text", description: "The text to convert.", optional: false, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "LOWER",
        signature: "LOWER(text)",
        description: "Converts text to lowercase.",
        category: FunctionCategory::Text,
        parameters: &[
            ParameterInfo { name: "text", description: "The text to convert.", optional: false, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "TRIM",
        signature: "TRIM(text)",
        description: "Removes extra spaces from text.",
        category: FunctionCategory::Text,
        parameters: &[
            ParameterInfo { name: "text", description: "The text to trim.", optional: false, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "TEXT",
        signature: "TEXT(value, format_text)",
        description: "Formats a number as text with a specified format.",
        category: FunctionCategory::Text,
        parameters: &[
            ParameterInfo { name: "value", description: "The number to format.", optional: false, repeatable: false },
            ParameterInfo { name: "format_text", description: "The format code.", optional: false, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "VALUE",
        signature: "VALUE(text)",
        description: "Converts a text string to a number.",
        category: FunctionCategory::Text,
        parameters: &[
            ParameterInfo { name: "text", description: "The text to convert.", optional: false, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "FIND",
        signature: "FIND(find_text, within_text, [start_num])",
        description: "Finds one text string within another (case-sensitive).",
        category: FunctionCategory::Text,
        parameters: &[
            ParameterInfo { name: "find_text", description: "The text to find.", optional: false, repeatable: false },
            ParameterInfo { name: "within_text", description: "The text to search in.", optional: false, repeatable: false },
            ParameterInfo { name: "start_num", description: "Starting position (default 1).", optional: true, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "SUBSTITUTE",
        signature: "SUBSTITUTE(text, old_text, new_text, [instance_num])",
        description: "Replaces old text with new text in a string.",
        category: FunctionCategory::Text,
        parameters: &[
            ParameterInfo { name: "text", description: "The text to modify.", optional: false, repeatable: false },
            ParameterInfo { name: "old_text", description: "The text to replace.", optional: false, repeatable: false },
            ParameterInfo { name: "new_text", description: "The replacement text.", optional: false, repeatable: false },
            ParameterInfo { name: "instance_num", description: "Which occurrence to replace.", optional: true, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "REGEXTEST",
        signature: "REGEXTEST(text, pattern, [case_sensitivity])",
        description: "Returns TRUE if the text matches a regular expression.",
        category: FunctionCategory::Text,
        parameters: &[
            ParameterInfo { name: "text", description: "The text to test.", optional: false, repeatable: false },
            ParameterInfo { name: "pattern", description: "The regular expression.", optional: false, repeatable: false },
            ParameterInfo { name: "case_sensitivity", description: "0 (default) case sensitive, 1 case insensitive.", optional: true, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "REGEXMATCH",
        signature: "REGEXMATCH(text, pattern, [case_sensitivity])",
        description: "Google Sheets name for REGEXTEST: TRUE if the text matches a regular expression.",
        category: FunctionCategory::Text,
        parameters: &[
            ParameterInfo { name: "text", description: "The text to test.", optional: false, repeatable: false },
            ParameterInfo { name: "pattern", description: "The regular expression.", optional: false, repeatable: false },
            ParameterInfo { name: "case_sensitivity", description: "0 (default) case sensitive, 1 case insensitive.", optional: true, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "REGEXEXTRACT",
        signature: "REGEXEXTRACT(text, pattern, [return_mode], [case_sensitivity])",
        description: "Extracts text that matches a regular expression.",
        category: FunctionCategory::Text,
        parameters: &[
            ParameterInfo { name: "text", description: "The text to search.", optional: false, repeatable: false },
            ParameterInfo { name: "pattern", description: "The regular expression.", optional: false, repeatable: false },
            ParameterInfo { name: "return_mode", description: "0 (default) first match, 1 all matches, 2 capture groups.", optional: true, repeatable: false },
            ParameterInfo { name: "case_sensitivity", description: "0 (default) case sensitive, 1 case insensitive.", optional: true, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "REGEXREPLACE",
        signature: "REGEXREPLACE(text, pattern, replacement, [occurrence], [case_sensitivity])",
        description: "Replaces text that matches a regular expression. $1 in the replacement is the first group.",
        category: FunctionCategory::Text,
        parameters: &[
            ParameterInfo { name: "text", description: "The text to modify.", optional: false, repeatable: false },
            ParameterInfo { name: "pattern", description: "The regular expression.", optional: false, repeatable: false },
            ParameterInfo { name: "replacement", description: "The replacement text; $1, $2 refer to capture groups.", optional: false, repeatable: false },
            ParameterInfo { name: "occurrence", description: "0 (default) replaces all; n the nth match; -n the nth from the end.", optional: true, repeatable: false },
            ParameterInfo { name: "case_sensitivity", description: "0 (default) case sensitive, 1 case insensitive.", optional: true, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "REPT",
        signature: "REPT(text, number_times)",
        description: "Repeats text a given number of times.",
        category: FunctionCategory::Text,
        parameters: &[
            ParameterInfo { name: "text", description: "The text to repeat.", optional: false, repeatable: false },
            ParameterInfo { name: "number_times", description: "Number of repetitions.", optional: false, repeatable: false },
        ],
    },

    // Conditional (3)
    FunctionInfo {
        name: "SUMIF",
        signature: "SUMIF(range, criteria, [sum_range])",
        description: "Sums cells that meet a criteria.",
        category: FunctionCategory::Conditional,
        parameters: &[
            ParameterInfo { name: "range", description: "The range to evaluate.", optional: false, repeatable: false },
            ParameterInfo { name: "criteria", description: "The criteria to match.", optional: false, repeatable: false },
            ParameterInfo { name: "sum_range", description: "The cells to sum.", optional: true, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "COUNTIF",
        signature: "COUNTIF(range, criteria)",
        description: "Counts cells that meet a criteria.",
        category: FunctionCategory::Conditional,
        parameters: &[
            ParameterInfo { name: "range", description: "The range to evaluate.", optional: false, repeatable: false },
            ParameterInfo { name: "criteria", description: "The criteria to match.", optional: false, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "COUNTBLANK",
        signature: "COUNTBLANK(range)",
        description: "Counts the number of blank cells in a range.",
        category: FunctionCategory::Conditional,
        parameters: &[
            ParameterInfo { name: "range", description: "The range to count.", optional: false, repeatable: false },
        ],
    },

    // Lookup (8)
    FunctionInfo {
        name: "VLOOKUP",
        signature: "VLOOKUP(lookup_value, table_array, col_index_num, [range_lookup])",
        description: "Looks for a value in the leftmost column and returns a value in the same row.",
        category: FunctionCategory::Lookup,
        parameters: &[
            ParameterInfo { name: "lookup_value", description: "The value to search for.", optional: false, repeatable: false },
            ParameterInfo { name: "table_array", description: "The range containing the data.", optional: false, repeatable: false },
            ParameterInfo { name: "col_index_num", description: "The column number to return (1-indexed).", optional: false, repeatable: false },
            ParameterInfo { name: "range_lookup", description: "TRUE for approximate, FALSE for exact.", optional: true, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "HLOOKUP",
        signature: "HLOOKUP(lookup_value, table_array, row_index_num, [range_lookup])",
        description: "Looks for a value in the top row and returns a value in the same column.",
        category: FunctionCategory::Lookup,
        parameters: &[
            ParameterInfo { name: "lookup_value", description: "The value to search for.", optional: false, repeatable: false },
            ParameterInfo { name: "table_array", description: "The range containing the data.", optional: false, repeatable: false },
            ParameterInfo { name: "row_index_num", description: "The row number to return (1-indexed).", optional: false, repeatable: false },
            ParameterInfo { name: "range_lookup", description: "TRUE for approximate, FALSE for exact.", optional: true, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "INDEX",
        signature: "INDEX(array, row_num, [column_num])",
        description: "Returns the value at a given position in a range.",
        category: FunctionCategory::Lookup,
        parameters: &[
            ParameterInfo { name: "array", description: "The range of cells.", optional: false, repeatable: false },
            ParameterInfo { name: "row_num", description: "The row number.", optional: false, repeatable: false },
            ParameterInfo { name: "column_num", description: "The column number.", optional: true, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "MATCH",
        signature: "MATCH(lookup_value, lookup_array, [match_type])",
        description: "Returns the position of a value in a range.",
        category: FunctionCategory::Lookup,
        parameters: &[
            ParameterInfo { name: "lookup_value", description: "The value to find.", optional: false, repeatable: false },
            ParameterInfo { name: "lookup_array", description: "The range to search.", optional: false, repeatable: false },
            ParameterInfo { name: "match_type", description: "1 (less than), 0 (exact), -1 (greater than).", optional: true, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "OFFSET",
        signature: "OFFSET(reference, rows, cols, [height], [width])",
        description: "Returns a range shifted from a starting reference, optionally resized.",
        category: FunctionCategory::Lookup,
        parameters: &[
            ParameterInfo { name: "reference", description: "The starting cell or range.", optional: false, repeatable: false },
            ParameterInfo { name: "rows", description: "Number of rows to offset (may be negative).", optional: false, repeatable: false },
            ParameterInfo { name: "cols", description: "Number of columns to offset (may be negative).", optional: false, repeatable: false },
            ParameterInfo { name: "height", description: "Height of the returned range. Defaults to the reference height.", optional: true, repeatable: false },
            ParameterInfo { name: "width", description: "Width of the returned range. Defaults to the reference width.", optional: true, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "INDIRECT",
        signature: "INDIRECT(ref_text, [a1])",
        description: "Returns the reference specified by a text string (A1 style, current sheet).",
        category: FunctionCategory::Lookup,
        parameters: &[
            ParameterInfo { name: "ref_text", description: "A cell reference as text, e.g. \"A1\" or \"B2:C3\".", optional: false, repeatable: false },
            ParameterInfo { name: "a1", description: "Reference style (A1 assumed; reserved).", optional: true, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "ROW",
        signature: "ROW([reference])",
        description: "Returns the row number of a reference.",
        category: FunctionCategory::Lookup,
        parameters: &[
            ParameterInfo { name: "reference", description: "The cell reference.", optional: true, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "COLUMN",
        signature: "COLUMN([reference])",
        description: "Returns the column number of a reference.",
        category: FunctionCategory::Lookup,
        parameters: &[
            ParameterInfo { name: "reference", description: "The cell reference.", optional: true, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "ROWS",
        signature: "ROWS(array)",
        description: "Returns the number of rows in a reference.",
        category: FunctionCategory::Lookup,
        parameters: &[
            ParameterInfo { name: "array", description: "The range.", optional: false, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "COLUMNS",
        signature: "COLUMNS(array)",
        description: "Returns the number of columns in a reference.",
        category: FunctionCategory::Lookup,
        parameters: &[
            ParameterInfo { name: "array", description: "The range.", optional: false, repeatable: false },
        ],
    },

    // Date/Time (13)
    FunctionInfo {
        name: "TODAY",
        signature: "TODAY()",
        description: "Returns the current date.",
        category: FunctionCategory::DateTime,
        parameters: &[],
    },
    FunctionInfo {
        name: "NOW",
        signature: "NOW()",
        description: "Returns the current date and time.",
        category: FunctionCategory::DateTime,
        parameters: &[],
    },
    FunctionInfo {
        name: "DATE",
        signature: "DATE(year, month, day)",
        description: "Creates a date from year, month, and day.",
        category: FunctionCategory::DateTime,
        parameters: &[
            ParameterInfo { name: "year", description: "The year.", optional: false, repeatable: false },
            ParameterInfo { name: "month", description: "The month (1-12).", optional: false, repeatable: false },
            ParameterInfo { name: "day", description: "The day (1-31).", optional: false, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "DATEVALUE",
        signature: "DATEVALUE(date_text)",
        description: "Converts a date in text form to a serial number.",
        category: FunctionCategory::DateTime,
        parameters: &[
            ParameterInfo { name: "date_text", description: "A date as text, e.g. \"2026-01-15\".", optional: false, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "YEAR",
        signature: "YEAR(serial_number)",
        description: "Returns the year from a date.",
        category: FunctionCategory::DateTime,
        parameters: &[
            ParameterInfo { name: "serial_number", description: "The date.", optional: false, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "MONTH",
        signature: "MONTH(serial_number)",
        description: "Returns the month from a date.",
        category: FunctionCategory::DateTime,
        parameters: &[
            ParameterInfo { name: "serial_number", description: "The date.", optional: false, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "DAY",
        signature: "DAY(serial_number)",
        description: "Returns the day from a date.",
        category: FunctionCategory::DateTime,
        parameters: &[
            ParameterInfo { name: "serial_number", description: "The date.", optional: false, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "WEEKDAY",
        signature: "WEEKDAY(serial_number, [return_type])",
        description: "Returns the day of the week from a date.",
        category: FunctionCategory::DateTime,
        parameters: &[
            ParameterInfo { name: "serial_number", description: "The date.", optional: false, repeatable: false },
            ParameterInfo { name: "return_type", description: "1=Sun-Sat, 2=Mon-Sun, 3=0-6.", optional: true, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "DATEDIF",
        signature: "DATEDIF(start_date, end_date, unit)",
        description: "Calculates the difference between two dates.",
        category: FunctionCategory::DateTime,
        parameters: &[
            ParameterInfo { name: "start_date", description: "The start date.", optional: false, repeatable: false },
            ParameterInfo { name: "end_date", description: "The end date.", optional: false, repeatable: false },
            ParameterInfo { name: "unit", description: "Y, M, D, YM, YD, or MD.", optional: false, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "EDATE",
        signature: "EDATE(start_date, months)",
        description: "Returns a date a specified number of months away.",
        category: FunctionCategory::DateTime,
        parameters: &[
            ParameterInfo { name: "start_date", description: "The start date.", optional: false, repeatable: false },
            ParameterInfo { name: "months", description: "Number of months to add.", optional: false, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "EOMONTH",
        signature: "EOMONTH(start_date, months)",
        description: "Returns the last day of a month a specified number of months away.",
        category: FunctionCategory::DateTime,
        parameters: &[
            ParameterInfo { name: "start_date", description: "The start date.", optional: false, repeatable: false },
            ParameterInfo { name: "months", description: "Number of months to add.", optional: false, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "HOUR",
        signature: "HOUR(serial_number)",
        description: "Returns the hour from a time value.",
        category: FunctionCategory::DateTime,
        parameters: &[
            ParameterInfo { name: "serial_number", description: "The time.", optional: false, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "MINUTE",
        signature: "MINUTE(serial_number)",
        description: "Returns the minute from a time value.",
        category: FunctionCategory::DateTime,
        parameters: &[
            ParameterInfo { name: "serial_number", description: "The time.", optional: false, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "SECOND",
        signature: "SECOND(serial_number)",
        description: "Returns the second from a time value.",
        category: FunctionCategory::DateTime,
        parameters: &[
            ParameterInfo { name: "serial_number", description: "The time.", optional: false, repeatable: false },
        ],
    },

    // Trigonometry (10)
    FunctionInfo {
        name: "PI",
        signature: "PI()",
        description: "Returns the value of pi (3.14159...).",
        category: FunctionCategory::Trigonometry,
        parameters: &[],
    },
    FunctionInfo {
        name: "SIN",
        signature: "SIN(number)",
        description: "Returns the sine of an angle (in radians).",
        category: FunctionCategory::Trigonometry,
        parameters: &[
            ParameterInfo { name: "number", description: "The angle in radians.", optional: false, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "COS",
        signature: "COS(number)",
        description: "Returns the cosine of an angle (in radians).",
        category: FunctionCategory::Trigonometry,
        parameters: &[
            ParameterInfo { name: "number", description: "The angle in radians.", optional: false, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "TAN",
        signature: "TAN(number)",
        description: "Returns the tangent of an angle (in radians).",
        category: FunctionCategory::Trigonometry,
        parameters: &[
            ParameterInfo { name: "number", description: "The angle in radians.", optional: false, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "ASIN",
        signature: "ASIN(number)",
        description: "Returns the arcsine of a number (in radians).",
        category: FunctionCategory::Trigonometry,
        parameters: &[
            ParameterInfo { name: "number", description: "The sine value (-1 to 1).", optional: false, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "ACOS",
        signature: "ACOS(number)",
        description: "Returns the arccosine of a number (in radians).",
        category: FunctionCategory::Trigonometry,
        parameters: &[
            ParameterInfo { name: "number", description: "The cosine value (-1 to 1).", optional: false, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "ATAN",
        signature: "ATAN(number)",
        description: "Returns the arctangent of a number (in radians).",
        category: FunctionCategory::Trigonometry,
        parameters: &[
            ParameterInfo { name: "number", description: "The tangent value.", optional: false, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "ATAN2",
        signature: "ATAN2(x_num, y_num)",
        description: "Returns the arctangent from x and y coordinates.",
        category: FunctionCategory::Trigonometry,
        parameters: &[
            ParameterInfo { name: "x_num", description: "The x coordinate.", optional: false, repeatable: false },
            ParameterInfo { name: "y_num", description: "The y coordinate.", optional: false, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "DEGREES",
        signature: "DEGREES(angle)",
        description: "Converts radians to degrees.",
        category: FunctionCategory::Trigonometry,
        parameters: &[
            ParameterInfo { name: "angle", description: "The angle in radians.", optional: false, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "RADIANS",
        signature: "RADIANS(angle)",
        description: "Converts degrees to radians.",
        category: FunctionCategory::Trigonometry,
        parameters: &[
            ParameterInfo { name: "angle", description: "The angle in degrees.", optional: false, repeatable: false },
        ],
    },

    // Statistical (8)
    FunctionInfo {
        name: "STDEV",
        signature: "STDEV(number1, [number2], ...)",
        description: "Estimates standard deviation based on a sample.",
        category: FunctionCategory::Statistical,
        parameters: &[
            ParameterInfo { name: "number1", description: "The first number or range.", optional: false, repeatable: false },
            ParameterInfo { name: "number2", description: "Additional numbers or ranges.", optional: true, repeatable: true },
        ],
    },
    FunctionInfo {
        name: "STDEV.S",
        signature: "STDEV.S(number1, [number2], ...)",
        description: "Estimates standard deviation based on a sample.",
        category: FunctionCategory::Statistical,
        parameters: &[
            ParameterInfo { name: "number1", description: "The first number or range.", optional: false, repeatable: false },
            ParameterInfo { name: "number2", description: "Additional numbers or ranges.", optional: true, repeatable: true },
        ],
    },
    FunctionInfo {
        name: "STDEV.P",
        signature: "STDEV.P(number1, [number2], ...)",
        description: "Calculates standard deviation based on an entire population.",
        category: FunctionCategory::Statistical,
        parameters: &[
            ParameterInfo { name: "number1", description: "The first number or range.", optional: false, repeatable: false },
            ParameterInfo { name: "number2", description: "Additional numbers or ranges.", optional: true, repeatable: true },
        ],
    },
    FunctionInfo {
        name: "STDEVP",
        signature: "STDEVP(number1, [number2], ...)",
        description: "Calculates standard deviation based on an entire population.",
        category: FunctionCategory::Statistical,
        parameters: &[
            ParameterInfo { name: "number1", description: "The first number or range.", optional: false, repeatable: false },
            ParameterInfo { name: "number2", description: "Additional numbers or ranges.", optional: true, repeatable: true },
        ],
    },
    FunctionInfo {
        name: "VAR",
        signature: "VAR(number1, [number2], ...)",
        description: "Estimates variance based on a sample.",
        category: FunctionCategory::Statistical,
        parameters: &[
            ParameterInfo { name: "number1", description: "The first number or range.", optional: false, repeatable: false },
            ParameterInfo { name: "number2", description: "Additional numbers or ranges.", optional: true, repeatable: true },
        ],
    },
    FunctionInfo {
        name: "VAR.S",
        signature: "VAR.S(number1, [number2], ...)",
        description: "Estimates variance based on a sample.",
        category: FunctionCategory::Statistical,
        parameters: &[
            ParameterInfo { name: "number1", description: "The first number or range.", optional: false, repeatable: false },
            ParameterInfo { name: "number2", description: "Additional numbers or ranges.", optional: true, repeatable: true },
        ],
    },
    FunctionInfo {
        name: "VAR.P",
        signature: "VAR.P(number1, [number2], ...)",
        description: "Calculates variance based on an entire population.",
        category: FunctionCategory::Statistical,
        parameters: &[
            ParameterInfo { name: "number1", description: "The first number or range.", optional: false, repeatable: false },
            ParameterInfo { name: "number2", description: "Additional numbers or ranges.", optional: true, repeatable: true },
        ],
    },
    FunctionInfo {
        name: "VARP",
        signature: "VARP(number1, [number2], ...)",
        description: "Calculates variance based on an entire population.",
        category: FunctionCategory::Statistical,
        parameters: &[
            ParameterInfo { name: "number1", description: "The first number or range.", optional: false, repeatable: false },
            ParameterInfo { name: "number2", description: "Additional numbers or ranges.", optional: true, repeatable: true },
        ],
    },

    // Array (5)
    FunctionInfo {
        name: "SEQUENCE",
        signature: "SEQUENCE(rows, [columns], [start], [step])",
        description: "Generates a sequence of numbers.",
        category: FunctionCategory::Array,
        parameters: &[
            ParameterInfo { name: "rows", description: "Number of rows.", optional: false, repeatable: false },
            ParameterInfo { name: "columns", description: "Number of columns (default 1).", optional: true, repeatable: false },
            ParameterInfo { name: "start", description: "Starting value (default 1).", optional: true, repeatable: false },
            ParameterInfo { name: "step", description: "Step value (default 1).", optional: true, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "TRANSPOSE",
        signature: "TRANSPOSE(array)",
        description: "Transposes the rows and columns of an array.",
        category: FunctionCategory::Array,
        parameters: &[
            ParameterInfo { name: "array", description: "The array to transpose.", optional: false, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "SORT",
        signature: "SORT(array, [sort_index], [sort_order], [by_col])",
        description: "Sorts the contents of a range or array.",
        category: FunctionCategory::Array,
        parameters: &[
            ParameterInfo { name: "array", description: "The range to sort.", optional: false, repeatable: false },
            ParameterInfo { name: "sort_index", description: "Column/row to sort by.", optional: true, repeatable: false },
            ParameterInfo { name: "sort_order", description: "1=ascending, -1=descending.", optional: true, repeatable: false },
            ParameterInfo { name: "by_col", description: "TRUE to sort by column.", optional: true, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "UNIQUE",
        signature: "UNIQUE(array, [by_col], [exactly_once])",
        description: "Returns the unique values from a range.",
        category: FunctionCategory::Array,
        parameters: &[
            ParameterInfo { name: "array", description: "The range.", optional: false, repeatable: false },
            ParameterInfo { name: "by_col", description: "TRUE to compare columns.", optional: true, repeatable: false },
            ParameterInfo { name: "exactly_once", description: "TRUE for values that appear only once.", optional: true, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "FILTER",
        signature: "FILTER(array, include, [if_empty])",
        description: "Filters a range based on criteria.",
        category: FunctionCategory::Array,
        parameters: &[
            ParameterInfo { name: "array", description: "The range to filter.", optional: false, repeatable: false },
            ParameterInfo { name: "include", description: "Boolean array of same height/width.", optional: false, repeatable: false },
            ParameterInfo { name: "if_empty", description: "Value if no results.", optional: true, repeatable: false },
        ],
    },
    // Math — from the engine's list (5)
    FunctionInfo {
        name: "ROUNDDOWN",
        signature: "ROUNDDOWN(number, num_digits)",
        description: "Round a number down, towards zero, to a given number of digits — whatever the next digit is.",
        category: FunctionCategory::Math,
        parameters: &[
            ParameterInfo { name: "number", description: "The number to round.", optional: false, repeatable: false },
            ParameterInfo { name: "num_digits", description: "Decimal places to keep. 0 rounds to a whole number; negative values round to tens, hundreds and so on.", optional: false, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "ROUNDUP",
        signature: "ROUNDUP(number, num_digits)",
        description: "Round a number up, away from zero, to a given number of digits — whatever the next digit is.",
        category: FunctionCategory::Math,
        parameters: &[
            ParameterInfo { name: "number", description: "The number to round.", optional: false, repeatable: false },
            ParameterInfo { name: "num_digits", description: "Decimal places to keep. 0 rounds to a whole number; negative values round to tens, hundreds and so on.", optional: false, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "SUMIFS",
        signature: "SUMIFS(sum_range, criteria_range1, criteria1, [criteria_range2, criteria2], ...)",
        description: "Add up the numbers in a range that meet one or more conditions.",
        category: FunctionCategory::Math,
        parameters: &[
            ParameterInfo { name: "sum_range", description: "The cells to add up.", optional: false, repeatable: false },
            ParameterInfo { name: "criteria_range1", description: "The range tested against the first condition.", optional: false, repeatable: false },
            ParameterInfo { name: "criteria1", description: "The condition to apply, such as \"x\", 100, or \">=100\".", optional: false, repeatable: false },
            ParameterInfo { name: "criteria_range2", description: "A further range to test. Ranges and criteria are added in pairs.", optional: true, repeatable: false },
            ParameterInfo { name: "criteria2", description: "The condition applied to criteria_range2.", optional: true, repeatable: true },
        ],
    },
    FunctionInfo {
        name: "SUBTOTAL",
        signature: "SUBTOTAL(function_num, ref1, [ref2], ...)",
        description: "Aggregate cells while excluding filtered Table records and nested subtotals. Imported totals also retain manual row hiding.",
        category: FunctionCategory::Math,
        parameters: &[
            ParameterInfo { name: "function_num", description: "1–11 select average, count, counta, max, min, product, standard deviation (sample/population), sum, or variance (sample/population). Add 100 to exclude imported manually hidden rows.", optional: false, repeatable: false },
            ParameterInfo { name: "ref1", description: "The first cell or range to aggregate.", optional: false, repeatable: false },
            ParameterInfo { name: "ref2", description: "Additional cells or ranges.", optional: true, repeatable: true },
        ],
    },
    FunctionInfo {
        name: "SUMPRODUCT",
        signature: "SUMPRODUCT(array1, [array2], ...)",
        description: "Multiply corresponding values in two or more ranges and sum the results — and, with a condition inside, count or total the rows that meet it.",
        category: FunctionCategory::Math,
        parameters: &[
            ParameterInfo { name: "array1", description: "The first range, or an expression that produces one, such as B2:B6*C2:C6 or --(A2:A6=\"East\").", optional: false, repeatable: false },
            ParameterInfo { name: "array2", description: "Further ranges or arrays of the same shape. Values are multiplied position by position.", optional: true, repeatable: true },
        ],
    },
    FunctionInfo {
        name: "TRUNC",
        signature: "TRUNC(number, [num_digits])",
        description: "Remove the fractional part of a number, or keep a set number of decimals, without rounding.",
        category: FunctionCategory::Math,
        parameters: &[
            ParameterInfo { name: "number", description: "The number to truncate.", optional: false, repeatable: false },
            ParameterInfo { name: "num_digits", description: "Decimal places to keep. Defaults to 0.", optional: true, repeatable: false },
        ],
    },
    // Logical — from the engine's list (1)
    FunctionInfo {
        name: "IFNA",
        signature: "IFNA(value, value_if_na)",
        description: "Catch #N/A and nothing else, so a genuine problem still surfaces instead of being hidden.",
        category: FunctionCategory::Logical,
        parameters: &[
            ParameterInfo { name: "value", description: "The formula to evaluate, usually a lookup.", optional: false, repeatable: false },
            ParameterInfo { name: "value_if_na", description: "What to return if that formula produces #N/A specifically.", optional: false, repeatable: false },
        ],
    },
    // Text — from the engine's list (7)
    FunctionInfo {
        name: "EXACT",
        signature: "EXACT(text1, text2)",
        description: "Return TRUE only when two pieces of text match exactly, capitalisation and all.",
        category: FunctionCategory::Text,
        parameters: &[
            ParameterInfo { name: "text1", description: "The first value.", optional: false, repeatable: false },
            ParameterInfo { name: "text2", description: "The second value.", optional: false, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "PROPER",
        signature: "PROPER(text)",
        description: "Convert text to title case.",
        category: FunctionCategory::Text,
        parameters: &[
            ParameterInfo { name: "text", description: "The text to convert.", optional: false, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "REPLACE",
        signature: "REPLACE(old_text, start_num, num_chars, new_text)",
        description: "Replace a run of characters at a known position with different text.",
        category: FunctionCategory::Text,
        parameters: &[
            ParameterInfo { name: "old_text", description: "The text to modify.", optional: false, repeatable: false },
            ParameterInfo { name: "start_num", description: "Where the replacement starts, counting from 1.", optional: false, repeatable: false },
            ParameterInfo { name: "num_chars", description: "How many characters to remove. Zero inserts without removing.", optional: false, repeatable: false },
            ParameterInfo { name: "new_text", description: "What to put there.", optional: false, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "SEARCH",
        signature: "SEARCH(find_text, within_text, [start_num])",
        description: "Return the position of one piece of text inside another, without caring about capitalisation.",
        category: FunctionCategory::Text,
        parameters: &[
            ParameterInfo { name: "find_text", description: "What to look for.", optional: false, repeatable: false },
            ParameterInfo { name: "within_text", description: "The text to look in.", optional: false, repeatable: false },
            ParameterInfo { name: "start_num", description: "Which character to start from. Defaults to the first.", optional: true, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "TEXTAFTER",
        signature: "TEXTAFTER(text, delimiter, [instance_num])",
        description: "Split a string and keep the part after a separator.",
        category: FunctionCategory::Text,
        parameters: &[
            ParameterInfo { name: "text", description: "The text to split.", optional: false, repeatable: false },
            ParameterInfo { name: "delimiter", description: "The separator to look for.", optional: false, repeatable: false },
            ParameterInfo { name: "instance_num", description: "Which occurrence to split at. Defaults to the first; negative counts from the end.", optional: true, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "TEXTBEFORE",
        signature: "TEXTBEFORE(text, delimiter, [instance_num])",
        description: "Split a string and keep the part before a separator, without counting characters.",
        category: FunctionCategory::Text,
        parameters: &[
            ParameterInfo { name: "text", description: "The text to split.", optional: false, repeatable: false },
            ParameterInfo { name: "delimiter", description: "The separator to look for.", optional: false, repeatable: false },
            ParameterInfo { name: "instance_num", description: "Which occurrence to split at. Defaults to the first; negative counts from the end.", optional: true, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "TEXTJOIN",
        signature: "TEXTJOIN(delimiter, ignore_empty, text1, [text2], ...)",
        description: "Combine values with a delimiter between them, optionally skipping empty ones.",
        category: FunctionCategory::Text,
        parameters: &[
            ParameterInfo { name: "delimiter", description: "What to put between the values. Given once, not repeated.", optional: false, repeatable: false },
            ParameterInfo { name: "ignore_empty", description: "TRUE to skip empty values, FALSE to keep their separators.", optional: false, repeatable: false },
            ParameterInfo { name: "text1", description: "The first value to join.", optional: false, repeatable: false },
            ParameterInfo { name: "text2", description: "Further values.", optional: true, repeatable: true },
        ],
    },
    // Lookup — from the engine's list (2)
    FunctionInfo {
        name: "XLOOKUP",
        signature: "XLOOKUP(lookup_value, lookup_array, return_array)",
        description: "Look up a value in one range and return the matching value from another.",
        category: FunctionCategory::Lookup,
        parameters: &[
            ParameterInfo { name: "lookup_value", description: "The value to search for.", optional: false, repeatable: false },
            ParameterInfo { name: "lookup_array", description: "The range to search in.", optional: false, repeatable: false },
            ParameterInfo { name: "return_array", description: "The range to return a value from, matched by position.", optional: false, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "XMATCH",
        signature: "XMATCH(lookup_value, lookup_array, [match_mode], [search_mode])",
        description: "Return where a value sits in a range, with exact matching by default and the option to search backwards.",
        category: FunctionCategory::Lookup,
        parameters: &[
            ParameterInfo { name: "lookup_value", description: "The value to find.", optional: false, repeatable: false },
            ParameterInfo { name: "lookup_array", description: "The range to search.", optional: false, repeatable: false },
            ParameterInfo { name: "match_mode", description: "0 exact (default), -1 exact or next smaller, 1 exact or next larger, 2 wildcard.", optional: true, repeatable: false },
            ParameterInfo { name: "search_mode", description: "1 first to last (default), -1 last to first.", optional: true, repeatable: false },
        ],
    },
    // DateTime — from the engine's list (4)
    FunctionInfo {
        name: "DAYS",
        signature: "DAYS(end_date, start_date)",
        description: "Count the calendar days from one date to another.",
        category: FunctionCategory::DateTime,
        parameters: &[
            ParameterInfo { name: "end_date", description: "The later date. Comes first.", optional: false, repeatable: false },
            ParameterInfo { name: "start_date", description: "The earlier date.", optional: false, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "NETWORKDAYS",
        signature: "NETWORKDAYS(start_date, end_date, [holidays])",
        description: "Count the days between two dates, skipping weekends.",
        category: FunctionCategory::DateTime,
        parameters: &[
            ParameterInfo { name: "start_date", description: "The first day, counted.", optional: false, repeatable: false },
            ParameterInfo { name: "end_date", description: "The last day, also counted.", optional: false, repeatable: false },
            ParameterInfo { name: "holidays", description: "A range of dates to exclude as well.", optional: true, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "TIME",
        signature: "TIME(hour, minute, second)",
        description: "Turn three numbers into a time value you can compare and do arithmetic on.",
        category: FunctionCategory::DateTime,
        parameters: &[
            ParameterInfo { name: "hour", description: "The hour, 0 to 23. Larger values wrap.", optional: false, repeatable: false },
            ParameterInfo { name: "minute", description: "The minute, 0 to 59. Larger values roll into hours.", optional: false, repeatable: false },
            ParameterInfo { name: "second", description: "The second, 0 to 59. Larger values roll into minutes.", optional: false, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "WORKDAY",
        signature: "WORKDAY(start_date, days, [holidays])",
        description: "Add or subtract working days from a date, skipping weekends.",
        category: FunctionCategory::DateTime,
        parameters: &[
            ParameterInfo { name: "start_date", description: "The date to count from. Not itself counted.", optional: false, repeatable: false },
            ParameterInfo { name: "days", description: "How many working days to move. Negative counts backwards.", optional: false, repeatable: false },
            ParameterInfo { name: "holidays", description: "A range of dates to skip as well.", optional: true, repeatable: false },
        ],
    },
    // Statistical — from the engine's list (6)
    FunctionInfo {
        name: "AVERAGEIF",
        signature: "AVERAGEIF(range, criteria, [average_range])",
        description: "Average only the values whose row meets a condition.",
        category: FunctionCategory::Statistical,
        parameters: &[
            ParameterInfo { name: "range", description: "The cells tested against the condition.", optional: false, repeatable: false },
            ParameterInfo { name: "criteria", description: "The condition, such as \"East\" or \">15\".", optional: false, repeatable: false },
            ParameterInfo { name: "average_range", description: "The cells to average. Omit it to average the tested cells.", optional: true, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "AVERAGEIFS",
        signature: "AVERAGEIFS(average_range, range1, criteria1, [range2, criteria2], ...)",
        description: "Average the values whose row satisfies every one of a set of criteria.",
        category: FunctionCategory::Statistical,
        parameters: &[
            ParameterInfo { name: "average_range", description: "The cells to average. First, unlike AVERAGEIF.", optional: false, repeatable: false },
            ParameterInfo { name: "range1", description: "The first range to test.", optional: false, repeatable: false },
            ParameterInfo { name: "criteria1", description: "The condition applied to it.", optional: false, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "AVG",
        signature: "AVG(number1, [number2], ...)",
        description: "Return the mean of a range. A VisiGrid alias, not an Excel function.",
        category: FunctionCategory::Statistical,
        parameters: &[
            ParameterInfo { name: "number1", description: "A range or value to average.", optional: false, repeatable: false },
            ParameterInfo { name: "number2", description: "Further ranges or values.", optional: true, repeatable: true },
        ],
    },
    FunctionInfo {
        name: "COUNTIFS",
        signature: "COUNTIFS(range1, criteria1, [range2, criteria2], ...)",
        description: "Count rows that satisfy every one of a set of criteria.",
        category: FunctionCategory::Statistical,
        parameters: &[
            ParameterInfo { name: "range1", description: "The first range to test.", optional: false, repeatable: false },
            ParameterInfo { name: "criteria1", description: "The condition applied to it.", optional: false, repeatable: false },
            ParameterInfo { name: "range2", description: "Further range/criteria pairs. All must hold for a row to count.", optional: true, repeatable: true },
        ],
    },
    FunctionInfo {
        name: "NORM.S.DIST",
        signature: "NORM.S.DIST(z, cumulative)",
        description: "Return the probability that a standard normal value falls at or below z, or the height of the bell curve at z.",
        category: FunctionCategory::Statistical,
        parameters: &[
            ParameterInfo { name: "z", description: "The value, in standard deviations from the mean.", optional: false, repeatable: false },
            ParameterInfo { name: "cumulative", description: "TRUE for the probability of a value at or below z; FALSE for the density at z.", optional: false, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "NORMSDIST",
        signature: "NORMSDIST(z)",
        description: "The pre-2010 name for the cumulative form of NORM.S.DIST — the probability that a standard normal value falls at or below z.",
        category: FunctionCategory::Statistical,
        parameters: &[
            ParameterInfo { name: "z", description: "The value, in standard deviations from the mean.", optional: false, repeatable: false },
        ],
    },
    // Financial — from the engine's list (13)
    FunctionInfo {
        name: "CUMIPMT",
        signature: "CUMIPMT(rate, nper, pv, start_period, end_period, type)",
        description: "Add up the interest portion of a loan's payments between two periods, such as one year of mortgage interest.",
        category: FunctionCategory::Financial,
        parameters: &[
            ParameterInfo { name: "rate", description: "The interest rate per period.", optional: false, repeatable: false },
            ParameterInfo { name: "nper", description: "The total number of payments.", optional: false, repeatable: false },
            ParameterInfo { name: "pv", description: "The amount borrowed, as a positive number.", optional: false, repeatable: false },
            ParameterInfo { name: "start_period", description: "The first payment to include, counting from 1.", optional: false, repeatable: false },
            ParameterInfo { name: "end_period", description: "The last payment to include.", optional: false, repeatable: false },
            ParameterInfo { name: "type", description: "0 for payments at the end of each period, 1 for the start. Required.", optional: false, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "CUMPRINC",
        signature: "CUMPRINC(rate, nper, pv, start_period, end_period, type)",
        description: "Add up the principal portion of a loan's payments between two periods — how much the balance fell.",
        category: FunctionCategory::Financial,
        parameters: &[
            ParameterInfo { name: "rate", description: "The interest rate per period.", optional: false, repeatable: false },
            ParameterInfo { name: "nper", description: "The total number of payments.", optional: false, repeatable: false },
            ParameterInfo { name: "pv", description: "The amount borrowed, as a positive number.", optional: false, repeatable: false },
            ParameterInfo { name: "start_period", description: "The first payment to include, counting from 1.", optional: false, repeatable: false },
            ParameterInfo { name: "end_period", description: "The last payment to include.", optional: false, repeatable: false },
            ParameterInfo { name: "type", description: "0 for payments at the end of each period, 1 for the start. Required.", optional: false, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "FV",
        signature: "FV(rate, nper, pmt, [pv], [type])",
        description: "Calculate what regular payments and a starting balance grow to at a fixed interest rate.",
        category: FunctionCategory::Financial,
        parameters: &[
            ParameterInfo { name: "rate", description: "The interest rate per period.", optional: false, repeatable: false },
            ParameterInfo { name: "nper", description: "The number of periods.", optional: false, repeatable: false },
            ParameterInfo { name: "pmt", description: "The amount added each period. Money paid in is negative.", optional: false, repeatable: false },
            ParameterInfo { name: "pv", description: "The starting balance. Money put in is negative. Defaults to 0.", optional: true, repeatable: false },
            ParameterInfo { name: "type", description: "0 (the default) for payments at the end of each period, 1 for the start.", optional: true, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "IPMT",
        signature: "IPMT(rate, per, nper, pv, [fv], [type])",
        description: "Calculate how much of a given loan payment is interest, for any period of the loan.",
        category: FunctionCategory::Financial,
        parameters: &[
            ParameterInfo { name: "rate", description: "The interest rate per period.", optional: false, repeatable: false },
            ParameterInfo { name: "per", description: "Which payment, from 1 to nper.", optional: false, repeatable: false },
            ParameterInfo { name: "nper", description: "The total number of payments.", optional: false, repeatable: false },
            ParameterInfo { name: "pv", description: "The amount borrowed.", optional: false, repeatable: false },
            ParameterInfo { name: "fv", description: "The balance to leave at the end. Defaults to 0.", optional: true, repeatable: false },
            ParameterInfo { name: "type", description: "0 (the default) for payments at the end of each period, 1 for the start.", optional: true, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "IRR",
        signature: "IRR(values, [guess])",
        description: "Find the discount rate at which a series of cash flows has a net present value of zero — the return an investment earns.",
        category: FunctionCategory::Financial,
        parameters: &[
            ParameterInfo { name: "values", description: "The cash flows, in order, starting with the initial investment as a negative number.", optional: false, repeatable: false },
            ParameterInfo { name: "guess", description: "A starting estimate for the rate. Rarely needed.", optional: true, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "NPER",
        signature: "NPER(rate, pmt, pv, [fv], [type])",
        description: "Work out the number of periods needed to pay off a loan, or to reach a savings target, at a fixed rate and payment.",
        category: FunctionCategory::Financial,
        parameters: &[
            ParameterInfo { name: "rate", description: "The interest rate per period.", optional: false, repeatable: false },
            ParameterInfo { name: "pmt", description: "The payment each period, negative for money paid out.", optional: false, repeatable: false },
            ParameterInfo { name: "pv", description: "The amount now.", optional: false, repeatable: false },
            ParameterInfo { name: "fv", description: "The balance to reach. Defaults to 0.", optional: true, repeatable: false },
            ParameterInfo { name: "type", description: "0 (the default) for payments at the end of each period, 1 for the start.", optional: true, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "NPV",
        signature: "NPV(rate, value1, [value2], ...)",
        description: "Discount a series of future cash flows to today's value at a given rate. The initial investment belongs outside the function.",
        category: FunctionCategory::Financial,
        parameters: &[
            ParameterInfo { name: "rate", description: "The discount rate per period.", optional: false, repeatable: false },
            ParameterInfo { name: "value1", description: "Cash flows, one per period, in order. Values or a range.", optional: false, repeatable: false },
            ParameterInfo { name: "value2", description: "Further cash flows.", optional: true, repeatable: true },
        ],
    },
    FunctionInfo {
        name: "PMT",
        signature: "PMT(rate, nper, pv, [fv], [type])",
        description: "Calculate the fixed periodic payment for a loan or annuity from the rate, the number of periods and the amount borrowed.",
        category: FunctionCategory::Financial,
        parameters: &[
            ParameterInfo { name: "rate", description: "The interest rate per period. For monthly payments on an annual rate, divide by 12.", optional: false, repeatable: false },
            ParameterInfo { name: "nper", description: "The total number of payments. A 30-year monthly mortgage is 360.", optional: false, repeatable: false },
            ParameterInfo { name: "pv", description: "The present value — the amount borrowed.", optional: false, repeatable: false },
            ParameterInfo { name: "fv", description: "The balance to leave at the end. Defaults to 0, a loan paid off in full.", optional: true, repeatable: false },
            ParameterInfo { name: "type", description: "0 (the default) if payments fall at the end of each period, 1 if at the start.", optional: true, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "PPMT",
        signature: "PPMT(rate, per, nper, pv, [fv], [type])",
        description: "Calculate how much of a given loan payment reduces the balance, for any period of the loan.",
        category: FunctionCategory::Financial,
        parameters: &[
            ParameterInfo { name: "rate", description: "The interest rate per period.", optional: false, repeatable: false },
            ParameterInfo { name: "per", description: "Which payment, from 1 to nper.", optional: false, repeatable: false },
            ParameterInfo { name: "nper", description: "The total number of payments.", optional: false, repeatable: false },
            ParameterInfo { name: "pv", description: "The amount borrowed.", optional: false, repeatable: false },
            ParameterInfo { name: "fv", description: "The balance to leave at the end. Defaults to 0.", optional: true, repeatable: false },
            ParameterInfo { name: "type", description: "0 (the default) for payments at the end of each period, 1 for the start.", optional: true, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "PV",
        signature: "PV(rate, nper, pmt, [fv], [type])",
        description: "Calculate what a series of equal future payments is worth today — how much you can borrow for a given payment, or what an annuity costs.",
        category: FunctionCategory::Financial,
        parameters: &[
            ParameterInfo { name: "rate", description: "The interest rate per period.", optional: false, repeatable: false },
            ParameterInfo { name: "nper", description: "The number of payments.", optional: false, repeatable: false },
            ParameterInfo { name: "pmt", description: "The payment each period. Money paid out is negative.", optional: false, repeatable: false },
            ParameterInfo { name: "fv", description: "A lump sum at the end, in addition to the payments. Defaults to 0.", optional: true, repeatable: false },
            ParameterInfo { name: "type", description: "0 (the default) for payments at the end of each period, 1 for the start.", optional: true, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "RATE",
        signature: "RATE(nper, pmt, pv, [fv], [type], [guess])",
        description: "Work out the interest rate per period from the number of payments, the payment and the amount — the rate a loan is really charging.",
        category: FunctionCategory::Financial,
        parameters: &[
            ParameterInfo { name: "nper", description: "The number of payments.", optional: false, repeatable: false },
            ParameterInfo { name: "pmt", description: "The payment each period, negative for money paid out.", optional: false, repeatable: false },
            ParameterInfo { name: "pv", description: "The amount borrowed or invested now.", optional: false, repeatable: false },
            ParameterInfo { name: "fv", description: "The balance to leave at the end. Defaults to 0.", optional: true, repeatable: false },
            ParameterInfo { name: "type", description: "0 (the default) for payments at the end of each period, 1 for the start.", optional: true, repeatable: false },
            ParameterInfo { name: "guess", description: "A starting estimate. Defaults to 10%.", optional: true, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "XIRR",
        signature: "XIRR(values, dates, [guess])",
        description: "Find the annual return of cash flows that arrive on irregular dates — the rate at which their XNPV is zero.",
        category: FunctionCategory::Financial,
        parameters: &[
            ParameterInfo { name: "values", description: "The cash flows, with at least one negative and one positive.", optional: false, repeatable: false },
            ParameterInfo { name: "dates", description: "The date of each cash flow, one per value.", optional: false, repeatable: false },
            ParameterInfo { name: "guess", description: "A starting estimate. Defaults to 10%; rarely needed.", optional: true, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "XNPV",
        signature: "XNPV(rate, values, dates)",
        description: "Discount cash flows that arrive on irregular dates to today's value, each by its own number of days — NPV for real-world timing.",
        category: FunctionCategory::Financial,
        parameters: &[
            ParameterInfo { name: "rate", description: "The annual discount rate.", optional: false, repeatable: false },
            ParameterInfo { name: "values", description: "The cash flows. The first is usually the investment, as a negative number.", optional: false, repeatable: false },
            ParameterInfo { name: "dates", description: "The date of each cash flow, one per value. None may be earlier than the first.", optional: false, repeatable: false },
        ],
    },
    // Array — from the engine's list (1)
    FunctionInfo {
        name: "SPARKLINE",
        signature: "SPARKLINE(data, [type])",
        description: "Draw a range of numbers as a row of block characters in a single cell — a trend you can read at a glance beside the data.",
        category: FunctionCategory::Array,
        parameters: &[
            ParameterInfo { name: "data", description: "The numbers to draw, in order.", optional: false, repeatable: false },
            ParameterInfo { name: "type", description: "\"bar\" (the default) or \"winloss\". \"line\" is accepted and currently draws the same as \"bar\".", optional: true, repeatable: false },
        ],
    },    // Added for web formula authority (21)
    FunctionInfo {
        name: "HYPERLINK",
        signature: "HYPERLINK(link_location, [friendly_name])",
        description: "Show a link's friendly name (or the link itself) in the cell.",
        category: FunctionCategory::Text,
        parameters: &[
            ParameterInfo { name: "link_location", description: "The address the link points to.", optional: false, repeatable: false },
            ParameterInfo { name: "friendly_name", description: "What the cell shows. Defaults to the link.", optional: true, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "LAMBDA",
        signature: "LAMBDA([parameter1, ...], calculation)",
        description: "Write a reusable calculation with named parameters; call it in place, LAMBDA(x, x+1)(2), or through a LET name.",
        category: FunctionCategory::Logical,
        parameters: &[
            ParameterInfo { name: "parameter", description: "A name for an input.", optional: true, repeatable: true },
            ParameterInfo { name: "calculation", description: "The formula to compute, using the parameter names.", optional: false, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "LARGE",
        signature: "LARGE(array, k)",
        description: "Return the k-th largest number in a range.",
        category: FunctionCategory::Statistical,
        parameters: &[
            ParameterInfo { name: "array", description: "The numbers to rank. Text and blanks are skipped.", optional: false, repeatable: false },
            ParameterInfo { name: "k", description: "Which position from the top: 1 is the largest.", optional: false, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "LET",
        signature: "LET(name1, value1, [name2, value2, ...], calculation)",
        description: "Name intermediate results and use the names in a final calculation. Each value is computed once.",
        category: FunctionCategory::Logical,
        parameters: &[
            ParameterInfo { name: "name1", description: "A name for the first value.", optional: false, repeatable: false },
            ParameterInfo { name: "value1", description: "The value, formula or range the name stands for.", optional: false, repeatable: false },
            ParameterInfo { name: "name2, value2", description: "Further names and values, each able to use the earlier ones.", optional: true, repeatable: true },
            ParameterInfo { name: "calculation", description: "The result, using the names.", optional: false, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "LOOKUP",
        signature: "LOOKUP(lookup_value, lookup_vector, [result_vector])",
        description: "Find the largest value not above lookup_value in a sorted row or column and return the value in the same position of another.",
        category: FunctionCategory::Lookup,
        parameters: &[
            ParameterInfo { name: "lookup_value", description: "The value to find.", optional: false, repeatable: false },
            ParameterInfo { name: "lookup_vector", description: "One row or column, sorted ascending. A two-dimensional range searches its first row or column.", optional: false, repeatable: false },
            ParameterInfo { name: "result_vector", description: "Where to take the answer from. Defaults to the last row or column of the range.", optional: true, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "MAXIFS",
        signature: "MAXIFS(max_range, criteria_range1, criteria1, ...)",
        description: "Return the largest number in a range whose rows meet every criterion.",
        category: FunctionCategory::Conditional,
        parameters: &[
            ParameterInfo { name: "max_range", description: "The numbers to compare.", optional: false, repeatable: false },
            ParameterInfo { name: "criteria_range1", description: "The range to test, the same size as max_range.", optional: false, repeatable: false },
            ParameterInfo { name: "criteria1", description: "The condition, such as \">10\" or \"East\".", optional: false, repeatable: false },
            ParameterInfo { name: "criteria_range2, criteria2", description: "More range-and-condition pairs.", optional: true, repeatable: true },
        ],
    },
    FunctionInfo {
        name: "MINIFS",
        signature: "MINIFS(min_range, criteria_range1, criteria1, ...)",
        description: "Return the smallest number in a range whose rows meet every criterion.",
        category: FunctionCategory::Conditional,
        parameters: &[
            ParameterInfo { name: "min_range", description: "The numbers to compare.", optional: false, repeatable: false },
            ParameterInfo { name: "criteria_range1", description: "The range to test, the same size as min_range.", optional: false, repeatable: false },
            ParameterInfo { name: "criteria1", description: "The condition, such as \">10\" or \"East\".", optional: false, repeatable: false },
            ParameterInfo { name: "criteria_range2, criteria2", description: "More range-and-condition pairs.", optional: true, repeatable: true },
        ],
    },
    FunctionInfo {
        name: "MODE",
        signature: "MODE(number1, [number2], ...)",
        description: "Return the most frequent number. A tie goes to the value that appears first.",
        category: FunctionCategory::Statistical,
        parameters: &[
            ParameterInfo { name: "number1", description: "A number or range.", optional: false, repeatable: false },
            ParameterInfo { name: "number2", description: "More numbers or ranges.", optional: true, repeatable: true },
        ],
    },
    FunctionInfo {
        name: "MODE.SNGL",
        signature: "MODE.SNGL(number1, [number2], ...)",
        description: "Return the most frequent number (the same as MODE).",
        category: FunctionCategory::Statistical,
        parameters: &[
            ParameterInfo { name: "number1", description: "A number or range.", optional: false, repeatable: false },
            ParameterInfo { name: "number2", description: "More numbers or ranges.", optional: true, repeatable: true },
        ],
    },
    FunctionInfo {
        name: "NA",
        signature: "NA()",
        description: "Return the #N/A error, to mark a value as not available.",
        category: FunctionCategory::Logical,
        parameters: &[

        ],
    },
    FunctionInfo {
        name: "PERCENTILE",
        signature: "PERCENTILE(array, k)",
        description: "Return the k-th percentile of a range, interpolating between values.",
        category: FunctionCategory::Statistical,
        parameters: &[
            ParameterInfo { name: "array", description: "The numbers.", optional: false, repeatable: false },
            ParameterInfo { name: "k", description: "The percentile, from 0 to 1.", optional: false, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "PERCENTILE.INC",
        signature: "PERCENTILE.INC(array, k)",
        description: "Return the k-th percentile of a range, 0 to 1 inclusive (the same as PERCENTILE).",
        category: FunctionCategory::Statistical,
        parameters: &[
            ParameterInfo { name: "array", description: "The numbers.", optional: false, repeatable: false },
            ParameterInfo { name: "k", description: "The percentile, from 0 to 1.", optional: false, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "QUARTILE",
        signature: "QUARTILE(array, quart)",
        description: "Return a quartile of a range: 0 is the minimum, 2 the median, 4 the maximum.",
        category: FunctionCategory::Statistical,
        parameters: &[
            ParameterInfo { name: "array", description: "The numbers.", optional: false, repeatable: false },
            ParameterInfo { name: "quart", description: "Which quartile, 0 to 4.", optional: false, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "QUARTILE.INC",
        signature: "QUARTILE.INC(array, quart)",
        description: "Return a quartile of a range, 0 to 4 inclusive (the same as QUARTILE).",
        category: FunctionCategory::Statistical,
        parameters: &[
            ParameterInfo { name: "array", description: "The numbers.", optional: false, repeatable: false },
            ParameterInfo { name: "quart", description: "Which quartile, 0 to 4.", optional: false, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "RANK",
        signature: "RANK(number, ref, [order])",
        description: "Return a number's rank in a list. Equal numbers share a rank.",
        category: FunctionCategory::Statistical,
        parameters: &[
            ParameterInfo { name: "number", description: "The number to rank.", optional: false, repeatable: false },
            ParameterInfo { name: "ref", description: "The list of numbers.", optional: false, repeatable: false },
            ParameterInfo { name: "order", description: "0 or omitted ranks the largest first; any other value ranks the smallest first.", optional: true, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "RANK.EQ",
        signature: "RANK.EQ(number, ref, [order])",
        description: "Return a number's rank in a list (the same as RANK).",
        category: FunctionCategory::Statistical,
        parameters: &[
            ParameterInfo { name: "number", description: "The number to rank.", optional: false, repeatable: false },
            ParameterInfo { name: "ref", description: "The list of numbers.", optional: false, repeatable: false },
            ParameterInfo { name: "order", description: "0 or omitted ranks the largest first; any other value ranks the smallest first.", optional: true, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "SMALL",
        signature: "SMALL(array, k)",
        description: "Return the k-th smallest number in a range.",
        category: FunctionCategory::Statistical,
        parameters: &[
            ParameterInfo { name: "array", description: "The numbers to rank. Text and blanks are skipped.", optional: false, repeatable: false },
            ParameterInfo { name: "k", description: "Which position from the bottom: 1 is the smallest.", optional: false, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "SORTBY",
        signature: "SORTBY(array, by_array1, [sort_order1], ...)",
        description: "Sort a range by the values of other ranges. The result spills.",
        category: FunctionCategory::Array,
        parameters: &[
            ParameterInfo { name: "array", description: "The range to sort.", optional: false, repeatable: false },
            ParameterInfo { name: "by_array1", description: "The keys to sort by: a column as tall as array, or a row as wide.", optional: false, repeatable: false },
            ParameterInfo { name: "sort_order1", description: "1 for ascending (the default), -1 for descending.", optional: true, repeatable: false },
            ParameterInfo { name: "by_array2, sort_order2", description: "More keys, used to break ties.", optional: true, repeatable: true },
        ],
    },
    FunctionInfo {
        name: "TEXTSPLIT",
        signature: "TEXTSPLIT(text, col_delimiter, [row_delimiter], [ignore_empty], [match_mode], [pad_with])",
        description: "Split text into columns and rows at delimiters. The result spills.",
        category: FunctionCategory::Text,
        parameters: &[
            ParameterInfo { name: "text", description: "The text to split.", optional: false, repeatable: false },
            ParameterInfo { name: "col_delimiter", description: "Where to start a new column. A list such as {\",\",\";\"} splits at any of them.", optional: false, repeatable: false },
            ParameterInfo { name: "row_delimiter", description: "Where to start a new row.", optional: true, repeatable: false },
            ParameterInfo { name: "ignore_empty", description: "TRUE to drop empty pieces.", optional: true, repeatable: false },
            ParameterInfo { name: "match_mode", description: "1 to ignore case.", optional: true, repeatable: false },
            ParameterInfo { name: "pad_with", description: "What fills short rows. Defaults to #N/A.", optional: true, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "WEEKNUM",
        signature: "WEEKNUM(serial_number, [return_type])",
        description: "Return the week of the year for a date.",
        category: FunctionCategory::DateTime,
        parameters: &[
            ParameterInfo { name: "serial_number", description: "The date.", optional: false, repeatable: false },
            ParameterInfo { name: "return_type", description: "1 or omitted: weeks start Sunday; 2: Monday; 11-17: Monday to Sunday; 21: ISO 8601 weeks.", optional: true, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "XOR",
        signature: "XOR(logical1, [logical2], ...)",
        description: "Return TRUE when an odd number of the values are TRUE.",
        category: FunctionCategory::Logical,
        parameters: &[
            ParameterInfo { name: "logical1", description: "A condition or range.", optional: false, repeatable: false },
            ParameterInfo { name: "logical2", description: "More conditions or ranges.", optional: true, repeatable: true },
        ],
    },    FunctionInfo {
        name: "RANK.AVG",
        signature: "RANK.AVG(number, ref, [order])",
        description: "Return a number's rank in a list. Equal numbers share the average of the ranks they span.",
        category: FunctionCategory::Statistical,
        parameters: &[
            ParameterInfo { name: "number", description: "The number to rank.", optional: false, repeatable: false },
            ParameterInfo { name: "ref", description: "The list of numbers.", optional: false, repeatable: false },
            ParameterInfo { name: "order", description: "0 or omitted ranks the largest first; any other value ranks the smallest first.", optional: true, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "CORREL",
        signature: "CORREL(array1, array2)",
        description: "Return the correlation coefficient of two sets of values.",
        category: FunctionCategory::Statistical,
        parameters: &[
            ParameterInfo { name: "array1", description: "The first set of values.", optional: false, repeatable: false },
            ParameterInfo { name: "array2", description: "The second set, the same size. Pairs where either value is not a number are skipped.", optional: false, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "COUNTUNIQUE",
        signature: "COUNTUNIQUE(value1, [value2], ...)",
        description: "Count the distinct values in ranges and values, ignoring blanks.",
        category: FunctionCategory::Statistical,
        parameters: &[
            ParameterInfo { name: "value1", description: "A value, range or array.", optional: false, repeatable: false },
            ParameterInfo { name: "value2", description: "More values, ranges or arrays.", optional: true, repeatable: true },
        ],
    },
    FunctionInfo {
        name: "COUNTUNIQUEIFS",
        signature: "COUNTUNIQUEIFS(range, criteria_range1, criteria1, ...)",
        description: "Count the distinct values in range whose row meets every criterion, ignoring blanks.",
        category: FunctionCategory::Statistical,
        parameters: &[
            ParameterInfo { name: "range", description: "The values to count.", optional: false, repeatable: false },
            ParameterInfo { name: "criteria_range1", description: "A range the same size as range.", optional: false, repeatable: false },
            ParameterInfo { name: "criteria1", description: "What criteria_range1 must match, as in COUNTIFS: 5, \">5\", \"a*\".", optional: false, repeatable: false },
            ParameterInfo { name: "criteria_range2", description: "More ranges and criteria, in pairs.", optional: true, repeatable: true },
        ],
    },
    FunctionInfo {
        name: "SPLIT",
        signature: "SPLIT(text, delimiter, [split_by_each], [remove_empty_text])",
        description: "Split text into pieces across a row. The result spills.",
        category: FunctionCategory::Text,
        parameters: &[
            ParameterInfo { name: "text", description: "The text to split.", optional: false, repeatable: false },
            ParameterInfo { name: "delimiter", description: "Where to split. By default each character is a delimiter of its own.", optional: false, repeatable: false },
            ParameterInfo { name: "split_by_each", description: "TRUE or omitted splits at each character of delimiter; FALSE only at the whole delimiter.", optional: true, repeatable: false },
            ParameterInfo { name: "remove_empty_text", description: "TRUE or omitted drops empty pieces; FALSE keeps them.", optional: true, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "CHAR",
        signature: "CHAR(number)",
        description: "Return the character with a code: 1-255 as in Windows-1252, higher numbers as Unicode.",
        category: FunctionCategory::Text,
        parameters: &[
            ParameterInfo { name: "number", description: "The character code.", optional: false, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "CODE",
        signature: "CODE(text)",
        description: "Return the code of the first character in text.",
        category: FunctionCategory::Text,
        parameters: &[
            ParameterInfo { name: "text", description: "The text whose first character to read.", optional: false, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "CLEAN",
        signature: "CLEAN(text)",
        description: "Remove non-printing characters (codes 0-31) from text.",
        category: FunctionCategory::Text,
        parameters: &[
            ParameterInfo { name: "text", description: "The text to clean.", optional: false, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "FIXED",
        signature: "FIXED(number, [decimals], [no_commas])",
        description: "Round a number and return it as text with thousands separators.",
        category: FunctionCategory::Text,
        parameters: &[
            ParameterInfo { name: "number", description: "The number to format.", optional: false, repeatable: false },
            ParameterInfo { name: "decimals", description: "Digits after the decimal point. Defaults to 2; negative rounds left of the point.", optional: true, repeatable: false },
            ParameterInfo { name: "no_commas", description: "TRUE to leave out the thousands separators.", optional: true, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "DOLLAR",
        signature: "DOLLAR(number, [decimals])",
        description: "Round a number and return it as currency text, such as $1,234.57.",
        category: FunctionCategory::Text,
        parameters: &[
            ParameterInfo { name: "number", description: "The number to format.", optional: false, repeatable: false },
            ParameterInfo { name: "decimals", description: "Digits after the decimal point. Defaults to 2; negative rounds left of the point.", optional: true, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "ISOWEEKNUM",
        signature: "ISOWEEKNUM(date)",
        description: "Return the ISO 8601 week number of a date.",
        category: FunctionCategory::DateTime,
        parameters: &[
            ParameterInfo { name: "date", description: "The date.", optional: false, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "YEARFRAC",
        signature: "YEARFRAC(start_date, end_date, [basis])",
        description: "Return the fraction of a year between two dates.",
        category: FunctionCategory::DateTime,
        parameters: &[
            ParameterInfo { name: "start_date", description: "The first date.", optional: false, repeatable: false },
            ParameterInfo { name: "end_date", description: "The second date.", optional: false, repeatable: false },
            ParameterInfo { name: "basis", description: "Day count: 0 or omitted US 30/360, 1 actual/actual, 2 actual/360, 3 actual/365, 4 European 30/360.", optional: true, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "MAP",
        signature: "MAP(array1, [array2, ...], lambda)",
        description: "Apply a LAMBDA to each element of one or more arrays. The result spills.",
        category: FunctionCategory::Array,
        parameters: &[
            ParameterInfo { name: "array", description: "An array or range; each passes one element to the LAMBDA.", optional: false, repeatable: true },
            ParameterInfo { name: "lambda", description: "A LAMBDA with one parameter per array.", optional: false, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "REDUCE",
        signature: "REDUCE([initial_value], array, lambda)",
        description: "Fold an array to one value with a LAMBDA of an accumulator and each element.",
        category: FunctionCategory::Array,
        parameters: &[
            ParameterInfo { name: "initial_value", description: "The accumulator's starting value.", optional: true, repeatable: false },
            ParameterInfo { name: "array", description: "The array or range to fold.", optional: false, repeatable: false },
            ParameterInfo { name: "lambda", description: "A LAMBDA(accumulator, value) returning the new accumulator.", optional: false, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "SCAN",
        signature: "SCAN([initial_value], array, lambda)",
        description: "Fold an array with a LAMBDA and return every intermediate value. The result spills.",
        category: FunctionCategory::Array,
        parameters: &[
            ParameterInfo { name: "initial_value", description: "The accumulator's starting value.", optional: true, repeatable: false },
            ParameterInfo { name: "array", description: "The array or range to scan.", optional: false, repeatable: false },
            ParameterInfo { name: "lambda", description: "A LAMBDA(accumulator, value) returning the new accumulator.", optional: false, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "BYROW",
        signature: "BYROW(array, lambda)",
        description: "Apply a LAMBDA to each row of an array, giving one value per row. The result spills.",
        category: FunctionCategory::Array,
        parameters: &[
            ParameterInfo { name: "array", description: "The array or range.", optional: false, repeatable: false },
            ParameterInfo { name: "lambda", description: "A LAMBDA with one parameter, the row.", optional: false, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "BYCOL",
        signature: "BYCOL(array, lambda)",
        description: "Apply a LAMBDA to each column of an array, giving one value per column. The result spills.",
        category: FunctionCategory::Array,
        parameters: &[
            ParameterInfo { name: "array", description: "The array or range.", optional: false, repeatable: false },
            ParameterInfo { name: "lambda", description: "A LAMBDA with one parameter, the column.", optional: false, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "ARRAYFORMULA",
        signature: "ARRAYFORMULA(array_formula)",
        description: "Evaluate a formula over ranges and spill the result (Google Sheets). Formulas here already do this, so it returns its argument's value.",
        category: FunctionCategory::Array,
        parameters: &[
            ParameterInfo { name: "array_formula", description: "A formula, range or array.", optional: false, repeatable: false },
        ],
    },    FunctionInfo {
        name: "ADD",
        signature: "ADD(value1, value2)",
        description: "Add two numbers: the + operator as a function (Google Sheets).",
        category: FunctionCategory::Math,
        parameters: &[
            ParameterInfo { name: "value1", description: "The first value.", optional: false, repeatable: false },
            ParameterInfo { name: "value2", description: "The second value.", optional: false, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "MINUS",
        signature: "MINUS(value1, value2)",
        description: "Subtract one number from another: the - operator as a function (Google Sheets).",
        category: FunctionCategory::Math,
        parameters: &[
            ParameterInfo { name: "value1", description: "The first value.", optional: false, repeatable: false },
            ParameterInfo { name: "value2", description: "The second value.", optional: false, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "MULTIPLY",
        signature: "MULTIPLY(value1, value2)",
        description: "Multiply two numbers: the * operator as a function (Google Sheets).",
        category: FunctionCategory::Math,
        parameters: &[
            ParameterInfo { name: "value1", description: "The first value.", optional: false, repeatable: false },
            ParameterInfo { name: "value2", description: "The second value.", optional: false, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "DIVIDE",
        signature: "DIVIDE(value1, value2)",
        description: "Divide one number by another: the / operator as a function (Google Sheets).",
        category: FunctionCategory::Math,
        parameters: &[
            ParameterInfo { name: "value1", description: "The first value.", optional: false, repeatable: false },
            ParameterInfo { name: "value2", description: "The second value.", optional: false, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "EQ",
        signature: "EQ(value1, value2)",
        description: "TRUE if two values are equal: the = operator as a function (Google Sheets).",
        category: FunctionCategory::Logical,
        parameters: &[
            ParameterInfo { name: "value1", description: "The first value.", optional: false, repeatable: false },
            ParameterInfo { name: "value2", description: "The second value.", optional: false, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "NE",
        signature: "NE(value1, value2)",
        description: "TRUE if two values differ: the <> operator as a function (Google Sheets).",
        category: FunctionCategory::Logical,
        parameters: &[
            ParameterInfo { name: "value1", description: "The first value.", optional: false, repeatable: false },
            ParameterInfo { name: "value2", description: "The second value.", optional: false, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "GT",
        signature: "GT(value1, value2)",
        description: "TRUE if the first value is greater: the > operator as a function (Google Sheets).",
        category: FunctionCategory::Logical,
        parameters: &[
            ParameterInfo { name: "value1", description: "The first value.", optional: false, repeatable: false },
            ParameterInfo { name: "value2", description: "The second value.", optional: false, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "GTE",
        signature: "GTE(value1, value2)",
        description: "TRUE if the first value is greater or equal: the >= operator as a function (Google Sheets).",
        category: FunctionCategory::Logical,
        parameters: &[
            ParameterInfo { name: "value1", description: "The first value.", optional: false, repeatable: false },
            ParameterInfo { name: "value2", description: "The second value.", optional: false, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "LT",
        signature: "LT(value1, value2)",
        description: "TRUE if the first value is less: the < operator as a function (Google Sheets).",
        category: FunctionCategory::Logical,
        parameters: &[
            ParameterInfo { name: "value1", description: "The first value.", optional: false, repeatable: false },
            ParameterInfo { name: "value2", description: "The second value.", optional: false, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "LTE",
        signature: "LTE(value1, value2)",
        description: "TRUE if the first value is less or equal: the <= operator as a function (Google Sheets).",
        category: FunctionCategory::Logical,
        parameters: &[
            ParameterInfo { name: "value1", description: "The first value.", optional: false, repeatable: false },
            ParameterInfo { name: "value2", description: "The second value.", optional: false, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "UMINUS",
        signature: "UMINUS(value)",
        description: "A number with its sign reversed: -value as a function (Google Sheets).",
        category: FunctionCategory::Math,
        parameters: &[
            ParameterInfo { name: "value", description: "The number.", optional: false, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "UPLUS",
        signature: "UPLUS(value)",
        description: "The value unchanged: +value as a function (Google Sheets).",
        category: FunctionCategory::Math,
        parameters: &[
            ParameterInfo { name: "value", description: "Any value.", optional: false, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "UNARY_PERCENT",
        signature: "UNARY_PERCENT(percentage)",
        description: "A number divided by 100: value% as a function (Google Sheets).",
        category: FunctionCategory::Math,
        parameters: &[
            ParameterInfo { name: "percentage", description: "The number to read as a percentage.", optional: false, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "TO_TEXT",
        signature: "TO_TEXT(value)",
        description: "A value as text. Numbers read as they would in General format (Google Sheets).",
        category: FunctionCategory::Text,
        parameters: &[
            ParameterInfo { name: "value", description: "The value to convert.", optional: false, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "TO_DATE",
        signature: "TO_DATE(value)",
        description: "Mark a number as a date (Google Sheets). The value is unchanged; anything that isn't a number comes back as it is.",
        category: FunctionCategory::DateTime,
        parameters: &[
            ParameterInfo { name: "value", description: "The number.", optional: false, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "TO_PERCENT",
        signature: "TO_PERCENT(value)",
        description: "Mark a number as a percentage (Google Sheets). The value is unchanged; anything that isn't a number comes back as it is.",
        category: FunctionCategory::Math,
        parameters: &[
            ParameterInfo { name: "value", description: "The number.", optional: false, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "TO_DOLLARS",
        signature: "TO_DOLLARS(value)",
        description: "Mark a number as a dollar amount (Google Sheets). The value is unchanged; anything that isn't a number comes back as it is.",
        category: FunctionCategory::Math,
        parameters: &[
            ParameterInfo { name: "value", description: "The number.", optional: false, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "TO_PURE_NUMBER",
        signature: "TO_PURE_NUMBER(value)",
        description: "A number without its date, percent or currency meaning (Google Sheets). Anything that isn't a number comes back as it is.",
        category: FunctionCategory::Math,
        parameters: &[
            ParameterInfo { name: "value", description: "The number.", optional: false, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "ISBETWEEN",
        signature: "ISBETWEEN(value, lower, upper, [lower_inclusive], [upper_inclusive])",
        description: "TRUE if a value lies between two others (Google Sheets).",
        category: FunctionCategory::Logical,
        parameters: &[
            ParameterInfo { name: "value", description: "The value to test.", optional: false, repeatable: false },
            ParameterInfo { name: "lower", description: "The lower bound.", optional: false, repeatable: false },
            ParameterInfo { name: "upper", description: "The upper bound.", optional: false, repeatable: false },
            ParameterInfo { name: "lower_inclusive", description: "TRUE or omitted includes the lower bound itself; FALSE excludes it.", optional: true, repeatable: false },
            ParameterInfo { name: "upper_inclusive", description: "TRUE or omitted includes the upper bound itself; FALSE excludes it.", optional: true, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "ISEMAIL",
        signature: "ISEMAIL(value)",
        description: "TRUE if a value is text shaped like an email address (Google Sheets).",
        category: FunctionCategory::Logical,
        parameters: &[
            ParameterInfo { name: "value", description: "The value to test.", optional: false, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "ISURL",
        signature: "ISURL(value)",
        description: "TRUE if a value is text shaped like a web address (Google Sheets).",
        category: FunctionCategory::Logical,
        parameters: &[
            ParameterInfo { name: "value", description: "The value to test.", optional: false, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "EPOCHTODATE",
        signature: "EPOCHTODATE(timestamp, [unit])",
        description: "A Unix timestamp as a UTC date and time (Google Sheets).",
        category: FunctionCategory::DateTime,
        parameters: &[
            ParameterInfo { name: "timestamp", description: "Time since 1970-01-01 00:00 UTC.", optional: false, repeatable: false },
            ParameterInfo { name: "unit", description: "1 or omitted for seconds, 2 for milliseconds, 3 for microseconds.", optional: true, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "JOIN",
        signature: "JOIN(delimiter, value_or_array1, [value_or_array2, ...])",
        description: "Join values with a delimiter, blanks included (Google Sheets). Each array must be one row or column.",
        category: FunctionCategory::Text,
        parameters: &[
            ParameterInfo { name: "delimiter", description: "The text between values.", optional: false, repeatable: false },
            ParameterInfo { name: "value_or_array", description: "A value, or a single row or column of values.", optional: false, repeatable: true },
        ],
    },
    FunctionInfo {
        name: "SORTN",
        signature: "SORTN(range, [n], [display_ties_mode], [sort_column, is_ascending, ...])",
        description: "The first n rows of a range after sorting (Google Sheets). The result spills.",
        category: FunctionCategory::Array,
        parameters: &[
            ParameterInfo { name: "range", description: "The rows to sort.", optional: false, repeatable: false },
            ParameterInfo { name: "n", description: "How many rows. Default 1.", optional: true, repeatable: false },
            ParameterInfo { name: "display_ties_mode", description: "0 or omitted: exactly n rows. 1: also rows tied with the nth. 2: drop duplicates first. 3: the first n distinct rows with all their duplicates.", optional: true, repeatable: false },
            ParameterInfo { name: "sort_column", description: "A column number in range, or a column as tall as range. Default: every column, left to right.", optional: true, repeatable: true },
            ParameterInfo { name: "is_ascending", description: "TRUE or omitted sorts ascending; FALSE descending.", optional: true, repeatable: true },
        ],
    },
    FunctionInfo {
        name: "QUERY",
        signature: "QUERY(data, query, [headers])",
        description: "Runs a Google Visualization query over a range or array (Google Sheets): select, where, group by, pivot, order by, limit, offset and label. The result spills.",
        category: FunctionCategory::Array,
        parameters: &[
            ParameterInfo { name: "data", description: "The range or array to query. Name a range's columns by their letters (\"select B\"); an array's as Col1, Col2.", optional: false, repeatable: false },
            ParameterInfo { name: "query", description: "The query, e.g. \"select A, sum(C) where B > 10 group by A order by sum(C) desc\".", optional: false, repeatable: false },
            ParameterInfo { name: "headers", description: "How many header rows data has. Omitted: guessed from the first row.", optional: true, repeatable: false },
        ],
    },
    FunctionInfo {
        name: "FLATTEN",
        signature: "FLATTEN(range1, [range2, ...])",
        description: "Every value of one or more ranges, row by row, as one column (Google Sheets). The result spills.",
        category: FunctionCategory::Array,
        parameters: &[
            ParameterInfo { name: "range", description: "A range, array or value.", optional: false, repeatable: true },
        ],
    },
    FunctionInfo {
        name: "ARRAY_CONSTRAIN",
        signature: "ARRAY_CONSTRAIN(input_range, num_rows, num_cols)",
        description: "The top-left part of an array, at most num_rows by num_cols (Google Sheets). The result spills.",
        category: FunctionCategory::Array,
        parameters: &[
            ParameterInfo { name: "input_range", description: "The range or array.", optional: false, repeatable: false },
            ParameterInfo { name: "num_rows", description: "How many rows to keep.", optional: false, repeatable: false },
            ParameterInfo { name: "num_cols", description: "How many columns to keep.", optional: false, repeatable: false },
        ],
    },
];

// ============================================================================
// Helper Functions
// ============================================================================

/// Look up a function by name (case-insensitive)
pub fn get_function(name: &str) -> Option<&'static FunctionInfo> {
    let upper = name.to_ascii_uppercase();
    FUNCTIONS.iter().find(|f| f.name == upper)
}

/// Get all functions matching a prefix (for autocomplete)
pub fn get_functions_by_prefix(prefix: &str) -> Vec<&'static FunctionInfo> {
    let upper = prefix.to_ascii_uppercase();
    FUNCTIONS.iter()
        .filter(|f| f.name.starts_with(&upper))
        .collect()
}

/// Convert char index to byte offset
pub fn char_index_to_byte_offset(s: &str, char_idx: usize) -> usize {
    s.char_indices()
        .nth(char_idx)
        .map(|(i, _)| i)
        .unwrap_or(s.len())
}

/// Convert byte offset to char index
pub fn byte_to_char(s: &str, byte_idx: usize) -> usize {
    s[..byte_idx.min(s.len())].chars().count()
}

// ============================================================================
// Context Analyzer
// ============================================================================

/// Internal token for the analyzer (with char-based spans)
#[derive(Debug, Clone)]
struct AnalyzerToken {
    kind: AnalyzerTokenKind,
    start: usize,  // Char index
    end: usize,    // Char index (exclusive)
    text: String,
}

#[derive(Debug, Clone, Copy, PartialEq)]
enum AnalyzerTokenKind {
    Equals,
    Identifier,
    Number,
    String,
    CellRef,
    Operator,
    Comparison,
    LParen,
    RParen,
    Comma,
    Colon,
    Whitespace,
    Bang,         // '!' for sheet references
    SheetPrefix,  // Quoted sheet name like 'Sheet Name'
    StructuredRef, // Keep Table selectors intact for completion and diagnostics
    Unknown,
}

/// Keep selectors (including partial input) together so their column names,
/// commas and parentheses cannot trigger function completion/signature help.
fn structured_selector_end(chars: &[char], start: usize) -> usize {
    let mut depth = 0;
    let mut i = start;
    while i < chars.len() {
        if chars[i] == '\'' && chars.get(i + 1).is_some_and(|c| matches!(c, '[' | ']' | '#' | '@' | '\'')) {
            i += 2;
            continue;
        }
        match chars[i] {
            '[' => depth += 1,
            ']' => {
                depth -= 1;
                if depth == 0 { return i + 1; }
            }
            _ => {}
        }
        i += 1;
    }
    i
}

/// Tokenize formula for analysis (produces char-indexed spans)
fn tokenize_for_analysis(formula: &str) -> Vec<AnalyzerToken> {
    let mut tokens = Vec::new();
    let chars: Vec<char> = formula.chars().collect();
    let mut i = 0;

    while i < chars.len() {
        let start = i;
        let c = chars[i];

        match c {
            '[' => {
                i = structured_selector_end(&chars, i);
                tokens.push(AnalyzerToken {
                    kind: AnalyzerTokenKind::StructuredRef,
                    start,
                    end: i,
                    text: chars[start..i].iter().collect(),
                });
            }
            '=' if i == 0 => {
                tokens.push(AnalyzerToken {
                    kind: AnalyzerTokenKind::Equals,
                    start,
                    end: i + 1,
                    text: "=".to_string(),
                });
                i += 1;
            }
            ' ' | '\t' => {
                // Collect whitespace
                while i < chars.len() && (chars[i] == ' ' || chars[i] == '\t') {
                    i += 1;
                }
                tokens.push(AnalyzerToken {
                    kind: AnalyzerTokenKind::Whitespace,
                    start,
                    end: i,
                    text: chars[start..i].iter().collect(),
                });
            }
            '+' | '*' | '/' | '&' => {
                tokens.push(AnalyzerToken {
                    kind: AnalyzerTokenKind::Operator,
                    start,
                    end: i + 1,
                    text: c.to_string(),
                });
                i += 1;
            }
            '-' => {
                // Could be operator or unary minus - classify based on previous token
                let is_unary = tokens.iter().rev()
                    .find(|t| t.kind != AnalyzerTokenKind::Whitespace)
                    .map(|t| matches!(t.kind,
                        AnalyzerTokenKind::Equals |
                        AnalyzerTokenKind::LParen |
                        AnalyzerTokenKind::Comma |
                        AnalyzerTokenKind::Operator |
                        AnalyzerTokenKind::Comparison
                    ))
                    .unwrap_or(true);

                tokens.push(AnalyzerToken {
                    kind: if is_unary { AnalyzerTokenKind::Operator } else { AnalyzerTokenKind::Operator },
                    start,
                    end: i + 1,
                    text: "-".to_string(),
                });
                i += 1;
            }
            '<' => {
                i += 1;
                if i < chars.len() && (chars[i] == '=' || chars[i] == '>') {
                    let text: String = chars[start..=i].iter().collect();
                    tokens.push(AnalyzerToken {
                        kind: AnalyzerTokenKind::Comparison,
                        start,
                        end: i + 1,
                        text,
                    });
                    i += 1;
                } else {
                    tokens.push(AnalyzerToken {
                        kind: AnalyzerTokenKind::Comparison,
                        start,
                        end: i,
                        text: "<".to_string(),
                    });
                }
            }
            '>' => {
                i += 1;
                if i < chars.len() && chars[i] == '=' {
                    tokens.push(AnalyzerToken {
                        kind: AnalyzerTokenKind::Comparison,
                        start,
                        end: i + 1,
                        text: ">=".to_string(),
                    });
                    i += 1;
                } else {
                    tokens.push(AnalyzerToken {
                        kind: AnalyzerTokenKind::Comparison,
                        start,
                        end: i,
                        text: ">".to_string(),
                    });
                }
            }
            '=' if i > 0 => {
                tokens.push(AnalyzerToken {
                    kind: AnalyzerTokenKind::Comparison,
                    start,
                    end: i + 1,
                    text: "=".to_string(),
                });
                i += 1;
            }
            '(' => {
                tokens.push(AnalyzerToken {
                    kind: AnalyzerTokenKind::LParen,
                    start,
                    end: i + 1,
                    text: "(".to_string(),
                });
                i += 1;
            }
            ')' => {
                tokens.push(AnalyzerToken {
                    kind: AnalyzerTokenKind::RParen,
                    start,
                    end: i + 1,
                    text: ")".to_string(),
                });
                i += 1;
            }
            ',' => {
                tokens.push(AnalyzerToken {
                    kind: AnalyzerTokenKind::Comma,
                    start,
                    end: i + 1,
                    text: ",".to_string(),
                });
                i += 1;
            }
            ':' => {
                tokens.push(AnalyzerToken {
                    kind: AnalyzerTokenKind::Colon,
                    start,
                    end: i + 1,
                    text: ":".to_string(),
                });
                i += 1;
            }
            '"' => {
                // String literal
                i += 1;
                while i < chars.len() && chars[i] != '"' {
                    i += 1;
                }
                if i < chars.len() {
                    i += 1; // Include closing quote
                }
                tokens.push(AnalyzerToken {
                    kind: AnalyzerTokenKind::String,
                    start,
                    end: i,
                    text: chars[start..i].iter().collect(),
                });
            }
            '\'' => {
                // Quoted sheet name like 'Sheet Name' (must be followed by !)
                i += 1;
                while i < chars.len() && chars[i] != '\'' {
                    i += 1;
                }
                if i < chars.len() {
                    i += 1; // Include closing quote
                }
                tokens.push(AnalyzerToken {
                    kind: AnalyzerTokenKind::SheetPrefix,
                    start,
                    end: i,
                    text: chars[start..i].iter().collect(),
                });
            }
            '!' => {
                // Sheet reference delimiter
                tokens.push(AnalyzerToken {
                    kind: AnalyzerTokenKind::Bang,
                    start,
                    end: i + 1,
                    text: "!".to_string(),
                });
                i += 1;
            }
            '0'..='9' | '.' => {
                // Number
                while i < chars.len() && (chars[i].is_ascii_digit() || chars[i] == '.') {
                    i += 1;
                }
                tokens.push(AnalyzerToken {
                    kind: AnalyzerTokenKind::Number,
                    start,
                    end: i,
                    text: chars[start..i].iter().collect(),
                });
            }
            'A'..='Z' | 'a'..='z' | '_' | '$' => {
                // Identifier or cell reference
                while i < chars.len() && (chars[i].is_ascii_alphanumeric() || chars[i] == '_' || chars[i] == '$') {
                    i += 1;
                }
                let structured = chars.get(i) == Some(&'[');
                if structured { i = structured_selector_end(&chars, i); }
                let text: String = chars[start..i].iter().collect();

                // Determine if it's a cell reference
                let kind = if structured {
                    AnalyzerTokenKind::StructuredRef
                } else if is_cell_ref(&text) {
                    AnalyzerTokenKind::CellRef
                } else {
                    AnalyzerTokenKind::Identifier
                };

                tokens.push(AnalyzerToken {
                    kind,
                    start,
                    end: i,
                    text,
                });
            }
            _ => {
                tokens.push(AnalyzerToken {
                    kind: AnalyzerTokenKind::Unknown,
                    start,
                    end: i + 1,
                    text: c.to_string(),
                });
                i += 1;
            }
        }
    }

    tokens
}

/// Check if a string is a cell reference (e.g., A1, $B$2, AA10)
fn is_cell_ref(s: &str) -> bool {
    let s = s.to_ascii_uppercase();
    let chars: Vec<char> = s.chars().collect();
    let mut i = 0;

    // Skip leading $
    if i < chars.len() && chars[i] == '$' {
        i += 1;
    }

    // Need at least one letter
    if i >= chars.len() || !chars[i].is_ascii_uppercase() {
        return false;
    }

    // Collect letters
    while i < chars.len() && chars[i].is_ascii_uppercase() {
        i += 1;
    }

    // Skip $ before row
    if i < chars.len() && chars[i] == '$' {
        i += 1;
    }

    // Need at least one digit
    if i >= chars.len() || !chars[i].is_ascii_digit() {
        return false;
    }

    // Rest must be digits
    while i < chars.len() {
        if !chars[i].is_ascii_digit() {
            return false;
        }
        i += 1;
    }

    true
}

/// Analyze formula at cursor position
///
/// This is the single source of truth for all formula UI features.
pub fn analyze(formula: &str, cursor: usize) -> FormulaContext {
    let cursor = cursor.min(formula.chars().count());
    let tokens = tokenize_for_analysis(formula);

    // Find token at cursor
    let token_at_cursor = tokens.iter()
        .find(|t| t.start <= cursor && cursor <= t.end)
        .or_else(|| tokens.last())
        .cloned();

    // Determine mode based on context
    let mode = determine_mode(&tokens, cursor, &token_at_cursor);

    // Find current function and arg index
    let (current_function, current_arg_index, paren_depth) = find_function_context(&tokens, cursor);

    // Compute replace range
    let replace_range = compute_replace_range(&tokens, cursor, &mode);

    // Extract identifier text for autocomplete filtering
    let identifier_text = token_at_cursor.as_ref()
        .filter(|t| matches!(t.kind, AnalyzerTokenKind::Identifier))
        .map(|t| t.text.clone());

    // Build primary span
    let primary_span = token_at_cursor.as_ref()
        .filter(|t| !matches!(t.kind, AnalyzerTokenKind::Whitespace | AnalyzerTokenKind::Equals))
        .map(|t| t.start..t.end);

    // Convert token to TokenSpan
    let token_span = token_at_cursor.map(|t| TokenSpan {
        token_type: match t.kind {
            AnalyzerTokenKind::Identifier => {
                if get_function(&t.text).is_some() {
                    TokenType::Function
                } else {
                    TokenType::NamedRange // Or could be partial function name
                }
            }
            AnalyzerTokenKind::CellRef => TokenType::CellRef,
            AnalyzerTokenKind::StructuredRef => TokenType::StructuredRef,
            AnalyzerTokenKind::Number => TokenType::Number,
            AnalyzerTokenKind::String => TokenType::String,
            AnalyzerTokenKind::SheetPrefix => TokenType::String, // Treat quoted sheet names like strings for highlighting
            AnalyzerTokenKind::Operator => TokenType::Operator,
            AnalyzerTokenKind::Comparison => TokenType::Comparison,
            AnalyzerTokenKind::LParen | AnalyzerTokenKind::RParen => TokenType::Paren,
            AnalyzerTokenKind::Comma => TokenType::Comma,
            AnalyzerTokenKind::Colon => TokenType::Colon,
            AnalyzerTokenKind::Bang => TokenType::Bang,
            AnalyzerTokenKind::Whitespace => TokenType::Whitespace,
            _ => TokenType::Error,
        },
        range: t.start..t.end,
        text: t.text,
    });

    FormulaContext {
        mode,
        cursor,
        current_function,
        current_arg_index,
        token_at_cursor: token_span,
        primary_span,
        replace_range,
        paren_depth,
        identifier_text,
    }
}

fn determine_mode(tokens: &[AnalyzerToken], cursor: usize, token_at_cursor: &Option<AnalyzerToken>) -> FormulaEditMode {
    // Special case: empty formula or just "="
    if tokens.is_empty() {
        return FormulaEditMode::Start;
    }

    if tokens.len() == 1 && tokens[0].kind == AnalyzerTokenKind::Equals {
        return FormulaEditMode::Start;
    }

    // Check cursor position relative to token
    if let Some(token) = token_at_cursor {
        match token.kind {
            AnalyzerTokenKind::String => return FormulaEditMode::String,
            AnalyzerTokenKind::Number => return FormulaEditMode::Number,
            AnalyzerTokenKind::CellRef => return FormulaEditMode::Reference,
            AnalyzerTokenKind::StructuredRef => return FormulaEditMode::Complete,
            AnalyzerTokenKind::Identifier => return FormulaEditMode::Identifier,
            AnalyzerTokenKind::Operator | AnalyzerTokenKind::Comparison => return FormulaEditMode::Operator,
            AnalyzerTokenKind::RParen => return FormulaEditMode::Complete,
            AnalyzerTokenKind::LParen | AnalyzerTokenKind::Comma => {
                // Check if we're right after it (new operand position)
                if cursor > token.start {
                    return FormulaEditMode::ArgList;
                }
            }
            _ => {}
        }
    }

    // Check what's before cursor
    let prev_token = tokens.iter()
        .filter(|t| t.kind != AnalyzerTokenKind::Whitespace)
        .filter(|t| t.end <= cursor)
        .last();

    match prev_token.map(|t| t.kind) {
        Some(AnalyzerTokenKind::Equals) => FormulaEditMode::Start,
        Some(AnalyzerTokenKind::LParen) | Some(AnalyzerTokenKind::Comma) => FormulaEditMode::ArgList,
        Some(AnalyzerTokenKind::Operator) | Some(AnalyzerTokenKind::Comparison) => FormulaEditMode::Operator,
        Some(AnalyzerTokenKind::RParen | AnalyzerTokenKind::StructuredRef) => FormulaEditMode::Complete,
        Some(AnalyzerTokenKind::Number) | Some(AnalyzerTokenKind::CellRef) => FormulaEditMode::Complete,
        Some(AnalyzerTokenKind::Identifier) => {
            // After identifier: could be complete or waiting for (
            FormulaEditMode::Complete
        }
        _ => FormulaEditMode::Start,
    }
}

fn find_function_context(tokens: &[AnalyzerToken], cursor: usize) -> (Option<&'static FunctionInfo>, Option<usize>, usize) {
    let mut paren_depth = 0;
    let mut function_stack: Vec<(&'static FunctionInfo, usize, usize)> = Vec::new(); // (func, arg_idx, start_pos)

    for (idx, token) in tokens.iter().enumerate() {
        if token.start > cursor {
            break;
        }

        match token.kind {
            AnalyzerTokenKind::LParen => {
                // Check if previous non-whitespace token is an identifier
                let prev = tokens[..idx].iter()
                    .filter(|t| t.kind != AnalyzerTokenKind::Whitespace)
                    .last();

                if let Some(prev_tok) = prev {
                    if prev_tok.kind == AnalyzerTokenKind::Identifier {
                        if let Some(func) = get_function(&prev_tok.text) {
                            function_stack.push((func, 0, token.start));
                        }
                    }
                }
                paren_depth += 1;
            }
            AnalyzerTokenKind::RParen => {
                if !function_stack.is_empty() && token.end <= cursor {
                    function_stack.pop();
                }
                if paren_depth > 0 {
                    paren_depth -= 1;
                }
            }
            AnalyzerTokenKind::Comma => {
                if let Some((_, arg_idx, _)) = function_stack.last_mut() {
                    if token.end <= cursor {
                        *arg_idx += 1;
                    }
                }
            }
            _ => {}
        }
    }

    // Return innermost function at cursor
    if let Some((func, arg_idx, _)) = function_stack.last() {
        (Some(*func), Some(*arg_idx), paren_depth)
    } else {
        (None, None, paren_depth)
    }
}

fn compute_replace_range(tokens: &[AnalyzerToken], cursor: usize, mode: &FormulaEditMode) -> Range<usize> {
    match mode {
        FormulaEditMode::Start | FormulaEditMode::Operator | FormulaEditMode::ArgList => {
            cursor..cursor
        }
        FormulaEditMode::Identifier => {
            // Find the identifier token containing cursor
            if let Some(token) = tokens.iter().find(|t| t.kind == AnalyzerTokenKind::Identifier && t.start <= cursor && cursor <= t.end) {
                token.start..token.end
            } else {
                cursor..cursor
            }
        }
        _ => cursor..cursor,
    }
}

// ============================================================================
// Error Detection
// ============================================================================

/// Error severity for the error banner
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum DiagnosticKind {
    /// Always show (after debounce) - user made a definite mistake
    Hard,
    /// Don't show - user is likely still typing
    Transient,
}

/// A diagnostic message
#[derive(Debug, Clone)]
pub struct Diagnostic {
    pub kind: DiagnosticKind,
    pub message: String,
    pub span: Option<Range<usize>>,
}

/// Check formula for errors.
/// `custom_fn_names` allows suppressing "Unknown function" for user-defined functions.
pub fn check_errors(formula: &str, cursor: usize, custom_fn_names: &[&str]) -> Option<Diagnostic> {
    let cursor = cursor.min(formula.chars().count());
    let formula_len = formula.chars().count();
    let tokens = tokenize_for_analysis(formula);
    let at_end = cursor >= formula_len;

    // Check for unknown tokens
    for token in &tokens {
        if token.kind == AnalyzerTokenKind::Unknown {
            return Some(Diagnostic {
                kind: DiagnosticKind::Hard,
                message: format!("Invalid character: '{}'", token.text),
                span: Some(token.start..token.end),
            });
        }
    }

    // Check for unknown functions
    for token in &tokens {
        if token.kind == AnalyzerTokenKind::Identifier {
            // Check if followed by (
            let next = tokens.iter()
                .filter(|t| t.kind != AnalyzerTokenKind::Whitespace)
                .find(|t| t.start >= token.end);

            if let Some(next_tok) = next {
                if next_tok.kind == AnalyzerTokenKind::LParen {
                    let upper = token.text.to_uppercase();
                    let is_known = get_function(&token.text).is_some()
                        || custom_fn_names.iter().any(|n| n.eq_ignore_ascii_case(&upper));
                    if !is_known {
                        return Some(Diagnostic {
                            kind: DiagnosticKind::Hard,
                            message: format!("Unknown function: {}", upper),
                            span: Some(token.start..token.end),
                        });
                    }
                }
            }
        }
    }

    // Check for unmatched parentheses
    let mut depth = 0;
    for token in &tokens {
        match token.kind {
            AnalyzerTokenKind::LParen => depth += 1,
            AnalyzerTokenKind::RParen => {
                if depth == 0 {
                    return Some(Diagnostic {
                        kind: DiagnosticKind::Hard,
                        message: "Unexpected closing parenthesis".to_string(),
                        span: Some(token.start..token.end),
                    });
                }
                depth -= 1;
            }
            _ => {}
        }
    }

    if depth > 0 {
        let kind = if at_end { DiagnosticKind::Transient } else { DiagnosticKind::Hard };
        return Some(Diagnostic {
            kind,
            message: "Missing closing parenthesis".to_string(),
            span: None,
        });
    }

    // Check for trailing operators
    let last_meaningful = tokens.iter()
        .filter(|t| !matches!(t.kind, AnalyzerTokenKind::Whitespace))
        .last();

    if let Some(last) = last_meaningful {
        if matches!(last.kind, AnalyzerTokenKind::Operator | AnalyzerTokenKind::Comparison) {
            let kind = if at_end { DiagnosticKind::Transient } else { DiagnosticKind::Hard };
            return Some(Diagnostic {
                kind,
                message: "Expected operand after operator".to_string(),
                span: Some(last.start..last.end),
            });
        }
    }

    None
}

// ============================================================================
// Tokenize for Highlighting
// ============================================================================

/// Tokenize formula and return spans for syntax highlighting
pub fn tokenize_for_highlight(formula: &str) -> Vec<(Range<usize>, TokenType)> {
    let tokens = tokenize_for_analysis(formula);

    tokens.into_iter()
        .filter(|t| t.kind != AnalyzerTokenKind::Whitespace)
        .map(|t| {
            let token_type = match t.kind {
                AnalyzerTokenKind::Equals => TokenType::Operator,
                AnalyzerTokenKind::Identifier => {
                    let upper = t.text.to_ascii_uppercase();
                    if upper == "TRUE" || upper == "FALSE" {
                        TokenType::Boolean
                    } else if get_function(&t.text).is_some() {
                        TokenType::Function
                    } else {
                        TokenType::NamedRange
                    }
                }
                AnalyzerTokenKind::Number => TokenType::Number,
                AnalyzerTokenKind::String => TokenType::String,
                AnalyzerTokenKind::SheetPrefix => TokenType::String, // Quoted sheet names
                AnalyzerTokenKind::CellRef => TokenType::CellRef,
                AnalyzerTokenKind::StructuredRef => TokenType::StructuredRef,
                AnalyzerTokenKind::Operator => TokenType::Operator,
                AnalyzerTokenKind::Comparison => TokenType::Comparison,
                AnalyzerTokenKind::LParen | AnalyzerTokenKind::RParen => TokenType::Paren,
                AnalyzerTokenKind::Comma => TokenType::Comma,
                AnalyzerTokenKind::Colon => TokenType::Colon,
                AnalyzerTokenKind::Bang => TokenType::Bang,
                _ => TokenType::Error,
            };
            (t.start..t.end, token_type)
        })
        .collect()
}

// ============================================================================
// Tests
// ============================================================================

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn structured_references_do_not_offer_function_completion_or_false_errors() {
        for formula in ["=[@Qty]*[@Price]", "=Sales[Amount]", "=Sales[[#Headers],[Amount]]", "=[@[Unit Price]]", "=[Cost']USD]", "=Sales[SUM(a,b)]"] {
            let end = formula.chars().count();
            let ctx = analyze(formula, end);
            assert_eq!(ctx.mode, FormulaEditMode::Complete, "{formula}");
            assert!(ctx.identifier_text.is_none());
            assert!(check_errors(formula, end, &[]).is_none(), "{formula}");
            assert!(!tokenize_for_highlight(formula).iter().any(|(_, kind)| *kind == TokenType::Error));
        }
        let partial = "=SUM(Sales[[#Headers],[Am";
        let ctx = analyze(partial, partial.chars().count());
        assert_eq!(ctx.mode, FormulaEditMode::Complete);
        assert_eq!(ctx.current_arg_index, Some(0));
        assert_eq!(check_errors(partial, partial.chars().count(), &[]).unwrap().kind, DiagnosticKind::Transient);
        let unicode = "=[@[金額]]";
        assert_eq!(analyze(unicode, unicode.chars().count()).primary_span, Some(1..unicode.chars().count()));
    }

    #[test]
    fn test_analyze_start() {
        let ctx = analyze("=", 1);
        assert_eq!(ctx.mode, FormulaEditMode::Start);
    }

    #[test]
    fn test_analyze_identifier() {
        let ctx = analyze("=SU", 3);
        assert_eq!(ctx.mode, FormulaEditMode::Identifier);
        assert_eq!(ctx.identifier_text, Some("SU".to_string()));
    }

    #[test]
    fn test_analyze_identifier_lowercase() {
        let ctx = analyze("=su", 3);
        assert_eq!(ctx.mode, FormulaEditMode::Identifier);
        assert_eq!(ctx.identifier_text, Some("su".to_string()));
        // Should match SUM when looking up functions
        let funcs = get_functions_by_prefix("su");
        assert!(!funcs.is_empty());
        assert!(funcs.iter().any(|f| f.name == "SUM"));
    }

    #[test]
    fn test_analyze_string() {
        let ctx = analyze("=\"hello\"", 5);
        assert_eq!(ctx.mode, FormulaEditMode::String);
    }

    #[test]
    fn test_analyze_function_context() {
        let ctx = analyze("=SUM(A1,", 8);
        assert!(ctx.current_function.is_some());
        assert_eq!(ctx.current_function.unwrap().name, "SUM");
        assert_eq!(ctx.current_arg_index, Some(1));
    }

    #[test]
    fn test_analyze_nested_function() {
        let ctx = analyze("=IF(SUM(", 8);
        assert!(ctx.current_function.is_some());
        assert_eq!(ctx.current_function.unwrap().name, "SUM");
        assert_eq!(ctx.current_arg_index, Some(0));
    }

    #[test]
    fn test_is_cell_ref() {
        assert!(is_cell_ref("A1"));
        assert!(is_cell_ref("$A$1"));
        assert!(is_cell_ref("AA10"));
        assert!(is_cell_ref("$AA$100"));
        assert!(!is_cell_ref("SUM"));
        assert!(!is_cell_ref("A"));
        assert!(!is_cell_ref("1A"));
    }

    #[test]
    fn test_check_errors_unmatched_paren() {
        let diag = check_errors("=SUM(A1", 7, &[]);
        assert!(diag.is_some());
        let d = diag.unwrap();
        assert_eq!(d.kind, DiagnosticKind::Transient); // At end
        assert!(d.message.contains("parenthesis"));
    }

    #[test]
    fn test_check_errors_unknown_function() {
        let diag = check_errors("=SUMM(A1)", 5, &[]);
        assert!(diag.is_some());
        let d = diag.unwrap();
        assert_eq!(d.kind, DiagnosticKind::Hard);
        assert!(d.message.contains("SUMM"));
    }

    #[test]
    fn test_get_functions_by_prefix() {
        let funcs = get_functions_by_prefix("SU");
        assert!(funcs.iter().any(|f| f.name == "SUM"));
        assert!(funcs.iter().any(|f| f.name == "SUMIF"));
        assert!(funcs.iter().any(|f| f.name == "SUBSTITUTE"));
    }

    // =========================================================================
    // Regression tests for formula reference highlighting (Phase 2.1)
    // =========================================================================

    #[test]
    fn test_unicode_sheet_name_no_panic() {
        // Unicode sheet name: should tokenize without panic
        // Char indices must be correct even with multi-byte chars
        let formula = "='Ünicode'!A1 + B2";
        let tokens = tokenize_for_highlight(formula);

        // Should have tokens (function of formula structure)
        assert!(!tokens.is_empty(), "Should produce tokens");

        // Verify char→byte conversion works
        for (range, _) in &tokens {
            let byte_start = char_index_to_byte_offset(formula, range.start);
            let byte_end = char_index_to_byte_offset(formula, range.end);
            // This should not panic - proves char indices are valid
            let _slice = &formula[byte_start..byte_end];
        }

        // Find cell refs - should have A1 and B2
        let cell_refs: Vec<_> = tokens.iter()
            .filter(|(_, t)| *t == TokenType::CellRef)
            .collect();
        assert_eq!(cell_refs.len(), 2, "Should find A1 and B2");
    }

    #[test]
    fn test_duplicate_ref_same_token_content() {
        // Duplicate ref: =A1+A1 - both A1 refs should have same text content
        let formula = "=A1+A1";
        let tokens = tokenize_for_highlight(formula);

        let cell_refs: Vec<_> = tokens.iter()
            .filter(|(_, t)| *t == TokenType::CellRef)
            .collect();

        assert_eq!(cell_refs.len(), 2, "Should find two A1 refs");

        // Both should extract to "A1"
        for (range, _) in &cell_refs {
            let byte_start = char_index_to_byte_offset(formula, range.start);
            let byte_end = char_index_to_byte_offset(formula, range.end);
            let text = &formula[byte_start..byte_end];
            assert_eq!(text, "A1", "Both refs should be A1");
        }

        // Verify they have different positions
        assert_ne!(cell_refs[0].0.start, cell_refs[1].0.start, "Refs at different positions");
    }

    #[test]
    fn test_two_ranges_distinct_tokens() {
        // Two ranges: =SUM(A1:B5,C1:D5) - both ranges tokenized correctly
        let formula = "=SUM(A1:B5,C1:D5)";
        let tokens = tokenize_for_highlight(formula);

        // Find all cell refs (A1, B5, C1, D5)
        let cell_refs: Vec<_> = tokens.iter()
            .filter(|(_, t)| *t == TokenType::CellRef)
            .collect();
        assert_eq!(cell_refs.len(), 4, "Should find 4 cell refs: A1, B5, C1, D5");

        // Find colons
        let colons: Vec<_> = tokens.iter()
            .filter(|(_, t)| *t == TokenType::Colon)
            .collect();
        assert_eq!(colons.len(), 2, "Should find 2 colons for ranges");

        // Verify extraction works for all tokens
        for (range, _) in &tokens {
            let byte_start = char_index_to_byte_offset(formula, range.start);
            let byte_end = char_index_to_byte_offset(formula, range.end);
            // Should not panic
            let _text = &formula[byte_start..byte_end];
        }

        // Verify the cell ref texts
        let ref_texts: Vec<_> = cell_refs.iter()
            .map(|(range, _)| {
                let byte_start = char_index_to_byte_offset(formula, range.start);
                let byte_end = char_index_to_byte_offset(formula, range.end);
                &formula[byte_start..byte_end]
            })
            .collect();
        assert!(ref_texts.contains(&"A1"));
        assert!(ref_texts.contains(&"B5"));
        assert!(ref_texts.contains(&"C1"));
        assert!(ref_texts.contains(&"D5"));
    }

    #[test]
    fn test_char_index_to_byte_offset_with_unicode() {
        // Direct test of char→byte conversion
        let s = "=Ü+A1";  // Ü is 2 bytes in UTF-8

        // Char indices: = is 0, Ü is 1, + is 2, A is 3, 1 is 4
        // Byte indices: = is 0, Ü is 1-2 (2 bytes), + is 3, A is 4, 1 is 5

        assert_eq!(char_index_to_byte_offset(s, 0), 0);  // '='
        assert_eq!(char_index_to_byte_offset(s, 1), 1);  // 'Ü' starts at byte 1
        assert_eq!(char_index_to_byte_offset(s, 2), 3);  // '+' starts at byte 3 (after 2-byte Ü)
        assert_eq!(char_index_to_byte_offset(s, 3), 4);  // 'A'
        assert_eq!(char_index_to_byte_offset(s, 4), 5);  // '1'
        assert_eq!(char_index_to_byte_offset(s, 5), 6);  // end of string
    }

    // =========================================================================
    // Cross-sheet reference tests
    // =========================================================================

    #[test]
    fn test_cross_sheet_ref_unquoted() {
        // Simple cross-sheet reference: =Assumptions!B7
        let formula = "=Assumptions!B7";
        let tokens = tokenize_for_highlight(formula);

        // Should have: Identifier(Assumptions), Bang(!), CellRef(B7)
        let token_types: Vec<_> = tokens.iter().map(|(_, t)| *t).collect();

        assert!(token_types.contains(&TokenType::Bang), "Should have Bang token");
        assert!(token_types.contains(&TokenType::CellRef), "Should have CellRef token");

        // Should not have any errors
        let diag = check_errors(formula, formula.len(), &[]);
        assert!(diag.is_none(), "Should not have errors: {:?}", diag);
    }

    #[test]
    fn test_cross_sheet_ref_quoted() {
        // Quoted sheet name: ='Income Statement'!B7
        let formula = "='Income Statement'!B7";
        let tokens = tokenize_for_highlight(formula);

        // Should have: String('Income Statement'), Bang(!), CellRef(B7)
        let token_types: Vec<_> = tokens.iter().map(|(_, t)| *t).collect();

        assert!(token_types.contains(&TokenType::String), "Should have String token for sheet name");
        assert!(token_types.contains(&TokenType::Bang), "Should have Bang token");
        assert!(token_types.contains(&TokenType::CellRef), "Should have CellRef token");

        // Should not have any errors
        let diag = check_errors(formula, formula.len(), &[]);
        assert!(diag.is_none(), "Should not have errors: {:?}", diag);
    }

    #[test]
    fn test_cross_sheet_ref_in_expression() {
        // Cross-sheet ref in expression: =E6*Assumptions!B7
        let formula = "=E6*Assumptions!B7";
        let tokens = tokenize_for_highlight(formula);

        let cell_refs: Vec<_> = tokens.iter()
            .filter(|(_, t)| *t == TokenType::CellRef)
            .collect();

        // Should have E6 and B7
        assert_eq!(cell_refs.len(), 2, "Should find 2 cell refs (E6 and B7)");

        // Should have Bang
        let bangs: Vec<_> = tokens.iter()
            .filter(|(_, t)| *t == TokenType::Bang)
            .collect();
        assert_eq!(bangs.len(), 1, "Should have 1 bang");

        // Should not have any errors
        let diag = check_errors(formula, formula.len(), &[]);
        assert!(diag.is_none(), "Should not have errors: {:?}", diag);
    }

    #[test]
    fn test_cross_sheet_ref_no_invalid_char_error() {
        // This was the original bug: '!' was treated as unknown character
        let formula = "=Sheet1!A1";
        let diag = check_errors(formula, formula.len(), &[]);

        // Should NOT have "Invalid character: '!'" error
        if let Some(d) = &diag {
            assert!(!d.message.contains("Invalid character"),
                "Should not have invalid character error, got: {}", d.message);
        }
    }
}

#[cfg(test)]
mod engine_parity_tests {
    use super::FUNCTIONS;
    use crate::formula::functions::list_functions;

    /// Autocomplete, signature help and the palette's `=` search all read
    /// FUNCTIONS, which is written by hand. It fell 39 functions behind the
    /// engine (XLOOKUP, XIRR, SUMIFS…) before anyone noticed; this keeps the
    /// two lists equal.
    #[test]
    fn every_engine_function_is_listed_and_nothing_else() {
        let listed: std::collections::BTreeSet<&str> = FUNCTIONS.iter().map(|f| f.name).collect();
        let engine: std::collections::BTreeSet<&str> = list_functions().iter().copied().collect();
        let missing: Vec<_> = engine.difference(&listed).collect();
        let extra: Vec<_> = listed.difference(&engine).collect();
        assert!(missing.is_empty(), "engine functions missing from FUNCTIONS: {missing:?}");
        assert!(extra.is_empty(), "FUNCTIONS lists functions the engine lacks: {extra:?}");
        assert_eq!(listed.len(), FUNCTIONS.len(), "a function is listed twice");
    }
}
