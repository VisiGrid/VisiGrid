// AI client for Insert Formula and Analyze features
//
// Sends questions to AI providers and parses structured responses.
// Currently supports OpenAI only.

use serde::{Deserialize, Serialize};
use visigrid_config::ai::ResolvedAIConfig;
use visigrid_config::settings::AIProvider;

use super::context::AIContext;

/// Execution contract identifiers.
/// Visible in debug output, Copy Details, and Sent to AI panel.
pub const ANALYZE_CONTRACT: &str = "read_only_v1";
pub const INSERT_FORMULA_CONTRACT: &str = "single_cell_write_v1";
pub const DIFF_EXPLAIN_CONTRACT: &str = "read_only_v1";

/// Response from Ask AI (Insert Formula)
#[derive(Debug, Clone)]
pub struct AskResponse {
    /// Natural language explanation
    pub explanation: String,

    /// Proposed formula (if AI generated one)
    pub formula: Option<String>,

    /// Warnings about the response
    pub warnings: Vec<String>,

    /// Raw response text (for debugging)
    pub raw_response: Option<String>,
}

/// Error from Ask AI
#[derive(Debug, Clone)]
pub enum AskError {
    /// Provider not configured
    NotConfigured(String),
    /// Provider not implemented
    NotImplemented(String),
    /// API key missing
    MissingKey,
    /// Network error
    NetworkError(String),
    /// API error response
    ApiError { status: u16, message: String },
    /// Failed to parse response
    ParseError(String),
    /// Provider returned unexpected format
    InvalidResponse(String),
}

impl std::fmt::Display for AskError {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        match self {
            AskError::NotConfigured(msg) => write!(f, "AI not configured: {}", msg),
            AskError::NotImplemented(msg) => write!(f, "Provider not implemented: {}", msg),
            AskError::MissingKey => write!(f, "API key not configured"),
            AskError::NetworkError(msg) => write!(f, "Network error: {}", msg),
            AskError::ApiError { status, message } => write!(f, "API error ({}): {}", status, message),
            AskError::ParseError(msg) => write!(f, "Failed to parse response: {}", msg),
            AskError::InvalidResponse(msg) => write!(f, "Invalid response: {}", msg),
        }
    }
}

impl std::error::Error for AskError {}

// ============================================================================
// OpenAI API types
// ============================================================================

#[derive(Serialize)]
struct OpenAIRequest {
    model: String,
    messages: Vec<OpenAIMessage>,
    #[serde(skip_serializing_if = "Option::is_none")]
    temperature: Option<f32>,
    #[serde(skip_serializing_if = "Option::is_none")]
    max_tokens: Option<u32>,
    #[serde(skip_serializing_if = "Option::is_none")]
    max_completion_tokens: Option<u32>,
    response_format: Option<OpenAIResponseFormat>,
}

/// Output limit and temperature for a chat request to an OpenAI-compatible endpoint.
#[derive(Debug, Clone, Copy, PartialEq)]
struct ChatLimits {
    temperature: Option<f64>,
    max_tokens: Option<u32>,
    max_completion_tokens: Option<u32>,
}

/// OpenAI's Chat Completions takes `max_completion_tokens`: `max_tokens` is
/// deprecated there, and GPT-5 and GPT-6 models reject it. OpenAI's reasoning
/// models also reject a `temperature` other than 1 at their default reasoning
/// effort, so it is left out for them. Gemini and Grok keep `max_tokens` and
/// the requested temperature.
fn chat_limits(provider: AIProvider, model: &str, temperature: f64, max_tokens: u32) -> ChatLimits {
    if provider != AIProvider::OpenAI {
        return ChatLimits {
            temperature: Some(temperature),
            max_tokens: Some(max_tokens),
            max_completion_tokens: None,
        };
    }
    ChatLimits {
        temperature: (!is_openai_reasoning_model(model)).then_some(temperature),
        max_tokens: None,
        max_completion_tokens: Some(max_tokens),
    }
}

/// GPT-5 and GPT-6 models and the o-series reason before they answer.
fn is_openai_reasoning_model(model: &str) -> bool {
    let model = model.trim().to_ascii_lowercase();
    ["gpt-5", "gpt-6", "o1", "o3", "o4"]
        .iter()
        .any(|prefix| model.starts_with(prefix))
}

/// Reasoning tokens count toward `max_completion_tokens`, and the plain-text
/// requests have small limits (500 and 200). For OpenAI's GPT-6 models they
/// ask for low reasoning effort, so the reply keeps its room. Ask AI and
/// Analyze stay at the default effort.
fn plain_text_reasoning_effort(provider: AIProvider, model: &str) -> Option<&'static str> {
    let model = model.trim().to_ascii_lowercase();
    (provider == AIProvider::OpenAI && model.starts_with("gpt-6")).then_some("low")
}

/// Request body for Ask AI and Analyze: JSON output, temperature 0.3, up to 1024 tokens.
fn build_openai_request(
    provider: AIProvider,
    model: &str,
    system_prompt: &str,
    user_prompt: &str,
) -> OpenAIRequest {
    // Lower temperature for more consistent output, where the model accepts one
    let limits = chat_limits(provider, model, 0.3, 1024);
    OpenAIRequest {
        model: model.to_string(),
        messages: vec![
            OpenAIMessage {
                role: "system".to_string(),
                content: system_prompt.to_string(),
            },
            OpenAIMessage {
                role: "user".to_string(),
                content: user_prompt.to_string(),
            },
        ],
        temperature: limits.temperature.map(|t| t as f32),
        max_tokens: limits.max_tokens,
        max_completion_tokens: limits.max_completion_tokens,
        response_format: Some(OpenAIResponseFormat {
            format_type: "json_object".to_string(),
        }),
    }
}

/// Request body for a plain-text chat request (diff summaries and diff-entry explanations).
pub fn plain_chat_request(
    provider: AIProvider,
    model: &str,
    system_prompt: &str,
    user_prompt: &str,
    temperature: f64,
    max_tokens: u32,
) -> serde_json::Value {
    let limits = chat_limits(provider, model, temperature, max_tokens);
    let mut body = serde_json::json!({
        "model": model,
        "messages": [
            { "role": "system", "content": system_prompt },
            { "role": "user", "content": user_prompt }
        ]
    });
    if let Some(temperature) = limits.temperature {
        body["temperature"] = serde_json::json!(temperature);
    }
    if let Some(max_tokens) = limits.max_tokens {
        body["max_tokens"] = serde_json::json!(max_tokens);
    }
    if let Some(max_completion_tokens) = limits.max_completion_tokens {
        body["max_completion_tokens"] = serde_json::json!(max_completion_tokens);
    }
    if let Some(effort) = plain_text_reasoning_effort(provider, model) {
        body["reasoning_effort"] = serde_json::json!(effort);
    }
    body
}

#[derive(Serialize)]
struct OpenAIMessage {
    role: String,
    content: String,
}

#[derive(Serialize)]
struct OpenAIResponseFormat {
    #[serde(rename = "type")]
    format_type: String,
}

#[derive(Deserialize)]
struct OpenAIResponse {
    choices: Vec<OpenAIChoice>,
    #[allow(dead_code)]
    usage: Option<OpenAIUsage>,
}

#[derive(Deserialize)]
struct OpenAIChoice {
    message: OpenAIResponseMessage,
    #[allow(dead_code)]
    finish_reason: Option<String>,
}

#[derive(Deserialize)]
struct OpenAIResponseMessage {
    content: String,
}

#[derive(Deserialize)]
struct OpenAIUsage {
    #[allow(dead_code)]
    prompt_tokens: u32,
    #[allow(dead_code)]
    completion_tokens: u32,
    #[allow(dead_code)]
    total_tokens: u32,
}

#[derive(Deserialize)]
struct OpenAIError {
    error: OpenAIErrorDetail,
}

#[derive(Deserialize)]
struct OpenAIErrorDetail {
    message: String,
    #[allow(dead_code)]
    r#type: Option<String>,
}

/// Expected JSON structure from AI (Insert Formula)
#[derive(Deserialize)]
struct AIJsonResponse {
    explanation: String,
    formula: Option<String>,
}

/// Expected JSON structure from AI (Analyze) — strict: deny_unknown_fields
#[derive(Deserialize)]
#[serde(deny_unknown_fields)]
struct AnalyzeJsonResponse {
    analysis: String,
}

/// Response from Analyze with AI
#[derive(Debug, Clone)]
pub struct AnalyzeResponse {
    /// Analysis text
    pub analysis: String,

    /// Warnings about the response
    pub warnings: Vec<String>,

    /// Raw response text (for debugging)
    pub raw_response: Option<String>,
}

// ============================================================================
// Main API
// ============================================================================

/// Ask AI a question about the given context
///
/// Returns a structured response with explanation and optional formula.
/// This is a blocking call - use in a background task.
pub fn ask_ai(
    config: &ResolvedAIConfig,
    question: &str,
    context: &AIContext,
) -> Result<AskResponse, AskError> {
    // Check provider is configured and implemented
    let api_url = match config.provider.chat_completions_url() {
        Some(url) => url,
        None if config.provider == AIProvider::None => {
            return Err(AskError::NotConfigured("AI is disabled".to_string()));
        }
        None => {
            return Err(AskError::NotImplemented(format!(
                "{} provider not yet implemented",
                config.provider.name()
            )));
        }
    };

    // Check API key
    let api_key = config.api_key.as_ref().ok_or(AskError::MissingKey)?;

    // Build prompt
    let system_prompt = build_system_prompt();
    let user_prompt = build_user_prompt(question, context);

    // Call OpenAI-compatible API
    call_openai(config.provider, api_key, &config.model, &system_prompt, &user_prompt, api_url)
}

fn build_system_prompt() -> String {
    r#"You are a spreadsheet assistant. Your role is to help users understand and analyze their data.

CRITICAL INSTRUCTIONS:
1. Return ONLY valid JSON with exactly these keys: "explanation" and "formula"
2. "explanation" must be a string explaining your analysis or answer
3. "formula" must be either a single spreadsheet formula string starting with "=" or null
4. Do NOT include any text before or after the JSON
5. Do NOT use markdown code blocks

FORMULA RULES:
- Use standard spreadsheet functions (SUM, AVERAGE, SUMIF, COUNTIF, VLOOKUP, INDEX, MATCH, etc.)
- Reference cells using A1 notation
- If no formula is appropriate, set formula to null
- Only propose ONE formula, not multiple alternatives

RESPONSE FORMAT:
{"explanation": "your explanation here", "formula": "=FORMULA(A1:B10)" or null}

Example good response:
{"explanation": "The top 5 values can be found using LARGE function with INDEX/MATCH to get corresponding names.", "formula": "=INDEX(A:A,MATCH(LARGE(B:B,1),B:B,0))"}

Example when no formula applies:
{"explanation": "The data shows a 15% increase in sales compared to last quarter.", "formula": null}"#.to_string()
}

fn build_user_prompt(question: &str, context: &AIContext) -> String {
    let mut prompt = String::new();

    prompt.push_str("CONTEXT:\n");
    prompt.push_str(&context.to_prompt_text());
    prompt.push('\n');

    prompt.push_str("QUESTION:\n");
    prompt.push_str(question);
    prompt.push('\n');

    prompt.push_str("\nRemember: Return ONLY valid JSON with \"explanation\" and \"formula\" keys.");

    prompt
}

fn call_openai(
    provider: AIProvider,
    api_key: &str,
    model: &str,
    system_prompt: &str,
    user_prompt: &str,
    api_url: &str,
) -> Result<AskResponse, AskError> {
    let client = reqwest::blocking::Client::builder()
        .timeout(std::time::Duration::from_secs(60))
        .build()
        .map_err(|e| AskError::NetworkError(e.to_string()))?;

    let request = build_openai_request(provider, model, system_prompt, user_prompt);

    let response = client
        .post(api_url)
        .header("Authorization", format!("Bearer {}", api_key))
        .header("Content-Type", "application/json")
        .json(&request)
        .send()
        .map_err(|e| AskError::NetworkError(e.to_string()))?;

    let status = response.status();

    if !status.is_success() {
        let error_text = response.text().unwrap_or_default();
        if let Ok(error) = serde_json::from_str::<OpenAIError>(&error_text) {
            return Err(AskError::ApiError {
                status: status.as_u16(),
                message: error.error.message,
            });
        }
        return Err(AskError::ApiError {
            status: status.as_u16(),
            message: error_text,
        });
    }

    let response_body: OpenAIResponse = response
        .json()
        .map_err(|e| AskError::ParseError(e.to_string()))?;

    let content = response_body
        .choices
        .first()
        .map(|c| c.message.content.clone())
        .ok_or_else(|| AskError::InvalidResponse("No choices in response".to_string()))?;

    parse_ai_response(&content)
}

fn parse_ai_response(content: &str) -> Result<AskResponse, AskError> {
    let mut warnings = Vec::new();

    // Try to parse as JSON
    let parsed: AIJsonResponse = match serde_json::from_str(content) {
        Ok(p) => p,
        Err(e) => {
            // Try to extract JSON from the response if it's wrapped in markdown
            if let Some(json_start) = content.find('{') {
                if let Some(json_end) = content.rfind('}') {
                    let json_str = &content[json_start..=json_end];
                    match serde_json::from_str(json_str) {
                        Ok(p) => {
                            warnings.push("Response contained extra text around JSON".to_string());
                            p
                        }
                        Err(_) => {
                            return Err(AskError::ParseError(format!(
                                "Failed to parse JSON: {}. Raw: {}",
                                e, content
                            )));
                        }
                    }
                } else {
                    return Err(AskError::ParseError(format!(
                        "Failed to parse JSON: {}. Raw: {}",
                        e, content
                    )));
                }
            } else {
                return Err(AskError::ParseError(format!(
                    "Response is not JSON: {}. Raw: {}",
                    e, content
                )));
            }
        }
    };

    // Canonicalize and validate formula if present
    let formula = parsed.formula.map(|f| {
        let trimmed = f.trim().to_string();
        // Auto-fix: prepend = if missing but formula looks valid
        if !trimmed.starts_with('=') && !trimmed.is_empty() {
            warnings.push("Added leading '=' to formula".to_string());
            format!("={}", trimmed)
        } else {
            trimmed
        }
    });

    Ok(AskResponse {
        explanation: parsed.explanation.trim().to_string(),
        formula,
        warnings,
        raw_response: Some(content.to_string()),
    })
}

// ============================================================================
// Analyze API (read-only)
// ============================================================================

/// Analyze data with AI (read-only — no cell writes)
///
/// Returns a structured analysis response. Contract: read_only_v1.
/// This is a blocking call - use in a background task.
pub fn analyze(
    config: &ResolvedAIConfig,
    question: &str,
    context: &AIContext,
) -> Result<AnalyzeResponse, AskError> {
    // Check provider is configured and implemented
    let api_url = match config.provider.chat_completions_url() {
        Some(url) => url,
        None if config.provider == AIProvider::None => {
            return Err(AskError::NotConfigured("AI is disabled".to_string()));
        }
        None => {
            return Err(AskError::NotImplemented(format!(
                "{} provider not yet implemented",
                config.provider.name()
            )));
        }
    };

    // Check API key
    let api_key = config.api_key.as_ref().ok_or(AskError::MissingKey)?;

    // Build prompt
    let system_prompt = build_analyze_system_prompt();
    let user_prompt = build_analyze_user_prompt(question, context);

    // Call OpenAI-compatible API and parse as analyze response
    call_openai_analyze(config.provider, api_key, &config.model, &system_prompt, &user_prompt, api_url)
}

fn build_analyze_system_prompt() -> String {
    r#"You are a spreadsheet analyst. Your role is to help users understand their data.

CRITICAL INSTRUCTIONS:
1. Return ONLY valid JSON with exactly this key: "analysis"
2. "analysis" must be a string containing your complete answer
3. Do NOT include any text before or after the JSON
4. Do NOT use markdown code blocks
5. Do NOT propose formulas, cell modifications, or suggest formulas even as examples

ANALYSIS GUIDELINES:
- Answer the user's question directly and concisely
- Reference specific cells, rows, or columns when relevant
- Use concrete numbers from the data
- Note anomalies, patterns, or potential issues if asked
- Keep the response under 500 words

RESPONSE FORMAT:
{"analysis": "your analysis here"}"#.to_string()
}

fn build_analyze_user_prompt(question: &str, context: &AIContext) -> String {
    let mut prompt = String::new();

    prompt.push_str("CONTEXT:\n");
    prompt.push_str(&context.to_prompt_text());
    prompt.push('\n');

    prompt.push_str("QUESTION:\n");
    prompt.push_str(question);
    prompt.push('\n');

    prompt.push_str("\nRemember: Return ONLY valid JSON with an \"analysis\" key. Do NOT include formulas.");

    prompt
}

fn call_openai_analyze(
    provider: AIProvider,
    api_key: &str,
    model: &str,
    system_prompt: &str,
    user_prompt: &str,
    api_url: &str,
) -> Result<AnalyzeResponse, AskError> {
    let client = reqwest::blocking::Client::builder()
        .timeout(std::time::Duration::from_secs(60))
        .build()
        .map_err(|e| AskError::NetworkError(e.to_string()))?;

    let request = build_openai_request(provider, model, system_prompt, user_prompt);

    let response = client
        .post(api_url)
        .header("Authorization", format!("Bearer {}", api_key))
        .header("Content-Type", "application/json")
        .json(&request)
        .send()
        .map_err(|e| AskError::NetworkError(e.to_string()))?;

    let status = response.status();

    if !status.is_success() {
        let error_text = response.text().unwrap_or_default();
        if let Ok(error) = serde_json::from_str::<OpenAIError>(&error_text) {
            return Err(AskError::ApiError {
                status: status.as_u16(),
                message: error.error.message,
            });
        }
        return Err(AskError::ApiError {
            status: status.as_u16(),
            message: error_text,
        });
    }

    let response_body: OpenAIResponse = response
        .json()
        .map_err(|e| AskError::ParseError(e.to_string()))?;

    let content = response_body
        .choices
        .first()
        .map(|c| c.message.content.clone())
        .ok_or_else(|| AskError::InvalidResponse("No choices in response".to_string()))?;

    parse_analyze_response(&content)
}

fn parse_analyze_response(content: &str) -> Result<AnalyzeResponse, AskError> {
    let mut warnings = Vec::new();

    // Try to parse as strict JSON (deny_unknown_fields)
    let parsed: AnalyzeJsonResponse = match serde_json::from_str(content) {
        Ok(p) => p,
        Err(e) => {
            // Try to extract JSON from the response if it's wrapped in markdown
            if let Some(json_start) = content.find('{') {
                if let Some(json_end) = content.rfind('}') {
                    let json_str = &content[json_start..=json_end];
                    match serde_json::from_str(json_str) {
                        Ok(p) => {
                            warnings.push("Response contained extra text around JSON".to_string());
                            p
                        }
                        Err(_) => {
                            return Err(AskError::ParseError(format!(
                                "Failed to parse JSON: {}. Raw: {}",
                                e, content
                            )));
                        }
                    }
                } else {
                    return Err(AskError::ParseError(format!(
                        "Failed to parse JSON: {}. Raw: {}",
                        e, content
                    )));
                }
            } else {
                return Err(AskError::ParseError(format!(
                    "Response is not JSON: {}. Raw: {}",
                    e, content
                )));
            }
        }
    };

    // Check if analysis contains formula-like content
    let analysis = parsed.analysis.trim().to_string();
    if analysis.contains("=SUM(") || analysis.contains("=AVERAGE(") || analysis.contains("=IF(") {
        warnings.push("Analysis contains formula references. Use Insert Formula (Ctrl+Shift+A) for formulas.".to_string());
    }

    Ok(AnalyzeResponse {
        analysis,
        warnings,
        raw_response: Some(content.to_string()),
    })
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn test_parse_valid_json() {
        let json = r#"{"explanation": "The sum is 100.", "formula": "=SUM(A1:A10)"}"#;
        let response = parse_ai_response(json).unwrap();
        assert_eq!(response.explanation, "The sum is 100.");
        assert_eq!(response.formula, Some("=SUM(A1:A10)".to_string()));
        assert!(response.warnings.is_empty());
    }

    #[test]
    fn test_parse_null_formula() {
        let json = r#"{"explanation": "No formula needed.", "formula": null}"#;
        let response = parse_ai_response(json).unwrap();
        assert_eq!(response.explanation, "No formula needed.");
        assert!(response.formula.is_none());
    }

    #[test]
    fn test_parse_json_with_markdown() {
        let json = "Here's the answer:\n```json\n{\"explanation\": \"Test\", \"formula\": null}\n```";
        let response = parse_ai_response(json).unwrap();
        assert_eq!(response.explanation, "Test");
        assert!(!response.warnings.is_empty()); // Should warn about extra text
    }

    // ================================================================
    // Analyze response tests
    // ================================================================

    #[test]
    fn test_parse_analyze_valid() {
        let json = r#"{"analysis": "Sales increased 15% quarter over quarter."}"#;
        let response = parse_analyze_response(json).unwrap();
        assert_eq!(response.analysis, "Sales increased 15% quarter over quarter.");
        assert!(response.warnings.is_empty());
    }

    #[test]
    fn test_parse_analyze_with_markdown() {
        let json = "```json\n{\"analysis\": \"Data looks normal.\"}\n```";
        let response = parse_analyze_response(json).unwrap();
        assert_eq!(response.analysis, "Data looks normal.");
        assert!(!response.warnings.is_empty()); // Extra text warning
    }

    #[test]
    fn test_parse_analyze_invalid_json() {
        let json = "This is not JSON";
        assert!(parse_analyze_response(json).is_err());
    }

    #[test]
    fn test_parse_analyze_extra_fields_rejected() {
        // deny_unknown_fields: extra "formula" key must cause parse failure
        let json = r#"{"analysis": "Test", "formula": "=SUM(A1:A10)"}"#;
        assert!(parse_analyze_response(json).is_err());
    }

    #[test]
    fn test_analyze_system_prompt_forbids_formulas() {
        let prompt = build_analyze_system_prompt();
        assert!(prompt.contains("Do NOT propose formulas"));
    }

    #[test]
    fn test_contract_constants() {
        assert_eq!(ANALYZE_CONTRACT, "read_only_v1");
        assert_eq!(INSERT_FORMULA_CONTRACT, "single_cell_write_v1");
        assert_eq!(DIFF_EXPLAIN_CONTRACT, "read_only_v1");
        // All contract constants must be non-empty
        assert!(!ANALYZE_CONTRACT.is_empty());
        assert!(!INSERT_FORMULA_CONTRACT.is_empty());
        assert!(!DIFF_EXPLAIN_CONTRACT.is_empty());
    }

    /// The JSON body as sent: serialized to text and parsed back.
    fn wire(request: &OpenAIRequest) -> serde_json::Value {
        serde_json::from_str(&serde_json::to_string(request).unwrap()).unwrap()
    }

    #[test]
    fn test_openai_default_request_sends_max_completion_tokens_without_temperature() {
        let model = AIProvider::OpenAI.default_model();
        assert_eq!(model, "gpt-6-luna");
        let body = wire(&build_openai_request(AIProvider::OpenAI, model, "system", "user"));
        assert_eq!(body["model"], "gpt-6-luna");
        assert_eq!(body["max_completion_tokens"], 1024);
        assert!(body.get("max_tokens").is_none());
        assert!(body.get("temperature").is_none());
        assert_eq!(body["response_format"]["type"], "json_object");
    }

    #[test]
    fn test_openai_explicit_model_is_kept_with_its_temperature() {
        let body = wire(&build_openai_request(AIProvider::OpenAI, "gpt-4o-mini", "system", "user"));
        assert_eq!(body["model"], "gpt-4o-mini");
        assert_eq!(body["max_completion_tokens"], 1024);
        assert!(body.get("max_tokens").is_none());
        assert_eq!(body["temperature"], 0.3);
    }

    #[test]
    fn test_other_providers_keep_max_tokens_and_temperature() {
        for provider in [AIProvider::Gemini, AIProvider::Grok] {
            let body = wire(&build_openai_request(provider, provider.default_model(), "system", "user"));
            assert_eq!(body["max_tokens"], 1024, "{:?}", provider);
            assert_eq!(body["temperature"], 0.3, "{:?}", provider);
            assert!(body.get("max_completion_tokens").is_none(), "{:?}", provider);
        }
    }

    #[test]
    fn test_plain_chat_request_for_diff_summaries_and_explanations() {
        for max_tokens in [500, 200] {
            let body = plain_chat_request(
                AIProvider::OpenAI,
                AIProvider::OpenAI.default_model(),
                "system",
                "user",
                0.3,
                max_tokens,
            );
            assert_eq!(body["model"], "gpt-6-luna");
            assert_eq!(body["max_completion_tokens"], max_tokens);
            assert!(body.get("max_tokens").is_none());
            assert!(body.get("temperature").is_none());
            assert_eq!(body["messages"][1]["content"], "user");

            let body = plain_chat_request(AIProvider::Grok, "grok-3-mini-fast-beta", "system", "user", 0.3, max_tokens);
            assert_eq!(body["max_tokens"], max_tokens);
            assert_eq!(body["temperature"], 0.3);
            assert!(body.get("max_completion_tokens").is_none());
        }
    }

    #[test]
    fn test_plain_chat_request_sends_low_reasoning_effort_only_for_gpt_6() {
        for max_tokens in [500, 200] {
            for model in ["gpt-6-luna", "gpt-6.1-terra", "GPT-6.2-Sol"] {
                let body = plain_chat_request(AIProvider::OpenAI, model, "system", "user", 0.3, max_tokens);
                assert_eq!(body["reasoning_effort"], "low", "{}", model);
                assert_eq!(body["max_completion_tokens"], max_tokens, "{}", model);
            }
            for model in ["gpt-4o-mini", "gpt-4.1", "gpt-5-mini", "o4-mini"] {
                let body = plain_chat_request(AIProvider::OpenAI, model, "system", "user", 0.3, max_tokens);
                assert!(body.get("reasoning_effort").is_none(), "{}", model);
            }
            for provider in [AIProvider::Gemini, AIProvider::Grok] {
                let body = plain_chat_request(provider, provider.default_model(), "system", "user", 0.3, max_tokens);
                assert!(body.get("reasoning_effort").is_none(), "{:?}", provider);
                // A gpt-6 name sent to another provider's endpoint gets no OpenAI field either.
                let body = plain_chat_request(provider, "gpt-6-luna", "system", "user", 0.3, max_tokens);
                assert!(body.get("reasoning_effort").is_none(), "{:?}", provider);
            }
        }
        // Ask AI and Analyze stay at the default effort.
        let body = wire(&build_openai_request(AIProvider::OpenAI, "gpt-6-luna", "system", "user"));
        assert!(body.get("reasoning_effort").is_none());
    }

    #[test]
    fn test_openai_reasoning_model_names() {
        for model in ["gpt-6-luna", "GPT-6-Luna", "gpt-5-mini", "o3", "o4-mini"] {
            assert!(is_openai_reasoning_model(model), "{}", model);
        }
        for model in ["gpt-4o-mini", "gpt-4.1", "gpt-4o"] {
            assert!(!is_openai_reasoning_model(model), "{}", model);
        }
    }
}
