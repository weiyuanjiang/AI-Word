//! Tokio + Reqwest 异步多协议（OpenAI 兼容 / Anthropic Claude / Google Gemini）AI 流式网关与原生 Function Calling 引擎
//! （1:1 替换 `electron/main.cjs` L876–L1430）。

use crate::app_state::AppState;
use base64::{engine::general_purpose::STANDARD as BASE64, Engine as _};
use futures_util::StreamExt;
use serde_json::{json, Map, Value};
use std::collections::{BTreeMap, BTreeSet, HashMap};
use std::sync::Arc;
use std::time::{Duration, Instant};
use uuid::Uuid;

/// 自动识别当前 AI 服务商协议类型（`openai` | `anthropic` | `gemini`）。
pub fn resolve_ai_protocol(config: &Value) -> &'static str {
    let raw = config
        .get("protocol")
        .and_then(Value::as_str)
        .unwrap_or("")
        .to_ascii_lowercase();
    match raw.as_str() {
        "anthropic" => return "anthropic",
        "gemini" => return "gemini",
        "openai" => return "openai",
        _ => {}
    }
    let url = config
        .get("baseUrl")
        .and_then(Value::as_str)
        .unwrap_or("")
        .to_ascii_lowercase();
    if url.contains("anthropic.com") {
        "anthropic"
    } else if url.contains("generativelanguage.googleapis.com") && !url.contains("/openai") {
        "gemini"
    } else {
        "openai"
    }
}

/// 按服务商 ID 过滤模型列表：专项服务商（Claude / DeepSeek / OpenAI / Kimi / Gemini / 千问 / 智谱）仅保留归属该厂商的对话模型，过滤聚合中转站混入的其他厂商与纯绘图/语音/向量模型。
pub fn model_matches_provider(provider_id: &str, model_id: &str) -> bool {
    let m = model_id.trim().to_ascii_lowercase();
    if m.is_empty() {
        return false;
    }
    let non_chat = [
        "whisper",
        "tts-",
        "dall-e",
        "gpt-image",
        "imagen",
        "veo-",
        "sora",
        "text-embedding",
        "embedding-",
        "bge-",
        "rerank",
        "omni-moderation",
        "text-moderation",
    ];
    if non_chat.iter().any(|kw| m.contains(kw)) {
        return false;
    }
    let bare = m.rsplit('/').next().unwrap_or(m.as_str());
    match provider_id.trim().to_ascii_lowercase().as_str() {
        "claude" | "anthropic" => m.contains("claude") || m.contains("anthropic"),
        "deepseek" => m.contains("deepseek"),
        "kimi" | "moonshot" => m.contains("kimi") || m.contains("moonshot"),
        "openai" => {
            bare.starts_with("gpt-")
                || bare.starts_with("chatgpt-")
                || bare.starts_with("codex")
                || bare == "o1"
                || bare.starts_with("o1-")
                || bare.starts_with("o1.")
                || bare == "o3"
                || bare.starts_with("o3-")
                || bare.starts_with("o3.")
                || bare == "o4"
                || bare.starts_with("o4-")
                || bare.starts_with("o4.")
                || bare == "o5"
                || bare.starts_with("o5-")
                || bare.starts_with("o5.")
        }
        "gemini" => m.contains("gemini") || m.contains("gemma") || m.contains("learnlm"),
        "qwen" => {
            m.contains("qwen") || m.contains("qwq") || m.contains("qvq") || m.contains("tongyi")
        }
        "zhipu" => {
            m.contains("glm")
                || m.contains("chatglm")
                || m.contains("codegeex")
                || m.contains("zhipu")
                || m.contains("charglm")
        }
        _ => true,
    }
}

/// 清洗并保存多服务商 AI 配置（每个服务商独立保存 API Key 与已按厂商过滤的模型列表；无 SK 时清空该服务商模型列表）。
pub async fn save_ai_config(state: &AppState, config: &Value) -> Result<Value, String> {
    let Some(obj) = config.as_object() else {
        return Ok(Value::Null);
    };

    let mut providers = Map::new();
    if let Some(raw_providers) = obj.get("providers").and_then(Value::as_object) {
        for (id, entry) in raw_providers {
            let Some(eobj) = entry.as_object() else {
                continue;
            };
            let key: String = id.chars().take(40).collect();
            let api_key: String = eobj
                .get("apiKey")
                .and_then(Value::as_str)
                .unwrap_or("")
                .trim()
                .chars()
                .take(500)
                .collect();
            let base_url: String = eobj
                .get("baseUrl")
                .and_then(Value::as_str)
                .unwrap_or("")
                .trim()
                .chars()
                .take(500)
                .collect();
            let protocol = match eobj.get("protocol").and_then(Value::as_str) {
                Some(p @ ("openai" | "anthropic" | "gemini")) => p,
                _ => "openai",
            };

            let mut models = Vec::new();
            let mut seen = BTreeSet::new();
            if !api_key.is_empty() {
                if let Some(arr) = eobj.get("models").and_then(Value::as_array) {
                    for m in arr {
                        let s = m.as_str().unwrap_or("").trim();
                        if !s.is_empty()
                            && model_matches_provider(&key, s)
                            && seen.insert(s.to_string())
                        {
                            models.push(Value::String(s.to_string()));
                            if models.len() >= 300 {
                                break;
                            }
                        }
                    }
                }
            }

            providers.insert(
                key,
                json!({
                    "baseUrl": base_url,
                    "apiKey": api_key,
                    "protocol": protocol,
                    "models": models,
                }),
            );
        }
    }

    let active_provider: String = obj
        .get("activeProvider")
        .and_then(Value::as_str)
        .unwrap_or("")
        .chars()
        .take(40)
        .collect();
    let active_model: String = obj
        .get("activeModel")
        .and_then(Value::as_str)
        .unwrap_or("")
        .trim()
        .chars()
        .take(160)
        .collect();
    let temperature = obj
        .get("temperature")
        .and_then(Value::as_f64)
        .filter(|n| n.is_finite())
        .map(|n| n.clamp(0.0, 2.0))
        .unwrap_or(0.4);
    let system_prompt: String = obj
        .get("systemPrompt")
        .and_then(Value::as_str)
        .unwrap_or("")
        .chars()
        .take(4000)
        .collect();
    let image_model: String = obj
        .get("imageModel")
        .and_then(Value::as_str)
        .unwrap_or("")
        .trim()
        .chars()
        .take(160)
        .collect();

    let saved = json!({
        "version": 2,
        "activeProvider": active_provider,
        "activeModel": active_model,
        "imageModel": image_model,
        "temperature": temperature,
        "systemPrompt": system_prompt,
        "providers": providers,
    });

    {
        let mut s = state
            .settings
            .lock()
            .map_err(|_| "设置锁定失败".to_string())?;
        s.ai = Some(saved.clone());
    }
    state.persist_settings().await?;
    Ok(saved)
}

fn trim_suffix_ci<'a>(s: &'a str, suffix: &str) -> &'a str {
    if s.len() >= suffix.len() && s[s.len() - suffix.len()..].eq_ignore_ascii_case(suffix) {
        &s[..s.len() - suffix.len()]
    } else {
        s
    }
}

fn strip_gemini_models_tail(url: &str) -> &str {
    let lower = url.to_ascii_lowercase();
    if let Some(idx) = lower.find("/models") {
        &url[..idx]
    } else {
        url
    }
}

fn url_encode_component(s: &str) -> String {
    percent_encoding::utf8_percent_encode(s, percent_encoding::NON_ALPHANUMERIC).to_string()
}

/// 实时拉取当前 API Key (`sk`) 下的可用模型列表（无 SK 时严格报错，绝不返回本地/假模型）。
pub async fn list_ai_models(state: &AppState, config: &Value) -> Result<Value, String> {
    let raw_url = config
        .get("baseUrl")
        .and_then(Value::as_str)
        .unwrap_or("")
        .trim()
        .trim_end_matches('/');
    let api_key = config
        .get("apiKey")
        .and_then(Value::as_str)
        .unwrap_or("")
        .trim();
    let proto = resolve_ai_protocol(config);
    let provider_id = config
        .get("providerId")
        .and_then(Value::as_str)
        .unwrap_or(proto);

    if api_key.is_empty() {
        return Err("请先填写有效的 API Key".to_string());
    }
    if !(raw_url.starts_with("http://")
        || raw_url.starts_with("https://")
        || raw_url.starts_with("HTTP://")
        || raw_url.starts_with("HTTPS://"))
    {
        return Err("请填写有效的 API Base URL（以 http:// 或 https:// 开头）".to_string());
    }

    let mut req = match proto {
        "anthropic" => {
            let root = trim_suffix_ci(trim_suffix_ci(raw_url, "/messages"), "/models");
            state
                .http_client
                .get(format!("{root}/models?limit=100"))
                .header("x-api-key", api_key)
                .header("Authorization", format!("Bearer {api_key}"))
                .header("anthropic-version", "2023-06-01")
        }
        "gemini" => {
            let root = strip_gemini_models_tail(raw_url);
            state.http_client.get(format!(
                "{root}/models?pageSize=100&key={}",
                url_encode_component(api_key)
            ))
        }
        _ => {
            let root = trim_suffix_ci(trim_suffix_ci(raw_url, "/chat/completions"), "/models");
            state
                .http_client
                .get(format!("{root}/models"))
                .header("Authorization", format!("Bearer {api_key}"))
        }
    };

    req = req
        .header("Accept", "application/json")
        .timeout(Duration::from_secs(15));

    let res = req
        .send()
        .await
        .map_err(|e| format!("模型列表请求失败: {e}"))?;
    if !res.status().is_success() {
        let status = res.status();
        let text = res.text().await.unwrap_or_default();
        let snippet: String = text.chars().take(180).collect();
        return Err(format!(
            "HTTP {}: {}",
            status.as_u16(),
            if snippet.is_empty() {
                status.canonical_reason().unwrap_or("Error")
            } else {
                &snippet
            }
        ));
    }

    let body: Value = res
        .json()
        .await
        .map_err(|e| format!("解析模型列表 JSON 失败: {e}"))?;

    let mut set = BTreeSet::new();
    if proto == "gemini" {
        if let Some(arr) = body.get("models").and_then(Value::as_array) {
            for item in arr {
                let supports_gen = item
                    .get("supportedGenerationMethods")
                    .and_then(Value::as_array)
                    .map(|methods| {
                        methods
                            .iter()
                            .any(|m| m.as_str() == Some("generateContent"))
                    })
                    .unwrap_or(true);
                if supports_gen {
                    if let Some(name) = item.get("name").and_then(Value::as_str) {
                        let clean = name.strip_prefix("models/").unwrap_or(name).trim();
                        if !clean.is_empty() {
                            set.insert(clean.to_string());
                        }
                    }
                }
            }
        }
    } else if let Some(arr) = body.get("data").and_then(Value::as_array) {
        for item in arr {
            if let Some(id) = item
                .get("id")
                .or_else(|| item.get("name"))
                .and_then(Value::as_str)
            {
                let clean = id.trim();
                if !clean.is_empty() {
                    set.insert(clean.to_string());
                }
            }
        }
    } else if let Some(arr) = body.get("models").and_then(Value::as_array) {
        for item in arr {
            if let Some(id) = item
                .get("id")
                .or_else(|| item.get("name"))
                .or_else(|| item.get("model"))
                .and_then(Value::as_str)
            {
                let clean = id.trim();
                if !clean.is_empty() {
                    set.insert(clean.to_string());
                }
            }
        }
    } else if let Some(arr) = body.as_array() {
        for item in arr {
            let id = item.as_str().or_else(|| {
                item.get("id")
                    .or_else(|| item.get("name"))
                    .and_then(Value::as_str)
            });
            if let Some(id) = id {
                let clean = id.trim();
                if !clean.is_empty() {
                    set.insert(clean.to_string());
                }
            }
        }
    }

    let models: Vec<String> = set
        .into_iter()
        .filter(|m| model_matches_provider(provider_id, m))
        .collect();
    Ok(json!({ "ok": true, "models": models }))
}

/// 测试 API Key 与模型连通性。
pub async fn test_ai_connection(state: &AppState, config: &Value) -> Result<Value, String> {
    let raw_url = config
        .get("baseUrl")
        .and_then(Value::as_str)
        .unwrap_or("")
        .trim()
        .trim_end_matches('/');
    let api_key = config
        .get("apiKey")
        .and_then(Value::as_str)
        .unwrap_or("")
        .trim();
    let model = config
        .get("model")
        .and_then(Value::as_str)
        .unwrap_or("")
        .trim();
    let proto = resolve_ai_protocol(config);

    if api_key.is_empty() {
        return Err("请填写 API Key".to_string());
    }
    if !(raw_url.starts_with("http://")
        || raw_url.starts_with("https://")
        || raw_url.starts_with("HTTP://")
        || raw_url.starts_with("HTTPS://"))
    {
        return Err("API 地址需以 http:// 或 https:// 开头".to_string());
    }

    let req = match proto {
        "anthropic" => {
            let root = trim_suffix_ci(raw_url, "/messages");
            let target_model = if model.is_empty() {
                "claude-3-5-haiku-latest"
            } else {
                model
            };
            state
                .http_client
                .post(format!("{root}/messages"))
                .header("x-api-key", api_key)
                .header("Authorization", format!("Bearer {api_key}"))
                .header("anthropic-version", "2023-06-01")
                .json(&json!({
                    "model": target_model,
                    "max_tokens": 16,
                    "messages": [{ "role": "user", "content": "OK" }]
                }))
        }
        "gemini" => {
            let root = strip_gemini_models_tail(raw_url);
            let target_model = if model.is_empty() {
                "gemini-2.5-flash"
            } else {
                model
            };
            state
                .http_client
                .post(format!(
                    "{root}/models/{}:generateContent?key={}",
                    url_encode_component(target_model),
                    url_encode_component(api_key)
                ))
                .json(&json!({
                    "contents": [{ "role": "user", "parts": [{ "text": "OK" }] }],
                    "generationConfig": { "maxOutputTokens": 64 }
                }))
        }
        _ => {
            let endpoint = if raw_url.to_ascii_lowercase().ends_with("/chat/completions") {
                raw_url.to_string()
            } else {
                format!("{raw_url}/chat/completions")
            };
            let mut body = json!({
                "model": model,
                "messages": [{ "role": "user", "content": "OK" }],
                "stream": false
            });
            if model_uses_max_completion_tokens(model) {
                body["max_completion_tokens"] = json!(64);
            } else {
                body["max_tokens"] = json!(16);
            }
            state
                .http_client
                .post(endpoint)
                .header("Authorization", format!("Bearer {api_key}"))
                .json(&body)
        }
    }
    .timeout(Duration::from_secs(15));

    let res = req
        .send()
        .await
        .map_err(|e| format!("连接测试失败: {e}"))?;
    if !res.status().is_success() {
        let status = res.status();
        let text = res.text().await.unwrap_or_default();
        let snippet: String = text.chars().take(200).collect();
        return Err(format!(
            "HTTP {}: {}",
            status.as_u16(),
            if snippet.is_empty() {
                status.canonical_reason().unwrap_or("Error")
            } else {
                &snippet
            }
        ));
    }

    Ok(json!({ "ok": true, "model": model }))
}

/// 从单条消息中提取规范化的 `(mime_type, base64_data)` 多模态图片附件列表。
fn extract_message_images(msg: &Value) -> Vec<(String, String)> {
    let Some(arr) = msg.get("images").and_then(Value::as_array) else {
        return Vec::new();
    };
    let mut out = Vec::new();
    for item in arr.iter().take(8) {
        let mut mime = item
            .get("mimeType")
            .or_else(|| item.get("mime_type"))
            .and_then(Value::as_str)
            .unwrap_or("image/png")
            .trim()
            .to_ascii_lowercase();
        let mut b64 = item
            .get("dataBase64")
            .or_else(|| item.get("data_base64"))
            .and_then(Value::as_str)
            .unwrap_or("")
            .trim()
            .to_string();
        if b64.is_empty() {
            if let Some(data_url) = item
                .get("dataUrl")
                .or_else(|| item.get("src"))
                .and_then(Value::as_str)
            {
                if let Some((head, payload)) = data_url.trim().split_once(";base64,") {
                    if let Some(m) = head.strip_prefix("data:") {
                        if !m.trim().is_empty() {
                            mime = m.trim().to_ascii_lowercase();
                        }
                    }
                    b64 = payload.trim().to_string();
                }
            }
        }
        if mime.is_empty() || !mime.starts_with("image/") {
            mime = "image/png".to_string();
        }
        // Anthropic 仅接受 image/jpeg, image/png, image/gif, image/webp
        if !matches!(
            mime.as_str(),
            "image/png" | "image/jpeg" | "image/gif" | "image/webp"
        ) {
            mime = "image/png".to_string();
        }
        if !b64.is_empty() {
            out.push((mime, b64));
        }
    }
    out
}

/// 判断上游 HTTP 400/422 是否因纯文本模型不支持多模态 `image_url` / 视觉块导致。
fn is_vision_unsupported_error(status: u16, err_text: &str) -> bool {
    if status != 400 && status != 422 {
        return false;
    }
    let lower = err_text.to_ascii_lowercase();
    (lower.contains("image") || lower.contains("vision") || lower.contains("multimodal"))
        && (lower.contains("not support")
            || lower.contains("unsupported")
            || lower.contains("invalid")
            || lower.contains("string")
            || lower.contains("does not support")
            || lower.contains("unknown variant"))
}

/// 调用上游图像生成 API（支持 OpenAI `/images/generations` 兼容接口及 Google Gemini Imagen / `generateContent` 图像模态）。
pub async fn generate_ai_image(state: &AppState, payload: &Value) -> Result<Value, String> {
    let raw_url = payload
        .get("baseUrl")
        .and_then(Value::as_str)
        .unwrap_or("")
        .trim()
        .trim_end_matches('/');
    let api_key = payload
        .get("apiKey")
        .and_then(Value::as_str)
        .unwrap_or("")
        .trim();
    let proto = resolve_ai_protocol(payload);
    let prompt = payload
        .get("prompt")
        .and_then(Value::as_str)
        .unwrap_or("")
        .trim();
    let size = payload
        .get("size")
        .and_then(Value::as_str)
        .filter(|s| !s.is_empty())
        .unwrap_or("1024x1024");
    let explicit_model = payload
        .get("imageModel")
        .and_then(Value::as_str)
        .unwrap_or("")
        .trim();

    if api_key.is_empty() || raw_url.is_empty() {
        return Err("未配置有效的 API Key 或 Base URL".to_string());
    }
    if prompt.is_empty() {
        return Err("生图描述词不能为空".to_string());
    }

    if proto == "gemini" {
        let root = strip_gemini_models_tail(raw_url);
        let img_model = if !explicit_model.is_empty() {
            explicit_model
        } else {
            "gemini-2.0-flash-preview-image-generation"
        };
        if img_model.to_ascii_lowercase().starts_with("imagen") {
            let url = format!(
                "{root}/models/{}:predict?key={}",
                url_encode_component(img_model),
                url_encode_component(api_key)
            );
            let res = state
                .http_client
                .post(url)
                .timeout(Duration::from_secs(60))
                .json(&json!({
                    "instances": [{ "prompt": prompt }],
                    "parameters": { "sampleCount": 1 }
                }))
                .send()
                .await
                .map_err(|e| format!("Gemini Imagen 请求失败: {e}"))?;
            if !res.status().is_success() {
                let st = res.status().as_u16();
                let txt = res.text().await.unwrap_or_default();
                return Err(format!("Imagen HTTP {st}: {}", txt.chars().take(180).collect::<String>()));
            }
            let body: Value = res.json().await.map_err(|e| e.to_string())?;
            if let Some(pred) = body
                .get("predictions")
                .and_then(Value::as_array)
                .and_then(|a| a.first())
            {
                let b64 = pred
                    .get("bytesBase64Encoded")
                    .and_then(Value::as_str)
                    .unwrap_or("");
                let mime = pred
                    .get("mimeType")
                    .and_then(Value::as_str)
                    .unwrap_or("image/png");
                if !b64.is_empty() {
                    return Ok(json!({
                        "ok": true,
                        "mimeType": mime,
                        "dataBase64": b64,
                        "model": img_model,
                    }));
                }
            }
            return Err("Imagen 未返回有效图像数据".to_string());
        }

        let url = format!(
            "{root}/models/{}:generateContent?key={}",
            url_encode_component(img_model),
            url_encode_component(api_key)
        );
        let res = state
            .http_client
            .post(url)
            .timeout(Duration::from_secs(60))
            .json(&json!({
                "contents": [{ "role": "user", "parts": [{ "text": prompt }] }],
                "generationConfig": { "responseModalities": ["TEXT", "IMAGE"] }
            }))
            .send()
            .await
            .map_err(|e| format!("Gemini 图像生成失败: {e}"))?;
        if !res.status().is_success() {
            let st = res.status().as_u16();
            let txt = res.text().await.unwrap_or_default();
            return Err(format!("Gemini 生图 HTTP {st}: {}", txt.chars().take(180).collect::<String>()));
        }
        let body: Value = res.json().await.map_err(|e| e.to_string())?;
        if let Some(parts) = body
            .get("candidates")
            .and_then(Value::as_array)
            .and_then(|c| c.first())
            .and_then(|c| c.get("content"))
            .and_then(|c| c.get("parts"))
            .and_then(Value::as_array)
        {
            for p in parts {
                if let Some(inline) = p.get("inlineData").or_else(|| p.get("inline_data")) {
                    let b64 = inline.get("data").and_then(Value::as_str).unwrap_or("");
                    let mime = inline
                        .get("mimeType")
                        .or_else(|| inline.get("mime_type"))
                        .and_then(Value::as_str)
                        .unwrap_or("image/png");
                    if !b64.is_empty() {
                        return Ok(json!({
                            "ok": true,
                            "mimeType": mime,
                            "dataBase64": b64,
                            "model": img_model,
                        }));
                    }
                }
            }
        }
        return Err("Gemini 未返回 inlineData 图像".to_string());
    }

    if proto == "anthropic" && explicit_model.is_empty() {
        return Err("Anthropic 协议无原生点阵生图端点，自动切换高清矢量插图引擎".to_string());
    }

    let root = trim_suffix_ci(
        trim_suffix_ci(raw_url, "/chat/completions"),
        "/images/generations",
    );
    let endpoint = format!("{root}/images/generations");
    let img_model = if !explicit_model.is_empty() {
        explicit_model
    } else if root.to_ascii_lowercase().contains("siliconflow") {
        "Kwai-Kolors/Kolors"
    } else if root.to_ascii_lowercase().contains("bigmodel.cn") {
        "cogview-3-flash"
    } else {
        "dall-e-3"
    };

    let mut req_body = json!({
        "model": img_model,
        "prompt": prompt,
        "n": 1,
        "size": size,
        "response_format": "b64_json"
    });
    let mut res = state
        .http_client
        .post(&endpoint)
        .timeout(Duration::from_secs(60))
        .header("Authorization", format!("Bearer {api_key}"))
        .json(&req_body)
        .send()
        .await
        .map_err(|e| format!("生图接口请求失败: {e}"))?;

    if res.status().as_u16() == 400 || res.status().as_u16() == 422 {
        // 部分生图网关不支持 response_format 字段，回退为默认 URL 模式重试
        if let Some(obj) = req_body.as_object_mut() {
            obj.remove("response_format");
        }
        res = state
            .http_client
            .post(&endpoint)
            .timeout(Duration::from_secs(60))
            .header("Authorization", format!("Bearer {api_key}"))
            .json(&req_body)
            .send()
            .await
            .map_err(|e| format!("生图接口重试失败: {e}"))?;
    }

    if !res.status().is_success() {
        let st = res.status().as_u16();
        let txt = res.text().await.unwrap_or_default();
        return Err(format!(
            "生图接口 HTTP {st}: {}",
            txt.chars().take(180).collect::<String>()
        ));
    }

    let body: Value = res
        .json()
        .await
        .map_err(|e| format!("解析生图响应失败: {e}"))?;
    let first = body
        .get("data")
        .and_then(Value::as_array)
        .and_then(|a| a.first())
        .or_else(|| {
            body.get("images")
                .and_then(Value::as_array)
                .and_then(|a| a.first())
        })
        .ok_or_else(|| "生图接口未返回图像数组".to_string())?;

    if let Some(b64) = first
        .get("b64_json")
        .or_else(|| first.get("base64"))
        .and_then(Value::as_str)
        .filter(|s| !s.is_empty())
    {
        return Ok(json!({
            "ok": true,
            "mimeType": "image/png",
            "dataBase64": b64,
            "model": img_model,
        }));
    }

    if let Some(img_url) = first.get("url").and_then(Value::as_str).filter(|s| !s.is_empty()) {
        if let Some((head, payload_b64)) = img_url.split_once(";base64,") {
            let mime = head.strip_prefix("data:").unwrap_or("image/png");
            return Ok(json!({
                "ok": true,
                "mimeType": mime,
                "dataBase64": payload_b64,
                "model": img_model,
            }));
        }
        let dl = state
            .http_client
            .get(img_url)
            .timeout(Duration::from_secs(45))
            .send()
            .await
            .map_err(|e| format!("下载生成图片失败: {e}"))?;
        if !dl.status().is_success() {
            return Err(format!("下载生成图片 HTTP {}", dl.status().as_u16()));
        }
        let mime = dl
            .headers()
            .get(reqwest::header::CONTENT_TYPE)
            .and_then(|v| v.to_str().ok())
            .and_then(|s| s.split(';').next())
            .filter(|s| s.starts_with("image/"))
            .unwrap_or("image/png")
            .to_string();
        let bytes = dl.bytes().await.map_err(|e| e.to_string())?;
        return Ok(json!({
            "ok": true,
            "mimeType": mime,
            "dataBase64": BASE64.encode(&bytes),
            "model": img_model,
        }));
    }

    Err("生图接口响应缺少 b64_json 或 url".to_string())
}

fn sanitize_gemini_schema(schema: &Value) -> Value {
    sanitize_gemini_schema_inner(schema, true)
}

/// 规范化 OpenAI / DeepSeek / Kimi / Anthropic / OpenRouter 通用 JSON Schema：
/// 消除 `type: ["string", "object"]` 等联合数组与缺少 `properties` 的裸 `object`，防止严格网关语法编译器返回 HTTP 400。
fn sanitize_standard_json_schema(schema: &Value) -> Value {
    sanitize_standard_json_schema_inner(schema, true)
}

fn sanitize_standard_json_schema_inner(schema: &Value, is_root: bool) -> Value {
    match schema {
        Value::Array(arr) => Value::Array(
            arr.iter()
                .map(|v| sanitize_standard_json_schema_inner(v, false))
                .collect(),
        ),
        Value::Object(map) => {
            let mut out = Map::new();
            let mut resolved_type: Option<String> = None;

            if let Some(tval) = map.get("type") {
                match tval {
                    Value::Array(arr) => {
                        let non_null: Vec<&str> = arr
                            .iter()
                            .filter_map(Value::as_str)
                            .filter(|s| *s != "null")
                            .collect();
                        let chosen = if map.contains_key("properties") && non_null.contains(&"object") {
                            "object"
                        } else if map.contains_key("items") && non_null.contains(&"array") {
                            "array"
                        } else if non_null.contains(&"string") {
                            "string"
                        } else {
                            non_null.first().copied().unwrap_or("string")
                        };
                        resolved_type = Some(chosen.to_string());
                    }
                    Value::String(s) => {
                        resolved_type = Some(s.clone());
                    }
                    _ => {}
                }
            }

            for (k, v) in map {
                if k == "type" {
                    continue;
                }
                if resolved_type.as_deref() != Some("object")
                    && (k == "properties" || k == "required")
                {
                    continue;
                }
                if resolved_type.as_deref() != Some("array") && k == "items" {
                    continue;
                }
                let next_val = if k == "properties" {
                    if let Value::Object(props) = v {
                        let mut clean_props = Map::new();
                        for (pk, pv) in props {
                            clean_props
                                .insert(pk.clone(), sanitize_standard_json_schema_inner(pv, false));
                        }
                        Value::Object(clean_props)
                    } else {
                        sanitize_standard_json_schema_inner(v, false)
                    }
                } else {
                    sanitize_standard_json_schema_inner(v, false)
                };
                out.insert(k.clone(), next_val);
            }

            if let Some(rt) = resolved_type {
                if !is_root && rt == "object" && !out.contains_key("properties") {
                    out.insert("properties".to_string(), json!({}));
                }
                out.insert("type".to_string(), Value::String(rt));
            }
            Value::Object(out)
        }
        other => other.clone(),
    }
}

fn sanitize_gemini_schema_inner(schema: &Value, is_root: bool) -> Value {
    match schema {
        Value::Array(arr) => {
            Value::Array(arr.iter().map(|v| sanitize_gemini_schema_inner(v, false)).collect())
        }
        Value::Object(map) => {
            let mut out = Map::new();
            let mut nullable = false;
            let mut resolved_type: Option<String> = None;

            if let Some(tval) = map.get("type") {
                match tval {
                    Value::Array(arr) => {
                        let mut non_null = Vec::new();
                        for item in arr {
                            if let Some(s) = item.as_str() {
                                if s == "null" {
                                    nullable = true;
                                } else {
                                    non_null.push(s);
                                }
                            }
                        }
                        let chosen = if map.contains_key("properties")
                            && non_null.contains(&"object")
                        {
                            "object"
                        } else if map.contains_key("items") && non_null.contains(&"array") {
                            "array"
                        } else if non_null.contains(&"string") {
                            "string"
                        } else {
                            non_null.first().copied().unwrap_or("string")
                        };
                        resolved_type = Some(chosen.to_string());
                    }
                    Value::String(s) => {
                        resolved_type = Some(s.clone());
                    }
                    _ => {}
                }
            }

            for (k, v) in map {
                if k == "additionalProperties" || k == "$schema" || k == "type" {
                    continue;
                }
                if resolved_type.as_deref() != Some("object")
                    && (k == "properties" || k == "required")
                {
                    continue;
                }
                if resolved_type.as_deref() != Some("array") && k == "items" {
                    continue;
                }
                let next_val = if k == "properties" {
                    if let Value::Object(props) = v {
                        let mut clean_props = Map::new();
                        for (pk, pv) in props {
                            clean_props.insert(pk.clone(), sanitize_gemini_schema_inner(pv, false));
                        }
                        Value::Object(clean_props)
                    } else {
                        sanitize_gemini_schema_inner(v, false)
                    }
                } else {
                    sanitize_gemini_schema_inner(v, false)
                };
                out.insert(k.clone(), next_val);
            }

            if let Some(rt) = resolved_type {
                // Gemini 要求非根层级的 OBJECT 类型必须包含非空 properties；若为空对象Schema则补一个通用字段描述避免 400
                if !is_root && rt == "object" {
                    let empty_props = out
                        .get("properties")
                        .and_then(Value::as_object)
                        .map(|m| m.is_empty())
                        .unwrap_or(true);
                    if empty_props {
                        out.insert(
                            "properties".to_string(),
                            json!({ "text": { "type": "string" } }),
                        );
                    }
                }
                out.insert("type".to_string(), Value::String(rt));
            }
            if nullable {
                out.insert("nullable".to_string(), Value::Bool(true));
            }
            Value::Object(out)
        }
        other => other.clone(),
    }
}

fn safe_json_parse(raw: Option<&Value>, fallback: Value) -> Value {
    let Some(v) = raw else {
        return fallback;
    };
    if v.is_object() || v.is_array() {
        return v.clone();
    }
    if let Some(s) = v.as_str() {
        serde_json::from_str(s).unwrap_or(fallback)
    } else {
        fallback
    }
}

#[derive(Debug, Clone)]
struct ToolSlot {
    id: String,
    name: String,
    raw_arguments: String,
    extra_content: Option<Value>,
    thought_signature: Option<String>,
}

fn finalize_tool_slots(slots: &BTreeMap<usize, ToolSlot>) -> Vec<Value> {
    slots
        .values()
        .filter(|s| !s.name.is_empty())
        .map(|slot| {
            let id = if slot.id.is_empty() {
                format!("call_{}", &Uuid::new_v4().to_string()[..8])
            } else {
                slot.id.clone()
            };
            let raw_args = if slot.raw_arguments.is_empty() {
                "{}".to_string()
            } else {
                slot.raw_arguments.clone()
            };
            let parsed: Value = serde_json::from_str(&raw_args).unwrap_or_else(|_| json!({}));
            let mut obj = json!({
                "id": id,
                "name": slot.name,
                "arguments": parsed,
                "rawArguments": raw_args,
            });
            if let Some(ec) = &slot.extra_content {
                obj["extra_content"] = ec.clone();
            }
            if let Some(sig) = &slot.thought_signature {
                if !sig.is_empty() {
                    obj["thoughtSignature"] = Value::String(sig.clone());
                }
            }
            obj
        })
        .collect()
}

/// 启动多协议 SSE 流式生成与原生 Tool Calling 任务（实时回传 `reasoning`、`tool_progress`、`delta`、`done` / `error` / `aborted`）。
pub fn start_ai_stream(
    state: &Arc<AppState>,
    window_id: u32,
    payload: &Value,
) -> Result<Value, String> {
    let request_id = payload
        .get("requestId")
        .and_then(Value::as_str)
        .filter(|s| !s.is_empty())
        .map(String::from)
        .unwrap_or_else(|| Uuid::new_v4().to_string());
    let raw_url = payload
        .get("baseUrl")
        .and_then(Value::as_str)
        .unwrap_or("")
        .trim()
        .trim_end_matches('/')
        .to_string();
    let api_key = payload
        .get("apiKey")
        .and_then(Value::as_str)
        .unwrap_or("")
        .trim()
        .to_string();
    let model = payload
        .get("model")
        .and_then(Value::as_str)
        .unwrap_or("")
        .trim()
        .to_string();
    let proto = resolve_ai_protocol(payload).to_string();
    let messages = payload
        .get("messages")
        .and_then(Value::as_array)
        .cloned()
        .unwrap_or_default();
    let tools: Vec<Value> = payload
        .get("tools")
        .and_then(Value::as_array)
        .map(|arr| {
            arr.iter()
                .filter(|t| {
                    t.get("name")
                        .and_then(Value::as_str)
                        .map(|n| !n.is_empty())
                        .unwrap_or(false)
                })
                .cloned()
                .collect()
        })
        .unwrap_or_default();
    let temperature = payload
        .get("temperature")
        .and_then(Value::as_f64)
        .filter(|n| n.is_finite())
        .unwrap_or(0.4);
    let tool_choice = payload
        .get("toolChoice")
        .cloned()
        .unwrap_or_else(|| Value::String("auto".to_string()));
    let fast_mode = payload
        .get("fastMode")
        .and_then(Value::as_bool)
        .unwrap_or(false);

    if api_key.is_empty() {
        return Err("请先配置有效的 API Key".to_string());
    }
    if !(raw_url.starts_with("http://")
        || raw_url.starts_with("https://")
        || raw_url.starts_with("HTTP://")
        || raw_url.starts_with("HTTPS://"))
    {
        return Err("请先配置有效的 API Base URL".to_string());
    }
    if model.is_empty() {
        return Err("请先选择一个模型".to_string());
    }

    let state_clone = Arc::clone(state);
    let req_id_clone = request_id.clone();

    let join_handle = state.runtime.spawn(async move {
        let res = run_ai_stream_task(
            &state_clone,
            window_id,
            &req_id_clone,
            &proto,
            &raw_url,
            &api_key,
            &model,
            temperature,
            fast_mode,
            &messages,
            &tools,
            &tool_choice,
        )
        .await;

        if let Err(err_msg) = res {
            state_clone.emit_to_window(
                window_id,
                "ai:stream-event",
                &json!({
                    "requestId": req_id_clone,
                    "type": "error",
                    "error": err_msg,
                }),
            );
        }
        if let Ok(mut streams) = state_clone.ai_streams.lock() {
            streams.remove(&req_id_clone);
        }
    });

    if let Ok(mut streams) = state.ai_streams.lock() {
        streams.insert(
            request_id.clone(),
            crate::app_state::ActiveAiStream {
                window_id,
                abort_handle: join_handle.abort_handle(),
            },
        );
    }

    Ok(json!({ "requestId": request_id }))
}

/// 立即取消正在进行的 AI 流式请求并向渲染层通知 `aborted`。
pub fn abort_ai_stream(state: &AppState, request_id: &str) -> bool {
    let removed = state
        .ai_streams
        .lock()
        .ok()
        .and_then(|mut g| g.remove(request_id));
    if let Some(entry) = removed {
        entry.abort_handle.abort();
        state.emit_to_window(
            entry.window_id,
            "ai:stream-event",
            &json!({
                "requestId": request_id,
                "type": "aborted",
            }),
        );
    }
    true
}

/// 窗口关闭时自动中断归属于该窗口的所有流式 AI 任务。
pub fn abort_window_ai_streams(state: &AppState, window_id: u32) {
    if let Ok(mut guard) = state.ai_streams.lock() {
        let ids: Vec<String> = guard
            .iter()
            .filter(|(_, s)| s.window_id == window_id)
            .map(|(k, _)| k.clone())
            .collect();
        for id in ids {
            if let Some(entry) = guard.remove(&id) {
                entry.abort_handle.abort();
            }
        }
    }
}

/// 判断 OpenAI 兼容协议下的模型是否要求使用 `max_completion_tokens` 替代旧版 `max_tokens`。
fn model_uses_max_completion_tokens(model: &str) -> bool {
    let m = model.trim().to_ascii_lowercase();
    let bare = m.rsplit('/').next().unwrap_or(m.as_str());
    bare == "o1"
        || bare.starts_with("o1-")
        || bare.starts_with("o1.")
        || bare == "o3"
        || bare.starts_with("o3-")
        || bare.starts_with("o3.")
        || bare == "o4"
        || bare.starts_with("o4-")
        || bare.starts_with("o4.")
        || bare == "o5"
        || bare.starts_with("o5-")
        || bare.starts_with("o5.")
        || bare.starts_with("gpt-5")
        || bare.starts_with("gpt-6")
}

/// 判断模型是否原生弃用或禁止传入自定义 `temperature`（如新一代 Claude 4.7+/5.x/Fable 推理模型、OpenAI o1/o3/o4/gpt-5、DeepSeek Reasoner）。
fn model_disallows_temperature(proto: &str, model: &str) -> bool {
    let m = model.trim().to_ascii_lowercase();
    if m.is_empty() {
        return false;
    }
    if m.contains("thinking") || m.contains("reasoner") {
        return true;
    }
    if proto == "anthropic" || m.starts_with("claude-") {
        if m.contains("opus-4-7")
            || m.contains("opus-4.7")
            || m.contains("opus-4-8")
            || m.contains("opus-4.8")
            || m.contains("opus-5")
            || m.contains("sonnet-5")
            || m.contains("haiku-5")
            || m.contains("fable-5")
            || m.contains("claude-5")
        {
            return true;
        }
    }
    if m.starts_with("o1")
        || m.starts_with("o3")
        || m.starts_with("o4")
        || m.starts_with("o5")
        || m.starts_with("gpt-5")
        || m.starts_with("gpt-6")
        || m.contains("/o1")
        || m.contains("/o3")
        || m.contains("/o4")
        || m.contains("/o5")
        || m.contains("/gpt-5")
        || m.contains("/gpt-6")
    {
        return true;
    }
    false
}

/// 判断上游 HTTP 400/422 错误文本是否因 `temperature` 参数被弃用或不支持导致。
fn is_temperature_rejected_error(status: u16, err_text: &str) -> bool {
    if status != 400 && status != 422 {
        return false;
    }
    let lower = err_text.to_ascii_lowercase();
    lower.contains("temperature")
        && (lower.contains("deprecated")
            || lower.contains("not supported")
            || lower.contains("unsupported")
            || lower.contains("thinking")
            || lower.contains("only the default")
            || lower.contains("invalid")
            || lower.contains("cannot be set")
            || lower.contains("not allowed"))
}

/// 判断上游 HTTP 400/422 错误文本是否因 `cache_control` 或 `system` 缓存块格式不被老旧中转支持导致。
fn is_prompt_cache_rejected_error(status: u16, err_text: &str) -> bool {
    if status != 400 && status != 422 {
        return false;
    }
    let lower = err_text.to_ascii_lowercase();
    lower.contains("cache_control")
        || lower.contains("ephemeral")
        || (lower.contains("system")
            && (lower.contains("expected a string")
                || lower.contains("must be a string")
                || lower.contains("cannot unmarshal array")))
}

#[derive(Debug, Clone)]
struct ThinkingSlot {
    block_type: String,
    thinking: String,
    signature: String,
    data: String,
}

#[allow(clippy::too_many_arguments)]
async fn send_ai_protocol_request(
    state: &AppState,
    proto: &str,
    raw_url: &str,
    api_key: &str,
    model: &str,
    temperature: Option<f64>,
    fast_mode: bool,
    use_prompt_cache: bool,
    messages: &[Value],
    tools: &[Value],
    tool_choice: &Value,
) -> Result<reqwest::Response, String> {
    let req_builder = if proto == "anthropic" {
        let root = trim_suffix_ci(raw_url, "/messages");
        let system_text = messages
            .iter()
            .filter(|m| m.get("role").and_then(Value::as_str) == Some("system"))
            .filter_map(|m| m.get("content").and_then(Value::as_str))
            .collect::<Vec<_>>()
            .join("\n\n");

        let mut convo: Vec<Value> = Vec::new();
        for m in messages {
            let role = m.get("role").and_then(Value::as_str).unwrap_or("user");
            if role == "system" {
                continue;
            }
            if role == "tool" {
                let content_str = match m.get("content") {
                    Some(Value::String(s)) => s.clone(),
                    Some(other) => serde_json::to_string(other).unwrap_or_else(|_| "{}".to_string()),
                    None => "{}".to_string(),
                };
                let block = json!({
                    "type": "tool_result",
                    "tool_use_id": m.get("tool_call_id").and_then(Value::as_str).unwrap_or(""),
                    "content": content_str,
                });
                let appended = if let Some(last) = convo.last_mut() {
                    if last.get("role").and_then(Value::as_str) == Some("user") {
                        if let Some(arr) = last.get_mut("content").and_then(Value::as_array_mut) {
                            if arr.first().and_then(|b| b.get("type")).and_then(Value::as_str)
                                == Some("tool_result")
                            {
                                arr.push(block.clone());
                                true
                            } else {
                                false
                            }
                        } else {
                            false
                        }
                    } else {
                        false
                    }
                } else {
                    false
                };
                if !appended {
                    convo.push(json!({ "role": "user", "content": [block] }));
                }
            } else if role == "assistant"
                && m.get("tool_calls")
                    .and_then(Value::as_array)
                    .map(|a| !a.is_empty())
                    .unwrap_or(false)
            {
                let mut parts = Vec::new();
                if let Some(tb_arr) = m.get("thinking_blocks").and_then(Value::as_array) {
                    for tb in tb_arr {
                        let btype = tb.get("type").and_then(Value::as_str).unwrap_or("");
                        if btype == "thinking" {
                            let sig = tb.get("signature").and_then(Value::as_str).unwrap_or("");
                            if !sig.is_empty() {
                                parts.push(json!({
                                    "type": "thinking",
                                    "thinking": tb.get("thinking").and_then(Value::as_str).unwrap_or(""),
                                    "signature": sig,
                                }));
                            }
                        } else if btype == "redacted_thinking" {
                            let dat = tb.get("data").and_then(Value::as_str).unwrap_or("");
                            if !dat.is_empty() {
                                parts.push(json!({
                                    "type": "redacted_thinking",
                                    "data": dat,
                                }));
                            }
                        }
                    }
                }
                if let Some(text) = m.get("content").and_then(Value::as_str) {
                    if !text.is_empty() {
                        parts.push(json!({ "type": "text", "text": text }));
                    }
                }
                for tc in m.get("tool_calls").and_then(Value::as_array).unwrap() {
                    let id = tc
                        .get("id")
                        .and_then(Value::as_str)
                        .filter(|s| !s.is_empty())
                        .map(String::from)
                        .unwrap_or_else(|| format!("toolu_{}", &Uuid::new_v4().to_string()[..8]));
                    parts.push(json!({
                        "type": "tool_use",
                        "id": id,
                        "name": tc.get("name").and_then(Value::as_str).unwrap_or(""),
                        "input": safe_json_parse(tc.get("arguments"), json!({})),
                    }));
                }
                convo.push(json!({ "role": "assistant", "content": parts }));
            } else {
                let text = m.get("content").and_then(Value::as_str).unwrap_or("");
                let imgs = extract_message_images(m);
                if text.trim().is_empty() && imgs.is_empty() {
                    continue;
                }
                let norm_role = if role == "assistant" { "assistant" } else { "user" };
                if !imgs.is_empty() {
                    let mut parts: Vec<Value> = imgs
                        .into_iter()
                        .map(|(mime, b64)| {
                            json!({
                                "type": "image",
                                "source": {
                                    "type": "base64",
                                    "media_type": mime,
                                    "data": b64,
                                }
                            })
                        })
                        .collect();
                    let effective_text = if text.trim().is_empty() {
                        "请查看附图。"
                    } else {
                        text
                    };
                    parts.push(json!({ "type": "text", "text": effective_text }));

                    let merged_into_prev = if let Some(last) = convo.last_mut() {
                        if last.get("role").and_then(Value::as_str) == Some(norm_role) {
                            if let Some(prev_str) =
                                last.get("content").and_then(Value::as_str).map(String::from)
                            {
                                let mut combined = vec![json!({ "type": "text", "text": prev_str })];
                                combined.extend(parts.clone());
                                last["content"] = Value::Array(combined);
                                true
                            } else if let Some(arr) =
                                last.get_mut("content").and_then(Value::as_array_mut)
                            {
                                if arr.first().and_then(|b| b.get("type")).and_then(Value::as_str)
                                    != Some("tool_result")
                                {
                                    arr.extend(parts.clone());
                                    true
                                } else {
                                    false
                                }
                            } else {
                                false
                            }
                        } else {
                            false
                        }
                    } else {
                        false
                    };
                    if !merged_into_prev {
                        convo.push(json!({
                            "role": norm_role,
                            "content": parts,
                        }));
                    }
                } else {
                    // 若相邻两条同为纯文本同角色消息（例如上一轮因报错未产出回复），自动合并避免 Anthropic 报连续相同角色 400 错误。
                    let merged = if let Some(last) = convo.last_mut() {
                        if last.get("role").and_then(Value::as_str) == Some(norm_role)
                            && last.get("content").and_then(Value::as_str).is_some()
                        {
                            let prev = last
                                .get("content")
                                .and_then(Value::as_str)
                                .unwrap_or("")
                                .to_string();
                            last["content"] = Value::String(format!("{prev}\n\n{text}"));
                            true
                        } else {
                            false
                        }
                    } else {
                        false
                    };
                    if !merged {
                        convo.push(json!({
                            "role": norm_role,
                            "content": text,
                        }));
                    }
                }
            }
        }

        let mut body = json!({
            "model": model,
            "max_tokens": 8192,
            "stream": true,
            "messages": convo,
        });
        if let Some(temp) = temperature {
            body["temperature"] = json!(temp);
        }
        if !system_text.is_empty() {
            if use_prompt_cache {
                body["system"] = json!([{
                    "type": "text",
                    "text": system_text,
                    "cache_control": { "type": "ephemeral" }
                }]);
            } else {
                body["system"] = Value::String(system_text);
            }
        }
        if !tools.is_empty() {
            let mut tool_defs: Vec<Value> = tools
                .iter()
                .map(|t| {
                    let raw_schema = t
                        .get("inputSchema")
                        .cloned()
                        .unwrap_or_else(|| json!({"type":"object","properties":{}}));
                    json!({
                        "name": t.get("name").and_then(Value::as_str).unwrap_or(""),
                        "description": t.get("description").and_then(Value::as_str).unwrap_or(""),
                        "input_schema": sanitize_standard_json_schema(&raw_schema),
                    })
                })
                .collect();
            if use_prompt_cache {
                if let Some(last_tool) = tool_defs.last_mut() {
                    if let Some(obj) = last_tool.as_object_mut() {
                        obj.insert("cache_control".to_string(), json!({ "type": "ephemeral" }));
                    }
                }
            }
            body["tools"] = Value::Array(tool_defs);
        }

        state
            .http_client
            .post(format!("{root}/messages"))
            .header("x-api-key", api_key)
            .header("Authorization", format!("Bearer {api_key}"))
            .header("anthropic-version", "2023-06-01")
            .json(&body)
    } else if proto == "gemini" {
        let root = strip_gemini_models_tail(raw_url);
        let endpoint = format!(
            "{root}/models/{}:streamGenerateContent?alt=sse&key={}",
            url_encode_component(model),
            url_encode_component(api_key)
        );
        let system_text = messages
            .iter()
            .filter(|m| m.get("role").and_then(Value::as_str) == Some("system"))
            .filter_map(|m| m.get("content").and_then(Value::as_str))
            .collect::<Vec<_>>()
            .join("\n\n");

        let mut contents: Vec<Value> = Vec::new();
        for m in messages {
            let role = m.get("role").and_then(Value::as_str).unwrap_or("user");
            if role == "system" {
                continue;
            }
            if role == "tool" {
                let raw_text = m.get("content").and_then(Value::as_str).unwrap_or("");
                let part = json!({
                    "functionResponse": {
                        "name": m.get("name").and_then(Value::as_str).unwrap_or("tool"),
                        "response": {
                            "result": safe_json_parse(m.get("content"), json!({ "text": raw_text }))
                        }
                    }
                });
                let appended = if let Some(last) = contents.last_mut() {
                    if last.get("role").and_then(Value::as_str) == Some("user") {
                        if let Some(arr) = last.get_mut("parts").and_then(Value::as_array_mut) {
                            if arr
                                .first()
                                .and_then(|p| p.get("functionResponse"))
                                .is_some()
                            {
                                arr.push(part.clone());
                                true
                            } else {
                                false
                            }
                        } else {
                            false
                        }
                    } else {
                        false
                    }
                } else {
                    false
                };
                if !appended {
                    contents.push(json!({ "role": "user", "parts": [part] }));
                }
            } else if role == "assistant"
                && m.get("tool_calls")
                    .and_then(Value::as_array)
                    .map(|a| !a.is_empty())
                    .unwrap_or(false)
            {
                let mut parts = Vec::new();
                if let Some(text) = m.get("content").and_then(Value::as_str) {
                    if !text.is_empty() {
                        parts.push(json!({ "text": text }));
                    }
                }
                for tc in m.get("tool_calls").and_then(Value::as_array).unwrap() {
                    let mut fc_part = json!({
                        "functionCall": {
                            "name": tc.get("name").and_then(Value::as_str).unwrap_or(""),
                            "args": safe_json_parse(tc.get("arguments"), json!({})),
                        }
                    });
                    if let Some(sig) = tc
                        .get("thoughtSignature")
                        .or_else(|| tc.get("thought_signature"))
                        .and_then(Value::as_str)
                        .filter(|s| !s.is_empty())
                    {
                        fc_part["thoughtSignature"] = Value::String(sig.to_string());
                    }
                    parts.push(fc_part);
                }
                contents.push(json!({ "role": "model", "parts": parts }));
            } else {
                let text = m.get("content").and_then(Value::as_str).unwrap_or("");
                let imgs = extract_message_images(m);
                if text.trim().is_empty() && imgs.is_empty() {
                    continue;
                }
                let mut parts: Vec<Value> = imgs
                    .into_iter()
                    .map(|(mime, b64)| {
                        json!({
                            "inlineData": {
                                "mimeType": mime,
                                "data": b64,
                            }
                        })
                    })
                    .collect();
                let effective_text = if text.trim().is_empty() {
                    "请查看附图。"
                } else {
                    text
                };
                parts.push(json!({ "text": effective_text }));
                contents.push(json!({
                    "role": if role == "assistant" { "model" } else { "user" },
                    "parts": parts,
                }));
            }
        }

        let mut body = json!({
            "contents": contents,
        });
        let mut gen_cfg = Map::new();
        if let Some(temp) = temperature {
            gen_cfg.insert("temperature".to_string(), json!(temp));
        }
        if fast_mode && model.to_ascii_lowercase().contains("flash") {
            gen_cfg.insert(
                "thinkingConfig".to_string(),
                json!({ "thinkingBudget": 0 }),
            );
        }
        if !gen_cfg.is_empty() {
            body["generationConfig"] = Value::Object(gen_cfg);
        }
        if !system_text.is_empty() {
            body["systemInstruction"] = json!({ "parts": [{ "text": system_text }] });
        }
        if !tools.is_empty() {
            let decls: Vec<Value> = tools
                .iter()
                .map(|t| {
                    let schema = t
                        .get("inputSchema")
                        .cloned()
                        .unwrap_or_else(|| json!({"type":"object","properties":{}}));
                    json!({
                        "name": t.get("name").and_then(Value::as_str).unwrap_or(""),
                        "description": t.get("description").and_then(Value::as_str).unwrap_or(""),
                        "parameters": sanitize_gemini_schema(&schema),
                    })
                })
                .collect();
            body["tools"] = json!([{ "functionDeclarations": decls }]);
        }

        state.http_client.post(endpoint).json(&body)
    } else {
        let endpoint = if raw_url.to_ascii_lowercase().ends_with("/chat/completions") {
            raw_url.to_string()
        } else {
            format!("{raw_url}/chat/completions")
        };

        let openai_msgs: Vec<Value> = messages
            .iter()
            .filter_map(|m| {
                let role = m.get("role").and_then(Value::as_str).unwrap_or("user");
                if role == "tool" {
                    let content_str = match m.get("content") {
                        Some(Value::String(s)) => s.clone(),
                        Some(other) => {
                            serde_json::to_string(other).unwrap_or_else(|_| "{}".to_string())
                        }
                        None => "{}".to_string(),
                    };
                    let mut obj = json!({
                        "role": "tool",
                        "tool_call_id": m.get("tool_call_id").and_then(Value::as_str).unwrap_or(""),
                        "content": content_str,
                    });
                    if let Some(name) = m.get("name").and_then(Value::as_str) {
                        if !name.is_empty() {
                            obj["name"] = Value::String(name.to_string());
                        }
                    }
                    return Some(obj);
                }
                if role == "assistant"
                    && m.get("tool_calls")
                        .and_then(Value::as_array)
                        .map(|a| !a.is_empty())
                        .unwrap_or(false)
                {
                    let tcs: Vec<Value> = m
                        .get("tool_calls")
                        .and_then(Value::as_array)
                        .unwrap()
                        .iter()
                        .map(|tc| {
                            let id = tc
                                .get("id")
                                .and_then(Value::as_str)
                                .filter(|s| !s.is_empty())
                                .map(String::from)
                                .unwrap_or_else(|| {
                                    format!("call_{}", &Uuid::new_v4().to_string()[..8])
                                });
                            let args_str = match tc.get("arguments") {
                                Some(Value::String(s)) => s.clone(),
                                Some(other) => serde_json::to_string(other)
                                    .unwrap_or_else(|_| "{}".to_string()),
                                None => "{}".to_string(),
                            };
                            let mut tc_obj = json!({
                                "id": id,
                                "type": "function",
                                "function": {
                                    "name": tc.get("name").and_then(Value::as_str).unwrap_or(""),
                                    "arguments": args_str,
                                }
                            });
                            if let Some(ec) = tc.get("extra_content") {
                                if ec.is_object() {
                                    tc_obj["extra_content"] = ec.clone();
                                }
                            } else if let Some(sig) = tc
                                .get("thoughtSignature")
                                .and_then(Value::as_str)
                                .filter(|s| !s.is_empty())
                            {
                                tc_obj["extra_content"] = json!({
                                    "google": { "thought_signature": sig }
                                });
                            }
                            tc_obj
                        })
                        .collect();
                    let content_val = m
                        .get("content")
                        .and_then(Value::as_str)
                        .filter(|s| !s.is_empty())
                        .map(|s| Value::String(s.to_string()))
                        .unwrap_or(Value::Null);
                    let mut out = json!({
                        "role": "assistant",
                        "content": content_val,
                        "tool_calls": tcs,
                    });
                    if let Some(rc) = m.get("reasoning_content").and_then(Value::as_str) {
                        if !rc.is_empty() {
                            out["reasoning_content"] = Value::String(rc.to_string());
                        }
                    }
                    return Some(out);
                }
                let text = m.get("content").and_then(Value::as_str).unwrap_or("");
                let imgs = if role == "user" {
                    extract_message_images(m)
                } else {
                    Vec::new()
                };
                if role != "system" && text.trim().is_empty() && imgs.is_empty() {
                    return None;
                }
                if !imgs.is_empty() {
                    let effective_text = if text.trim().is_empty() {
                        "请查看附图。"
                    } else {
                        text
                    };
                    let mut parts = vec![json!({ "type": "text", "text": effective_text })];
                    for (mime, b64) in imgs {
                        parts.push(json!({
                            "type": "image_url",
                            "image_url": {
                                "url": format!("data:{mime};base64,{b64}")
                            }
                        }));
                    }
                    return Some(json!({
                        "role": role,
                        "content": parts,
                    }));
                }
                Some(json!({
                    "role": role,
                    "content": text,
                }))
            })
            .collect();

        let mut body = json!({
            "model": model,
            "messages": openai_msgs,
            "stream": true,
        });
        if let Some(temp) = temperature {
            body["temperature"] = json!(temp);
        }
        if !tools.is_empty() {
            let lower_url = raw_url.to_ascii_lowercase();
            let lower_model = model.to_ascii_lowercase();
            let is_gemini_openai = lower_url.contains("generativelanguage.googleapis.com")
                || lower_model.contains("gemini")
                || lower_model.contains("learnlm");
            body["tools"] = Value::Array(
                tools
                    .iter()
                    .map(|t| {
                        let raw_schema = t
                            .get("inputSchema")
                            .cloned()
                            .unwrap_or_else(|| json!({"type":"object","properties":{}}));
                        let params = if is_gemini_openai {
                            sanitize_gemini_schema(&raw_schema)
                        } else {
                            sanitize_standard_json_schema(&raw_schema)
                        };
                        json!({
                            "type": "function",
                            "function": {
                                "name": t.get("name").and_then(Value::as_str).unwrap_or(""),
                                "description": t.get("description").and_then(Value::as_str).unwrap_or(""),
                                "parameters": params,
                            }
                        })
                    })
                    .collect(),
            );
            body["tool_choice"] = tool_choice.clone();
        }

        state
            .http_client
            .post(endpoint)
            .header("Authorization", format!("Bearer {api_key}"))
            .json(&body)
    };

    req_builder
        .send()
        .await
        .map_err(|e| format!("AI 接口请求失败: {e}"))
}

#[allow(clippy::too_many_arguments)]
async fn run_ai_stream_task(
    state: &AppState,
    window_id: u32,
    request_id: &str,
    proto: &str,
    raw_url: &str,
    api_key: &str,
    model: &str,
    temperature: f64,
    fast_mode: bool,
    messages: &[Value],
    tools: &[Value],
    tool_choice: &Value,
) -> Result<(), String> {
    let initial_temp = if model_disallows_temperature(proto, model) {
        None
    } else {
        Some(temperature)
    };
    let initial_prompt_cache = proto == "anthropic";

    state.emit_to_window(
        window_id,
        "ai:stream-event",
        &json!({
            "requestId": request_id,
            "type": "phase",
            "phase": "connecting",
            "proto": proto,
            "model": model,
            "toolCount": tools.len(),
        }),
    );

    let first_res = send_ai_protocol_request(
        state,
        proto,
        raw_url,
        api_key,
        model,
        initial_temp,
        fast_mode,
        initial_prompt_cache,
        messages,
        tools,
        tool_choice,
    )
    .await?;

    let res = if !first_res.status().is_success() {
        let status = first_res.status().as_u16();
        let err_text = first_res.text().await.unwrap_or_default();
        let thinking_cfg_rejected = fast_mode
            && (status == 400 || status == 422)
            && err_text.to_ascii_lowercase().contains("thinking");
        let has_images = messages.iter().any(|m| !extract_message_images(m).is_empty());
        let vision_rejected = has_images && is_vision_unsupported_error(status, &err_text);
        let cache_rejected =
            initial_prompt_cache && is_prompt_cache_rejected_error(status, &err_text);

        // 若中转站或新模型因不支持/已弃用 `temperature`、`thinkingConfig`、`cache_control` 或纯文本模型不支持视觉块返回 400/422，自动剔除可选字段透明重试一次！
        if (initial_temp.is_some() && is_temperature_rejected_error(status, &err_text))
            || thinking_cfg_rejected
            || vision_rejected
            || cache_rejected
        {
            state.emit_to_window(
                window_id,
                "ai:stream-event",
                &json!({
                    "requestId": request_id,
                    "type": "phase",
                    "phase": "retrying",
                }),
            );
            let retry_temp = if is_temperature_rejected_error(status, &err_text) {
                None
            } else {
                initial_temp
            };
            let retry_cache = if cache_rejected {
                false
            } else {
                initial_prompt_cache
            };
            let stripped_msgs: Vec<Value>;
            let retry_msgs: &[Value] = if vision_rejected {
                stripped_msgs = messages
                    .iter()
                    .map(|m| {
                        let mut cloned = m.clone();
                        if let Some(obj) = cloned.as_object_mut() {
                            obj.remove("images");
                        }
                        cloned
                    })
                    .collect();
                &stripped_msgs
            } else {
                messages
            };
            let retry_res = send_ai_protocol_request(
                state,
                proto,
                raw_url,
                api_key,
                model,
                retry_temp,
                false,
                retry_cache,
                retry_msgs,
                tools,
                tool_choice,
            )
            .await?;
            if retry_res.status().is_success() {
                retry_res
            } else {
                let retry_status = retry_res.status().as_u16();
                let retry_err = retry_res.text().await.unwrap_or_default();
                let snippet: String = retry_err.chars().take(240).collect();
                state.emit_to_window(
                    window_id,
                    "ai:stream-event",
                    &json!({
                        "requestId": request_id,
                        "type": "error",
                        "status": retry_status,
                        "error": format!("HTTP {retry_status}: {snippet}"),
                    }),
                );
                return Ok(());
            }
        } else {
            let snippet: String = err_text.chars().take(240).collect();
            state.emit_to_window(
                window_id,
                "ai:stream-event",
                &json!({
                    "requestId": request_id,
                    "type": "error",
                    "status": status,
                    "error": format!("HTTP {status}: {snippet}"),
                }),
            );
            return Ok(());
        }
    } else {
        first_res
    };

    state.emit_to_window(
        window_id,
        "ai:stream-event",
        &json!({
            "requestId": request_id,
            "type": "phase",
            "phase": "connected",
        }),
    );

    let mut full_text = String::new();
    let mut full_reasoning = String::new();
    let mut finish_reason = "stop".to_string();
    let mut tool_slots: BTreeMap<usize, ToolSlot> = BTreeMap::new();
    let mut thinking_slots: BTreeMap<usize, ThinkingSlot> = BTreeMap::new();
    let mut gemini_calls: Vec<Value> = Vec::new();
    let mut last_progress_at: HashMap<usize, Instant> = HashMap::new();
    let mut has_emitted_token = false;
    let mut last_heartbeat_at = Instant::now();
    let mut heartbeat_count: u32 = 0;

    let mut emit_tool_progress = |idx: usize, id: &str, name: &str, raw_args: &str, force: bool| {
        if name.is_empty() {
            return;
        }
        let now = Instant::now();
        if !force {
            if let Some(prev) = last_progress_at.get(&idx) {
                if now.duration_since(*prev) < Duration::from_millis(40) {
                    return;
                }
            }
        }
        last_progress_at.insert(idx, now);
        let tail: String = {
            let chars: Vec<char> = raw_args.chars().collect();
            let start = chars.len().saturating_sub(360);
            chars[start..].iter().collect()
        };
        state.emit_to_window(
            window_id,
            "ai:stream-event",
            &json!({
                "requestId": request_id,
                "type": "tool_progress",
                "index": idx,
                "id": if id.is_empty() { format!("slot_{idx}") } else { id.to_string() },
                "name": name,
                "argLength": raw_args.chars().count(),
                "rawTail": tail,
            }),
        );
    };

    let mut byte_stream = res.bytes_stream();
    let mut pending_bytes: Vec<u8> = Vec::new();
    let mut line_buffer = String::new();

    while let Some(chunk_res) = byte_stream.next().await {
        let chunk = chunk_res.map_err(|e| format!("读取 AI 流式数据中断: {e}"))?;
        pending_bytes.extend_from_slice(&chunk);

        match std::str::from_utf8(&pending_bytes) {
            Ok(valid_str) => {
                line_buffer.push_str(valid_str);
                pending_bytes.clear();
            }
            Err(utf8_err) => {
                let valid_up_to = utf8_err.valid_up_to();
                if valid_up_to > 0 {
                    if let Ok(valid_prefix) = std::str::from_utf8(&pending_bytes[..valid_up_to]) {
                        line_buffer.push_str(valid_prefix);
                    }
                    pending_bytes.drain(..valid_up_to);
                }
                if utf8_err.error_len().is_some() {
                    let lossy = String::from_utf8_lossy(&pending_bytes);
                    line_buffer.push_str(&lossy);
                    pending_bytes.clear();
                }
            }
        }

        while let Some(nl_pos) = line_buffer.find('\n') {
            let raw_line = line_buffer[..nl_pos].trim().to_string();
            line_buffer.drain(..=nl_pos);

            if raw_line.is_empty() {
                continue;
            }
            if !raw_line.starts_with("data:") {
                if !has_emitted_token
                    && (raw_line.starts_with(':') || raw_line.starts_with("event:"))
                    && last_heartbeat_at.elapsed() >= Duration::from_millis(750)
                {
                    last_heartbeat_at = Instant::now();
                    heartbeat_count = heartbeat_count.saturating_add(1);
                    state.emit_to_window(
                        window_id,
                        "ai:stream-event",
                        &json!({
                            "requestId": request_id,
                            "type": "phase",
                            "phase": "heartbeat",
                            "beat": heartbeat_count,
                        }),
                    );
                }
                continue;
            }
            let data = raw_line[5..].trim();
            if data == "[DONE]" {
                let final_calls = if proto == "gemini" {
                    gemini_calls
                } else {
                    finalize_tool_slots(&tool_slots)
                };
                let thinking_blocks: Vec<Value> = thinking_slots
                    .values()
                    .map(|ts| {
                        if ts.block_type == "redacted_thinking" {
                            json!({ "type": "redacted_thinking", "data": ts.data })
                        } else {
                            json!({
                                "type": "thinking",
                                "thinking": ts.thinking,
                                "signature": ts.signature,
                            })
                        }
                    })
                    .collect();
                state.emit_to_window(
                    window_id,
                    "ai:stream-event",
                    &json!({
                        "requestId": request_id,
                        "type": "done",
                        "content": full_text,
                        "reasoning": full_reasoning,
                        "thinkingBlocks": thinking_blocks,
                        "toolCalls": final_calls,
                        "finishReason": finish_reason,
                    }),
                );
                return Ok(());
            }

            let Ok(parsed) = serde_json::from_str::<Value>(data) else {
                continue;
            };

            if proto == "anthropic" {
                let ev_type = parsed.get("type").and_then(Value::as_str).unwrap_or("");
                if ev_type == "message_start" || ev_type == "ping" {
                    if !has_emitted_token
                        && (ev_type == "message_start"
                            || last_heartbeat_at.elapsed() >= Duration::from_millis(750))
                    {
                        last_heartbeat_at = Instant::now();
                        heartbeat_count = heartbeat_count.saturating_add(1);
                        state.emit_to_window(
                            window_id,
                            "ai:stream-event",
                            &json!({
                                "requestId": request_id,
                                "type": "phase",
                                "phase": "heartbeat",
                                "beat": heartbeat_count,
                            }),
                        );
                    }
                    continue;
                }
                if ev_type == "content_block_start" {
                    if let Some(cb) = parsed.get("content_block") {
                        let cb_type = cb.get("type").and_then(Value::as_str).unwrap_or("");
                        if cb_type == "tool_use" {
                            let idx = parsed
                                .get("index")
                                .and_then(Value::as_u64)
                                .map(|n| n as usize)
                                .unwrap_or(tool_slots.len());
                            let id = cb
                                .get("id")
                                .and_then(Value::as_str)
                                .filter(|s| !s.is_empty())
                                .map(String::from)
                                .unwrap_or_else(|| {
                                    format!("toolu_{}", &Uuid::new_v4().to_string()[..8])
                                });
                            let name = cb
                                .get("name")
                                .and_then(Value::as_str)
                                .unwrap_or("")
                                .to_string();
                            has_emitted_token = true;
                            emit_tool_progress(idx, &id, &name, "", true);
                            tool_slots.insert(
                                idx,
                                ToolSlot {
                                    id,
                                    name,
                                    raw_arguments: String::new(),
                                    extra_content: None,
                                    thought_signature: None,
                                },
                            );
                        } else if cb_type == "thinking" || cb_type == "redacted_thinking" {
                            let idx = parsed
                                .get("index")
                                .and_then(Value::as_u64)
                                .map(|n| n as usize)
                                .unwrap_or(thinking_slots.len());
                            let init_thinking = cb
                                .get("thinking")
                                .and_then(Value::as_str)
                                .unwrap_or("")
                                .to_string();
                            let init_sig = cb
                                .get("signature")
                                .and_then(Value::as_str)
                                .unwrap_or("")
                                .to_string();
                            let init_data = cb
                                .get("data")
                                .and_then(Value::as_str)
                                .unwrap_or("")
                                .to_string();
                            if !init_thinking.is_empty() {
                                has_emitted_token = true;
                                full_reasoning.push_str(&init_thinking);
                                state.emit_to_window(
                                    window_id,
                                    "ai:stream-event",
                                    &json!({
                                        "requestId": request_id,
                                        "type": "reasoning",
                                        "content": init_thinking,
                                    }),
                                );
                            }
                            thinking_slots.insert(
                                idx,
                                ThinkingSlot {
                                    block_type: cb_type.to_string(),
                                    thinking: init_thinking,
                                    signature: init_sig,
                                    data: init_data,
                                },
                            );
                        }
                    }
                } else if ev_type == "content_block_delta" {
                    if let Some(delta) = parsed.get("delta") {
                        let dtype = delta.get("type").and_then(Value::as_str).unwrap_or("");
                        let blk_idx = parsed
                            .get("index")
                            .and_then(Value::as_u64)
                            .map(|n| n as usize);
                        if dtype == "input_json_delta" {
                            let idx = blk_idx.unwrap_or_else(|| tool_slots.len().saturating_sub(1));
                            if let Some(slot) = tool_slots.get_mut(&idx) {
                                slot.raw_arguments.push_str(
                                    delta
                                        .get("partial_json")
                                        .and_then(Value::as_str)
                                        .unwrap_or(""),
                                );
                                has_emitted_token = true;
                                emit_tool_progress(
                                    idx,
                                    &slot.id,
                                    &slot.name,
                                    &slot.raw_arguments,
                                    false,
                                );
                            }
                        } else if dtype == "thinking_delta" {
                            if let Some(thinking) =
                                delta.get("thinking").and_then(Value::as_str)
                            {
                                if let Some(idx) = blk_idx {
                                    if let Some(ts) = thinking_slots.get_mut(&idx) {
                                        ts.thinking.push_str(thinking);
                                    }
                                }
                                if !thinking.is_empty() {
                                    has_emitted_token = true;
                                    full_reasoning.push_str(thinking);
                                    state.emit_to_window(
                                        window_id,
                                        "ai:stream-event",
                                        &json!({
                                            "requestId": request_id,
                                            "type": "reasoning",
                                            "content": thinking,
                                        }),
                                    );
                                }
                            }
                        } else if dtype == "signature_delta" {
                            if let (Some(idx), Some(sig)) = (
                                blk_idx,
                                delta.get("signature").and_then(Value::as_str),
                            ) {
                                if let Some(ts) = thinking_slots.get_mut(&idx) {
                                    ts.signature.push_str(sig);
                                }
                            }
                        } else if let Some(text) = delta.get("text").and_then(Value::as_str) {
                            if !text.is_empty() {
                                has_emitted_token = true;
                                full_text.push_str(text);
                                state.emit_to_window(
                                    window_id,
                                    "ai:stream-event",
                                    &json!({
                                        "requestId": request_id,
                                        "type": "delta",
                                        "content": text,
                                    }),
                                );
                            }
                        }
                    }
                } else if ev_type == "message_delta" {
                    if let Some(sr) = parsed
                        .get("delta")
                        .and_then(|d| d.get("stop_reason"))
                        .and_then(Value::as_str)
                    {
                        finish_reason = sr.to_string();
                    }
                } else if ev_type == "message_stop" {
                    let final_calls = finalize_tool_slots(&tool_slots);
                    let thinking_blocks: Vec<Value> = thinking_slots
                        .values()
                        .map(|ts| {
                            if ts.block_type == "redacted_thinking" {
                                json!({ "type": "redacted_thinking", "data": ts.data })
                            } else {
                                json!({
                                    "type": "thinking",
                                    "thinking": ts.thinking,
                                    "signature": ts.signature,
                                })
                            }
                        })
                        .collect();
                    state.emit_to_window(
                        window_id,
                        "ai:stream-event",
                        &json!({
                            "requestId": request_id,
                            "type": "done",
                            "content": full_text,
                            "reasoning": full_reasoning,
                            "thinkingBlocks": thinking_blocks,
                            "toolCalls": final_calls,
                            "finishReason": finish_reason,
                        }),
                    );
                    return Ok(());
                } else if ev_type == "error" {
                    let err_msg = parsed
                        .get("error")
                        .and_then(|e| e.get("message"))
                        .and_then(Value::as_str)
                        .unwrap_or("Anthropic 流式接口返回错误");
                    state.emit_to_window(
                        window_id,
                        "ai:stream-event",
                        &json!({
                            "requestId": request_id,
                            "type": "error",
                            "error": err_msg,
                        }),
                    );
                    return Ok(());
                }
            } else if proto == "gemini" {
                if let Some(cand) = parsed
                    .get("candidates")
                    .and_then(Value::as_array)
                    .and_then(|a| a.first())
                {
                    if let Some(fr) = cand.get("finishReason").and_then(Value::as_str) {
                        finish_reason = fr.to_string();
                    }
                    if let Some(parts) = cand
                        .get("content")
                        .and_then(|c| c.get("parts"))
                        .and_then(Value::as_array)
                    {
                        let mut pending_thought_sig: Option<String> = None;
                        for part in parts {
                            let part_sig = part
                                .get("thoughtSignature")
                                .or_else(|| part.get("thought_signature"))
                                .and_then(Value::as_str)
                                .filter(|s| !s.is_empty())
                                .map(String::from);
                            let is_thought =
                                part.get("thought").and_then(Value::as_bool) == Some(true);
                            if is_thought {
                                if let Some(sig) = &part_sig {
                                    pending_thought_sig = Some(sig.clone());
                                }
                            }
                            if let Some(text) = part.get("text").and_then(Value::as_str) {
                                if !text.is_empty() {
                                    has_emitted_token = true;
                                    if is_thought {
                                        full_reasoning.push_str(text);
                                        state.emit_to_window(
                                            window_id,
                                            "ai:stream-event",
                                            &json!({
                                                "requestId": request_id,
                                                "type": "reasoning",
                                                "content": text,
                                            }),
                                        );
                                    } else {
                                        full_text.push_str(text);
                                        state.emit_to_window(
                                            window_id,
                                            "ai:stream-event",
                                            &json!({
                                                "requestId": request_id,
                                                "type": "delta",
                                                "content": text,
                                            }),
                                        );
                                    }
                                }
                            }
                            if let Some(fc) = part.get("functionCall") {
                                if let Some(name) = fc.get("name").and_then(Value::as_str) {
                                    if !name.is_empty() {
                                        let args_val =
                                            fc.get("args").cloned().unwrap_or_else(|| json!({}));
                                        let raw_args = serde_json::to_string(&args_val)
                                            .unwrap_or_else(|_| "{}".to_string());
                                        let id =
                                            format!("call_{}", &Uuid::new_v4().to_string()[..8]);
                                        let idx = gemini_calls.len();
                                        has_emitted_token = true;
                                        emit_tool_progress(idx, &id, name, &raw_args, true);
                                        let mut call_obj = json!({
                                            "id": id,
                                            "name": name,
                                            "arguments": args_val,
                                            "rawArguments": raw_args,
                                        });
                                        if let Some(sig) = part_sig.or_else(|| pending_thought_sig.take()) {
                                            call_obj["thoughtSignature"] = Value::String(sig);
                                        }
                                        gemini_calls.push(call_obj);
                                    }
                                }
                            }
                        }
                    }
                }
            } else if let Some(choice) = parsed
                .get("choices")
                .and_then(Value::as_array)
                .and_then(|a| a.first())
            {
                if let Some(fr) = choice.get("finish_reason").and_then(Value::as_str) {
                    finish_reason = fr.to_string();
                }
                if let Some(delta) = choice.get("delta") {
                    let reasoning = delta
                        .get("reasoning_content")
                        .or_else(|| delta.get("reasoning"))
                        .or_else(|| delta.get("thinking"))
                        .or_else(|| delta.get("thought"))
                        .and_then(Value::as_str)
                        .unwrap_or("");
                    if !reasoning.is_empty() {
                        has_emitted_token = true;
                        full_reasoning.push_str(reasoning);
                        state.emit_to_window(
                            window_id,
                            "ai:stream-event",
                            &json!({
                                "requestId": request_id,
                                "type": "reasoning",
                                "content": reasoning,
                            }),
                        );
                    }
                    if let Some(content) = delta.get("content").and_then(Value::as_str) {
                        if !content.is_empty() {
                            has_emitted_token = true;
                            full_text.push_str(content);
                            state.emit_to_window(
                                window_id,
                                "ai:stream-event",
                                &json!({
                                    "requestId": request_id,
                                    "type": "delta",
                                    "content": content,
                                }),
                            );
                        }
                    }
                    if let Some(tcs) = delta.get("tool_calls").and_then(Value::as_array) {
                        for tc in tcs {
                            let idx = tc
                                .get("index")
                                .and_then(Value::as_u64)
                                .map(|n| n as usize)
                                .unwrap_or(0);
                            let is_new = !tool_slots.contains_key(&idx);
                            let slot = tool_slots.entry(idx).or_insert_with(|| ToolSlot {
                                id: String::new(),
                                name: String::new(),
                                raw_arguments: String::new(),
                                extra_content: None,
                                thought_signature: None,
                            });
                            let prev_name_empty = slot.name.is_empty();
                            if let Some(id) = tc.get("id").and_then(Value::as_str) {
                                if !id.is_empty() {
                                    slot.id = id.to_string();
                                }
                            }
                            if let Some(ec) = tc.get("extra_content") {
                                if ec.is_object() {
                                    slot.extra_content = Some(ec.clone());
                                }
                            }
                            if let Some(sig) = tc
                                .get("thought_signature")
                                .or_else(|| tc.get("thoughtSignature"))
                                .and_then(Value::as_str)
                                .filter(|s| !s.is_empty())
                            {
                                slot.thought_signature = Some(sig.to_string());
                            }
                            if let Some(func) = tc.get("function") {
                                if let Some(n) = func.get("name").and_then(Value::as_str) {
                                    slot.name.push_str(n);
                                }
                                if let Some(a) = func.get("arguments").and_then(Value::as_str) {
                                    slot.raw_arguments.push_str(a);
                                }
                            }
                            if !slot.name.is_empty() {
                                has_emitted_token = true;
                            }
                            emit_tool_progress(
                                idx,
                                &slot.id,
                                &slot.name,
                                &slot.raw_arguments,
                                is_new || (prev_name_empty && !slot.name.is_empty()),
                            );
                        }
                    }
                }
            }
        }
    }

    let final_calls = if proto == "gemini" {
        gemini_calls
    } else {
        finalize_tool_slots(&tool_slots)
    };
    let thinking_blocks: Vec<Value> = thinking_slots
        .values()
        .map(|ts| {
            if ts.block_type == "redacted_thinking" {
                json!({ "type": "redacted_thinking", "data": ts.data })
            } else {
                json!({
                    "type": "thinking",
                    "thinking": ts.thinking,
                    "signature": ts.signature,
                })
            }
        })
        .collect();
    state.emit_to_window(
        window_id,
        "ai:stream-event",
        &json!({
            "requestId": request_id,
            "type": "done",
            "content": full_text,
            "reasoning": full_reasoning,
            "thinkingBlocks": thinking_blocks,
            "toolCalls": final_calls,
            "finishReason": finish_reason,
        }),
    );
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn test_model_disallows_temperature_detection() {
        assert!(model_disallows_temperature("anthropic", "claude-opus-5.5"));
        assert!(model_disallows_temperature("anthropic", "claude-fable-5"));
        assert!(model_disallows_temperature("anthropic", "claude-opus-4-7"));
        assert!(model_disallows_temperature("openai", "o3-mini"));
        assert!(model_disallows_temperature("openai", "deepseek-reasoner"));
        assert!(!model_disallows_temperature("openai", "deepseek-chat"));
        assert!(!model_disallows_temperature("anthropic", "claude-sonnet-4-5"));
    }

    #[test]
    fn test_temperature_rejected_error_matching() {
        let relay_err = r#"{"error":{"type":"<nil>","message":"`temperature` is deprecated for this model. (request id: 20261214)"}}"#;
        assert!(is_temperature_rejected_error(400, relay_err));
        assert!(!is_temperature_rejected_error(401, relay_err));
        assert!(!is_temperature_rejected_error(400, r#"{"error":{"message":"invalid api key"}}"#));
    }

    #[test]
    fn test_provider_specific_model_filtering() {
        assert!(model_matches_provider("claude", "claude-opus-5.5"));
        assert!(model_matches_provider("claude", "claude-fable-5"));
        assert!(!model_matches_provider("claude", "deepseek-v4-pro"));
        assert!(!model_matches_provider("claude", "gpt-6.2-astra"));
        assert!(!model_matches_provider("claude", "gemini-3.8-flash"));

        assert!(model_matches_provider("openai", "gpt-5.6"));
        assert!(model_matches_provider("openai", "o3-mini"));
        assert!(!model_matches_provider("openai", "gpt-image-2"));
        assert!(!model_matches_provider("openai", "claude-sonnet-5"));

        assert!(model_matches_provider("deepseek", "deepseek-v4-pro"));
        assert!(!model_matches_provider("deepseek", "claude-opus-5.5"));
        assert!(model_matches_provider("gemini", "gemini-3.1-pro"));
        assert!(!model_matches_provider("gemini", "gpt-6"));
        assert!(model_matches_provider("kimi", "kimi-k2-0711-preview"));
        assert!(model_matches_provider("custom", "grok-4.7"));
        assert!(!model_matches_provider("custom", "gpt-image-1.5"));
    }

    #[test]
    fn test_sanitize_gemini_schema_union_and_empty_objects() {
        let raw = json!({
            "$schema": "http://json-schema.org/draft-07/schema#",
            "type": "object",
            "additionalProperties": false,
            "properties": {
                "borderBottom": {
                    "type": ["boolean", "string"],
                    "description": "border bottom"
                },
                "headers": {
                    "type": "array",
                    "items": {
                        "type": ["string", "object", "null"],
                        "properties": {
                            "text": { "type": "string" },
                            "colspan": { "type": "integer" }
                        }
                    }
                },
                "freeObj": {
                    "type": "object"
                }
            }
        });
        let clean = sanitize_gemini_schema(&raw);
        assert!(clean.get("$schema").is_none());
        assert!(clean.get("additionalProperties").is_none());
        assert_eq!(clean["properties"]["borderBottom"]["type"], "string");
        assert_eq!(clean["properties"]["headers"]["items"]["type"], "object");
        assert_eq!(clean["properties"]["headers"]["items"]["nullable"], true);
        assert!(clean["properties"]["freeObj"]["properties"].is_object());
    }

    #[test]
    fn test_max_completion_tokens_detection_and_tool_slot_signatures() {
        assert!(model_uses_max_completion_tokens("o3-mini"));
        assert!(model_uses_max_completion_tokens("openai/gpt-5.2"));
        assert!(!model_uses_max_completion_tokens("gpt-4o"));
        assert!(!model_uses_max_completion_tokens("deepseek-chat"));

        let mut slots = BTreeMap::new();
        slots.insert(
            0,
            ToolSlot {
                id: "call_1".to_string(),
                name: "word_read_blocks".to_string(),
                raw_arguments: r#"{"startIndex":0}"#.to_string(),
                extra_content: Some(json!({"google": {"thought_signature": "sig_abc"}})),
                thought_signature: Some("sig_abc".to_string()),
            },
        );
        let finalized = finalize_tool_slots(&slots);
        assert_eq!(finalized.len(), 1);
        assert_eq!(
            finalized[0]["extra_content"]["google"]["thought_signature"],
            "sig_abc"
        );
        assert_eq!(finalized[0]["thoughtSignature"], "sig_abc");
    }

    #[test]
    fn test_sanitize_standard_json_schema_eliminates_unions_and_bare_objects() {
        let raw = json!({
            "type": "object",
            "properties": {
                "borderBottom": { "type": ["string", "object"], "description": "border" },
                "itemEntry": {
                    "type": ["string", "object"],
                    "properties": { "text": { "type": "string" } }
                },
                "bareObj": { "type": "object" }
            }
        });
        let clean = sanitize_standard_json_schema(&raw);
        assert_eq!(clean["properties"]["borderBottom"]["type"], "string");
        assert_eq!(clean["properties"]["itemEntry"]["type"], "object");
        assert!(clean["properties"]["itemEntry"]["properties"]["text"].is_object());
        assert!(clean["properties"]["bareObj"]["properties"].is_object());
    }

    #[test]
    fn test_extract_message_images_and_vision_error_detection() {
        let msg = json!({
            "role": "user",
            "content": "把这张图插进文档",
            "images": [
                { "mimeType": "image/png", "dataBase64": "iVBORw0KGgo=" },
                { "dataUrl": "data:image/jpeg;base64,/9j/4AAQSkZJRg==" }
            ]
        });
        let imgs = extract_message_images(&msg);
        assert_eq!(imgs.len(), 2);
        assert_eq!(imgs[0].0, "image/png");
        assert_eq!(imgs[0].1, "iVBORw0KGgo=");
        assert_eq!(imgs[1].0, "image/jpeg");
        assert_eq!(imgs[1].1, "/9j/4AAQSkZJRg==");

        assert!(is_vision_unsupported_error(
            400,
            r#"{"error":"unknown variant `image_url`, expected a string"}"#
        ));
        assert!(!is_vision_unsupported_error(400, "invalid api key"));
    }

    #[test]
    fn test_prompt_cache_rejected_error_detection() {
        assert!(is_prompt_cache_rejected_error(
            400,
            r#"{"error":{"message":"Extra inputs are not permitted: cache_control"}}"#
        ));
        assert!(is_prompt_cache_rejected_error(
            422,
            r#"{"error":{"message":"system: expected a string, got array"}}"#
        ));
        assert!(!is_prompt_cache_rejected_error(401, "cache_control"));
        assert!(!is_prompt_cache_rejected_error(400, "invalid api key"));
    }
}
