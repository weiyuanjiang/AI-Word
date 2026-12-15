//! Word 精排默认纯黑色彩守卫（杜绝未授权的模型默认蓝色，保留显式配色请求与中性灰黑）。

use serde_json::Value;

/// 注意：严禁把「黑」「白」放入彩色关键词，否则「黑体」「微软雅黑」「黑色标题」「留白」会误触发彩色放行而允许模型输出默认蓝色！
const COLOR_KEYWORDS_CN: &[&str] = &[
    "蓝", "红", "绿", "橙", "紫", "黄", "粉", "金", "青", "褐", "彩",
    "配色", "主题色", "色系", "标红", "标蓝", "标绿", "颜色",
];

const COLOR_KEYWORDS_EN: &[&str] = &[
    "color", "blue", "red", "green", "orange", "purple", "yellow", "pink", "cyan", "accent",
];

/// 判断用户提示词是否明确要求了彩色/特定颜色/主题配色。
pub fn has_explicit_color_request(user_prompt: &str) -> bool {
    if user_prompt.is_empty() {
        return false;
    }
    for kw in COLOR_KEYWORDS_CN {
        if user_prompt.contains(kw) {
            return true;
        }
    }
    let lower = user_prompt.to_ascii_lowercase();
    for kw in COLOR_KEYWORDS_EN {
        if lower.contains(kw) {
            return true;
        }
    }
    false
}

/// 判断十六进制颜色是否为中性灰/黑（R/G/B 通道差值 <= 18）。
pub fn is_neutral_hex(hex: &str) -> bool {
    let trimmed = hex.trim();
    if trimmed.len() != 7 || !trimmed.starts_with('#') {
        return false;
    }
    let bytes = &trimmed[1..];
    let (Ok(r), Ok(g), Ok(b)) = (
        u8::from_str_radix(&bytes[0..2], 16),
        u8::from_str_radix(&bytes[2..4], 16),
        u8::from_str_radix(&bytes[4..6], 16),
    ) else {
        return false;
    };
    let max = r.max(g).max(b);
    let min = r.min(g).min(b);
    (max - min <= 18) || (max <= 45 && max - min <= 24)
}

/// 对单个颜色属性进行净化。
pub fn sanitize_word_color(color: &str, user_prompt: &str, fallback: &str) -> String {
    let fb = if fallback.is_empty() { "#111827" } else { fallback };
    let trimmed = color.trim();
    if trimmed.is_empty() {
        return fb.to_string();
    }
    if has_explicit_color_request(user_prompt) || is_neutral_hex(trimmed) {
        return color.to_string();
    }
    fb.to_string()
}

fn sanitize_runs_in_place(runs: &mut Value, user_prompt: &str) {
    if let Some(arr) = runs.as_array_mut() {
        for run in arr.iter_mut() {
            if let Some(obj) = run.as_object_mut() {
                let blk_type = obj.get("type").and_then(Value::as_str).unwrap_or("");
            if blk_type == "code" || blk_type == "codeBlock" {
                continue;
            }
            if let Some(c) = obj.get("color").and_then(Value::as_str) {
                    if !c.is_empty() {
                        let clean = sanitize_word_color(c, user_prompt, "#111827");
                        obj.insert("color".to_string(), Value::String(clean));
                    }
                }
            }
        }
    }
}

/// 批量净化 AI 生成的 Word 块数组 JSON 中的未授权彩色。
pub fn sanitize_blocks_colors_value(mut blocks: Value, user_prompt: &str) -> Value {
    if has_explicit_color_request(user_prompt) {
        return blocks;
    }
    if let Some(arr) = blocks.as_array_mut() {
        for blk in arr.iter_mut() {
            let Some(obj) = blk.as_object_mut() else {
                continue;
            };
            let blk_type = obj.get("type").and_then(Value::as_str).unwrap_or("");
            if blk_type == "code" || blk_type == "codeBlock" {
                continue;
            }
            if let Some(c) = obj.get("color").and_then(Value::as_str) {
                if !c.is_empty() {
                    let clean = sanitize_word_color(c, user_prompt, "#111827");
                    obj.insert("color".to_string(), Value::String(clean));
                }
            }
            let is_callout = obj.get("type").and_then(Value::as_str) == Some("callout");
            if is_callout {
                if let Some(tone) = obj.get("tone").and_then(Value::as_str) {
                    if !tone.is_empty() && tone != "note" {
                        obj.insert("tone".to_string(), Value::String("note".to_string()));
                    }
                }
            }
            if let Some(runs) = obj.get_mut("runs") {
                sanitize_runs_in_place(runs, user_prompt);
            }
            if let Some(items) = obj.get_mut("items").and_then(Value::as_array_mut) {
                for item in items.iter_mut() {
                    if let Some(item_obj) = item.as_object_mut() {
                        if let Some(c) = item_obj.get("color").and_then(Value::as_str) {
                            if !c.is_empty() {
                                let clean = sanitize_word_color(c, user_prompt, "#111827");
                                item_obj.insert("color".to_string(), Value::String(clean));
                            }
                        }
                        if let Some(runs) = item_obj.get_mut("runs") {
                            sanitize_runs_in_place(runs, user_prompt);
                        }
                    }
                }
            }
        }
    }
    blocks
}

pub fn sanitize_blocks_colors_json(blocks_json: &str, user_prompt: &str) -> String {
    if has_explicit_color_request(user_prompt) {
        return blocks_json.to_string();
    }
    match serde_json::from_str::<Value>(blocks_json) {
        Ok(val) => serde_json::to_string(&sanitize_blocks_colors_value(val, user_prompt))
            .unwrap_or_else(|_| blocks_json.to_string()),
        Err(_) => blocks_json.to_string(),
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn test_strips_unsolicited_office_blue() {
        assert!(!has_explicit_color_request("生成一份标准的 WSL 安装教程"));
        assert_eq!(
            sanitize_word_color("#2F5496", "生成一份标准的 WSL 安装教程", "#111827"),
            "#111827"
        );
        // 纯正中性深灰允许保留，偏蓝灰则归一化为深黑
        assert_eq!(
            sanitize_word_color("#333333", "生成一份标准的 WSL 安装教程", "#111827"),
            "#333333"
        );
        assert_eq!(
            sanitize_word_color("#374151", "生成一份标准的 WSL 安装教程", "#111827"),
            "#111827"
        );
    }

    #[test]
    fn test_preserves_color_when_explicitly_requested() {
        assert!(has_explicit_color_request("请将一级标题标红"));
        assert_eq!(
            sanitize_word_color("#C00000", "请将一级标题标红", "#111827"),
            "#C00000"
        );
    }

    #[test]
    fn test_simhei_font_prompt_still_strips_blue_heading_number() {
        let prompt = "请把黑色的标题修改为黑体 18pt，序号改成 1. 2. 格式";
        assert!(!has_explicit_color_request(prompt));
        assert_eq!(
            sanitize_word_color("#2F5496", prompt, "#111827"),
            "#111827"
        );
        // 黑底白字的中性灰白/纯黑本身即通过中性色校验，无需打开彩色白名单
        assert_eq!(
            sanitize_word_color("#F8FAFC", "使用黑色背景，白色字体", "#111827"),
            "#F8FAFC"
        );
        assert_eq!(
            sanitize_word_color("#111827", prompt, "#111827"),
            "#111827"
        );
    }
}
