//! 中英混排词/字级切分与 Myers 差异计算引擎（1:1 对应 `src/ai-diff.js` 的 `tokenizeForDiff` 与 `computeDiffSegments`）。

use serde::{Deserialize, Serialize};
use similar::{ChangeTag, TextDiff};

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub struct DiffSegment {
    pub kind: &'static str,
    pub text: String,
}

#[inline]
fn is_cjk_or_fullwidth(c: char) -> bool {
    let code = c as u32;
    (0x4E00..=0x9FFF).contains(&code)
        || (0x3000..=0x303F).contains(&code)
        || (0xFF00..=0xFFEF).contains(&code)
}

#[inline]
fn is_word_ascii(c: char) -> bool {
    c.is_ascii_alphanumeric() || c == '_'
}

#[inline]
fn is_word_connector(c: char) -> bool {
    matches!(c, '\'' | '\u{2019}' | '-')
}

/// 将中英文文本切分为适合词/字级 Diff 的颗粒度。
/// 规则与原版 JS 正则 `/[\u4e00-\u9fff\u3000-\u303f\uff00-\uffef]|[A-Za-z0-9_]+(?:['’-][A-Za-z0-9_]+)*|\s+|[^\s]/g` 完全一致。
pub fn tokenize_for_diff(text: &str) -> Vec<String> {
    if text.is_empty() {
        return Vec::new();
    }
    let chars: Vec<char> = text.chars().collect();
    let len = chars.len();
    let mut tokens = Vec::with_capacity(len / 2 + 1);
    let mut i = 0;

    while i < len {
        let c = chars[i];
        if is_cjk_or_fullwidth(c) {
            tokens.push(c.to_string());
            i += 1;
        } else if is_word_ascii(c) {
            let start = i;
            i += 1;
            while i < len && is_word_ascii(chars[i]) {
                i += 1;
            }
            while i + 1 < len && is_word_connector(chars[i]) && is_word_ascii(chars[i + 1]) {
                i += 1;
                while i < len && is_word_ascii(chars[i]) {
                    i += 1;
                }
            }
            tokens.push(chars[start..i].iter().collect());
        } else if c.is_whitespace() {
            let start = i;
            i += 1;
            while i < len && chars[i].is_whitespace() && !is_cjk_or_fullwidth(chars[i]) {
                i += 1;
            }
            tokens.push(chars[start..i].iter().collect());
        } else {
            tokens.push(c.to_string());
            i += 1;
        }
    }
    tokens
}

/// 计算两段文本之间的精细差异片段，并自动合并连续相同类型的片段。
pub fn compute_diff_segments(original_text: &str, new_text: &str) -> Vec<DiffSegment> {
    if original_text == new_text {
        return if original_text.is_empty() {
            Vec::new()
        } else {
            vec![DiffSegment {
                kind: "equal",
                text: original_text.to_string(),
            }]
        };
    }

    let old_tokens = tokenize_for_diff(original_text);
    let new_tokens = tokenize_for_diff(new_text);
    let old_refs: Vec<&str> = old_tokens.iter().map(String::as_str).collect();
    let new_refs: Vec<&str> = new_tokens.iter().map(String::as_str).collect();

    let diff = TextDiff::from_slices(&old_refs, &new_refs);
    let mut merged: Vec<DiffSegment> = Vec::new();

    for change in diff.iter_all_changes() {
        let piece = change.value();
        if piece.is_empty() {
            continue;
        }
        let kind = match change.tag() {
            ChangeTag::Equal => "equal",
            ChangeTag::Insert => "insert",
            ChangeTag::Delete => "delete",
        };
        if let Some(last) = merged.last_mut() {
            if last.kind == kind {
                last.text.push_str(piece);
                continue;
            }
        }
        merged.push(DiffSegment {
            kind,
            text: piece.to_string(),
        });
    }
    merged
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn test_tokenize_mixed_cjk_english() {
        let tokens = tokenize_for_diff("WSL 2 拥有完整的 Linux-kernel，don't 担心！");
        assert_eq!(
            tokens,
            vec![
                "WSL", " ", "2", " ", "拥", "有", "完", "整", "的", " ",
                "Linux-kernel", "，", "don't", " ", "担", "心", "！"
            ]
        );
    }

    #[test]
    fn test_compute_diff_segments_merges_adjacent() {
        let segs = compute_diff_segments("第一版 WSL 教程", "标准版 WSL 2 安装教程");
        let reconstructed_old: String = segs
            .iter()
            .filter(|s| s.kind != "insert")
            .map(|s| s.text.as_str())
            .collect();
        let reconstructed_new: String = segs
            .iter()
            .filter(|s| s.kind != "delete")
            .map(|s| s.text.as_str())
            .collect();
        assert_eq!(reconstructed_old, "第一版 WSL 教程");
        assert_eq!(reconstructed_new, "标准版 WSL 2 安装教程");
    }
}
