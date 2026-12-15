//! Word 查找替换全半角字符折叠与高性能字数统计辅助引擎。

use serde::{Deserialize, Serialize};

/// 将全角空格 `\u3000` 与全角 ASCII `\uff01-\uff5e` 折叠为半角字符（1:1 对应 `word-search-pattern.js` 的 `foldWidth`）。
#[inline]
pub fn fold_width_char(c: char) -> char {
    let code = c as u32;
    if code == 0x3000 {
        ' '
    } else if (0xFF01..=0xFF5E).contains(&code) {
        char::from_u32(code - 0xFEE0).unwrap_or(c)
    } else {
        c
    }
}

/// 批量折叠整段字符串中的全角字符。
pub fn fold_search_width(text: &str) -> String {
    let mut out = String::with_capacity(text.len());
    for c in text.chars() {
        out.push(fold_width_char(c));
    }
    out
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize, Deserialize)]
pub struct TextCountSummary {
    pub words: usize,
    pub chars_no_spaces: usize,
    pub chars_with_spaces: usize,
}

/// 高性能统计中英混排字数（中文字符单字计 1 词，连续西文/数字词组计 1 词）。
pub fn summarize_text_counts(text: &str) -> TextCountSummary {
    let mut words = 0usize;
    let mut chars_no_spaces = 0usize;
    let mut chars_with_spaces = 0usize;
    let mut in_latin_word = false;

    for c in text.chars() {
        if c == '\r' || c == '\n' {
            in_latin_word = false;
            continue;
        }
        chars_with_spaces += 1;
        if c.is_whitespace() {
            in_latin_word = false;
            continue;
        }
        chars_no_spaces += 1;
        let code = c as u32;
        let is_cjk = (0x3400..=0x9FFF).contains(&code) || (0xF900..=0xFAFF).contains(&code);
        if is_cjk {
            in_latin_word = false;
            words += 1;
        } else if c.is_alphanumeric() || c == '_' {
            if !in_latin_word {
                in_latin_word = true;
                words += 1;
            }
        } else if !matches!(c, '\'' | '\u{2019}' | '-') {
            in_latin_word = false;
        }
    }

    TextCountSummary {
        words,
        chars_no_spaces,
        chars_with_spaces,
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn test_fold_width() {
        assert_eq!(fold_search_width("ＡＢＣ　１２３！"), "ABC 123!");
    }

    #[test]
    fn test_summarize_counts() {
        let stats = summarize_text_counts("AI-Word 桌面编辑器 2026");
        assert_eq!(stats.words, 7); // "AI-Word"(1) + "桌"(1)+"面"(1)+"编"(1)+"辑"(1)+"器"(1) + "2026"(1)
    }
}
