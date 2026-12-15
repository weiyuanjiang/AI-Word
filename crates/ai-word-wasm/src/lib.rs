//! AI-Word 前端 WebAssembly 零胶水高性能计算加速模块。
//! 采用纯 C-ABI 线性内存切片交换协议，无需外部 `wasm-bindgen-cli` 即可由标准 `rustc` 编译并支持前端同步调用。

use ai_word_core::color_guard::{
    has_explicit_color_request, sanitize_blocks_colors_json, sanitize_word_color,
};
use ai_word_core::diff::{compute_diff_segments, tokenize_for_diff};
use ai_word_core::search_pattern::{fold_search_width, summarize_text_counts};
use std::cell::RefCell;
use std::slice;

thread_local! {
    static RESULT_BUF: RefCell<Vec<u8>> = const { RefCell::new(Vec::new()) };
}

fn store_result(bytes: Vec<u8>) -> usize {
    let len = bytes.len();
    RESULT_BUF.with(|cell| {
        *cell.borrow_mut() = bytes;
    });
    len
}

unsafe fn read_utf8<'a>(ptr: *const u8, len: usize) -> &'a str {
    if ptr.is_null() || len == 0 {
        return "";
    }
    let bytes = unsafe { slice::from_raw_parts(ptr, len) };
    std::str::from_utf8(bytes).unwrap_or("")
}

/// 在 WASM 线性内存中分配输入缓冲区。
#[no_mangle]
pub extern "C" fn wasm_alloc(size: usize) -> *mut u8 {
    if size == 0 {
        return std::ptr::null_mut();
    }
    let mut buf = Vec::<u8>::with_capacity(size);
    let ptr = buf.as_mut_ptr();
    std::mem::forget(buf);
    ptr
}

/// 释放由 `wasm_alloc` 分配的输入缓冲区。
#[no_mangle]
pub unsafe extern "C" fn wasm_free(ptr: *mut u8, size: usize) {
    if !ptr.is_null() && size > 0 {
        unsafe {
            let _ = Vec::from_raw_parts(ptr, 0, size);
        }
    }
}

/// 获取最近一次计算结果缓冲区的起始指针。
#[no_mangle]
pub extern "C" fn wasm_result_ptr() -> *const u8 {
    RESULT_BUF.with(|cell| cell.borrow().as_ptr())
}

/// 获取最近一次计算结果缓冲区的字节长度。
#[no_mangle]
pub extern "C" fn wasm_result_len() -> usize {
    RESULT_BUF.with(|cell| cell.borrow().len())
}

/// 中英混排词/字级切分，返回 JSON 字符串数组字节长度。
#[no_mangle]
pub unsafe extern "C" fn wasm_tokenize_for_diff(ptr: *const u8, len: usize) -> usize {
    let text = unsafe { read_utf8(ptr, len) };
    let tokens = tokenize_for_diff(text);
    let json = serde_json::to_vec(&tokens).unwrap_or_else(|_| b"[]".to_vec());
    store_result(json)
}

/// 计算两段文本之间的 Myers 差异片段，返回 `[{kind, text}]` JSON 字节长度。
#[no_mangle]
pub unsafe extern "C" fn wasm_compute_diff_segments(
    old_ptr: *const u8,
    old_len: usize,
    new_ptr: *const u8,
    new_len: usize,
) -> usize {
    let old_text = unsafe { read_utf8(old_ptr, old_len) };
    let new_text = unsafe { read_utf8(new_ptr, new_len) };
    let segments = compute_diff_segments(old_text, new_text);
    let json = serde_json::to_vec(&segments).unwrap_or_else(|_| b"[]".to_vec());
    store_result(json)
}

/// 判断用户提示词是否明确请求了彩色排版（1 = 是，0 = 否）。
#[no_mangle]
pub unsafe extern "C" fn wasm_has_explicit_color(ptr: *const u8, len: usize) -> u32 {
    let prompt = unsafe { read_utf8(ptr, len) };
    u32::from(has_explicit_color_request(prompt))
}

/// 净化单个十六进制颜色值，返回净化后的颜色字符串字节长度。
#[no_mangle]
pub unsafe extern "C" fn wasm_sanitize_word_color(
    color_ptr: *const u8,
    color_len: usize,
    prompt_ptr: *const u8,
    prompt_len: usize,
    fb_ptr: *const u8,
    fb_len: usize,
) -> usize {
    let color = unsafe { read_utf8(color_ptr, color_len) };
    let prompt = unsafe { read_utf8(prompt_ptr, prompt_len) };
    let fb = unsafe { read_utf8(fb_ptr, fb_len) };
    let out = sanitize_word_color(color, prompt, fb);
    store_result(out.into_bytes())
}

/// 批量净化 Word 结构块数组 JSON 中的未授权颜色，返回净化后 JSON 字节长度。
#[no_mangle]
pub unsafe extern "C" fn wasm_sanitize_blocks_colors(
    blocks_ptr: *const u8,
    blocks_len: usize,
    prompt_ptr: *const u8,
    prompt_len: usize,
) -> usize {
    let blocks_json = unsafe { read_utf8(blocks_ptr, blocks_len) };
    let prompt = unsafe { read_utf8(prompt_ptr, prompt_len) };
    let out = sanitize_blocks_colors_json(blocks_json, prompt);
    store_result(out.into_bytes())
}

/// 折叠全角空格与全角 ASCII 为半角字符串，返回 UTF-8 字节长度。
#[no_mangle]
pub unsafe extern "C" fn wasm_fold_search_width(ptr: *const u8, len: usize) -> usize {
    let text = unsafe { read_utf8(ptr, len) };
    let out = fold_search_width(text);
    store_result(out.into_bytes())
}

/// 高性能统计中英字词数量，返回 JSON `{words, chars_no_spaces, chars_with_spaces}` 字节长度。
#[no_mangle]
pub unsafe extern "C" fn wasm_summarize_text_counts(ptr: *const u8, len: usize) -> usize {
    let text = unsafe { read_utf8(ptr, len) };
    let stats = summarize_text_counts(text);
    let json = serde_json::to_vec(&stats).unwrap_or_else(|_| b"{}".to_vec());
    store_result(json)
}
