//! 原生 Windows 打印机枚举、打印机属性对话框与打印页面 HTML 安全封装器
//! （离屏 WebView2 `PrintToPdfAsync` / `PrintAsync` 在主线程窗口控制器中驱动）。

use serde::{Deserialize, Serialize};
use std::path::PathBuf;
use std::process::{Command, Stdio};
use windows::core::PWSTR;
use windows::Win32::Graphics::Printing::{
    EnumPrintersW, GetDefaultPrinterW, PRINTER_ENUM_CONNECTIONS, PRINTER_ENUM_LOCAL,
    PRINTER_INFO_2W,
};

const MAX_PRINT_HTML_BYTES: usize = 50 * 1024 * 1024;
const MAX_PRINT_CSS_BYTES: usize = 1_000_000;

#[derive(Debug, Clone, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct PrinterEntry {
    pub name: String,
    pub display_name: String,
    pub is_default: bool,
    pub status: u32,
}

#[derive(Debug, Clone, Default, Deserialize)]
#[serde(rename_all = "camelCase")]
#[allow(dead_code)]
pub struct PrintJobOptions {
    pub device_name: Option<String>,
    pub copies: Option<u32>,
    pub collate: Option<bool>,
    pub duplex_mode: Option<String>,
    pub pages_per_sheet: Option<u32>,
    pub page_ranges: Option<serde_json::Value>,
    pub page_size: Option<serde_json::Value>,
    pub print_background: Option<bool>,
    pub quick: Option<bool>,
}

unsafe fn pwstr_to_string(ptr: PWSTR) -> String {
    if ptr.is_null() {
        return String::new();
    }
    unsafe { ptr.to_string().unwrap_or_default() }
}

fn default_printer_name() -> String {
    unsafe {
        let mut len: u32 = 0;
        let _ = GetDefaultPrinterW(None, &mut len);
        if len == 0 {
            return String::new();
        }
        let mut buf = vec![0u16; len as usize];
        if GetDefaultPrinterW(Some(PWSTR(buf.as_mut_ptr())), &mut len).as_bool() {
            let end = buf.iter().position(|&c| c == 0).unwrap_or(buf.len());
            String::from_utf16_lossy(&buf[..end])
        } else {
            String::new()
        }
    }
}

/// 枚举本机及已连接的网络打印机列表（< 1ms）。
pub fn list_printers() -> Vec<PrinterEntry> {
    let default_name = default_printer_name();
    let flags = PRINTER_ENUM_LOCAL | PRINTER_ENUM_CONNECTIONS;
    unsafe {
        let mut needed: u32 = 0;
        let mut returned: u32 = 0;
        let _ = EnumPrintersW(flags, None, 2, None, &mut needed, &mut returned);
        if needed == 0 {
            return Vec::new();
        }
        let mut buffer = vec![0u8; needed as usize];
        if EnumPrintersW(
            flags,
            None,
            2,
            Some(&mut buffer),
            &mut needed,
            &mut returned,
        )
        .is_err()
        {
            return Vec::new();
        }

        let infos = std::slice::from_raw_parts(
            buffer.as_ptr().cast::<PRINTER_INFO_2W>(),
            returned as usize,
        );
        let mut out = Vec::with_capacity(returned as usize);
        for info in infos {
            let name = pwstr_to_string(info.pPrinterName);
            if name.is_empty() {
                continue;
            }
            let is_default = !default_name.is_empty() && name.eq_ignore_ascii_case(&default_name);
            out.push(PrinterEntry {
                display_name: name.clone(),
                is_default,
                name,
                status: info.Status,
            });
        }
        out
    }
}

/// 打开指定打印机的 Windows 原生打印首选项窗口（`printui.dll,PrintUIEntry /e /n`）。
pub fn open_printer_properties(name: &str) -> Result<(), String> {
    if name.is_empty()
        || name
            .chars()
            .any(|c| c == '"' || (c as u32) <= 0x1F)
    {
        return Err("请选择可用的打印机".to_string());
    }
    let printers = list_printers();
    if !printers.iter().any(|p| p.name == name) {
        return Err("请选择可用的打印机".to_string());
    }

    let sys_root = std::env::var("SystemRoot").unwrap_or_else(|_| "C:\\Windows".to_string());
    let sys32 = PathBuf::from(sys_root).join("System32");
    let rundll32 = sys32.join("rundll32.exe");
    let printui = format!("{},PrintUIEntry", sys32.join("printui.dll").display());

    Command::new(rundll32)
        .args([&printui, "/e", "/n", name])
        .current_dir(&sys32)
        .stdin(Stdio::null())
        .stdout(Stdio::null())
        .stderr(Stdio::null())
        .spawn()
        .map_err(|e| format!("无法打开打印机属性: {e}"))?;
    Ok(())
}

/// 组装带严格 CSP 的独立打印/PDF HTML 文档。
pub fn render_print_page_html(html: &str, css: &str) -> Result<String, String> {
    if html.len() > MAX_PRINT_HTML_BYTES || css.len() > MAX_PRINT_CSS_BYTES {
        return Err("打印内容超过可处理的范围".to_string());
    }
    let safe_css = css.replace("</", "<\\/");
    Ok(format!(
        "<!doctype html><html lang=\"zh-CN\"><head><meta charset=\"utf-8\">\
<meta http-equiv=\"Content-Security-Policy\" content=\"default-src 'none'; style-src 'unsafe-inline'; img-src data:\">\
<style>{safe_css}</style></head><body><main class=\"document\">{html}</main></body></html>"
    ))
}
