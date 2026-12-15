//! 原生 Windows 文件对话框、未保存更改三按钮确认框、富文本/图片系统剪贴板、资源管理器定位与安全外链打开。

use base64::{engine::general_purpose::STANDARD as BASE64, Engine as _};
use image::{ImageFormat, RgbaImage};
use raw_window_handle::{
    DisplayHandle, HandleError, HasDisplayHandle, HasWindowHandle, RawDisplayHandle,
    RawWindowHandle, Win32WindowHandle, WindowHandle, WindowsDisplayHandle,
};
use rfd::FileDialog;
use serde::Serialize;
use std::io::Cursor;
use std::mem::size_of;
use std::num::NonZeroIsize;
use std::os::windows::ffi::OsStrExt;
use std::path::{Path, PathBuf};
use std::ptr::{copy_nonoverlapping, null_mut};
use std::slice;
use windows::core::{w, PCWSTR};
use windows::Win32::Foundation::{HANDLE, HGLOBAL, HWND};
use windows::Win32::Graphics::Gdi::BITMAPINFOHEADER;
use windows::Win32::System::DataExchange::{
    CloseClipboard, EmptyClipboard, GetClipboardData, IsClipboardFormatAvailable, OpenClipboard,
    RegisterClipboardFormatW, SetClipboardData,
};
use windows::Win32::System::LibraryLoader::{GetModuleHandleW, GetProcAddress, LoadLibraryW};
use windows::Win32::System::Memory::{
    GlobalAlloc, GlobalLock, GlobalSize, GlobalUnlock, GMEM_MOVEABLE,
};
use windows::Win32::UI::Controls::{
    TASKDIALOGCONFIG, TASKDIALOG_BUTTON, TDCBF_CANCEL_BUTTON, TD_WARNING_ICON,
};
use windows::Win32::UI::Shell::{ILCreateFromPathW, ILFree, SHOpenFolderAndSelectItems, ShellExecuteW};
use windows::Win32::UI::WindowsAndMessaging::{
    MessageBoxW, IDCANCEL, IDNO, IDYES, MB_DEFBUTTON1, MB_ICONWARNING, MB_YESNOCANCEL,
    SW_SHOWNORMAL,
};

const CF_UNICODETEXT_ID: u32 = 13;
const CF_DIB_ID: u32 = 8;

use std::sync::{Mutex, OnceLock};

#[derive(Debug, Default, Clone)]
pub struct TestDialogState {
    pub enabled: bool,
    pub open_path: Option<PathBuf>,
    pub save_path: Option<PathBuf>,
    pub confirm_reply: Option<String>,
    pub last_save_extensions: Vec<String>,
}

static TEST_DIALOG_STATE: OnceLock<Mutex<TestDialogState>> = OnceLock::new();

pub fn test_dialog_state() -> &'static Mutex<TestDialogState> {
    TEST_DIALOG_STATE.get_or_init(|| Mutex::new(TestDialogState::default()))
}

struct HwndOwner(NonZeroIsize);

impl HasWindowHandle for HwndOwner {
    fn window_handle(&self) -> Result<WindowHandle<'_>, HandleError> {
        let handle = Win32WindowHandle::new(self.0);
        Ok(unsafe { WindowHandle::borrow_raw(RawWindowHandle::Win32(handle)) })
    }
}

impl HasDisplayHandle for HwndOwner {
    fn display_handle(&self) -> Result<DisplayHandle<'_>, HandleError> {
        Ok(unsafe {
            DisplayHandle::borrow_raw(RawDisplayHandle::Windows(WindowsDisplayHandle::new()))
        })
    }
}

fn attach_parent(mut dlg: FileDialog, parent_hwnd: Option<isize>) -> FileDialog {
    if let Some(raw) = parent_hwnd.and_then(NonZeroIsize::new) {
        let owner = HwndOwner(raw);
        dlg = dlg.set_parent(&owner);
    }
    dlg
}

pub fn pick_open_file(
    parent_hwnd: Option<isize>,
    title: &str,
    default_dir: Option<&Path>,
    filters: &[(&str, &[&str])],
) -> Option<PathBuf> {
    if let Ok(guard) = test_dialog_state().lock() {
        if guard.enabled {
            if let Some(ref p) = guard.open_path {
                return Some(p.clone());
            }
        }
    }
    if let Ok(test_open) = std::env::var("AI_WORD_TEST_OPEN_PATH") {
        if !test_open.is_empty() {
            return Some(PathBuf::from(test_open));
        }
    }
    let mut dlg = attach_parent(FileDialog::new().set_title(title), parent_hwnd);
    if let Some(dir) = default_dir {
        if dir.is_dir() {
            dlg = dlg.set_directory(dir);
        }
    }
    for (name, exts) in filters {
        dlg = dlg.add_filter(*name, exts);
    }
    dlg.pick_file()
}

pub fn pick_folder(
    parent_hwnd: Option<isize>,
    title: &str,
    default_dir: Option<&Path>,
) -> Option<PathBuf> {
    let mut dlg = attach_parent(FileDialog::new().set_title(title), parent_hwnd);
    if let Some(dir) = default_dir {
        if dir.is_dir() {
            dlg = dlg.set_directory(dir);
        }
    }
    dlg.pick_folder()
}

pub fn pick_save_file(
    parent_hwnd: Option<isize>,
    title: &str,
    default_dir: Option<&Path>,
    default_filename: &str,
    filters: &[(&str, &[&str])],
) -> Option<PathBuf> {
    if let Ok(mut guard) = test_dialog_state().lock() {
        if guard.enabled {
            guard.last_save_extensions = filters
                .first()
                .map(|(_, exts)| exts.iter().map(|s| s.to_string()).collect())
                .unwrap_or_default();
            if let Some(ref p) = guard.save_path {
                return Some(p.clone());
            }
        }
    }
    if let Ok(test_save) = std::env::var("AI_WORD_TEST_SAVE_PATH") {
        if !test_save.is_empty() {
            return Some(PathBuf::from(test_save));
        }
    }
    let mut dlg = attach_parent(
        FileDialog::new()
            .set_title(title)
            .set_file_name(default_filename),
        parent_hwnd,
    );
    if let Some(dir) = default_dir {
        if dir.is_dir() {
            dlg = dlg.set_directory(dir);
        }
    }
    for (name, exts) in filters {
        dlg = dlg.add_filter(*name, exts);
    }
    dlg.save_file()
}

fn to_wide_null(s: &str) -> Vec<u16> {
    s.encode_utf16().chain(std::iter::once(0)).collect()
}

/// 显示与原版完全一致的“保存 / 不保存 / 取消”三按钮原生警告对话框。
pub fn confirm_unsaved_changes(parent_hwnd: Option<isize>, doc_name: &str) -> &'static str {
    if let Ok(guard) = test_dialog_state().lock() {
        if guard.enabled {
            if let Some(ref reply) = guard.confirm_reply {
                return match reply.as_str() {
                    "save" => "save",
                    "discard" => "discard",
                    _ => "cancel",
                };
            }
        }
    }
    if let Ok(auto_ans) = std::env::var("AI_WORD_TEST_CONFIRM_REPLY") {
        return match auto_ans.as_str() {
            "save" => "save",
            "discard" => "discard",
            _ => "cancel",
        };
    }

    let hwnd = parent_hwnd
        .map(|h| HWND(h as *mut core::ffi::c_void))
        .unwrap_or_default();
    let title_w = to_wide_null("AI-Word");
    let msg_w = to_wide_null(&format!("是否保存对“{doc_name}”的更改？"));
    let btn_save_w = to_wide_null("保存");
    let btn_discard_w = to_wide_null("不保存");

    let buttons = [
        TASKDIALOG_BUTTON {
            nButtonID: 1001,
            pszButtonText: PCWSTR(btn_save_w.as_ptr()),
        },
        TASKDIALOG_BUTTON {
            nButtonID: 1002,
            pszButtonText: PCWSTR(btn_discard_w.as_ptr()),
        },
    ];

    let mut config = TASKDIALOGCONFIG::default();
    config.cbSize = size_of::<TASKDIALOGCONFIG>() as u32;
    config.hwndParent = hwnd;
    config.dwCommonButtons = TDCBF_CANCEL_BUTTON;
    config.pszWindowTitle = PCWSTR(title_w.as_ptr());
    config.Anonymous1.pszMainIcon = TD_WARNING_ICON;
    config.pszContent = PCWSTR(msg_w.as_ptr());
    config.cButtons = buttons.len() as u32;
    config.pButtons = buttons.as_ptr();
    config.nDefaultButton = 1001;

    let mut pressed: i32 = 0;
    type TaskDialogIndirectFn = unsafe extern "system" fn(
        *const TASKDIALOGCONFIG,
        *mut i32,
        *mut i32,
        *mut windows::core::BOOL,
    ) -> windows::core::HRESULT;

    let td_fn: Option<TaskDialogIndirectFn> = unsafe {
        let hmod = GetModuleHandleW(w!("comctl32.dll"))
            .or_else(|_| LoadLibraryW(w!("comctl32.dll")))
            .ok();
        hmod.and_then(|m| {
            GetProcAddress(m, windows::core::s!("TaskDialogIndirect"))
                .map(|proc| std::mem::transmute::<_, TaskDialogIndirectFn>(proc))
        })
    };

    if let Some(func) = td_fn {
        let hr = unsafe { func(&config, &mut pressed, std::ptr::null_mut(), std::ptr::null_mut()) };
        if hr.is_ok() {
            return match pressed {
                1001 => "save",
                1002 => "discard",
                _ => "cancel",
            };
        }
    }

    // 极端无 ComCtl32 v6 环境回退至标准 MessageBoxW
    let res = unsafe {
        MessageBoxW(
            Some(hwnd),
            PCWSTR(msg_w.as_ptr()),
            PCWSTR(title_w.as_ptr()),
            MB_ICONWARNING | MB_YESNOCANCEL | MB_DEFBUTTON1,
        )
    };
    if res == IDYES {
        "save"
    } else if res == IDNO {
        "discard"
    } else {
        let _ = IDCANCEL;
        "cancel"
    }
}

/// 在 Windows 资源管理器中打开所在文件夹并高亮选中该文件。
pub fn show_item_in_folder(filename: &Path) -> Result<(), String> {
    let wide: Vec<u16> = filename
        .as_os_str()
        .encode_wide()
        .chain(std::iter::once(0))
        .collect();
    unsafe {
        let pidl = ILCreateFromPathW(PCWSTR(wide.as_ptr()));
        if pidl.is_null() {
            return Err("无法定位本地文件".to_string());
        }
        let res = SHOpenFolderAndSelectItems(pidl, None, 0);
        ILFree(Some(pidl.cast_const()));
        res.map_err(|e| format!("无法打开资源管理器: {e}"))
    }
}

/// 使用系统默认应用安全打开经信任中心放行的外部协议链接（`http:` / `https:` / `mailto:`）。
pub fn open_external_url(href: &str) -> Result<(), String> {
    let url_w = to_wide_null(href);
    unsafe {
        let inst = ShellExecuteW(
            None,
            w!("open"),
            PCWSTR(url_w.as_ptr()),
            PCWSTR::null(),
            PCWSTR::null(),
            SW_SHOWNORMAL,
        );
        if (inst.0 as isize) <= 32 {
            return Err("系统无法打开此外部链接".to_string());
        }
    }
    Ok(())
}

/// 读取系统剪贴板纯文本。
pub fn read_clipboard_text() -> String {
    unsafe {
        if OpenClipboard(None).is_err() {
            return String::new();
        }
        let text = read_clipboard_unicode_inner().unwrap_or_default();
        let _ = CloseClipboard();
        text
    }
}

unsafe fn read_clipboard_unicode_inner() -> Option<String> {
    unsafe {
        if IsClipboardFormatAvailable(CF_UNICODETEXT_ID).is_err() {
            return None;
        }
        let handle = GetClipboardData(CF_UNICODETEXT_ID).ok()?;
        let hglobal = HGLOBAL(handle.0);
        let ptr = GlobalLock(hglobal) as *const u16;
        if ptr.is_null() {
            return None;
        }
        let byte_size = GlobalSize(hglobal);
        let max_u16 = byte_size / 2;
        let raw = slice::from_raw_parts(ptr, max_u16);
        let len = raw.iter().position(|&c| c == 0).unwrap_or(raw.len());
        let out = String::from_utf16_lossy(&raw[..len]);
        let _ = GlobalUnlock(hglobal);
        Some(out)
    }
}

unsafe fn extract_cf_html_fragment(raw: &[u8]) -> Option<String> {
    let s = std::str::from_utf8(raw).ok()?;
    let parse_header = |name: &str| -> Option<usize> {
        let idx = s.find(name)?;
        let after = &s[idx + name.len()..];
        let line_end = after.find(['\r', '\n'])?;
        after[..line_end].trim().parse::<usize>().ok()
    };
    if let (Some(start), Some(end)) = (parse_header("StartFragment:"), parse_header("EndFragment:"))
    {
        if start <= end && end <= raw.len() {
            return std::str::from_utf8(&raw[start..end])
                .ok()
                .map(|v| v.to_string());
        }
    }
    if let (Some(start), Some(end)) = (parse_header("StartHTML:"), parse_header("EndHTML:")) {
        if start <= end && end <= raw.len() {
            return std::str::from_utf8(&raw[start..end])
                .ok()
                .map(|v| v.to_string());
        }
    }
    if let Some(html_pos) = s.find('<') {
        return Some(s[html_pos..].trim_end_matches('\0').to_string());
    }
    None
}

unsafe fn read_clipboard_dib_png_base64() -> Option<String> {
    unsafe {
        if IsClipboardFormatAvailable(CF_DIB_ID).is_err() {
            return None;
        }
        let handle = GetClipboardData(CF_DIB_ID).ok()?;
        let hglobal = HGLOBAL(handle.0);
        let ptr = GlobalLock(hglobal) as *const u8;
        if ptr.is_null() {
            return None;
        }
        let size = GlobalSize(hglobal);
        let result = (|| -> Option<String> {
            if size < size_of::<BITMAPINFOHEADER>() {
                return None;
            }
            let bytes = slice::from_raw_parts(ptr, size);
            let hdr: BITMAPINFOHEADER = std::ptr::read_unaligned(bytes.as_ptr().cast());
            let w = hdr.biWidth;
            let top_down = hdr.biHeight < 0;
            let h = hdr.biHeight.unsigned_abs() as i32;
            if w <= 0 || h <= 0 || w > 8192 || h > 8192 || !matches!(hdr.biBitCount, 24 | 32) {
                return None;
            }
            let bpp = (hdr.biBitCount / 8) as usize;
            let stride = ((w as usize * bpp + 3) / 4) * 4;
            let offset = hdr.biSize as usize
                + if hdr.biCompression == 3 { 12 } else { 0 };
            if offset + stride * (h as usize) > bytes.len() {
                return None;
            }
            let mut rgba = vec![0u8; (w as usize) * (h as usize) * 4];
            for y in 0..(h as usize) {
                let src_y = if top_down { y } else { (h as usize) - 1 - y };
                let row = &bytes[offset + src_y * stride..offset + src_y * stride + (w as usize) * bpp];
                for x in 0..(w as usize) {
                    let dst_i = (y * (w as usize) + x) * 4;
                    let src_i = x * bpp;
                    rgba[dst_i] = row[src_i + 2];
                    rgba[dst_i + 1] = row[src_i + 1];
                    rgba[dst_i + 2] = row[src_i];
                    rgba[dst_i + 3] = if bpp == 4 && row[src_i + 3] != 0 {
                        row[src_i + 3]
                    } else {
                        255
                    };
                }
            }
            let img = RgbaImage::from_raw(w as u32, h as u32, rgba)?;
            let mut png_buf = Cursor::new(Vec::new());
            img.write_to(&mut png_buf, ImageFormat::Png).ok()?;
            Some(BASE64.encode(png_buf.into_inner()))
        })();
        let _ = GlobalUnlock(hglobal);
        result
    }
}

#[derive(Debug, Default, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct RichClipboardPayload {
    pub text: String,
    pub html: Option<String>,
    pub image_png_base64: Option<String>,
}

/// 读取剪贴板中的富文本 HTML、纯文本与位图数据，供功能区“粘贴”按钮无损注入 ProseMirror。
pub fn read_rich_clipboard() -> RichClipboardPayload {
    unsafe {
        if OpenClipboard(None).is_err() {
            return RichClipboardPayload::default();
        }
        let text = read_clipboard_unicode_inner().unwrap_or_default();
        let html_fmt = RegisterClipboardFormatW(w!("HTML Format"));
        let html = if html_fmt != 0 && IsClipboardFormatAvailable(html_fmt).is_ok() {
            if let Ok(handle) = GetClipboardData(html_fmt) {
                let hglobal = HGLOBAL(handle.0);
                let ptr = GlobalLock(hglobal) as *const u8;
                let res = if !ptr.is_null() {
                    let size = GlobalSize(hglobal);
                    let raw = slice::from_raw_parts(ptr, size);
                    let nul = raw.iter().position(|&b| b == 0).unwrap_or(raw.len());
                    extract_cf_html_fragment(&raw[..nul])
                } else {
                    None
                };
                let _ = GlobalUnlock(hglobal);
                res
            } else {
                None
            }
        } else {
            None
        };
        let image_png_base64 = if text.is_empty() && html.is_none() {
            read_clipboard_dib_png_base64()
        } else {
            None
        };
        let _ = CloseClipboard();
        RichClipboardPayload {
            text,
            html,
            image_png_base64,
        }
    }
}

/// 将纯文本写入系统剪贴板。
pub fn write_clipboard_text(text: &str) -> Result<(), String> {
    let utf16: Vec<u16> = text.encode_utf16().chain(std::iter::once(0)).collect();
    let byte_len = utf16.len() * 2;

    unsafe {
        OpenClipboard(None).map_err(|e| format!("无法打开剪贴板: {e}"))?;
        let res = (|| -> Result<(), String> {
            EmptyClipboard().map_err(|e| format!("无法清空剪贴板: {e}"))?;
            let hmem = GlobalAlloc(GMEM_MOVEABLE, byte_len)
                .map_err(|e| format!("剪贴板内存分配失败: {e}"))?;
            let dst = GlobalLock(hmem) as *mut u16;
            if dst.is_null() {
                return Err("无法锁定剪贴板缓冲区".to_string());
            }
            copy_nonoverlapping(utf16.as_ptr(), dst, utf16.len());
            let _ = GlobalUnlock(hmem);
            SetClipboardData(CF_UNICODETEXT_ID, Some(HANDLE(hmem.0)))
                .map_err(|e| format!("写入剪贴板失败: {e}"))?;
            Ok(())
        })();
        let _ = CloseClipboard();
        let _ = null_mut::<u8>();
        res
    }
}
