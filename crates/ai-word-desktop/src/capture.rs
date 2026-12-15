//! 纯 Rust Win32 屏幕与窗口枚举、缩略图预览与高清 PNG 截图器
//! （1:1 替换 Electron `desktopCapturer.getSources`）。

use base64::{engine::general_purpose::STANDARD as BASE64, Engine as _};
use image::{imageops::FilterType, ImageFormat, RgbaImage};
use serde::Serialize;
use std::io::Cursor;
use std::mem::size_of;
use windows::core::BOOL;
use windows::Win32::Foundation::{HWND, LPARAM, RECT};
use windows::Win32::Graphics::Dwm::{DwmGetWindowAttribute, DWMWA_CLOAKED};
use windows::Win32::Graphics::Gdi::{
    BitBlt, CreateCompatibleBitmap, CreateCompatibleDC, DeleteDC, DeleteObject,
    EnumDisplayMonitors, GetDC, GetDIBits, GetMonitorInfoW, GetWindowDC, ReleaseDC, SelectObject,
    BITMAPINFO, BITMAPINFOHEADER, BI_RGB, CAPTUREBLT, DIB_RGB_COLORS, HDC, HMONITOR,
    MONITORINFOEXW, SRCCOPY,
};
use windows::Win32::Storage::Xps::{PrintWindow, PRINT_WINDOW_FLAGS};
use windows::Win32::UI::WindowsAndMessaging::{
    EnumWindows, GetShellWindow, GetWindowLongW, GetWindowRect, GetWindowTextLengthW,
    GetWindowTextW, IsIconic, IsWindowVisible, GWL_EXSTYLE, WS_EX_TOOLWINDOW,
};

const PW_RENDERFULLCONTENT_FLAG: PRINT_WINDOW_FLAGS = PRINT_WINDOW_FLAGS(2);

#[derive(Debug, Clone, Serialize)]
pub struct ScreenshotSourceItem {
    pub id: String,
    pub name: String,
    pub screen: bool,
    pub thumbnail: String,
}

#[derive(Debug, Clone)]
pub struct CapturedScreenshot {
    pub name: String,
    pub bytes: Vec<u8>,
}

struct MonitorEntry {
    rect: RECT,
}

unsafe extern "system" fn monitor_enum_proc(
    hmonitor: HMONITOR,
    _hdc: HDC,
    _lprect: *mut RECT,
    lparam: LPARAM,
) -> BOOL {
    let list = unsafe { &mut *(lparam.0 as *mut Vec<MonitorEntry>) };
    let mut info = MONITORINFOEXW::default();
    info.monitorInfo.cbSize = size_of::<MONITORINFOEXW>() as u32;
    if unsafe { GetMonitorInfoW(hmonitor, &mut info.monitorInfo).as_bool() } {
        list.push(MonitorEntry {
            rect: info.monitorInfo.rcMonitor,
        });
    }
    BOOL(1)
}

fn list_monitors() -> Vec<MonitorEntry> {
    let mut list: Vec<MonitorEntry> = Vec::new();
    unsafe {
        let _ = EnumDisplayMonitors(
            None,
            None,
            Some(monitor_enum_proc),
            LPARAM((&mut list as *mut Vec<MonitorEntry>) as isize),
        );
    }
    list
}

struct WindowEntry {
    hwnd: HWND,
    title: String,
}

unsafe extern "system" fn window_enum_proc(hwnd: HWND, lparam: LPARAM) -> BOOL {
    let list = unsafe { &mut *(lparam.0 as *mut Vec<WindowEntry>) };
    unsafe {
        if !IsWindowVisible(hwnd).as_bool() || IsIconic(hwnd).as_bool() || hwnd == GetShellWindow()
        {
            return BOOL(1);
        }
        let ex_style = GetWindowLongW(hwnd, GWL_EXSTYLE) as u32;
        if (ex_style & WS_EX_TOOLWINDOW.0) != 0 {
            return BOOL(1);
        }
        let mut cloaked: u32 = 0;
        let _ = DwmGetWindowAttribute(
            hwnd,
            DWMWA_CLOAKED,
            (&mut cloaked as *mut u32).cast(),
            size_of::<u32>() as u32,
        );
        if cloaked != 0 {
            return BOOL(1);
        }

        let len = GetWindowTextLengthW(hwnd);
        if len <= 0 {
            return BOOL(1);
        }
        let mut buf = vec![0u16; (len as usize) + 1];
        let copied = GetWindowTextW(hwnd, &mut buf);
        if copied <= 0 {
            return BOOL(1);
        }
        let title = String::from_utf16_lossy(&buf[..copied as usize])
            .trim()
            .to_string();
        if title.is_empty() {
            return BOOL(1);
        }

        let mut rect = RECT::default();
        if GetWindowRect(hwnd, &mut rect).is_err() {
            return BOOL(1);
        }
        let w = rect.right - rect.left;
        let h = rect.bottom - rect.top;
        if w < 48 || h < 48 {
            return BOOL(1);
        }
        list.push(WindowEntry { hwnd, title });
    }
    BOOL(1)
}

fn list_capturable_windows(exclude_hwnds: &[isize]) -> Vec<WindowEntry> {
    let mut list: Vec<WindowEntry> = Vec::new();
    unsafe {
        let _ = EnumWindows(
            Some(window_enum_proc),
            LPARAM((&mut list as *mut Vec<WindowEntry>) as isize),
        );
    }
    list.into_iter()
        .filter(|w| !exclude_hwnds.contains(&(w.hwnd.0 as isize)))
        .collect()
}

fn capture_screen_rect(rect: RECT) -> Option<RgbaImage> {
    let width = (rect.right - rect.left).max(0);
    let height = (rect.bottom - rect.top).max(0);
    if width <= 0 || height <= 0 {
        return None;
    }

    unsafe {
        let screen_dc = GetDC(None);
        if screen_dc.is_invalid() {
            return None;
        }
        let mem_dc = CreateCompatibleDC(Some(screen_dc));
        if mem_dc.is_invalid() {
            let _ = ReleaseDC(None, screen_dc);
            return None;
        }
        let bmp = CreateCompatibleBitmap(screen_dc, width, height);
        if bmp.is_invalid() {
            let _ = DeleteDC(mem_dc);
            let _ = ReleaseDC(None, screen_dc);
            return None;
        }
        let old = SelectObject(mem_dc, bmp.into());
        let ok = BitBlt(
            mem_dc,
            0,
            0,
            width,
            height,
            Some(screen_dc),
            rect.left,
            rect.top,
            SRCCOPY | CAPTUREBLT,
        )
        .is_ok();

        let img = if ok {
            extract_rgba_from_bitmap(mem_dc, bmp, width, height)
        } else {
            None
        };

        let _ = SelectObject(mem_dc, old);
        let _ = DeleteObject(bmp.into());
        let _ = DeleteDC(mem_dc);
        let _ = ReleaseDC(None, screen_dc);
        img
    }
}

fn capture_window_hwnd(hwnd: HWND) -> Option<RgbaImage> {
    unsafe {
        if !IsWindowVisible(hwnd).as_bool() || IsIconic(hwnd).as_bool() {
            return None;
        }
        let mut rect = RECT::default();
        if GetWindowRect(hwnd, &mut rect).is_err() {
            return None;
        }
        let width = (rect.right - rect.left).max(0);
        let height = (rect.bottom - rect.top).max(0);
        if width <= 0 || height <= 0 {
            return None;
        }

        let win_dc = GetWindowDC(Some(hwnd));
        if win_dc.is_invalid() {
            return None;
        }
        let mem_dc = CreateCompatibleDC(Some(win_dc));
        if mem_dc.is_invalid() {
            let _ = ReleaseDC(Some(hwnd), win_dc);
            return None;
        }
        let bmp = CreateCompatibleBitmap(win_dc, width, height);
        if bmp.is_invalid() {
            let _ = DeleteDC(mem_dc);
            let _ = ReleaseDC(Some(hwnd), win_dc);
            return None;
        }
        let old = SelectObject(mem_dc, bmp.into());

        let mut ok = PrintWindow(hwnd, mem_dc, PW_RENDERFULLCONTENT_FLAG).as_bool();
        if !ok {
            ok = BitBlt(mem_dc, 0, 0, width, height, Some(win_dc), 0, 0, SRCCOPY).is_ok();
        }

        let img = if ok {
            extract_rgba_from_bitmap(mem_dc, bmp, width, height)
        } else {
            None
        };

        let _ = SelectObject(mem_dc, old);
        let _ = DeleteObject(bmp.into());
        let _ = DeleteDC(mem_dc);
        let _ = ReleaseDC(Some(hwnd), win_dc);
        img
    }
}

unsafe fn extract_rgba_from_bitmap(
    hdc: HDC,
    bmp: windows::Win32::Graphics::Gdi::HBITMAP,
    width: i32,
    height: i32,
) -> Option<RgbaImage> {
    let mut bmi = BITMAPINFO {
        bmiHeader: BITMAPINFOHEADER {
            biSize: size_of::<BITMAPINFOHEADER>() as u32,
            biWidth: width,
            biHeight: -height, // top-down DIB
            biPlanes: 1,
            biBitCount: 32,
            biCompression: BI_RGB.0,
            ..Default::default()
        },
        ..Default::default()
    };

    let mut bgra = vec![0u8; (width as usize) * (height as usize) * 4];
    let lines = unsafe {
        GetDIBits(
            hdc,
            bmp,
            0,
            height as u32,
            Some(bgra.as_mut_ptr().cast()),
            &mut bmi,
            DIB_RGB_COLORS,
        )
    };
    if lines == 0 {
        return None;
    }

    // BGRA -> RGBA 并保证不透明通道
    let mut non_black = false;
    for px in bgra.chunks_exact_mut(4) {
        px.swap(0, 2);
        px[3] = 255;
        if px[0] != 0 || px[1] != 0 || px[2] != 0 {
            non_black = true;
        }
    }
    if !non_black {
        return None;
    }
    RgbaImage::from_raw(width as u32, height as u32, bgra)
}

fn fit_image_png(img: &RgbaImage, max_w: u32, max_h: u32) -> Result<Vec<u8>, String> {
    let (w, h) = img.dimensions();
    let resized = if w > max_w || h > max_h {
        let scale = (max_w as f64 / w as f64).min(max_h as f64 / h as f64);
        let nw = ((w as f64 * scale).round() as u32).max(1);
        let nh = ((h as f64 * scale).round() as u32).max(1);
        image::imageops::resize(img, nw, nh, FilterType::Triangle)
    } else {
        img.clone()
    };

    let mut buf = Cursor::new(Vec::new());
    resized
        .write_to(&mut buf, ImageFormat::Png)
        .map_err(|e| format!("PNG 编码失败: {e}"))?;
    Ok(buf.into_inner())
}

/// 枚举可供插入截图的所有屏幕与可见窗口（排除当前应用自身窗口句柄）。
pub fn screenshot_sources(exclude_hwnds: &[isize]) -> Vec<ScreenshotSourceItem> {
    let mut out = Vec::new();
    for (idx, mon) in list_monitors().into_iter().enumerate() {
        if let Some(img) = capture_screen_rect(mon.rect) {
            if let Ok(png) = fit_image_png(&img, 300, 185) {
                out.push(ScreenshotSourceItem {
                    id: format!("screen:{idx}:0"),
                    name: format!("屏幕 {}", idx + 1),
                    screen: true,
                    thumbnail: format!("data:image/png;base64,{}", BASE64.encode(png)),
                });
            }
        }
    }

    for win in list_capturable_windows(exclude_hwnds).into_iter().take(16) {
        if let Some(img) = capture_window_hwnd(win.hwnd) {
            if let Ok(png) = fit_image_png(&img, 300, 185) {
                out.push(ScreenshotSourceItem {
                    id: format!("window:{}:0", win.hwnd.0 as usize),
                    name: win.title,
                    screen: false,
                    thumbnail: format!("data:image/png;base64,{}", BASE64.encode(png)),
                });
            }
        }
    }
    out
}

/// 按来源 ID 抓取高清截图（最高 2560×1600 PNG）。
pub fn capture_source_by_id(id: &str) -> Result<CapturedScreenshot, String> {
    if let Some(rest) = id.strip_prefix("screen:") {
        let idx_str = rest.split(':').next().unwrap_or("");
        let idx: usize = idx_str
            .parse()
            .map_err(|_| "请从可用的视窗中选择截图".to_string())?;
        let monitors = list_monitors();
        let mon = monitors
            .get(idx)
            .ok_or_else(|| "所选窗口或屏幕已关闭，无法截图".to_string())?;
        let img = capture_screen_rect(mon.rect)
            .ok_or_else(|| "所选窗口或屏幕已关闭，无法截图".to_string())?;
        let bytes = fit_image_png(&img, 2560, 1600)?;
        Ok(CapturedScreenshot {
            name: format!("屏幕 {} 截图", idx + 1),
            bytes,
        })
    } else if let Some(rest) = id.strip_prefix("window:") {
        let hwnd_str = rest.split(':').next().unwrap_or("");
        let hwnd_val: usize = hwnd_str
            .parse()
            .map_err(|_| "请从可用的视窗中选择截图".to_string())?;
        let hwnd = HWND(hwnd_val as *mut core::ffi::c_void);
        let title = unsafe {
            let len = GetWindowTextLengthW(hwnd);
            if len > 0 {
                let mut buf = vec![0u16; (len as usize) + 1];
                let copied = GetWindowTextW(hwnd, &mut buf);
                String::from_utf16_lossy(&buf[..copied.max(0) as usize])
                    .trim()
                    .to_string()
            } else {
                "窗口".to_string()
            }
        };
        let img = capture_window_hwnd(hwnd)
            .ok_or_else(|| "所选窗口或屏幕已关闭，无法截图".to_string())?;
        let bytes = fit_image_png(&img, 2560, 1600)?;
        Ok(CapturedScreenshot {
            name: format!("{} 截图", if title.is_empty() { "窗口" } else { &title }),
            bytes,
        })
    } else {
        Err("请从可用的视窗中选择截图".to_string())
    }
}
