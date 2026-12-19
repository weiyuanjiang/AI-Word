//! 多窗口管理器：Win32 无边框窗口装饰、47px 标题栏控制、多视图文档窗口、50/50 工作区并排同步比较、
//! 自适应网格排列、未保存关闭握手，以及离屏 WebView2 原生 PDF 导出与系统打印控制器。

use crate::ai_gateway::abort_window_ai_streams;
use crate::app_state::{
    AppState, PairedComparisonState, UserEvent, WindowAction, WindowContextState, PRODUCT_NAME,
};
use crate::print_pdf::PrintJobOptions;
use crate::protocol::handle_wordapp_protocol;
use image::GenericImageView;
use serde_json::{json, Value};
use std::collections::{HashMap, HashSet};
use std::fs;
use std::mem::size_of;
use std::path::PathBuf;
use std::sync::atomic::Ordering;
use std::sync::Arc;
use tao::dpi::{LogicalSize, PhysicalPosition, PhysicalSize};
use tao::event_loop::EventLoopWindowTarget;
use tao::platform::windows::{WindowBuilderExtWindows, WindowExtWindows};
use tao::window::{Icon, ResizeDirection, Window, WindowBuilder, WindowId};
use tokio::sync::oneshot;
use uuid::Uuid;
use webview2_com::Microsoft::Web::WebView2::Win32::{
    ICoreWebView2Environment6, ICoreWebView2PrintSettings, ICoreWebView2PrintSettings2,
    ICoreWebView2Settings3, ICoreWebView2Settings9, ICoreWebView2_16, ICoreWebView2_2,
    ICoreWebView2_7, COREWEBVIEW2_PRINT_COLLATION_COLLATED,
    COREWEBVIEW2_PRINT_COLLATION_UNCOLLATED, COREWEBVIEW2_PRINT_DIALOG_KIND_SYSTEM,
    COREWEBVIEW2_PRINT_DUPLEX_ONE_SIDED, COREWEBVIEW2_PRINT_DUPLEX_TWO_SIDED_LONG_EDGE,
    COREWEBVIEW2_PRINT_DUPLEX_TWO_SIDED_SHORT_EDGE, COREWEBVIEW2_PRINT_STATUS_PRINTER_UNAVAILABLE,
    COREWEBVIEW2_PRINT_STATUS_SUCCEEDED,
};
use webview2_com::{PrintCompletedHandler, PrintToPdfCompletedHandler};
use windows::core::{Interface, HSTRING, PCWSTR};
use windows::Win32::Foundation::{HWND, RECT};
use windows::Win32::Graphics::Gdi::{
    GetMonitorInfoW, MonitorFromWindow, MONITORINFO, MONITOR_DEFAULTTONEAREST,
};
use windows::Win32::UI::WindowsAndMessaging::{
    GetWindowRect, IsIconic, IsZoomed, SetForegroundWindow, SetWindowPos, ShowWindow, SWP_NOACTIVATE,
    SWP_NOZORDER, SW_MAXIMIZE, SW_RESTORE,
};
use wry::{
    DragDropEvent, NewWindowResponse, PageLoadEvent, WebContext, WebView, WebViewBuilder,
    WebViewBuilderExtWindows, WebViewExtWindows,
};

const IPC_BRIDGE_TEMPLATE: &str = include_str!("ipc_bridge.js");
const APP_ICON_BYTES: &[u8] = include_bytes!("../../../public/ai-word.ico");

#[derive(Debug, Clone, Copy)]
struct SavedWindowPlacement {
    rect: RECT,
    maximized: bool,
}

pub struct LiveWindow {
    pub window: Window,
    pub webview: WebView,
    pub was_maximized: bool,
}

enum PrintJobKind {
    Pdf {
        print_background: bool,
        reply: Option<oneshot::Sender<Result<Vec<u8>, String>>>,
    },
    Printer {
        options: PrintJobOptions,
        reply: Option<oneshot::Sender<Result<bool, String>>>,
    },
}

struct LivePrintJob {
    _window: Window,
    webview: WebView,
    kind: PrintJobKind,
    started: bool,
}

pub struct WindowManager {
    pub state: Arc<AppState>,
    pub web_context: WebContext,
    pub windows: HashMap<u32, LiveWindow>,
    pub tao_to_id: HashMap<WindowId, u32>,
    pub focused_id: Option<u32>,
    saved_comparison_bounds: Option<(SavedWindowPlacement, SavedWindowPlacement)>,
    print_jobs: HashMap<String, LivePrintJob>,
    app_icon: Option<Icon>,
}

fn decode_app_icon() -> Option<Icon> {
    let img = image::load_from_memory(APP_ICON_BYTES).ok()?;
    let (w, h) = img.dimensions();
    let rgba = img.into_rgba8().into_raw();
    Icon::from_rgba(rgba, w, h).ok()
}

fn work_area_for_hwnd(hwnd_val: isize) -> RECT {
    unsafe {
        let hwnd = HWND(hwnd_val as *mut core::ffi::c_void);
        let hmon = MonitorFromWindow(hwnd, MONITOR_DEFAULTTONEAREST);
        let mut info = MONITORINFO {
            cbSize: size_of::<MONITORINFO>() as u32,
            ..Default::default()
        };
        if GetMonitorInfoW(hmon, &mut info).as_bool() {
            info.rcWork
        } else {
            RECT {
                left: 0,
                top: 0,
                right: 1920,
                bottom: 1040,
            }
        }
    }
}

fn get_hwnd_rect_and_max(hwnd_val: isize) -> SavedWindowPlacement {
    unsafe {
        let hwnd = HWND(hwnd_val as *mut core::ffi::c_void);
        let mut rect = RECT::default();
        let _ = GetWindowRect(hwnd, &mut rect);
        let maximized = IsZoomed(hwnd).as_bool();
        SavedWindowPlacement { rect, maximized }
    }
}

fn set_hwnd_rect(win: &Window, rect: RECT) {
    let hwnd = HWND(win.hwnd() as *mut core::ffi::c_void);
    unsafe {
        if IsIconic(hwnd).as_bool() || IsZoomed(hwnd).as_bool() {
            let _ = ShowWindow(hwnd, SW_RESTORE);
        }
        let w = (rect.right - rect.left).max(360);
        let h = (rect.bottom - rect.top).max(280);
        let _ = SetWindowPos(
            hwnd,
            None,
            rect.left,
            rect.top,
            w,
            h,
            SWP_NOZORDER | SWP_NOACTIVATE,
        );
    }
    let _ = PhysicalPosition::new(rect.left, rect.top);
    let _ = PhysicalSize::new((rect.right - rect.left) as u32, (rect.bottom - rect.top) as u32);
}

impl WindowManager {
    pub fn new(state: Arc<AppState>) -> Self {
        let wv2_data_dir = state.user_data_dir.join("WebView2");
        let _ = fs::create_dir_all(&wv2_data_dir);
        Self {
            state,
            web_context: WebContext::new(Some(wv2_data_dir)),
            windows: HashMap::new(),
            tao_to_id: HashMap::new(),
            focused_id: None,
            saved_comparison_bounds: None,
            print_jobs: HashMap::new(),
            app_icon: decode_app_icon(),
        }
    }

    pub fn focus_window(&mut self, window_id: u32) {
        let Some(live) = self.windows.get(&window_id) else {
            return;
        };
        if live.window.is_minimized() {
            live.window.set_minimized(false);
        }
        live.window.set_visible(true);
        live.window.set_always_on_top(true);
        live.window.set_focus();
        unsafe {
            let _ = SetForegroundWindow(HWND(live.window.hwnd() as *mut core::ffi::c_void));
        }
        live.window.set_always_on_top(false);
        self.focused_id = Some(window_id);
    }

    pub fn active_window_id(&self) -> Option<u32> {
        if let Some(fid) = self.focused_id {
            if self.windows.contains_key(&fid) {
                return Some(fid);
            }
        }
        self.state
            .window_order
            .lock()
            .ok()
            .and_then(|o| o.first().copied())
    }

    pub fn emit_js(&self, window_id: u32, channel: &str, payload_json: &str) {
        if let Some(live) = self.windows.get(&window_id) {
            let ch_escaped = serde_json::to_string(channel).unwrap_or_else(|_| "\"\"".to_string());
            let script =
                format!("window.__wordDesktopEmit&&window.__wordDesktopEmit({ch_escaped},{payload_json});");
            let _ = live.webview.evaluate_script(&script);
        }
    }

    pub fn broadcast_js(&self, channel: &str, payload_json: &str, exclude: Option<u32>) {
        let ids: Vec<u32> = self.windows.keys().copied().collect();
        for wid in ids {
            if exclude == Some(wid) {
                continue;
            }
            self.emit_js(wid, channel, payload_json);
        }
    }

    /// 创建一个新的主文档或视图窗口。
    pub fn create_window(
        &mut self,
        target: &EventLoopWindowTarget<UserEvent>,
        startup: Option<Value>,
        pending_file: Option<PathBuf>,
        attach_doc: Option<Value>,
        duplicate_from: Option<u32>,
    ) -> Result<u32, String> {
        let window_id = self.state.next_window_id.fetch_add(1, Ordering::SeqCst);

        let mut win_builder = WindowBuilder::new()
            .with_title(PRODUCT_NAME)
            .with_inner_size(LogicalSize::new(1086.0, 625.0))
            .with_min_inner_size(LogicalSize::new(510.0, 365.0))
            .with_decorations(false)
            .with_undecorated_shadow(true)
            .with_visible(false);

        if let Some(ref icon) = self.app_icon {
            win_builder = win_builder.with_window_icon(Some(icon.clone()));
        }

        let window = win_builder
            .build(target)
            .map_err(|e| format!("无法创建应用窗口: {e}"))?;
        let hwnd = window.hwnd() as isize;

        {
            let mut wins = self
                .state
                .windows
                .lock()
                .map_err(|_| "窗口状态锁定失败".to_string())?;
            wins.insert(
                window_id,
                WindowContextState {
                    hwnd,
                    startup,
                    pending_file: pending_file.map(|p| p.to_string_lossy().to_string()),
                    group_id: None,
                    closing: false,
                    allow_close: false,
                    screenshot_sources: HashSet::new(),
                    native_layout: None,
                    dropped_paths: Vec::new(),
                },
            );
            if let Ok(mut order) = self.state.window_order.lock() {
                order.push(window_id);
            }
        }

        if let Some(doc) = attach_doc {
            let _ = self.state.attach_document(window_id, doc);
        } else if let Some(src_wid) = duplicate_from {
            let shared_gid = self
                .state
                .windows
                .lock()
                .ok()
                .and_then(|w| w.get(&src_wid).and_then(|c| c.group_id.clone()));
            if let Some(gid) = shared_gid {
                if let (Ok(mut wins), Ok(mut groups)) =
                    (self.state.windows.lock(), self.state.groups.lock())
                {
                    if let Some(group) = groups.get_mut(&gid) {
                        group.views.push(window_id);
                        if let Some(ctx) = wins.get_mut(&window_id) {
                            ctx.group_id = Some(gid);
                        }
                    }
                }
                self.state.publish_window_list();
            }
        }

        let init_script = IPC_BRIDGE_TEMPLATE
            .replace("__AI_WORD_WINDOW_ID__", &window_id.to_string())
            .replace(
                "__AI_WORD_IPC_SECRET__",
                &serde_json::to_string(&self.state.ipc_secret).unwrap(),
            );

        let proto_state = Arc::clone(&self.state);
        let drop_state = Arc::clone(&self.state);
        let load_proxy = self.state.proxy.clone();
        let title_win_id = window_id;
        let title_state = Arc::clone(&self.state);

        let mut wv_builder = WebViewBuilder::new_with_web_context(&mut self.web_context)
            .with_https_scheme(true)
            .with_background_color((0xE5, 0xE5, 0xE5, 0xFF));

        if let Ok(extra_args) = std::env::var("WEBVIEW2_ADDITIONAL_BROWSER_ARGUMENTS") {
            if !extra_args.trim().is_empty() {
                wv_builder = wv_builder.with_additional_browser_args(&extra_args);
            }
        }

        let webview = wv_builder
            .with_initialization_script(&init_script)
            .with_asynchronous_custom_protocol(
                "wordapp".to_string(),
                move |_wv_id, request, responder| {
                    handle_wordapp_protocol(Arc::clone(&proto_state), request, responder);
                },
            )
            .with_new_window_req_handler(|_, _| NewWindowResponse::Deny)
            .with_navigation_handler(|uri| {
                uri.starts_with("https://wordapp.localhost/")
                    || uri.starts_with("http://wordapp.localhost/")
            })
            .with_drag_drop_handler(move |event| {
                match event {
                    DragDropEvent::Enter { paths, .. } | DragDropEvent::Drop { paths, .. } => {
                        if !paths.is_empty() {
                            if let Ok(mut wins) = drop_state.windows.lock() {
                                if let Some(ctx) = wins.get_mut(&window_id) {
                                    ctx.dropped_paths = paths;
                                }
                            }
                        }
                    }
                    _ => {}
                }
                // 返回 false 让 WebView2 继续向页面派发标准 DOM dragover / drop 事件
                false
            })
            .with_document_title_changed_handler(move |new_title| {
                let _ = title_state.proxy.send_event(UserEvent::EmitToWindow {
                    window_id: title_win_id,
                    channel: "__internal:set-os-title".to_string(),
                    payload_json: new_title,
                });
            })
            .with_on_page_load_handler(move |event, _url| {
                if matches!(event, PageLoadEvent::Finished) {
                    let _ = load_proxy.send_event(UserEvent::FocusFileWindow {
                        target_id: window_id,
                    });
                }
            })
            .with_url("https://wordapp.localhost/index.html")
            .build(&window)
            .map_err(|e| format!("无法初始化 WebView2 渲染引擎: {e}"))?;

        // 启用 WebView2 原生非客户区拖拽区域支持 (`-webkit-app-region: drag`)，并关闭浏览器内置快捷键/缩放/状态栏以免抢占标准 Word 快捷键（F5/F7/F12/Ctrl+F/G/H/J/O/P/R/U/0 等）
        unsafe {
            if let Ok(core) = webview.controller().CoreWebView2() {
                if let Ok(settings) = core.Settings() {
                    let _ = settings.SetIsStatusBarEnabled(false);
                    let _ = settings.SetIsZoomControlEnabled(false);
                    if let Ok(s3) = settings.cast::<ICoreWebView2Settings3>() {
                        let _ = s3.SetAreBrowserAcceleratorKeysEnabled(false);
                    }
                    if let Ok(s9) = settings.cast::<ICoreWebView2Settings9>() {
                        let _ = s9.SetIsNonClientRegionSupportEnabled(true);
                    }
                }
            }
        }

        // 兜底显示定时器：防止极端显卡环境下 PageLoadEvent 延迟导致窗口隐藏
        let fallback_proxy = self.state.proxy.clone();
        self.state.runtime.spawn(async move {
            tokio::time::sleep(std::time::Duration::from_millis(750)).await;
            let _ = fallback_proxy.send_event(UserEvent::FocusFileWindow {
                target_id: window_id,
            });
        });

        self.tao_to_id.insert(window.id(), window_id);
        self.windows.insert(
            window_id,
            LiveWindow {
                window,
                webview,
                was_maximized: false,
            },
        );
        self.focused_id = Some(window_id);
        Ok(window_id)
    }

    pub fn sync_window_maximized_state(&mut self, tao_id: WindowId) {
        let Some(&wid) = self.tao_to_id.get(&tao_id) else {
            return;
        };
        let now_max = self
            .windows
            .get(&wid)
            .map(|l| l.window.is_maximized())
            .unwrap_or(false);
        let changed = if let Some(live) = self.windows.get_mut(&wid) {
            if live.was_maximized != now_max {
                live.was_maximized = now_max;
                true
            } else {
                false
            }
        } else {
            false
        };
        if changed {
            self.emit_js(wid, "window:maximized", if now_max { "true" } else { "false" });
        }
    }

    /// 尝试关闭窗口：若存在未保存修改或多视图共享，则拦截关闭并发送 `app:request-close`。
    pub fn request_close_window(&mut self, window_id: u32, force: bool) {
        let (allow_immediate, already_closing, shared) = {
            let mut wins = match self.state.windows.lock() {
                Ok(w) => w,
                Err(_) => return,
            };
            let groups = match self.state.groups.lock() {
                Ok(g) => g,
                Err(_) => return,
            };
            let Some(ctx) = wins.get_mut(&window_id) else {
                return;
            };
            if force || ctx.allow_close {
                (true, false, false)
            } else {
                let group = ctx.group_id.as_ref().and_then(|gid| groups.get(gid));
                let shared = group.map(|g| g.views.len() > 1).unwrap_or(false);
                let dirty = group
                    .and_then(|g| g.document.get("dirty"))
                    .and_then(Value::as_bool)
                    == Some(true);
                if !dirty && !shared {
                    (true, false, false)
                } else if ctx.closing {
                    (false, true, shared)
                } else {
                    ctx.closing = true;
                    (false, false, shared)
                }
            }
        };

        if allow_immediate {
            self.destroy_window(window_id);
        } else if !already_closing {
            let payload = serde_json::to_string(&json!({ "shared": shared })).unwrap();
            self.emit_js(window_id, "app:request-close", &payload);
        }
    }

    pub fn destroy_window(&mut self, window_id: u32) {
        abort_window_ai_streams(&self.state, window_id);

        // 若该窗口处于并排比较中，自动退出并恢复另一窗口
        let in_pair = self
            .state
            .paired_comparison
            .lock()
            .ok()
            .and_then(|g| g.clone())
            .map(|p| p.left_id == window_id || p.right_id == window_id)
            .unwrap_or(false);
        if in_pair {
            self.end_comparison(true);
        }

        self.state.detach_document(window_id);
        if let Ok(mut wins) = self.state.windows.lock() {
            wins.remove(&window_id);
        }
        if let Ok(mut order) = self.state.window_order.lock() {
            order.retain(|&id| id != window_id);
        }
        if let Some(removed) = self.windows.remove(&window_id) {
            self.tao_to_id.remove(&removed.window.id());
        }
        if self.focused_id == Some(window_id) {
            self.focused_id = self.windows.keys().next().copied();
        }
    }

    fn end_comparison(&mut self, restore: bool) {
        let prev_pair = self
            .state
            .paired_comparison
            .lock()
            .ok()
            .and_then(|mut g| g.take());
        let saved_bounds = self.saved_comparison_bounds.take();
        let Some(pair) = prev_pair else {
            return;
        };

        if restore {
            if let Some((left_saved, right_saved)) = saved_bounds {
                if let Some(lw) = self.windows.get(&pair.left_id) {
                    set_hwnd_rect(&lw.window, left_saved.rect);
                    if left_saved.maximized {
                        unsafe {
                            let _ = ShowWindow(
                                HWND(lw.window.hwnd() as *mut core::ffi::c_void),
                                SW_MAXIMIZE,
                            );
                        }
                    }
                }
                if let Some(rw) = self.windows.get(&pair.right_id) {
                    set_hwnd_rect(&rw.window, right_saved.rect);
                    if right_saved.maximized {
                        unsafe {
                            let _ = ShowWindow(
                                HWND(rw.window.hwnd() as *mut core::ffi::c_void),
                                SW_MAXIMIZE,
                            );
                        }
                    }
                }
            }
        }

        let off_json = r#"{"paired":false,"sync":false}"#;
        self.emit_js(pair.left_id, "app:comparison", off_json);
        self.emit_js(pair.right_id, "app:comparison", off_json);
    }

    fn place_comparison(&self) {
        let Some(pair) = self
            .state
            .paired_comparison
            .lock()
            .ok()
            .and_then(|g| g.clone())
        else {
            return;
        };
        let (Some(left), Some(right)) = (
            self.windows.get(&pair.left_id),
            self.windows.get(&pair.right_id),
        ) else {
            return;
        };
        let area = work_area_for_hwnd(left.window.hwnd() as isize);
        let total_w = area.right - area.left;
        let split = total_w / 2;

        set_hwnd_rect(
            &left.window,
            RECT {
                left: area.left,
                top: area.top,
                right: area.left + split,
                bottom: area.bottom,
            },
        );
        set_hwnd_rect(
            &right.window,
            RECT {
                left: area.left + split,
                top: area.top,
                right: area.right,
                bottom: area.bottom,
            },
        );
    }

    fn arrange_all_document_windows(&mut self, requester_id: u32) -> bool {
        let doc_win_ids: Vec<u32> = {
            let order = self
                .state
                .window_order
                .lock()
                .map(|o| o.clone())
                .unwrap_or_default();
            let wins = match self.state.windows.lock() {
                Ok(w) => w,
                Err(_) => return false,
            };
            order
                .into_iter()
                .filter(|id| {
                    wins.get(id)
                        .and_then(|c| c.group_id.as_ref())
                        .is_some()
                        && self.windows.contains_key(id)
                })
                .collect()
        };

        if doc_win_ids.len() < 2 {
            return false;
        }
        self.end_comparison(false);

        let anchor_hwnd = self
            .windows
            .get(&requester_id)
            .map(|w| w.window.hwnd() as isize)
            .unwrap_or(0);
        let area = work_area_for_hwnd(anchor_hwnd);
        let width = (area.right - area.left) as f64;
        let height = (area.bottom - area.top) as f64;
        let count = doc_win_ids.len();

        let cols = if height / (count as f64) >= 375.0 {
            1usize
        } else {
            (count as f64).sqrt().ceil() as usize
        };
        let rows = (count + cols - 1) / cols;

        for (idx, wid) in doc_win_ids.into_iter().enumerate() {
            let col = idx % cols;
            let row = idx / cols;
            let l_off = (width * (col as f64) / (cols as f64)).round() as i32;
            let r_off = (width * ((col + 1) as f64) / (cols as f64)).round() as i32;
            let t_off = (height * (row as f64) / (rows as f64)).round() as i32;
            let b_off = (height * ((row + 1) as f64) / (rows as f64)).round() as i32;
            if let Some(live) = self.windows.get(&wid) {
                set_hwnd_rect(
                    &live.window,
                    RECT {
                        left: area.left + l_off,
                        top: area.top + t_off,
                        right: area.left + r_off,
                        bottom: area.top + b_off,
                    },
                );
            }
        }
        self.focus_window(requester_id);
        true
    }

    pub fn handle_window_action(&mut self, window_id: u32, action: WindowAction) -> Result<Value, String> {
        match action {
            WindowAction::SetTitleTheme { dark } => {
                if let Some(live) = self.windows.get(&window_id) {
                    let bg = if dark {
                        (0x26, 0x26, 0x26, 0xFF)
                    } else {
                        (0xE5, 0xE5, 0xE5, 0xFF)
                    };
                    let _ = live.webview.set_background_color(bg);
                }
                Ok(Value::Bool(true))
            }
            WindowAction::CloseWindow { force } => {
                self.request_close_window(window_id, force);
                Ok(Value::Bool(true))
            }
            WindowAction::CloseIfMultiWindow => {
                if self.windows.len() < 2 {
                    return Ok(Value::Bool(false));
                }
                self.request_close_window(window_id, false);
                Ok(Value::Bool(true))
            }
            WindowAction::ActivateTarget { target_id } => {
                self.focus_window(target_id);
                Ok(Value::Null)
            }
            WindowAction::ArrangeWindows => {
                let ok = self.arrange_all_document_windows(window_id);
                Ok(Value::Bool(ok))
            }
            WindowAction::CompareWith { target_id } => {
                let currently_paired = self
                    .state
                    .paired_comparison
                    .lock()
                    .ok()
                    .and_then(|g| g.clone())
                    .map(|p| p.left_id == window_id || p.right_id == window_id)
                    .unwrap_or(false);
                if currently_paired {
                    self.end_comparison(true);
                    return Ok(Value::Bool(true));
                }

                let target_has_group = self
                    .state
                    .windows
                    .lock()
                    .ok()
                    .and_then(|w| w.get(&target_id).and_then(|c| c.group_id.clone()))
                    .is_some();
                if !target_has_group
                    || target_id == window_id
                    || !self.windows.contains_key(&window_id)
                    || !self.windows.contains_key(&target_id)
                {
                    return Ok(Value::Bool(false));
                }

                self.end_comparison(true);
                let l_hwnd = self.windows[&window_id].window.hwnd() as isize;
                let r_hwnd = self.windows[&target_id].window.hwnd() as isize;
                self.saved_comparison_bounds = Some((
                    get_hwnd_rect_and_max(l_hwnd),
                    get_hwnd_rect_and_max(r_hwnd),
                ));
                if let Ok(mut g) = self.state.paired_comparison.lock() {
                    *g = Some(PairedComparisonState {
                        left_id: window_id,
                        right_id: target_id,
                        sync: true,
                    });
                }
                self.place_comparison();
                self.focus_window(window_id);
                let on_json = r#"{"paired":true,"sync":true}"#;
                self.emit_js(window_id, "app:comparison", on_json);
                self.emit_js(target_id, "app:comparison", on_json);
                Ok(Value::Bool(true))
            }
            WindowAction::ResetComparison => {
                let is_member = self
                    .state
                    .paired_comparison
                    .lock()
                    .ok()
                    .and_then(|g| g.clone())
                    .map(|p| p.left_id == window_id || p.right_id == window_id)
                    .unwrap_or(false);
                if is_member {
                    self.place_comparison();
                }
                Ok(Value::Null)
            }
            WindowAction::ToggleSyncScroll => {
                let updated = if let Ok(mut g) = self.state.paired_comparison.lock() {
                    if let Some(p) = g.as_mut() {
                        if p.left_id == window_id || p.right_id == window_id {
                            p.sync = !p.sync;
                            Some(p.clone())
                        } else {
                            None
                        }
                    } else {
                        None
                    }
                } else {
                    None
                };
                if let Some(p) = updated {
                    let payload = serde_json::to_string(&json!({ "paired": true, "sync": p.sync }))
                        .unwrap();
                    self.emit_js(p.left_id, "app:comparison", &payload);
                    self.emit_js(p.right_id, "app:comparison", &payload);
                }
                Ok(Value::Null)
            }
            WindowAction::RelayScroll { position } => {
                let peer = self
                    .state
                    .paired_comparison
                    .lock()
                    .ok()
                    .and_then(|g| g.clone())
                    .filter(|p| p.sync && (p.left_id == window_id || p.right_id == window_id))
                    .map(|p| {
                        if p.left_id == window_id {
                            p.right_id
                        } else {
                            p.left_id
                        }
                    });
                if let Some(peer_id) = peer {
                    let clamped = position.clamp(0.0, 1.0);
                    self.emit_js(peer_id, "app:scroll-to", &clamped.to_string());
                }
                Ok(Value::Null)
            }
            WindowAction::Minimize => {
                if let Some(live) = self.windows.get(&window_id) {
                    live.window.set_minimized(true);
                }
                Ok(Value::Bool(true))
            }
            WindowAction::ToggleMaximize => {
                if let Some(live) = self.windows.get(&window_id) {
                    let next = !live.window.is_maximized();
                    live.window.set_maximized(next);
                }
                if let Some(tao_id) = self.windows.get(&window_id).map(|l| l.window.id()) {
                    self.sync_window_maximized_state(tao_id);
                }
                Ok(Value::Bool(true))
            }
            WindowAction::DragWindow => {
                if let Some(live) = self.windows.get(&window_id) {
                    let _ = live.window.drag_window();
                }
                Ok(Value::Bool(true))
            }
            WindowAction::DragResize { direction } => {
                let dir = match direction.as_str() {
                    "n" => Some(ResizeDirection::North),
                    "s" => Some(ResizeDirection::South),
                    "e" => Some(ResizeDirection::East),
                    "w" => Some(ResizeDirection::West),
                    "ne" => Some(ResizeDirection::NorthEast),
                    "nw" => Some(ResizeDirection::NorthWest),
                    "se" => Some(ResizeDirection::SouthEast),
                    "sw" => Some(ResizeDirection::SouthWest),
                    _ => None,
                };
                if let (Some(live), Some(d)) = (self.windows.get(&window_id), dir) {
                    let _ = live.window.drag_resize_window(d);
                }
                Ok(Value::Bool(true))
            }
        }
    }

    // ==================== 隐藏离屏 WebView2 原生 PDF 渲染与系统打印 ====================
    pub fn start_print_job(
        &mut self,
        target: &EventLoopWindowTarget<UserEvent>,
        print_id: String,
        is_pdf: bool,
        print_background: bool,
        options: Option<PrintJobOptions>,
        pdf_reply: Option<oneshot::Sender<Result<Vec<u8>, String>>>,
        print_reply: Option<oneshot::Sender<Result<bool, String>>>,
    ) {
        let win_res = WindowBuilder::new()
            .with_visible(false)
            .with_decorations(false)
            .with_inner_size(LogicalSize::new(900.0, 1200.0))
            .build(target);

        let window = match win_res {
            Ok(w) => w,
            Err(e) => {
                let msg = format!("创建离屏打印窗口失败: {e}");
                if let Some(tx) = pdf_reply {
                    let _ = tx.send(Err(msg));
                } else if let Some(tx) = print_reply {
                    let _ = tx.send(Err(msg));
                }
                return;
            }
        };

        let job_id = print_id.clone();
        let proto_state = Arc::clone(&self.state);
        let ready_proxy = self.state.proxy.clone();
        let load_proxy = self.state.proxy.clone();
        let job_id_ipc = job_id.clone();
        let job_id_load = job_id.clone();

        let wait_script = r#"
          window.addEventListener('load', () => {
            Promise.all([...document.images].map(img => img.decode().catch(() => {})))
              .then(() => document.fonts ? document.fonts.ready : Promise.resolve())
              .then(() => window.ipc.postMessage('print-ready'))
              .catch(() => window.ipc.postMessage('print-ready'));
          });
        "#;

        let wv_res = WebViewBuilder::new_with_web_context(&mut self.web_context)
            .with_https_scheme(true)
            .with_initialization_script(wait_script)
            .with_asynchronous_custom_protocol(
                "wordapp".to_string(),
                move |_id, req, resp| {
                    handle_wordapp_protocol(Arc::clone(&proto_state), req, resp);
                },
            )
            .with_ipc_handler(move |msg| {
                if msg.body() == "print-ready" {
                    let _ = ready_proxy.send_event(UserEvent::EmitToWindow {
                        window_id: 0,
                        channel: "__internal:print-ready".to_string(),
                        payload_json: job_id_ipc.clone(),
                    });
                }
            })
            .with_on_page_load_handler(move |ev, _| {
                if matches!(ev, PageLoadEvent::Finished) {
                    let p = load_proxy.clone();
                    let jid = job_id_load.clone();
                    std::thread::spawn(move || {
                        std::thread::sleep(std::time::Duration::from_millis(250));
                        let _ = p.send_event(UserEvent::EmitToWindow {
                            window_id: 0,
                            channel: "__internal:print-ready".to_string(),
                            payload_json: jid,
                        });
                    });
                }
            })
            .with_url(&format!("https://wordapp.localhost/print/{print_id}"))
            .build(&window);

        match wv_res {
            Ok(webview) => {
                let kind = if is_pdf {
                    PrintJobKind::Pdf {
                        print_background,
                        reply: pdf_reply,
                    }
                } else {
                    PrintJobKind::Printer {
                        options: options.unwrap_or_default(),
                        reply: print_reply,
                    }
                };
                self.print_jobs.insert(
                    job_id,
                    LivePrintJob {
                        _window: window,
                        webview,
                        kind,
                        started: false,
                    },
                );
            }
            Err(e) => {
                let msg = format!("初始化离屏打印 WebView 失败: {e}");
                if let Some(tx) = pdf_reply {
                    let _ = tx.send(Err(msg));
                } else if let Some(tx) = print_reply {
                    let _ = tx.send(Err(msg));
                }
            }
        }
    }

    pub fn execute_ready_print_job(&mut self, job_id: &str) {
        let Some(job) = self.print_jobs.get_mut(job_id) else {
            return;
        };
        if job.started {
            return;
        }
        job.started = true;

        let cleanup_proxy = self.state.proxy.clone();
        let jid_owned = job_id.to_string();

        unsafe {
            let Ok(core) = job.webview.controller().CoreWebView2() else {
                self.fail_and_cleanup_print_job(job_id, "无法获取打印引擎句柄");
                return;
            };

            let create_settings = |print_bg: bool| -> Option<ICoreWebView2PrintSettings> {
                let wv2 = core.cast::<ICoreWebView2_2>().ok()?;
                let env = wv2.Environment().ok()?;
                let env6 = env.cast::<ICoreWebView2Environment6>().ok()?;
                let s = env6.CreatePrintSettings().ok()?;
                let _ = s.SetShouldPrintBackgrounds(print_bg);
                let _ = s.SetShouldPrintHeaderAndFooter(false);
                Some(s)
            };

            match &mut job.kind {
                PrintJobKind::Pdf {
                    print_background,
                    reply,
                } => {
                    let Some(tx) = reply.take() else {
                        return;
                    };
                    let Ok(wv7) = core.cast::<ICoreWebView2_7>() else {
                        let _ = tx.send(Err("当前系统 WebView2 版本不支持 PDF 导出".to_string()));
                        let _ = cleanup_proxy.send_event(UserEvent::CleanupPrintJob {
                            job_id: jid_owned,
                        });
                        return;
                    };

                    let temp_pdf =
                        std::env::temp_dir().join(format!("ai-word-pdf-{}.pdf", Uuid::new_v4()));
                    let path_hstr = HSTRING::from(temp_pdf.as_os_str());
                    let settings = create_settings(*print_background);

                    let c_proxy = cleanup_proxy.clone();
                    let jid_cb = jid_owned.clone();
                    let mut tx_opt = Some(tx);
                    let handler = PrintToPdfCompletedHandler::create(Box::new(
                        move |hr, is_success| {
                            if let Some(sender) = tx_opt.take() {
                                if hr.is_ok() && is_success {
                                    match fs::read(&temp_pdf) {
                                        Ok(bytes) => {
                                            let _ = sender.send(Ok(bytes));
                                        }
                                        Err(e) => {
                                            let _ = sender
                                                .send(Err(format!("读取生成的 PDF 失败: {e}")));
                                        }
                                    }
                                } else {
                                    let _ = sender.send(Err("生成 PDF 文档失败".to_string()));
                                }
                            }
                            let _ = fs::remove_file(&temp_pdf);
                            let _ =
                                c_proxy.send_event(UserEvent::CleanupPrintJob { job_id: jid_cb.clone() });
                            Ok(())
                        },
                    ));

                    if let Err(e) = wv7.PrintToPdf(
                        PCWSTR(path_hstr.as_ptr()),
                        settings.as_ref(),
                        &handler,
                    ) {
                        let _ = cleanup_proxy.send_event(UserEvent::CleanupPrintJob {
                            job_id: jid_owned,
                        });
                        eprintln!("[AI-Word PrintToPdf error] {e}");
                    }
                }

                PrintJobKind::Printer { options, reply } => {
                    let Some(tx) = reply.take() else {
                        return;
                    };
                    let Ok(wv16) = core.cast::<ICoreWebView2_16>() else {
                        let _ = tx.send(Err("当前系统 WebView2 版本不支持原生打印".to_string()));
                        let _ = cleanup_proxy.send_event(UserEvent::CleanupPrintJob {
                            job_id: jid_owned,
                        });
                        return;
                    };

                    let print_bg = options.print_background.unwrap_or(true);
                    let silent = options.quick == Some(true)
                        || options
                            .device_name
                            .as_ref()
                            .map(|s| !s.is_empty())
                            .unwrap_or(false);

                    if !silent {
                        let res = wv16.ShowPrintUI(COREWEBVIEW2_PRINT_DIALOG_KIND_SYSTEM);
                        let _ = tx.send(res.map(|_| true).map_err(|e| format!("打印失败: {e}")));
                        // 留出时间给系统打印对话框快照，随后销毁离屏窗口
                        let c_proxy = cleanup_proxy.clone();
                        self.state.runtime.spawn(async move {
                            tokio::time::sleep(std::time::Duration::from_secs(10)).await;
                            let _ = c_proxy
                                .send_event(UserEvent::CleanupPrintJob { job_id: jid_owned });
                        });
                        return;
                    }

                    let settings = create_settings(print_bg);
                    if let Some(s2) = settings
                        .as_ref()
                        .and_then(|s| s.cast::<ICoreWebView2PrintSettings2>().ok())
                    {
                        if let Some(ref dev) = options.device_name {
                            if !dev.is_empty() {
                                let h = HSTRING::from(dev.as_str());
                                let _ = s2.SetPrinterName(PCWSTR(h.as_ptr()));
                            }
                        }
                        if let Some(copies) = options.copies {
                            let _ = s2.SetCopies(copies.max(1) as i32);
                        }
                        if let Some(collate) = options.collate {
                            let _ = s2.SetCollation(if collate {
                                COREWEBVIEW2_PRINT_COLLATION_COLLATED
                            } else {
                                COREWEBVIEW2_PRINT_COLLATION_UNCOLLATED
                            });
                        }
                        if let Some(ref duplex) = options.duplex_mode {
                            let mode = match duplex.as_str() {
                                "longEdge" => COREWEBVIEW2_PRINT_DUPLEX_TWO_SIDED_LONG_EDGE,
                                "shortEdge" => COREWEBVIEW2_PRINT_DUPLEX_TWO_SIDED_SHORT_EDGE,
                                _ => COREWEBVIEW2_PRINT_DUPLEX_ONE_SIDED,
                            };
                            let _ = s2.SetDuplex(mode);
                        }
                        if let Some(pps) = options.pages_per_sheet {
                            if matches!(pps, 1 | 2 | 4 | 6 | 9 | 16) {
                                let _ = s2.SetPagesPerSide(pps as i32);
                            }
                        }
                        if let Some(ref ranges_str) = options.page_ranges.as_ref().and_then(Value::as_str) {
                            if !ranges_str.is_empty() {
                                let h = HSTRING::from(*ranges_str);
                                let _ = s2.SetPageRanges(PCWSTR(h.as_ptr()));
                            }
                        }
                    }

                    let c_proxy = cleanup_proxy.clone();
                    let jid_cb = jid_owned.clone();
                    let mut tx_opt = Some(tx);
                    let handler =
                        PrintCompletedHandler::create(Box::new(move |hr, print_status| {
                            if let Some(sender) = tx_opt.take() {
                                if hr.is_ok()
                                    && print_status == COREWEBVIEW2_PRINT_STATUS_SUCCEEDED
                                {
                                    let _ = sender.send(Ok(true));
                                } else if print_status
                                    == COREWEBVIEW2_PRINT_STATUS_PRINTER_UNAVAILABLE
                                {
                                    let _ = sender.send(Err("所选打印机当前不可用".to_string()));
                                } else {
                                    let _ = sender.send(Ok(false));
                                }
                            }
                            let _ = c_proxy.send_event(UserEvent::CleanupPrintJob {
                                job_id: jid_cb.clone(),
                            });
                            Ok(())
                        }));

                    if let Err(e) = wv16.Print(settings.as_ref(), &handler) {
                        let _ = cleanup_proxy.send_event(UserEvent::CleanupPrintJob {
                            job_id: jid_owned,
                        });
                        eprintln!("[AI-Word Print error] {e}");
                    }
                }
            }
        }
    }

    fn fail_and_cleanup_print_job(&mut self, job_id: &str, msg: &str) {
        if let Some(mut job) = self.print_jobs.remove(job_id) {
            match &mut job.kind {
                PrintJobKind::Pdf { reply, .. } => {
                    if let Some(tx) = reply.take() {
                        let _ = tx.send(Err(msg.to_string()));
                    }
                }
                PrintJobKind::Printer { reply, .. } => {
                    if let Some(tx) = reply.take() {
                        let _ = tx.send(Err(msg.to_string()));
                    }
                }
            }
        }
    }

    pub fn cleanup_print_job(&mut self, job_id: &str) {
        self.print_jobs.remove(job_id);
    }
}
