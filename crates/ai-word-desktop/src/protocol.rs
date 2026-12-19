//! `https://wordapp.localhost` 进程内异步安全协议路由器：
//! 1. 内嵌 `dist/` 静态前端资源直出（单文件 `ai-word.exe` 自包含运行，同时兼容本地 `dist/` 热更新）；
//! 2. `/print/<uuid>` 独立 CSP 打印页面服务；
//! 3. `/__ipc/<command>` 全量 73+ 项桌面 RPC 接口（支持 50MB 级二进制 `Uint8Array` 零膨胀直传）。

use crate::ai_gateway::{
    abort_ai_stream, generate_ai_image, list_ai_models, save_ai_config, start_ai_stream,
    test_ai_connection,
};
use crate::app_state::{
    document_extension, file_key, valid_document_path, valid_filename_stem, AppState,
    NativeLayoutCache, OpenedDocumentPayload, UserEvent, WindowAction, OPEN_EXTENSIONS,
    PRODUCT_NAME, SAVE_EXTENSIONS,
};
use crate::capture::{capture_source_by_id, screenshot_sources};
use crate::dialogs_shell::{
    confirm_unsaved_changes, open_external_url, pick_folder, pick_open_file, pick_save_file,
    read_clipboard_text, read_rich_clipboard, show_item_in_folder, test_dialog_state,
    write_clipboard_text,
};
use crate::fonts::installed_fonts;
use crate::print_pdf::{
    list_printers, open_printer_properties, render_print_page_html, PrintJobOptions,
};
use crate::word_com::{read_word_layout, read_word_synonyms};
use crate::zone_ads::{atomic_write, open_installed_word, read_word_zone, word_zone_id};
use ai_word_core::trust_policy::assert_word_trust_save;
use base64::{engine::general_purpose::STANDARD as BASE64, Engine as _};
use http::{Request, Response, StatusCode};
use percent_encoding::percent_decode_str;
use rust_embed::RustEmbed;
use serde_json::{json, Value};
use std::fs;
use std::path::{Path, PathBuf};
use std::sync::atomic::Ordering;
use std::sync::Arc;
use std::time::UNIX_EPOCH;
use tokio::sync::oneshot;
use url::Url;
use uuid::Uuid;
use wry::RequestAsyncResponder;

#[derive(RustEmbed)]
#[folder = "../../dist"]
struct EmbeddedDist;

fn mime_for_path(path: &str) -> &'static str {
    let ext = Path::new(path)
        .extension()
        .and_then(|e| e.to_str())
        .unwrap_or("")
        .to_ascii_lowercase();
    match ext.as_str() {
        "html" => "text/html; charset=utf-8",
        "js" | "mjs" => "text/javascript; charset=utf-8",
        "css" => "text/css; charset=utf-8",
        "wasm" => "application/wasm",
        "json" => "application/json; charset=utf-8",
        "svg" => "image/svg+xml",
        "png" => "image/png",
        "ico" => "image/x-icon",
        "jpg" | "jpeg" => "image/jpeg",
        "gif" => "image/gif",
        "webp" => "image/webp",
        "xml" => "application/xml; charset=utf-8",
        "woff2" => "font/woff2",
        "woff" => "font/woff",
        "ttf" => "font/ttf",
        _ => "application/octet-stream",
    }
}

fn json_response(status: StatusCode, val: &Value) -> Response<Vec<u8>> {
    let body = serde_json::to_vec(val).unwrap_or_else(|_| b"null".to_vec());
    Response::builder()
        .status(status)
        .header("Content-Type", "application/json; charset=utf-8")
        .header("Cache-Control", "no-store")
        .body(body)
        .unwrap()
}

fn empty_204() -> Response<Vec<u8>> {
    Response::builder()
        .status(StatusCode::NO_CONTENT)
        .header("Cache-Control", "no-store")
        .body(Vec::new())
        .unwrap()
}

fn error_response(status: StatusCode, msg: &str) -> Response<Vec<u8>> {
    json_response(status, &json!({ "error": msg }))
}

fn binary_response(bytes: Vec<u8>, meta: Option<&Value>) -> Response<Vec<u8>> {
    let mut builder = Response::builder()
        .status(StatusCode::OK)
        .header("Content-Type", "application/octet-stream")
        .header("Cache-Control", "no-store");
    if let Some(m) = meta {
        let encoded = BASE64.encode(serde_json::to_vec(m).unwrap_or_else(|_| b"{}".to_vec()));
        builder = builder.header("X-Word-Meta", encoded);
    }
    builder.body(bytes).unwrap()
}

fn opened_doc_response(doc: Option<OpenedDocumentPayload>) -> Response<Vec<u8>> {
    let Some(d) = doc else {
        return empty_204();
    };
    let meta = json!({
        "path": d.path,
        "name": d.name,
        "sourceZone": d.source_zone,
        "protection": d.protection,
        "converted": d.converted,
    });
    binary_response(d.bytes, Some(&meta))
}

fn decode_meta_header(req: &Request<Vec<u8>>) -> Value {
    req.headers()
        .get("x-word-meta")
        .and_then(|v| v.to_str().ok())
        .and_then(|b64| BASE64.decode(b64).ok())
        .and_then(|bytes| serde_json::from_slice(&bytes).ok())
        .unwrap_or_else(|| json!({}))
}

fn serve_static_asset(raw_path: &str) -> Response<Vec<u8>> {
    let decoded = percent_decode_str(raw_path).decode_utf8_lossy();
    let rel = decoded.trim_start_matches('/');
    let rel = if rel.is_empty() { "index.html" } else { rel };

    if rel.contains("..") || rel.contains('\\') {
        return Response::builder()
            .status(StatusCode::NOT_FOUND)
            .body(b"Not found".to_vec())
            .unwrap();
    }

    // 若本地开发目录下存在最新 dist/ 文件则优先使用，否则从单文件 EXE 内嵌资源直出
    if let Ok(exe_dir_dist) = std::env::current_dir().map(|d| d.join("dist").join(rel)) {
        if exe_dir_dist.is_file() {
            if let Ok(bytes) = fs::read(&exe_dir_dist) {
                return Response::builder()
                    .status(StatusCode::OK)
                    .header("Content-Type", mime_for_path(rel))
                    .body(bytes)
                    .unwrap();
            }
        }
    }

    if let Some(file) = EmbeddedDist::get(rel) {
        return Response::builder()
            .status(StatusCode::OK)
            .header("Content-Type", mime_for_path(rel))
            .body(file.data.into_owned())
            .unwrap();
    }

    Response::builder()
        .status(StatusCode::NOT_FOUND)
        .body(b"Not found".to_vec())
        .unwrap()
}

/// 处理所有发往 `wordapp` 协议的请求。
pub fn handle_wordapp_protocol(
    state: Arc<AppState>,
    request: Request<Vec<u8>>,
    responder: RequestAsyncResponder,
) {
    let path = request.uri().path().to_string();

    // 1. 独立打印预览页 `/print/<uuid>`
    if let Some(print_id) = path.strip_prefix("/print/") {
        let html_opt = state
            .print_pages
            .lock()
            .ok()
            .and_then(|g| g.get(print_id).cloned());
        let resp = match html_opt {
            Some(html) => Response::builder()
                .status(StatusCode::OK)
                .header("Content-Type", "text/html; charset=utf-8")
                .body(html.into_bytes())
                .unwrap(),
            None => Response::builder()
                .status(StatusCode::NOT_FOUND)
                .body(Vec::new())
                .unwrap(),
        };
        responder.respond(resp);
        return;
    }

    // 2. 桌面 RPC 通道 `/__ipc/<command>`
    if let Some(raw_cmd) = path.strip_prefix("/__ipc/") {
        let command = percent_decode_str(raw_cmd).decode_utf8_lossy().into_owned();
        let secret = request
            .headers()
            .get("x-word-secret")
            .and_then(|v| v.to_str().ok())
            .unwrap_or("");
        let window_id = request
            .headers()
            .get("x-word-window-id")
            .and_then(|v| v.to_str().ok())
            .and_then(|s| s.parse::<u32>().ok())
            .unwrap_or(0);

        if secret != state.ipc_secret || window_id == 0 {
            responder.respond(error_response(StatusCode::FORBIDDEN, "无效的窗口请求"));
            return;
        }

        let runtime = state.runtime.clone();
        runtime.spawn(async move {
            let resp = dispatch_ipc_command(&state, window_id, &command, request).await;
            responder.respond(resp);
        });
        return;
    }

    // 3. 常规前端静态资源
    responder.respond(serve_static_asset(&path));
}

fn is_valid_macro_name(name: &str) -> bool {
    let mut chars = name.chars();
    let Some(first) = chars.next() else {
        return false;
    };
    if !(first.is_alphabetic() || first == '_') {
        return false;
    }
    let rest_count = chars.clone().count();
    if rest_count > 79 {
        return false;
    }
    chars.all(|c| c.is_alphanumeric() || c == '_')
}

fn read_checked_bytes(filename: &Path, limit: usize) -> Result<Vec<u8>, String> {
    let meta = fs::metadata(filename)
        .map_err(|_| "文件超过可打开的大小或类型范围".to_string())?;
    if !meta.is_file() || (meta.len() as usize) > limit {
        return Err("文件超过可打开的大小或类型范围".to_string());
    }
    fs::read(filename).map_err(|e| format!("读取本地文件失败: {e}"))
}

async fn send_window_action(
    state: &AppState,
    window_id: u32,
    action: WindowAction,
) -> Result<Value, String> {
    let (tx, rx) = oneshot::channel();
    state
        .proxy
        .send_event(UserEvent::WindowCommand {
            window_id,
            action,
            reply: Some(tx),
        })
        .map_err(|_| "窗口事件队列已关闭".to_string())?;
    rx.await.map_err(|_| "窗口操作已取消".to_string())?
}

async fn run_print_to_pdf(
    state: &AppState,
    html: &str,
    css: &str,
    print_background: bool,
) -> Result<Vec<u8>, String> {
    let rendered = render_print_page_html(html, css)?;
    let print_id = Uuid::new_v4().to_string();
    if let Ok(mut pages) = state.print_pages.lock() {
        pages.insert(print_id.clone(), rendered);
    }
    let (tx, rx) = oneshot::channel();
    if state
        .proxy
        .send_event(UserEvent::PrintToPdf {
            print_id: print_id.clone(),
            print_background,
            reply: tx,
        })
        .is_err()
    {
        if let Ok(mut pages) = state.print_pages.lock() {
            pages.remove(&print_id);
        }
        return Err("无法启动 PDF 渲染引擎".to_string());
    }
    let res = rx.await.map_err(|_| "PDF 生成已取消".to_string())?;
    if let Ok(mut pages) = state.print_pages.lock() {
        pages.remove(&print_id);
    }
    res
}

async fn run_print_document(
    state: &AppState,
    html: &str,
    css: &str,
    options: PrintJobOptions,
) -> Result<bool, String> {
    let rendered = render_print_page_html(html, css)?;
    let print_id = Uuid::new_v4().to_string();
    if let Ok(mut pages) = state.print_pages.lock() {
        pages.insert(print_id.clone(), rendered);
    }
    let (tx, rx) = oneshot::channel();
    if state
        .proxy
        .send_event(UserEvent::PrintDocument {
            print_id: print_id.clone(),
            options,
            reply: tx,
        })
        .is_err()
    {
        if let Ok(mut pages) = state.print_pages.lock() {
            pages.remove(&print_id);
        }
        return Err("无法启动打印服务".to_string());
    }
    let res = rx.await.map_err(|_| "打印已取消".to_string())?;
    if let Ok(mut pages) = state.print_pages.lock() {
        pages.remove(&print_id);
    }
    res
}

async fn dispatch_ipc_command(
    state: &Arc<AppState>,
    window_id: u32,
    command: &str,
    request: Request<Vec<u8>>,
) -> Response<Vec<u8>> {
    // 先处理二进制请求体命令（`document:write`、`document:save-design`）
    match command {
        "document:write" => {
            let meta = decode_meta_header(&request);
            let filename = meta.get("path").and_then(Value::as_str).unwrap_or("");
            let bytes = request.into_body();
            return match state.write_document_file(window_id, filename, bytes).await {
                Ok(recent) => json_response(
                    StatusCode::OK,
                    &serde_json::to_value(recent).unwrap_or(Value::Array(vec![])),
                ),
                Err(e) => error_response(StatusCode::BAD_REQUEST, &e),
            };
        }
        "document:save-design" => {
            let meta = decode_meta_header(&request);
            let kind = meta.get("kind").and_then(Value::as_str).unwrap_or("");
            let title = meta.get("title").and_then(Value::as_str).unwrap_or("");
            let bytes = request.into_body();
            if bytes.is_empty() || bytes.len() > 24 * 1024 * 1024 {
                return json_response(StatusCode::OK, &Value::Bool(false));
            }
            let (dlg_title, filter_name, ext) = match kind {
                "theme" => ("保存当前主题", "Office 主题", "thmx"),
                "styleSet" => ("另存为新样式集", "Word 模板", "dotx"),
                _ => return json_response(StatusCode::OK, &Value::Bool(false)),
            };
            let hwnd = state.window_hwnd(window_id);
            let default_name = format!("{}.{ext}", valid_filename_stem(title));
            let picked = tokio::task::spawn_blocking(move || {
                pick_save_file(hwnd, dlg_title, None, &default_name, &[(filter_name, &[ext])])
            })
            .await
            .ok()
            .flatten();
            let Some(mut chosen) = picked else {
                return json_response(StatusCode::OK, &Value::Bool(false));
            };
            if document_extension(&chosen.to_string_lossy()) != ext {
                chosen = PathBuf::from(format!("{}.{ext}", chosen.display()));
            }
            return match tokio::task::spawn_blocking(move || atomic_write(&chosen, &bytes, None))
                .await
            {
                Ok(Ok(())) => json_response(StatusCode::OK, &Value::Bool(true)),
                Ok(Err(e)) => error_response(StatusCode::BAD_REQUEST, &e),
                Err(e) => error_response(StatusCode::INTERNAL_SERVER_ERROR, &e.to_string()),
            };
        }
        _ => {}
    }

    let args: Value = serde_json::from_slice(request.body()).unwrap_or_else(|_| json!({}));

    let result: Result<Response<Vec<u8>>, String> = async {
        match command {
            // ==================== 应用生命周期与偏好设置 ====================
            "app:initial" => {
                let (startup, pending_file, group_state) = {
                    let mut wins = state
                        .windows
                        .lock()
                        .map_err(|_| "窗口锁定失败".to_string())?;
                    let groups = state
                        .groups
                        .lock()
                        .map_err(|_| "文档组锁定失败".to_string())?;
                    let ctx = wins
                        .get_mut(&window_id)
                        .ok_or_else(|| "无效的窗口上下文".to_string())?;
                    let st = ctx.startup.take();
                    let pf = ctx.pending_file.clone();
                    let gs = ctx
                        .group_id
                        .as_ref()
                        .and_then(|gid| groups.get(gid))
                        .map(|g| g.state_json());
                    (st, pf, gs)
                };
                let public_settings = {
                    let s = state
                        .settings
                        .lock()
                        .map_err(|_| "设置锁定失败".to_string())?;
                    json!({
                        "recent": s.recent,
                        "preferences": s.preferences,
                        "macros": s.macros,
                        "trust": s.trust,
                        "systemTemplates": state.list_system_templates(),
                    })
                };
                let recovery = state.latest_recovery(None);
                let windows_list = state.window_list_json();
                let comparison = state.comparison_state_for(window_id);
                Ok(json_response(
                    StatusCode::OK,
                    &json!({
                        "settings": public_settings,
                        "recovery": recovery,
                        "startup": startup,
                        "file": pending_file,
                        "attached": group_state,
                        "windowId": window_id,
                        "windows": windows_list,
                        "comparison": comparison,
                    }),
                ))
            }

            "app:document-number" => {
                let num = state.document_number.fetch_add(1, Ordering::SeqCst) + 1;
                Ok(json_response(StatusCode::OK, &json!(num)))
            }

            "app:title-theme" => {
                let dark = args.get("dark").and_then(Value::as_bool) == Some(true);
                let _ = send_window_action(state, window_id, WindowAction::SetTitleTheme { dark }).await;
                Ok(json_response(StatusCode::OK, &Value::Bool(true)))
            }

            "app:preferences" => {
                if let Some(prefs) = args.get("preferences").and_then(Value::as_object) {
                    {
                        let mut s = state
                            .settings
                            .lock()
                            .map_err(|_| "设置锁定失败".to_string())?;
                        for (k, v) in prefs {
                            s.preferences.insert(k.clone(), v.clone());
                        }
                    }
                    state.persist_settings().await?;
                }
                Ok(json_response(StatusCode::OK, &Value::Null))
            }

            "app:export-ui-preferences" => {
                let val = args
                    .get("value")
                    .and_then(Value::as_str)
                    .ok_or_else(|| "功能区配置超出导出范围。".to_string())?;
                if val.is_empty() || val.len() > 65536 {
                    return Err("功能区配置超出导出范围。".to_string());
                }
                let hwnd = state.window_hwnd(window_id);
                let default_name = format!("{PRODUCT_NAME} 功能区.json");
                let filter_label = format!("{PRODUCT_NAME} 界面设置");
                let picked = tokio::task::spawn_blocking(move || {
                    pick_save_file(
                        hwnd,
                        "导出功能区配置",
                        None,
                        &default_name,
                        &[(&filter_label, &["json"])],
                    )
                })
                .await
                .map_err(|e| e.to_string())?;
                let Some(mut chosen) = picked else {
                    return Ok(json_response(StatusCode::OK, &Value::Bool(false)));
                };
                if document_extension(&chosen.to_string_lossy()) != "json" {
                    chosen = PathBuf::from(format!("{}.json", chosen.display()));
                }
                let data = val.as_bytes().to_vec();
                tokio::task::spawn_blocking(move || atomic_write(&chosen, &data, None))
                    .await
                    .map_err(|e| e.to_string())??;
                Ok(json_response(StatusCode::OK, &Value::Bool(true)))
            }

            "app:choose-folder" => {
                let default_dir = args
                    .get("directory")
                    .and_then(Value::as_str)
                    .filter(|p| Path::new(p).is_absolute())
                    .map(PathBuf::from);
                let hwnd = state.window_hwnd(window_id);
                let chosen = tokio::task::spawn_blocking(move || {
                    pick_folder(hwnd, "选择文件夹", default_dir.as_deref())
                })
                .await
                .map_err(|e| e.to_string())?;
                let val = chosen
                    .map(|p| Value::String(p.to_string_lossy().to_string()))
                    .unwrap_or(Value::Null);
                Ok(json_response(StatusCode::OK, &val))
            }

            // ==================== 信任中心、字体与宏 ====================
            "app:trust-settings" => Ok(json_response(StatusCode::OK, &state.trust_snapshot())),

            "app:trust-update" => {
                let change = args.get("change").cloned().unwrap_or(Value::Null);
                let snapshot = state.update_trust_settings(&change).await?;
                Ok(json_response(StatusCode::OK, &snapshot))
            }

            "document:trust-editing" => {
                let allowed = state.enable_trust_editing(window_id).await?;
                Ok(json_response(StatusCode::OK, &Value::Bool(allowed)))
            }

            "app:fonts" => {
                let fonts = tokio::task::spawn_blocking(installed_fonts)
                    .await
                    .unwrap_or_default();
                Ok(json_response(StatusCode::OK, &json!(fonts)))
            }

            "app:store-macro" => {
                let macro_val = args
                    .get("macro")
                    .cloned()
                    .ok_or_else(|| "宏的名称或录制内容无效".to_string())?;
                let id = macro_val
                    .get("id")
                    .and_then(Value::as_str)
                    .unwrap_or("")
                    .to_string();
                let name = macro_val
                    .get("name")
                    .and_then(Value::as_str)
                    .unwrap_or("")
                    .to_string();
                let has_ops = macro_val
                    .get("operations")
                    .and_then(Value::as_array)
                    .is_some();
                if id.is_empty() || !is_valid_macro_name(&name) || !has_ops {
                    return Err("宏的名称或录制内容无效".to_string());
                }
                let encoded =
                    serde_json::to_vec(&macro_val).map_err(|_| "宏序列化失败".to_string())?;
                if encoded.len() > 17 * 1024 * 1024 {
                    return Err("宏的录制内容过大".to_string());
                }
                let shortcut = macro_val
                    .get("shortcut")
                    .and_then(Value::as_str)
                    .unwrap_or("")
                    .to_string();

                let macros_list = {
                    let mut s = state
                        .settings
                        .lock()
                        .map_err(|_| "设置锁定失败".to_string())?;
                    let name_lower = name.to_lowercase();
                    if s.macros.iter().any(|item| {
                        item.get("id").and_then(Value::as_str) != Some(id.as_str())
                            && item
                                .get("name")
                                .and_then(Value::as_str)
                                .map(|n| n.to_lowercase() == name_lower)
                                .unwrap_or(false)
                    }) {
                        return Err("已有同名宏".to_string());
                    }
                    if !shortcut.is_empty()
                        && s.macros.iter().any(|item| {
                            item.get("id").and_then(Value::as_str) != Some(id.as_str())
                                && item.get("shortcut").and_then(Value::as_str)
                                    == Some(shortcut.as_str())
                        })
                    {
                        return Err("快捷键已被其他宏使用".to_string());
                    }

                    if let Some(pos) = s
                        .macros
                        .iter()
                        .position(|item| item.get("id").and_then(Value::as_str) == Some(&id))
                    {
                        s.macros[pos] = macro_val;
                    } else {
                        s.macros.push(macro_val);
                    }
                    s.macros.clone()
                };

                state.persist_settings().await?;
                let list_val = Value::Array(macros_list);
                state.broadcast("app:macro-list", &list_val);
                Ok(json_response(StatusCode::OK, &list_val))
            }

            "app:remove-macro" => {
                let id = args.get("id").and_then(Value::as_str).unwrap_or("");
                let macros_list = {
                    let mut s = state
                        .settings
                        .lock()
                        .map_err(|_| "设置锁定失败".to_string())?;
                    s.macros
                        .retain(|item| item.get("id").and_then(Value::as_str) != Some(id));
                    s.macros.clone()
                };
                state.persist_settings().await?;
                let list_val = Value::Array(macros_list);
                state.broadcast("app:macro-list", &list_val);
                Ok(json_response(StatusCode::OK, &list_val))
            }

            // ==================== 多窗口控制、并排同步比较与标题栏动作 ====================
            "app:dirty" => {
                let dirty = args.get("dirty").and_then(Value::as_bool) == Some(true);
                if let (Ok(wins), Ok(mut groups)) = (state.windows.lock(), state.groups.lock()) {
                    if let Some(gid) = wins.get(&window_id).and_then(|w| w.group_id.as_ref()) {
                        if let Some(g) = groups.get_mut(gid) {
                            if let Some(obj) = g.document.as_object_mut() {
                                obj.insert("dirty".to_string(), Value::Bool(dirty));
                            }
                        }
                    }
                }
                Ok(json_response(StatusCode::OK, &Value::Null))
            }

            "app:close-reply" => {
                let allow = args.get("allow").and_then(Value::as_bool) == Some(true);
                if let Ok(mut wins) = state.windows.lock() {
                    if let Some(ctx) = wins.get_mut(&window_id) {
                        ctx.closing = false;
                        if allow {
                            ctx.allow_close = true;
                        }
                    }
                }
                if allow {
                    let _ = send_window_action(
                        state,
                        window_id,
                        WindowAction::CloseWindow { force: true },
                    )
                    .await;
                }
                Ok(json_response(StatusCode::OK, &Value::Null))
            }

            "app:close-document-window" => {
                let res =
                    send_window_action(state, window_id, WindowAction::CloseIfMultiWindow).await?;
                Ok(json_response(StatusCode::OK, &res))
            }

            "app:window-activate" => {
                let target_id = args.get("id").and_then(Value::as_u64).unwrap_or(0) as u32;
                let _ = send_window_action(
                    state,
                    window_id,
                    WindowAction::ActivateTarget { target_id },
                )
                .await;
                Ok(json_response(StatusCode::OK, &Value::Null))
            }

            "app:window-arrange" => {
                let res =
                    send_window_action(state, window_id, WindowAction::ArrangeWindows).await?;
                Ok(json_response(StatusCode::OK, &res))
            }

            "app:window-compare" => {
                let target_id = args.get("id").and_then(Value::as_u64).unwrap_or(0) as u32;
                let res = send_window_action(
                    state,
                    window_id,
                    WindowAction::CompareWith { target_id },
                )
                .await?;
                Ok(json_response(StatusCode::OK, &res))
            }

            "app:window-compare-reset" => {
                let _ =
                    send_window_action(state, window_id, WindowAction::ResetComparison).await;
                Ok(json_response(StatusCode::OK, &Value::Null))
            }

            "app:window-sync-scroll" => {
                let _ =
                    send_window_action(state, window_id, WindowAction::ToggleSyncScroll).await;
                Ok(json_response(StatusCode::OK, &Value::Null))
            }

            "app:window-scroll" => {
                if let Some(pos) = args.get("position").and_then(Value::as_f64) {
                    if pos.is_finite() {
                        let _ = send_window_action(
                            state,
                            window_id,
                            WindowAction::RelayScroll { position: pos },
                        )
                        .await;
                    }
                }
                Ok(json_response(StatusCode::OK, &Value::Null))
            }

            "window:minimize" => {
                let _ = send_window_action(state, window_id, WindowAction::Minimize).await;
                Ok(json_response(StatusCode::OK, &Value::Bool(true)))
            }
            "window:toggle-maximize" => {
                let _ = send_window_action(state, window_id, WindowAction::ToggleMaximize).await;
                Ok(json_response(StatusCode::OK, &Value::Bool(true)))
            }
            "window:close-button" => {
                let _ = send_window_action(
                    state,
                    window_id,
                    WindowAction::CloseWindow { force: false },
                )
                .await;
                Ok(json_response(StatusCode::OK, &Value::Bool(true)))
            }
            "window:drag" => {
                let _ = send_window_action(state, window_id, WindowAction::DragWindow).await;
                Ok(json_response(StatusCode::OK, &Value::Bool(true)))
            }
            "window:drag-resize" => {
                let direction = args
                    .get("direction")
                    .and_then(Value::as_str)
                    .unwrap_or("")
                    .to_string();
                let _ = send_window_action(
                    state,
                    window_id,
                    WindowAction::DragResize { direction },
                )
                .await;
                Ok(json_response(StatusCode::OK, &Value::Bool(true)))
            }

            // ==================== 文档组同步与多视图窗口 ====================
            "document:attach" => {
                let doc = args.get("document").cloned().unwrap_or(Value::Null);
                let group_state = state.attach_document(window_id, doc)?;
                Ok(json_response(StatusCode::OK, &group_state))
            }

            "document:detach" => {
                state.detach_document(window_id);
                Ok(json_response(StatusCode::OK, &Value::Null))
            }

            "document:publish" => {
                let update = args.get("update").cloned().unwrap_or(Value::Null);
                let res = state.publish_document(window_id, &update)?;
                Ok(json_response(StatusCode::OK, &res))
            }

            "document:new-window" => {
                let doc = args.get("document").cloned().unwrap_or(Value::Null);
                let opts = args.get("options").cloned().unwrap_or_else(|| json!({}));
                let mut startup = json!({
                    "kind": "document",
                    "showPrint": opts.get("showPrint").and_then(Value::as_bool) == Some(true),
                });
                if let Some(pane) = opts.get("pane").and_then(Value::as_str) {
                    startup["pane"] = Value::String(pane.to_string());
                }
                let (tx, rx) = oneshot::channel();
                state
                    .proxy
                    .send_event(UserEvent::CreateNewWindow {
                        startup: Some(startup),
                        pending_file: None,
                        attach_document: Some(doc),
                        duplicate_from_window: None,
                        reply: Some(tx),
                    })
                    .map_err(|_| "无法创建新窗口".to_string())?;
                let new_id = rx.await.map_err(|_| "创建窗口已取消".to_string())??;
                Ok(json_response(StatusCode::OK, &json!(new_id)))
            }

            "document:duplicate-view" => {
                let has_group = state
                    .windows
                    .lock()
                    .ok()
                    .and_then(|w| w.get(&window_id).and_then(|c| c.group_id.clone()))
                    .is_some();
                if !has_group {
                    return Ok(json_response(StatusCode::OK, &Value::Bool(false)));
                }
                let (tx, rx) = oneshot::channel();
                state
                    .proxy
                    .send_event(UserEvent::CreateNewWindow {
                        startup: Some(json!({ "kind": "view" })),
                        pending_file: None,
                        attach_document: None,
                        duplicate_from_window: Some(window_id),
                        reply: Some(tx),
                    })
                    .map_err(|_| "无法新建视图窗口".to_string())?;
                let _ = rx.await.map_err(|_| "创建视图窗口已取消".to_string())??;
                Ok(json_response(StatusCode::OK, &Value::Bool(true)))
            }

            "document:focus-open" => {
                let filename = args.get("filename").and_then(Value::as_str).unwrap_or("");
                if !valid_document_path(filename) || !state.is_file_allowed(filename) {
                    return Ok(json_response(StatusCode::OK, &Value::Bool(false)));
                }
                if let Some(target_id) = state.find_file_window(filename) {
                    let _ = state
                        .proxy
                        .send_event(UserEvent::FocusFileWindow { target_id });
                    Ok(json_response(StatusCode::OK, &Value::Bool(true)))
                } else {
                    Ok(json_response(StatusCode::OK, &Value::Bool(false)))
                }
            }

            // ==================== 自动恢复草稿 ====================
            "document:recover" => {
                let gid = state
                    .windows
                    .lock()
                    .ok()
                    .and_then(|w| w.get(&window_id).and_then(|c| c.group_id.clone()));
                if let Some(id) = gid {
                    let draft = args.get("document");
                    state.write_recovery(&id, draft).await?;
                }
                Ok(json_response(StatusCode::OK, &Value::Null))
            }

            "document:keep-draft" => {
                let draft = args.get("document");
                let id = Uuid::new_v4().to_string();
                state.write_recovery(&id, draft).await?;
                Ok(json_response(StatusCode::OK, &Value::Null))
            }

            "document:latest-draft" => {
                let gid = state
                    .windows
                    .lock()
                    .ok()
                    .and_then(|w| w.get(&window_id).and_then(|c| c.group_id.clone()));
                let rec = state.latest_recovery(gid.as_deref());
                Ok(json_response(
                    StatusCode::OK,
                    &rec.unwrap_or(Value::Null),
                ))
            }

            "document:resolved-draft" => {
                let id = args.get("id").and_then(Value::as_str).unwrap_or("");
                if id == "legacy" {
                    let _ = fs::remove_file(state.data_file("recovery.json"));
                } else if id.len() == 36 && id.chars().all(|c| c.is_ascii_hexdigit() || c == '-') {
                    state.write_recovery(id, None).await?;
                }
                Ok(json_response(StatusCode::OK, &Value::Null))
            }

            // ==================== 文档打开、拖放、保存与文件管理 ====================
            "document:open" | "document:comparison-file" | "template:pick-source" => {
                let title = if command == "template:pick-source" {
                    "选择用于模版训练的历史 Word 文档"
                } else if command == "document:comparison-file" {
                    if args.get("role").and_then(Value::as_str) == Some("original") {
                        "打开原文档"
                    } else {
                        "打开修订的文档"
                    }
                } else {
                    "打开"
                };
                let default_dir = args
                    .get("directory")
                    .and_then(Value::as_str)
                    .filter(|p| Path::new(p).is_absolute())
                    .map(PathBuf::from);
                let hwnd = state.window_hwnd(window_id);
                let picked = tokio::task::spawn_blocking(move || {
                    pick_open_file(
                        hwnd,
                        title,
                        default_dir.as_deref(),
                        &[
                            ("所有文档", OPEN_EXTENSIONS),
                            ("Word 文档", &["docx"]),
                            ("Word 启用宏的文档", &["docm"]),
                            ("Word 97–2003 文档", &["doc"]),
                            ("RTF 格式", &["rtf"]),
                            ("OpenDocument 文本", &["odt"]),
                            ("纯文本", &["txt"]),
                            ("PDF 文档", &["pdf"]),
                        ],
                    )
                })
                .await
                .map_err(|e| e.to_string())?;
                let Some(chosen) = picked else {
                    return Ok(empty_204());
                };
                let doc = state.read_document(&chosen.to_string_lossy()).await?;
                Ok(opened_doc_response(Some(doc)))
            }

            "document:recent" => {
                let filename = args.get("path").and_then(Value::as_str).unwrap_or("");
                let in_recent = state
                    .settings
                    .lock()
                    .map(|s| s.recent.iter().any(|item| item.path == filename))
                    .unwrap_or(false);
                if !in_recent {
                    return Err("文件不在最近列表中".to_string());
                }
                let doc = state.read_document(filename).await?;
                Ok(opened_doc_response(Some(doc)))
            }

            "document:startup" => {
                let filename = state
                    .windows
                    .lock()
                    .ok()
                    .and_then(|mut w| w.get_mut(&window_id).and_then(|c| c.pending_file.take()));
                let Some(f) = filename else {
                    return Ok(empty_204());
                };
                let doc = state.read_document(&f).await?;
                Ok(opened_doc_response(Some(doc)))
            }

            "document:drop" => {
                let direct_path = args
                    .get("path")
                    .and_then(Value::as_str)
                    .unwrap_or("")
                    .trim()
                    .to_string();
                let drop_name = args
                    .get("name")
                    .and_then(Value::as_str)
                    .unwrap_or("")
                    .trim()
                    .to_string();

                let resolved_path = if !direct_path.is_empty() && Path::new(&direct_path).is_absolute()
                {
                    Some(direct_path)
                } else {
                    let mut wins = state
                        .windows
                        .lock()
                        .map_err(|_| "窗口锁定失败".to_string())?;
                    wins.get_mut(&window_id).and_then(|ctx| {
                        let matched = ctx
                            .dropped_paths
                            .iter()
                            .find(|p| {
                                if drop_name.is_empty() {
                                    valid_document_path(&p.to_string_lossy())
                                } else {
                                    p.file_name()
                                        .map(|n| {
                                            n.to_string_lossy().eq_ignore_ascii_case(&drop_name)
                                        })
                                        .unwrap_or(false)
                                }
                            })
                            .or_else(|| {
                                ctx.dropped_paths
                                    .iter()
                                    .find(|p| valid_document_path(&p.to_string_lossy()))
                            })
                            .map(|p| p.to_string_lossy().to_string());
                        ctx.dropped_paths.clear();
                        matched
                    })
                };

                let Some(target) = resolved_path else {
                    return Err("请选择 Word、RTF、ODT、PDF 或 TXT 文档。".to_string());
                };
                let doc = state.read_document(&target).await?;
                Ok(opened_doc_response(Some(doc)))
            }

            "document:remember" => {
                let path = args.get("path").and_then(Value::as_str).unwrap_or("");
                let recent = state.remember_recent(path).await?;
                Ok(json_response(StatusCode::OK, &json!(recent)))
            }

            "document:pin" => {
                let path = args.get("path").and_then(Value::as_str).unwrap_or("");
                let (mut changed, recent) = {
                    let mut s = state
                        .settings
                        .lock()
                        .map_err(|_| "设置锁定失败".to_string())?;
                    let mut c = false;
                    if let Some(item) = s.recent.iter_mut().find(|e| e.path == path) {
                        item.pinned = !item.pinned;
                        c = true;
                    }
                    (c, s.recent.clone())
                };
                if changed {
                    state.persist_settings().await?;
                    state.broadcast("app:recent-list", &json!(recent));
                    let _ = &mut changed;
                }
                Ok(json_response(StatusCode::OK, &json!(recent)))
            }

            "document:save-path" => {
                let title = args.get("title").and_then(Value::as_str).unwrap_or("文档");
                let format = args
                    .get("format")
                    .and_then(Value::as_str)
                    .unwrap_or("docx")
                    .to_ascii_lowercase();
                let default_dir = args
                    .get("directory")
                    .and_then(Value::as_str)
                    .filter(|p| Path::new(p).is_absolute())
                    .map(PathBuf::from);

                let all_filters: &[(&str, &[&str])] = &[
                    ("Word 文档", &["docx"]),
                    ("Word 启用宏的文档", &["docm"]),
                    ("Word 97–2003 文档", &["doc"]),
                    ("RTF 格式", &["rtf"]),
                    ("OpenDocument 文本", &["odt"]),
                    ("纯文本", &["txt"]),
                ];
                let xps_filters: &[(&str, &[&str])] = &[("XPS 文档", &["xps"])];

                let is_xps = format == "xps";
                let preferred_ext = if is_xps {
                    "xps"
                } else if SAVE_EXTENSIONS.contains(&format.as_str()) {
                    format.as_str()
                } else {
                    "docx"
                }
                .to_string();

                let safe_name = format!("{}.{preferred_ext}", valid_filename_stem(title));
                let hwnd = state.window_hwnd(window_id);
                let mut ordered_filters: Vec<(&'static str, &'static [&'static str])> = Vec::new();
                if is_xps {
                    ordered_filters.extend_from_slice(xps_filters);
                } else {
                    for f in all_filters {
                        if f.1.contains(&preferred_ext.as_str()) {
                            ordered_filters.insert(0, *f);
                        } else {
                            ordered_filters.push(*f);
                        }
                    }
                }

                let dlg_title = if is_xps { "发布为 XPS" } else { "另存为" };
                let picked = tokio::task::spawn_blocking(move || {
                    pick_save_file(
                        hwnd,
                        dlg_title,
                        default_dir.as_deref(),
                        &safe_name,
                        &ordered_filters,
                    )
                })
                .await
                .map_err(|e| e.to_string())?;
                let Some(chosen_path) = picked else {
                    return Ok(json_response(StatusCode::OK, &Value::Null));
                };

                let chosen_str = chosen_path.to_string_lossy().to_string();
                let chosen_ext = document_extension(&chosen_str);
                let supported = if is_xps {
                    chosen_ext == "xps"
                } else {
                    SAVE_EXTENSIONS.contains(&chosen_ext.as_str())
                };
                let final_path = if supported {
                    chosen_str
                } else {
                    format!("{chosen_str}.{preferred_ext}")
                };

                {
                    let s = state
                        .settings
                        .lock()
                        .map_err(|_| "设置锁定失败".to_string())?;
                    assert_word_trust_save(&s.trust, &final_path)?;
                }
                state.allow_file(&final_path);
                let name = Path::new(&final_path)
                    .file_name()
                    .map(|n| n.to_string_lossy().to_string())
                    .unwrap_or_else(|| final_path.clone());
                Ok(json_response(
                    StatusCode::OK,
                    &json!({ "path": final_path, "name": name }),
                ))
            }

            "document:open-in-word" => {
                let doc = {
                    let wins = state.windows.lock().map_err(|_| "锁定失败".to_string())?;
                    let groups = state.groups.lock().map_err(|_| "锁定失败".to_string())?;
                    wins.get(&window_id)
                        .and_then(|w| w.group_id.as_ref())
                        .and_then(|gid| groups.get(gid))
                        .map(|g| g.document.clone())
                };
                let Some(doc) = doc else {
                    return Err("请先保存当前 Word 文档".to_string());
                };
                let filename = doc
                    .get("path")
                    .and_then(Value::as_str)
                    .or_else(|| doc.get("source").and_then(Value::as_str))
                    .unwrap_or("")
                    .to_string();
                let ext = document_extension(&filename);
                let dirty = doc.get("dirty").and_then(Value::as_bool) == Some(true);
                if !valid_document_path(&filename)
                    || !matches!(ext.as_str(), "docx" | "docm")
                    || !state.is_file_allowed(&filename)
                    || dirty
                {
                    return Err("请先保存当前 Word 文档".to_string());
                }
                tokio::task::spawn_blocking(move || open_installed_word(Path::new(&filename)))
                    .await
                    .map_err(|e| e.to_string())??;
                Ok(json_response(StatusCode::OK, &Value::Bool(true)))
            }

            "document:rename" => {
                let title = args.get("title").and_then(Value::as_str).unwrap_or("");
                let filename = {
                    let wins = state.windows.lock().map_err(|_| "锁定失败".to_string())?;
                    let groups = state.groups.lock().map_err(|_| "锁定失败".to_string())?;
                    wins.get(&window_id)
                        .and_then(|w| w.group_id.as_ref())
                        .and_then(|gid| groups.get(gid))
                        .and_then(|g| g.document.get("path"))
                        .and_then(Value::as_str)
                        .map(String::from)
                };
                let Some(filename) = filename else {
                    return Ok(json_response(StatusCode::OK, &Value::Null));
                };
                if !state.is_file_allowed(&filename) {
                    return Ok(json_response(StatusCode::OK, &Value::Null));
                }

                let src_path = PathBuf::from(&filename);
                let ext_with_dot = src_path
                    .extension()
                    .map(|e| format!(".{}", e.to_string_lossy()))
                    .unwrap_or_default();
                let new_name = format!("{}{ext_with_dot}", valid_filename_stem(title));
                let dest_path = src_path
                    .parent()
                    .unwrap_or_else(|| Path::new(""))
                    .join(&new_name);
                let dest_str = dest_path.to_string_lossy().to_string();
                if dest_str == filename {
                    return Ok(json_response(
                        StatusCode::OK,
                        &json!({ "path": filename, "name": new_name }),
                    ));
                }

                let _write_guard = state.file_write_lock.lock().await;
                let same_key = file_key(&filename) == file_key(&dest_str);
                let src_clone = src_path.clone();
                let dst_clone = dest_path.clone();
                tokio::task::spawn_blocking(move || -> Result<(), String> {
                    if same_key {
                        fs::rename(&src_clone, &dst_clone)
                            .map_err(|e| format!("重命名文件失败: {e}"))?;
                    } else {
                        if dst_clone.exists() {
                            return Err("文件夹中已存在同名文件".to_string());
                        }
                        fs::copy(&src_clone, &dst_clone)
                            .map_err(|e| format!("复制文件失败: {e}"))?;
                        if let Err(e) = fs::remove_file(&src_clone) {
                            let _ = fs::remove_file(&dst_clone);
                            return Err(format!("移除旧文件失败: {e}"));
                        }
                    }
                    Ok(())
                })
                .await
                .map_err(|e| e.to_string())??;
                drop(_write_guard);

                state.remove_allowed_file(&filename);
                state.allow_file(&dest_str);
                {
                    let mut s = state
                        .settings
                        .lock()
                        .map_err(|_| "设置锁定失败".to_string())?;
                    if let Some(rel) = s
                        .recent
                        .iter_mut()
                        .find(|item| file_key(&item.path) == file_key(&filename))
                    {
                        rel.path = dest_str.clone();
                        rel.name = new_name.clone();
                    }
                }
                let _ = state.remember_recent(&dest_str).await;
                Ok(json_response(
                    StatusCode::OK,
                    &json!({ "path": dest_str, "name": new_name }),
                ))
            }

            "document:show-location" => {
                let filename = {
                    let wins = state.windows.lock().map_err(|_| "锁定失败".to_string())?;
                    let groups = state.groups.lock().map_err(|_| "锁定失败".to_string())?;
                    wins.get(&window_id)
                        .and_then(|w| w.group_id.as_ref())
                        .and_then(|gid| groups.get(gid))
                        .and_then(|g| g.document.get("path"))
                        .and_then(Value::as_str)
                        .map(String::from)
                };
                let Some(filename) = filename else {
                    return Ok(json_response(StatusCode::OK, &Value::Bool(false)));
                };
                if !state.is_file_allowed(&filename) || !Path::new(&filename).exists() {
                    return Ok(json_response(StatusCode::OK, &Value::Bool(false)));
                }
                tokio::task::spawn_blocking(move || show_item_in_folder(Path::new(&filename)))
                    .await
                    .map_err(|e| e.to_string())??;
                Ok(json_response(StatusCode::OK, &Value::Bool(true)))
            }

            "document:pick-theme" => {
                let hwnd = state.window_hwnd(window_id);
                let picked = tokio::task::spawn_blocking(move || {
                    pick_open_file(hwnd, "浏览主题", None, &[("Office 主题", &["thmx"])])
                })
                .await
                .map_err(|e| e.to_string())?;
                let Some(chosen) = picked else {
                    return Ok(empty_204());
                };
                let bytes = tokio::task::spawn_blocking(move || {
                    read_checked_bytes(&chosen, 24 * 1024 * 1024)
                        .map_err(|_| "主题文件超出可读取的大小。".to_string())
                })
                .await
                .map_err(|e| e.to_string())??;
                Ok(binary_response(bytes, None))
            }

            "document:confirm" => {
                let doc_title = args.get("title").and_then(Value::as_str).unwrap_or("文档").to_string();
                let hwnd = state.window_hwnd(window_id);
                let choice =
                    tokio::task::spawn_blocking(move || confirm_unsaved_changes(hwnd, &doc_title))
                        .await
                        .map_err(|e| e.to_string())?;
                Ok(json_response(StatusCode::OK, &Value::String(choice.to_string())))
            }

            // ==================== OLE 工作表、媒体、3D 模型、截图、数据源与同义词 ====================
            "ole:pick-worksheet" => {
                let hwnd = state.window_hwnd(window_id);
                let state_clone = Arc::clone(state);
                let picked = tokio::task::spawn_blocking(move || {
                    state_clone.ole_sessions.pick_worksheet(hwnd)
                })
                .await
                .map_err(|e| e.to_string())??;
                let Some(ws) = picked else {
                    return Ok(empty_204());
                };
                Ok(binary_response(ws.bytes, Some(&json!({ "zone": ws.zone }))))
            }

            "ole:begin" => {
                let object_id = args
                    .get("id")
                    .and_then(Value::as_str)
                    .unwrap_or("")
                    .to_string();
                let (gid, doc) = {
                    let wins = state.windows.lock().map_err(|_| "锁定失败".to_string())?;
                    let groups = state.groups.lock().map_err(|_| "锁定失败".to_string())?;
                    let gid = wins
                        .get(&window_id)
                        .and_then(|w| w.group_id.clone())
                        .ok_or_else(|| "请先结束当前的嵌入对象编辑".to_string())?;
                    let doc = groups
                        .get(&gid)
                        .map(|g| g.document.clone())
                        .ok_or_else(|| "请先结束当前的嵌入对象编辑".to_string())?;
                    (gid, doc)
                };
                let src_path = doc
                    .get("path")
                    .and_then(Value::as_str)
                    .or_else(|| doc.get("source").and_then(Value::as_str))
                    .filter(|p| valid_document_path(p) && state.is_file_allowed(p))
                    .map(PathBuf::from);

                let state_clone = Arc::clone(state);
                let token = tokio::task::spawn_blocking(move || {
                    state_clone.ole_sessions.begin(
                        window_id,
                        &gid,
                        &doc,
                        &object_id,
                        src_path.as_deref(),
                    )
                })
                .await
                .map_err(|e| e.to_string())??;
                Ok(json_response(StatusCode::OK, &Value::String(token)))
            }

            "ole:finish" => {
                let token = args
                    .get("token")
                    .and_then(Value::as_str)
                    .unwrap_or("")
                    .to_string();
                let (gid, doc) = {
                    let wins = state.windows.lock().map_err(|_| "锁定失败".to_string())?;
                    let groups = state.groups.lock().map_err(|_| "锁定失败".to_string())?;
                    let gid = wins
                        .get(&window_id)
                        .and_then(|w| w.group_id.clone())
                        .ok_or_else(|| "嵌入编辑会话已结束".to_string())?;
                    let doc = groups
                        .get(&gid)
                        .map(|g| g.document.clone())
                        .ok_or_else(|| "嵌入编辑会话已结束".to_string())?;
                    (gid, doc)
                };
                let state_clone = Arc::clone(state);
                let saved = tokio::task::spawn_blocking(move || {
                    state_clone
                        .ole_sessions
                        .finish(window_id, &token, &gid, &doc)
                })
                .await
                .map_err(|e| e.to_string())??;
                match saved {
                    Some(bytes) => Ok(binary_response(bytes, None)),
                    None => Ok(empty_204()),
                }
            }

            "ole:cancel" => {
                if let Some(token) = args.get("token").and_then(Value::as_str) {
                    state.ole_sessions.clear(window_id, Some(token));
                }
                Ok(json_response(StatusCode::OK, &Value::Bool(true)))
            }

            "document:image" => {
                let hwnd = state.window_hwnd(window_id);
                let picked = tokio::task::spawn_blocking(move || {
                    pick_open_file(
                        hwnd,
                        "插入图片",
                        None,
                        &[("图片", &["png", "jpg", "jpeg", "gif", "bmp", "webp", "svg"])],
                    )
                })
                .await
                .map_err(|e| e.to_string())?;
                let Some(chosen) = picked else {
                    return Ok(empty_204());
                };
                let name = chosen
                    .file_name()
                    .map(|n| n.to_string_lossy().to_string())
                    .unwrap_or_default();
                let bytes = tokio::task::spawn_blocking(move || {
                    read_checked_bytes(&chosen, 15 * 1024 * 1024)
                })
                .await
                .map_err(|e| e.to_string())??;
                Ok(binary_response(bytes, Some(&json!({ "name": name }))))
            }

            "document:model-3d" => {
                let hwnd = state.window_hwnd(window_id);
                let picked = tokio::task::spawn_blocking(move || {
                    pick_open_file(
                        hwnd,
                        "插入 3D 模型",
                        None,
                        &[
                            ("所有的 3D 模型", &["obj", "3mf", "ply", "stl", "glb"]),
                            ("OBJ 3D 模型", &["obj"]),
                            ("3MF 3D 模型", &["3mf"]),
                            ("PLY 3D 模型", &["ply"]),
                            ("STL 3D 模型", &["stl"]),
                            ("GLB 3D 模型", &["glb"]),
                        ],
                    )
                })
                .await
                .map_err(|e| e.to_string())?;
                let Some(chosen) = picked else {
                    return Ok(empty_204());
                };
                let fmt = document_extension(&chosen.to_string_lossy());
                if !matches!(fmt.as_str(), "obj" | "3mf" | "ply" | "stl" | "glb") {
                    return Err("请选择 OBJ、3MF、PLY、STL 或 GLB 模型。".to_string());
                }
                let name = chosen
                    .file_name()
                    .map(|n| n.to_string_lossy().to_string())
                    .unwrap_or_default();
                let bytes = tokio::task::spawn_blocking(move || {
                    read_checked_bytes(&chosen, 24 * 1024 * 1024)
                })
                .await
                .map_err(|e| e.to_string())??;
                Ok(binary_response(
                    bytes,
                    Some(&json!({ "name": name, "format": fmt })),
                ))
            }

            "document:screenshot-sources" => {
                let exclude = state.all_window_hwnds();
                let items = tokio::task::spawn_blocking(move || screenshot_sources(&exclude))
                    .await
                    .map_err(|e| e.to_string())?;
                if let Ok(mut wins) = state.windows.lock() {
                    if let Some(ctx) = wins.get_mut(&window_id) {
                        ctx.screenshot_sources = items.iter().map(|i| i.id.clone()).collect();
                    }
                }
                Ok(json_response(StatusCode::OK, &json!(items)))
            }

            "document:screenshot" => {
                let id = args
                    .get("id")
                    .and_then(Value::as_str)
                    .unwrap_or("")
                    .to_string();
                let allowed = state
                    .windows
                    .lock()
                    .ok()
                    .and_then(|w| w.get(&window_id).map(|c| c.screenshot_sources.contains(&id)))
                    .unwrap_or(false);
                if !allowed {
                    return Err("请从可用的视窗中选择截图".to_string());
                }
                let shot = tokio::task::spawn_blocking(move || capture_source_by_id(&id))
                    .await
                    .map_err(|e| e.to_string())??;
                Ok(binary_response(
                    shot.bytes,
                    Some(&json!({ "name": shot.name })),
                ))
            }

            "document:csv" => {
                let hwnd = state.window_hwnd(window_id);
                let picked = tokio::task::spawn_blocking(move || {
                    pick_open_file(
                        hwnd,
                        "选取数据源",
                        None,
                        &[
                            ("所有数据源", &["xlsx", "csv", "tsv"]),
                            ("Excel 工作簿", &["xlsx"]),
                            ("文本数据", &["csv", "tsv"]),
                        ],
                    )
                })
                .await
                .map_err(|e| e.to_string())?;
                let Some(chosen) = picked else {
                    return Ok(empty_204());
                };
                let kind = document_extension(&chosen.to_string_lossy());
                if !matches!(kind.as_str(), "xlsx" | "csv" | "tsv") {
                    return Err("请选择 Excel 工作簿或文本数据文件。".to_string());
                }
                let bytes =
                    tokio::task::spawn_blocking(move || read_checked_bytes(&chosen, 5 * 1024 * 1024))
                        .await
                        .map_err(|e| e.to_string())??;
                Ok(binary_response(bytes, Some(&json!({ "kind": kind }))))
            }

            "document:thesaurus" => {
                let text = args
                    .get("text")
                    .and_then(Value::as_str)
                    .unwrap_or("")
                    .to_string();
                let lang = args
                    .get("language")
                    .and_then(Value::as_str)
                    .unwrap_or("zh-cn")
                    .to_string();
                let res = tokio::task::spawn_blocking(move || read_word_synonyms(&text, &lang))
                    .await
                    .map_err(|e| e.to_string())?;
                Ok(json_response(StatusCode::OK, &json!(res)))
            }

            "document:smart-art-render" => {
                let model = args.get("model").cloned().unwrap_or(Value::Null);
                let state_clone = Arc::clone(state);
                let rendered =
                    tokio::task::spawn_blocking(move || state_clone.smart_art.render(&model))
                        .await
                        .map_err(|e| e.to_string())?;
                Ok(json_response(StatusCode::OK, &json!(rendered)))
            }

            // ==================== 打印、PDF 导出与原始版式预览 ====================
            "document:printers" => {
                let printers = tokio::task::spawn_blocking(list_printers)
                    .await
                    .unwrap_or_default();
                Ok(json_response(StatusCode::OK, &json!(printers)))
            }

            "document:printer-properties" => {
                let name = args
                    .get("name")
                    .and_then(Value::as_str)
                    .unwrap_or("")
                    .to_string();
                tokio::task::spawn_blocking(move || open_printer_properties(&name))
                    .await
                    .map_err(|e| e.to_string())??;
                Ok(json_response(StatusCode::OK, &Value::Null))
            }

            "document:preview" => {
                let html = args.get("html").and_then(Value::as_str).unwrap_or("");
                let css = args.get("css").and_then(Value::as_str).unwrap_or("");
                let bg = args.get("background").and_then(Value::as_bool) != Some(false);
                let pdf_bytes = run_print_to_pdf(state, html, css, bg).await?;
                Ok(binary_response(pdf_bytes, None))
            }

            "document:native-layout" => {
                let (filename, dirty, cached) = {
                    let wins = state.windows.lock().map_err(|_| "锁定失败".to_string())?;
                    let groups = state.groups.lock().map_err(|_| "锁定失败".to_string())?;
                    let ctx = wins.get(&window_id);
                    let doc = ctx
                        .and_then(|w| w.group_id.as_ref())
                        .and_then(|gid| groups.get(gid))
                        .map(|g| g.document.clone());
                    let fname = doc
                        .as_ref()
                        .and_then(|d| {
                            d.get("path")
                                .and_then(Value::as_str)
                                .or_else(|| d.get("source").and_then(Value::as_str))
                        })
                        .unwrap_or("")
                        .to_string();
                    let dirty = doc
                        .as_ref()
                        .and_then(|d| d.get("dirty"))
                        .and_then(Value::as_bool)
                        == Some(true);
                    (fname, dirty, ctx.and_then(|c| c.native_layout.clone()))
                };

                let ext = document_extension(&filename);
                if !valid_document_path(&filename)
                    || !matches!(ext.as_str(), "docx" | "docm")
                    || !state.is_file_allowed(&filename)
                    || dirty
                {
                    return Err("请先保存当前 Word 文档。".to_string());
                }

                let path_buf = PathBuf::from(&filename);
                let (zone_id, stamp) =
                    tokio::task::spawn_blocking(move || -> Result<(i32, String), String> {
                        let z = word_zone_id(read_word_zone(&path_buf).as_deref());
                        let meta = fs::metadata(&path_buf)
                            .map_err(|_| "找不到已保存的 Word 文档。".to_string())?;
                        let mtime = meta
                            .modified()
                            .ok()
                            .and_then(|t| t.duration_since(UNIX_EPOCH).ok())
                            .map(|d| d.as_millis())
                            .unwrap_or(0);
                        Ok((z, format!("{mtime}:{}", meta.len())))
                    })
                    .await
                    .map_err(|e| e.to_string())??;

                if zone_id >= 3 {
                    return Err("须在 Microsoft Word 中打开受保护的文件。".to_string());
                }
                if let Some(cache) = cached {
                    if cache.file == filename && cache.stamp == stamp {
                        return Ok(binary_response(cache.bytes, None));
                    }
                }

                let fname_clone = filename.clone();
                let bytes =
                    tokio::task::spawn_blocking(move || read_word_layout(Path::new(&fname_clone)))
                        .await
                        .map_err(|e| e.to_string())??;
                if let Ok(mut wins) = state.windows.lock() {
                    if let Some(ctx) = wins.get_mut(&window_id) {
                        ctx.native_layout = Some(NativeLayoutCache {
                            file: filename,
                            stamp,
                            bytes: bytes.clone(),
                        });
                    }
                }
                Ok(binary_response(bytes, None))
            }

            "document:pdf" => {
                let title = args.get("title").and_then(Value::as_str).unwrap_or("文档");
                let html = args.get("html").and_then(Value::as_str).unwrap_or("");
                let css = args.get("css").and_then(Value::as_str).unwrap_or("");
                let bg = args.get("background").and_then(Value::as_bool) != Some(false);
                let use_native = args.get("native").and_then(Value::as_bool) == Some(true);

                let hwnd = state.window_hwnd(window_id);
                let default_name = format!("{}.pdf", valid_filename_stem(title));
                let picked = tokio::task::spawn_blocking(move || {
                    pick_save_file(hwnd, "发布为 PDF", None, &default_name, &[("PDF", &["pdf"])])
                })
                .await
                .map_err(|e| e.to_string())?;
                let Some(mut chosen) = picked else {
                    return Ok(json_response(StatusCode::OK, &Value::Null));
                };
                if document_extension(&chosen.to_string_lossy()) != "pdf" {
                    chosen = PathBuf::from(format!("{}.pdf", chosen.display()));
                }

                let reuse_native_bytes = if use_native {
                    let wins = state.windows.lock().ok();
                    let groups = state.groups.lock().ok();
                    if let (Some(wins), Some(groups)) = (wins, groups) {
                        let ctx = wins.get(&window_id);
                        let doc = ctx
                            .and_then(|c| c.group_id.as_ref())
                            .and_then(|gid| groups.get(gid))
                            .map(|g| &g.document);
                        let dirty = doc
                            .and_then(|d| d.get("dirty"))
                            .and_then(Value::as_bool)
                            == Some(true);
                        let cur_file = doc.and_then(|d| {
                            d.get("path")
                                .and_then(Value::as_str)
                                .or_else(|| d.get("source").and_then(Value::as_str))
                        });
                        ctx.and_then(|c| c.native_layout.as_ref())
                            .filter(|nl| !dirty && cur_file == Some(nl.file.as_str()))
                            .map(|nl| nl.bytes.clone())
                    } else {
                        None
                    }
                } else {
                    None
                };

                let bytes = match reuse_native_bytes {
                    Some(b) => b,
                    None => run_print_to_pdf(state, html, css, bg).await?,
                };
                let out_str = chosen.to_string_lossy().to_string();
                tokio::task::spawn_blocking(move || atomic_write(&chosen, &bytes, None))
                    .await
                    .map_err(|e| e.to_string())??;
                Ok(json_response(StatusCode::OK, &Value::String(out_str)))
            }

            "document:print" => {
                let html = args.get("html").and_then(Value::as_str).unwrap_or("");
                let css = args.get("css").and_then(Value::as_str).unwrap_or("");
                let opts: PrintJobOptions = args
                    .get("options")
                    .cloned()
                    .and_then(|v| serde_json::from_value(v).ok())
                    .unwrap_or_default();
                let ok = run_print_document(state, html, css, opts).await?;
                Ok(json_response(StatusCode::OK, &Value::Bool(ok)))
            }

            // ==================== 外链与系统剪贴板 ====================
            "app:link" => {
                let raw_url = args.get("url").and_then(Value::as_str).unwrap_or("");
                let parsed =
                    Url::parse(raw_url).map_err(|_| "无效的链接地址。".to_string())?;
                let proto_key = format!("{}:", parsed.scheme().to_ascii_lowercase());
                let allowed = state
                    .settings
                    .lock()
                    .ok()
                    .and_then(|s| s.trust.link_protocol.get(&proto_key).copied())
                    == Some(true);
                if !allowed {
                    return Err("信任中心的协议设置已阻止此链接。".to_string());
                }
                let href = parsed.to_string();
                tokio::task::spawn_blocking(move || open_external_url(&href))
                    .await
                    .map_err(|e| e.to_string())??;
                Ok(json_response(StatusCode::OK, &Value::Bool(true)))
            }

            "app:read-clipboard-text" => {
                let text = tokio::task::spawn_blocking(read_clipboard_text)
                    .await
                    .unwrap_or_default();
                Ok(json_response(StatusCode::OK, &Value::String(text)))
            }

            "app:read-rich-clipboard" => {
                let rich = tokio::task::spawn_blocking(read_rich_clipboard)
                    .await
                    .unwrap_or_default();
                Ok(json_response(StatusCode::OK, &json!(rich)))
            }

            "app:copy-text" => {
                let text = args
                    .get("text")
                    .and_then(Value::as_str)
                    .unwrap_or("")
                    .to_string();
                tokio::task::spawn_blocking(move || write_clipboard_text(&text))
                    .await
                    .map_err(|e| e.to_string())??;
                Ok(json_response(StatusCode::OK, &Value::Bool(true)))
            }

            // ==================== 多服务商 AI 网关 ====================
            "ai:get-config" => {
                let ai = state
                    .settings
                    .lock()
                    .ok()
                    .and_then(|s| s.ai.clone())
                    .unwrap_or(Value::Null);
                Ok(json_response(StatusCode::OK, &ai))
            }

            "ai:save-config" => {
                let cfg = args.get("config").cloned().unwrap_or(Value::Null);
                let saved = save_ai_config(state, &cfg).await?;
                Ok(json_response(StatusCode::OK, &saved))
            }

            "ai:list-models" => {
                let cfg = args.get("config").cloned().unwrap_or(Value::Null);
                let res = list_ai_models(state, &cfg).await?;
                Ok(json_response(StatusCode::OK, &res))
            }

            "ai:test-connection" => {
                let cfg = args.get("config").cloned().unwrap_or(Value::Null);
                let res = test_ai_connection(state, &cfg).await?;
                Ok(json_response(StatusCode::OK, &res))
            }

            "ai:stream-start" => {
                let payload = args.get("payload").cloned().unwrap_or(Value::Null);
                let res = start_ai_stream(state, window_id, &payload)?;
                Ok(json_response(StatusCode::OK, &res))
            }

            "ai:stream-abort" => {
                let req_id = args.get("requestId").and_then(Value::as_str).unwrap_or("");
                let ok = abort_ai_stream(state, req_id);
                Ok(json_response(StatusCode::OK, &Value::Bool(ok)))
            }

            "ai:generate-image" => {
                let payload = args.get("payload").cloned().unwrap_or(Value::Null);
                let res = generate_ai_image(state, &payload).await?;
                Ok(json_response(StatusCode::OK, &res))
            }

            // ==================== AI Word 模版训练与系统模版库 ====================
            "template:list" => {
                let list = state.list_system_templates();
                Ok(json_response(StatusCode::OK, &json!(list)))
            }

            "template:save" => {
                let tpl = args.get("template").cloned().unwrap_or(Value::Null);
                let saved = state.save_system_template(tpl).await?;
                Ok(json_response(StatusCode::OK, &saved))
            }

            "template:rename" => {
                let id = args.get("id").and_then(Value::as_str).unwrap_or("");
                let name = args.get("name").and_then(Value::as_str).unwrap_or("");
                let desc = args.get("description").and_then(Value::as_str);
                let list = state.rename_system_template(id, name, desc).await?;
                Ok(json_response(StatusCode::OK, &json!(list)))
            }

            "template:delete" => {
                let id = args.get("id").and_then(Value::as_str).unwrap_or("");
                let list = state.delete_system_template(id).await?;
                Ok(json_response(StatusCode::OK, &json!(list)))
            }

            "test:control" if state.test_mode => {
                if let Ok(mut guard) = test_dialog_state().lock() {
                    guard.enabled = true;
                    if let Some(op) = args.get("openPath") {
                        guard.open_path = op.as_str().filter(|s| !s.is_empty()).map(PathBuf::from);
                    }
                    if let Some(sp) = args.get("savePath") {
                        guard.save_path = sp.as_str().filter(|s| !s.is_empty()).map(PathBuf::from);
                    }
                    if let Some(cr) = args.get("confirmReply") {
                        guard.confirm_reply = cr.as_str().filter(|s| !s.is_empty()).map(String::from);
                    }
                    let info = json!({
                        "appName": PRODUCT_NAME,
                        "userData": state.user_data_dir.to_string_lossy(),
                        "lastSaveExtensions": guard.last_save_extensions,
                    });
                    Ok(json_response(StatusCode::OK, &info))
                } else {
                    Err("Test dialog lock poisoned".to_string())
                }
            }

            _ => Err(format!("未知的桌面调用命令: {command}")),
        }
    }
    .await;

    match result {
        Ok(resp) => resp,
        Err(err_msg) => error_response(StatusCode::BAD_REQUEST, &err_msg),
    }
}
