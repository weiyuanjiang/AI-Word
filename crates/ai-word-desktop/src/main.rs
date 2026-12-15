#![cfg_attr(not(debug_assertions), windows_subsystem = "windows")]
//! AI-Word 纯 Rust 原生桌面应用入口：
//! - Windows 任务栏 AppUserModelID (`local.word.electron`) 对齐；
//! - 基于数据目录指纹的单实例互斥锁与本地回环唤醒管道（双击新文档自动唤起已运行实例）；
//! - Tokio 多线程异步运行时 + `tao` 原生窗口事件循环。

mod ai_gateway;
mod app_state;
mod capture;
mod dialogs_shell;
mod fonts;
mod ole_sessions;
mod print_pdf;
mod protocol;
mod smart_art;
mod window_mgr;
mod word_com;
mod zone_ads;

use ai_word_core::trust_policy::sha256_hex;
use app_state::{extract_cli_document_arg, resolve_user_data_dir, AppState, UserEvent};
use serde::{Deserialize, Serialize};
use serde_json::json;
use std::fs;
use std::io::{Read, Write};
use std::net::{TcpListener, TcpStream};
use std::path::{Path, PathBuf};
use std::sync::Arc;
use tao::event::{Event, WindowEvent};
use tao::event_loop::{ControlFlow, EventLoopBuilder};
use window_mgr::WindowManager;
use windows::core::{w, PCWSTR};
use windows::Win32::Foundation::{GetLastError, ERROR_ALREADY_EXISTS};
use windows::Win32::System::Threading::CreateMutexW;
use windows::Win32::UI::Shell::SetCurrentProcessExplicitAppUserModelID;

#[derive(Debug, Serialize, Deserialize)]
struct SecondInstancePayload {
    token: String,
    args: Vec<String>,
    cwd: String,
}

fn try_acquire_single_instance(
    user_data_dir: &Path,
) -> Result<(windows::Win32::Foundation::HANDLE, TcpListener, String), ()> {
    let dir_hash = &sha256_hex(
        user_data_dir
            .to_string_lossy()
            .to_lowercase()
            .as_bytes(),
    )[..16];
    let mutex_name = format!("Local\\AIWordDesktopInstance_{dir_hash}\0");
    let wide: Vec<u16> = mutex_name.encode_utf16().collect();

    let lock_file = user_data_dir.join(".instance.lock");
    unsafe {
        let handle = CreateMutexW(None, true, PCWSTR(wide.as_ptr())).map_err(|_| ())?;
        if GetLastError() == ERROR_ALREADY_EXISTS {
            // 通知已运行的主实例聚焦或打开新文件
            if let Ok(info) = fs::read_to_string(&lock_file) {
                let mut parts = info.splitn(2, ':');
                if let (Some(port_s), Some(token)) = (parts.next(), parts.next()) {
                    if let Ok(port) = port_s.trim().parse::<u16>() {
                        if let Ok(mut stream) =
                            TcpStream::connect(("127.0.0.1", port))
                        {
                            let payload = SecondInstancePayload {
                                token: token.trim().to_string(),
                                args: std::env::args().collect(),
                                cwd: std::env::current_dir()
                                    .unwrap_or_default()
                                    .to_string_lossy()
                                    .to_string(),
                            };
                            if let Ok(bytes) = serde_json::to_vec(&payload) {
                                let _ = stream.write_all(&bytes);
                            }
                        }
                    }
                }
            }
            return Err(());
        }

        let _ = fs::create_dir_all(user_data_dir);
        let listener = TcpListener::bind("127.0.0.1:0").map_err(|_| ())?;
        let port = listener.local_addr().map_err(|_| ())?.port();
        let token = uuid::Uuid::new_v4().to_string();
        let _ = fs::write(&lock_file, format!("{port}:{token}"));
        Ok((handle, listener, token))
    }
}

fn resolve_arg_path(cwd: &str, raw: &str) -> PathBuf {
    let p = Path::new(raw);
    if p.is_absolute() {
        p.to_path_buf()
    } else {
        Path::new(cwd).join(p)
    }
}

fn main() {
    unsafe {
        let _ = SetCurrentProcessExplicitAppUserModelID(w!("local.word.electron"));
    }

    let args: Vec<String> = std::env::args().collect();
    let user_data_dir = resolve_user_data_dir(&args);

    let Ok((_instance_mutex, ipc_listener, instance_token)) =
        try_acquire_single_instance(&user_data_dir)
    else {
        return;
    };

    let tokio_rt = tokio::runtime::Builder::new_multi_thread()
        .enable_all()
        .thread_name("ai-word-tokio")
        .build()
        .expect("Failed to initialize Tokio runtime");

    let event_loop = EventLoopBuilder::<UserEvent>::with_user_event().build();
    let proxy = event_loop.create_proxy();

    // 监听第二实例命令行唤醒请求
    {
        let ipc_proxy = proxy.clone();
        std::thread::Builder::new()
            .name("ai-word-single-instance".to_string())
            .spawn(move || {
                for stream in ipc_listener.incoming().flatten() {
                    let mut buf = Vec::new();
                    if stream.take(65536).read_to_end(&mut buf).is_ok() {
                        if let Ok(msg) = serde_json::from_slice::<SecondInstancePayload>(&buf) {
                            if msg.token == instance_token {
                                let _ = ipc_proxy.send_event(UserEvent::SecondInstance {
                                    args: msg.args,
                                    cwd: msg.cwd,
                                });
                            }
                        }
                    }
                }
            })
            .ok();
    }

    let test_mode = args.iter().any(|a| a == "--test-mode");
    if test_mode {
        if let Ok(mut g) = dialogs_shell::test_dialog_state().lock() {
            g.enabled = true;
        }
    }
    let state = AppState::new(
        user_data_dir.clone(),
        test_mode,
        proxy,
        tokio_rt.handle().clone(),
    );
    let mut win_mgr = WindowManager::new(Arc::clone(&state));

    let initial_file = extract_cli_document_arg(&args).map(|raw| {
        let cwd = std::env::current_dir()
            .unwrap_or_default()
            .to_string_lossy()
            .to_string();
        resolve_arg_path(&cwd, &raw)
    });

    if let Err(err) = win_mgr.create_window(&event_loop, None, initial_file, None, None) {
        eprintln!("[AI-Word Fatal] {err}");
        return;
    }

    let state_for_loop = Arc::clone(&state);
    let lock_file_cleanup = user_data_dir.join(".instance.lock");

    event_loop.run(move |event, target, control_flow| {
        *control_flow = ControlFlow::Wait;

        match event {
            Event::WindowEvent {
                window_id: tao_id,
                event: win_event,
                ..
            } => {
                let Some(&wid) = win_mgr.tao_to_id.get(&tao_id) else {
                    return;
                };
                match win_event {
                    WindowEvent::Focused(true) => {
                        win_mgr.focused_id = Some(wid);
                    }
                    WindowEvent::Resized(_) => {
                        win_mgr.sync_window_maximized_state(tao_id);
                    }
                    WindowEvent::CloseRequested => {
                        win_mgr.request_close_window(wid, false);
                        if win_mgr.windows.is_empty() {
                            state_for_loop.smart_art.stop();
                            let _ = fs::remove_file(&lock_file_cleanup);
                            *control_flow = ControlFlow::Exit;
                        }
                    }
                    WindowEvent::Destroyed => {
                        win_mgr.destroy_window(wid);
                        if win_mgr.windows.is_empty() {
                            state_for_loop.smart_art.stop();
                            let _ = fs::remove_file(&lock_file_cleanup);
                            *control_flow = ControlFlow::Exit;
                        }
                    }
                    _ => {}
                }
            }

            Event::UserEvent(user_ev) => match user_ev {
                UserEvent::EmitToWindow {
                    window_id,
                    channel,
                    payload_json,
                } => {
                    if channel == "__internal:set-os-title" {
                        if let Some(live) = win_mgr.windows.get(&window_id) {
                            let t = if payload_json.trim().is_empty() {
                                app_state::PRODUCT_NAME
                            } else {
                                payload_json.as_str()
                            };
                            live.window.set_title(t);
                        }
                    } else if channel == "__internal:print-ready" {
                        win_mgr.execute_ready_print_job(&payload_json);
                    } else {
                        win_mgr.emit_js(window_id, &channel, &payload_json);
                    }
                }

                UserEvent::Broadcast {
                    channel,
                    payload_json,
                } => {
                    win_mgr.broadcast_js(&channel, &payload_json, None);
                }

                UserEvent::WindowCommand {
                    window_id,
                    action,
                    reply,
                } => {
                    let res = win_mgr.handle_window_action(window_id, action);
                    if let Some(tx) = reply {
                        let _ = tx.send(res);
                    }
                    if win_mgr.windows.is_empty() {
                        state_for_loop.smart_art.stop();
                        let _ = fs::remove_file(&lock_file_cleanup);
                        *control_flow = ControlFlow::Exit;
                    }
                }

                UserEvent::CreateNewWindow {
                    startup,
                    pending_file,
                    attach_document,
                    duplicate_from_window,
                    reply,
                } => {
                    let res = win_mgr.create_window(
                        target,
                        startup,
                        pending_file,
                        attach_document,
                        duplicate_from_window,
                    );
                    if let Some(tx) = reply {
                        let _ = tx.send(res);
                    }
                }

                UserEvent::FocusFileWindow { target_id } => {
                    win_mgr.focus_window(target_id);
                }

                UserEvent::SecondInstance {
                    args: sec_args,
                    cwd,
                } => {
                    let raw = extract_cli_document_arg(&sec_args);
                    let active_id = win_mgr.active_window_id();
                    let Some(raw_file) = raw else {
                        if let Some(aid) = active_id {
                            win_mgr.focus_window(aid);
                        }
                        return;
                    };

                    let resolved = resolve_arg_path(&cwd, &raw_file);
                    let filename = resolved.to_string_lossy().to_string();
                    if let Some(opened_id) = state_for_loop.find_file_window(&filename) {
                        win_mgr.focus_window(opened_id);
                        return;
                    }

                    let active_has_group = active_id
                        .and_then(|aid| {
                            state_for_loop
                                .windows
                                .lock()
                                .ok()
                                .and_then(|w| w.get(&aid).and_then(|c| c.group_id.clone()))
                        })
                        .is_some();

                    if active_id.is_none() || active_has_group {
                        let _ = win_mgr.create_window(
                            target,
                            Some(json!({ "kind": "file", "file": filename })),
                            Some(resolved),
                            None,
                            None,
                        );
                    } else if let Some(aid) = active_id {
                        if let Ok(mut wins) = state_for_loop.windows.lock() {
                            if let Some(ctx) = wins.get_mut(&aid) {
                                ctx.pending_file = Some(filename);
                            }
                        }
                        win_mgr.focus_window(aid);
                        win_mgr.emit_js(aid, "document:launch", "null");
                    }
                }

                UserEvent::PrintToPdf {
                    print_id,
                    print_background,
                    reply,
                } => {
                    win_mgr.start_print_job(
                        target,
                        print_id,
                        true,
                        print_background,
                        None,
                        Some(reply),
                        None,
                    );
                }

                UserEvent::PrintDocument {
                    print_id,
                    options,
                    reply,
                } => {
                    win_mgr.start_print_job(
                        target,
                        print_id,
                        false,
                        true,
                        Some(options),
                        None,
                        Some(reply),
                    );
                }

                UserEvent::CleanupPrintJob { job_id } => {
                    win_mgr.cleanup_print_job(&job_id);
                }
            },

            _ => {}
        }
    });
}
