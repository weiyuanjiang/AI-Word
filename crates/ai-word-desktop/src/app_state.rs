//! 全局应用状态、多窗口文档组同步、崩溃恢复草稿队列与 `%APPDATA%\Word Electron` 用户配置无感继承。

use crate::ole_sessions::OleSessionManager;
use crate::print_pdf::PrintJobOptions;
use crate::smart_art::NativeSmartArtEngine;
use crate::word_com::{convert_word_file, WORD_IMPORT_EXTENSIONS};
use crate::zone_ads::{
    atomic_write, read_word_zone, strongest_word_zone, word_zone_from_id, word_zone_id,
};
use ai_word_core::trust_policy::{
    assert_word_trust_save, network_path, normalize_word_trust, trust_path, word_open_protection,
    word_trust_fingerprint, OpenProtection, TrustEvent, TrustFingerprint, WordTrustPolicy,
};
use ai_word_core::workbook_guard::ole_document_zone;
use chrono::{SecondsFormat, Utc};
use serde::{Deserialize, Serialize};
use serde_json::{json, Map, Value};
use std::collections::{HashMap, HashSet};
use std::fs;
use std::path::{Path, PathBuf};
use std::sync::atomic::{AtomicU32, AtomicU64, Ordering};
use std::sync::{Arc, Mutex};
use std::time::UNIX_EPOCH;
use tao::event_loop::EventLoopProxy;
use tokio::sync::{oneshot, Mutex as AsyncMutex};
use tokio::task::AbortHandle;
use uuid::Uuid;

pub const PRODUCT_NAME: &str = "AI-Word";
pub const MAX_FILE_BYTES: usize = 50 * 1024 * 1024;
pub const SAVE_EXTENSIONS: &[&str] = &["docx", "docm", "doc", "rtf", "odt", "txt"];
pub const OPEN_EXTENSIONS: &[&str] = &["docx", "docm", "doc", "rtf", "odt", "txt", "pdf"];

#[derive(Debug)]
pub enum WindowAction {
    SetTitleTheme { dark: bool },
    CloseWindow { force: bool },
    CloseIfMultiWindow,
    ActivateTarget { target_id: u32 },
    ArrangeWindows,
    CompareWith { target_id: u32 },
    ResetComparison,
    ToggleSyncScroll,
    RelayScroll { position: f64 },
    Minimize,
    ToggleMaximize,
    DragWindow,
    DragResize { direction: String },
}

#[derive(Debug)]
pub enum UserEvent {
    EmitToWindow {
        window_id: u32,
        channel: String,
        payload_json: String,
    },
    Broadcast {
        channel: String,
        payload_json: String,
    },
    WindowCommand {
        window_id: u32,
        action: WindowAction,
        reply: Option<oneshot::Sender<Result<Value, String>>>,
    },
    CreateNewWindow {
        startup: Option<Value>,
        pending_file: Option<PathBuf>,
        attach_document: Option<Value>,
        duplicate_from_window: Option<u32>,
        reply: Option<oneshot::Sender<Result<u32, String>>>,
    },
    FocusFileWindow {
        target_id: u32,
    },
    SecondInstance {
        args: Vec<String>,
        cwd: String,
    },
    PrintToPdf {
        print_id: String,
        print_background: bool,
        reply: oneshot::Sender<Result<Vec<u8>, String>>,
    },
    PrintDocument {
        print_id: String,
        options: PrintJobOptions,
        reply: oneshot::Sender<Result<bool, String>>,
    },
    CleanupPrintJob {
        job_id: String,
    },
}

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct RecentEntry {
    pub path: String,
    pub name: String,
    pub date: String,
    #[serde(default)]
    pub pinned: bool,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct StoredSettings {
    #[serde(default)]
    pub recent: Vec<RecentEntry>,
    #[serde(default)]
    pub preferences: Map<String, Value>,
    #[serde(default)]
    pub macros: Vec<Value>,
    #[serde(default)]
    pub trust: WordTrustPolicy,
    #[serde(default, rename = "trustedDocuments")]
    pub trusted_documents: Vec<TrustFingerprint>,
    #[serde(default, rename = "trustEvents")]
    pub trust_events: Vec<TrustEvent>,
    #[serde(default)]
    pub ai: Option<Value>,
    #[serde(flatten)]
    pub extra: Map<String, Value>,
}

impl Default for StoredSettings {
    fn default() -> Self {
        Self {
            recent: Vec::new(),
            preferences: Map::new(),
            macros: Vec::new(),
            trust: WordTrustPolicy::default(),
            trusted_documents: Vec::new(),
            trust_events: Vec::new(),
            ai: None,
            extra: Map::new(),
        }
    }
}

#[derive(Debug, Clone)]
pub struct DocumentGroup {
    pub id: String,
    pub document: Value,
    pub version: u64,
    pub views: Vec<u32>,
}

impl DocumentGroup {
    pub fn state_json(&self) -> Value {
        json!({
            "id": self.id,
            "version": self.version,
            "document": self.document,
        })
    }
}

#[derive(Debug, Clone)]
pub struct NativeLayoutCache {
    pub file: String,
    pub stamp: String,
    pub bytes: Vec<u8>,
}

#[derive(Debug)]
pub struct WindowContextState {
    pub hwnd: isize,
    pub startup: Option<Value>,
    pub pending_file: Option<String>,
    pub group_id: Option<String>,
    pub closing: bool,
    pub allow_close: bool,
    pub screenshot_sources: HashSet<String>,
    pub native_layout: Option<NativeLayoutCache>,
    pub dropped_paths: Vec<PathBuf>,
}

#[derive(Debug, Clone)]
pub struct PairedComparisonState {
    pub left_id: u32,
    pub right_id: u32,
    pub sync: bool,
}

#[derive(Debug, Clone)]
pub struct OpenedDocumentPayload {
    pub path: String,
    pub name: String,
    pub bytes: Vec<u8>,
    pub source_zone: i32,
    pub protection: Option<OpenProtection>,
    pub converted: bool,
}

pub struct ActiveAiStream {
    pub window_id: u32,
    pub abort_handle: AbortHandle,
}

pub struct AppState {
    pub user_data_dir: PathBuf,
    pub test_mode: bool,
    pub ipc_secret: String,
    pub proxy: EventLoopProxy<UserEvent>,
    pub runtime: tokio::runtime::Handle,
    pub settings: Mutex<StoredSettings>,
    pub trust_revision: AtomicU64,
    pub document_number: AtomicU32,
    pub next_window_id: AtomicU32,
    pub windows: Mutex<HashMap<u32, WindowContextState>>,
    pub window_order: Mutex<Vec<u32>>,
    pub groups: Mutex<HashMap<String, DocumentGroup>>,
    pub paired_comparison: Mutex<Option<PairedComparisonState>>,
    pub allowed_files: Mutex<HashSet<String>>,
    pub print_pages: Mutex<HashMap<String, String>>,
    pub ai_streams: Mutex<HashMap<String, ActiveAiStream>>,
    pub settings_write_lock: AsyncMutex<()>,
    pub trust_write_lock: AsyncMutex<()>,
    pub file_write_lock: AsyncMutex<()>,
    pub recovery_write_lock: AsyncMutex<()>,
    pub templates_write_lock: AsyncMutex<()>,
    pub smart_art: NativeSmartArtEngine,
    pub ole_sessions: OleSessionManager,
    pub http_client: reqwest::Client,
}

pub fn now_iso_string() -> String {
    Utc::now().to_rfc3339_opts(SecondsFormat::Millis, true)
}

pub fn file_key(filename: &str) -> String {
    Path::new(filename)
        .components()
        .as_path()
        .to_string_lossy()
        .replace('/', "\\")
        .to_lowercase()
}

pub fn document_extension(filename: &str) -> String {
    Path::new(filename)
        .extension()
        .and_then(|e| e.to_str())
        .unwrap_or("")
        .to_ascii_lowercase()
}

pub fn valid_document_path(filename: &str) -> bool {
    if filename.is_empty() {
        return false;
    }
    let p = Path::new(filename);
    if !p.is_absolute() {
        return false;
    }
    let ext = document_extension(filename);
    OPEN_EXTENSIONS.contains(&ext.as_str())
}

pub fn extract_cli_document_arg(args: &[String]) -> Option<String> {
    args.iter()
        .skip(1)
        .rev()
        .find(|arg| !arg.starts_with('-') && OPEN_EXTENSIONS.contains(&document_extension(arg).as_str()))
        .cloned()
}

pub fn valid_filename_stem(title: &str) -> String {
    let mut cleaned: String = title
        .chars()
        .map(|c| {
            if (c as u32) <= 0x1F || matches!(c, '<' | '>' | ':' | '"' | '/' | '\\' | '|' | '?' | '*')
            {
                '_'
            } else {
                c
            }
        })
        .collect();
    while cleaned.ends_with('.') || cleaned.ends_with(' ') {
        cleaned.pop();
    }
    cleaned = cleaned.chars().take(180).collect();
    let stem_check = cleaned
        .split('.')
        .next()
        .unwrap_or("")
        .to_ascii_lowercase();
    let is_reserved = matches!(
        stem_check.as_str(),
        "" | "con"
            | "prn"
            | "aux"
            | "nul"
            | "com1"
            | "com2"
            | "com3"
            | "com4"
            | "com5"
            | "com6"
            | "com7"
            | "com8"
            | "com9"
            | "lpt1"
            | "lpt2"
            | "lpt3"
            | "lpt4"
            | "lpt5"
            | "lpt6"
            | "lpt7"
            | "lpt8"
            | "lpt9"
    );
    if is_reserved {
        "文档".to_string()
    } else {
        cleaned
    }
}

/// 解析用户数据目录：若未通过 `--user-data-dir=` 显式指定，则默认无感继承 `%APPDATA%\Word Electron`！
pub fn resolve_user_data_dir(args: &[String]) -> PathBuf {
    for arg in args.iter().skip(1) {
        if let Some(dir) = arg.strip_prefix("--user-data-dir=") {
            let trimmed = dir.trim_matches('"').trim();
            if !trimmed.is_empty() {
                return PathBuf::from(trimmed);
            }
        }
    }
    if let Ok(appdata) = std::env::var("APPDATA") {
        PathBuf::from(appdata).join("Word Electron")
    } else {
        std::env::temp_dir().join("Word Electron")
    }
}

impl AppState {
    pub fn new(
        user_data_dir: PathBuf,
        test_mode: bool,
        proxy: EventLoopProxy<UserEvent>,
        runtime: tokio::runtime::Handle,
    ) -> Arc<Self> {
        let _ = fs::create_dir_all(user_data_dir.join("recovery"));
        let _ = fs::create_dir_all(user_data_dir.join("templates"));
        let settings_path = user_data_dir.join("settings.json");
        let raw_val: Option<Value> = fs::read_to_string(&settings_path)
            .ok()
            .and_then(|s| serde_json::from_str(&s).ok());

        let mut loaded: StoredSettings = raw_val
            .as_ref()
            .and_then(|v| serde_json::from_value(v.clone()).ok())
            .unwrap_or_default();

        // 兼容迁移旧版 protectedView 常规偏好与信任中心默认值
        let legacy_internet = loaded
            .preferences
            .get("protectedView")
            .and_then(Value::as_bool)
            != Some(false);
        let raw_trust = raw_val.as_ref().and_then(|v| v.get("trust"));
        loaded.trust = normalize_word_trust(raw_trust, legacy_internet);
        loaded.trusted_documents.truncate(512);
        loaded.trust_events.truncate(100);

        // 将历史最近文档预先纳入可读白名单，确保启动页点击最近列表直接可用
        let mut initial_allowed = HashSet::new();
        for item in &loaded.recent {
            if valid_document_path(&item.path) {
                initial_allowed.insert(file_key(&item.path));
            }
        }

        let http_client = reqwest::Client::builder()
            .connect_timeout(std::time::Duration::from_secs(15))
            .tcp_nodelay(true)
            .tcp_keepalive(std::time::Duration::from_secs(45))
            .pool_idle_timeout(std::time::Duration::from_secs(90))
            .build()
            .unwrap_or_else(|_| reqwest::Client::new());

        Arc::new(Self {
            user_data_dir,
            test_mode,
            ipc_secret: Uuid::new_v4().to_string(),
            proxy,
            runtime,
            settings: Mutex::new(loaded),
            trust_revision: AtomicU64::new(0),
            document_number: AtomicU32::new(0),
            next_window_id: AtomicU32::new(1),
            windows: Mutex::new(HashMap::new()),
            window_order: Mutex::new(Vec::new()),
            groups: Mutex::new(HashMap::new()),
            paired_comparison: Mutex::new(None),
            allowed_files: Mutex::new(initial_allowed),
            print_pages: Mutex::new(HashMap::new()),
            ai_streams: Mutex::new(HashMap::new()),
            settings_write_lock: AsyncMutex::new(()),
            trust_write_lock: AsyncMutex::new(()),
            file_write_lock: AsyncMutex::new(()),
            recovery_write_lock: AsyncMutex::new(()),
            templates_write_lock: AsyncMutex::new(()),
            smart_art: NativeSmartArtEngine::new(),
            ole_sessions: OleSessionManager::new(),
            http_client,
        })
    }

    pub fn data_file(&self, relative: &str) -> PathBuf {
        self.user_data_dir.join(relative)
    }

    pub fn allow_file(&self, filename: &str) {
        if let Ok(mut guard) = self.allowed_files.lock() {
            guard.insert(file_key(filename));
        }
    }

    pub fn is_file_allowed(&self, filename: &str) -> bool {
        self.allowed_files
            .lock()
            .map(|g| g.contains(&file_key(filename)))
            .unwrap_or(false)
    }

    pub fn remove_allowed_file(&self, filename: &str) {
        if let Ok(mut guard) = self.allowed_files.lock() {
            guard.remove(&file_key(filename));
        }
    }

    pub async fn persist_settings(&self) -> Result<(), String> {
        let _guard = self.settings_write_lock.lock().await;
        let data = {
            let s = self
                .settings
                .lock()
                .map_err(|_| "设置锁定失败".to_string())?;
            serde_json::to_vec(&*s).map_err(|e| format!("序列化设置失败: {e}"))?
        };
        let path = self.data_file("settings.json");
        tokio::task::spawn_blocking(move || atomic_write(&path, &data, None))
            .await
            .map_err(|e| format!("写入设置任务失败: {e}"))?
    }

    pub fn emit_to_window(&self, window_id: u32, channel: &str, payload: &Value) {
        let _ = self.proxy.send_event(UserEvent::EmitToWindow {
            window_id,
            channel: channel.to_string(),
            payload_json: serde_json::to_string(payload).unwrap_or_else(|_| "null".to_string()),
        });
    }

    pub fn broadcast(&self, channel: &str, payload: &Value) {
        let _ = self.proxy.send_event(UserEvent::Broadcast {
            channel: channel.to_string(),
            payload_json: serde_json::to_string(payload).unwrap_or_else(|_| "null".to_string()),
        });
    }

    pub fn window_hwnd(&self, window_id: u32) -> Option<isize> {
        self.windows
            .lock()
            .ok()?
            .get(&window_id)
            .map(|w| w.hwnd)
            .filter(|&h| h != 0)
    }

    pub fn all_window_hwnds(&self) -> Vec<isize> {
        self.windows
            .lock()
            .map(|g| g.values().map(|w| w.hwnd).filter(|&h| h != 0).collect())
            .unwrap_or_default()
    }

    pub fn comparison_state_for(&self, window_id: u32) -> Value {
        let paired = self.paired_comparison.lock().ok().and_then(|g| g.clone());
        if let Some(p) = paired {
            if p.left_id == window_id || p.right_id == window_id {
                return json!({ "paired": true, "sync": p.sync });
            }
        }
        json!({ "paired": false, "sync": false })
    }

    pub fn window_list_json(&self) -> Vec<Value> {
        let order = self
            .window_order
            .lock()
            .map(|o| o.clone())
            .unwrap_or_default();
        let wins = self.windows.lock().ok();
        let groups = self.groups.lock().ok();
        let (Some(wins), Some(groups)) = (wins, groups) else {
            return Vec::new();
        };

        let mut list = Vec::new();
        for wid in order {
            let Some(ctx) = wins.get(&wid) else {
                continue;
            };
            let Some(gid) = ctx.group_id.as_ref() else {
                continue;
            };
            let Some(group) = groups.get(gid) else {
                continue;
            };
            let base_title = group
                .document
                .get("title")
                .and_then(Value::as_str)
                .filter(|s| !s.is_empty())
                .unwrap_or(PRODUCT_NAME);
            let pos = group
                .views
                .iter()
                .position(|&id| id == wid)
                .map(|i| i + 1)
                .unwrap_or(1);
            let title = if group.views.len() > 1 {
                format!("{base_title}:{pos}")
            } else {
                base_title.to_string()
            };
            list.push(json!({
                "id": wid,
                "title": title,
                "document": true,
                "viewCount": group.views.len(),
            }));
        }
        list
    }

    pub fn publish_window_list(&self) {
        let list = Value::Array(self.window_list_json());
        self.broadcast("app:window-list", &list);
    }

    pub fn attach_document(&self, window_id: u32, document: Value) -> Result<Value, String> {
        let valid = document.get("title").and_then(Value::as_str).is_some()
            && document
                .get("content")
                .and_then(|c| c.get("type"))
                .and_then(Value::as_str)
                == Some("doc");
        if !valid {
            return Err("无法关联文档".to_string());
        }

        self.ole_sessions.clear(window_id, None);
        let group_id = Uuid::new_v4().to_string();
        let group = DocumentGroup {
            id: group_id.clone(),
            document,
            version: 1,
            views: vec![window_id],
        };
        let snapshot = group.state_json();

        {
            let mut wins = self.windows.lock().map_err(|_| "窗口锁定失败".to_string())?;
            let mut groups = self.groups.lock().map_err(|_| "文档组锁定失败".to_string())?;
            if let Some(ctx) = wins.get_mut(&window_id) {
                if let Some(old_gid) = ctx.group_id.take() {
                    if let Some(old_g) = groups.get_mut(&old_gid) {
                        old_g.views.retain(|&id| id != window_id);
                        if old_g.views.is_empty() {
                            groups.remove(&old_gid);
                        }
                    }
                }
                ctx.group_id = Some(group_id.clone());
            }
            groups.insert(group_id, group);
        }

        self.publish_window_list();
        Ok(snapshot)
    }

    pub fn detach_document(&self, window_id: u32) {
        self.ole_sessions.clear(window_id, None);
        let mut changed = false;
        if let (Ok(mut wins), Ok(mut groups)) = (self.windows.lock(), self.groups.lock()) {
            if let Some(ctx) = wins.get_mut(&window_id) {
                if let Some(old_gid) = ctx.group_id.take() {
                    changed = true;
                    if let Some(old_g) = groups.get_mut(&old_gid) {
                        old_g.views.retain(|&id| id != window_id);
                        if old_g.views.is_empty() {
                            groups.remove(&old_gid);
                        }
                    }
                }
            }
        }
        if changed {
            self.publish_window_list();
        }
    }

    pub fn publish_document(&self, window_id: u32, update: &Value) -> Result<Value, String> {
        let update_id = update.get("id").and_then(Value::as_str).unwrap_or("");
        let update_ver = update.get("version").and_then(Value::as_u64).unwrap_or(0);
        let next_doc = update.get("document").cloned().unwrap_or(Value::Null);

        let mut peer_views = Vec::new();
        let title_changed;
        let result_val;

        {
            let wins = self.windows.lock().map_err(|_| "窗口锁定失败".to_string())?;
            let mut groups = self.groups.lock().map_err(|_| "文档组锁定失败".to_string())?;
            let current_gid = wins.get(&window_id).and_then(|w| w.group_id.clone());
            let Some(gid) = current_gid else {
                return Ok(json!({ "accepted": false, "current": Value::Null }));
            };
            let Some(group) = groups.get_mut(&gid) else {
                return Ok(json!({ "accepted": false, "current": Value::Null }));
            };

            if update_id != group.id || update_ver != group.version {
                return Ok(json!({
                    "accepted": false,
                    "current": group.state_json(),
                }));
            }

            let valid_doc = next_doc.get("title").and_then(Value::as_str).is_some()
                && next_doc
                    .get("content")
                    .and_then(|c| c.get("type"))
                    .and_then(Value::as_str)
                    == Some("doc");
            if !valid_doc {
                return Err("文档状态无效".to_string());
            }

            title_changed =
                next_doc.get("title").and_then(Value::as_str) != group.document.get("title").and_then(Value::as_str);
            group.document = next_doc;
            group.version += 1;
            let state_json = group.state_json();
            for &vid in &group.views {
                if vid != window_id {
                    peer_views.push((vid, state_json.clone()));
                }
            }
            result_val = json!({
                "accepted": true,
                "version": group.version,
            });
        }

        for (vid, payload) in peer_views {
            self.emit_to_window(vid, "document:changed", &payload);
        }
        if title_changed {
            self.publish_window_list();
        }
        Ok(result_val)
    }

    pub fn find_file_window(&self, filename: &str) -> Option<u32> {
        let key = file_key(filename);
        let wins = self.windows.lock().ok()?;
        let groups = self.groups.lock().ok()?;
        for (&wid, ctx) in wins.iter() {
            if let Some(gid) = ctx.group_id.as_ref() {
                if let Some(group) = groups.get(gid) {
                    let open_path = group
                        .document
                        .get("path")
                        .and_then(Value::as_str)
                        .or_else(|| group.document.get("source").and_then(Value::as_str));
                    if let Some(p) = open_path {
                        if file_key(p) == key {
                            return Some(wid);
                        }
                    }
                }
            }
            if let Some(startup_file) = ctx
                .startup
                .as_ref()
                .and_then(|s| s.get("file"))
                .and_then(Value::as_str)
            {
                if file_key(startup_file) == key {
                    return Some(wid);
                }
            }
        }
        None
    }

    pub async fn write_recovery(&self, id: &str, draft: Option<&Value>) -> Result<(), String> {
        let _guard = self.recovery_write_lock.lock().await;
        let rec_dir = self.data_file("recovery");
        let rec_file = rec_dir.join(format!("{id}.json"));
        match draft {
            None | Some(Value::Null) => {
                let _ = fs::remove_file(rec_file);
                Ok(())
            }
            Some(doc) => {
                let bytes =
                    serde_json::to_vec(doc).map_err(|e| format!("序列化恢复草稿失败: {e}"))?;
                if bytes.len() > MAX_FILE_BYTES {
                    return Err("文档超过自动恢复的大小上限".to_string());
                }
                tokio::task::spawn_blocking(move || {
                    let _ = fs::create_dir_all(&rec_dir);
                    atomic_write(&rec_file, &bytes, None)
                })
                .await
                .map_err(|e| format!("恢复草稿写入任务失败: {e}"))?
            }
        }
    }

    pub fn latest_recovery(&self, exclude_group_id: Option<&str>) -> Option<Value> {
        let live_groups: HashSet<String> = self
            .windows
            .lock()
            .ok()?
            .values()
            .filter_map(|w| w.group_id.clone())
            .collect();

        let rec_dir = self.data_file("recovery");
        if let Ok(entries) = fs::read_dir(&rec_dir) {
            let mut candidates: Vec<(u128, String, PathBuf)> = Vec::new();
            for entry in entries.flatten() {
                let name = entry.file_name().to_string_lossy().to_string();
                if name.len() == 41 && name.ends_with(".json") {
                    let id = &name[..36];
                    let is_uuid = id
                        .chars()
                        .all(|c| c.is_ascii_hexdigit() || c == '-');
                    if !is_uuid || live_groups.contains(id) || exclude_group_id == Some(id) {
                        continue;
                    }
                    if let Ok(meta) = entry.metadata() {
                        let mtime = meta
                            .modified()
                            .ok()
                            .and_then(|t| t.duration_since(UNIX_EPOCH).ok())
                            .map(|d| d.as_millis())
                            .unwrap_or(0);
                        candidates.push((mtime, id.to_string(), entry.path()));
                    }
                }
            }
            candidates.sort_by(|a, b| b.0.cmp(&a.0));
            for (_, id, path) in candidates {
                if let Ok(raw) = fs::read_to_string(&path) {
                    if let Ok(doc) = serde_json::from_str::<Value>(&raw) {
                        if !doc.is_null() {
                            return Some(json!({ "id": id, "document": doc }));
                        }
                    }
                }
            }
        }

        let legacy_path = self.data_file("recovery.json");
        if let Ok(raw) = fs::read_to_string(legacy_path) {
            if let Ok(doc) = serde_json::from_str::<Value>(&raw) {
                if !doc.is_null() {
                    return Some(json!({ "id": "legacy", "document": doc }));
                }
            }
        }
        None
    }

    pub fn trust_snapshot(&self) -> Value {
        let rev = self.trust_revision.load(Ordering::SeqCst);
        let s = self.settings.lock().unwrap();
        json!({
            "policy": s.trust,
            "revision": rev,
            "trustedCount": s.trusted_documents.len(),
            "events": s.trust_events,
        })
    }

    pub async fn record_trust_event(&self, action: &str, filename: &str, reason: &str) {
        let should_persist = {
            let Ok(mut s) = self.settings.lock() else {
                return;
            };
            if !s.trust.logging {
                return;
            }
            let name = Path::new(filename)
                .file_name()
                .map(|n| n.to_string_lossy().to_string())
                .unwrap_or_default();
            s.trust_events.insert(
                0,
                TrustEvent {
                    at: now_iso_string(),
                    action: action.to_string(),
                    name,
                    reason: reason.to_string(),
                },
            );
            s.trust_events.truncate(100);
            true
        };
        if should_persist {
            let _ = self.persist_settings().await;
        }
    }

    pub async fn update_trust_settings(&self, change: &Value) -> Result<Value, String> {
        let _lock = self.trust_write_lock.lock().await;
        let current_rev = self.trust_revision.load(Ordering::SeqCst);
        let incoming_rev = change
            .get("revision")
            .and_then(Value::as_u64)
            .ok_or_else(|| "信任中心设置已在其他窗口更新，请重新打开此对话框。".to_string())?;
        if incoming_rev != current_rev {
            return Err("信任中心设置已在其他窗口更新，请重新打开此对话框。".to_string());
        }

        let mut policy = normalize_word_trust(change.get("policy"), true);
        let existing_lower: HashSet<String> = {
            let s = self.settings.lock().map_err(|_| "设置锁定失败".to_string())?;
            s.trust
                .locations
                .iter()
                .map(|item| item.path.to_lowercase())
                .collect()
        };

        for item in &mut policy.locations {
            if existing_lower.contains(&item.path.to_lowercase()) {
                continue;
            }
            if network_path(&item.path) && !policy.network_locations {
                return Err("添加网络位置前，请允许网络上的受信任位置。".to_string());
            }
            let real = fs::canonicalize(&item.path)
                .map(|p| {
                    let s = p.to_string_lossy().to_string();
                    s.strip_prefix(r"\\?\").unwrap_or(&s).to_string()
                })
                .unwrap_or_default();
            let canonical = trust_path(&real);
            let is_dir = !canonical.is_empty()
                && fs::metadata(&canonical)
                    .map(|m| m.is_dir())
                    .unwrap_or(false);
            if !is_dir {
                return Err(format!("找不到文件夹“{}”。", item.path));
            }
            if network_path(&canonical) && !policy.network_locations {
                return Err("此文件夹指向网络位置。".to_string());
            }
            item.path = canonical;
        }

        let clear_docs = change.get("clearDocuments").and_then(Value::as_bool) == Some(true);
        let (prev_trust, prev_docs) = {
            let mut s = self.settings.lock().map_err(|_| "设置锁定失败".to_string())?;
            let prev = (s.trust.clone(), s.trusted_documents.clone());
            s.trust = policy;
            if clear_docs {
                s.trusted_documents.clear();
            }
            prev
        };

        if let Err(err) = self.persist_settings().await {
            if let Ok(mut s) = self.settings.lock() {
                s.trust = prev_trust;
                s.trusted_documents = prev_docs;
            }
            return Err(err);
        }

        self.trust_revision.fetch_add(1, Ordering::SeqCst);
        let snapshot = self.trust_snapshot();
        self.broadcast("app:trust", &snapshot);
        Ok(snapshot)
    }

    pub async fn enable_trust_editing(&self, window_id: u32) -> Result<bool, String> {
        let _lock = self.trust_write_lock.lock().await;
        let (group_id, doc_snapshot) = {
            let wins = self.windows.lock().map_err(|_| "窗口锁定失败".to_string())?;
            let groups = self.groups.lock().map_err(|_| "文档组锁定失败".to_string())?;
            let Some(gid) = wins.get(&window_id).and_then(|w| w.group_id.clone()) else {
                return Ok(false);
            };
            let Some(g) = groups.get(&gid) else {
                return Ok(false);
            };
            (gid, g.document.clone())
        };

        let Some(prot_val) = doc_snapshot.get("protection").filter(|v| !v.is_null()) else {
            return Ok(false);
        };
        if prot_val.get("locked").and_then(Value::as_bool) == Some(true) {
            return Ok(false);
        }
        let filename = doc_snapshot
            .get("path")
            .and_then(Value::as_str)
            .or_else(|| doc_snapshot.get("source").and_then(Value::as_str))
            .unwrap_or("")
            .to_string();

        if !valid_document_path(&filename) || !self.is_file_allowed(&filename) {
            return Ok(false);
        }

        let path_clone = PathBuf::from(&filename);
        let (real_str, source_zone, fingerprint) = tokio::task::spawn_blocking(move || -> Result<_, String> {
            let real = fs::canonicalize(&path_clone)
                .map_err(|_| "文档已发生变化。请重新打开后启用编辑。".to_string())?;
            let real_clean = {
                let s = real.to_string_lossy().to_string();
                s.strip_prefix(r"\\?\").unwrap_or(&s).to_string()
            };
            let meta = fs::metadata(&real)
                .map_err(|_| "文档已发生变化。请重新打开后启用编辑。".to_string())?;
            if !meta.is_file() || (meta.len() as usize) > MAX_FILE_BYTES {
                return Err("文件超过可打开的大小或类型范围".to_string());
            }
            let bytes = fs::read(&real)
                .map_err(|_| "文档已发生变化。请重新打开后启用编辑。".to_string())?;
            let zone = word_zone_id(read_word_zone(&real).as_deref());
            let fp = word_trust_fingerprint(&real_clean, &bytes);
            Ok((real_clean, zone, fp))
        })
        .await
        .map_err(|e| format!("校验文件失败: {e}"))??;

        // 确认等待期间窗口未切换文档
        {
            let wins = self.windows.lock().map_err(|_| "窗口锁定失败".to_string())?;
            let groups = self.groups.lock().map_err(|_| "文档组锁定失败".to_string())?;
            let still_same = wins
                .get(&window_id)
                .and_then(|w| w.group_id.as_ref())
                .filter(|&gid| gid == &group_id)
                .and_then(|gid| groups.get(gid))
                .map(|g| g.document == doc_snapshot)
                .unwrap_or(false);
            if !still_same {
                return Ok(false);
            }
        }

        let expected_key = prot_val
            .get("fingerprint")
            .and_then(|f| f.get("key"))
            .and_then(Value::as_str)
            .unwrap_or("");
        let expected_digest = prot_val
            .get("fingerprint")
            .and_then(|f| f.get("digest"))
            .and_then(Value::as_str)
            .unwrap_or("");
        if fingerprint.key != expected_key || fingerprint.digest != expected_digest {
            return Err("文档已发生变化。请重新打开后启用编辑。".to_string());
        }

        let (current_prot, should_save_doc) = {
            let s = self.settings.lock().map_err(|_| "设置锁定失败".to_string())?;
            let current = word_open_protection(
                &s.trust,
                &filename,
                &real_str,
                source_zone,
                &fingerprint,
                &s.trusted_documents,
            )?;
            if current.as_ref().map(|c| c.locked) == Some(true) {
                return Ok(false);
            }
            let save_doc = current.as_ref().map(|c| c.reason.as_str()) != Some("fileBlock")
                && !s.trust.disable_documents
                && (s.trust.network_documents
                    || (!network_path(&filename) && !network_path(&real_str)));
            (current, save_doc)
        };
        let _ = current_prot;

        if should_save_doc {
            let prev_docs = {
                let mut s = self.settings.lock().map_err(|_| "设置锁定失败".to_string())?;
                let prev = s.trusted_documents.clone();
                s.trusted_documents.retain(|item| item.key != fingerprint.key);
                s.trusted_documents.insert(0, fingerprint);
                s.trusted_documents.truncate(512);
                prev
            };
            if let Err(err) = self.persist_settings().await {
                if let Ok(mut s) = self.settings.lock() {
                    s.trusted_documents = prev_docs;
                }
                return Err(err);
            }
        }

        let reason = prot_val
            .get("reason")
            .and_then(Value::as_str)
            .unwrap_or("");
        self.record_trust_event("已启用编辑", &filename, reason).await;
        Ok(true)
    }

    /// 读取本地文档：执行信任中心拦截与来源指纹计算，按需调用纯 Rust Word COM 离线转换为 `.docx`。
    pub async fn read_document(&self, filename: &str) -> Result<OpenedDocumentPayload, String> {
        if !valid_document_path(filename) {
            return Err("请选择 Word、RTF、ODT、PDF 或 TXT 文档。".to_string());
        }

        let fname_owned = filename.to_string();
        let (bytes, real_str, source_zone, fingerprint) =
            tokio::task::spawn_blocking(move || -> Result<_, String> {
                let real = fs::canonicalize(&fname_owned)
                    .map_err(|_| "找不到所选的本地文档。".to_string())?;
                let real_clean = {
                    let s = real.to_string_lossy().to_string();
                    s.strip_prefix(r"\\?\").unwrap_or(&s).to_string()
                };
                let meta = fs::metadata(&real)
                    .map_err(|_| "文件超过可打开的大小或类型范围".to_string())?;
                if !meta.is_file() || (meta.len() as usize) > MAX_FILE_BYTES {
                    return Err("文件超过可打开的大小或类型范围".to_string());
                }
                let data = fs::read(&real)
                    .map_err(|e| format!("读取本地文档失败: {e}"))?;
                let zone = word_zone_id(read_word_zone(&real).as_deref());
                let fp = word_trust_fingerprint(&real_clean, &data);
                Ok((data, real_clean, zone, fp))
            })
            .await
            .map_err(|e| format!("读取文件任务异常: {e}"))??;

        let protection_res = {
            let s = self.settings.lock().map_err(|_| "设置锁定失败".to_string())?;
            word_open_protection(
                &s.trust,
                filename,
                &real_str,
                source_zone,
                &fingerprint,
                &s.trusted_documents,
            )
        };

        let protection = match protection_res {
            Ok(p) => p,
            Err(err) => {
                self.record_trust_event("已阻止打开", filename, "文件类型")
                    .await;
                return Err(err);
            }
        };

        if let Some(ref prot) = protection {
            self.record_trust_event("已在受保护的视图中打开", filename, &prot.reason)
                .await;
        }

        let ext = document_extension(filename);
        let converted = WORD_IMPORT_EXTENSIONS.contains(&ext.as_str()) && ext != "pdf";
        let payload_bytes = if converted {
            let ext_clone = ext.clone();
            tokio::task::spawn_blocking(move || {
                convert_word_file(&bytes, &ext_clone, "docx", MAX_FILE_BYTES)
            })
            .await
            .map_err(|e| format!("文档格式转换任务失败: {e}"))??
        } else {
            bytes
        };

        self.allow_file(filename);
        let name = Path::new(filename)
            .file_name()
            .map(|n| n.to_string_lossy().to_string())
            .unwrap_or_else(|| filename.to_string());

        Ok(OpenedDocumentPayload {
            path: filename.to_string(),
            name,
            bytes: payload_bytes,
            source_zone,
            protection,
            converted,
        })
    }

    pub async fn remember_recent(&self, filename: &str) -> Result<Vec<RecentEntry>, String> {
        if !valid_document_path(filename) || !self.is_file_allowed(filename) {
            let list = self
                .settings
                .lock()
                .map(|s| s.recent.clone())
                .unwrap_or_default();
            return Ok(list);
        }

        let key = file_key(filename);
        let name = Path::new(filename)
            .file_name()
            .map(|n| n.to_string_lossy().to_string())
            .unwrap_or_else(|| filename.to_string());

        let recent_snapshot = {
            let mut s = self.settings.lock().map_err(|_| "设置锁定失败".to_string())?;
            let pinned = s
                .recent
                .iter()
                .find(|item| file_key(&item.path) == key)
                .map(|item| item.pinned)
                .unwrap_or(false);
            s.recent.retain(|item| file_key(&item.path) != key);
            s.recent.insert(
                0,
                RecentEntry {
                    path: filename.to_string(),
                    name,
                    date: now_iso_string(),
                    pinned,
                },
            );
            s.recent.truncate(30);
            s.recent.clone()
        };

        self.persist_settings().await?;
        self.broadcast(
            "app:recent-list",
            &serde_json::to_value(&recent_snapshot).unwrap_or(Value::Array(vec![])),
        );
        Ok(recent_snapshot)
    }

    pub async fn write_document_file(
        &self,
        window_id: u32,
        filename: &str,
        bytes: Vec<u8>,
    ) -> Result<Vec<RecentEntry>, String> {
        let ext = document_extension(filename);
        let valid_ext = SAVE_EXTENSIONS.contains(&ext.as_str()) || ext == "xps";
        if !Path::new(filename).is_absolute()
            || !valid_ext
            || !self.is_file_allowed(filename)
            || bytes.len() > MAX_FILE_BYTES
        {
            return Err("无法写入所选文档".to_string());
        }

        // 检查是否已在另一个独立文档窗口打开
        let current_gid = self
            .windows
            .lock()
            .ok()
            .and_then(|w| w.get(&window_id).and_then(|c| c.group_id.clone()));
        if let Some(owner_wid) = self.find_file_window(filename) {
            let owner_conflict = {
                let wins = self.windows.lock().map_err(|_| "窗口锁定失败".to_string())?;
                let groups = self.groups.lock().map_err(|_| "文档组锁定失败".to_string())?;
                if let Some(owner_gid) = wins.get(&owner_wid).and_then(|w| w.group_id.as_ref()) {
                    if Some(owner_gid) != current_gid.as_ref() {
                        groups
                            .get(owner_gid)
                            .and_then(|g| g.document.get("path"))
                            .and_then(Value::as_str)
                            .map(|p| !p.is_empty())
                            .unwrap_or(false)
                    } else {
                        false
                    }
                } else {
                    false
                }
            };
            if owner_conflict {
                return Err("此文件已在另一个 Word 窗口中打开".to_string());
            }
        }

        let _write_guard = self.file_write_lock.lock().await;
        let doc_val = {
            let groups = self.groups.lock().map_err(|_| "文档组锁定失败".to_string())?;
            current_gid
                .as_ref()
                .and_then(|gid| groups.get(gid))
                .map(|g| g.document.clone())
        };

        {
            let s = self.settings.lock().map_err(|_| "设置锁定失败".to_string())?;
            assert_word_trust_save(&s.trust, filename)?;
        }

        if let Some(ref d) = doc_val {
            if d.get("protection").filter(|v| !v.is_null()).is_some() {
                return Err("此文档处于受保护的视图。".to_string());
            }
        }

        let source_path = doc_val
            .as_ref()
            .and_then(|d| {
                d.get("path")
                    .and_then(Value::as_str)
                    .or_else(|| d.get("source").and_then(Value::as_str))
            })
            .filter(|p| valid_document_path(p))
            .map(PathBuf::from);
        let ole_zone = doc_val
            .as_ref()
            .map(ole_document_zone)
            .unwrap_or(-1);

        let dst_path = PathBuf::from(filename);
        let ext_clone = ext.clone();
        tokio::task::spawn_blocking(move || -> Result<(), String> {
            let zone = if ext_clone != "txt" && ext_clone != "xps" {
                let z1 = read_word_zone(&dst_path);
                let z2 = source_path.as_deref().and_then(read_word_zone);
                let z3 = word_zone_from_id(ole_zone);
                strongest_word_zone(&[z1, z2, z3])
            } else {
                None
            };

            let converted = matches!(ext_clone.as_str(), "doc" | "rtf" | "odt" | "xps");
            let output = if converted {
                convert_word_file(&bytes, "docx", &ext_clone, MAX_FILE_BYTES)?
            } else {
                bytes
            };
            atomic_write(&dst_path, &output, zone.as_deref())
        })
        .await
        .map_err(|e| format!("文档保存任务失败: {e}"))??;

        drop(_write_guard);
        if ext != "xps" {
            let _ = self.remember_recent(filename).await;
        }
        let recent = self
            .settings
            .lock()
            .map(|s| s.recent.clone())
            .unwrap_or_default();
        Ok(recent)
    }

    // ==================== AI Word 模版训练与系统模版持久化库 ====================
    fn valid_template_id(id: &str) -> bool {
        !id.is_empty()
            && id.len() <= 64
            && id
                .chars()
                .all(|c| c.is_ascii_alphanumeric() || c == '-' || c == '_')
    }

    pub fn list_system_templates(&self) -> Vec<Value> {
        let dir = self.user_data_dir.join("templates");
        let Ok(entries) = fs::read_dir(&dir) else {
            return Vec::new();
        };
        let mut items: Vec<Value> = Vec::new();
        for entry in entries.flatten() {
            let path = entry.path();
            if path.extension().and_then(|e| e.to_str()) != Some("json") {
                continue;
            }
            if let Ok(raw) = fs::read_to_string(&path) {
                if let Ok(val) = serde_json::from_str::<Value>(&raw) {
                    if val.get("id").and_then(Value::as_str).is_some()
                        && val.get("name").and_then(Value::as_str).is_some()
                    {
                        items.push(val);
                    }
                }
            }
        }
        items.sort_by(|a, b| {
            let ua = a.get("updatedAt").and_then(Value::as_str).unwrap_or("");
            let ub = b.get("updatedAt").and_then(Value::as_str).unwrap_or("");
            ub.cmp(ua)
        });
        items
    }

    pub async fn save_system_template(&self, mut tpl: Value) -> Result<Value, String> {
        let _guard = self.templates_write_lock.lock().await;
        let obj = tpl
            .as_object_mut()
            .ok_or_else(|| "无效的模版数据结构".to_string())?;

        let raw_name = obj
            .get("name")
            .and_then(Value::as_str)
            .unwrap_or("")
            .trim()
            .chars()
            .take(80)
            .collect::<String>();
        if raw_name.is_empty() {
            return Err("请输入模版名称".to_string());
        }

        let id = obj
            .get("id")
            .and_then(Value::as_str)
            .filter(|s| Self::valid_template_id(s))
            .map(ToString::to_string)
            .unwrap_or_else(|| Uuid::new_v4().to_string());

        let now = now_iso_string();
        let created_at = obj
            .get("createdAt")
            .and_then(Value::as_str)
            .filter(|s| !s.is_empty())
            .map(ToString::to_string)
            .unwrap_or_else(|| now.clone());

        obj.insert("id".to_string(), Value::String(id.clone()));
        obj.insert("name".to_string(), Value::String(raw_name));
        obj.insert("createdAt".to_string(), Value::String(created_at));
        obj.insert("updatedAt".to_string(), Value::String(now));

        let dir = self.user_data_dir.join("templates");
        let _ = fs::create_dir_all(&dir);
        let file_path = dir.join(format!("{id}.json"));
        let bytes = serde_json::to_vec_pretty(&tpl)
            .map_err(|e| format!("序列化系统模版失败: {e}"))?;
        if bytes.len() > 25 * 1024 * 1024 {
            return Err("模版体积超过上限（25MB）".to_string());
        }
        tokio::task::spawn_blocking(move || atomic_write(&file_path, &bytes, None))
            .await
            .map_err(|e| format!("保存模版失败: {e}"))??;

        let all = self.list_system_templates();
        self.broadcast("app:template-list", &json!(all));
        Ok(tpl)
    }

    pub async fn rename_system_template(
        &self,
        id: &str,
        new_name: &str,
        new_desc: Option<&str>,
    ) -> Result<Vec<Value>, String> {
        if !Self::valid_template_id(id) {
            return Err("无效的模版 ID".to_string());
        }
        let clean_name: String = new_name.trim().chars().take(80).collect();
        if clean_name.is_empty() {
            return Err("模版名称不能为空".to_string());
        }
        let _guard = self.templates_write_lock.lock().await;
        let file_path = self.user_data_dir.join("templates").join(format!("{id}.json"));
        let raw = fs::read_to_string(&file_path).map_err(|_| "未找到指定的系统模版".to_string())?;
        let mut tpl: Value =
            serde_json::from_str(&raw).map_err(|_| "系统模版文件已损坏".to_string())?;
        if let Some(obj) = tpl.as_object_mut() {
            obj.insert("name".to_string(), Value::String(clean_name));
            if let Some(desc) = new_desc {
                obj.insert(
                    "description".to_string(),
                    Value::String(desc.trim().chars().take(240).collect()),
                );
            }
            obj.insert("updatedAt".to_string(), Value::String(now_iso_string()));
        }
        let bytes = serde_json::to_vec_pretty(&tpl)
            .map_err(|e| format!("序列化系统模版失败: {e}"))?;
        tokio::task::spawn_blocking(move || atomic_write(&file_path, &bytes, None))
            .await
            .map_err(|e| format!("重命名模版失败: {e}"))??;

        let all = self.list_system_templates();
        self.broadcast("app:template-list", &json!(all));
        Ok(all)
    }

    pub async fn delete_system_template(&self, id: &str) -> Result<Vec<Value>, String> {
        if !Self::valid_template_id(id) {
            return Err("无效的模版 ID".to_string());
        }
        let _guard = self.templates_write_lock.lock().await;
        let file_path = self.user_data_dir.join("templates").join(format!("{id}.json"));
        if file_path.exists() {
            let _ = fs::remove_file(&file_path);
        }
        let all = self.list_system_templates();
        self.broadcast("app:template-list", &json!(all));
        Ok(all)
    }
}
