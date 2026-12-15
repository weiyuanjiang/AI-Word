//! 常驻 STA COM `Word.Application` 原生 SmartArt 图形渲染服务
//! （1:1 替换 `electron/smart-art-native.cjs` 与 `electron/smart-art-native.ps1`，零 PowerShell 依赖）。

use crate::word_com::{ComDispatch, IsolatedWordApp, OwnedVariant, StaComGuard};
use serde::{Deserialize, Serialize};
use serde_json::Value;
use std::collections::HashMap;
use std::sync::atomic::{AtomicBool, Ordering};
use std::sync::mpsc::{self, SyncSender};
use std::sync::Mutex;
use std::thread;
use std::time::Duration;

#[derive(Debug, Clone)]
struct CheckedNode {
    level: usize,
    text: String,
    assistant: bool,
    fill: String,
    stroke: String,
    text_fill: String,
    kind: String,
    org_layout: i32,
    size: i32,
}

#[derive(Debug, Clone)]
struct CheckedSmartArtRequest {
    layout: String,
    color: String,
    style: String,
    reverse: bool,
    width: f32,
    height: f32,
    nodes: Vec<CheckedNode>,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct SmartArtRenderResult {
    pub xml: String,
    pub reverse: bool,
}

fn is_valid_preset_id(s: &str) -> bool {
    const PREFIX: &str = "urn:microsoft.com/office/officeart/";
    if s.len() <= PREFIX.len() || s.len() > PREFIX.len() + 150 {
        return false;
    }
    if !s[..PREFIX.len()].eq_ignore_ascii_case(PREFIX) {
        return false;
    }
    s[PREFIX.len()..]
        .chars()
        .all(|c| c.is_ascii_alphanumeric() || matches!(c, '/' | '_' | '-'))
}

fn is_valid_hex6(s: &str) -> bool {
    s.len() == 7 && s.starts_with('#') && s[1..].chars().all(|c| c.is_ascii_hexdigit())
}

fn parse_rgb_int(hex: &str) -> Option<i32> {
    if !is_valid_hex6(hex) {
        return None;
    }
    let r = i32::from_str_radix(&hex[1..3], 16).ok()?;
    let g = i32::from_str_radix(&hex[3..5], 16).ok()?;
    let b = i32::from_str_radix(&hex[5..7], 16).ok()?;
    Some(r + 256 * g + 65536 * b)
}

fn validate_request(raw: &Value) -> Option<CheckedSmartArtRequest> {
    let obj = raw.as_object()?;
    let layout = obj.get("layout")?.as_str()?;
    if !is_valid_preset_id(layout) {
        return None;
    }
    let width = obj.get("width")?.as_f64()? as f32;
    let height = obj.get("height")?.as_f64()? as f32;
    if !width.is_finite()
        || !height.is_finite()
        || !(12.0..=3200.0).contains(&width)
        || !(12.0..=3200.0).contains(&height)
    {
        return None;
    }

    let raw_nodes = obj.get("nodes")?.as_array()?;
    if raw_nodes.is_empty() || raw_nodes.len() > 150 {
        return None;
    }

    let mut text_size = 0usize;
    let mut prev_level: isize = -1;
    let mut nodes = Vec::with_capacity(raw_nodes.len());

    for item in raw_nodes {
        let nobj = item.as_object()?;
        let level_i64 = nobj.get("level")?.as_i64()?;
        if !(0..=20).contains(&level_i64) || (level_i64 as isize) > prev_level + 1 {
            return None;
        }
        let text = nobj.get("text")?.as_str()?;
        if text.len() > 32767 {
            return None;
        }
        prev_level = level_i64 as isize;
        text_size += text.len();
        if text_size > 120_000 {
            return None;
        }

        let fill = nobj
            .get("fill")
            .and_then(Value::as_str)
            .filter(|s| is_valid_hex6(s))
            .unwrap_or("")
            .to_string();
        let stroke = nobj
            .get("stroke")
            .and_then(Value::as_str)
            .filter(|s| is_valid_hex6(s))
            .unwrap_or("")
            .to_string();
        let text_fill = nobj
            .get("textFill")
            .and_then(Value::as_str)
            .filter(|s| is_valid_hex6(s))
            .unwrap_or("")
            .to_string();
        let kind = nobj
            .get("kind")
            .and_then(Value::as_str)
            .filter(|k| matches!(*k, "rect" | "roundRect" | "ellipse" | "diamond"))
            .unwrap_or("")
            .to_string();
        let org_layout = nobj
            .get("orgLayout")
            .and_then(Value::as_i64)
            .filter(|v| (1..=4).contains(v))
            .unwrap_or(0) as i32;
        let size = nobj
            .get("size")
            .and_then(Value::as_f64)
            .map(|v| (v.trunc() as i32).clamp(-4, 4))
            .unwrap_or(0);

        nodes.push(CheckedNode {
            level: level_i64 as usize,
            text: text.to_string(),
            assistant: nobj.get("assistant").and_then(Value::as_bool) == Some(true),
            fill,
            stroke,
            text_fill,
            kind,
            org_layout,
            size,
        });
    }

    let color = obj
        .get("color")
        .and_then(Value::as_str)
        .filter(|s| is_valid_preset_id(s))
        .unwrap_or("")
        .to_string();
    let style = obj
        .get("style")
        .and_then(Value::as_str)
        .filter(|s| is_valid_preset_id(s))
        .unwrap_or("")
        .to_string();
    let reverse = obj.get("reverse").and_then(Value::as_bool) == Some(true);

    Some(CheckedSmartArtRequest {
        layout: layout.to_string(),
        color,
        style,
        reverse,
        width,
        height,
        nodes,
    })
}

fn collect_id_map(collection: &ComDispatch) -> HashMap<String, ComDispatch> {
    let mut map = HashMap::new();
    let count = collection
        .get("Count")
        .ok()
        .and_then(|v| v.as_i32())
        .unwrap_or(0);
    for idx in 1..=count {
        if let Ok(item_var) = collection.call("Item", &[OwnedVariant::from_i32(idx)]) {
            if let Some(item) = item_var.as_dispatch() {
                if let Ok(id_var) = item.get("Id") {
                    if let Some(id) = id_var.as_string() {
                        if !id.is_empty() {
                            map.entry(id).or_insert(item);
                        }
                    }
                }
            }
        }
    }
    map
}

struct SmartArtComContext {
    word: IsolatedWordApp,
    inventory_doc: ComDispatch,
    layouts: HashMap<String, ComDispatch>,
    colors: HashMap<String, ComDispatch>,
    styles: HashMap<String, ComDispatch>,
}

impl SmartArtComContext {
    fn init() -> Result<Self, String> {
        let word = IsolatedWordApp::spawn_isolated()?;
        let docs = word
            .app
            .get("Documents")?
            .as_dispatch()
            .ok_or_else(|| "Documents unavailable".to_string())?;
        let inventory_doc = docs
            .call("Add", &[])?
            .as_dispatch()
            .ok_or_else(|| "Inventory doc unavailable".to_string())?;
        let layouts = word
            .app
            .get("SmartArtLayouts")?
            .as_dispatch()
            .map(|c| collect_id_map(&c))
            .unwrap_or_default();
        let colors = word
            .app
            .get("SmartArtColors")?
            .as_dispatch()
            .map(|c| collect_id_map(&c))
            .unwrap_or_default();
        let styles = word
            .app
            .get("SmartArtQuickStyles")?
            .as_dispatch()
            .map(|c| collect_id_map(&c))
            .unwrap_or_default();

        Ok(Self {
            word,
            inventory_doc,
            layouts,
            colors,
            styles,
        })
    }

    fn render(&self, req: &CheckedSmartArtRequest) -> Result<SmartArtRenderResult, String> {
        let layout_obj = self
            .layouts
            .get(&req.layout)
            .ok_or_else(|| "Layout unavailable.".to_string())?;
        let docs = self
            .word
            .app
            .get("Documents")?
            .as_dispatch()
            .ok_or_else(|| "Documents unavailable".to_string())?;
        let doc = docs
            .call("Add", &[])?
            .as_dispatch()
            .ok_or_else(|| "Add doc failed".to_string())?;

        let result = (|| -> Result<SmartArtRenderResult, String> {
            let _ = doc.call("SetCompatibilityMode", &[OwnedVariant::from_i32(15)]);
            let shapes = doc
                .get("Shapes")?
                .as_dispatch()
                .ok_or_else(|| "Shapes unavailable".to_string())?;
            let w_pt = req.width * 0.75;
            let h_pt = req.height * 0.75;
            let shape = shapes
                .call(
                    "AddSmartArt",
                    &[
                        OwnedVariant::from_dispatch(&layout_obj.0),
                        OwnedVariant::from_f32(60.0),
                        OwnedVariant::from_f32(60.0),
                        OwnedVariant::from_f32(w_pt),
                        OwnedVariant::from_f32(h_pt),
                    ],
                )?
                .as_dispatch()
                .ok_or_else(|| "AddSmartArt failed".to_string())?;

            let graphic = shape
                .get("SmartArt")?
                .as_dispatch()
                .ok_or_else(|| "SmartArt missing".to_string())?;
            let root = graphic
                .get("Nodes")?
                .as_dispatch()
                .ok_or_else(|| "Nodes missing".to_string())?;

            // 清理默认占位节点，仅保留 1 个空根节点
            loop {
                let cnt = root.get("Count")?.as_i32().unwrap_or(0);
                if cnt <= 1 {
                    break;
                }
                if let Some(last) = root.call("Item", &[OwnedVariant::from_i32(cnt)])?.as_dispatch()
                {
                    let _ = last.call("Delete", &[]);
                }
                let next_cnt = root.get("Count")?.as_i32().unwrap_or(0);
                if next_cnt >= cnt {
                    return Err("Default placeholders cannot be resized.".to_string());
                }
            }

            if root.get("Count")?.as_i32().unwrap_or(0) > 0 {
                if let Some(first) = root.call("Item", &[OwnedVariant::from_i32(1)])?.as_dispatch() {
                    if let Some(children) = first.get("Nodes")?.as_dispatch() {
                        loop {
                            let c_cnt = children.get("Count")?.as_i32().unwrap_or(0);
                            if c_cnt <= 0 {
                                break;
                            }
                            if let Some(ch) = children
                                .call("Item", &[OwnedVariant::from_i32(c_cnt)])?
                                .as_dispatch()
                            {
                                let _ = ch.call("Delete", &[]);
                            }
                            let next_c = children.get("Count")?.as_i32().unwrap_or(0);
                            if next_c >= c_cnt {
                                return Err("Default children cannot be resized.".to_string());
                            }
                        }
                    }
                }
            }

            let mut stack: Vec<ComDispatch> = Vec::new();
            for entry in &req.nodes {
                if entry.level > stack.len() {
                    return Err("Invalid hierarchy.".to_string());
                }
                let node = if entry.level == 0 {
                    let root_cnt = root.get("Count")?.as_i32().unwrap_or(0);
                    if stack.is_empty() && root_cnt == 1 {
                        root.call("Item", &[OwnedVariant::from_i32(1)])?
                            .as_dispatch()
                            .ok_or_else(|| "Root node missing".to_string())?
                    } else {
                        root.call("Add", &[])?
                            .as_dispatch()
                            .ok_or_else(|| "Root Add failed".to_string())?
                    }
                } else {
                    let parent = &stack[entry.level - 1];
                    if entry.assistant {
                        parent
                            .call(
                                "AddNode",
                                &[OwnedVariant::from_i32(5), OwnedVariant::from_i32(2)],
                            )?
                            .as_dispatch()
                            .ok_or_else(|| "Assistant AddNode failed".to_string())?
                    } else {
                        let p_nodes = parent
                            .get("Nodes")?
                            .as_dispatch()
                            .ok_or_else(|| "Parent Nodes missing".to_string())?;
                        p_nodes
                            .call("Add", &[])?
                            .as_dispatch()
                            .ok_or_else(|| "Child Add failed".to_string())?
                    }
                };

                while stack.len() > entry.level {
                    stack.pop();
                }
                stack.push(node.clone());

                if let Some(tf2) = node.get("TextFrame2").ok().and_then(|v| v.as_dispatch()) {
                    if let Some(tr) = tf2.get("TextRange").ok().and_then(|v| v.as_dispatch()) {
                        let cr_text = entry.text.replace('\n', "\r");
                        let _ = tr.put("Text", OwnedVariant::from_str(&cr_text));
                    }
                }
            }

            if !req.color.is_empty() {
                if let Some(c_obj) = self.colors.get(&req.color) {
                    let _ = graphic.put("Color", OwnedVariant::from_dispatch(&c_obj.0));
                }
            }
            if !req.style.is_empty() {
                if let Some(s_obj) = self.styles.get(&req.style) {
                    let _ = graphic.put("QuickStyle", OwnedVariant::from_dispatch(&s_obj.0));
                }
            }

            let mut reverse_applied = false;
            if req.reverse {
                if graphic.put("Reverse", OwnedVariant::from_i32(-1)).is_ok() {
                    reverse_applied = graphic
                        .get("Reverse")
                        .ok()
                        .and_then(|v| v.as_i32())
                        .unwrap_or(0)
                        == -1;
                }
            }

            let all_nodes = graphic
                .get("AllNodes")?
                .as_dispatch()
                .ok_or_else(|| "AllNodes missing".to_string())?;
            let all_count = all_nodes.get("Count")?.as_i32().unwrap_or(0) as usize;
            if all_count != req.nodes.len() {
                return Err("Word changed the number of semantic nodes.".to_string());
            }

            for (i, entry) in req.nodes.iter().enumerate() {
                let Some(node) = all_nodes
                    .call("Item", &[OwnedVariant::from_i32((i + 1) as i32)])?
                    .as_dispatch()
                else {
                    continue;
                };

                if entry.org_layout != 0 {
                    let _ = node.put("OrgChartLayout", OwnedVariant::from_i32(entry.org_layout));
                }
                if entry.size > 0 {
                    for _ in 0..entry.size {
                        let _ = node.call("Larger", &[]);
                    }
                } else if entry.size < 0 {
                    for _ in 0..(-entry.size) {
                        let _ = node.call("Smaller", &[]);
                    }
                }

                if let Some(rgb) = parse_rgb_int(&entry.text_fill) {
                    if let Some(font_fill) = node
                        .get("TextFrame2")
                        .ok()
                        .and_then(|v| v.as_dispatch())
                        .and_then(|tf| tf.get("TextRange").ok()?.as_dispatch())
                        .and_then(|tr| tr.get("Font").ok()?.as_dispatch())
                        .and_then(|f| f.get("Fill").ok()?.as_dispatch())
                    {
                        let _ = font_fill.call("Solid", &[]);
                        if let Some(fore) = font_fill.get("ForeColor").ok().and_then(|v| v.as_dispatch())
                        {
                            let _ = fore.put("RGB", OwnedVariant::from_i32(rgb));
                        }
                    }
                }

                if let Some(node_shapes) = node.get("Shapes").ok().and_then(|v| v.as_dispatch()) {
                    let s_cnt = node_shapes.get("Count").ok().and_then(|v| v.as_i32()).unwrap_or(0);
                    let shape_kind_code = match entry.kind.as_str() {
                        "rect" => Some(1),
                        "roundRect" => Some(5),
                        "ellipse" => Some(9),
                        "diamond" => Some(4),
                        _ => None,
                    };
                    let fill_rgb = parse_rgb_int(&entry.fill);
                    let stroke_rgb = parse_rgb_int(&entry.stroke);

                    for j in 1..=s_cnt {
                        if let Some(item) = node_shapes
                            .call("Item", &[OwnedVariant::from_i32(j)])
                            .ok()
                            .and_then(|v| v.as_dispatch())
                        {
                            if let Some(code) = shape_kind_code {
                                let _ = item.put("AutoShapeType", OwnedVariant::from_i32(code));
                            }
                            if let Some(rgb) = fill_rgb {
                                if let Some(fill) = item.get("Fill").ok().and_then(|v| v.as_dispatch()) {
                                    let _ = fill.call("Solid", &[]);
                                    if let Some(fore) =
                                        fill.get("ForeColor").ok().and_then(|v| v.as_dispatch())
                                    {
                                        let _ = fore.put("RGB", OwnedVariant::from_i32(rgb));
                                    }
                                }
                            }
                            if let Some(rgb) = stroke_rgb {
                                if let Some(line) = item.get("Line").ok().and_then(|v| v.as_dispatch()) {
                                    if let Some(fore) =
                                        line.get("ForeColor").ok().and_then(|v| v.as_dispatch())
                                    {
                                        let _ = fore.put("RGB", OwnedVariant::from_i32(rgb));
                                    }
                                }
                            }
                        }
                    }
                }
            }

            let _ = shape.put("Width", OwnedVariant::from_f32(w_pt));
            let _ = shape.put("Height", OwnedVariant::from_f32(h_pt));
            let xml = doc
                .get("Content")?
                .as_dispatch()
                .ok_or_else(|| "Content missing".to_string())?
                .get("WordOpenXML")?
                .as_string()
                .ok_or_else(|| "WordOpenXML missing".to_string())?;

            Ok(SmartArtRenderResult {
                xml,
                reverse: reverse_applied,
            })
        })();

        let _ = doc.call("Close", &[OwnedVariant::from_i32(0)]);
        result
    }
}

impl Drop for SmartArtComContext {
    fn drop(&mut self) {
        let _ = self
            .inventory_doc
            .call("Close", &[OwnedVariant::from_i32(0)]);
    }
}

enum WorkerCommand {
    Render {
        req: CheckedSmartArtRequest,
        reply: mpsc::Sender<Result<SmartArtRenderResult, String>>,
    },
    Shutdown,
}

/// 线程安全的原生 SmartArt 渲染管理器。
pub struct NativeSmartArtEngine {
    disabled: AtomicBool,
    sender: Mutex<Option<SyncSender<WorkerCommand>>>,
}

impl NativeSmartArtEngine {
    pub fn new() -> Self {
        Self {
            disabled: AtomicBool::new(false),
            sender: Mutex::new(None),
        }
    }

    fn ensure_worker(&self) -> Option<SyncSender<WorkerCommand>> {
        let mut guard = self.sender.lock().ok()?;
        if let Some(tx) = guard.as_ref() {
            return Some(tx.clone());
        }
        let (tx, rx) = mpsc::sync_channel::<WorkerCommand>(12);
        thread::Builder::new()
            .name("ai-word-smartart-com".to_string())
            .spawn(move || {
                let Ok(_com) = StaComGuard::init() else {
                    return;
                };
                let mut ctx: Option<SmartArtComContext> = None;
                while let Ok(cmd) = rx.recv() {
                    match cmd {
                        WorkerCommand::Shutdown => break,
                        WorkerCommand::Render { req, reply } => {
                            if ctx.is_none() {
                                match SmartArtComContext::init() {
                                    Ok(c) => ctx = Some(c),
                                    Err(e) => {
                                        let _ = reply.send(Err(e));
                                        continue;
                                    }
                                }
                            }
                            if let Some(c) = ctx.as_ref() {
                                let _ = reply.send(c.render(&req));
                            }
                        }
                    }
                }
            })
            .ok()?;
        *guard = Some(tx.clone());
        Some(tx)
    }

    pub fn render(&self, raw_model: &Value) -> Option<SmartArtRenderResult> {
        if self.disabled.load(Ordering::Relaxed) {
            return None;
        }
        let req = validate_request(raw_model)?;
        let tx = self.ensure_worker()?;
        let (reply_tx, reply_rx) = mpsc::channel();
        tx.try_send(WorkerCommand::Render {
            req,
            reply: reply_tx,
        })
        .ok()?;

        match reply_rx.recv_timeout(Duration::from_secs(25)) {
            Ok(Ok(res)) if !res.xml.is_empty() => Some(res),
            Ok(Err(err)) => {
                if err.contains("Isolated Word unavailable")
                    || err.contains("未安装 Microsoft Word")
                    || err.contains("Invalid class string")
                {
                    self.disabled.store(true, Ordering::Relaxed);
                }
                None
            }
            _ => None,
        }
    }

    pub fn stop(&self) {
        if let Ok(mut guard) = self.sender.lock() {
            if let Some(tx) = guard.take() {
                let _ = tx.send(WorkerCommand::Shutdown);
            }
        }
    }
}
