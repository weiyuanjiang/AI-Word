//! OLE 嵌入 Excel 工作表本地外部会话管理器（1:1 对应 `electron/ole-sessions.cjs`）。

use crate::dialogs_shell::pick_open_file;
use crate::zone_ads::{
    open_installed_word, read_word_zone, strongest_word_zone, word_zone_from_id, word_zone_id,
    write_word_zone,
};
use ai_word_core::trust_policy::sha256_hex;
use ai_word_core::workbook_guard::{
    edit_word_package, extract_edited_worksheet, extract_ole_worksheet_from_attrs,
    find_ole_drawing_attrs, validate_workbook, MAX_WORKBOOK_BYTES,
};
use serde_json::Value;
use std::collections::HashMap;
use std::fs::{self, OpenOptions};
use std::io::Write;
use std::path::{Path, PathBuf};
use std::sync::Mutex;
use uuid::Uuid;

pub struct PickedWorksheet {
    pub bytes: Vec<u8>,
    pub zone: i32,
}

#[derive(Debug, Clone)]
struct ActiveOleSession {
    token: String,
    group_id: String,
    object_id: String,
    workbook_hash: String,
    original_docx_hash: String,
    directory: PathBuf,
    filename: PathBuf,
}

pub struct OleSessionManager {
    active: Mutex<HashMap<u32, ActiveOleSession>>,
}

impl OleSessionManager {
    pub fn new() -> Self {
        Self {
            active: Mutex::new(HashMap::new()),
        }
    }

    fn read_checked_local_file(filename: &Path) -> Result<Vec<u8>, String> {
        let meta = fs::metadata(filename)
            .map_err(|_| "嵌入编辑文件超过可处理的大小".to_string())?;
        if !meta.is_file() || (meta.len() as usize) > MAX_WORKBOOK_BYTES {
            return Err("嵌入编辑文件超过可处理的大小".to_string());
        }
        let real = fs::canonicalize(filename)
            .map_err(|_| "嵌入编辑文件的位置已更改".to_string())?;
        let abs = std::path::absolute(filename).unwrap_or_else(|_| filename.to_path_buf());
        let strip_verbatim = |p: &Path| -> String {
            let s = p.to_string_lossy();
            s.strip_prefix(r"\\?\").unwrap_or(&s).to_lowercase()
        };
        if strip_verbatim(&real) != strip_verbatim(&abs) {
            return Err("嵌入编辑文件的位置已更改".to_string());
        }
        fs::read(filename).map_err(|e| format!("读取嵌入编辑文件失败: {e}"))
    }

    fn remove_scratch(directory: &Path, filename: &Path) {
        let _ = fs::remove_file(filename);
        let _ = fs::remove_dir(directory);
    }

    /// 打开系统文件对话框选取 `.xlsx` 工作簿并封装为可嵌入的 Word 部件包。
    pub fn pick_worksheet(&self, parent_hwnd: Option<isize>) -> Result<Option<PickedWorksheet>, String> {
        let Some(chosen) = pick_open_file(
            parent_hwnd,
            "插入 Microsoft Excel 工作表",
            None,
            &[("Excel 工作簿", &["xlsx"])],
        ) else {
            return Ok(None);
        };

        let is_xlsx = chosen
            .extension()
            .and_then(|e| e.to_str())
            .map(|e| e.eq_ignore_ascii_case("xlsx"))
            .unwrap_or(false);
        if !is_xlsx {
            return Err("请选择 Excel 工作簿 (*.xlsx)".to_string());
        }

        let raw = validate_workbook(&Self::read_checked_local_file(&chosen)?)?;
        let zone = word_zone_id(read_word_zone(&chosen).as_deref());
        Ok(Some(PickedWorksheet {
            bytes: edit_word_package(&raw, None, None, false),
            zone,
        }))
    }

    /// 启动针对当前文档中某个嵌入 `Excel.Sheet.12` 对象的外部 Word 编辑会话。
    pub fn begin(
        &self,
        window_id: u32,
        group_id: &str,
        document: &Value,
        object_id: &str,
        allowed_source_path: Option<&Path>,
    ) -> Result<String, String> {
        {
            let guard = self.active.lock().map_err(|_| "内部状态锁定失败".to_string())?;
            if guard.contains_key(&window_id) {
                return Err("请先结束当前的嵌入对象编辑".to_string());
            }
        }

        let attrs = find_ole_drawing_attrs(document, object_id)
            .ok_or_else(|| "仅嵌入的 Excel 工作表可进行此项编辑".to_string())?;
        let raw_wb = validate_workbook(&extract_ole_worksheet_from_attrs(attrs)?)?;
        let workbook_hash = sha256_hex(&raw_wb);
        let token = Uuid::new_v4().to_string();

        let directory = std::env::temp_dir().join(format!("word-ole-{}", Uuid::new_v4()));
        fs::create_dir_all(&directory).map_err(|e| format!("无法创建临时编辑目录: {e}"))?;
        let filename = directory.join("工作表对象编辑.docx");

        let width = attrs.get("width").and_then(Value::as_f64);
        let height = attrs.get("height").and_then(Value::as_f64);
        let scratch = edit_word_package(&raw_wb, width, height, true);
        let original_docx_hash = sha256_hex(&scratch);

        let setup_res = (|| -> Result<(), String> {
            let mut file = OpenOptions::new()
                .write(true)
                .create_new(true)
                .open(&filename)
                .map_err(|e| format!("无法写入临时编辑文档: {e}"))?;
            file.write_all(&scratch)
                .map_err(|e| format!("无法写入临时编辑文档: {e}"))?;
            drop(file);

            let doc_source_zone = document
                .get("sourceZone")
                .and_then(Value::as_i64)
                .map(|z| z as i32)
                .unwrap_or(-1);
            let ole_zone = attrs
                .get("oleZone")
                .and_then(Value::as_i64)
                .map(|z| z as i32)
                .unwrap_or(-1);
            let file_zone = allowed_source_path.and_then(read_word_zone);
            let strongest = strongest_word_zone(&[
                file_zone,
                word_zone_from_id(doc_source_zone),
                word_zone_from_id(ole_zone),
            ]);
            write_word_zone(&filename, strongest.as_deref());

            open_installed_word(&filename)?;
            Ok(())
        })();

        if let Err(err) = setup_res {
            Self::remove_scratch(&directory, &filename);
            return Err(err);
        }

        let mut guard = self.active.lock().map_err(|_| "内部状态锁定失败".to_string())?;
        guard.insert(
            window_id,
            ActiveOleSession {
                token: token.clone(),
                group_id: group_id.to_string(),
                object_id: object_id.to_string(),
                workbook_hash,
                original_docx_hash,
                directory,
                filename,
            },
        );
        Ok(token)
    }

    /// 清理指定窗口的 OLE 会话及临时文件。
    pub fn clear(&self, window_id: u32, expected_token: Option<&str>) {
        let removed = if let Ok(mut guard) = self.active.lock() {
            if let Some(existing) = guard.get(&window_id) {
                if expected_token.is_none() || expected_token == Some(existing.token.as_str()) {
                    guard.remove(&window_id)
                } else {
                    None
                }
            } else {
                None
            }
        } else {
            None
        };
        if let Some(sess) = removed {
            Self::remove_scratch(&sess.directory, &sess.filename);
        }
    }

    /// 完成外部编辑：检测 `~$` Word 锁文件、比对原工作簿哈希并提取更新后的 `.docx` 宿主包。
    pub fn finish(
        &self,
        window_id: u32,
        token: &str,
        current_group_id: &str,
        current_document: &Value,
    ) -> Result<Option<Vec<u8>>, String> {
        let session = {
            let guard = self.active.lock().map_err(|_| "内部状态锁定失败".to_string())?;
            guard
                .get(&window_id)
                .filter(|s| s.token == token && s.group_id == current_group_id)
                .cloned()
                .ok_or_else(|| "嵌入编辑会话已结束".to_string())?
        };

        let entries = fs::read_dir(&session.directory)
            .map_err(|_| "嵌入编辑会话已结束".to_string())?;
        for entry in entries.flatten() {
            if entry
                .file_name()
                .to_string_lossy()
                .starts_with("~$")
            {
                return Err("请先在 Microsoft Word 中保存并关闭临时文档".to_string());
            }
        }

        let saved_docx = Self::read_checked_local_file(&session.filename)?;
        let attrs = find_ole_drawing_attrs(current_document, &session.object_id)
            .ok_or_else(|| "此嵌入对象已被修改，请重新打开编辑".to_string())?;
        let current_wb_hash = sha256_hex(&extract_ole_worksheet_from_attrs(attrs)?);
        if current_wb_hash != session.workbook_hash {
            return Err("此嵌入对象已被修改，请重新打开编辑".to_string());
        }

        let saved_hash = sha256_hex(&saved_docx);
        if saved_hash == session.original_docx_hash {
            self.clear(window_id, Some(token));
            return Ok(None);
        }
        let edited_wb = extract_edited_worksheet(&saved_docx)?;
        if sha256_hex(&edited_wb) == session.workbook_hash {
            self.clear(window_id, Some(token));
            return Ok(None);
        }

        self.clear(window_id, Some(token));
        Ok(Some(saved_docx))
    }
}
