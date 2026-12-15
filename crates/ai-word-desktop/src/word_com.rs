//! 纯 Rust STA COM `IDispatch` 自动化引擎（直接驱动本机 Microsoft Word，彻底消除全部 PowerShell 脚本进程）：
//! 1. `convert_word_file` — 替代 `electron/word-conversion.cjs`（`.doc`/`.rtf`/`.odt`/`.pdf` <-> `.docx`/`.xps`）；
//! 2. `read_word_layout` — 替代 `electron/word-layout.cjs`（Word 原生重分页固定版式 PDF 预览）；
//! 3. `read_word_synonyms` — 替代 `electron/word-thesaurus.cjs`（本机 Word 同义词库 `SynonymInfo` 查询）。

use std::collections::HashSet;
use std::fs::{self, OpenOptions};
use std::io::Write;
use std::mem::ManuallyDrop;
use std::path::Path;
use std::ptr::null_mut;
use uuid::Uuid;
use windows::core::{BSTR, GUID, HRESULT, PCWSTR};
use windows::Win32::System::Com::{
    CLSIDFromProgID, CoCreateInstance, CoInitializeEx, CoUninitialize, IDispatch, CLSCTX_LOCAL_SERVER,
    COINIT_APARTMENTTHREADED, DISPATCH_FLAGS, DISPATCH_METHOD, DISPATCH_PROPERTYGET,
    DISPATCH_PROPERTYPUT, DISPPARAMS,
};
use windows::Win32::System::Ole::{SafeArrayGetElement, SafeArrayGetLBound, SafeArrayGetUBound};
use windows::Win32::System::Variant::{
    VariantClear, VariantInit, VARIANT, VT_ARRAY, VT_BOOL, VT_BSTR, VT_DISPATCH, VT_EMPTY, VT_I4,
    VT_R4, VT_R8, VT_VARIANT,
};

const LOCALE_USER_DEFAULT: u32 = 0x0400;
const DISPID_PROPERTYPUT: i32 = -3;

pub const WORD_IMPORT_EXTENSIONS: &[&str] = &["doc", "rtf", "odt", "pdf"];

pub fn word_save_format_code(ext: &str) -> Option<i32> {
    match ext.to_ascii_lowercase().as_str() {
        "docx" => Some(16),
        "doc" => Some(0),
        "rtf" => Some(6),
        "odt" => Some(23),
        "xps" => Some(18),
        _ => None,
    }
}

/// 当前线程 STA COM 初始化守卫。
pub struct StaComGuard {
    should_uninit: bool,
}

impl StaComGuard {
    pub fn init() -> Result<Self, String> {
        let hr = unsafe { CoInitializeEx(None, COINIT_APARTMENTTHREADED) };
        if hr.is_ok() {
            Ok(Self {
                should_uninit: true,
            })
        } else {
            Err(format!("无法初始化 Windows COM 环境: {hr:?}"))
        }
    }
}

impl Drop for StaComGuard {
    fn drop(&mut self) {
        if self.should_uninit {
            unsafe {
                CoUninitialize();
            }
        }
    }
}

/// 安全封装的 COM `VARIANT` 值（析构时自动调用 `VariantClear`）。
pub struct OwnedVariant(pub VARIANT);

#[allow(dead_code)]
impl OwnedVariant {
    pub fn empty() -> Self {
        let v = unsafe { VariantInit() };
        Self(v)
    }

    pub fn from_i32(val: i32) -> Self {
        let mut v = unsafe { VariantInit() };
        unsafe {
            (*v.Anonymous.Anonymous).vt = VT_I4;
            (*v.Anonymous.Anonymous).Anonymous.lVal = val;
        }
        Self(v)
    }

    pub fn from_f32(val: f32) -> Self {
        let mut v = unsafe { VariantInit() };
        unsafe {
            (*v.Anonymous.Anonymous).vt = VT_R4;
            (*v.Anonymous.Anonymous).Anonymous.fltVal = val;
        }
        Self(v)
    }

    pub fn from_f64(val: f64) -> Self {
        let mut v = unsafe { VariantInit() };
        unsafe {
            (*v.Anonymous.Anonymous).vt = VT_R8;
            (*v.Anonymous.Anonymous).Anonymous.dblVal = val;
        }
        Self(v)
    }

    pub fn from_bool(val: bool) -> Self {
        let mut v = unsafe { VariantInit() };
        unsafe {
            (*v.Anonymous.Anonymous).vt = VT_BOOL;
            (*v.Anonymous.Anonymous).Anonymous.boolVal = val.into();
        }
        Self(v)
    }

    pub fn from_str(val: &str) -> Self {
        let mut v = unsafe { VariantInit() };
        let bstr = BSTR::from(val);
        unsafe {
            (*v.Anonymous.Anonymous).vt = VT_BSTR;
            (*v.Anonymous.Anonymous).Anonymous.bstrVal = ManuallyDrop::new(bstr);
        }
        Self(v)
    }

    pub fn from_dispatch(disp: &IDispatch) -> Self {
        let mut v = unsafe { VariantInit() };
        unsafe {
            (*v.Anonymous.Anonymous).vt = VT_DISPATCH;
            (*v.Anonymous.Anonymous).Anonymous.pdispVal = ManuallyDrop::new(Some(disp.clone()));
        }
        Self(v)
    }

    pub fn as_i32(&self) -> Option<i32> {
        unsafe {
            let inner = &*self.0.Anonymous.Anonymous;
            if inner.vt == VT_I4 {
                Some(inner.Anonymous.lVal)
            } else if inner.vt == VT_BOOL {
                Some(if inner.Anonymous.boolVal.as_bool() {
                    -1
                } else {
                    0
                })
            } else {
                None
            }
        }
    }

    pub fn as_bool(&self) -> Option<bool> {
        unsafe {
            let inner = &*self.0.Anonymous.Anonymous;
            if inner.vt == VT_BOOL {
                Some(inner.Anonymous.boolVal.as_bool())
            } else if inner.vt == VT_I4 {
                Some(inner.Anonymous.lVal != 0)
            } else {
                None
            }
        }
    }

    pub fn as_string(&self) -> Option<String> {
        unsafe {
            let inner = &*self.0.Anonymous.Anonymous;
            if inner.vt == VT_BSTR {
                Some(inner.Anonymous.bstrVal.to_string())
            } else {
                None
            }
        }
    }

    pub fn as_dispatch(&self) -> Option<ComDispatch> {
        unsafe {
            let inner = &*self.0.Anonymous.Anonymous;
            if inner.vt == VT_DISPATCH {
                (*inner.Anonymous.pdispVal).clone().map(ComDispatch)
            } else {
                None
            }
        }
    }

    pub fn as_string_vec(&self) -> Vec<String> {
        unsafe {
            let inner = &*self.0.Anonymous.Anonymous;
            let vt = inner.vt.0;
            if (vt & VT_ARRAY.0) == 0 {
                if let Some(s) = self.as_string() {
                    return vec![s];
                }
                return Vec::new();
            }
            let psa = inner.Anonymous.parray;
            if psa.is_null() {
                return Vec::new();
            }
            let Ok(lower) = SafeArrayGetLBound(psa, 1) else {
                return Vec::new();
            };
            let Ok(upper) = SafeArrayGetUBound(psa, 1) else {
                return Vec::new();
            };
            let elem_vt = vt & !VT_ARRAY.0;
            let mut out = Vec::new();
            for idx in lower..=upper {
                if elem_vt == VT_VARIANT.0 {
                    let mut elem = VariantInit();
                    if SafeArrayGetElement(psa, &idx, (&mut elem as *mut VARIANT).cast()).is_ok() {
                        let wrapped = OwnedVariant(elem);
                        if let Some(s) = wrapped.as_string() {
                            out.push(s);
                        }
                    }
                } else if elem_vt == VT_BSTR.0 {
                    let mut bstr = BSTR::new();
                    if SafeArrayGetElement(psa, &idx, (&mut bstr as *mut BSTR).cast()).is_ok() {
                        out.push(bstr.to_string());
                    }
                }
            }
            out
        }
    }
}

impl Drop for OwnedVariant {
    fn drop(&mut self) {
        unsafe {
            if (*self.0.Anonymous.Anonymous).vt != VT_EMPTY {
                let _ = VariantClear(&mut self.0);
            }
        }
    }
}

/// 面向自动化调用的轻量 `IDispatch` 包装器。
#[derive(Clone)]
pub struct ComDispatch(pub IDispatch);

impl ComDispatch {
    pub fn create_local_server(prog_id: &str) -> Result<Self, String> {
        let wide: Vec<u16> = prog_id.encode_utf16().chain(std::iter::once(0)).collect();
        unsafe {
            let clsid: GUID = CLSIDFromProgID(PCWSTR(wide.as_ptr()))
                .map_err(|_| "本机未安装 Microsoft Word COM 组件".to_string())?;
            let disp: IDispatch = CoCreateInstance(&clsid, None, CLSCTX_LOCAL_SERVER)
                .map_err(|e| format!("无法启动 Microsoft Word 自动化实例: {e}"))?;
            Ok(Self(disp))
        }
    }

    fn disp_id(&self, name: &str) -> Result<i32, String> {
        let wide: Vec<u16> = name.encode_utf16().chain(std::iter::once(0)).collect();
        let names = [PCWSTR(wide.as_ptr())];
        let mut dispid = 0i32;
        unsafe {
            self.0
                .GetIDsOfNames(
                    &GUID::zeroed(),
                    names.as_ptr(),
                    1,
                    LOCALE_USER_DEFAULT,
                    &mut dispid,
                )
                .map_err(|e| format!("Word COM 成员不存在 ({name}): {e}"))?;
        }
        Ok(dispid)
    }

    fn invoke_raw(
        &self,
        name: &str,
        flags: DISPATCH_FLAGS,
        args: &[OwnedVariant],
    ) -> Result<OwnedVariant, String> {
        let dispid = self.disp_id(name)?;
        // IDispatch::Invoke 要求 rgvarg 中的参数按逆序排列（最后一个参数位于索引 0）
        let mut rev_raw: Vec<VARIANT> = args.iter().rev().map(|v| v.0.clone()).collect();
        let mut prop_put_id = DISPID_PROPERTYPUT;

        let is_put = (flags.0 & DISPATCH_PROPERTYPUT.0) != 0;
        let params = DISPPARAMS {
            rgvarg: if rev_raw.is_empty() {
                null_mut()
            } else {
                rev_raw.as_mut_ptr()
            },
            rgdispidNamedArgs: if is_put {
                &mut prop_put_id
            } else {
                null_mut()
            },
            cArgs: rev_raw.len() as u32,
            cNamedArgs: if is_put { 1 } else { 0 },
        };

        let mut result = unsafe { VariantInit() };
        let hr: Result<(), windows::core::Error> = unsafe {
            self.0.Invoke(
                dispid,
                &GUID::zeroed(),
                LOCALE_USER_DEFAULT,
                flags,
                &params,
                Some(&mut result),
                None,
                None,
            )
        };
        // 注意：rev_raw 仅浅拷贝了调用期间借用的 VARIANT 句柄，由原 OwnedVariant 负责释放，避免双重释放
        for v in &mut rev_raw {
            unsafe {
                (*v.Anonymous.Anonymous).vt = VT_EMPTY;
            }
        }
        let _ = HRESULT(0);
        hr.map_err(|e| format!("Word COM 调用失败 ({name}): {e}"))?;
        Ok(OwnedVariant(result))
    }

    pub fn get(&self, name: &str) -> Result<OwnedVariant, String> {
        self.invoke_raw(name, DISPATCH_PROPERTYGET, &[])
    }

    pub fn get_indexed(&self, name: &str, args: &[OwnedVariant]) -> Result<OwnedVariant, String> {
        self.invoke_raw(
            name,
            DISPATCH_FLAGS(DISPATCH_PROPERTYGET.0 | DISPATCH_METHOD.0),
            args,
        )
    }

    pub fn put(&self, name: &str, val: OwnedVariant) -> Result<(), String> {
        self.invoke_raw(name, DISPATCH_PROPERTYPUT, &[val])?;
        Ok(())
    }

    pub fn call(&self, name: &str, args: &[OwnedVariant]) -> Result<OwnedVariant, String> {
        self.invoke_raw(
            name,
            DISPATCH_FLAGS(DISPATCH_METHOD.0 | DISPATCH_PROPERTYGET.0),
            args,
        )
    }
}

/// 独占隔离的后台隐藏 `Word.Application` 实例（析构时自动 `Quit(0)`，禁止一切文档宏执行）。
pub struct IsolatedWordApp {
    pub app: ComDispatch,
    owned: bool,
}

impl IsolatedWordApp {
    pub fn spawn_isolated() -> Result<Self, String> {
        let app = ComDispatch::create_local_server("Word.Application")?;
        let visible = app
            .get("Visible")
            .ok()
            .and_then(|v| v.as_bool())
            .unwrap_or(true);
        let doc_count = app
            .get("Documents")
            .ok()
            .and_then(|d| d.as_dispatch())
            .and_then(|docs| docs.get("Count").ok())
            .and_then(|c| c.as_i32())
            .unwrap_or(1);

        let owned = doc_count == 0 && !visible;
        if !owned {
            return Err("Isolated Word unavailable.".to_string());
        }
        // msoAutomationSecurityForceDisable = 3, wdAlertsNone = 0
        let _ = app.put("AutomationSecurity", OwnedVariant::from_i32(3));
        let _ = app.put("DisplayAlerts", OwnedVariant::from_i32(0));
        Ok(Self { app, owned: true })
    }
}

impl Drop for IsolatedWordApp {
    fn drop(&mut self) {
        if self.owned {
            let _ = self.app.call("Quit", &[OwnedVariant::from_i32(0)]);
        }
    }
}

/// 使用本机 Microsoft Word COM 接口离线转换文档格式（支持 `.doc`/`.rtf`/`.odt`/`.pdf` <-> `.docx`/`.xps`）。
pub fn convert_word_file(
    bytes: &[u8],
    source_ext: &str,
    target_ext: &str,
    limit: usize,
) -> Result<Vec<u8>, String> {
    let src_ext = source_ext.to_ascii_lowercase();
    let dst_ext = target_ext.to_ascii_lowercase();
    let valid_src = src_ext == "docx" || WORD_IMPORT_EXTENSIONS.contains(&src_ext.as_str());
    let Some(format_code) = word_save_format_code(&dst_ext) else {
        return Err("文件格式或大小超出转换范围。".to_string());
    };
    if !valid_src || bytes.len() > limit {
        return Err("文件格式或大小超出转换范围。".to_string());
    }

    let temp_dir = std::env::temp_dir().join(format!("word-rust-convert-{}", Uuid::new_v4()));
    fs::create_dir_all(&temp_dir).map_err(|e| format!("无法创建转换暂存目录: {e}"))?;
    let source_path = temp_dir.join(format!("source.{src_ext}"));
    let target_path = temp_dir.join(format!("result.{dst_ext}"));

    let result = (|| -> Result<Vec<u8>, String> {
        let mut f = OpenOptions::new()
            .write(true)
            .create_new(true)
            .open(&source_path)
            .map_err(|e| format!("无法写入转换暂存文件: {e}"))?;
        f.write_all(bytes)
            .map_err(|e| format!("无法写入转换暂存文件: {e}"))?;
        drop(f);

        let _com = StaComGuard::init()?;
        let word = IsolatedWordApp::spawn_isolated().map_err(|_| {
            "本机 Microsoft Word 无法转换此文件。请确认 Word 已安装且可以打开该文件。".to_string()
        })?;
        let docs = word
            .app
            .get("Documents")
            .and_then(|v| v.as_dispatch().ok_or_else(|| "无法访问 Word Documents".to_string()))
            .map_err(|_| {
                "本机 Microsoft Word 无法转换此文件。请确认 Word 已安装且可以打开该文件。"
                    .to_string()
            })?;

        let src_str = source_path.to_string_lossy();
        let dst_str = target_path.to_string_lossy();
        let doc = docs
            .call(
                "Open",
                &[
                    OwnedVariant::from_str(&src_str),
                    OwnedVariant::from_bool(false), // ConfirmConversions
                    OwnedVariant::from_bool(true),  // ReadOnly
                    OwnedVariant::from_bool(false), // AddToRecentFiles
                    OwnedVariant::from_str("WordElectronConversionUnavailable"), // PasswordDocument
                ],
            )
            .and_then(|v| v.as_dispatch().ok_or_else(|| "打开文档失败".to_string()))
            .map_err(|_| {
                "本机 Microsoft Word 无法转换此文件。请确认 Word 已安装且可以打开该文件。"
                    .to_string()
            })?;

        let export_res = if format_code == 18 {
            doc.call(
                "ExportAsFixedFormat",
                &[
                    OwnedVariant::from_str(&dst_str),
                    OwnedVariant::from_i32(18),
                    OwnedVariant::from_bool(false),
                    OwnedVariant::from_i32(0),
                    OwnedVariant::from_i32(0),
                    OwnedVariant::from_i32(1),
                    OwnedVariant::from_i32(1),
                    OwnedVariant::from_i32(0),
                    OwnedVariant::from_bool(false),
                    OwnedVariant::from_bool(true),
                    OwnedVariant::from_i32(1),
                    OwnedVariant::from_bool(true),
                    OwnedVariant::from_bool(true),
                    OwnedVariant::from_bool(false),
                ],
            )
        } else {
            doc.call(
                "SaveAs2",
                &[
                    OwnedVariant::from_str(&dst_str),
                    OwnedVariant::from_i32(format_code),
                    OwnedVariant::from_bool(false),
                    OwnedVariant::from_str(""),
                    OwnedVariant::from_bool(false),
                ],
            )
        };

        let _ = doc.call("Close", &[OwnedVariant::from_i32(0)]);
        export_res.map_err(|_| {
            "本机 Microsoft Word 无法转换此文件。请确认 Word 已安装且可以打开该文件。".to_string()
        })?;

        let meta = fs::metadata(&target_path)
            .map_err(|_| "本机 Microsoft Word 未生成转换结果。".to_string())?;
        let size = meta.len() as usize;
        if !meta.is_file() || size == 0 || size > limit {
            return Err("转换后的文档超过大小范围。".to_string());
        }
        fs::read(&target_path).map_err(|e| format!("读取转换后的文档失败: {e}"))
    })();

    let _ = fs::remove_file(&source_path);
    let _ = fs::remove_file(&target_path);
    let _ = fs::remove_dir(&temp_dir);
    result
}

/// 调用本机 Microsoft Word 重分页并导出原始固定版式 PDF 字节（供“Word 原始版式”视图渲染）。
pub fn read_word_layout(filename: &Path) -> Result<Vec<u8>, String> {
    let temp_dir = std::env::temp_dir().join(format!("word-rust-layout-{}", Uuid::new_v4()));
    fs::create_dir_all(&temp_dir).map_err(|e| format!("无法创建原始版式暂存目录: {e}"))?;
    let ext = filename
        .extension()
        .and_then(|e| e.to_str())
        .filter(|e| !e.is_empty())
        .unwrap_or("docx");
    let source_copy = temp_dir.join(format!("source.{ext}"));
    let output_pdf = temp_dir.join("layout.pdf");

    let res = (|| -> Result<Vec<u8>, String> {
        let raw_bytes = fs::read(filename)
            .map_err(|_| "本机 Microsoft Word 无法生成原始版式。请确认文件可在 Word 中打开。".to_string())?;
        fs::write(&source_copy, raw_bytes)
            .map_err(|e| format!("无法写入原始版式暂存文件: {e}"))?;
        let _com = StaComGuard::init()?;
        let word = IsolatedWordApp::spawn_isolated().map_err(|_| {
            "本机 Microsoft Word 无法生成原始版式。请确认文件可在 Word 中打开。".to_string()
        })?;
        let docs = word
            .app
            .get("Documents")
            .and_then(|v| v.as_dispatch().ok_or_else(|| "无法访问 Documents".to_string()))
            .map_err(|_| {
                "本机 Microsoft Word 无法生成原始版式。请确认文件可在 Word 中打开。".to_string()
            })?;

        let src_str = source_copy.to_string_lossy();
        let out_str = output_pdf.to_string_lossy();
        let doc = docs
            .call(
                "Open",
                &[
                    OwnedVariant::from_str(&src_str),
                    OwnedVariant::from_bool(false),
                    OwnedVariant::from_bool(true),
                    OwnedVariant::from_bool(false),
                    OwnedVariant::from_str("WordElectronLayoutUnavailable"),
                ],
            )
            .and_then(|v| v.as_dispatch().ok_or_else(|| "无法打开文档".to_string()))
            .map_err(|_| {
                "本机 Microsoft Word 无法生成原始版式。请确认文件可在 Word 中打开。".to_string()
            })?;

        let _ = doc.call("Repaginate", &[]);
        let export = doc.call(
            "ExportAsFixedFormat",
            &[
                OwnedVariant::from_str(&out_str),
                OwnedVariant::from_i32(17), // wdExportFormatPDF
                OwnedVariant::from_bool(false),
                OwnedVariant::from_i32(0),
                OwnedVariant::from_i32(0),
                OwnedVariant::from_i32(1),
                OwnedVariant::from_i32(1),
                OwnedVariant::from_i32(0),
                OwnedVariant::from_bool(false),
                OwnedVariant::from_bool(true),
                OwnedVariant::from_i32(1),
                OwnedVariant::from_bool(true),
                OwnedVariant::from_bool(true),
                OwnedVariant::from_bool(false),
            ],
        );
        let _ = doc.call("Close", &[OwnedVariant::from_i32(0)]);
        export.map_err(|_| {
            "本机 Microsoft Word 无法生成原始版式。请确认文件可在 Word 中打开。".to_string()
        })?;

        let meta = fs::metadata(&output_pdf)
            .map_err(|_| "无法读取 Word 生成的原始版式。".to_string())?;
        let size = meta.len() as usize;
        if size < 5 || size > 80 * 1024 * 1024 {
            return Err("原始版式超出预览大小范围。".to_string());
        }
        let bytes = fs::read(&output_pdf).map_err(|_| "无法读取 Word 生成的原始版式。".to_string())?;
        if &bytes[0..5] != b"%PDF-" {
            return Err("无法读取 Word 生成的原始版式。".to_string());
        }
        Ok(bytes)
    })();

    let _ = fs::remove_file(&source_copy);
    let _ = fs::remove_file(&output_pdf);
    let _ = fs::remove_dir(&temp_dir);
    res
}

fn language_lcid(query: &str, language: &str) -> i32 {
    let is_ascii_english = query
        .chars()
        .all(|c| c.is_ascii_alphabetic() || c.is_ascii_whitespace() || matches!(c, '\'' | '-'));
    if is_ascii_english {
        return 1033;
    }
    match language.to_ascii_lowercase().as_str() {
        "zh-cn" => 2052,
        "zh-tw" => 1028,
        "en-us" => 1033,
        "en-gb" => 2057,
        "ja-jp" => 1041,
        "fr-fr" => 1036,
        "de-de" => 1031,
        _ => 2052,
    }
}

/// 查询本机已安装的 Microsoft Word 同义词词库（返回 `None` 表示本机无可用 Word 词库）。
pub fn read_word_synonyms(text: &str, language: &str) -> Option<Vec<String>> {
    let query = text.trim();
    if query.is_empty()
        || query.chars().count() > 80
        || query.chars().any(|c| (c as u32) <= 0x1F)
    {
        return Some(Vec::new());
    }

    let lcid = language_lcid(query, language);
    let _com = StaComGuard::init().ok()?;
    let app = ComDispatch::create_local_server("Word.Application").ok()?;
    let visible = app.get("Visible").ok().and_then(|v| v.as_bool()).unwrap_or(true);
    let doc_count = app
        .get("Documents")
        .ok()
        .and_then(|d| d.as_dispatch())
        .and_then(|docs| docs.get("Count").ok())
        .and_then(|c| c.as_i32())
        .unwrap_or(1);
    let owned_fresh = doc_count == 0 && !visible;

    let result = (|| -> Option<Vec<String>> {
        let info = app
            .get_indexed(
                "SynonymInfo",
                &[OwnedVariant::from_str(query), OwnedVariant::from_i32(lcid)],
            )
            .ok()?
            .as_dispatch()?;
        let meaning_count = info
            .get("MeaningCount")
            .ok()
            .and_then(|v| v.as_i32())
            .unwrap_or(0)
            .clamp(0, 24);

        let query_lower = query.to_lowercase();
        let mut seen = HashSet::new();
        let mut output = Vec::new();
        for idx in 1..=meaning_count {
            if let Ok(list_var) = info.get_indexed("SynonymList", &[OwnedVariant::from_i32(idx)]) {
                for entry in list_var.as_string_vec() {
                    let trimmed = entry.trim().to_string();
                    if trimmed.is_empty() {
                        continue;
                    }
                    let lower = trimmed.to_lowercase();
                    if lower != query_lower && seen.insert(lower) {
                        output.push(trimmed);
                        if output.len() >= 100 {
                            return Some(output);
                        }
                    }
                }
            }
        }
        Some(output)
    })();

    if owned_fresh {
        let _ = app.call("Quit", &[OwnedVariant::from_i32(0)]);
    }
    result
}
