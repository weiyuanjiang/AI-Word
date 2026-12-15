//! 便携版文档信任中心、来源判定、SHA-256 指纹与文件阻止策略（1:1 对应 `electron/word-trust.cjs`）。

use serde::{Deserialize, Serialize};
use serde_json::Value;
use sha2::{Digest, Sha256};
use std::collections::{BTreeMap, HashSet};

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub struct FileBlockRule {
    pub open: bool,
    pub save: bool,
}

impl Default for FileBlockRule {
    fn default() -> Self {
        Self {
            open: false,
            save: false,
        }
    }
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize, Default)]
pub struct FileBlocks {
    pub modern: FileBlockRule,
    pub text: FileBlockRule,
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub struct TrustLocation {
    pub path: String,
    pub subfolders: bool,
    pub description: String,
    pub updated: Option<String>,
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct WordTrustPolicy {
    pub protect_internet: bool,
    pub protect_unsafe_locations: bool,
    pub protect_outlook: bool,
    pub disable_locations: bool,
    pub network_locations: bool,
    pub disable_documents: bool,
    pub network_documents: bool,
    pub macro_notice: String,
    pub message_bar: String,
    pub policy_tips: bool,
    pub logging: bool,
    pub file_mode: String,
    pub file_blocks: FileBlocks,
    pub warn_markup: bool,
    pub print_hidden_markup: bool,
    pub remove_personal_info: bool,
    pub link_protocol: BTreeMap<String, bool>,
    pub locations: Vec<TrustLocation>,
}

impl Default for WordTrustPolicy {
    fn default() -> Self {
        let mut link_protocol = BTreeMap::new();
        link_protocol.insert("http:".to_string(), true);
        link_protocol.insert("https:".to_string(), true);
        link_protocol.insert("mailto:".to_string(), true);
        Self {
            protect_internet: true,
            protect_unsafe_locations: true,
            protect_outlook: true,
            disable_locations: false,
            network_locations: false,
            disable_documents: false,
            network_documents: true,
            macro_notice: "notify".to_string(),
            message_bar: "show".to_string(),
            policy_tips: true,
            logging: false,
            file_mode: "readonly".to_string(),
            file_blocks: FileBlocks::default(),
            warn_markup: false,
            print_hidden_markup: true,
            remove_personal_info: false,
            link_protocol,
            locations: Vec::new(),
        }
    }
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub struct TrustFingerprint {
    pub key: String,
    pub digest: String,
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub struct OpenProtection {
    pub reason: String,
    pub locked: bool,
    pub fingerprint: TrustFingerprint,
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub struct TrustEvent {
    pub at: String,
    pub action: String,
    pub name: String,
    pub reason: String,
}

/// 规范化 Windows 绝对路径（本地驱动器与 UNC 共享），拒绝控制字符、非法通配符与 NT 设备命名空间路径。
pub fn trust_path(input: &str) -> String {
    if input.is_empty() || input.len() > 2048 {
        return String::new();
    }
    if input
        .chars()
        .any(|c| (c as u32) <= 0x1F || matches!(c, '<' | '>' | '"' | '|' | '?' | '*'))
    {
        return String::new();
    }
    let value = input.replace('/', "\\");
    let bytes = value.as_bytes();

    // 检查是否存在位置 >= 2 的冒号（防止备用数据流伪装进信任路径）
    if value.len() > 2 && value[2..].contains(':') {
        return String::new();
    }

    if bytes.len() >= 3 && bytes[0].is_ascii_alphabetic() && bytes[1] == b':' && bytes[2] == b'\\' {
        let drive = format!("{}:\\", (bytes[0] as char));
        let rest = &value[3..];
        let mut stack: Vec<&str> = Vec::new();
        for seg in rest.split('\\') {
            if seg.is_empty() || seg == "." {
                continue;
            }
            if seg == ".." {
                stack.pop();
            } else {
                stack.push(seg);
            }
        }
        if stack.is_empty() {
            drive
        } else {
            format!("{}{}", drive, stack.join("\\"))
        }
    } else if value.starts_with("\\\\") {
        let after = &value[2..];
        let mut iter = after.split('\\');
        let Some(server) = iter.next() else {
            return String::new();
        };
        let Some(share) = iter.next() else {
            return String::new();
        };
        // 拒绝 `\\.\`、`\\?\` 及空服务器/共享名
        if server.is_empty() || server.starts_with('.') || server == "?" || share.is_empty() {
            return String::new();
        }
        let mut stack: Vec<&str> = Vec::new();
        for seg in iter {
            if seg.is_empty() || seg == "." {
                continue;
            }
            if seg == ".." {
                stack.pop();
            } else {
                stack.push(seg);
            }
        }
        if stack.is_empty() {
            format!("\\\\{}\\{}", server, share)
        } else {
            format!("\\\\{}\\{}\\{}", server, share, stack.join("\\"))
        }
    } else {
        String::new()
    }
}

/// 判断给定规范路径是否属于远程 UNC 共享。
pub fn network_path(input: &str) -> bool {
    input.starts_with("\\\\")
}

fn is_iso_timestamp_prefix(s: &str) -> bool {
    let b = s.as_bytes();
    b.len() >= 11
        && b[0..4].iter().all(u8::is_ascii_digit)
        && b[4] == b'-'
        && b[5..7].iter().all(u8::is_ascii_digit)
        && b[7] == b'-'
        && b[8..10].iter().all(u8::is_ascii_digit)
        && b[10] == b'T'
}

/// 读取用户设置并补齐缺失字段，兼容旧版本受保护视图选项。
pub fn normalize_word_trust(input: Option<&Value>, legacy_internet: bool) -> WordTrustPolicy {
    let mut policy = WordTrustPolicy {
        protect_internet: legacy_internet,
        ..WordTrustPolicy::default()
    };

    let Some(obj) = input.and_then(Value::as_object) else {
        return policy;
    };

    macro_rules! set_bool {
        ($json_key:literal, $field:ident) => {
            if let Some(v) = obj.get($json_key).and_then(Value::as_bool) {
                policy.$field = v;
            }
        };
    }

    set_bool!("protectInternet", protect_internet);
    set_bool!("protectUnsafeLocations", protect_unsafe_locations);
    set_bool!("protectOutlook", protect_outlook);
    set_bool!("disableLocations", disable_locations);
    set_bool!("networkLocations", network_locations);
    set_bool!("disableDocuments", disable_documents);
    set_bool!("networkDocuments", network_documents);
    set_bool!("policyTips", policy_tips);
    set_bool!("logging", logging);
    set_bool!("warnMarkup", warn_markup);
    set_bool!("printHiddenMarkup", print_hidden_markup);
    set_bool!("removePersonalInfo", remove_personal_info);

    policy.macro_notice = match obj.get("macroNotice").and_then(Value::as_str) {
        Some("silent") => "silent".to_string(),
        _ => "notify".to_string(),
    };
    policy.message_bar = match obj.get("messageBar").and_then(Value::as_str) {
        Some("never") => "never".to_string(),
        _ => "show".to_string(),
    };
    policy.file_mode = match obj.get("fileMode").and_then(Value::as_str) {
        Some(m @ ("block" | "readonly" | "editable")) => m.to_string(),
        _ => "readonly".to_string(),
    };

    if let Some(fb) = obj.get("fileBlocks").and_then(Value::as_object) {
        if let Some(modern) = fb.get("modern").and_then(Value::as_object) {
            policy.file_blocks.modern.open = modern.get("open").and_then(Value::as_bool) == Some(true);
            policy.file_blocks.modern.save = modern.get("save").and_then(Value::as_bool) == Some(true);
        }
        if let Some(text) = fb.get("text").and_then(Value::as_object) {
            policy.file_blocks.text.open = text.get("open").and_then(Value::as_bool) == Some(true);
            policy.file_blocks.text.save = text.get("save").and_then(Value::as_bool) == Some(true);
        }
    }

    if let Some(lp) = obj.get("linkProtocol").and_then(Value::as_object) {
        for key in ["http:", "https:", "mailto:"] {
            if let Some(enabled) = lp.get(key).and_then(Value::as_bool) {
                policy.link_protocol.insert(key.to_string(), enabled);
            }
        }
    }

    if let Some(locs) = obj.get("locations").and_then(Value::as_array) {
        let mut known = HashSet::new();
        for entry in locs.iter().take(128) {
            let Some(eobj) = entry.as_object() else {
                continue;
            };
            let raw_path = eobj.get("path").and_then(Value::as_str).unwrap_or("");
            let folder = trust_path(raw_path);
            if folder.is_empty() {
                continue;
            }
            let lower = folder.to_lowercase();
            if !known.insert(lower) {
                continue;
            }
            let subfolders = eobj.get("subfolders").and_then(Value::as_bool) == Some(true);
            let desc: String = eobj
                .get("description")
                .and_then(Value::as_str)
                .unwrap_or("")
                .chars()
                .take(255)
                .collect();
            let updated = eobj
                .get("updated")
                .and_then(Value::as_str)
                .filter(|s| is_iso_timestamp_prefix(s))
                .map(|s| s.chars().take(32).collect());
            policy.locations.push(TrustLocation {
                path: folder,
                subfolders,
                description: desc,
                updated,
            });
        }
    }

    policy
}

/// 将扩展名对应到文件阻止列表分组（`text` 或 `modern`）。
pub fn word_file_type(filename: &str) -> &'static str {
    if filename.len() >= 4 && filename[filename.len() - 4..].eq_ignore_ascii_case(".txt") {
        "text"
    } else {
        "modern"
    }
}

pub fn sha256_hex(bytes: &[u8]) -> String {
    let mut hasher = Sha256::new();
    hasher.update(bytes);
    let result = hasher.finalize();
    let mut hex = String::with_capacity(64);
    for b in result {
        use std::fmt::Write;
        let _ = write!(&mut hex, "{:02x}", b);
    }
    hex
}

/// 为文件路径及字节内容生成可复查的 SHA-256 信任指纹。
pub fn word_trust_fingerprint(filename: &str, bytes: &[u8]) -> TrustFingerprint {
    TrustFingerprint {
        key: trust_path(filename).to_lowercase(),
        digest: sha256_hex(bytes),
    }
}

fn win32_dirname(canonical: &str) -> &str {
    if canonical.len() == 3 && canonical.as_bytes()[1] == b':' && canonical.as_bytes()[2] == b'\\' {
        return canonical;
    }
    if let Some(idx) = canonical.rfind('\\') {
        if idx == 2 && canonical.as_bytes().get(1) == Some(&b':') {
            return &canonical[..=2];
        }
        if canonical.starts_with("\\\\") {
            let without_prefix = &canonical[2..idx];
            if !without_prefix.contains('\\') {
                return canonical;
            }
        }
        &canonical[..idx]
    } else {
        canonical
    }
}

fn contains_outlook_cache(lower_path: &str) -> bool {
    lower_path.contains("\\content.outlook\\")
        || lower_path.contains("\\microsoft\\outlook\\roamcache\\")
}

fn contains_inet_cache(lower_path: &str) -> bool {
    lower_path.contains("\\inetcache\\") || lower_path.contains("\\temporary internet files\\")
}

/// 识别文件的受信任目录、网络、Internet 和 Outlook 来源，计算受保护视图信息。
pub fn word_open_protection(
    policy: &WordTrustPolicy,
    filename: &str,
    real: &str,
    zone: i32,
    fingerprint: &TrustFingerprint,
    records: &[TrustFingerprint],
) -> Result<Option<OpenProtection>, String> {
    let block_rule = if word_file_type(filename) == "text" {
        &policy.file_blocks.text
    } else {
        &policy.file_blocks.modern
    };

    if block_rule.open {
        if policy.file_mode == "block" {
            return Err("信任中心的文件阻止设置禁止打开此文件类型。".to_string());
        }
        return Ok(Some(OpenProtection {
            reason: "fileBlock".to_string(),
            locked: policy.file_mode == "readonly",
            fingerprint: fingerprint.clone(),
        }));
    }

    let original = trust_path(filename).to_lowercase();
    let canonical = trust_path(real).to_lowercase();
    let remote = network_path(&original) || network_path(&canonical);
    let outlook = contains_outlook_cache(&original) || contains_outlook_cache(&canonical);
    let unsafe_loc = remote
        || zone == 4
        || contains_inet_cache(&original)
        || contains_inet_cache(&canonical);

    let directory = win32_dirname(&canonical);
    let location_trusted = !policy.disable_locations
        && (!remote || policy.network_locations)
        && policy.locations.iter().any(|entry| {
            let folder = entry.path.to_lowercase();
            if directory == folder {
                return true;
            }
            if entry.subfolders {
                let prefix = if folder.ends_with('\\') {
                    folder
                } else {
                    format!("{}\\", folder)
                };
                directory.starts_with(&prefix)
            } else {
                false
            }
        });

    let file_trusted = !fingerprint.key.is_empty()
        && !policy.disable_documents
        && (!remote || policy.network_documents)
        && records
            .iter()
            .any(|item| item.key == fingerprint.key && item.digest == fingerprint.digest);

    if location_trusted || file_trusted {
        return Ok(None);
    }

    let reason = if outlook && policy.protect_outlook {
        "outlook"
    } else if zone >= 3 && policy.protect_internet {
        "internet"
    } else if unsafe_loc && policy.protect_unsafe_locations {
        "location"
    } else {
        ""
    };

    if reason.is_empty() {
        Ok(None)
    } else {
        Ok(Some(OpenProtection {
            reason: reason.to_string(),
            locked: false,
            fingerprint: fingerprint.clone(),
        }))
    }
}

/// 在保存和另存为入口执行文件类型阻止规则。
pub fn assert_word_trust_save(policy: &WordTrustPolicy, filename: &str) -> Result<(), String> {
    let block_rule = if word_file_type(filename) == "text" {
        &policy.file_blocks.text
    } else {
        &policy.file_blocks.modern
    };
    if block_rule.save {
        Err("信任中心的文件阻止设置禁止以此格式保存。".to_string())
    } else {
        Ok(())
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn test_trust_path_canonicalization_and_rejection() {
        assert_eq!(trust_path("C:/Users/13432/Desktop/../Documents/"), "C:\\Users\\13432\\Documents");
        assert_eq!(trust_path("C:\\"), "C:\\");
        assert_eq!(trust_path("\\\\fileserver\\share\\docs\\a.docx"), "\\\\fileserver\\share\\docs\\a.docx");
        // 拒绝 NT 设备路径与备用数据流
        assert_eq!(trust_path("\\\\.\\PhysicalDrive0"), "");
        assert_eq!(trust_path("\\\\?\\C:\\test.docx"), "");
        assert_eq!(trust_path("C:\\test.docx:Zone.Identifier"), "");
    }

    #[test]
    fn test_prefix_collision_rejected_in_trusted_locations() {
        let mut policy = WordTrustPolicy::default();
        policy.locations.push(TrustLocation {
            path: "C:\\Trusted".to_string(),
            subfolders: true,
            description: String::new(),
            updated: None,
        });
        // `C:\TrustedEvil\doc.docx` 不得匹配 `C:\Trusted`
        let evil_file = "C:\\TrustedEvil\\doc.docx";
        let fp = word_trust_fingerprint(evil_file, b"hello");
        let prot = word_open_protection(&policy, evil_file, evil_file, 3, &fp, &[]).unwrap();
        assert_eq!(prot.unwrap().reason, "internet");

        // `C:\Trusted\Sub\doc.docx` 属于受信任子目录，即使 Zone=3 也免除保护视图
        let safe_file = "C:\\Trusted\\Sub\\doc.docx";
        let fp2 = word_trust_fingerprint(safe_file, b"hello");
        let prot2 = word_open_protection(&policy, safe_file, safe_file, 3, &fp2, &[]).unwrap();
        assert!(prot2.is_none());
    }
}
