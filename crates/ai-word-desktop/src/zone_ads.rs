//! Windows NTFS `:Zone.Identifier` 备用数据流读写、原子落盘与本机 Microsoft Word 启动器
//! （1:1 对应 `electron/word-vba.cjs` 与 `main.cjs` 中的 `atomicWrite`）。

use std::env;
use std::fs::{self, OpenOptions};
use std::io::{Read, Write};
use std::os::windows::ffi::OsStrExt;
use std::os::windows::process::CommandExt;
use std::path::{Path, PathBuf};
use std::process::{Command, Stdio};
use uuid::Uuid;
use windows::core::PCWSTR;
use windows::Win32::Storage::FileSystem::{
    MoveFileExW, MOVEFILE_REPLACE_EXISTING, MOVEFILE_WRITE_THROUGH,
};

const WORD_EXECUTABLES: &[&str] = &[
    "Microsoft Office\\root\\Office16\\WINWORD.EXE",
    "Microsoft Office\\Office16\\WINWORD.EXE",
    "Microsoft Office\\Office15\\WINWORD.EXE",
];

const DETACHED_PROCESS: u32 = 0x0000_0008;
const CREATE_NEW_PROCESS_GROUP: u32 = 0x0000_0200;

fn zone_stream_path(filename: &Path) -> PathBuf {
    let mut os = filename.as_os_str().to_os_string();
    os.push(":Zone.Identifier");
    PathBuf::from(os)
}

/// 从 `:Zone.Identifier` 字节流解析 Windows 来源区域编号（`0..=4`，无有效标记时返回 `-1`）。
pub fn word_zone_id(raw: Option<&[u8]>) -> i32 {
    let Some(bytes) = raw else {
        return -1;
    };
    if bytes.is_empty() {
        return -1;
    }
    let decoded = if bytes.len() >= 2 && bytes[0] == 0xFF && bytes[1] == 0xFE {
        let u16s: Vec<u16> = bytes[2..]
            .chunks_exact(2)
            .map(|c| u16::from_le_bytes([c[0], c[1]]))
            .collect();
        String::from_utf16_lossy(&u16s)
    } else {
        String::from_utf8_lossy(bytes).into_owned()
    };

    for line in decoded.lines() {
        let trimmed = line.trim_matches(|c| c == ' ' || c == '\t' || c == '\r');
        if trimmed.len() >= 7 && trimmed[..6].eq_ignore_ascii_case("zoneid") {
            let rest = trimmed[6..].trim_start_matches([' ', '\t']);
            if let Some(val_str) = rest.strip_prefix('=') {
                let digit = val_str.trim_matches([' ', '\t']);
                if digit.len() == 1 {
                    if let Ok(z) = digit.parse::<i32>() {
                        if (0..=4).contains(&z) {
                            return z;
                        }
                    }
                }
            }
        }
    }
    -1
}

/// 由整数区域编号构造标准 `[ZoneTransfer]` 字节流。
pub fn word_zone_from_id(zone: i32) -> Option<Vec<u8>> {
    if (0..=4).contains(&zone) {
        Some(format!("[ZoneTransfer]\r\nZoneId={zone}\r\n").into_bytes())
    } else {
        None
    }
}

/// 读取文件附带的 NTFS `:Zone.Identifier` 备用数据流。
pub fn read_word_zone(filename: &Path) -> Option<Vec<u8>> {
    if filename.as_os_str().is_empty() {
        return None;
    }
    let stream_path = zone_stream_path(filename);
    let mut file = OpenOptions::new().read(true).open(stream_path).ok()?;
    let mut buf = vec![0u8; 16384];
    let n = file.read(&mut buf).ok()?;
    buf.truncate(n);
    if word_zone_id(Some(&buf)) >= 0 {
        Some(buf)
    } else {
        None
    }
}

/// 在多个候选来源标记中取安全级别最严格（ZoneId 最大）的一个。
pub fn strongest_word_zone(candidates: &[Option<Vec<u8>>]) -> Option<Vec<u8>> {
    let mut best: Option<Vec<u8>> = None;
    let mut best_id = -1;
    for item in candidates.iter().flatten() {
        let id = word_zone_id(Some(item));
        if id > best_id {
            best_id = id;
            best = Some(item.clone());
        }
    }
    best
}

/// 写入 NTFS `:Zone.Identifier` 备用数据流（非 NTFS 分区不支持 ADS 时静默跳过）。
pub fn write_word_zone(filename: &Path, zone_bytes: Option<&[u8]>) {
    if let Some(data) = zone_bytes {
        if !data.is_empty() {
            let stream_path = zone_stream_path(filename);
            let _ = fs::write(stream_path, data);
        }
    }
}

fn to_wide_null(path: &Path) -> Vec<u16> {
    path.as_os_str()
        .encode_wide()
        .chain(std::iter::once(0))
        .collect()
}

/// 原子写入目标文件：先以排他模式写入同目录临时文件并附加 Zone 标记，再通过 `MoveFileExW` 原子替换目标。
pub fn atomic_write(
    destination: &Path,
    data: &[u8],
    word_zone: Option<&[u8]>,
) -> Result<(), String> {
    let parent = destination
        .parent()
        .ok_or_else(|| "无效的目标文件路径".to_string())?;
    if !parent.as_os_str().is_empty() {
        fs::create_dir_all(parent).map_err(|e| format!("无法创建目标目录: {e}"))?;
    }

    let temp_path = parent.join(format!(".{}.tmp", Uuid::new_v4()));
    let write_res = (|| -> Result<(), String> {
        let mut file = OpenOptions::new()
            .write(true)
            .create_new(true)
            .open(&temp_path)
            .map_err(|e| format!("无法创建临时文件: {e}"))?;
        file.write_all(data)
            .map_err(|e| format!("写入文件失败: {e}"))?;
        file.flush().map_err(|e| format!("刷新文件缓冲失败: {e}"))?;
        drop(file);

        write_word_zone(&temp_path, word_zone);

        let src_w = to_wide_null(&temp_path);
        let dst_w = to_wide_null(destination);
        unsafe {
            MoveFileExW(
                PCWSTR(src_w.as_ptr()),
                PCWSTR(dst_w.as_ptr()),
                MOVEFILE_REPLACE_EXISTING | MOVEFILE_WRITE_THROUGH,
            )
            .map_err(|e| format!("无法保存目标文件: {e}"))?;
        }
        Ok(())
    })();

    if write_res.is_err() {
        let _ = fs::remove_file(&temp_path);
    }
    write_res
}

/// 查找本机安装的 Microsoft Word (`WINWORD.EXE`) 并以独立进程打开指定文档。
pub fn open_installed_word(filename: &Path) -> Result<(), String> {
    let mut roots = Vec::new();
    for key in ["ProgramW6432", "ProgramFiles", "ProgramFiles(x86)"] {
        if let Ok(val) = env::var(key) {
            let p = PathBuf::from(val);
            if !roots.contains(&p) {
                roots.push(p);
            }
        }
    }

    let mut executable: Option<PathBuf> = None;
    'outer: for root in &roots {
        for rel in WORD_EXECUTABLES {
            let candidate = root.join(rel);
            if candidate.is_file() {
                executable = Some(candidate);
                break 'outer;
            }
        }
    }

    let exe = executable.ok_or_else(|| "找不到本机安装的 Microsoft Word".to_string())?;
    if !filename.is_file() {
        return Err("找不到已保存的 Word 文档".to_string());
    }

    Command::new(exe)
        .arg(filename)
        .stdin(Stdio::null())
        .stdout(Stdio::null())
        .stderr(Stdio::null())
        .creation_flags(DETACHED_PROCESS | CREATE_NEW_PROCESS_GROUP)
        .spawn()
        .map_err(|e| format!("无法启动 Microsoft Word: {e}"))?;
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn test_zone_id_parsing_utf8_and_utf16le() {
        assert_eq!(
            word_zone_id(Some(b"[ZoneTransfer]\r\nZoneId=3\r\n")),
            3
        );
        let mut utf16 = vec![0xFF, 0xFE];
        for ch in "[ZoneTransfer]\r\nZoneId = 4\r\n".encode_utf16() {
            utf16.extend_from_slice(&ch.to_le_bytes());
        }
        assert_eq!(word_zone_id(Some(&utf16)), 4);
        assert_eq!(word_zone_id(Some(b"invalid")), -1);
    }
}
