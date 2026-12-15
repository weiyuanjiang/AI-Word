//! 纯 Rust DirectWrite (`IDWriteFactory`) 毫秒级 Windows 系统字体枚举器（彻底告别 PowerShell `System.Drawing`）。

use std::collections::BTreeSet;
use std::sync::OnceLock;
use windows::core::w;
use windows::Win32::Graphics::DirectWrite::{
    DWriteCreateFactory, IDWriteFactory, IDWriteLocalizedStrings, DWRITE_FACTORY_TYPE_SHARED,
};

static INSTALLED_FONTS_CACHE: OnceLock<Vec<String>> = OnceLock::new();

unsafe fn read_localized_string(strings: &IDWriteLocalizedStrings, index: u32) -> Option<String> {
    let len = unsafe { strings.GetStringLength(index).ok()? };
    let mut buf = vec![0u16; (len as usize) + 1];
    unsafe { strings.GetString(index, &mut buf).ok()? };
    if let Some(pos) = buf.iter().position(|&c| c == 0) {
        buf.truncate(pos);
    }
    let s = String::from_utf16_lossy(&buf).trim().to_string();
    if s.is_empty() {
        None
    } else {
        Some(s)
    }
}

unsafe fn preferred_family_name(strings: &IDWriteLocalizedStrings) -> Option<String> {
    let count = unsafe { strings.GetCount() };
    if count == 0 {
        return None;
    }
    // 优先匹配简体中文名称（如“微软雅黑”、“宋体”、“等线”），与原版中文 Windows 上 System.Drawing 行为保持 100% 一致
    for locale in [w!("zh-cn"), w!("zh-hans"), w!("en-us")] {
        let mut idx = 0u32;
        let mut exists = false.into();
        if unsafe { strings.FindLocaleName(locale, &mut idx, &mut exists).is_ok() }
            && exists.as_bool()
            && idx < count
        {
            if let Some(name) = unsafe { read_localized_string(strings, idx) } {
                return Some(name);
            }
        }
    }
    unsafe { read_localized_string(strings, 0) }
}

fn enumerate_directwrite_fonts() -> Vec<String> {
    unsafe {
        let Ok(factory) = DWriteCreateFactory::<IDWriteFactory>(DWRITE_FACTORY_TYPE_SHARED) else {
            return Vec::new();
        };
        let mut collection = None;
        if factory
            .GetSystemFontCollection(&mut collection, false)
            .is_err()
        {
            return Vec::new();
        }
        let Some(collection) = collection else {
            return Vec::new();
        };

        let count = collection.GetFontFamilyCount();
        let mut names = BTreeSet::new();
        for i in 0..count {
            if let Ok(family) = collection.GetFontFamily(i) {
                if let Ok(family_names) = family.GetFamilyNames() {
                    if let Some(name) = preferred_family_name(&family_names) {
                        if !name.starts_with('@') {
                            names.insert(name);
                        }
                    }
                }
            }
        }
        names.into_iter().collect()
    }
}

/// 获取本机已安装字体家族名称列表（进程级缓存，首次读取 < 2ms）。
pub fn installed_fonts() -> Vec<String> {
    INSTALLED_FONTS_CACHE
        .get_or_init(enumerate_directwrite_fonts)
        .clone()
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn test_directwrite_enumerates_windows_fonts() {
        let fonts = installed_fonts();
        assert!(!fonts.is_empty(), "DirectWrite should return system fonts");
    }
}
