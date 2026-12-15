//! OLE 嵌入 Excel 工作簿安全校验、ZIP 归档读写、240×112 PNG 预览生成与临时 DOCX 宿主包构造器
//! （1:1 完整替换 `electron/ole-workbooks.cjs` 与 `electron/ole-sessions.cjs` 核心校验逻辑）。

use base64::{engine::general_purpose::STANDARD as BASE64, Engine as _};
use crc32fast::Hasher as Crc32Hasher;
use miniz_oxide::deflate::compress_to_vec_zlib;
use miniz_oxide::inflate::decompress_to_vec_with_limit;
use serde_json::Value;
use std::collections::{BTreeMap, HashSet};

pub const MAX_WORKBOOK_BYTES: usize = 20 * 1024 * 1024;
pub const MAX_EXPANDED_BYTES: usize = 80 * 1024 * 1024;
pub const MAX_ENCODED_WORKBOOK: usize = ((MAX_WORKBOOK_BYTES + 2) / 3) * 4;

const PACKAGE_RELS: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
const OFFICE_RELS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const PACKAGE_REL_TYPE: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/package";
const WORD_NS: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const SHEET_TYPE: &str = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
const WORD_MAIN_TYPE: &str =
    "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml";
const XML_HEADER: &str = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>";

const INVALID_WORKBOOK_ERR: &str = "此工作簿包含当前嵌入编辑无法处理的内容";

const SAFE_FORMULA_FUNCTIONS: &[&str] = &[
    "ABS", "AND", "AVERAGE", "AVERAGEIF", "AVERAGEIFS", "CEILING", "CHOOSE", "CONCAT",
    "CONCATENATE", "COUNT", "COUNTA", "COUNTBLANK", "COUNTIF", "COUNTIFS", "DATE", "DAY", "DAYS",
    "EDATE", "EOMONTH", "EXACT", "FILTER", "FIND", "FLOOR", "HLOOKUP", "HOUR", "IF", "IFS",
    "IFERROR", "IFNA", "INDEX", "INT", "ISBLANK", "ISERROR", "ISNA", "ISNUMBER", "ISTEXT",
    "LARGE", "LEFT", "LEN", "LET", "LOWER", "MATCH", "MAX", "MAXIFS", "MEDIAN", "MID", "MIN",
    "MINIFS", "MINUTE", "MOD", "MONTH", "MROUND", "NOT", "NOW", "OFFSET", "OR", "PI", "POWER",
    "PRODUCT", "PROPER", "RAND", "RANDBETWEEN", "REPLACE", "REPT", "RIGHT", "ROUND", "ROUNDDOWN",
    "ROUNDUP", "SEARCH", "SECOND", "SEQUENCE", "SIGN", "SMALL", "SORT", "SQRT", "SUBSTITUTE",
    "SUBTOTAL", "SUM", "SUMIF", "SUMIFS", "SUMPRODUCT", "TEXT", "TEXTJOIN", "TIME", "TODAY",
    "TRANSPOSE", "TRIM", "TRUNC", "UNIQUE", "UPPER", "VALUE", "VLOOKUP", "WEEKDAY", "XLOOKUP",
    "XMATCH", "XOR", "YEAR",
];

#[inline]
fn u16_le(data: &[u8], offset: usize) -> Result<u16, String> {
    let bytes = data
        .get(offset..offset + 2)
        .ok_or_else(|| INVALID_WORKBOOK_ERR.to_string())?;
    Ok(u16::from_le_bytes([bytes[0], bytes[1]]))
}

#[inline]
fn u32_le(data: &[u8], offset: usize) -> Result<u32, String> {
    let bytes = data
        .get(offset..offset + 4)
        .ok_or_else(|| INVALID_WORKBOOK_ERR.to_string())?;
    Ok(u32::from_le_bytes([bytes[0], bytes[1], bytes[2], bytes[3]]))
}

fn safe_part_name(name: &str) -> bool {
    if name.is_empty() || name.starts_with('/') {
        return false;
    }
    let valid_chars = name.chars().all(|c| {
        c.is_ascii_alphanumeric()
            || matches!(
                c,
                '_' | '[' | ']' | '.' | '+' | ' ' | '@' | '(' | ')' | '/' | '-'
            )
    });
    if !valid_chars {
        return false;
    }
    name.split('/')
        .filter(|s| !s.is_empty())
        .all(|seg| seg != "." && seg != "..")
}

fn validate_extras(data: &[u8], mut offset: usize, length: usize) -> Result<(), String> {
    let end = offset
        .checked_add(length)
        .ok_or_else(|| INVALID_WORKBOOK_ERR.to_string())?;
    if end > data.len() {
        return Err(INVALID_WORKBOOK_ERR.to_string());
    }
    while offset < end {
        if offset + 4 > end {
            return Err(INVALID_WORKBOOK_ERR.to_string());
        }
        let tag = u16_le(data, offset)?;
        if !matches!(tag, 0x000A | 0x5455 | 0xA220) {
            return Err(INVALID_WORKBOOK_ERR.to_string());
        }
        let field_len = u16_le(data, offset + 2)? as usize;
        offset += 4 + field_len;
    }
    if offset != end {
        return Err(INVALID_WORKBOOK_ERR.to_string());
    }
    Ok(())
}

/// 严格校验并解包 Office ZIP 归档（兼容 Office `0xA220` 局部对齐头，拦截重叠区间、压缩炸弹与非法扩展）。
pub fn read_office_archive(data: &[u8]) -> Result<BTreeMap<String, Vec<u8>>, String> {
    if data.len() < 22 || data.len() > MAX_WORKBOOK_BYTES {
        return Err(INVALID_WORKBOOK_ERR.to_string());
    }
    let min_eocd = data.len().saturating_sub(65557);
    let mut end_opt = None;
    let mut pos = data.len() - 22;
    loop {
        if u32_le(data, pos)? == 0x0605_4B50 {
            let comment_len = u16_le(data, pos + 20)? as usize;
            if pos + 22 + comment_len == data.len() {
                end_opt = Some(pos);
                break;
            }
        }
        if pos == min_eocd {
            break;
        }
        pos -= 1;
    }
    let end = end_opt.ok_or_else(|| INVALID_WORKBOOK_ERR.to_string())?;
    if u16_le(data, end + 4)? != 0
        || u16_le(data, end + 6)? != 0
        || u16_le(data, end + 8)? != u16_le(data, end + 10)?
    {
        return Err(INVALID_WORKBOOK_ERR.to_string());
    }

    let count = u16_le(data, end + 10)? as usize;
    let cd_size = u32_le(data, end + 12)? as usize;
    let directory = u32_le(data, end + 16)? as usize;
    if count == 0 || count > 1000 || directory.checked_add(cd_size) != Some(end) {
        return Err(INVALID_WORKBOOK_ERR.to_string());
    }

    let mut entries = BTreeMap::new();
    let mut names = HashSet::new();
    let mut extents: Vec<(usize, usize)> = Vec::with_capacity(count);
    let mut offset = directory;
    let mut expanded = 0usize;

    for _ in 0..count {
        if offset + 46 > end || u32_le(data, offset)? != 0x0201_4B50 {
            return Err(INVALID_WORKBOOK_ERR.to_string());
        }
        let flags = u16_le(data, offset + 8)?;
        let method = u16_le(data, offset + 10)?;
        let hash = u32_le(data, offset + 16)?;
        let packed_size = u32_le(data, offset + 20)? as usize;
        let size = u32_le(data, offset + 24)? as usize;
        let name_len = u16_le(data, offset + 28)? as usize;
        let cd_extra_len = u16_le(data, offset + 30)? as usize;
        let comment_len = u16_le(data, offset + 32)? as usize;
        let disk_start = u16_le(data, offset + 34)?;
        let local = u32_le(data, offset + 42)? as usize;
        let next = offset + 46 + name_len + cd_extra_len + comment_len;

        if (flags & !0x080E) != 0
            || !matches!(method, 0 | 8)
            || next > end
            || local + 30 > directory
            || disk_start != 0
        {
            return Err(INVALID_WORKBOOK_ERR.to_string());
        }

        let name_bytes = &data[offset + 46..offset + 46 + name_len];
        let name = std::str::from_utf8(name_bytes)
            .map_err(|_| INVALID_WORKBOOK_ERR.to_string())?
            .to_string();
        if !safe_part_name(&name) || !names.insert(name.to_ascii_lowercase()) {
            return Err(INVALID_WORKBOOK_ERR.to_string());
        }
        validate_extras(data, offset + 46 + name_len, cd_extra_len)?;

        if u32_le(data, local)? != 0x0403_4B50
            || u16_le(data, local + 6)? != flags
            || u16_le(data, local + 8)? != method
            || (u16_le(data, local + 26)? as usize) != name_len
            || &data[local + 30..local + 30 + name_len] != name_bytes
        {
            return Err(INVALID_WORKBOOK_ERR.to_string());
        }

        let local_extra_len = u16_le(data, local + 28)? as usize;
        let start = local + 30 + name_len + local_extra_len;
        let mut last = start
            .checked_add(packed_size)
            .ok_or_else(|| INVALID_WORKBOOK_ERR.to_string())?;
        if last > directory || (method == 0 && size != packed_size) {
            return Err(INVALID_WORKBOOK_ERR.to_string());
        }
        validate_extras(data, local + 30 + name_len, local_extra_len)?;

        let mut descriptor = local + 14;
        if (flags & 8) != 0 {
            if last + 12 > directory {
                return Err(INVALID_WORKBOOK_ERR.to_string());
            }
            descriptor = if u32_le(data, last)? == 0x0807_4B50 {
                last + 4
            } else {
                last
            };
            last = descriptor + 12;
            if last > directory {
                return Err(INVALID_WORKBOOK_ERR.to_string());
            }
        }

        if u32_le(data, descriptor)? != hash
            || (u32_le(data, descriptor + 4)? as usize) != packed_size
            || (u32_le(data, descriptor + 8)? as usize) != size
        {
            return Err(INVALID_WORKBOOK_ERR.to_string());
        }

        expanded = expanded
            .checked_add(size)
            .ok_or_else(|| INVALID_WORKBOOK_ERR.to_string())?;
        if expanded > MAX_EXPANDED_BYTES {
            return Err(INVALID_WORKBOOK_ERR.to_string());
        }
        extents.push((local, last));

        if !name.ends_with('/') {
            let payload = &data[start..start + packed_size];
            let output = if method == 8 {
                decompress_to_vec_with_limit(payload, size.max(1))
                    .map_err(|_| INVALID_WORKBOOK_ERR.to_string())?
            } else {
                payload.to_vec()
            };
            if output.len() != size || crc32fast::hash(&output) != hash {
                return Err(INVALID_WORKBOOK_ERR.to_string());
            }
            entries.insert(name, output);
        }
        offset = next;
    }

    if offset != end {
        return Err(INVALID_WORKBOOK_ERR.to_string());
    }
    extents.sort_by_key(|e| e.0);
    for pair in extents.windows(2) {
        if pair[1].0 < pair[0].1 {
            return Err(INVALID_WORKBOOK_ERR.to_string());
        }
    }
    Ok(entries)
}

pub fn source_xml(bytes: &[u8]) -> Result<String, String> {
    let text = std::str::from_utf8(bytes).map_err(|_| INVALID_WORKBOOK_ERR.to_string())?;
    let upper = text.to_ascii_uppercase();
    if text.contains('\0')
        || upper.contains("<!DOCTYPE")
        || upper.contains("<!ENTITY")
        || upper.contains("<![CDATA[")
        || text.contains("<!--")
    {
        return Err(INVALID_WORKBOOK_ERR.to_string());
    }
    Ok(text.to_string())
}

pub fn entity_text(text: &str) -> Result<String, String> {
    let mut out = String::with_capacity(text.len());
    let bytes = text.as_bytes();
    let mut i = 0;
    while i < bytes.len() {
        if bytes[i] == b'&' {
            if let Some(rel_semi) = text[i + 1..].find(';') {
                let tag = &text[i + 1..i + 1 + rel_semi];
                let decoded = if tag.eq_ignore_ascii_case("lt") {
                    Some('<')
                } else if tag.eq_ignore_ascii_case("gt") {
                    Some('>')
                } else if tag.eq_ignore_ascii_case("amp") {
                    Some('&')
                } else if tag.eq_ignore_ascii_case("apos") {
                    Some('\'')
                } else if tag.eq_ignore_ascii_case("quot") {
                    Some('"')
                } else if let Some(hex) = tag.strip_prefix("#x").or_else(|| tag.strip_prefix("#X")) {
                    let code = u32::from_str_radix(hex, 16)
                        .map_err(|_| INVALID_WORKBOOK_ERR.to_string())?;
                    if code == 0 || code > 0x10FFFF {
                        return Err(INVALID_WORKBOOK_ERR.to_string());
                    }
                    Some(char::from_u32(code).ok_or_else(|| INVALID_WORKBOOK_ERR.to_string())?)
                } else if let Some(dec) = tag.strip_prefix('#') {
                    let code = dec
                        .parse::<u32>()
                        .map_err(|_| INVALID_WORKBOOK_ERR.to_string())?;
                    if code == 0 || code > 0x10FFFF {
                        return Err(INVALID_WORKBOOK_ERR.to_string());
                    }
                    Some(char::from_u32(code).ok_or_else(|| INVALID_WORKBOOK_ERR.to_string())?)
                } else {
                    None
                };

                if let Some(ch) = decoded {
                    out.push(ch);
                    i += 1 + rel_semi + 1;
                    continue;
                }
            }
        }
        let ch = text[i..].chars().next().unwrap();
        out.push(ch);
        i += ch.len_utf8();
    }
    Ok(out)
}

fn parse_xml_attributes(decl: &str) -> Result<BTreeMap<String, String>, String> {
    let mut attrs = BTreeMap::new();
    let chars: Vec<char> = decl.chars().collect();
    let mut i = 0;
    while i < chars.len() {
        while i < chars.len() && (chars[i].is_whitespace() || chars[i] == '/') {
            i += 1;
        }
        if i >= chars.len() {
            break;
        }
        let key_start = i;
        while i < chars.len()
            && (chars[i].is_ascii_alphanumeric() || matches!(chars[i], '_' | '.' | '-' | ':'))
        {
            i += 1;
        }
        if i == key_start {
            i += 1;
            continue;
        }
        let key: String = chars[key_start..i].iter().collect();
        while i < chars.len() && chars[i].is_whitespace() {
            i += 1;
        }
        if i >= chars.len() || chars[i] != '=' {
            continue;
        }
        i += 1;
        while i < chars.len() && chars[i].is_whitespace() {
            i += 1;
        }
        if i >= chars.len() || !matches!(chars[i], '"' | '\'') {
            return Err(INVALID_WORKBOOK_ERR.to_string());
        }
        let quote = chars[i];
        i += 1;
        let val_start = i;
        while i < chars.len() && chars[i] != quote {
            i += 1;
        }
        if i >= chars.len() {
            return Err(INVALID_WORKBOOK_ERR.to_string());
        }
        let raw_val: String = chars[val_start..i].iter().collect();
        i += 1;
        if attrs.contains_key(&key) {
            return Err(INVALID_WORKBOOK_ERR.to_string());
        }
        attrs.insert(key, entity_text(&raw_val)?);
    }
    Ok(attrs)
}

fn contains_forbidden_keyword(s: &str, words: &[&str]) -> bool {
    let lower = s.to_ascii_lowercase();
    words.iter().any(|w| lower.contains(w))
}

fn validate_relations(text: &str) -> Result<(), String> {
    let mut rest = text;
    while let Some(lt) = rest.find('<') {
        let after_lt = &rest[lt + 1..];
        let Some(gt) = after_lt.find('>') else {
            break;
        };
        let tag_body = &after_lt[..gt];
        rest = &after_lt[gt + 1..];
        let trimmed = tag_body.trim();
        if trimmed.starts_with('/') || trimmed.starts_with('?') {
            continue;
        }
        let tag_name = trimmed
            .split(|c: char| c.is_whitespace() || c == '/')
            .next()
            .unwrap_or("");
        let local_name = tag_name.rsplit(':').next().unwrap_or(tag_name);
        if local_name == "Relationship" {
            let decl = &trimmed[tag_name.len()..];
            let attrs = parse_xml_attributes(decl)?;
            let target = attrs
                .get("Target")
                .ok_or_else(|| INVALID_WORKBOOK_ERR.to_string())?;
            if let Some(mode) = attrs.get("TargetMode") {
                if mode != "Internal" {
                    return Err(INVALID_WORKBOOK_ERR.to_string());
                }
            }
            if target.is_empty()
                || target.starts_with("//")
                || !target.chars().all(|c| {
                    c.is_ascii_alphanumeric()
                        || matches!(
                            c,
                            '_' | '[' | ']' | '.' | '+' | ' ' | '@' | '(' | ')' | '/' | '-'
                        )
                })
            {
                return Err(INVALID_WORKBOOK_ERR.to_string());
            }
            if let Some(rel_type) = attrs.get("Type") {
                if contains_forbidden_keyword(
                    rel_type,
                    &[
                        "external",
                        "vba",
                        "activex",
                        "oleobject",
                        "macro",
                        "connection",
                        "customui",
                    ],
                ) {
                    return Err(INVALID_WORKBOOK_ERR.to_string());
                }
            }
        }
    }
    Ok(())
}

fn strip_double_quoted_strings(s: &str) -> String {
    let mut out = String::with_capacity(s.len());
    let chars: Vec<char> = s.chars().collect();
    let mut i = 0;
    while i < chars.len() {
        if chars[i] == '"' {
            out.push_str("\"\"");
            i += 1;
            while i < chars.len() {
                if chars[i] == '"' {
                    if i + 1 < chars.len() && chars[i + 1] == '"' {
                        i += 2;
                    } else {
                        i += 1;
                        break;
                    }
                } else {
                    i += 1;
                }
            }
        } else {
            out.push(chars[i]);
            i += 1;
        }
    }
    out
}

fn strip_sheet_single_quotes(s: &str) -> String {
    let mut out = String::with_capacity(s.len());
    let chars: Vec<char> = s.chars().collect();
    let mut i = 0;
    while i < chars.len() {
        if chars[i] == '\'' {
            let mut j = i + 1;
            while j < chars.len() && chars[j] != '\'' {
                j += 1;
            }
            if j + 1 < chars.len() && chars[j] == '\'' && chars[j + 1] == '!' {
                out.push_str("''");
                i = j + 1;
                continue;
            }
        }
        out.push(chars[i]);
        i += 1;
    }
    out
}

fn validate_formulas(text: &str) -> Result<(), String> {
    let lower = text.to_ascii_lowercase();
    if lower.contains("auto_open") || lower.contains("auto_close") {
        return Err(INVALID_WORKBOOK_ERR.to_string());
    }

    let safe_set: HashSet<&str> = SAFE_FORMULA_FUNCTIONS.iter().copied().collect();
    let formula_tags = [
        "f",
        "formula",
        "definedname",
        "formula1",
        "formula2",
        "calculatedcolumnformula",
        "totalsrowformula",
    ];

    let mut pos = 0;
    while let Some(rel_lt) = text[pos..].find('<') {
        let tag_start = pos + rel_lt;
        let Some(rel_gt) = text[tag_start + 1..].find('>') else {
            break;
        };
        let tag_end = tag_start + 1 + rel_gt;
        let inside = &text[tag_start + 1..tag_end];
        pos = tag_end + 1;

        if inside.starts_with('/') || inside.starts_with('?') || inside.ends_with('/') {
            continue;
        }
        let full_tag = inside
            .split(|c: char| c.is_whitespace() || c == '/')
            .next()
            .unwrap_or("");
        let local = full_tag.rsplit(':').next().unwrap_or(full_tag);
        if !formula_tags.contains(&local.to_ascii_lowercase().as_str()) {
            continue;
        }

        let Some(rel_next_lt) = text[pos..].find('<') else {
            return Err(INVALID_WORKBOOK_ERR.to_string());
        };
        let close_pos = pos + rel_next_lt;
        let expected_close = format!("</{}", full_tag);
        if !text[close_pos..]
            .to_ascii_lowercase()
            .starts_with(&expected_close.to_ascii_lowercase())
        {
            return Err(INVALID_WORKBOOK_ERR.to_string());
        }

        let raw_formula = &text[pos..close_pos];
        let decoded = entity_text(raw_formula)?;
        let no_strings = strip_double_quoted_strings(&decoded);
        if no_strings.contains('[')
            || no_strings.contains(']')
            || no_strings.contains('|')
            || no_strings.contains('\\')
            || no_strings.contains(":/")
        {
            return Err(INVALID_WORKBOOK_ERR.to_string());
        }

        let cleaned = strip_sheet_single_quotes(&no_strings);
        let chars: Vec<char> = cleaned.chars().collect();
        let mut idx = 0;
        while idx < chars.len() {
            if chars[idx].is_alphabetic() || chars[idx].is_ascii_digit() || matches!(chars[idx], '_' | '.') {
                let start = idx;
                while idx < chars.len()
                    && (chars[idx].is_alphabetic()
                        || chars[idx].is_ascii_digit()
                        || matches!(chars[idx], '_' | '.'))
                {
                    idx += 1;
                }
                let ident: String = chars[start..idx].iter().collect();
                let mut look = idx;
                while look < chars.len() && chars[look].is_whitespace() {
                    look += 1;
                }
                if look < chars.len() && chars[look] == '(' {
                    let mut upper = ident.to_ascii_uppercase();
                    loop {
                        if let Some(rest) = upper.strip_prefix("_XLFN.") {
                            upper = rest.to_string();
                        } else if let Some(rest) = upper.strip_prefix("_XLWS.") {
                            upper = rest.to_string();
                        } else {
                            break;
                        }
                    }
                    if !safe_set.contains(upper.as_str()) {
                        return Err(INVALID_WORKBOOK_ERR.to_string());
                    }
                }
            } else {
                idx += 1;
            }
        }
    }
    Ok(())
}

fn is_allowed_workbook_part_path(part: &str) -> bool {
    if part.eq_ignore_ascii_case("[Content_Types].xml") || part.eq_ignore_ascii_case("_rels/.rels") {
        return true;
    }
    let lower = part.to_ascii_lowercase();
    if let Some(doc_prop) = lower.strip_prefix("docprops/") {
        if let Some(stem) = doc_prop.strip_suffix(".xml") {
            return !stem.is_empty()
                && stem
                    .chars()
                    .all(|c| c.is_ascii_alphanumeric() || matches!(c, '_' | '.' | '-'));
        }
        return false;
    }
    if let Some(xl_rest) = lower.strip_prefix("xl/") {
        return !xl_rest.is_empty()
            && xl_rest
                .chars()
                .all(|c| c.is_ascii_lowercase() || c.is_ascii_digit() || matches!(c, '_' | '.' | '/' | '-'));
    }
    false
}

fn is_allowed_binary_workbook_part(part: &str) -> bool {
    let lower = part.to_ascii_lowercase();
    if let Some(media) = lower.strip_prefix("xl/media/") {
        if let Some((stem, ext)) = media.rsplit_once('.') {
            let valid_stem = !stem.is_empty()
                && stem
                    .chars()
                    .all(|c| c.is_ascii_alphanumeric() || matches!(c, '_' | '.' | '-'));
            let valid_ext = matches!(
                ext,
                "png" | "jpg" | "jpeg" | "gif" | "bmp" | "emf" | "wmf" | "tif" | "tiff"
            );
            return valid_stem && valid_ext;
        }
    }
    if let Some(ps) = lower.strip_prefix("xl/printersettings/printersettings") {
        if let Some(digits) = ps.strip_suffix(".bin") {
            return !digits.is_empty() && digits.chars().all(|c| c.is_ascii_digit());
        }
    }
    false
}

/// 深度安全验证 Excel `.xlsx` 工作簿字节，通过后返回原始字节副本。
pub fn validate_workbook(input: &[u8]) -> Result<Vec<u8>, String> {
    let parts = read_office_archive(input)?;
    let ct_bytes = parts
        .get("[Content_Types].xml")
        .ok_or_else(|| INVALID_WORKBOOK_ERR.to_string())?;
    let types = entity_text(&source_xml(ct_bytes)?)?;
    let expected_main = format!("{}.main+xml", SHEET_TYPE);
    if !types.contains(&expected_main)
        || contains_forbidden_keyword(
            &types,
            &[
                "macroenabled",
                "vbaproject",
                "activex",
                "controlproperties",
                "externallink",
                "connections",
                "oleobject",
                "webextension",
                "taskpane",
                "customui",
            ],
        )
        || !parts.contains_key("xl/workbook.xml")
        || !parts.contains_key("xl/_rels/workbook.xml.rels")
        || !parts.contains_key("_rels/.rels")
    {
        return Err(INVALID_WORKBOOK_ERR.to_string());
    }

    for (part, bytes) in &parts {
        if !is_allowed_workbook_part_path(part) {
            return Err(INVALID_WORKBOOK_ERR.to_string());
        }
        if contains_forbidden_keyword(
            part,
            &[
                "macro",
                "vba",
                "activex",
                "controls",
                "connections",
                "querytables",
                "externallinks",
                "externaldata",
                "embeddings",
                "webextensions",
                "taskpanes",
                "customui",
                "richdata",
                "model/",
            ],
        ) {
            return Err(INVALID_WORKBOOK_ERR.to_string());
        }
        let lower = part.to_ascii_lowercase();
        if lower.ends_with(".xml") || lower.ends_with(".rels") {
            let text = source_xml(bytes)?;
            if lower.ends_with(".rels") {
                validate_relations(&text)?;
            } else if lower.starts_with("xl/") {
                validate_formulas(&text)?;
            }
        } else if !is_allowed_binary_workbook_part(part) {
            return Err(INVALID_WORKBOOK_ERR.to_string());
        }
    }

    Ok(input.to_vec())
}

/// 将多个内存文件打包为无压缩标准 ZIP（用于快速构造临时 OLE 宿主 `.docx` 包）。
pub fn store_zip(parts: &[(&str, &[u8])]) -> Vec<u8> {
    let mut files = Vec::new();
    let mut directory = Vec::new();
    let mut offset: u32 = 0;

    for (name, bytes) in parts {
        let key = name.as_bytes();
        let hash = crc32fast::hash(bytes);
        let len = bytes.len() as u32;
        let key_len = key.len() as u16;

        let mut local = [0u8; 30];
        local[0..4].copy_from_slice(&0x0403_4B50u32.to_le_bytes());
        local[4..6].copy_from_slice(&20u16.to_le_bytes());
        local[14..18].copy_from_slice(&hash.to_le_bytes());
        local[18..22].copy_from_slice(&len.to_le_bytes());
        local[22..26].copy_from_slice(&len.to_le_bytes());
        local[26..28].copy_from_slice(&key_len.to_le_bytes());

        let mut row = [0u8; 46];
        row[0..4].copy_from_slice(&0x0201_4B50u32.to_le_bytes());
        row[4..6].copy_from_slice(&20u16.to_le_bytes());
        row[6..8].copy_from_slice(&20u16.to_le_bytes());
        row[16..20].copy_from_slice(&hash.to_le_bytes());
        row[20..24].copy_from_slice(&len.to_le_bytes());
        row[24..28].copy_from_slice(&len.to_le_bytes());
        row[28..30].copy_from_slice(&key_len.to_le_bytes());
        row[42..46].copy_from_slice(&offset.to_le_bytes());

        files.extend_from_slice(&local);
        files.extend_from_slice(key);
        files.extend_from_slice(bytes);

        directory.extend_from_slice(&row);
        directory.extend_from_slice(key);

        offset += 30 + (key.len() as u32) + len;
    }

    let count = parts.len() as u16;
    let dir_size = directory.len() as u32;
    let mut end = [0u8; 22];
    end[0..4].copy_from_slice(&0x0605_4B50u32.to_le_bytes());
    end[8..10].copy_from_slice(&count.to_le_bytes());
    end[10..12].copy_from_slice(&count.to_le_bytes());
    end[12..16].copy_from_slice(&dir_size.to_le_bytes());
    end[16..20].copy_from_slice(&offset.to_le_bytes());

    let mut out = Vec::with_capacity(files.len() + directory.len() + 22);
    out.extend_from_slice(&files);
    out.extend_from_slice(&directory);
    out.extend_from_slice(&end);
    out
}

/// 程序化生成 240×112 绿色边框网格 Excel 占位 PNG 图像。
pub fn worksheet_placeholder_png() -> Vec<u8> {
    let width = 240usize;
    let height = 112usize;
    let stride = width * 3 + 1;
    let mut pixels = vec![0u8; stride * height];

    for y in 0..height {
        for x in 0..width {
            let dark = y == 0 || y == height - 1 || x == 0 || x == width - 1;
            let grid = y % 22 == 0 || x % 59 == 0;
            let (r, g, b) = if dark {
                (34, 112, 75)
            } else if grid {
                (199, 220, 211)
            } else if y < 22 {
                (226, 239, 233)
            } else {
                (255, 255, 255)
            };
            let i = y * stride + x * 3 + 1;
            pixels[i] = r;
            pixels[i + 1] = g;
            pixels[i + 2] = b;
        }
    }

    fn png_chunk(name: &[u8; 4], data: &[u8]) -> Vec<u8> {
        let mut out = Vec::with_capacity(12 + data.len());
        out.extend_from_slice(&(data.len() as u32).to_be_bytes());
        out.extend_from_slice(name);
        out.extend_from_slice(data);
        let mut hasher = Crc32Hasher::new();
        hasher.update(name);
        hasher.update(data);
        out.extend_from_slice(&hasher.finalize().to_be_bytes());
        out
    }

    let mut ihdr = [0u8; 13];
    ihdr[0..4].copy_from_slice(&(width as u32).to_be_bytes());
    ihdr[4..8].copy_from_slice(&(height as u32).to_be_bytes());
    ihdr[8] = 8;
    ihdr[9] = 2;

    let compressed = compress_to_vec_zlib(&pixels, 6);
    let mut png = Vec::new();
    png.extend_from_slice(&[137, 80, 78, 71, 13, 10, 26, 10]);
    png.extend_from_slice(&png_chunk(b"IHDR", &ihdr));
    png.extend_from_slice(&png_chunk(b"IDAT", &compressed));
    png.extend_from_slice(&png_chunk(b"IEND", &[]));
    png
}

/// 将已校验的 Excel 工作簿封装为带 OLEObject 嵌入部件的 `.docx` 包。
pub fn edit_word_package(
    workbook: &[u8],
    geometry_width: Option<f64>,
    geometry_height: Option<f64>,
    guide: bool,
) -> Vec<u8> {
    let w_px = geometry_width
        .filter(|n| n.is_finite())
        .unwrap_or(240.0)
        .clamp(64.0, 640.0);
    let h_px = geometry_height
        .filter(|n| n.is_finite())
        .unwrap_or(112.0)
        .clamp(32.0, 480.0);
    let width = (w_px * 15.0).round() as i64;
    let height = (h_px * 15.0).round() as i64;

    let instructions = if guide {
        "<w:p><w:r><w:t>双击工作表编辑，完成后保存并关闭此文档。</w:t></w:r></w:p>"
    } else {
        ""
    };

    let pt_w = (width as f64) / 20.0;
    let pt_h = (height as f64) / 20.0;
    let drawing = format!(
        "<w:object w:dxaOrig=\"{width}\" w:dyaOrig=\"{height}\">\
<v:shapetype id=\"_x0000_t75\" coordsize=\"21600,21600\" o:spt=\"75\" o:preferrelative=\"t\" path=\"m,l,21600,21600,21600,21600,xe\" filled=\"f\" stroked=\"f\"><v:stroke joinstyle=\"miter\"/><v:path o:extrusionok=\"f\" gradientshapeok=\"t\" o:connecttype=\"rect\"/><o:lock v:ext=\"edit\" aspectratio=\"t\"/></v:shapetype>\
<v:shape id=\"_x0000_i1027\" type=\"#_x0000_t75\" style=\"width:{pt_w}pt;height:{pt_h}pt\" o:ole=\"\"><v:imagedata r:id=\"rId1\" o:title=\"\"/></v:shape>\
<o:OLEObject Type=\"Embed\" ProgID=\"Excel.Sheet.12\" ShapeID=\"_x0000_i1027\" DrawAspect=\"Content\" ObjectID=\"_1856777222\" r:id=\"rId2\"/></w:object>"
    );

    let content_types = format!(
        "{XML_HEADER}<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">\
<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>\
<Default Extension=\"xml\" ContentType=\"application/xml\"/>\
<Default Extension=\"png\" ContentType=\"image/png\"/>\
<Default Extension=\"xlsx\" ContentType=\"{SHEET_TYPE}\"/>\
<Override PartName=\"/word/document.xml\" ContentType=\"{WORD_MAIN_TYPE}\"/></Types>"
    );

    let root_rels = format!(
        "{XML_HEADER}<Relationships xmlns=\"{PACKAGE_RELS}\">\
<Relationship Id=\"rId1\" Type=\"{OFFICE_RELS}/officeDocument\" Target=\"word/document.xml\"/></Relationships>"
    );

    let document_xml = format!(
        "{XML_HEADER}<w:document xmlns:w=\"{WORD_NS}\" xmlns:r=\"{OFFICE_RELS}\" xmlns:o=\"urn:schemas-microsoft-com:office:office\" xmlns:v=\"urn:schemas-microsoft-com:vml\"><w:body>\
{instructions}<w:p><w:r>{drawing}</w:r></w:p><w:sectPr><w:pgSz w:w=\"11906\" w:h=\"16838\"/><w:pgMar w:top=\"1440\" w:right=\"1440\" w:bottom=\"1440\" w:left=\"1440\"/></w:sectPr></w:body></w:document>"
    );

    let doc_rels = format!(
        "{XML_HEADER}<Relationships xmlns=\"{PACKAGE_RELS}\">\
<Relationship Id=\"rId1\" Type=\"{OFFICE_RELS}/image\" Target=\"media/sheet.png\"/>\
<Relationship Id=\"rId2\" Type=\"{OFFICE_RELS}/package\" Target=\"embeddings/Worksheet.xlsx\"/></Relationships>"
    );

    let preview = worksheet_placeholder_png();
    store_zip(&[
        ("[Content_Types].xml", content_types.as_bytes()),
        ("_rels/.rels", root_rels.as_bytes()),
        ("word/document.xml", document_xml.as_bytes()),
        ("word/_rels/document.xml.rels", doc_rels.as_bytes()),
        ("word/media/sheet.png", &preview),
        ("word/embeddings/Worksheet.xlsx", workbook),
    ])
}

/// 从外部 Word 编辑保存后的临时 `.docx` 中提取并重新安全校验嵌入的 `.xlsx` 工作簿。
pub fn extract_edited_worksheet(docx_bytes: &[u8]) -> Result<Vec<u8>, String> {
    let items = read_office_archive(docx_bytes)?;
    let doc_bytes = items
        .get("word/document.xml")
        .ok_or_else(|| "临时文档需要保留一个嵌入的 Excel 工作表".to_string())?;
    let body = source_xml(doc_bytes)?;
    let lower_body = body.to_ascii_lowercase();
    let has_ole = lower_body.contains("oleobject")
        && (lower_body.contains("progid=\"excel.sheet.12\"")
            || lower_body.contains("progid='excel.sheet.12'"))
        && (lower_body.contains("type=\"embed\"") || lower_body.contains("type='embed'"));

    let workbook_parts: Vec<&Vec<u8>> = items
        .iter()
        .filter(|(part, _)| {
            let lower = part.to_ascii_lowercase();
            if let Some(rest) = lower.strip_prefix("word/embeddings/") {
                !rest.contains('/') && rest.ends_with(".xlsx") && rest.len() > 5
            } else {
                false
            }
        })
        .map(|(_, data)| data)
        .collect();

    let has_macro = items.keys().any(|part| {
        let l = part.to_ascii_lowercase();
        l.contains("vbaproject") || l.contains("activex")
    });

    if !has_ole || workbook_parts.len() != 1 || has_macro {
        return Err("临时文档需要保留一个嵌入的 Excel 工作表".to_string());
    }
    validate_workbook(workbook_parts[0])
}

/// 在 ProseMirror 文档 JSON 树中查找指定 `objectId` 的 `wordOle` 节点 `attrs`。
pub fn find_ole_drawing_attrs<'a>(document: &'a Value, id: &str) -> Option<&'a Value> {
    if id.is_empty() || id.len() > 120 {
        return None;
    }
    let mut stack = vec![document.get("content")?];
    while let Some(node) = stack.pop() {
        if node.get("type").and_then(Value::as_str) == Some("wordOle") {
            if let Some(attrs) = node.get("attrs") {
                if attrs.get("objectId").and_then(Value::as_str) == Some(id) {
                    return Some(attrs);
                }
            }
        }
        if let Some(children) = node.get("content").and_then(Value::as_array) {
            for child in children {
                stack.push(child);
            }
        }
    }
    None
}

/// 计算文档与内部所有 OLE 嵌入对象中最严格的 Windows ZoneId（`-1..=4`）。
pub fn ole_document_zone(document: &Value) -> i32 {
    let valid = |v: i64| (0..=4).contains(&v);
    let mut zone = document
        .get("sourceZone")
        .and_then(Value::as_i64)
        .filter(|&v| valid(v))
        .map(|v| v as i32)
        .unwrap_or(-1);

    if let Some(root) = document.get("content") {
        let mut stack = vec![root];
        while let Some(node) = stack.pop() {
            if node.get("type").and_then(Value::as_str) == Some("wordOle") {
                if let Some(z) = node
                    .get("attrs")
                    .and_then(|a| a.get("oleZone"))
                    .and_then(Value::as_i64)
                    .filter(|&v| valid(v))
                {
                    zone = zone.max(z as i32);
                }
            }
            if let Some(children) = node.get("content").and_then(Value::as_array) {
                for child in children {
                    stack.push(child);
                }
            }
        }
    }
    zone
}

/// 从 `wordOle` 节点的 `attrs` JSON 中提取嵌入的 Excel `.xlsx` 二进制字节。
pub fn extract_ole_worksheet_from_attrs(attrs: &Value) -> Result<Vec<u8>, String> {
    let linked = attrs.get("linked").and_then(Value::as_bool).unwrap_or(false);
    let prog_id = attrs
        .get("programId")
        .and_then(Value::as_str)
        .unwrap_or("")
        .to_ascii_lowercase();
    let refs = attrs
        .get("nativeDrawing")
        .and_then(|nd| nd.get("references"))
        .and_then(Value::as_array);

    if linked || prog_id != "excel.sheet.12" || refs.is_none() {
        return Err("仅嵌入的 Excel 工作表可进行此项编辑".to_string());
    }

    let asset_idx = refs
        .unwrap()
        .iter()
        .find(|item| {
            item.get("type").and_then(Value::as_str) == Some(PACKAGE_REL_TYPE)
                && item.get("external").and_then(Value::as_bool) != Some(true)
                && item.get("asset").and_then(Value::as_u64).is_some()
        })
        .and_then(|item| item.get("asset"))
        .and_then(Value::as_u64)
        .map(|i| i as usize);

    let part = asset_idx.and_then(|idx| {
        attrs
            .get("nativeDrawing")
            .and_then(|nd| nd.get("assets"))
            .and_then(Value::as_array)
            .and_then(|arr| arr.get(idx))
    });

    let Some(part) = part else {
        return Err("此对象缺少可编辑的 Excel 工作簿部件".to_string());
    };
    let part_type = part.get("type").and_then(Value::as_str).unwrap_or("");
    let ext = part.get("extension").and_then(Value::as_str).unwrap_or("");
    let data = part.get("data").and_then(Value::as_str).unwrap_or("");

    if part_type != SHEET_TYPE
        || ext != "xlsx"
        || data.is_empty()
        || data.len() > MAX_ENCODED_WORKBOOK
    {
        return Err("此对象缺少可编辑的 Excel 工作簿部件".to_string());
    }

    BASE64
        .decode(data)
        .map_err(|_| "此对象缺少可编辑的 Excel 工作簿部件".to_string())
}

#[cfg(test)]
mod tests {
    use super::*;

    fn make_valid_xlsx(formula: Option<&str>) -> Vec<u8> {
        let ct = format!(
            "{XML_HEADER}<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">\
<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>\
<Default Extension=\"xml\" ContentType=\"application/xml\"/>\
<Override PartName=\"/xl/workbook.xml\" ContentType=\"{SHEET_TYPE}.main+xml\"/>\
<Override PartName=\"/xl/worksheets/sheet1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/></Types>"
        );
        let root_rels = format!(
            "{XML_HEADER}<Relationships xmlns=\"{PACKAGE_RELS}\">\
<Relationship Id=\"rId1\" Type=\"{OFFICE_RELS}/officeDocument\" Target=\"xl/workbook.xml\"/></Relationships>"
        );
        let wb = format!(
            "{XML_HEADER}<workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"{OFFICE_RELS}\">\
<sheets><sheet name=\"Sheet1\" sheetId=\"1\" r:id=\"rId1\"/></sheets></workbook>"
        );
        let wb_rels = format!(
            "{XML_HEADER}<Relationships xmlns=\"{PACKAGE_RELS}\">\
<Relationship Id=\"rId1\" Type=\"{OFFICE_RELS}/worksheet\" Target=\"worksheets/sheet1.xml\"/></Relationships>"
        );
        let f_xml = formula
            .map(|f| format!("<f>{f}</f>"))
            .unwrap_or_default();
        let sheet = format!(
            "{XML_HEADER}<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">\
<sheetData><row r=\"1\"><c r=\"A1\">{f_xml}<v>42</v></c></row></sheetData></worksheet>"
        );
        store_zip(&[
            ("[Content_Types].xml", ct.as_bytes()),
            ("_rels/.rels", root_rels.as_bytes()),
            ("xl/workbook.xml", wb.as_bytes()),
            ("xl/_rels/workbook.xml.rels", wb_rels.as_bytes()),
            ("xl/worksheets/sheet1.xml", sheet.as_bytes()),
        ])
    }

    #[test]
    fn test_valid_workbook_and_edit_word_package_roundtrip() {
        let xlsx = make_valid_xlsx(Some("SUM(B1:B10)"));
        let validated = validate_workbook(&xlsx).expect("valid workbook should pass");
        let docx = edit_word_package(&validated, Some(300.0), Some(150.0), true);
        let extracted = extract_edited_worksheet(&docx).expect("should extract embedded xlsx");
        assert_eq!(extracted, xlsx);
    }

    #[test]
    fn test_rejects_dangerous_formula_in_workbook() {
        let bad_xlsx = make_valid_xlsx(Some("WEBSERVICE(\"https://evil.example\")"));
        assert!(validate_workbook(&bad_xlsx).is_err());
    }

    #[test]
    fn test_placeholder_png_header() {
        let png = worksheet_placeholder_png();
        assert_eq!(&png[0..8], &[137, 80, 78, 71, 13, 10, 26, 10]);
    }
}
