use serde::{Deserialize, Serialize};
use std::collections::HashSet;
use std::fs::{self, File};
use std::io::Read;
use std::path::Path;
use zip::ZipArchive;

#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct RefDoc {
    pub id: String,
    pub name: String,
    pub chars: usize,
    #[serde(skip_serializing)]
    pub chunks: Vec<String>,
}

fn strip_xml_tags(xml: &str) -> String {
    let mut out = String::with_capacity(xml.len() / 2);
    let mut in_tag = false;
    let mut last_space = true;
    for ch in xml.chars() {
        match ch {
            '<' => {
                in_tag = true;
                if !last_space {
                    out.push(' ');
                    last_space = true;
                }
            }
            '>' => in_tag = false,
            _ if !in_tag => {
                if ch.is_whitespace() {
                    if !last_space {
                        out.push(' ');
                        last_space = true;
                    }
                } else {
                    out.push(ch);
                    last_space = false;
                }
            }
            _ => {}
        }
    }
    out.replace("&amp;", "&")
        .replace("&lt;", "<")
        .replace("&gt;", ">")
        .replace("&quot;", "\"")
        .replace("&apos;", "'")
}

fn extract_ooxml_text(path: &Path, xml_prefix: &str) -> Result<String, String> {
    let f = File::open(path).map_err(|e| format!("打开文件失败: {}", e))?;
    let mut zip = ZipArchive::new(f).map_err(|e| format!("解析压缩文档失败: {}", e))?;
    let mut names: Vec<String> = (0..zip.len())
        .filter_map(|i| zip.by_index(i).ok().map(|zf| zf.name().to_string()))
        .filter(|n| n.starts_with(xml_prefix) && n.ends_with(".xml"))
        .collect();
    names.sort();

    let mut all = String::new();
    for name in names {
        if let Ok(mut entry) = zip.by_name(&name) {
            let mut xml = String::new();
            if entry.read_to_string(&mut xml).is_ok() {
                let text = strip_xml_tags(&xml);
                if !text.trim().is_empty() {
                    all.push_str(text.trim());
                    all.push('\n');
                }
            }
        }
    }
    Ok(all)
}

pub fn extract_file_text(path: &Path) -> Result<String, String> {
    let ext = path
        .extension()
        .and_then(|e| e.to_str())
        .unwrap_or("")
        .to_ascii_lowercase();
    match ext.as_str() {
        "txt" | "md" | "csv" | "json" | "log" | "yaml" | "yml" | "xml" => {
            fs::read_to_string(path).map_err(|e| format!("读取文本失败: {}", e))
        }
        "docx" => extract_ooxml_text(path, "word/document"),
        "pptx" => extract_ooxml_text(path, "ppt/slides/slide"),
        "xlsx" => extract_ooxml_text(path, "xl/sharedStrings"),
        _ => Err(format!("暂不支持 .{} 参考文件（支持 docx/pptx/xlsx/md/txt/csv/json）", ext)),
    }
}

pub fn chunk_text(text: &str, max_chars: usize) -> Vec<String> {
    let mut chunks = Vec::new();
    let mut cur = String::new();
    for line in text.lines() {
        let l = line.trim();
        if l.is_empty() {
            continue;
        }
        if cur.chars().count() + l.chars().count() + 1 > max_chars && !cur.is_empty() {
            chunks.push(cur);
            cur = String::new();
        }
        if !cur.is_empty() {
            cur.push('\n');
        }
        cur.push_str(l);
    }
    if !cur.is_empty() {
        chunks.push(cur);
    }
    chunks
}

fn tokenize(s: &str) -> HashSet<String> {
    let mut set = HashSet::new();
    let mut word = String::new();
    let chars: Vec<char> = s.chars().collect();
    for (i, &c) in chars.iter().enumerate() {
        if c.is_ascii_alphanumeric() {
            word.push(c.to_ascii_lowercase());
        } else {
            if word.len() >= 2 {
                set.insert(std::mem::take(&mut word));
            } else {
                word.clear();
            }
            if crate::ocr::is_cjk(c) {
                set.insert(c.to_string());
                if i + 1 < chars.len() && crate::ocr::is_cjk(chars[i + 1]) {
                    let mut bi = String::new();
                    bi.push(c);
                    bi.push(chars[i + 1]);
                    set.insert(bi);
                }
            }
        }
    }
    if word.len() >= 2 {
        set.insert(word);
    }
    set
}

pub fn retrieve_context(docs: &[RefDoc], query: &str, top_k: usize, max_total_chars: usize) -> String {
    if docs.is_empty() {
        return String::new();
    }
    let q_tokens = tokenize(query);
    let mut scored: Vec<(usize, &str, &str)> = Vec::new();
    for d in docs {
        for c in &d.chunks {
            let c_tokens = tokenize(c);
            let score = q_tokens.intersection(&c_tokens).count();
            scored.push((score, d.name.as_str(), c.as_str()));
        }
    }
    scored.sort_by(|a, b| b.0.cmp(&a.0));
    let mut out = String::new();
    let mut used = 0usize;
    for (_, name, chunk) in scored.into_iter().take(top_k) {
        let len = chunk.chars().count();
        if used + len > max_total_chars && used > 0 {
            break;
        }
        out.push_str(&format!("[参考: {}]\n{}\n\n", name, chunk));
        used += len;
    }
    out
}
