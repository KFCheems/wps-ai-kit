use crate::rag::{chunk_text, extract_file_text, RefDoc};
use serde::Serialize;
use serde_json::{json, Value};
use std::collections::HashSet;
use std::fs;
use std::path::{Path, PathBuf};

const WORKSPACE_EXTS: &[&str] = &["docx", "pptx", "xlsx", "md", "txt", "csv", "json"];

#[derive(Debug, Clone, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct WorkspaceFileSummary {
    pub name: String,
    pub rel_path: String,
    pub ext: String,
    pub chars: usize,
}

#[derive(Default)]
pub struct WorkspaceState {
    pub root: Option<PathBuf>,
    pub docs: Vec<RefDoc>,
    pub summaries: Vec<WorkspaceFileSummary>,
}

fn collect_files(dir: &Path, depth: usize, out: &mut Vec<PathBuf>) {
    if depth > 3 || out.len() >= 60 {
        return;
    }
    let entries = match fs::read_dir(dir) {
        Ok(e) => e,
        Err(_) => return,
    };
    for ent in entries.flatten() {
        let p = ent.path();
        let name = ent.file_name().to_string_lossy().to_string();
        if name.starts_with('.') || name.starts_with("~$") || name == "node_modules" || name == "target" {
            continue;
        }
        if p.is_dir() {
            collect_files(&p, depth + 1, out);
        } else if p.is_file() {
            let ext = p.extension().and_then(|e| e.to_str()).unwrap_or("").to_ascii_lowercase();
            if WORKSPACE_EXTS.contains(&ext.as_str()) {
                out.push(p);
                if out.len() >= 60 {
                    break;
                }
            }
        }
    }
}

pub fn index_workspace(dir: &Path) -> Result<WorkspaceState, String> {
    if !dir.is_dir() {
        return Err("项目目录不存在".into());
    }
    let mut files = Vec::new();
    collect_files(dir, 0, &mut files);
    let mut docs = Vec::new();
    let mut summaries = Vec::new();

    for (idx, f) in files.iter().enumerate() {
        if let Ok(txt) = extract_file_text(f) {
            let chars = txt.chars().count();
            if chars == 0 {
                continue;
            }
            let name = f.file_name().and_then(|n| n.to_str()).unwrap_or("doc").to_string();
            let rel_path = f
                .strip_prefix(dir)
                .map(|p| p.to_string_lossy().to_string())
                .unwrap_or_else(|_| name.clone());
            let ext = f.extension().and_then(|e| e.to_str()).unwrap_or("").to_ascii_lowercase();
            let chunks = chunk_text(&txt, 700);
            docs.push(RefDoc {
                id: format!("ws_{}", idx),
                name: name.clone(),
                chars,
                chunks,
            });
            summaries.push(WorkspaceFileSummary {
                name,
                rel_path,
                ext,
                chars,
            });
        }
    }

    Ok(WorkspaceState {
        root: Some(dir.to_path_buf()),
        docs,
        summaries,
    })
}

/// Extract `@filename` mentions from a prompt or query and retrieve matching chunks from workspace docs.
pub fn retrieve_at_mentions(ws: &WorkspaceState, query: &str, max_chars: usize) -> String {
    if ws.docs.is_empty() || !query.contains('@') {
        return String::new();
    }
    let mut mentioned_names: HashSet<String> = HashSet::new();
    for token in query.split_whitespace() {
        if let Some(rest) = token.strip_prefix('@') {
            let clean = rest
                .trim_matches(|c: char| matches!(c, '，' | '。' | ',' | '.' | '：' | ':' | '；' | ';'))
                .to_ascii_lowercase();
            if !clean.is_empty() {
                mentioned_names.insert(clean);
            }
        }
    }
    if mentioned_names.is_empty() {
        return String::new();
    }

    let mut out = String::new();
    for doc in &ws.docs {
        let low_name = doc.name.to_ascii_lowercase();
        let matched = mentioned_names.iter().any(|m| low_name.contains(m));
        if !matched {
            continue;
        }
        for chunk in doc.chunks.iter().take(3) {
            let block = format!("[@{}]\n{}\n\n", doc.name, chunk);
            if out.chars().count() + block.chars().count() > max_chars {
                return out;
            }
            out.push_str(&block);
        }
    }
    out
}

/// Cross-check Excel/CSV rows in workspace against current Word document text
pub fn cross_check_excel_to_word(ws: &WorkspaceState, word_text: &str) -> Value {
    let mut mismatches = Vec::new();
    let mut checked = 0usize;

    for doc in &ws.docs {
        let low = doc.name.to_ascii_lowercase();
        if !low.ends_with(".xlsx") && !low.ends_with(".csv") {
            continue;
        }
        for chunk in &doc.chunks {
            for line in chunk.lines() {
                let cols: Vec<&str> = line
                    .split(|c| c == '\t' || c == ',' || c == '|')
                    .map(|s| s.trim())
                    .filter(|s| !s.is_empty())
                    .collect();
                if cols.len() < 2 {
                    continue;
                }
                // Heuristic: find a Chinese/descriptive item name (>= 4 chars) and a numeric quantity in same row
                let item_name = cols.iter().find(|c| c.chars().count() >= 4 && !c.chars().all(|ch| ch.is_ascii_digit() || ch == '.'));
                let qty = cols.iter().find(|c| c.len() <= 8 && c.chars().all(|ch| ch.is_ascii_digit()) && c.parse::<u64>().ok().map(|v| v >= 2 && v <= 100000).unwrap_or(false));
                if let (Some(name), Some(q)) = (item_name, qty) {
                    if word_text.contains(name) {
                        checked += 1;
                        // Look at window around name in word_text
                        if let Some(pos) = word_text.find(name) {
                            let window: String = word_text[pos..].chars().take(60).collect();
                            if !window.contains(q) {
                                mismatches.push(json!({
                                    "sourceFile": doc.name,
                                    "item": name,
                                    "excelValue": q,
                                    "wordExcerpt": window
                                }));
                                if mismatches.len() >= 25 {
                                    break;
                                }
                            }
                        }
                    }
                }
            }
        }
    }

    json!({
        "ok": true,
        "checkedItems": checked,
        "mismatches": mismatches
    })
}
