use serde::{Deserialize, Serialize};
use serde_json::{json, Value};
use std::collections::{HashMap, HashSet};
use std::fs::File;
use std::io::Read;
use std::path::Path;
use zip::ZipArchive;

/// FNV-1a 64-bit fast deterministic hash for paragraph dirty-checking & anchor verification.
pub fn fnv1a_64(text: &str) -> u64 {
    let mut h: u64 = 0xcbf29ce484222325;
    for b in text.as_bytes() {
        h ^= *b as u64;
        h = h.wrapping_mul(0x100000001b3);
    }
    h
}

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct IndexedParagraph {
    pub paragraph_index: usize, // 1-based Word paragraph index
    pub text: String,
    pub style: String,
    pub heading_level: u8, // 0 = body, 1..=4 = heading
    pub section_path: String,
    pub hash: u64,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct SectionNode {
    pub id: usize,
    pub level: u8,
    pub title: String,
    pub path: String,
    pub start_para: usize,
    pub end_para: usize,
    pub char_count: usize,
    pub summary: String,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct TableGrid {
    pub table_index: usize, // 1-based
    pub section_path: String,
    pub rows: usize,
    pub cols: usize,
    pub headers: Vec<String>,
    pub grid: Vec<Vec<String>>,
    pub preview: String,
}

impl TableGrid {
    pub fn to_markdown(&self, max_rows: usize) -> String {
        if self.grid.is_empty() {
            return String::new();
        }
        let mut out = String::new();
        let take_n = self.grid.len().min(max_rows.max(1));
        for (r_idx, row) in self.grid.iter().take(take_n).enumerate() {
            out.push('|');
            for cell in row {
                let clean = cell.replace('\n', " ").replace('|', "｜");
                out.push(' ');
                out.push_str(clean.trim());
                out.push_str(" |");
            }
            out.push('\n');
            if r_idx == 0 {
                out.push('|');
                for _ in row {
                    out.push_str(" --- |");
                }
                out.push('\n');
            }
        }
        if self.grid.len() > take_n {
            out.push_str(&format!("...(共 {} 行，已省略剩余 {} 行)\n", self.grid.len(), self.grid.len() - take_n));
        }
        out
    }
}

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct EntityFact {
    pub kind: String, // "amount" | "date" | "party" | "percent" | "code" | "placeholder"
    pub value: String,
    pub coord: String, // "[P229]" or "[T6:R2:C4]"
    pub paragraph_index: usize,
    pub table_index: usize,
    pub context: String,
}

#[derive(Debug, Clone, Default, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct EntityLedger {
    pub amounts: Vec<EntityFact>,
    pub dates: Vec<EntityFact>,
    pub parties: Vec<EntityFact>,
    pub percents: Vec<EntityFact>,
    pub codes: Vec<EntityFact>,
    pub placeholders: Vec<EntityFact>,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct SearchHit {
    pub coord: String,
    pub kind: String, // "paragraph" | "table_row"
    pub paragraph_index: usize,
    pub table_index: usize,
    pub row_index: usize,
    pub score: f64,
    pub section_path: String,
    pub text: String,
    pub hash: u64,
}

#[derive(Debug, Clone)]
struct IndexDocUnit {
    coord: String,
    kind: &'static str,
    paragraph_index: usize,
    table_index: usize,
    row_index: usize,
    section_path: String,
    text: String,
    hash: u64,
    token_len: usize,
    tf: HashMap<String, usize>,
}

#[derive(Debug, Clone)]
pub struct DocIndex {
    pub doc_name: String,
    pub total_chars: usize,
    pub paragraphs: Vec<IndexedParagraph>,
    pub sections: Vec<SectionNode>,
    pub tables: Vec<TableGrid>,
    pub entities: EntityLedger,
    units: Vec<IndexDocUnit>,
    postings: HashMap<String, Vec<(usize, usize)>>, // term -> Vec<(unit_id, tf)>
    avg_dl: f64,
    para_to_unit: HashMap<usize, usize>,
}

impl DocIndex {
    /// Parse a `.docx` file directly from disk (ZIP + word/document.xml) in milliseconds,
    /// completely bypassing Word COM paragraph-by-paragraph IPC overhead.
    pub fn from_docx_path(path: &Path) -> Result<Self, String> {
        let f = File::open(path).map_err(|e| format!("打开 docx 失败: {}", e))?;
        let mut archive = ZipArchive::new(f).map_err(|e| format!("解析 docx ZIP 失败: {}", e))?;
        let mut xml = String::new();
        {
            let mut entry = archive
                .by_name("word/document.xml")
                .map_err(|e| format!("docx 缺少 word/document.xml: {}", e))?;
            entry
                .read_to_string(&mut xml)
                .map_err(|e| format!("读取 document.xml 失败: {}", e))?;
        }
        let doc_name = path
            .file_name()
            .and_then(|s| s.to_str())
            .unwrap_or("未命名文档.docx")
            .to_string();
        Self::from_ooxml_xml(&doc_name, &xml)
    }

    /// Parse raw WordOpenXML (`word/document.xml` or `ActiveDocument.WordOpenXML`) into a full 4-layer `DocIndex`.
    pub fn from_ooxml_xml(doc_name: &str, xml: &str) -> Result<Self, String> {
        let body = extract_body_slice(xml).unwrap_or(xml);
        let mut raw_paras: Vec<(usize, String, String)> = Vec::new();
        let mut raw_tables: Vec<(usize, Vec<Vec<String>>)> = Vec::new(); // (after_para_idx, grid)

        let bytes = body.as_bytes();
        let mut i = 0usize;
        let mut para_counter = 0usize;

        while i < bytes.len() {
            if bytes[i] == b'<' {
                if starts_with_tag(body, i, "<w:tbl") {
                    if let Some(end_idx) = find_matching_close(body, i, "w:tbl") {
                        let tbl_xml = &body[i..end_idx];
                        let (grid, inner_p_count) = parse_w_tbl(tbl_xml);
                        raw_tables.push((para_counter, grid));
                        // Word's ActiveDocument.Paragraphs counts paragraphs inside tables too
                        para_counter += inner_p_count;
                        i = end_idx;
                        continue;
                    }
                } else if starts_with_tag(body, i, "<w:p") {
                    if let Some(end_idx) = find_matching_close(body, i, "w:p") {
                        let p_xml = &body[i..end_idx];
                        para_counter += 1;
                        let (style, text) = parse_w_p(p_xml);
                        let trimmed = text.trim().to_string();
                        if !trimmed.is_empty() {
                            raw_paras.push((para_counter, style, trimmed));
                        }
                        i = end_idx;
                        continue;
                    }
                }
            }
            i += 1;
        }

        Ok(Self::build_from_parts(doc_name, raw_paras, raw_tables))
    }

    /// Build a `DocIndex` from already-extracted `(paragraph_index, style, text)` and tables
    /// (for legacy `.doc` or COM fallback paths).
    pub fn build_from_parts(
        doc_name: &str,
        raw_paras: Vec<(usize, String, String)>,
        raw_tables: Vec<(usize, Vec<Vec<String>>)>,
    ) -> Self {
        let mut paragraphs: Vec<IndexedParagraph> = Vec::with_capacity(raw_paras.len());
        let mut sections: Vec<SectionNode> = Vec::new();
        let mut stack: Vec<(u8, String)> = Vec::new();
        let mut total_chars = 0usize;

        for (pidx, style, text) in raw_paras {
            let level = detect_heading_level(&style, &text);
            if level > 0 {
                while let Some((top_lvl, _)) = stack.last() {
                    if *top_lvl >= level {
                        stack.pop();
                    } else {
                        break;
                    }
                }
                let title = clip_chars(&text, 48);
                stack.push((level, title.clone()));
                let path = stack.iter().map(|(_, t)| t.as_str()).collect::<Vec<_>>().join(" > ");
                if let Some(prev) = sections.last_mut() {
                    if prev.end_para < pidx.saturating_sub(1) {
                        prev.end_para = pidx.saturating_sub(1);
                    }
                }
                sections.push(SectionNode {
                    id: sections.len() + 1,
                    level,
                    title,
                    path,
                    start_para: pidx,
                    end_para: pidx,
                    char_count: text.chars().count(),
                    summary: String::new(),
                });
            } else if let Some(cur) = sections.last_mut() {
                cur.end_para = pidx;
                cur.char_count += text.chars().count();
                if cur.summary.is_empty() && text.chars().count() >= 8 {
                    cur.summary = clip_chars(&text, 64);
                }
            }

            let section_path = if stack.is_empty() {
                "正文".to_string()
            } else {
                stack.iter().map(|(_, t)| t.as_str()).collect::<Vec<_>>().join(" > ")
            };
            total_chars += text.chars().count();
            let hash = fnv1a_64(&text);
            paragraphs.push(IndexedParagraph {
                paragraph_index: pidx,
                text,
                style,
                heading_level: level,
                section_path,
                hash,
            });
        }

        // Build structured TableGrid list mapped to their enclosing section_path
        let mut tables: Vec<TableGrid> = Vec::with_capacity(raw_tables.len());
        for (idx, (after_para, grid)) in raw_tables.into_iter().enumerate() {
            let t_idx = idx + 1;
            let rows = grid.len();
            let cols = grid.iter().map(|r| r.len()).max().unwrap_or(0);
            let headers: Vec<String> = grid
                .first()
                .map(|r| r.iter().map(|c| clip_chars(c.trim(), 24)).collect())
                .unwrap_or_default();
            let preview = headers
                .iter()
                .filter(|h| !h.is_empty())
                .take(4)
                .cloned()
                .collect::<Vec<_>>()
                .join(" · ");
            let sec_path = paragraphs
                .iter()
                .rev()
                .find(|p| p.paragraph_index <= after_para)
                .map(|p| p.section_path.clone())
                .unwrap_or_else(|| "正文".to_string());
            for row in &grid {
                for cell in row {
                    total_chars += cell.chars().count();
                }
            }
            tables.push(TableGrid {
                table_index: t_idx,
                section_path: sec_path,
                rows,
                cols,
                headers,
                grid,
                preview,
            });
        }

        let entities = extract_entity_ledger(&paragraphs, &tables);

        let mut idx = DocIndex {
            doc_name: doc_name.to_string(),
            total_chars,
            paragraphs,
            sections,
            tables,
            entities,
            units: Vec::new(),
            postings: HashMap::new(),
            avg_dl: 1.0,
            para_to_unit: HashMap::new(),
        };
        idx.rebuild_bm25();
        idx
    }

    fn rebuild_bm25(&mut self) {
        self.units.clear();
        self.postings.clear();
        self.para_to_unit.clear();

        for p in &self.paragraphs {
            let uid = self.units.len();
            let combined = format!("{} {}", p.section_path, p.text);
            let tokens = tokenize_cn_contract(&combined);
            let token_len = tokens.len().max(1);
            let mut tf: HashMap<String, usize> = HashMap::new();
            for t in tokens {
                *tf.entry(t).or_insert(0) += 1;
            }
            for (term, &freq) in &tf {
                self.postings.entry(term.clone()).or_default().push((uid, freq));
            }
            self.para_to_unit.insert(p.paragraph_index, uid);
            self.units.push(IndexDocUnit {
                coord: format!("[P{}]", p.paragraph_index),
                kind: "paragraph",
                paragraph_index: p.paragraph_index,
                table_index: 0,
                row_index: 0,
                section_path: p.section_path.clone(),
                text: p.text.clone(),
                hash: p.hash,
                token_len,
                tf,
            });
        }

        for t in &self.tables {
            let hdr_join = t.headers.join(" ");
            for (r_i, row) in t.grid.iter().enumerate() {
                let row_text = row.join(" | ");
                if row_text.trim().is_empty() {
                    continue;
                }
                let uid = self.units.len();
                let combined = format!("表{} {} {} {}", t.table_index, t.section_path, hdr_join, row_text);
                let tokens = tokenize_cn_contract(&combined);
                let token_len = tokens.len().max(1);
                let mut tf: HashMap<String, usize> = HashMap::new();
                for tok in tokens {
                    *tf.entry(tok).or_insert(0) += 1;
                }
                for (term, &freq) in &tf {
                    self.postings.entry(term.clone()).or_default().push((uid, freq));
                }
                let h = fnv1a_64(&row_text);
                self.units.push(IndexDocUnit {
                    coord: format!("[T{}:R{}]", t.table_index, r_i + 1),
                    kind: "table_row",
                    paragraph_index: 0,
                    table_index: t.table_index,
                    row_index: r_i + 1,
                    section_path: t.section_path.clone(),
                    text: row_text,
                    hash: h,
                    token_len,
                    tf,
                });
            }
        }

        let total_len: usize = self.units.iter().map(|u| u.token_len).sum();
        self.avg_dl = if self.units.is_empty() {
            1.0
        } else {
            (total_len as f64) / (self.units.len() as f64)
        };
    }

    /// Incremental dirty-hash update for a single edited paragraph.
    /// Returns `true` if the paragraph actually changed and was re-indexed, `false` if unchanged (0ms skip).
    pub fn update_paragraph(&mut self, paragraph_index: usize, new_text: &str) -> bool {
        let trimmed = new_text.trim();
        let new_hash = fnv1a_64(trimmed);
        let pos = match self.paragraphs.iter().position(|p| p.paragraph_index == paragraph_index) {
            Some(i) => i,
            None => return false,
        };
        if self.paragraphs[pos].hash == new_hash {
            return false;
        }
        let old_chars = self.paragraphs[pos].text.chars().count();
        let new_chars = trimmed.chars().count();
        self.total_chars = self.total_chars.saturating_sub(old_chars) + new_chars;
        self.paragraphs[pos].text = trimmed.to_string();
        self.paragraphs[pos].hash = new_hash;

        if let Some(&uid) = self.para_to_unit.get(&paragraph_index) {
            // Remove old postings for uid
            let old_terms: Vec<String> = self.units[uid].tf.keys().cloned().collect();
            for term in old_terms {
                if let Some(list) = self.postings.get_mut(&term) {
                    list.retain(|(id, _)| *id != uid);
                }
            }
            let combined = format!("{} {}", self.paragraphs[pos].section_path, trimmed);
            let tokens = tokenize_cn_contract(&combined);
            let token_len = tokens.len().max(1);
            let mut tf: HashMap<String, usize> = HashMap::new();
            for t in tokens {
                *tf.entry(t).or_insert(0) += 1;
            }
            for (term, &freq) in &tf {
                self.postings.entry(term.clone()).or_default().push((uid, freq));
            }
            self.units[uid].text = trimmed.to_string();
            self.units[uid].hash = new_hash;
            self.units[uid].token_len = token_len;
            self.units[uid].tf = tf;
        }
        true
    }

    /// Citation-locked verification before any COM mutation: ensures target paragraph still matches
    /// expected hash or contains the exact quote.
    pub fn verify_anchor(&self, paragraph_index: usize, expected_hash: Option<u64>, quote: &str) -> Result<(), String> {
        let p = self
            .paragraphs
            .iter()
            .find(|x| x.paragraph_index == paragraph_index)
            .ok_or_else(|| format!("索引中不存在第 {} 段", paragraph_index))?;
        if let Some(h) = expected_hash {
            if p.hash != h {
                return Err(format!("第 {} 段内容已变更（哈希不匹配），已中止写回", paragraph_index));
            }
        }
        let q = quote.trim();
        if !q.is_empty() && !p.text.contains(q) {
            return Err(format!("第 {} 段未包含锚定片段「{}」", paragraph_index, q));
        }
        Ok(())
    }

    /// Hybrid Okapi BM25 search with Chinese Bigram + exact clause-number & table-number boosts.
    pub fn search(&self, query: &str, top_k: usize) -> Vec<SearchHit> {
        let q = query.trim();
        if q.is_empty() || self.units.is_empty() {
            return Vec::new();
        }
        let q_tokens = tokenize_cn_contract(q);
        if q_tokens.is_empty() {
            return Vec::new();
        }

        let n_docs = self.units.len() as f64;
        let k1 = 1.5_f64;
        let b = 0.75_f64;
        let mut scores: HashMap<usize, f64> = HashMap::new();

        let uniq_q: HashSet<&String> = q_tokens.iter().collect();
        for term in uniq_q {
            if let Some(plist) = self.postings.get(term) {
                let df = plist.len() as f64;
                let idf = ((n_docs - df + 0.5) / (df + 0.5) + 1.0).ln();
                for &(uid, freq) in plist {
                    let dl = self.units[uid].token_len as f64;
                    let f = freq as f64;
                    let tf_norm = (f * (k1 + 1.0)) / (f + k1 * (1.0 - b + b * dl / self.avg_dl));
                    *scores.entry(uid).or_insert(0.0) += idf * tf_norm;
                }
            }
        }

        // Exact clause/table/substring boost
        let target_table = extract_table_ref(q);
        let q_low = q.to_ascii_lowercase();
        for (&uid, sc) in scores.iter_mut() {
            let u = &self.units[uid];
            if u.text.to_ascii_lowercase().contains(&q_low) {
                *sc *= 2.2;
            }
            if u.section_path.to_ascii_lowercase().contains(&q_low) {
                *sc *= 1.6;
            }
            if let Some(tnum) = target_table {
                if u.table_index == tnum {
                    *sc *= 2.5;
                }
            }
        }

        let mut ranked: Vec<(usize, f64)> = scores.into_iter().collect();
        ranked.sort_by(|a, b| b.1.partial_cmp(&a.1).unwrap_or(std::cmp::Ordering::Equal));
        ranked
            .into_iter()
            .take(top_k.max(1))
            .map(|(uid, score)| {
                let u = &self.units[uid];
                SearchHit {
                    coord: u.coord.clone(),
                    kind: u.kind.to_string(),
                    paragraph_index: u.paragraph_index,
                    table_index: u.table_index,
                    row_index: u.row_index,
                    score: (score * 100.0).round() / 100.0,
                    section_path: u.section_path.clone(),
                    text: u.text.clone(),
                    hash: u.hash,
                }
            })
            .collect()
    }

    /// Stage 1: Compact Document Skeleton (~300-500 Tokens) for hierarchical routing.
    pub fn build_skeleton(&self, max_chars: usize) -> String {
        let mut out = String::new();
        out.push_str(&format!(
            "【文档骨架】{}（{} 段 · {} 表 · 共 {} 字）\n",
            self.doc_name,
            self.paragraphs.len(),
            self.tables.len(),
            self.total_chars
        ));

        if !self.sections.is_empty() {
            out.push_str("## 章节目录\n");
            for s in self.sections.iter().take(28) {
                let indent = "  ".repeat(s.level.saturating_sub(1) as usize);
                out.push_str(&format!(
                    "{}- [P{}-P{}] {}{}\n",
                    indent,
                    s.start_para,
                    s.end_para,
                    s.title,
                    if s.summary.is_empty() {
                        String::new()
                    } else {
                        format!(" ({})", clip_chars(&s.summary, 32))
                    }
                ));
                if out.chars().count() >= max_chars.saturating_mul(6) / 10 {
                    break;
                }
            }
        }

        if !self.tables.is_empty() {
            out.push_str("## 表格目录\n");
            for t in self.tables.iter().take(12) {
                out.push_str(&format!(
                    "- [T{}] ({}×{}) {} | 所属: {}\n",
                    t.table_index, t.rows, t.cols, t.preview, t.section_path
                ));
            }
        }

        out.push_str(&format!(
            "## 实体台账摘要\n金额 {} 处 · 日期/工期 {} 处 · 主体/编号 {} 处 · 比例 {} 处 · 未填占位符 {} 处\n",
            self.entities.amounts.len(),
            self.entities.dates.len(),
            self.entities.parties.len() + self.entities.codes.len(),
            self.entities.percents.len(),
            self.entities.placeholders.len()
        ));

        clip_chars(&out, max_chars)
    }

    /// Stage 2: Grounded Evidence Context combining Compact Skeleton + Top-K BM25 Evidence
    /// with explicit `[P{idx}]` / `[T{idx}:R{r}]` citation coordinates.
    pub fn build_grounded_context(&self, query: &str, max_chars: usize) -> Value {
        let skel_budget = (max_chars / 3).clamp(400, 1200);
        let skeleton = self.build_skeleton(skel_budget);
        let hits = self.search(query, 10);

        let mut evidence = String::new();
        evidence.push_str("\n## 精准检索证据（回答与修改必须引用方括号坐标）\n");
        let mut included_tables: HashSet<usize> = HashSet::new();
        let mut used = skeleton.chars().count() + evidence.chars().count();

        for h in &hits {
            let block = if h.kind == "table_row" && h.table_index > 0 && !included_tables.contains(&h.table_index) {
                included_tables.insert(h.table_index);
                if let Some(tbl) = self.tables.iter().find(|t| t.table_index == h.table_index) {
                    format!(
                        "[T{}] ({})\n{}\n",
                        tbl.table_index,
                        tbl.section_path,
                        tbl.to_markdown(12)
                    )
                } else {
                    format!("{} ({}) {}\n", h.coord, h.section_path, h.text)
                }
            } else {
                format!("{} ({}) {}\n", h.coord, h.section_path, h.text)
            };
            let blen = block.chars().count();
            if used + blen > max_chars {
                break;
            }
            evidence.push_str(&block);
            used += blen;
        }

        let packed = format!("{}{}", skeleton, evidence);
        let packed_chars = packed.chars().count();
        let saved_pct = if self.total_chars > 0 && self.total_chars > packed_chars {
            (((self.total_chars - packed_chars) as f64) * 100.0 / (self.total_chars as f64) * 10.0).round() / 10.0
        } else {
            0.0
        };

        json!({
            "docName": self.doc_name,
            "rawChars": self.total_chars,
            "packedChars": packed_chars,
            "tokenSavedPct": saved_pct,
            "hitCount": hits.len(),
            "hits": hits,
            "context": packed
        })
    }

    /// Deterministic 0ms Financial & Cross-Table Precision Verifier:
    /// 1. Same-paragraph Chinese Uppercase RMB vs Arabic RMB mismatch check
    /// 2. Structured Table column sum check (明细累加 vs 合计/总计/小计)
    /// 3. Cross-document Project/Contract code conflict check
    pub fn audit_precision_issues(&self) -> Vec<Value> {
        let mut issues: Vec<Value> = Vec::new();

        // 1. Uppercase vs Arabic RMB consistency per paragraph
        for p in &self.paragraphs {
            if let (Some((cn_str, cn_val)), Some((ar_str, ar_val))) =
                (extract_cn_rmb_uppercase(&p.text), extract_arabic_rmb(&p.text))
            {
                let diff = (cn_val - ar_val).abs();
                if diff > 0.01 {
                    issues.push(json!({
                        "severity": "error",
                        "category": "rmb",
                        "categoryLabel": "金额大小写不符",
                        "kind": "data",
                        "paragraphIndex": p.paragraph_index,
                        "tableIndex": 0,
                        "quote": cn_str,
                        "context": clip_chars(&p.text, 64),
                        "message": format!("大写金额（¥{:.2}）与小写金额（{} = ¥{:.2}）差额 ¥{:.2}", cn_val, ar_str, ar_val, diff),
                        "suggestion": format!("请核对并统一金额，避免合同结算争议（差额 ¥{:.2}）", diff),
                        "fixable": false,
                        "replacement": ""
                    }));
                }
            }
        }

        // 2. Structured Table column sum verification (合计 / 总计 / 小计)
        for t in &self.tables {
            if t.grid.len() < 3 {
                continue;
            }
            for (r_idx, row) in t.grid.iter().enumerate().skip(1) {
                let row_label = row.first().map(|s| s.trim()).unwrap_or("");
                let is_total_row = row.iter().take(2).any(|c| {
                    let s = c.trim();
                    s.contains("合计") || s.contains("总计") || s.contains("总价") || s.contains("小计")
                });
                if !is_total_row {
                    continue;
                }
                let cols = row.len();
                for c_idx in 1..cols {
                    let hdr = t.headers.get(c_idx).map(|s| s.as_str()).unwrap_or("");
                    let is_money_col = hdr.contains("金额")
                        || hdr.contains("总价")
                        || hdr.contains("单价")
                        || hdr.contains("费用")
                        || hdr.contains("合计")
                        || hdr.contains("数量")
                        || row[c_idx].contains('¥')
                        || row[c_idx].contains('￥');
                    if !is_money_col {
                        continue;
                    }
                    let stated = match parse_cell_number(&row[c_idx]) {
                        Some(v) => v,
                        None => continue,
                    };
                    let mut sum = 0.0_f64;
                    let mut count = 0usize;
                    for prev_r in 1..r_idx {
                        // Stop summing if we hit an earlier subtotal row
                        if t.grid[prev_r]
                            .iter()
                            .take(2)
                            .any(|c| c.contains("小计") || c.contains("合计") || c.contains("总计"))
                        {
                            sum = 0.0;
                            count = 0;
                            continue;
                        }
                        if let Some(cell) = t.grid[prev_r].get(c_idx) {
                            if let Some(v) = parse_cell_number(cell) {
                                sum += v;
                                count += 1;
                            }
                        }
                    }
                    if count >= 2 {
                        let diff = (sum - stated).abs();
                        if diff > 0.01 {
                            let col_name = if hdr.is_empty() { format!("第{}列", c_idx + 1) } else { hdr.to_string() };
                            issues.push(json!({
                                "severity": "error",
                                "category": "table_sum",
                                "categoryLabel": "表格合计不符",
                                "kind": "data",
                                "paragraphIndex": 0,
                                "tableIndex": t.table_index,
                                "quote": row[c_idx].trim(),
                                "context": format!("表 {}「{}」行 · {} 列：明细 {} 项累加 {:.2} ≠ 表内合计 {}", t.table_index, if row_label.is_empty() { "合计" } else { row_label }, col_name, count, sum, row[c_idx].trim()),
                                "message": format!("表 {}「{}」列明细累加（{:.2}）与表内合计（{:.2}）相差 {:.2}", t.table_index, col_name, sum, stated, diff),
                                "suggestion": format!("建议核对表 {} 明细行并将合计修正为 {:.2}", t.table_index, sum),
                                "fixable": false,
                                "replacement": ""
                            }));
                        }
                    }
                }
            }
        }

        // 3. Cross-document Project/Contract code conflict check
        let mut seen_codes: Vec<(String, usize, String)> = Vec::new();
        for p in &self.paragraphs {
            if let Some(code) = extract_project_code(&p.text) {
                if !seen_codes.iter().any(|(c, _, _)| c == &code) {
                    seen_codes.push((code, p.paragraph_index, clip_chars(&p.text, 54)));
                }
            }
        }
        if seen_codes.len() >= 2 {
            let first = &seen_codes[0];
            for other in seen_codes.iter().skip(1) {
                issues.push(json!({
                    "severity": "error",
                    "category": "code_conflict",
                    "categoryLabel": "编号前后冲突",
                    "kind": "data",
                    "paragraphIndex": other.1,
                    "tableIndex": 0,
                    "quote": other.0,
                    "context": other.2,
                    "message": format!("第 {} 段编号「{}」与第 {} 段「{}」不一致", other.1, other.0, first.1, first.0),
                    "suggestion": format!("请核对全文项目/合同编号并统一为「{}」或「{}」", first.0, other.0),
                    "fixable": false,
                    "replacement": ""
                }));
            }
        }

        issues
    }

    pub fn summary_json(&self) -> Value {
        json!({
            "docName": self.doc_name,
            "paragraphs": self.paragraphs.len(),
            "sections": self.sections.len(),
            "tables": self.tables.len(),
            "totalChars": self.total_chars,
            "indexedUnits": self.units.len(),
            "vocabSize": self.postings.len(),
            "entities": {
                "amounts": self.entities.amounts.len(),
                "dates": self.entities.dates.len(),
                "parties": self.entities.parties.len(),
                "codes": self.entities.codes.len(),
                "percents": self.entities.percents.len(),
                "placeholders": self.entities.placeholders.len()
            }
        })
    }
}

// ============================================================================
// Pure-Rust Lightweight OOXML Parsing Helpers
// ============================================================================

fn extract_body_slice(xml: &str) -> Option<&str> {
    let start_tag = xml.find("<w:body")?;
    let body_open_end = xml[start_tag..].find('>')? + start_tag + 1;
    let close = xml.rfind("</w:body>")?;
    if close >= body_open_end {
        Some(&xml[body_open_end..close])
    } else {
        None
    }
}

fn starts_with_tag(s: &str, pos: usize, tag_prefix: &str) -> bool {
    if !s[pos..].starts_with(tag_prefix) {
        return false;
    }
    match s.as_bytes().get(pos + tag_prefix.len()) {
        Some(b'>') | Some(b' ') | Some(b'/') | Some(b'\t') | Some(b'\r') | Some(b'\n') => true,
        _ => false,
    }
}

/// Find end byte offset right after matching `</tag>` handling nested tags of the same name (e.g., nested `<w:tbl>` or `<w:p>`).
fn find_matching_close(s: &str, start: usize, tag: &str) -> Option<usize> {
    let open_pat = format!("<{}", tag);
    let close_pat = format!("</{}>", tag);
    let bytes = s.as_bytes();
    let mut depth = 0usize;
    let mut i = start;
    while i < bytes.len() {
        if bytes[i] == b'<' {
            if s[i..].starts_with(&close_pat) {
                if depth <= 1 {
                    return Some(i + close_pat.len());
                }
                depth -= 1;
                i += close_pat.len();
                continue;
            } else if starts_with_tag(s, i, &open_pat) {
                // Check self-closing `<w:p/>`
                if let Some(gt) = s[i..].find('>') {
                    let is_self_close = gt > 0 && s.as_bytes()[i + gt - 1] == b'/';
                    if !is_self_close {
                        depth += 1;
                    } else if depth == 0 {
                        return Some(i + gt + 1);
                    }
                    i += gt + 1;
                    continue;
                }
            }
        }
        i += 1;
    }
    None
}

fn parse_w_p(p_xml: &str) -> (String, String) {
    let mut style = String::new();
    if let Some(sp) = p_xml.find("<w:pStyle") {
        if let Some(gt) = p_xml[sp..].find('>') {
            let tag = &p_xml[sp..sp + gt];
            if let Some(v) = extract_attr(tag, "w:val") {
                style = v;
            }
        }
    }
    let mut text = String::new();
    let bytes = p_xml.as_bytes();
    let mut i = 0usize;
    while i < bytes.len() {
        if bytes[i] == b'<' {
            if starts_with_tag(p_xml, i, "<w:t") {
                if let Some(gt) = p_xml[i..].find('>') {
                    let tag_end = i + gt + 1;
                    if gt > 0 && bytes[i + gt - 1] == b'/' {
                        i = tag_end;
                        continue;
                    }
                    if let Some(close) = p_xml[tag_end..].find("</w:t>") {
                        text.push_str(&decode_xml_entities(&p_xml[tag_end..tag_end + close]));
                        i = tag_end + close + 6;
                        continue;
                    }
                }
            } else if starts_with_tag(p_xml, i, "<w:tab") {
                text.push('\t');
            } else if starts_with_tag(p_xml, i, "<w:br") || starts_with_tag(p_xml, i, "<w:cr") {
                text.push('\n');
            }
        }
        i += 1;
    }
    (style, text)
}

fn parse_w_tbl(tbl_xml: &str) -> (Vec<Vec<String>>, usize) {
    let mut grid: Vec<Vec<String>> = Vec::new();
    let mut para_count = 0usize;
    let bytes = tbl_xml.as_bytes();
    let mut i = 0usize;

    while i < bytes.len() {
        if bytes[i] == b'<' && starts_with_tag(tbl_xml, i, "<w:tr") {
            if let Some(tr_end) = find_matching_close(tbl_xml, i, "w:tr") {
                let tr_xml = &tbl_xml[i..tr_end];
                let (row, p_cnt) = parse_w_tr(tr_xml, grid.last());
                para_count += p_cnt;
                if !row.is_empty() {
                    grid.push(row);
                }
                i = tr_end;
                continue;
            }
        }
        i += 1;
    }
    (grid, para_count)
}

fn parse_w_tr(tr_xml: &str, prev_row: Option<&Vec<String>>) -> (Vec<String>, usize) {
    let mut row: Vec<String> = Vec::new();
    let mut para_count = 0usize;
    let bytes = tr_xml.as_bytes();
    let mut i = 0usize;

    while i < bytes.len() {
        if bytes[i] == b'<' && starts_with_tag(tr_xml, i, "<w:tc") {
            if let Some(tc_end) = find_matching_close(tr_xml, i, "w:tc") {
                let tc_xml = &tr_xml[i..tc_end];
                let mut span = 1usize;
                if let Some(gs) = tc_xml.find("<w:gridSpan") {
                    if let Some(gt) = tc_xml[gs..].find('>') {
                        if let Some(v) = extract_attr(&tc_xml[gs..gs + gt], "w:val") {
                            span = v.parse::<usize>().unwrap_or(1).clamp(1, 20);
                        }
                    }
                }
                let is_vmerge_cont = if let Some(vm) = tc_xml.find("<w:vMerge") {
                    if let Some(gt) = tc_xml[vm..].find('>') {
                        let tag = &tc_xml[vm..vm + gt];
                        !tag.contains("restart")
                    } else {
                        false
                    }
                } else {
                    false
                };

                let mut cell_parts: Vec<String> = Vec::new();
                let tc_bytes = tc_xml.as_bytes();
                let mut j = 0usize;
                while j < tc_bytes.len() {
                    if tc_bytes[j] == b'<' && starts_with_tag(tc_xml, j, "<w:p") {
                        if let Some(pe) = find_matching_close(tc_xml, j, "w:p") {
                            para_count += 1;
                            let (_st, txt) = parse_w_p(&tc_xml[j..pe]);
                            let t = txt.trim();
                            if !t.is_empty() {
                                cell_parts.push(t.to_string());
                            }
                            j = pe;
                            continue;
                        }
                    }
                    j += 1;
                }
                let mut cell_text = cell_parts.join(" ");
                if cell_text.is_empty() && is_vmerge_cont {
                    if let Some(pr) = prev_row {
                        if let Some(above) = pr.get(row.len()) {
                            cell_text = above.clone();
                        }
                    }
                }
                for _ in 0..span {
                    row.push(cell_text.clone());
                }
                i = tc_end;
                continue;
            }
        }
        i += 1;
    }
    (row, para_count)
}

fn extract_attr(tag: &str, attr_name: &str) -> Option<String> {
    let pat_dq = format!("{}=\"", attr_name);
    if let Some(p) = tag.find(&pat_dq) {
        let rest = &tag[p + pat_dq.len()..];
        if let Some(end) = rest.find('"') {
            return Some(decode_xml_entities(&rest[..end]));
        }
    }
    let pat_sq = format!("{}='", attr_name);
    if let Some(p) = tag.find(&pat_sq) {
        let rest = &tag[p + pat_sq.len()..];
        if let Some(end) = rest.find('\'') {
            return Some(decode_xml_entities(&rest[..end]));
        }
    }
    None
}

fn decode_xml_entities(s: &str) -> String {
    if !s.contains('&') {
        return s.to_string();
    }
    let mut out = String::with_capacity(s.len());
    let mut i = 0usize;
    let bytes = s.as_bytes();
    while i < bytes.len() {
        if bytes[i] == b'&' {
            if let Some(semi) = s[i..].find(';') {
                let ent = &s[i + 1..i + semi];
                let ch_opt = match ent {
                    "amp" => Some('&'),
                    "lt" => Some('<'),
                    "gt" => Some('>'),
                    "quot" => Some('"'),
                    "apos" => Some('\''),
                    _ if ent.starts_with("#x") || ent.starts_with("#X") => {
                        u32::from_str_radix(&ent[2..], 16).ok().and_then(char::from_u32)
                    }
                    _ if ent.starts_with('#') => ent[1..].parse::<u32>().ok().and_then(char::from_u32),
                    _ => None,
                };
                if let Some(c) = ch_opt {
                    out.push(c);
                    i += semi + 1;
                    continue;
                }
            }
        }
        let c = s[i..].chars().next().unwrap();
        out.push(c);
        i += c.len_utf8();
    }
    out
}

// ============================================================================
// Heading Detection, Chinese Contract Tokenizer & Entity Ledger
// ============================================================================

fn detect_heading_level(style: &str, text: &str) -> u8 {
    let st = style.to_ascii_lowercase();
    if st.contains("heading1") || st == "1" || st == "标题 1" {
        return 1;
    }
    if st.contains("heading2") || st == "2" || st == "标题 2" {
        return 2;
    }
    if st.contains("heading3") || st == "3" || st == "标题 3" {
        return 3;
    }
    if st.contains("heading4") || st == "4" || st == "标题 4" {
        return 4;
    }

    let t = text.trim();
    let clen = t.chars().count();
    if clen == 0 || clen > 46 {
        return 0;
    }
    // Chinese chapter / section heuristics: 第X章 / 第X节 / 一、 / 1.1
    if t.starts_with('第') {
        if t.contains('章') || t.contains("部分") {
            return 1;
        }
        if t.contains('节') || t.contains('条') {
            return 2;
        }
    }
    let cn_nums = ['一', '二', '三', '四', '五', '六', '七', '八', '九', '十'];
    if let Some(first) = t.chars().next() {
        if cn_nums.contains(&first) && (t.contains('、') && t.find('、').unwrap_or(99) <= 9) {
            return 2;
        }
    }
    // Numeric section heading like "3.1 费用与支付" (short line, no sentence-ending period)
    if !t.ends_with('。') && !t.ends_with('；') {
        let mut dots = 0u8;
        let mut digits = 0usize;
        let mut prefix_end = 0usize;
        for (idx, ch) in t.char_indices() {
            if ch.is_ascii_digit() {
                digits += 1;
                prefix_end = idx + 1;
            } else if ch == '.' && digits > 0 {
                dots += 1;
                prefix_end = idx + 1;
            } else {
                break;
            }
        }
        if digits > 0 && dots >= 1 && dots <= 2 && prefix_end < t.len() {
            return (dots + 1).min(4);
        }
    }
    0
}

/// Tokenize Chinese + English + Clause Numbers for BM25:
/// - ASCII alphanumeric runs (with internal `.` like `3.1`, `5.6`, `100.00`) as whole tokens
/// - CJK character runs as overlapping Bigrams (+ unigrams for 1-char runs)
pub fn tokenize_cn_contract(text: &str) -> Vec<String> {
    let mut tokens: Vec<String> = Vec::new();
    let mut ascii_buf = String::new();
    let mut cjk_buf: Vec<char> = Vec::new();

    let flush_ascii = |buf: &mut String, out: &mut Vec<String>| {
        let trimmed = buf.trim_matches('.').to_ascii_lowercase();
        if !trimmed.is_empty() {
            out.push(trimmed);
        }
        buf.clear();
    };
    let flush_cjk = |buf: &mut Vec<char>, out: &mut Vec<String>| {
        if buf.len() == 1 {
            out.push(buf[0].to_string());
        } else if buf.len() >= 2 {
            for w in buf.windows(2) {
                let mut s = String::with_capacity(6);
                s.push(w[0]);
                s.push(w[1]);
                out.push(s);
            }
        }
        buf.clear();
    };

    for ch in text.chars() {
        if ch.is_ascii_alphanumeric() || (ch == '.' && !ascii_buf.is_empty()) {
            flush_cjk(&mut cjk_buf, &mut tokens);
            ascii_buf.push(ch);
        } else if is_cjk(ch) {
            flush_ascii(&mut ascii_buf, &mut tokens);
            cjk_buf.push(ch);
        } else {
            flush_ascii(&mut ascii_buf, &mut tokens);
            flush_cjk(&mut cjk_buf, &mut tokens);
        }
    }
    flush_ascii(&mut ascii_buf, &mut tokens);
    flush_cjk(&mut cjk_buf, &mut tokens);
    tokens
}

fn is_cjk(c: char) -> bool {
    matches!(c as u32, 0x4E00..=0x9FFF | 0x3400..=0x4DBF)
}

fn extract_table_ref(q: &str) -> Option<usize> {
    let chars: Vec<char> = q.chars().collect();
    for i in 0..chars.len() {
        if chars[i] == '表' || (chars[i] == 'T' && i + 1 < chars.len() && chars[i + 1].is_ascii_digit()) {
            let mut j = i + 1;
            while j < chars.len() && chars[j].is_whitespace() {
                j += 1;
            }
            let mut num = String::new();
            while j < chars.len() && chars[j].is_ascii_digit() {
                num.push(chars[j]);
                j += 1;
            }
            if let Ok(v) = num.parse::<usize>() {
                if v > 0 {
                    return Some(v);
                }
            }
        }
    }
    None
}

fn extract_entity_ledger(paragraphs: &[IndexedParagraph], tables: &[TableGrid]) -> EntityLedger {
    let mut ledger = EntityLedger::default();
    for p in paragraphs {
        scan_text_entities(&p.text, &format!("[P{}]", p.paragraph_index), p.paragraph_index, 0, &mut ledger);
    }
    for t in tables {
        for (ri, row) in t.grid.iter().enumerate() {
            for (ci, cell) in row.iter().enumerate() {
                if !cell.is_empty() {
                    let coord = format!("[T{}:R{}:C{}]", t.table_index, ri + 1, ci + 1);
                    scan_text_entities(cell, &coord, 0, t.table_index, &mut ledger);
                }
            }
        }
    }
    ledger
}

fn scan_text_entities(
    text: &str,
    coord: &str,
    paragraph_index: usize,
    table_index: usize,
    ledger: &mut EntityLedger,
) {
    let ctx = clip_chars(text, 48);

    // 1. Placeholders
    for ph in ["XX", "XXX", "暂定", "待定", "待填写"] {
        if text.contains(ph) {
            ledger.placeholders.push(EntityFact {
                kind: "placeholder".into(),
                value: ph.into(),
                coord: coord.into(),
                paragraph_index,
                table_index,
                context: ctx.clone(),
            });
            break;
        }
    }

    // 2. Amounts (¥ / ￥ / 人民币 / 万元 / 元)
    if text.contains('¥') || text.contains('￥') || text.contains("万元") || text.contains("人民币") {
        ledger.amounts.push(EntityFact {
            kind: "amount".into(),
            value: clip_chars(text, 32),
            coord: coord.into(),
            paragraph_index,
            table_index,
            context: ctx.clone(),
        });
    }

    // 3. Percentages (e.g. 5%, 10.5%)
    if text.contains('%') || text.contains('％') {
        ledger.percents.push(EntityFact {
            kind: "percent".into(),
            value: clip_chars(text, 24),
            coord: coord.into(),
            paragraph_index,
            table_index,
            context: ctx.clone(),
        });
    }

    // 4. Dates / Durations
    if (text.contains('年') && text.contains('月'))
        || text.contains("工作日")
        || text.contains("日历天")
    {
        ledger.dates.push(EntityFact {
            kind: "date".into(),
            value: clip_chars(text, 28),
            coord: coord.into(),
            paragraph_index,
            table_index,
            context: ctx.clone(),
        });
    }

    // 5. Parties & Codes
    if text.contains("甲方：") || text.contains("乙方：") || text.contains("甲方:") || text.contains("乙方:") {
        ledger.parties.push(EntityFact {
            kind: "party".into(),
            value: clip_chars(text, 36),
            coord: coord.into(),
            paragraph_index,
            table_index,
            context: ctx.clone(),
        });
    }
    if text.contains("项目编号") || text.contains("合同编号") {
        ledger.codes.push(EntityFact {
            kind: "code".into(),
            value: clip_chars(text, 36),
            coord: coord.into(),
            paragraph_index,
            table_index,
            context: ctx,
        });
    }
}

fn clip_chars(s: &str, max: usize) -> String {
    let mut out = String::new();
    for (i, ch) in s.chars().enumerate() {
        if i >= max {
            out.push('…');
            break;
        }
        out.push(ch);
    }
    out
}

// ============================================================================
// Deterministic Financial RMB & Table Sum Parsers
// ============================================================================

/// Parse Chinese uppercase RMB amount (e.g. `壹拾贰万伍仟叁佰肆拾元伍角陆分`, `伍拾万元整`) into exact f64.
pub fn parse_cn_rmb_uppercase(s: &str) -> Option<f64> {
    let digit = |c: char| -> Option<f64> {
        match c {
            '零' | '〇' => Some(0.0),
            '壹' => Some(1.0),
            '贰' | '貳' => Some(2.0),
            '叁' | '參' => Some(3.0),
            '肆' => Some(4.0),
            '伍' => Some(5.0),
            '陆' | '陸' => Some(6.0),
            '柒' => Some(7.0),
            '捌' => Some(8.0),
            '玖' => Some(9.0),
            _ => None,
        }
    };
    let mut total = 0.0_f64;
    let mut section = 0.0_f64;
    let mut num = 0.0_f64;
    let mut has_num = false;
    let mut any_digit = false;

    for ch in s.chars() {
        if let Some(d) = digit(ch) {
            num = d;
            has_num = true;
            any_digit = true;
        } else {
            match ch {
                '拾' => {
                    let v = if has_num { num } else { 1.0 };
                    section += v * 10.0;
                    num = 0.0;
                    has_num = false;
                    any_digit = true;
                }
                '佰' => {
                    section += num * 100.0;
                    num = 0.0;
                    has_num = false;
                }
                '仟' => {
                    section += num * 1000.0;
                    num = 0.0;
                    has_num = false;
                }
                '万' | '萬' => {
                    section += num;
                    if section == 0.0 && any_digit {
                        section = 1.0;
                    }
                    total += section * 10_000.0;
                    section = 0.0;
                    num = 0.0;
                    has_num = false;
                }
                '亿' | '億' => {
                    section += num;
                    total += section * 100_000_000.0;
                    section = 0.0;
                    num = 0.0;
                    has_num = false;
                }
                '元' | '圆' | '圓' => {
                    total += section + num;
                    section = 0.0;
                    num = 0.0;
                    has_num = false;
                }
                '角' => {
                    total += num * 0.1;
                    num = 0.0;
                    has_num = false;
                }
                '分' => {
                    total += num * 0.01;
                    num = 0.0;
                    has_num = false;
                }
                '整' | '正' => {}
                _ => {}
            }
        }
    }
    total += section + num;
    if any_digit && total > 0.0 {
        Some((total * 100.0).round() / 100.0)
    } else {
        None
    }
}

fn extract_cn_rmb_uppercase(text: &str) -> Option<(String, f64)> {
    let is_cn_rmb_char = |c: char| {
        matches!(
            c,
            '零' | '壹' | '贰' | '貳' | '叁' | '參' | '肆' | '伍' | '陆' | '陸' | '柒' | '捌' | '玖'
                | '拾' | '佰' | '仟' | '万' | '萬' | '亿' | '億' | '元' | '圆' | '圓' | '角' | '分' | '整' | '正'
        )
    };
    let mut buf = String::new();
    for ch in text.chars() {
        if is_cn_rmb_char(ch) {
            buf.push(ch);
        } else {
            if buf.chars().count() >= 3 && (buf.contains('元') || buf.contains('圆') || buf.contains('万')) {
                if let Some(v) = parse_cn_rmb_uppercase(&buf) {
                    return Some((buf, v));
                }
            }
            buf.clear();
        }
    }
    if buf.chars().count() >= 3 && (buf.contains('元') || buf.contains('圆') || buf.contains('万')) {
        if let Some(v) = parse_cn_rmb_uppercase(&buf) {
            return Some((buf, v));
        }
    }
    None
}

fn extract_arabic_rmb(text: &str) -> Option<(String, f64)> {
    let chars: Vec<char> = text.chars().collect();
    let mut i = 0usize;
    while i < chars.len() {
        let is_sym = chars[i] == '¥' || chars[i] == '￥';
        if is_sym || chars[i].is_ascii_digit() {
            let start = i;
            if is_sym {
                i += 1;
                while i < chars.len() && chars[i].is_whitespace() {
                    i += 1;
                }
            }
            let mut num_s = String::new();
            while i < chars.len() && (chars[i].is_ascii_digit() || chars[i] == ',' || chars[i] == '.') {
                if chars[i] != ',' {
                    num_s.push(chars[i]);
                }
                i += 1;
            }
            let mut mult = 1.0_f64;
            let mut has_unit = is_sym;
            if i < chars.len() && chars[i] == '万' {
                mult = 10_000.0;
                has_unit = true;
                i += 1;
                if i < chars.len() && chars[i] == '元' {
                    i += 1;
                }
            } else if i < chars.len() && chars[i] == '元' {
                has_unit = true;
                i += 1;
            }
            if has_unit && !num_s.is_empty() {
                if let Ok(v) = num_s.parse::<f64>() {
                    let val = ((v * mult) * 100.0).round() / 100.0;
                    if val > 0.0 {
                        let raw: String = chars[start..i].iter().collect();
                        return Some((raw, val));
                    }
                }
            }
            continue;
        }
        i += 1;
    }
    None
}

fn parse_cell_number(cell: &str) -> Option<f64> {
    let s = cell.trim();
    if s.is_empty() {
        return None;
    }
    if let Some((_, v)) = extract_arabic_rmb(s) {
        return Some(v);
    }
    let clean: String = s
        .chars()
        .filter(|c| c.is_ascii_digit() || *c == '.' || *c == '-')
        .collect();
    if clean.is_empty() || clean == "-" || clean == "." {
        return None;
    }
    clean.parse::<f64>().ok()
}

fn extract_project_code(text: &str) -> Option<String> {
    let anchor = text.find("项目编号").or_else(|| text.find("合同编号"))?;
    let rest = &text[anchor..];
    let mut started = false;
    let mut code = String::new();
    for ch in rest.chars().skip(4) {
        if !started {
            if ch.is_ascii_alphanumeric() {
                started = true;
                code.push(ch);
            } else if ch == '。' || ch == '，' || ch == '\n' {
                break;
            }
        } else if ch.is_ascii_alphanumeric() || ch == '-' || ch == '_' || ch == '/' {
            code.push(ch);
        } else {
            break;
        }
    }
    if code.len() >= 5 && !code.to_ascii_uppercase().contains("XX") && code.chars().any(|c| c.is_ascii_digit()) {
        Some(code)
    } else {
        None
    }
}

// ============================================================================
// Unit & Performance Benchmark Tests (Run cleanly on Linux via `cargo test`)
// ============================================================================

#[cfg(test)]
mod tests {
    use super::*;
    use std::io::Write;
    use std::time::Instant;

    fn build_synthetic_contract_xml(num_filler_paras: usize) -> String {
        let mut xml = String::from(
            r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>"#,
        );
        xml.push_str(r#"<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>第一章 项目概况与采购要求</w:t></w:r></w:p>"#);
        xml.push_str(r#"<w:p><w:r><w:t>项目编号：【DH-2026-009】，甲方：德宏信产有限公司，乙方：XX体检中心。</w:t></w:r></w:p>"#);
        xml.push_str(r#"<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>第三章 合同费用与支付条款</w:t></w:r></w:p>"#);
        xml.push_str(r#"<w:p><w:pPr><w:pStyle w:val="Heading2"/></w:pPr><w:r><w:t>3.1 合同费用总额与结算</w:t></w:r></w:p>"#);
        xml.push_str(r#"<w:p><w:r><w:t>本合同费用总额（含税价）暂定为人民币壹拾贰万伍仟元整，¥125,000.00，验收合格后15个工作日内支付。</w:t></w:r></w:p>"#);
        xml.push_str(r#"<w:p><w:pPr><w:pStyle w:val="Heading2"/></w:pPr><w:r><w:t>5.6 后勤档案与违约责任</w:t></w:r></w:p>"#);
        xml.push_str(r#"<w:p><w:r><w:t>5.6乙方应当建立相应的后勤管理档案，逾期交付按每日0.5%支付违约金。。</w:t></w:r></w:p>"#);
        xml.push_str(r#"<w:p><w:r><w:t>7.1 乙方对甲方商业秘密（合称“保密信息”)承担永久保密义务。</w:t></w:r></w:p>"#);

        // Add 6 structured tables (including gridSpan & vMerge)
        for t in 1..=6 {
            xml.push_str("<w:tbl>");
            xml.push_str("<w:tr><w:tc><w:p><w:r><w:t>序号</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>产品或服务名称</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>含税金额</w:t></w:r></w:p></w:tc></w:tr>");
            xml.push_str(&format!(
                "<w:tr><w:tc><w:p><w:r><w:t>1</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>表{}体检服务套餐</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>¥25,000.00</w:t></w:r></w:p></w:tc></w:tr>",
                t
            ));
            xml.push_str("<w:tr><w:tc><w:tcPr><w:vMerge/></w:tcPr><w:p><w:r><w:t></w:t></w:r></w:p></w:tc><w:tc><w:tcPr><w:gridSpan w:val=\"2\"/></w:tcPr><w:p><w:r><w:t>合并说明行</w:t></w:r></w:p></w:tc></w:tr>");
            xml.push_str("</w:tbl>");
        }

        // Add filler body paragraphs to simulate a 1,000+ paragraph procurement contract
        for k in 0..num_filler_paras {
            xml.push_str(&format!(
                "<w:p><w:r><w:t>第{}条补充技术规范：供应商须严格执行行业标准并提供完整巡检记录与质量保障文件，确保系统稳定运行。</w:t></w:r></w:p>",
                k + 10
            ));
        }
        xml.push_str("</w:body></w:document>");
        xml
    }

    #[test]
    fn bench_1000_para_docx_index_and_token_compression() {
        let xml = build_synthetic_contract_xml(1000);
        // Write real .docx ZIP to /tmp and parse from disk
        let tmp_path = std::env::temp_dir().join("wps_ai_kit_bench_1000.docx");
        {
            let f = File::create(&tmp_path).unwrap();
            let mut zw = zip::ZipWriter::new(f);
            let opts = zip::write::SimpleFileOptions::default();
            zw.start_file("word/document.xml", opts).unwrap();
            zw.write_all(xml.as_bytes()).unwrap();
            zw.finish().unwrap();
        }

        let t0 = Instant::now();
        let mut idx = DocIndex::from_docx_path(&tmp_path).unwrap();
        let parse_index_ms = t0.elapsed().as_secs_f64() * 1000.0;
        let _ = std::fs::remove_file(&tmp_path);

        assert!(idx.paragraphs.len() >= 1008);
        assert_eq!(idx.tables.len(), 6);
        assert!(idx.sections.len() >= 4);
        assert!(!idx.entities.amounts.is_empty());
        assert!(!idx.entities.placeholders.is_empty());
        // Verify vertical merge carry-down & horizontal gridSpan on Table 1
        assert_eq!(idx.tables[0].grid[2][0], "1");
        assert_eq!(idx.tables[0].grid[2].len(), 3);

        // Search benchmark
        let t1 = Instant::now();
        let hits = idx.search("违约金 0.5%", 5);
        let search_us = t1.elapsed().as_secs_f64() * 1_000_000.0;
        assert!(!hits.is_empty());
        assert!(hits[0].text.contains("违约金"), "Top-1 hit should be penalty clause, got: {:?}", hits[0]);
        assert_eq!(hits[0].paragraph_index, 7);

        // Table-targeted search
        let t_hits = idx.search("表6 体检服务套餐", 3);
        assert!(!t_hits.is_empty());
        assert_eq!(t_hits[0].table_index, 6);

        // Token compression check
        let ctx = idx.build_grounded_context("合同费用总额和违约金怎么算", 2200);
        let saved_pct = ctx["tokenSavedPct"].as_f64().unwrap();
        assert!(saved_pct > 90.0, "Expected >90% token savings, got {}%", saved_pct);

        // Incremental dirty-hash update & anchor verification
        let orig_hash = idx.paragraphs[6].hash;
        assert!(idx.verify_anchor(7, Some(orig_hash), "违约金").is_ok());
        assert!(!idx.update_paragraph(7, &idx.paragraphs[6].text.clone())); // unchanged -> false
        assert!(idx.update_paragraph(7, "5.6乙方应当建立相应的后勤管理档案，逾期交付按每日1.0%支付违约金。"));
        assert!(idx.verify_anchor(7, Some(orig_hash), "违约金").is_err()); // stale hash rejected!
        let new_hits = idx.search("1.0% 违约金", 3);
        assert_eq!(new_hits[0].paragraph_index, 7);

        println!(
            "BENCH_OK: paras={} tables={} total_chars={} parse+index={:.2}ms search={:.1}us token_saved={:.1}%",
            idx.paragraphs.len(),
            idx.tables.len(),
            idx.total_chars,
            parse_index_ms,
            search_us,
            saved_pct
        );
    }

    #[test]
    fn golden_financial_rmb_and_table_sum_precision() {
        assert_eq!(parse_cn_rmb_uppercase("壹拾贰万伍仟元整"), Some(125_000.0));
        assert_eq!(parse_cn_rmb_uppercase("捌万零伍佰元伍角陆分"), Some(80_500.56));
        assert_eq!(parse_cn_rmb_uppercase("叁佰贰拾万元整"), Some(3_200_000.0));
        assert_eq!(parse_cn_rmb_uppercase("壹亿零贰拾万元整"), Some(100_200_000.0));

        let raw_paras = vec![
            (1, "Normal".into(), "项目编号：DH-2026-009，合同总价人民币壹拾贰万伍仟元整（¥125,000.00）。".into()),
            (2, "Normal".into(), "补充条款：费用人民币壹拾贰万伍仟元整，小写¥120,000.00。".into()),
            (3, "Normal".into(), "附件说明：本项目编号：DH-2026-010 须同步归档。".into()),
        ];
        let raw_tables = vec![
            (3, vec![
                vec!["序号".into(), "服务名称".into(), "含税金额".into()],
                vec!["1".into(), "基础体检".into(), "¥40,000.00".into()],
                vec!["2".into(), "深度筛查".into(), "¥35,000.00".into()],
                vec!["合计".into(), "".into(), "¥80,000.00".into()],
            ]),
            (3, vec![
                vec!["序号".into(), "服务名称".into(), "含税金额".into()],
                vec!["1".into(), "基础体检".into(), "¥40,000.00".into()],
                vec!["2".into(), "深度筛查".into(), "¥35,000.00".into()],
                vec!["合计".into(), "".into(), "¥75,000.00".into()],
            ]),
        ];

        let idx = DocIndex::build_from_parts("财务核验测试.docx", raw_paras, raw_tables);
        let issues = idx.audit_precision_issues();

        // Expect exactly 3 precision errors: 1 RMB mismatch (para 2), 1 table sum mismatch (table 1), 1 code conflict (para 3)
        // Table 2 sums cleanly (40000+35000=75000) and Para 1 matches (125000==125000) -> zero false positives!
        assert_eq!(issues.len(), 3, "Expected 3 precision issues, got: {:?}", issues);
        assert!(issues.iter().any(|i| i["category"] == "rmb" && i["paragraphIndex"] == 2));
        assert!(issues.iter().any(|i| i["category"] == "table_sum" && i["tableIndex"] == 1));
        assert!(issues.iter().any(|i| i["category"] == "code_conflict" && i["paragraphIndex"] == 3));
        println!("PRECISION_OK: caught 3/3 financial & code defects with 0 false positives");
    }
}
