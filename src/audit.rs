use serde::{Deserialize, Serialize};
use serde_json::{json, Value};

#[derive(Debug, Clone, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct AuditIssue {
    pub severity: String, // "error" | "warn"
    pub category: String, // "math" | "table_sum" | "numbering" | "placeholder" | "punctuation"
    pub quote: String,
    pub message: String,
    pub suggestion: String,
}

#[derive(Debug, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct AuditReq {
    #[serde(default)]
    pub text: String,
    #[serde(default)]
    pub tables: Vec<Vec<Vec<String>>>,
}

fn parse_number(s: &str) -> Option<f64> {
    let cleaned: String = s
        .trim()
        .replace(',', "")
        .replace('￥', "")
        .replace('¥', "")
        .replace("元", "")
        .replace("万元", "")
        .chars()
        .take_while(|c| c.is_ascii_digit() || *c == '.' || *c == '-')
        .collect();
    if cleaned.is_empty() || cleaned == "-" || cleaned == "." {
        return None;
    }
    cleaned.parse::<f64>().ok()
}

fn extract_unit_numbers(segment: &str) -> Vec<(f64, String)> {
    let units = ["台", "套", "项", "个", "支", "根", "块", "米", "点", "路", "口", "批", "组", "箱", "件"];
    let chars: Vec<char> = segment.chars().collect();
    let mut out = Vec::new();
    let mut i = 0;
    while i < chars.len() {
        if chars[i].is_ascii_digit() {
            let start = i;
            while i < chars.len() && (chars[i].is_ascii_digit() || chars[i] == '.') {
                i += 1;
            }
            let num_str: String = chars[start..i].iter().collect();
            // Skip spaces
            let mut j = i;
            while j < chars.len() && chars[j].is_whitespace() {
                j += 1;
            }
            if j < chars.len() {
                let u: String = chars[j..j + 1].iter().collect();
                if units.contains(&u.as_str()) {
                    if let Ok(v) = num_str.parse::<f64>() {
                        out.push((v, u));
                    }
                }
            }
        } else {
            i += 1;
        }
    }
    out
}

/// Deterministic cross-check: "共计部署 367 台... 包含 55 台...、8 台...、242 台..."
fn check_inline_totals(text: &str, issues: &mut Vec<AuditIssue>) {
    let total_markers = ["共计部署", "共计配置", "共计采购", "共计安装", "共计", "总计", "合计"];
    let detail_markers = ["包含", "包括", "其中", "分为", "分别为"];

    for line in text.lines() {
        let trimmed = line.trim();
        if trimmed.len() < 12 {
            continue;
        }
        // Split by sentence-ish boundaries
        for sent in trimmed.split(|c| c == '。' || c == ';' || c == '；') {
            let s = sent.trim();
            if s.is_empty() {
                continue;
            }
            let total_pos = total_markers.iter().filter_map(|m| s.find(m)).min();
            let detail_pos = detail_markers.iter().filter_map(|m| s.find(m)).min();
            if let (Some(tp), Some(dp)) = (total_pos, detail_pos) {
                if dp > tp {
                    let head = &s[tp..dp];
                    let tail = &s[dp..];
                    let head_nums = extract_unit_numbers(head);
                    let tail_nums = extract_unit_numbers(tail);
                    if let Some((claimed_total, unit)) = head_nums.first() {
                        let same_unit: Vec<f64> = tail_nums
                            .iter()
                            .filter(|(_, u)| u == unit)
                            .map(|(v, _)| *v)
                            .collect();
                        if same_unit.len() >= 2 {
                            let sum: f64 = same_unit.iter().sum();
                            if (sum - claimed_total).abs() > 0.01 {
                                let quote: String = s.chars().take(28).collect();
                                let diff = sum - claimed_total;
                                issues.push(AuditIssue {
                                    severity: "error".into(),
                                    category: "math".into(),
                                    quote,
                                    message: format!(
                                        "总述与明细合计不一致：总述为 {}{}，明细分项相加为 {}{}（差额 {:+.2}{}）",
                                        claimed_total, unit, sum, unit, diff, unit
                                    ),
                                    suggestion: format!(
                                        "请核对分项数量（{}），确认总数应为 {}{} 还是遗漏了分项。",
                                        same_unit.iter().map(|v| format!("{}", v)).collect::<Vec<_>>().join(" + "),
                                        sum,
                                        unit
                                    ),
                                });
                            }
                        }
                    }
                }
            }
        }
    }
}

/// Deterministic table column sum & sequential index verification
fn check_tables(tables: &[Vec<Vec<String>>], issues: &mut Vec<AuditIssue>) {
    for (ti, tbl) in tables.iter().enumerate() {
        if tbl.len() < 2 {
            continue;
        }
        // 1. Check sequential index column (first column if header contains 序号)
        let first_hdr = tbl[0].first().map(|s| s.trim()).unwrap_or("");
        if first_hdr.contains("序号") {
            let mut expected = 1i64;
            for (ri, row) in tbl.iter().enumerate().skip(1) {
                let cell = row.first().map(|s| s.trim()).unwrap_or("");
                if cell.is_empty() || cell.contains("合计") || cell.contains("总计") || cell.contains("小计") {
                    continue;
                }
                if let Ok(num) = cell.parse::<i64>() {
                    if num != expected {
                        let row_preview = row.get(1).map(|s| s.trim()).unwrap_or(cell);
                        issues.push(AuditIssue {
                            severity: "warn".into(),
                            category: "numbering".into(),
                            quote: row_preview.chars().take(20).collect(),
                            message: format!(
                                "表 {} 第 {} 行序号断层：期望 {}，实际为 {}",
                                ti + 1, ri + 1, expected, num
                            ),
                            suggestion: format!("将序号修正为 {} 或检查是否漏行/重复编号。", expected),
                        });
                        expected = num + 1;
                    } else {
                        expected += 1;
                    }
                }
            }
        }

        // 2. Check Total / Subtotal rows
        let max_cols = tbl.iter().map(|r| r.len()).max().unwrap_or(0);
        for (ri, row) in tbl.iter().enumerate().skip(1) {
            let row_label = row.iter().take(2).cloned().collect::<Vec<_>>().join("");
            if row_label.contains("合计") || row_label.contains("总计") {
                for col in 1..max_cols {
                    if let Some(claimed) = row.get(col).and_then(|s| parse_number(s)) {
                        let mut sum = 0.0;
                        let mut count = 0usize;
                        for prev in &tbl[1..ri] {
                            let pl = prev.iter().take(2).cloned().collect::<Vec<_>>().join("");
                            if pl.contains("小计") || pl.contains("合计") || pl.contains("总计") {
                                continue;
                            }
                            if let Some(v) = prev.get(col).and_then(|s| parse_number(s)) {
                                sum += v;
                                count += 1;
                            }
                        }
                        if count >= 2 && (sum - claimed).abs() > 0.01 {
                            let hdr = tbl[0].get(col).map(|s| s.trim()).unwrap_or("数值列");
                            issues.push(AuditIssue {
                                severity: "error".into(),
                                category: "table_sum".into(),
                                quote: row.get(col).cloned().unwrap_or_default(),
                                message: format!(
                                    "表 {}「{}」列合计验算不符：标注 {}，实际逐行相加为 {:.2}（差额 {:+.2}）",
                                    ti + 1, hdr, claimed, sum, sum - claimed
                                ),
                                suggestion: format!("将表 {} 合计行「{}」列修正为 {:.2}。", ti + 1, hdr, sum),
                            });
                        }
                    }
                }
            }
        }
    }
}

/// Deterministic placeholder, mixed-bracket, and typography hygiene check
fn check_hygiene(text: &str, issues: &mut Vec<AuditIssue>) {
    let placeholders = ["TBD", "TODO", "待定", "暂定", "【待补充】", "XX", "xxx", "（待填）"];
    for line in text.lines() {
        let t = line.trim();
        if t.is_empty() {
            continue;
        }
        for ph in placeholders {
            if t.contains(ph) {
                let quote: String = t.chars().take(24).collect();
                issues.push(AuditIssue {
                    severity: "warn".into(),
                    category: "placeholder".into(),
                    quote,
                    message: format!("发现未填占位符「{}」", ph),
                    suggestion: "交付前请替换为确定内容或数据。".into(),
                });
                break;
            }
        }
        // Mixed Chinese/English brackets on same line
        if (t.contains('（') && t.contains(')')) || (t.contains('(') && t.contains('）')) {
            let quote: String = t.chars().take(24).collect();
            issues.push(AuditIssue {
                severity: "warn".into(),
                category: "punctuation".into(),
                quote,
                message: "存在中英文括号混用".into(),
                suggestion: "统一为全角中文括号「（）」。".into(),
            });
        }
        if t.contains("。。") || t.contains("，，") || t.contains("、、") {
            let quote: String = t.chars().take(24).collect();
            issues.push(AuditIssue {
                severity: "warn".into(),
                category: "punctuation".into(),
                quote,
                message: "存在连续重复标点".into(),
                suggestion: "删除多余重复标点。".into(),
            });
        }
    }
}

pub fn run_deterministic_audit(req: &AuditReq) -> Value {
    let mut issues: Vec<AuditIssue> = Vec::new();
    check_inline_totals(&req.text, &mut issues);
    check_tables(&req.tables, &mut issues);
    check_hygiene(&req.text, &mut issues);
    issues.truncate(60);

    let error_count = issues.iter().filter(|i| i.severity == "error").count();
    let warn_count = issues.iter().filter(|i| i.severity == "warn").count();

    json!({
        "ok": true,
        "engine": "rust-deterministic",
        "errorCount": error_count,
        "warnCount": warn_count,
        "tableCount": req.tables.len(),
        "issues": issues
    })
}
