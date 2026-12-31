use serde::{Deserialize, Serialize};
use serde_json::{json, Value};
use std::collections::HashSet;

#[derive(Debug, Clone, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct AuditIssue {
    pub severity: String,      // "error" | "warn"
    pub category: String,      // "math" | "table_sum" | "rmb_case" | "entity" | "numbering" | "placeholder" | "punctuation"
    pub category_label: String, // Human-readable Chinese label
    pub kind: String,          // "format" | "placeholder" | "data"
    pub paragraph_index: i32,  // 1-based Word paragraph index (0 if table-level)
    pub table_index: i32,      // 1-based Word table index (0 if paragraph-level)
    pub quote: String,
    pub context: String,
    pub message: String,
    pub suggestion: String,
    pub fixable: bool,
    pub replacement: String,
}

#[derive(Debug, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct AuditReq {
    #[serde(default)]
    pub text: String,
    #[serde(default)]
    pub paragraphs: Vec<(i32, String)>,
    #[serde(default)]
    pub tables: Vec<Vec<Vec<String>>>,
}

fn is_self_comment_noise(line: &str) -> bool {
    line.starts_with("[placeholder]")
        || line.starts_with("[punctuation]")
        || line.starts_with("[math]")
        || line.starts_with("[table_sum]")
        || line.starts_with("[rmb_case]")
        || line.starts_with("[entity]")
        || line.contains("发现未填占位符「")
}

fn snippet_around(line: &str, needle: &str, radius: usize) -> String {
    let chars: Vec<char> = line.chars().collect();
    if chars.len() <= radius * 2 + 12 {
        return line.to_string();
    }
    if let Some(byte_pos) = line.find(needle) {
        let char_pos = line[..byte_pos].chars().count();
        let needle_len = needle.chars().count();
        let start = char_pos.saturating_sub(radius);
        let end = (char_pos + needle_len + radius).min(chars.len());
        let mut s = String::new();
        if start > 0 {
            s.push('…');
        }
        s.extend(&chars[start..end]);
        if end < chars.len() {
            s.push('…');
        }
        return s;
    }
    chars.iter().take(48).collect()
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
    let units = [
        "台", "套", "项", "个", "支", "根", "块", "米", "点", "路", "口", "批", "组", "箱", "件",
        "人", "名", "次", "份", "页",
    ];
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

fn check_inline_totals(paras: &[(i32, String)], issues: &mut Vec<AuditIssue>) {
    let total_markers = ["共计部署", "共计配置", "共计采购", "共计安装", "共计", "总计", "合计"];
    let detail_markers = ["包含", "包括", "其中", "分为", "分别为"];

    for (pidx, line) in paras {
        let trimmed = line.trim();
        if trimmed.len() < 12 || is_self_comment_noise(trimmed) {
            continue;
        }
        for sent in trimmed.split(|c| c == '。' || c == ';' || c == '；') {
            let s = sent.trim();
            if s.is_empty() {
                continue;
            }
            let total_pos = total_markers.iter().filter_map(|m| s.find(m)).min();
            let detail_pos = detail_markers.iter().filter_map(|m| s.find(m)).min();
            if let (Some(tp), Some(dp)) = (total_pos, detail_pos) {
                let (head, tail) = if dp > tp {
                    (&s[tp..dp], &s[dp..])
                } else {
                    (&s[tp..], &s[dp..tp])
                };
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
                                category_label: "数值合计异常".into(),
                                kind: "data".into(),
                                paragraph_index: *pidx,
                                table_index: 0,
                                quote: quote.clone(),
                                context: snippet_around(trimmed, &quote, 18),
                                message: format!(
                                    "总述为 {}{}，明细分项相加为 {}{}（差额 {:+.2}{}）",
                                    claimed_total, unit, sum, unit, diff, unit
                                ),
                                suggestion: format!(
                                    "分项明细为 {}，请核对总数应为 {}{} 还是遗漏分项。",
                                    same_unit
                                        .iter()
                                        .map(|v| format!("{}", v))
                                        .collect::<Vec<_>>()
                                        .join(" + "),
                                    sum,
                                    unit
                                ),
                                fixable: false,
                                replacement: String::new(),
                            });
                        }
                    }
                }
            }
        }
    }
}

fn parse_chinese_rmb(s: &str) -> Option<f64> {
    let mut has_digit = false;
    let mut total = 0.0_f64;
    let mut section = 0.0_f64;
    let mut num = 0.0_f64;
    let mut after_yuan = false;

    for ch in s.chars() {
        match ch {
            '零' => { has_digit = true; num = 0.0; }
            '壹' => { has_digit = true; num = 1.0; }
            '贰' | '貳' => { has_digit = true; num = 2.0; }
            '叁' | '參' => { has_digit = true; num = 3.0; }
            '肆' => { has_digit = true; num = 4.0; }
            '伍' => { has_digit = true; num = 5.0; }
            '陆' | '陸' => { has_digit = true; num = 6.0; }
            '柒' => { has_digit = true; num = 7.0; }
            '捌' => { has_digit = true; num = 8.0; }
            '玖' => { has_digit = true; num = 9.0; }
            '拾' => { has_digit = true; let v = if num == 0.0 { 1.0 } else { num }; section += v * 10.0; num = 0.0; }
            '佰' => { has_digit = true; let v = if num == 0.0 { 1.0 } else { num }; section += v * 100.0; num = 0.0; }
            '仟' => { has_digit = true; let v = if num == 0.0 { 1.0 } else { num }; section += v * 1000.0; num = 0.0; }
            '万' | '萬' => { section = (section + num) * 10_000.0; total += section; section = 0.0; num = 0.0; }
            '亿' | '億' => { section = (section + num) * 100_000_000.0; total += section; section = 0.0; num = 0.0; }
            '元' | '圆' | '圓' => { total += section + num; section = 0.0; num = 0.0; after_yuan = true; }
            '角' => { total += num * 0.1; num = 0.0; after_yuan = true; }
            '分' => { total += num * 0.01; num = 0.0; after_yuan = true; }
            '整' | '正' => {}
            _ => break,
        }
    }
    if !after_yuan {
        total += section + num;
    }
    if has_digit && total > 0.0 { Some(total) } else { None }
}

fn is_rmb_char(ch: char) -> bool {
    matches!(
        ch,
        '零' | '壹' | '贰' | '貳' | '叁' | '參' | '肆' | '伍' | '陆' | '陸' | '柒' | '捌'
            | '玖' | '拾' | '佰' | '仟' | '万' | '萬' | '亿' | '億' | '元' | '圆' | '圓' | '角'
            | '分' | '整' | '正'
    )
}

fn extract_arabic_yuan(line: &str) -> Vec<f64> {
    let chars: Vec<char> = line.chars().collect();
    let mut out = Vec::new();
    let mut i = 0;
    while i < chars.len() {
        let has_prefix = chars[i] == '￥' || chars[i] == '¥';
        if has_prefix { i += 1; }
        if i < chars.len() && chars[i].is_ascii_digit() {
            let start = i;
            while i < chars.len() && (chars[i].is_ascii_digit() || chars[i] == ',' || chars[i] == '.') {
                i += 1;
            }
            let raw: String = chars[start..i].iter().filter(|c| **c != ',').collect();
            let mut j = i;
            while j < chars.len() && chars[j].is_whitespace() { j += 1; }
            let rest: String = chars[j..chars.len().min(j + 2)].iter().collect();
            let mult = if rest.starts_with("万元") {
                Some(10_000.0)
            } else if rest.starts_with('元') || rest.starts_with('圆') || has_prefix {
                Some(1.0)
            } else {
                None
            };
            if let (Some(m), Ok(v)) = (mult, raw.parse::<f64>()) {
                if v > 0.0 { out.push(v * m); }
            }
        } else {
            i += 1;
        }
    }
    out
}

fn check_rmb_case(paras: &[(i32, String)], issues: &mut Vec<AuditIssue>) {
    for (pidx, line) in paras {
        let t = line.trim();
        if t.len() < 8 || is_self_comment_noise(t) { continue; }
        let chars: Vec<char> = t.chars().collect();
        let mut rmb_vals: Vec<(String, f64)> = Vec::new();
        let mut i = 0;
        while i < chars.len() {
            if is_rmb_char(chars[i]) {
                let start = i;
                while i < chars.len() && is_rmb_char(chars[i]) { i += 1; }
                let seg: String = chars[start..i].iter().collect();
                if seg.chars().count() >= 3 && (seg.contains('元') || seg.contains('圆') || seg.contains('万')) {
                    if let Some(val) = parse_chinese_rmb(&seg) {
                        rmb_vals.push((seg, val));
                    }
                }
            } else {
                i += 1;
            }
        }
        if rmb_vals.is_empty() { continue; }
        let arabic_vals = extract_arabic_yuan(t);
        if arabic_vals.is_empty() { continue; }
        for (seg, upper_val) in &rmb_vals {
            let matched = arabic_vals.iter().any(|a| (a - upper_val).abs() <= 0.01);
            if !matched {
                let nearest = arabic_vals
                    .iter()
                    .copied()
                    .min_by(|a, b| (a - upper_val).abs().total_cmp(&(b - upper_val).abs()))
                    .unwrap_or(0.0);
                issues.push(AuditIssue {
                    severity: "error".into(),
                    category: "rmb_case".into(),
                    category_label: "大小写金额不符".into(),
                    kind: "data".into(),
                    paragraph_index: *pidx,
                    table_index: 0,
                    quote: seg.clone(),
                    context: snippet_around(t, seg, 18),
                    message: format!("大写「{}」合 {:.2} 元，同行小写为 {:.2} 元", seg, upper_val, nearest),
                    suggestion: format!("请核对合同金额，确认应为 {:.2} 元还是 {:.2} 元。", upper_val, nearest),
                    fixable: false,
                    replacement: String::new(),
                });
            }
        }
    }
}

fn check_party_consistency(paras: &[(i32, String)], issues: &mut Vec<AuditIssue>) {
    for role in ["甲方", "乙方", "委托方", "受托方"] {
        let mut names: Vec<(i32, String, String)> = Vec::new();
        let mut seen: HashSet<String> = HashSet::new();
        for (pidx, line) in paras {
            let t = line.trim();
            if is_self_comment_noise(t) { continue; }
            for sep in ["：", ":"] {
                let pat = format!("{}{}", role, sep);
                if let Some(pos) = t.find(&pat) {
                    let after = t[pos + pat.len()..].trim();
                    let cand: String = after
                        .chars()
                        .take_while(|c| !matches!(c, '，' | '。' | '；' | ';' | '(' | '（' | ' ' | '\t'))
                        .collect();
                    let clean = cand.trim_matches(|c| c == '[' || c == ']' || c == '【' || c == '】');
                    if clean.chars().count() >= 4
                        && !clean.contains("待")
                        && (clean.contains("公司")
                            || clean.contains("医院")
                            || clean.contains("中心")
                            || clean.contains("局")
                            || clean.contains("大学")
                            || clean.contains("研究所")
                            || clean.contains("银行"))
                    {
                        if seen.insert(clean.to_string()) {
                            names.push((*pidx, clean.to_string(), snippet_around(t, clean, 16)));
                        }
                    }
                }
            }
        }
        if names.len() >= 2 {
            let (pidx, ref q, ref ctx) = names[1];
            let joined = names.iter().map(|(_, n, _)| n.as_str()).collect::<Vec<_>>().join("」与「");
            issues.push(AuditIssue {
                severity: "warn".into(),
                category: "entity".into(),
                category_label: "主体名称不一致".into(),
                kind: "data".into(),
                paragraph_index: pidx,
                table_index: 0,
                quote: q.clone(),
                context: ctx.clone(),
                message: format!("{}出现多个表述「{}」", role, joined),
                suggestion: format!("建议统一全文中{}的标准全称。", role),
                fixable: false,
                replacement: String::new(),
            });
        }
    }
}

fn check_tables(tables: &[Vec<Vec<String>>], issues: &mut Vec<AuditIssue>) {
    for (ti, tbl) in tables.iter().enumerate() {
        if tbl.len() < 2 { continue; }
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
                            category_label: "表格序号断层".into(),
                            kind: "data".into(),
                            paragraph_index: 0,
                            table_index: (ti + 1) as i32,
                            quote: row_preview.chars().take(20).collect(),
                            context: format!("表 {} 第 {} 行（{}）", ti + 1, ri + 1, row_preview.chars().take(20).collect::<String>()),
                            message: format!("表 {} 第 {} 行序号期望 {}，实际为 {}", ti + 1, ri + 1, expected, num),
                            suggestion: format!("将序号修正为 {} 或检查是否漏行。", expected),
                            fixable: false,
                            replacement: String::new(),
                        });
                        expected = num + 1;
                    } else {
                        expected += 1;
                    }
                }
            }
        }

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
                            if pl.contains("小计") || pl.contains("合计") || pl.contains("总计") { continue; }
                            if let Some(v) = prev.get(col).and_then(|s| parse_number(s)) {
                                sum += v;
                                count += 1;
                            }
                        }
                        if count >= 1 && (sum - claimed).abs() > 0.01 {
                            let hdr = tbl[0].get(col).map(|s| s.trim()).unwrap_or("数值列");
                            let q = row.get(col).cloned().unwrap_or_default();
                            issues.push(AuditIssue {
                                severity: "error".into(),
                                category: "table_sum".into(),
                                category_label: "表格合计错误".into(),
                                kind: "data".into(),
                                paragraph_index: 0,
                                table_index: (ti + 1) as i32,
                                quote: q.clone(),
                                context: format!("表 {} 合计行「{}」列标注 {}", ti + 1, hdr, q),
                                message: format!("表 {}「{}」列标注 {}，实际相加为 {:.2}（差额 {:+.2}）", ti + 1, hdr, claimed, sum, sum - claimed),
                                suggestion: format!("建议将合计修正为 {:.2}。", sum),
                                fixable: false,
                                replacement: String::new(),
                            });
                        }
                    }
                }
            }
        }
    }
}

fn check_hygiene(paras: &[(i32, String)], issues: &mut Vec<AuditIssue>) {
    let placeholders = [
        "[待填写]", "[待补充]", "【待填写】", "【待补充】", "【】", "（待填）", "____", "TBD", "TODO", "待定", "暂定", "XX", "xxx",
    ];
    for (pidx, line) in paras {
        let t = line.trim();
        if t.is_empty() || is_self_comment_noise(t) { continue; }

        for ph in placeholders {
            if t.contains(ph) {
                issues.push(AuditIssue {
                    severity: "warn".into(),
                    category: "placeholder".into(),
                    category_label: "未填占位符".into(),
                    kind: "placeholder".into(),
                    paragraph_index: *pidx,
                    table_index: 0,
                    quote: ph.to_string(),
                    context: snippet_around(t, ph, 18),
                    message: format!("存在未填占位符「{}」", ph),
                    suggestion: "可在下方直接输入确定值原地替换。".into(),
                    fixable: false,
                    replacement: String::new(),
                });
                break;
            }
        }

        // Fixable duplicate punctuation
        for (dup, fixed) in [("。。", "。"), ("，，", "，"), ("、、", "、")] {
            if t.contains(dup) {
                issues.push(AuditIssue {
                    severity: "warn".into(),
                    category: "punctuation".into(),
                    category_label: "重复标点".into(),
                    kind: "format".into(),
                    paragraph_index: *pidx,
                    table_index: 0,
                    quote: dup.to_string(),
                    context: snippet_around(t, dup, 18),
                    message: format!("存在连续重复标点「{}」", dup),
                    suggestion: format!("可一键修订替换为单个「{}」。", fixed),
                    fixable: true,
                    replacement: fixed.to_string(),
                });
                break;
            }
        }

        // Fixable mixed Chinese/English brackets
        if t.contains('（') && t.contains(')') && !t.contains('(') {
            issues.push(AuditIssue {
                severity: "warn".into(),
                category: "punctuation".into(),
                category_label: "中英文括号混用".into(),
                kind: "format".into(),
                paragraph_index: *pidx,
                table_index: 0,
                quote: ")".to_string(),
                context: snippet_around(t, ")", 18),
                message: "左括号为中文「（」，右括号误用英文「)」".into(),
                suggestion: "可一键修订替换为全角中文「）」。".into(),
                fixable: true,
                replacement: "）".to_string(),
            });
        } else if t.contains('(') && t.contains('）') && !t.contains(')') {
            issues.push(AuditIssue {
                severity: "warn".into(),
                category: "punctuation".into(),
                category_label: "中英文括号混用".into(),
                kind: "format".into(),
                paragraph_index: *pidx,
                table_index: 0,
                quote: "(".to_string(),
                context: snippet_around(t, "(", 18),
                message: "左括号误用英文「(」，右括号为中文「）」".into(),
                suggestion: "可一键修订替换为全角中文「（」。".into(),
                fixable: true,
                replacement: "（".to_string(),
            });
        }
    }
}

pub fn run_deterministic_audit(req: &AuditReq) -> Value {
    let paras: Vec<(i32, String)> = if !req.paragraphs.is_empty() {
        req.paragraphs.clone()
    } else {
        req.text
            .lines()
            .enumerate()
            .map(|(i, s)| ((i + 1) as i32, s.to_string()))
            .collect()
    };

    let mut issues: Vec<AuditIssue> = Vec::new();
    check_inline_totals(&paras, &mut issues);
    check_rmb_case(&paras, &mut issues);
    check_party_consistency(&paras, &mut issues);
    check_tables(&req.tables, &mut issues);
    check_hygiene(&paras, &mut issues);
    issues.truncate(100);

    let error_count = issues.iter().filter(|i| i.severity == "error").count();
    let warn_count = issues.iter().filter(|i| i.severity == "warn").count();
    let fixable_count = issues.iter().filter(|i| i.fixable).count();

    json!({
        "ok": true,
        "engine": "rust-deterministic",
        "errorCount": error_count,
        "warnCount": warn_count,
        "fixableCount": fixable_count,
        "tableCount": req.tables.len(),
        "issues": issues
    })
}
