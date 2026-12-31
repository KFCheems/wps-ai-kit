use std::collections::HashMap;

pub struct MaskMap {
    pairs: Vec<(String, String)>, // (placeholder, original)
}

impl MaskMap {
    pub fn restore(&self, text: &str) -> String {
        let mut out = text.to_string();
        for (ph, orig) in &self.pairs {
            out = out.replace(ph, orig);
        }
        out
    }

    pub fn count(&self) -> usize {
        self.pairs.len()
    }
}

/// Mask sensitive Chinese/business PII (phone numbers, ID cards, emails, custom terms)
/// before sending text to external cloud APIs; restore losslessly on response.
pub fn mask_sensitive(input: &str, custom_terms: &[String]) -> (String, MaskMap) {
    let mut out = input.to_string();
    let mut seen: HashMap<String, String> = HashMap::new();
    let mut pairs: Vec<(String, String)> = Vec::new();

    let mut register = |orig: String, tag: &str, current: &mut String| {
        if orig.is_empty() {
            return;
        }
        let ph = if let Some(existing) = seen.get(&orig) {
            existing.clone()
        } else {
            let p = format!("[{}_{}]", tag, pairs.len() + 1);
            seen.insert(orig.clone(), p.clone());
            pairs.push((p.clone(), orig.clone()));
            p
        };
        *current = current.replace(&orig, &ph);
    };

    // 1. Custom user-defined confidential terms (project names, clients, etc.)
    for term in custom_terms {
        let t = term.trim();
        if t.len() >= 2 && out.contains(t) {
            register(t.to_string(), "CONF", &mut out);
        }
    }

    // 2. 18-digit Chinese ID card / 11-digit mobile numbers
    let bytes = out.clone();
    let chars: Vec<char> = bytes.chars().collect();
    let mut i = 0;
    while i < chars.len() {
        if chars[i].is_ascii_digit() {
            let start = i;
            while i < chars.len() && (chars[i].is_ascii_digit() || (i - start == 17 && (chars[i] == 'X' || chars[i] == 'x'))) {
                i += 1;
            }
            let token: String = chars[start..i].iter().collect();
            if token.len() == 18 && token.chars().take(17).all(|c| c.is_ascii_digit()) {
                register(token, "ID", &mut out);
            } else if token.len() == 11 && token.starts_with('1') && matches!(chars[start + 1], '3'..='9') {
                register(token, "PHONE", &mut out);
            }
        } else {
            i += 1;
        }
    }

    // 3. Emails
    for word in bytes.split(|c: char| c.is_whitespace() || matches!(c, ',' | ';' | '，' | '；' | '（' | '）' | '(' | ')')) {
        if word.contains('@') && word.contains('.') && word.len() >= 6 && !word.starts_with('@') {
            register(word.to_string(), "EMAIL", &mut out);
        }
    }

    (out, MaskMap { pairs })
}
