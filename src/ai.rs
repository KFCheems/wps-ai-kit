use crate::config::{load_config, resolve_path, AppConfig, LocalCfg};
use crate::ocr::is_cjk;
use crate::privacy::mask_sensitive;
use crate::rag::{retrieve_context, RefDoc};
use serde::{Deserialize, Serialize};
use serde_json::{json, Value};
use std::io::{BufRead, BufReader, Read};
use std::path::Path;
use std::process::{Command, Stdio};
use std::sync::{mpsc, Arc, Mutex};
use std::thread;
use std::time::{Duration, Instant, SystemTime, UNIX_EPOCH};

#[cfg(windows)]
use std::os::windows::process::CommandExt;

#[cfg(windows)]
const CREATE_NO_WINDOW: u32 = 0x0800_0000;

#[derive(Default)]
pub struct LlamaState {
    pub pid: Option<u32>,
    pub last_used: u64,
}

pub fn now_secs() -> u64 {
    SystemTime::now()
        .duration_since(UNIX_EPOCH)
        .map(|d| d.as_secs())
        .unwrap_or(0)
}

fn hidden_cmd(prog: &str) -> Command {
    let mut c = Command::new(prog);
    #[cfg(windows)]
    {
        c.creation_flags(CREATE_NO_WINDOW);
    }
    c
}

pub fn llama_health(port: u16) -> bool {
    let url = format!("{}://127.0.0.1:{}/health", "http", port);
    let agent = ureq::AgentBuilder::new()
        .timeout(Duration::from_millis(700))
        .build();
    match agent.get(&url).call() {
        Ok(resp) => resp
            .into_json::<Value>()
            .ok()
            .and_then(|v| v.get("status").and_then(|s| s.as_str()).map(|s| s == "ok"))
            .unwrap_or(false),
        Err(_) => false,
    }
}

pub fn stop_llama(llama: &Mutex<LlamaState>, port: u16) {
    let pid = {
        let mut guard = llama.lock().unwrap();
        guard.last_used = 0;
        guard.pid.take()
    };
    if let Some(p) = pid {
        let _ = hidden_cmd("taskkill")
            .args(["/PID", &p.to_string(), "/T", "/F"])
            .stdout(Stdio::null())
            .stderr(Stdio::null())
            .status();
    }
    let ps_cmd = format!(
        "Get-NetTCPConnection -State Listen -LocalPort {} -ErrorAction SilentlyContinue | ForEach-Object {{ Stop-Process -Id $_.OwningProcess -Force -ErrorAction SilentlyContinue }}",
        port
    );
    let _ = hidden_cmd("powershell.exe")
        .args(["-NoProfile", "-Command", &ps_cmd])
        .stdout(Stdio::null())
        .stderr(Stdio::null())
        .status();
}

pub fn ensure_llama(root: &Path, llama: &Mutex<LlamaState>, cfg: &LocalCfg) -> Result<(), String> {
    if llama_health(cfg.llama_port) {
        llama.lock().unwrap().last_used = now_secs();
        return Ok(());
    }
    let exe = resolve_path(root, &cfg.llama_exe);
    let model = resolve_path(root, &cfg.model_path);
    if !exe.exists() {
        return Err(format!("未找到 llama-server.exe: {}", exe.display()));
    }
    if !model.exists() {
        return Err(format!("未找到本地模型: {}", model.display()));
    }

    let mut cmd = hidden_cmd(exe.to_string_lossy().as_ref());
    if let Some(parent) = exe.parent() {
        cmd.current_dir(parent);
    }
    let child = cmd
        .args([
            "-m",
            model.to_string_lossy().as_ref(),
            "--host",
            "127.0.0.1",
            "--port",
            &cfg.llama_port.to_string(),
            "-c",
            &cfg.ctx_size.to_string(),
            "-ngl",
            &cfg.gpu_layers.to_string(),
            "-t",
            &cfg.threads.to_string(),
            "--no-warmup",
        ])
        .stdin(Stdio::null())
        .stdout(Stdio::null())
        .stderr(Stdio::null())
        .spawn()
        .map_err(|e| format!("启动 llama-server 失败: {}", e))?;

    {
        let mut g = llama.lock().unwrap();
        g.pid = Some(child.id());
        g.last_used = now_secs();
    }

    for _ in 0..100 {
        thread::sleep(Duration::from_millis(700));
        if llama_health(cfg.llama_port) {
            llama.lock().unwrap().last_used = now_secs();
            return Ok(());
        }
    }
    Err("本地模型启动超时".into())
}

fn detect_target_lang(text: &str, requested: &str) -> String {
    if !requested.is_empty() && requested != "auto" {
        return requested.to_string();
    }
    let cjk = text.chars().filter(|&c| is_cjk(c)).count();
    let latin = text.chars().filter(|c| c.is_ascii_alphabetic()).count();
    if (cjk as f64) >= (latin as f64) * 0.4 {
        "英文".into()
    } else {
        "简体中文".into()
    }
}

#[derive(Debug, Clone, Deserialize, Serialize)]
pub struct ChatMsg {
    pub role: String,
    pub content: String,
}

#[derive(Debug, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct AiReq {
    #[serde(default = "default_task")]
    pub task: String,
    #[serde(default)]
    pub text: String,
    #[serde(default)]
    pub lang: String,
    #[serde(default)]
    pub prompt: String,
    #[serde(default)]
    pub doc_outline: String,
    #[serde(default)]
    pub use_refs: bool,
    #[serde(default)]
    pub messages: Vec<ChatMsg>,
}

fn default_task() -> String { "polish".into() }

pub fn build_system_prompt(req: &AiReq, rag_ctx: &str) -> String {
    let mut base = match req.task.as_str() {
        "translate" => format!(
            "你是专业技术与商务翻译。将用户输入准确翻译为{}，保持专业术语、数字与段落结构不变。只输出译文，不要解释。",
            detect_target_lang(&req.text, &req.lang)
        ),
        "polish" => "你是资深中文编辑。润色用户输入：修正错别字、语病与冗余表达，统一专业术语，保持原意、数据与段落结构不变。只输出润色后的正文，不要解释。".into(),
        "shorten" => "你是资深中文编辑。在不丢失核心数据、指标与关键事实的前提下，将用户输入大幅精简压缩，去除套话与重复表述，语言干练紧凑。只输出精简后的正文，不要解释。".into(),
        "expand" => "你是资深技术与商务文档专家。基于用户输入的核心要点，补充专业细节、实施逻辑与规范表述，使内容更充实严谨，不编造虚假数据。只输出扩写后的正文，不要解释。".into(),
        "outline" => "你是结构化文档排版助手。把杂乱文字整理成清晰层级大纲（一、（一）、1.），保留全部关键信息与数据，不编造内容。只输出整理后的正文。".into(),
        "summary" => "你是高效纪要助手。将输入压缩为精炼要点清单（每条一行，以「- 」开头），只保留核心事实、结论与待办项。".into(),
        "proofread" => "你是 OCR 文本校对专家。修正输入中的 OCR 常见错字、断行与标点错误，保留原始数字、日期与专有名词，绝不改写原意。只输出校对后的正文。".into(),
        "review" => "你是资深文档与合同审阅专家。逐条指出用户输入中的风险点、逻辑漏洞或表达问题，严格只输出 JSON 数组，格式为：[{\"quote\":\"原文中连续的5到20个字\",\"issue\":\"风险或问题简述\",\"suggestion\":\"具体修改建议\"}]。不要输出任何 Markdown 代码块或多余说明。".into(),
        "et_table" => "你是 WPS/Excel 表格处理专家。用户会给出二维表格 JSON 与处理指令。你必须严格只输出 JSON 对象：{\"headers\":[\"新列名\"],\"rows\":[[\"第1行值或=公式\"],[\"第2行值或=公式\"]]}，行数必须与输入数据行严格一致。不要输出 Markdown 代码块或多余文字。".into(),
        "wpp_notes" => "你是 PPT 演讲教练。用户会给出多页幻灯片 JSON 数组 [{\"index\":1,\"text\":\"...\"}]。为每页生成 80~160 字自然口播演讲稿，严格只输出 JSON 数组：[{\"index\":1,\"notes\":\"演讲稿...\"}]。不要输出 Markdown 代码块或多余文字。".into(),
        "custom" => {
            if req.prompt.trim().is_empty() {
                "你是专业办公文档助手，直接输出高质量结果正文。".into()
            } else {
                format!("你是专业办公文档助手。严格按指令处理文本，直接输出结果正文，不要寒暄。指令：{}", req.prompt.trim())
            }
        }
        _ => "你是专业办公文档助手，直接输出高质量结果。".into(),
    };

    if !req.doc_outline.trim().is_empty() {
        let trimmed: String = req.doc_outline.chars().take(1500).collect();
        base.push_str("\n\n【当前文档全局上下文参考】\n");
        base.push_str(&trimmed);
    }
    if !rag_ctx.trim().is_empty() {
        base.push_str("\n\n【已挂载本地参考资料】\n");
        base.push_str(rag_ctx);
    }
    base
}

fn build_messages(req: &AiReq, rag_ctx: &str) -> Vec<Value> {
    let sys = build_system_prompt(req, rag_ctx);
    let mut msgs = vec![json!({"role": "system", "content": sys})];
    if !req.messages.is_empty() {
        for m in &req.messages {
            msgs.push(json!({"role": m.role, "content": m.content}));
        }
    } else {
        msgs.push(json!({"role": "user", "content": req.text.trim()}));
    }
    msgs
}

fn resolve_endpoint(
    root: &Path,
    llama: &Mutex<LlamaState>,
    cfg: &AppConfig,
    is_vision: bool,
    task: &str,
) -> Result<(String, Option<String>, String, String), String> {
    let has_cloud = !cfg.openai.base_url.is_empty() && !cfg.openai.model.is_empty();
    let use_cloud = match cfg.provider.as_str() {
        "openai" => has_cloud,
        "auto" => {
            // Smart auto-routing: heavy semantic/vision tasks -> cloud if configured; light/private tasks -> local
            let heavy = is_vision || matches!(task, "review" | "expand" | "et_table" | "wpp_notes");
            heavy && has_cloud
        }
        _ => false,
    };

    if use_cloud {
        let base = cfg.openai.base_url.trim_end_matches('/');
        let url = if base.ends_with("/chat/completions") {
            base.to_string()
        } else {
            format!("{}/chat/completions", base)
        };
        let model = if is_vision && !cfg.openai.vision_model.trim().is_empty() {
            cfg.openai.vision_model.trim().to_string()
        } else {
            cfg.openai.model.trim().to_string()
        };
        let auth = if cfg.openai.api_key.is_empty() {
            None
        } else {
            Some(format!("Bearer {}", cfg.openai.api_key))
        };
        let label = format!("openai:{}", model);
        return Ok((url, auth, model, label));
    }

    ensure_llama(root, llama, &cfg.local)?;
    let url = format!("{}://127.0.0.1:{}/v1/chat/completions", "http", cfg.local.llama_port);
    Ok((url, None, "local".into(), "local:llama.cpp".into()))
}

pub fn extract_json_block(raw: &str) -> Value {
    let s = raw.trim();
    if let Ok(v) = serde_json::from_str::<Value>(s) {
        return v;
    }
    // Strip ```json ... ``` fences if model emitted them
    let cleaned = s
        .trim_start_matches("```json")
        .trim_start_matches("```JSON")
        .trim_start_matches("```")
        .trim_end_matches("```")
        .trim();
    if let Ok(v) = serde_json::from_str::<Value>(cleaned) {
        return v;
    }
    // Try finding first [ or { to matching last ] or }
    if let (Some(a), Some(b)) = (cleaned.find('['), cleaned.rfind(']')) {
        if a < b {
            if let Ok(v) = serde_json::from_str::<Value>(&cleaned[a..=b]) {
                return v;
            }
        }
    }
    if let (Some(a), Some(b)) = (cleaned.find('{'), cleaned.rfind('}')) {
        if a < b {
            if let Ok(v) = serde_json::from_str::<Value>(&cleaned[a..=b]) {
                return v;
            }
        }
    }
    Value::Null
}

pub fn run_ai_sync(
    root: &Path,
    llama: &Mutex<LlamaState>,
    refs: &[RefDoc],
    extra_ctx: &str,
    req: &AiReq,
) -> Result<Value, String> {
    if req.text.trim().is_empty() && req.messages.is_empty() {
        return Err("没有可处理的文字".into());
    }
    let cfg = load_config(root);
    let query_str = if !req.text.is_empty() {
        req.text.as_str()
    } else {
        req.messages.last().map(|m| m.content.as_str()).unwrap_or("")
    };
    let mut rag_ctx = if req.use_refs {
        retrieve_context(refs, query_str, 3, 2200)
    } else {
        String::new()
    };
    if !extra_ctx.trim().is_empty() {
        if !rag_ctx.is_empty() {
            rag_ctx.push_str("\n\n");
        }
        rag_ctx.push_str(extra_ctx);
    }
    let (url, auth, model, backend) = resolve_endpoint(root, llama, &cfg, false, &req.task)?;
    let mut msgs = build_messages(req, &rag_ctx);

    let is_cloud = backend.starts_with("openai:");
    let mask_map = if is_cloud && cfg.privacy_mask {
        let mut combined_map = None;
        for m in msgs.iter_mut() {
            if let Some(c) = m.get("content").and_then(|v| v.as_str()) {
                let (masked, mp) = mask_sensitive(c, &cfg.privacy_terms);
                m["content"] = json!(masked);
                if mp.count() > 0 {
                    combined_map = Some(mp);
                }
            }
        }
        combined_map
    } else {
        None
    };

    let agent = ureq::AgentBuilder::new()
        .timeout(Duration::from_secs(240))
        .build();
    let mut r = agent.post(&url).set("Content-Type", "application/json");
    if let Some(a) = auth {
        r = r.set("Authorization", &a);
    }
    let body = json!({
        "model": model,
        "messages": msgs,
        "temperature": 0.25,
        "max_tokens": 2048,
        "stream": false
    });
    let resp = r.send_json(body).map_err(|e| format!("模型请求失败: {}", e))?;
    if backend.starts_with("local:") {
        llama.lock().unwrap().last_used = now_secs();
    }
    let j: Value = resp.into_json().map_err(|e| format!("响应解析失败: {}", e))?;
    let mut text = j["choices"][0]["message"]["content"]
        .as_str()
        .unwrap_or("")
        .trim()
        .to_string();
    if let Some(mp) = mask_map {
        text = mp.restore(&text);
    }
    if text.is_empty() {
        return Err("模型未返回内容".into());
    }
    let structured = if matches!(req.task.as_str(), "review" | "et_table" | "wpp_notes") {
        extract_json_block(&text)
    } else {
        Value::Null
    };
    Ok(json!({
        "text": text,
        "structured": structured,
        "backend": backend
    }))
}

// Channel-backed Read implementation for true chunked SSE streaming in tiny_http
pub struct ChannelReader {
    rx: mpsc::Receiver<Vec<u8>>,
    buf: Vec<u8>,
    pos: usize,
}

impl Read for ChannelReader {
    fn read(&mut self, out: &mut [u8]) -> std::io::Result<usize> {
        while self.pos >= self.buf.len() {
            match self.rx.recv() {
                Ok(chunk) => {
                    self.buf = chunk;
                    self.pos = 0;
                }
                Err(_) => return Ok(0),
            }
        }
        let n = (self.buf.len() - self.pos).min(out.len());
        out[..n].copy_from_slice(&self.buf[self.pos..self.pos + n]);
        self.pos += n;
        Ok(n)
    }
}

pub fn run_ai_stream(
    root: std::path::PathBuf,
    llama: Arc<Mutex<LlamaState>>,
    refs: Vec<RefDoc>,
    extra_ctx: String,
    req: AiReq,
) -> ChannelReader {
    let (tx, rx) = mpsc::channel::<Vec<u8>>();
    thread::spawn(move || {
        let send_evt = |v: Value| -> bool {
            let line = format!("data: {}\n\n", v);
            tx.send(line.into_bytes()).is_ok()
        };

        if req.text.trim().is_empty() && req.messages.is_empty() {
            let _ = send_evt(json!({"error": "没有可处理的文字"}));
            return;
        }
        let cfg = load_config(&root);
        let query_str = if !req.text.is_empty() {
            req.text.as_str()
        } else {
            req.messages.last().map(|m| m.content.as_str()).unwrap_or("")
        };
        let mut rag_ctx = if req.use_refs {
            retrieve_context(&refs, query_str, 3, 2200)
        } else {
            String::new()
        };
        if !extra_ctx.trim().is_empty() {
            if !rag_ctx.is_empty() {
                rag_ctx.push_str("\n\n");
            }
            rag_ctx.push_str(&extra_ctx);
        }
        let (url, auth, model, backend) = match resolve_endpoint(&root, &llama, &cfg, false, &req.task) {
            Ok(x) => x,
            Err(e) => {
                let _ = send_evt(json!({"error": e}));
                return;
            }
        };
        let _ = send_evt(json!({"meta": {"backend": backend}}));
        let mut msgs = build_messages(&req, &rag_ctx);
        let is_cloud = backend.starts_with("openai:");
        if is_cloud && cfg.privacy_mask {
            for m in msgs.iter_mut() {
                if let Some(c) = m.get("content").and_then(|v| v.as_str()) {
                    let (masked, _) = mask_sensitive(c, &cfg.privacy_terms);
                    m["content"] = json!(masked);
                }
            }
        }

        let agent = ureq::AgentBuilder::new()
            .timeout(Duration::from_secs(240))
            .build();
        let mut r = agent.post(&url).set("Content-Type", "application/json");
        if let Some(a) = auth {
            r = r.set("Authorization", &a);
        }
        let body = json!({
            "model": model,
            "messages": msgs,
            "temperature": 0.25,
            "max_tokens": 2048,
            "stream": true
        });
        let resp = match r.send_json(body) {
            Ok(rp) => rp,
            Err(e) => {
                let _ = send_evt(json!({"error": format!("流式请求失败: {}", e)}));
                return;
            }
        };

        let reader = BufReader::new(resp.into_reader());
        for line_res in reader.lines() {
            let line = match line_res {
                Ok(l) => l,
                Err(_) => break,
            };
            let trimmed = line.trim();
            if !trimmed.starts_with("data:") {
                continue;
            }
            let payload = trimmed.trim_start_matches("data:").trim();
            if payload == "[DONE]" {
                break;
            }
            if let Ok(v) = serde_json::from_str::<Value>(payload) {
                if let Some(delta) = v["choices"][0]["delta"]["content"].as_str() {
                    if !delta.is_empty() && !send_evt(json!({"delta": delta})) {
                        break; // client aborted stream
                    }
                }
            }
        }
        if backend.starts_with("local:") {
            llama.lock().unwrap().last_used = now_secs();
        }
        let _ = send_evt(json!({"done": true, "backend": backend}));
    });

    ChannelReader {
        rx,
        buf: Vec::new(),
        pos: 0,
    }
}

pub fn run_vision(
    root: &Path,
    llama: &Mutex<LlamaState>,
    data_url: &str,
    mode: &str,
    extra_prompt: &str,
) -> Result<Value, String> {
    let cfg = load_config(root);
    let (url, auth, model, backend) = resolve_endpoint(root, llama, &cfg, true, "vision")?;
    let instruction = match mode {
        "table" => "提取图片中的完整表格，严格只输出 JSON：{\"headers\":[\"列1\",\"列2\"],\"rows\":[[\"值1\",\"值2\"]]}。不要输出 Markdown 代码块或任何解释。".to_string(),
        "formula" => "识别图片中的所有数学/化学公式，只输出干净的标准 LaTeX（多个公式按行分隔），不要任何多余解释。".to_string(),
        _ => {
            if extra_prompt.trim().is_empty() {
                "高精度识别图片中的全部文字与结构，按原排版输出干净文本，不要编造。".to_string()
            } else {
                extra_prompt.trim().to_string()
            }
        }
    };

    let agent = ureq::AgentBuilder::new()
        .timeout(Duration::from_secs(180))
        .build();
    let mut r = agent.post(&url).set("Content-Type", "application/json");
    if let Some(a) = auth {
        r = r.set("Authorization", &a);
    }
    let body = json!({
        "model": model,
        "messages": [
            {
                "role": "user",
                "content": [
                    {"type": "text", "text": instruction},
                    {"type": "image_url", "image_url": {"url": data_url}}
                ]
            }
        ],
        "temperature": 0.1,
        "max_tokens": 2048,
        "stream": false
    });
    let resp = r
        .send_json(body)
        .map_err(|e| format!("视觉模型请求失败（请确认当前模型支持 Vision 多模态）: {}", e))?;
    if backend.starts_with("local:") {
        llama.lock().unwrap().last_used = now_secs();
    }
    let j: Value = resp.into_json().map_err(|e| format!("视觉响应解析失败: {}", e))?;
    let text = j["choices"][0]["message"]["content"]
        .as_str()
        .unwrap_or("")
        .trim()
        .to_string();
    let structured = if mode == "table" {
        extract_json_block(&text)
    } else {
        Value::Null
    };
    Ok(json!({
        "text": text,
        "structured": structured,
        "backend": backend
    }))
}

pub fn test_ai_connection(root: &Path, llama: &Mutex<LlamaState>) -> Result<Value, String> {
    let t0 = Instant::now();
    let req = AiReq {
        task: "custom".into(),
        text: "ping".into(),
        lang: String::new(),
        prompt: "只回复一个字：通".into(),
        doc_outline: String::new(),
        use_refs: false,
        messages: Vec::new(),
    };
    let res = run_ai_sync(root, llama, &[], "", &req)?;
    let ms = t0.elapsed().as_millis() as u64;
    Ok(json!({
        "ok": true,
        "latencyMs": ms,
        "backend": res["backend"],
        "reply": res["text"]
    }))
}

#[derive(Debug, Deserialize)]
pub struct AgentTurnReq {
    pub messages: Vec<Value>,
    #[serde(default)]
    pub tools: Vec<Value>,
    #[serde(default)]
    pub temperature: Option<f32>,
    #[serde(default)]
    pub max_tokens: Option<u32>,
}

pub fn run_agent_turn(
    root: &Path,
    llama: &Mutex<LlamaState>,
    req: &AgentTurnReq,
) -> Result<Value, String> {
    let cfg = load_config(root);
    let (url, auth, model, backend) = resolve_endpoint(root, llama, &cfg, false, "review")?;
    let mut body = json!({
        "model": model,
        "messages": req.messages,
        "temperature": req.temperature.unwrap_or(0.2),
        "max_tokens": req.max_tokens.unwrap_or(2048),
        "stream": false
    });
    if !req.tools.is_empty() {
        body["tools"] = Value::Array(req.tools.clone());
        body["tool_choice"] = json!("auto");
    }

    let agent = ureq::AgentBuilder::new()
        .timeout(Duration::from_secs(180))
        .build();
    let mut r = agent.post(&url).set("Content-Type", "application/json");
    if let Some(a) = auth {
        r = r.set("Authorization", &a);
    }
    let resp = r
        .send_json(body)
        .map_err(|e| format!("Agent 模型请求失败: {}", e))?;
    if backend.starts_with("local:") {
        llama.lock().unwrap().last_used = now_secs();
    }
    let j: Value = resp.into_json().map_err(|e| format!("Agent 响应解析失败: {}", e))?;
    let choice = &j["choices"][0];
    let msg = choice["message"].clone();
    let content = msg["content"].as_str().unwrap_or("").to_string();
    let tool_calls = msg["tool_calls"].as_array().cloned().unwrap_or_default();
    let finish_reason = choice["finish_reason"].as_str().unwrap_or("").to_string();
    Ok(json!({
        "ok": true,
        "backend": backend,
        "message": msg,
        "content": content,
        "tool_calls": tool_calls,
        "finish_reason": finish_reason
    }))
}
