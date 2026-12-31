#![cfg_attr(not(debug_assertions), windows_subsystem = "windows")]

use base64::Engine;
use serde::{Deserialize, Serialize};
use serde_json::{json, Value};
use std::fs::{self, OpenOptions};
use std::io::{Read, Write};
use std::path::{Path, PathBuf};
use std::process::{Command, Stdio};
use std::sync::{Arc, Mutex};
use std::thread;
use std::time::{Duration, SystemTime, UNIX_EPOCH};
use tiny_http::{Header, Method, Request, Response, Server, StatusCode};

#[cfg(windows)]
use std::os::windows::process::CommandExt;

#[cfg(windows)]
const CREATE_NO_WINDOW: u32 = 0x0800_0000;

const VERSION: &str = env!("CARGO_PKG_VERSION");
const MAX_BODY_BYTES: usize = 32 * 1024 * 1024;
const ALLOWED_EXTS: &[&str] = &["png", "jpg", "jpeg", "bmp", "tif", "tiff", "webp"];

#[derive(Debug, Clone, Deserialize)]
#[serde(rename_all = "camelCase")]
struct OpenAiCfg {
    #[serde(default)]
    base_url: String,
    #[serde(default)]
    api_key: String,
    #[serde(default)]
    model: String,
}

impl Default for OpenAiCfg {
    fn default() -> Self {
        Self {
            base_url: String::new(),
            api_key: String::new(),
            model: String::new(),
        }
    }
}

#[derive(Debug, Clone, Deserialize)]
#[serde(rename_all = "camelCase")]
struct LocalCfg {
    #[serde(default = "default_llama_port")]
    llama_port: u16,
    #[serde(default = "default_llama_exe")]
    llama_exe: String,
    #[serde(default = "default_model_path")]
    model_path: String,
    #[serde(default = "default_gpu_layers")]
    gpu_layers: i32,
    #[serde(default = "default_ctx_size")]
    ctx_size: u32,
    #[serde(default = "default_threads")]
    threads: u32,
}

fn default_llama_port() -> u16 { 8099 }
fn default_llama_exe() -> String { "runtime\\llama\\llama-server.exe".into() }
fn default_model_path() -> String { "models\\Qwen2.5-3B-Instruct-Q4_K_M.gguf".into() }
fn default_gpu_layers() -> i32 { 99 }
fn default_ctx_size() -> u32 { 4096 }
fn default_threads() -> u32 { 8 }

impl Default for LocalCfg {
    fn default() -> Self {
        Self {
            llama_port: default_llama_port(),
            llama_exe: default_llama_exe(),
            model_path: default_model_path(),
            gpu_layers: default_gpu_layers(),
            ctx_size: default_ctx_size(),
            threads: default_threads(),
        }
    }
}

#[derive(Debug, Clone, Deserialize)]
#[serde(rename_all = "camelCase")]
struct AppConfig {
    #[serde(default = "default_port")]
    port: u16,
    #[serde(default = "default_provider")]
    provider: String,
    #[serde(default = "default_idle_min")]
    idle_unload_minutes: u64,
    #[serde(default)]
    openai: OpenAiCfg,
    #[serde(default)]
    local: LocalCfg,
}

fn default_port() -> u16 { 18080 }
fn default_provider() -> String { "local".into() }
fn default_idle_min() -> u64 { 5 }

impl Default for AppConfig {
    fn default() -> Self {
        Self {
            port: default_port(),
            provider: default_provider(),
            idle_unload_minutes: default_idle_min(),
            openai: OpenAiCfg::default(),
            local: LocalCfg::default(),
        }
    }
}

#[derive(Default)]
struct LlamaState {
    pid: Option<u32>,
    last_used: u64,
}

struct AppState {
    root_dir: PathBuf,
    token: String,
    llama: Mutex<LlamaState>,
}

fn now_secs() -> u64 {
    SystemTime::now()
        .duration_since(UNIX_EPOCH)
        .map(|d| d.as_secs())
        .unwrap_or(0)
}

fn resolve_root_dir() -> PathBuf {
    let exe = std::env::current_exe().unwrap_or_else(|_| PathBuf::from("."));
    let exe_dir = exe.parent().unwrap_or_else(|| Path::new(".")).to_path_buf();
    if exe_dir.join("scripts").join("ocr.ps1").exists() {
        return exe_dir;
    }
    if let Some(p1) = exe_dir.parent() {
        if p1.join("scripts").join("ocr.ps1").exists() {
            return p1.to_path_buf();
        }
        if let Some(p2) = p1.parent() {
            if p2.join("scripts").join("ocr.ps1").exists() {
                return p2.to_path_buf();
            }
        }
    }
    exe_dir
}

fn load_or_create_token(root: &Path) -> String {
    let tok_path = root.join("token.txt");
    if let Ok(s) = fs::read_to_string(&tok_path) {
        let trimmed = s.trim();
        if trimmed.len() >= 32 {
            return trimmed.to_string();
        }
    }
    let mut buf = [0u8; 24];
    let _ = getrandom::getrandom(&mut buf);
    let mut hex = String::with_capacity(48);
    for b in buf {
        hex.push_str(&format!("{:02x}", b));
    }
    let _ = fs::write(&tok_path, format!("{}\n", hex));
    hex
}

fn load_config(root: &Path) -> AppConfig {
    let cfg_path = root.join("config.json");
    if let Ok(raw) = fs::read_to_string(&cfg_path) {
        if let Ok(cfg) = serde_json::from_str::<AppConfig>(&raw) {
            return cfg;
        }
    }
    AppConfig::default()
}

fn log_line(root: &Path, msg: &str) {
    let log_path = root.join("service.log");
    let line = format!("[{}] {}\n", now_secs(), msg);
    if let Ok(meta) = fs::metadata(&log_path) {
        if meta.len() > 262_144 {
            let _ = fs::write(&log_path, &line);
            return;
        }
    }
    if let Ok(mut f) = OpenOptions::new().create(true).append(true).open(&log_path) {
        let _ = f.write_all(line.as_bytes());
    }
}

fn resolve_path(root: &Path, p: &str) -> PathBuf {
    let pb = PathBuf::from(p);
    if pb.is_absolute() { pb } else { root.join(pb) }
}

fn hidden_cmd(prog: &str) -> Command {
    let mut c = Command::new(prog);
    #[cfg(windows)]
    {
        c.creation_flags(CREATE_NO_WINDOW);
    }
    c
}

fn llama_health(port: u16) -> bool {
    let url = format!("{}://127.0.0.1:{}/health", "http", port);
    let agent = ureq::AgentBuilder::new()
        .timeout(Duration::from_millis(800))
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

fn stop_llama(state: &AppState, port: u16, reason: &str) {
    let pid = {
        let mut guard = state.llama.lock().unwrap();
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
    log_line(&state.root_dir, &format!("llama stopped ({})", reason));
}

fn ensure_llama(state: &AppState, cfg: &LocalCfg) -> Result<(), String> {
    if llama_health(cfg.llama_port) {
        state.llama.lock().unwrap().last_used = now_secs();
        return Ok(());
    }
    let exe = resolve_path(&state.root_dir, &cfg.llama_exe);
    let model = resolve_path(&state.root_dir, &cfg.model_path);
    if !exe.exists() {
        return Err(format!("未找到 llama-server.exe: {}", exe.display()));
    }
    if !model.exists() {
        return Err(format!("未找到本地模型: {}", model.display()));
    }

    log_line(&state.root_dir, "starting llama-server");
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
        let mut g = state.llama.lock().unwrap();
        g.pid = Some(child.id());
        g.last_used = now_secs();
    }

    for _ in 0..100 {
        thread::sleep(Duration::from_millis(700));
        if llama_health(cfg.llama_port) {
            state.llama.lock().unwrap().last_used = now_secs();
            log_line(&state.root_dir, &format!("llama ready pid={}", child.id()));
            return Ok(());
        }
    }
    Err("本地模型启动超时".into())
}

fn is_cjk(c: char) -> bool {
    matches!(c as u32, 0x3400..=0x9FFF | 0xFF00..=0xFFEF)
}

fn clean_cjk_spaces(s: &str) -> String {
    let chars: Vec<char> = s.chars().collect();
    let mut out = String::with_capacity(s.len());
    let mut i = 0;
    while i < chars.len() {
        if chars[i].is_whitespace() {
            let prev_cjk = i > 0 && is_cjk(chars[i - 1]);
            let mut j = i + 1;
            while j < chars.len() && chars[j].is_whitespace() {
                j += 1;
            }
            let next_cjk = j < chars.len() && is_cjk(chars[j]);
            if prev_cjk && next_cjk {
                i = j;
                continue;
            }
        }
        out.push(chars[i]);
        i += 1;
    }
    out
}

fn run_ocr(root: &Path, extra_args: &[&str]) -> Result<Value, String> {
    let ocr_ps1 = root.join("scripts").join("ocr.ps1");
    if !ocr_ps1.exists() {
        return Err(format!("缺少 OCR 脚本: {}", ocr_ps1.display()));
    }
    let mut args = vec![
        "-NoProfile",
        "-ExecutionPolicy",
        "Bypass",
        "-File",
        ocr_ps1.to_str().unwrap_or("scripts\\ocr.ps1"),
    ];
    args.extend_from_slice(extra_args);

    let output = hidden_cmd("powershell.exe")
        .args(&args)
        .output()
        .map_err(|e| format!("调用 OCR 失败: {}", e))?;

    let stdout = String::from_utf8_lossy(&output.stdout).trim().to_string();
    let stderr = String::from_utf8_lossy(&output.stderr).trim().to_string();
    if stdout.is_empty() {
        return Err(if stderr.is_empty() { "OCR 无输出".into() } else { stderr });
    }
    let obj: Value = serde_json::from_str(&stdout)
        .map_err(|_| format!("OCR 输出非 JSON: {}", &stdout[..stdout.len().min(200)]))?;
    if let Some(err) = obj.get("error").and_then(|v| v.as_str()) {
        return Err(err.to_string());
    }
    let lines: Vec<String> = obj
        .get("lines")
        .and_then(|v| v.as_array())
        .map(|arr| {
            arr.iter()
                .filter_map(|x| x.as_str())
                .map(clean_cjk_spaces)
                .collect()
        })
        .unwrap_or_default();
    let text = lines.join("\n");
    Ok(json!({
        "lines": lines,
        "text": text,
        "source": obj.get("source").and_then(|v| v.as_str()).unwrap_or("file"),
        "lang": obj.get("lang").and_then(|v| v.as_str()).unwrap_or("")
    }))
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

fn build_system_prompt(task: &str, text: &str, lang: &str, custom: &str) -> String {
    if task == "custom" && !custom.is_empty() {
        return format!(
            "你是专业中文文档编辑助手。严格按用户指令处理文本，只输出结果正文，不要寒暄或解释。指令：{}",
            custom
        );
    }
    match task {
        "translate" => format!(
            "你是专业技术与商务翻译。将用户输入准确翻译为{}，保持专业术语、数字、段落结构与格式不变。只输出译文，不要任何解释。",
            detect_target_lang(text, lang)
        ),
        "polish" => "你是资深中文编辑。润色用户输入：修正错别字、语病与冗余表达，统一专业术语，保持原意、数据与段落结构不变。只输出润色后的正文，不要解释。".into(),
        "outline" => "你是结构化文档排版助手。把杂乱文字整理成清晰层级大纲（一、（一）、1.），保留全部关键信息与数据，不编造内容。只输出整理后的正文。".into(),
        "summary" => "你是高效纪要助手。将输入压缩为精炼要点清单（每条一行，以「- 」开头），只保留核心事实、结论与待办项，不要废话。".into(),
        "proofread" => "你是 OCR 文本校对专家。修正输入中的 OCR 常见识别错字、断行与标点错误，保留原始数字、日期与专有名词，绝不改写原意或编造信息。只输出校对后的正文。".into(),
        _ => "你是专业文档编辑助手。优化用户提供的文字并保持原意，只输出正文。".into(),
    }
}

#[derive(Deserialize)]
struct AiReq {
    #[serde(default = "default_task")]
    task: String,
    #[serde(default)]
    text: String,
    #[serde(default)]
    lang: String,
    #[serde(default)]
    prompt: String,
}
fn default_task() -> String { "polish".into() }

#[derive(Serialize)]
struct AiResp {
    text: String,
    backend: String,
}

fn run_ai(state: &AppState, req: &AiReq) -> Result<AiResp, String> {
    let text = req.text.trim();
    if text.is_empty() {
        return Err("没有可处理的文字".into());
    }
    let cfg = load_config(&state.root_dir);
    let system = build_system_prompt(&req.task, text, &req.lang, req.prompt.trim());
    let agent = ureq::AgentBuilder::new()
        .timeout(Duration::from_secs(180))
        .build();

    if cfg.provider == "openai" && !cfg.openai.base_url.is_empty() && !cfg.openai.model.is_empty() {
        let base = cfg.openai.base_url.trim_end_matches('/');
        let endpoint = if base.ends_with("/chat/completions") {
            base.to_string()
        } else {
            format!("{}/chat/completions", base)
        };
        let mut r = agent.post(&endpoint).set("Content-Type", "application/json");
        if !cfg.openai.api_key.is_empty() {
            r = r.set("Authorization", &format!("Bearer {}", cfg.openai.api_key));
        }
        let body = json!({
            "model": cfg.openai.model,
            "messages": [
                {"role": "system", "content": system},
                {"role": "user", "content": text}
            ],
            "temperature": 0.25,
            "max_tokens": 2048,
            "stream": false
        });
        let resp = r
            .send_json(body)
            .map_err(|e| format!("API 请求失败: {}", e))?;
        let j: Value = resp
            .into_json()
            .map_err(|e| format!("API 响应解析失败: {}", e))?;
        let out = j["choices"][0]["message"]["content"]
            .as_str()
            .unwrap_or("")
            .trim()
            .to_string();
        if out.is_empty() {
            return Err("模型未返回内容".into());
        }
        return Ok(AiResp {
            text: out,
            backend: format!("openai:{}", cfg.openai.model),
        });
    }

    ensure_llama(state, &cfg.local)?;
    let url = format!("{}://127.0.0.1:{}/v1/chat/completions", "http", cfg.local.llama_port);
    let body = json!({
        "messages": [
            {"role": "system", "content": system},
            {"role": "user", "content": text}
        ],
        "temperature": 0.25,
        "max_tokens": 2048,
        "stream": false
    });
    let resp = agent
        .post(&url)
        .send_json(body)
        .map_err(|e| format!("本地模型推理失败: {}", e))?;
    state.llama.lock().unwrap().last_used = now_secs();
    let j: Value = resp
        .into_json()
        .map_err(|e| format!("本地模型响应解析失败: {}", e))?;
    let out = j["choices"][0]["message"]["content"]
        .as_str()
        .unwrap_or("")
        .trim()
        .to_string();
    if out.is_empty() {
        return Err("模型未返回内容".into());
    }
    Ok(AiResp {
        text: out,
        backend: "local:llama.cpp".into(),
    })
}

fn is_origin_allowed(origin: &str) -> bool {
    if origin.is_empty() || origin == "null" {
        return true;
    }
    let low = origin.to_ascii_lowercase();
    if low.starts_with("file://") {
        return true;
    }
    let http_local = format!("{}://127.0.0.1", "http");
    let https_local = format!("{}://127.0.0.1", "https");
    let http_lh = format!("{}://localhost", "http");
    let https_lh = format!("{}://localhost", "https");
    low.starts_with(&http_local)
        || low.starts_with(&https_local)
        || low.starts_with(&http_lh)
        || low.starts_with(&https_lh)
}

fn get_header(req: &Request, name: &str) -> String {
    req.headers()
        .iter()
        .find(|h| h.field.as_str().as_str().eq_ignore_ascii_case(name))
        .map(|h| h.value.as_str().to_string())
        .unwrap_or_default()
}

fn respond_json(req: Request, origin: &str, status: u16, val: Value) {
    let body = val.to_string();
    let mut resp = Response::from_string(body).with_status_code(StatusCode(status));
    if let Ok(h) = Header::from_bytes("Content-Type", "application/json; charset=utf-8") {
        resp.add_header(h);
    }
    if let Ok(h) = Header::from_bytes("Vary", "Origin") {
        resp.add_header(h);
    }
    if let Ok(h) = Header::from_bytes("X-Content-Type-Options", "nosniff") {
        resp.add_header(h);
    }
    if !origin.is_empty() && is_origin_allowed(origin) {
        if let Ok(h) = Header::from_bytes("Access-Control-Allow-Origin", origin) {
            resp.add_header(h);
        }
        if let Ok(h) = Header::from_bytes("Access-Control-Allow-Headers", "content-type, x-wps-token") {
            resp.add_header(h);
        }
        if let Ok(h) = Header::from_bytes("Access-Control-Allow-Methods", "POST, GET, OPTIONS") {
            resp.add_header(h);
        }
    }
    let _ = req.respond(resp);
}

fn read_json_body(req: &mut Request) -> Result<Value, String> {
    let mut buf = Vec::new();
    req.as_reader()
        .take((MAX_BODY_BYTES + 1) as u64)
        .read_to_end(&mut buf)
        .map_err(|e| format!("读取请求体失败: {}", e))?;
    if buf.len() > MAX_BODY_BYTES {
        return Err("请求体超过 32MB 限制".into());
    }
    if buf.is_empty() {
        return Ok(json!({}));
    }
    serde_json::from_slice(&buf).map_err(|e| format!("JSON 格式错误: {}", e))
}

fn handle_request(mut req: Request, state: Arc<AppState>) {
    let origin = get_header(&req, "origin");
    if !origin.is_empty() && !is_origin_allowed(&origin) {
        log_line(&state.root_dir, &format!("blocked origin: {}", origin));
        respond_json(req, &origin, 403, json!({ "error": "forbidden origin" }));
        return;
    }
    if req.method() == &Method::Options {
        respond_json(req, &origin, 200, json!({}));
        return;
    }

    let path = req.url().split('?').next().unwrap_or("/").to_string();
    let method = req.method().clone();

    if path == "/health" && method == Method::Get {
        let cfg = load_config(&state.root_dir);
        let llama_ok = llama_health(cfg.local.llama_port);
        respond_json(
            req,
            &origin,
            200,
            json!({
                "ok": true,
                "version": VERSION,
                "engine": "rust",
                "provider": cfg.provider,
                "llama": llama_ok,
                "idleUnloadMinutes": cfg.idle_unload_minutes,
                "pid": std::process::id()
            }),
        );
        return;
    }

    let tok = get_header(&req, "x-wps-token");
    if tok != state.token {
        respond_json(req, &origin, 401, json!({ "error": "unauthorized" }));
        return;
    }

    match (method, path.as_str()) {
        (Method::Post, "/unload") => {
            let cfg = load_config(&state.root_dir);
            stop_llama(&state, cfg.local.llama_port, "api-unload");
            respond_json(req, &origin, 200, json!({ "ok": true, "llama": false }));
        }
        (Method::Post, "/shutdown") => {
            let cfg = load_config(&state.root_dir);
            stop_llama(&state, cfg.local.llama_port, "shutdown");
            respond_json(req, &origin, 200, json!({ "ok": true }));
            std::process::exit(0);
        }
        (Method::Post, "/ocrclip") => match run_ocr(&state.root_dir, &["-FromClipboard"]) {
            Ok(v) => {
                log_line(&state.root_dir, "ocrclip ok");
                respond_json(req, &origin, 200, v);
            }
            Err(e) => respond_json(req, &origin, 400, json!({ "error": e })),
        },
        (Method::Post, "/ocrpath") => {
            let body = match read_json_body(&mut req) {
                Ok(v) => v,
                Err(e) => {
                    respond_json(req, &origin, 400, json!({ "error": e }));
                    return;
                }
            };
            let p_str = body["path"]
                .as_str()
                .unwrap_or("")
                .trim()
                .trim_matches('"')
                .trim_matches('\'')
                .to_string();
            if p_str.is_empty() {
                respond_json(req, &origin, 400, json!({ "error": "缺少图片路径" }));
                return;
            }
            let p = Path::new(&p_str);
            let ext = p
                .extension()
                .and_then(|e| e.to_str())
                .unwrap_or("")
                .to_ascii_lowercase();
            if !ALLOWED_EXTS.contains(&ext.as_str()) {
                respond_json(req, &origin, 400, json!({ "error": "仅支持常见图片格式" }));
                return;
            }
            if !p.is_file() {
                respond_json(req, &origin, 404, json!({ "error": "找不到图片文件" }));
                return;
            }
            match run_ocr(&state.root_dir, &["-Path", &p_str]) {
                Ok(v) => respond_json(req, &origin, 200, v),
                Err(e) => respond_json(req, &origin, 500, json!({ "error": e })),
            }
        }
        (Method::Post, "/ocr") => {
            let body = match read_json_body(&mut req) {
                Ok(v) => v,
                Err(e) => {
                    respond_json(req, &origin, 400, json!({ "error": e }));
                    return;
                }
            };
            let data = body["data"].as_str().unwrap_or("");
            if data.is_empty() {
                respond_json(req, &origin, 400, json!({ "error": "缺少图片数据" }));
                return;
            }
            let name = body["name"].as_str().unwrap_or("img.png");
            let ext = Path::new(name)
                .extension()
                .and_then(|e| e.to_str())
                .unwrap_or("png")
                .to_ascii_lowercase();
            let safe_ext = if ALLOWED_EXTS.contains(&ext.as_str()) { ext } else { "png".into() };
            let bytes = match base64::engine::general_purpose::STANDARD.decode(data) {
                Ok(b) => b,
                Err(_) => {
                    respond_json(req, &origin, 400, json!({ "error": "base64 解码失败" }));
                    return;
                }
            };
            let mut rnd = [0u8; 4];
            let _ = getrandom::getrandom(&mut rnd);
            let tmp = std::env::temp_dir().join(format!(
                "wpsaikit_{}_{:02x}{:02x}{:02x}{:02x}.{}",
                now_secs(), rnd[0], rnd[1], rnd[2], rnd[3], safe_ext
            ));
            if let Err(e) = fs::write(&tmp, &bytes) {
                respond_json(req, &origin, 500, json!({ "error": format!("写入临时图失败: {}", e) }));
                return;
            }
            let res = run_ocr(&state.root_dir, &["-Path", tmp.to_string_lossy().as_ref()]);
            let _ = fs::remove_file(&tmp);
            match res {
                Ok(v) => respond_json(req, &origin, 200, v),
                Err(e) => respond_json(req, &origin, 500, json!({ "error": e })),
            }
        }
        (Method::Post, "/ai") => {
            let body = match read_json_body(&mut req) {
                Ok(v) => v,
                Err(e) => {
                    respond_json(req, &origin, 400, json!({ "error": e }));
                    return;
                }
            };
            let ai_req: AiReq = match serde_json::from_value(body) {
                Ok(r) => r,
                Err(e) => {
                    respond_json(req, &origin, 400, json!({ "error": format!("参数错误: {}", e) }));
                    return;
                }
            };
            match run_ai(&state, &ai_req) {
                Ok(resp) => {
                    log_line(&state.root_dir, &format!("ai {} {}", ai_req.task, resp.backend));
                    respond_json(req, &origin, 200, json!(resp));
                }
                Err(e) => respond_json(req, &origin, 500, json!({ "error": e })),
            }
        }
        _ => respond_json(req, &origin, 404, json!({ "error": "unknown endpoint" })),
    }
}

fn main() {
    let root_dir = resolve_root_dir();
    let cfg = load_config(&root_dir);
    let token = load_or_create_token(&root_dir);
    let state = Arc::new(AppState {
        root_dir: root_dir.clone(),
        token,
        llama: Mutex::new(LlamaState::default()),
    });

    // Background idle VRAM watchdog
    let wd_state = Arc::clone(&state);
    thread::spawn(move || loop {
        thread::sleep(Duration::from_secs(30));
        let cfg_now = load_config(&wd_state.root_dir);
        let idle_secs = cfg_now.idle_unload_minutes.max(1) * 60;
        let should_stop = {
            let g = wd_state.llama.lock().unwrap();
            g.last_used > 0 && now_secs().saturating_sub(g.last_used) >= idle_secs
        };
        if should_stop {
            stop_llama(&wd_state, cfg_now.local.llama_port, "idle-timeout");
        }
    });

    let bind_addr = format!("127.0.0.1:{}", cfg.port);
    let server = match Server::http(&bind_addr) {
        Ok(s) => s,
        Err(e) => {
            log_line(&root_dir, &format!("bind {} failed: {}", bind_addr, e));
            std::process::exit(1);
        }
    };
    log_line(&root_dir, &format!("wps-ai-kit v{} listening on {}", VERSION, bind_addr));

    for req in server.incoming_requests() {
        let st = Arc::clone(&state);
        thread::spawn(move || handle_request(req, st));
    }
}
