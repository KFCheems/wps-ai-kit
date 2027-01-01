#![cfg_attr(not(debug_assertions), windows_subsystem = "windows")]

mod ai;
mod audit;
mod config;
mod doc_index;
mod ocr;
mod office_com;
mod presets;
mod privacy;
mod purify;
mod rag;
mod tls;
mod tray;
mod webview;
mod workspace;

use ai::{llama_health, now_secs, run_agent_turn, run_ai_stream, run_ai_sync, run_vision, stop_llama, test_ai_connection, AgentTurnReq, AiReq, LlamaState};
use audit::{run_deterministic_audit, AuditReq};
use base64::Engine;
use config::{load_config, save_config, AppConfig};
use ocr::{clipboard_image_as_data_url, ocr_clipboard_native, ocr_file_native, ALLOWED_EXTS};
use presets::load_presets;
use rag::{chunk_text, extract_file_text, RefDoc};
use serde_json::{json, Value};
use std::fs::{self, OpenOptions};
use std::io::{Read, Write};
use std::path::{Path, PathBuf};
use std::sync::{Arc, Mutex};
use std::thread;
use std::time::Duration;
use tiny_http::{Header, Method, Request, Response, Server, StatusCode};
use workspace::{cross_check_excel_to_word, index_workspace, retrieve_at_mentions, WorkspaceState};

const VERSION: &str = env!("CARGO_PKG_VERSION");
const MAX_BODY_BYTES: usize = 32 * 1024 * 1024;

struct AppState {
    root_dir: PathBuf,
    token: String,
    https_ready: bool,
    https_port: u16,
    llama: Arc<Mutex<LlamaState>>,
    refs: Mutex<Vec<RefDoc>>,
    ws: Mutex<WorkspaceState>,
    active_index: Mutex<Option<doc_index::DocIndex>>,
}

fn resolve_root_dir() -> PathBuf {
    let exe = std::env::current_exe().unwrap_or_else(|_| PathBuf::from("."));
    let exe_dir = exe.parent().unwrap_or_else(|| Path::new(".")).to_path_buf();
    if exe_dir.join("addin").exists() || exe_dir.join("config.json").exists() {
        return exe_dir;
    }
    if let Some(p1) = exe_dir.parent() {
        if p1.join("addin").exists() {
            return p1.to_path_buf();
        }
        if let Some(p2) = p1.parent() {
            if p2.join("addin").exists() {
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

fn add_cors_headers<R: Read>(resp: &mut Response<R>, origin: &str) {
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
}

fn respond_json(req: Request, origin: &str, status: u16, val: Value) {
    let body = val.to_string();
    let mut resp = Response::from_string(body).with_status_code(StatusCode(status));
    if let Ok(h) = Header::from_bytes("Content-Type", "application/json; charset=utf-8") {
        resp.add_header(h);
    }
    add_cors_headers(&mut resp, origin);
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
        let wps_active = tray::is_wps_running();
        let ref_count = state.refs.lock().unwrap().len();
        respond_json(
            req,
            &origin,
            200,
            json!({
                "ok": true,
                "version": VERSION,
                "engine": "rust-native",
                "ocrEngine": "native-winrt",
                "provider": cfg.provider,
                "llama": llama_ok,
                "wpsRunning": wps_active,
                "httpsReady": state.https_ready,
                "httpsPort": state.https_port,
                "nativeWebview": webview::is_ready(),
                "refCount": ref_count,
                "idleUnloadMinutes": cfg.idle_unload_minutes,
                "pid": std::process::id()
            }),
        );
        return;
    }

    if method == Method::Get && path.starts_with("/addin/") {
        let rel = path.trim_start_matches("/addin/");
        if rel == "js/token.js" {
            let js = format!("window.WPS_AI_TOKEN = '{}';\n", state.token);
            let mut resp = Response::from_string(js).with_status_code(StatusCode(200));
            if let Ok(h) = Header::from_bytes("Content-Type", "application/javascript; charset=utf-8") {
                resp.add_header(h);
            }
            if let Ok(h) = Header::from_bytes("Cache-Control", "no-store") {
                resp.add_header(h);
            }
            add_cors_headers(&mut resp, &origin);
            let _ = req.respond(resp);
            return;
        }
        if rel.contains("..") || rel.contains('\\') || rel.is_empty() {
            respond_json(req, &origin, 400, json!({ "error": "invalid path" }));
            return;
        }
        let target = state.root_dir.join("addin").join(rel);
        match fs::read(&target) {
            Ok(bytes) => {
                let mime = match target.extension().and_then(|e| e.to_str()).unwrap_or("").to_ascii_lowercase().as_str() {
                    "html" | "htm" => "text/html; charset=utf-8",
                    "js" => "application/javascript; charset=utf-8",
                    "css" => "text/css; charset=utf-8",
                    "png" => "image/png",
                    "svg" => "image/svg+xml",
                    "xml" => "application/xml; charset=utf-8",
                    "json" => "application/json; charset=utf-8",
                    _ => "application/octet-stream",
                };
                let mut resp = Response::from_data(bytes).with_status_code(StatusCode(200));
                if let Ok(h) = Header::from_bytes("Content-Type", mime) {
                    resp.add_header(h);
                }
                add_cors_headers(&mut resp, &origin);
                let _ = req.respond(resp);
            }
            Err(_) => respond_json(req, &origin, 404, json!({ "error": "not found" })),
        }
        return;
    }

    let tok = get_header(&req, "x-wps-token");
    if tok != state.token {
        respond_json(req, &origin, 401, json!({ "error": "unauthorized" }));
        return;
    }

    match (method, path.as_str()) {
        (Method::Get, "/config") => {
            let cfg = load_config(&state.root_dir);
            respond_json(req, &origin, 200, json!(cfg));
        }
        (Method::Post, "/config") => {
            let body = match read_json_body(&mut req) {
                Ok(v) => v,
                Err(e) => {
                    respond_json(req, &origin, 400, json!({ "error": e }));
                    return;
                }
            };
            let new_cfg: AppConfig = match serde_json::from_value(body) {
                Ok(c) => c,
                Err(e) => {
                    respond_json(req, &origin, 400, json!({ "error": format!("配置格式错误: {}", e) }));
                    return;
                }
            };
            match save_config(&state.root_dir, &new_cfg) {
                Ok(()) => {
                    log_line(&state.root_dir, &format!("config updated provider={}", new_cfg.provider));
                    respond_json(req, &origin, 200, json!({ "ok": true, "config": new_cfg }));
                }
                Err(e) => respond_json(req, &origin, 500, json!({ "error": e })),
            }
        }
        (Method::Post, "/test-ai") => match test_ai_connection(&state.root_dir, &state.llama) {
            Ok(v) => respond_json(req, &origin, 200, v),
            Err(e) => respond_json(req, &origin, 500, json!({ "error": e })),
        },
        (Method::Get, "/presets") => {
            let list = load_presets(&state.root_dir);
            respond_json(req, &origin, 200, json!({ "presets": list }));
        }
        (Method::Get, "/refs") => {
            let docs = state.refs.lock().unwrap().clone();
            respond_json(req, &origin, 200, json!({ "refs": docs }));
        }
        (Method::Post, "/refs/add") => {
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
            let p = Path::new(&p_str);
            if !p.is_file() {
                respond_json(req, &origin, 404, json!({ "error": "找不到参考文件" }));
                return;
            }
            match extract_file_text(p) {
                Ok(txt) => {
                    let name = p.file_name().and_then(|n| n.to_str()).unwrap_or("doc").to_string();
                    let chars = txt.chars().count();
                    let chunks = chunk_text(&txt, 700);
                    let id = format!("ref_{}", now_secs());
                    let doc = RefDoc { id, name, chars, chunks };
                    let mut g = state.refs.lock().unwrap();
                    g.retain(|d| d.name != doc.name);
                    g.push(doc.clone());
                    respond_json(req, &origin, 200, json!({ "ok": true, "doc": doc, "refs": *g }));
                }
                Err(e) => respond_json(req, &origin, 400, json!({ "error": e })),
            }
        }
        (Method::Post, "/refs/clear") => {
            state.refs.lock().unwrap().clear();
            respond_json(req, &origin, 200, json!({ "ok": true, "refs": [] }));
        }
        (Method::Post, "/unload") => {
            let cfg = load_config(&state.root_dir);
            stop_llama(&state.llama, cfg.local.llama_port);
            respond_json(req, &origin, 200, json!({ "ok": true, "llama": false }));
        }
        (Method::Get, "/purify/status") => {
            respond_json(req, &origin, 200, purify::get_purify_status());
        }
        (Method::Post, "/purify/apply") => {
            let body = read_json_body(&mut req).unwrap_or_else(|_| json!({}));
            let block_outbound = body["blockOutbound"].as_bool().unwrap_or(true);
            match purify::apply_purify(block_outbound) {
                Ok(v) => {
                    log_line(&state.root_dir, &format!("purify applied blockOutbound={}", block_outbound));
                    respond_json(req, &origin, 200, v);
                }
                Err(e) => respond_json(req, &origin, 500, json!({ "error": e })),
            }
        }
        (Method::Post, "/purify/restore") => match purify::restore_purify() {
            Ok(v) => {
                log_line(&state.root_dir, "purify restored");
                respond_json(req, &origin, 200, v);
            }
            Err(e) => respond_json(req, &origin, 500, json!({ "error": e })),
        },
        (Method::Post, "/shutdown") => {
            let cfg = load_config(&state.root_dir);
            stop_llama(&state.llama, cfg.local.llama_port);
            tray::remove_tray_icon();
            respond_json(req, &origin, 200, json!({ "ok": true }));
            std::process::exit(0);
        }
        (Method::Post, "/ocrclip") => match ocr_clipboard_native() {
            Ok(v) => {
                log_line(&state.root_dir, "native ocrclip ok");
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
            let p = Path::new(&p_str);
            let ext = p.extension().and_then(|e| e.to_str()).unwrap_or("").to_ascii_lowercase();
            if !ALLOWED_EXTS.contains(&ext.as_str()) {
                respond_json(req, &origin, 400, json!({ "error": "仅支持常见图片格式" }));
                return;
            }
            if !p.is_file() {
                respond_json(req, &origin, 404, json!({ "error": "找不到图片文件" }));
                return;
            }
            match ocr_file_native(p, "file") {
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
            let ext = Path::new(name).extension().and_then(|e| e.to_str()).unwrap_or("png").to_ascii_lowercase();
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
            let res = ocr_file_native(&tmp, "upload");
            let _ = fs::remove_file(&tmp);
            match res {
                Ok(v) => respond_json(req, &origin, 200, v),
                Err(e) => respond_json(req, &origin, 500, json!({ "error": e })),
            }
        }
        (Method::Post, "/vision") => {
            let body = match read_json_body(&mut req) {
                Ok(v) => v,
                Err(e) => {
                    respond_json(req, &origin, 400, json!({ "error": e }));
                    return;
                }
            };
            let mode = body["mode"].as_str().unwrap_or("table");
            let prompt = body["prompt"].as_str().unwrap_or("");
            let data_url = if let Some(d) = body["dataUrl"].as_str() {
                d.to_string()
            } else {
                match clipboard_image_as_data_url() {
                    Ok((u, _)) => u,
                    Err(e) => {
                        respond_json(req, &origin, 400, json!({ "error": e }));
                        return;
                    }
                }
            };
            match run_vision(&state.root_dir, &state.llama, &data_url, mode, prompt) {
                Ok(v) => respond_json(req, &origin, 200, v),
                Err(e) => respond_json(req, &origin, 500, json!({ "error": e })),
            }
        }
        (Method::Post, "/audit") => {
            let body = match read_json_body(&mut req) {
                Ok(v) => v,
                Err(e) => {
                    respond_json(req, &origin, 400, json!({ "error": e }));
                    return;
                }
            };
            let audit_req: AuditReq = match serde_json::from_value(body) {
                Ok(r) => r,
                Err(e) => {
                    respond_json(req, &origin, 400, json!({ "error": format!("体检参数错误: {}", e) }));
                    return;
                }
            };
            respond_json(req, &origin, 200, run_deterministic_audit(&audit_req));
        }
        (Method::Post, "/workspace/open") => {
            let body = match read_json_body(&mut req) {
                Ok(v) => v,
                Err(e) => {
                    respond_json(req, &origin, 400, json!({ "error": e }));
                    return;
                }
            };
            let p_str = body["path"].as_str().unwrap_or("").trim().trim_matches('"').trim_matches('\'');
            match index_workspace(Path::new(p_str)) {
                Ok(ws_new) => {
                    let count = ws_new.summaries.len();
                    let summaries = ws_new.summaries.clone();
                    let root_str = ws_new.root.as_ref().map(|p| p.to_string_lossy().to_string()).unwrap_or_default();
                    *state.ws.lock().unwrap() = ws_new;
                    log_line(&state.root_dir, &format!("workspace indexed {} files from {}", count, root_str));
                    respond_json(req, &origin, 200, json!({ "ok": true, "root": root_str, "files": summaries }));
                }
                Err(e) => respond_json(req, &origin, 400, json!({ "error": e })),
            }
        }
        (Method::Get, "/workspace/files") => {
            let g = state.ws.lock().unwrap();
            let root_str = g.root.as_ref().map(|p| p.to_string_lossy().to_string()).unwrap_or_default();
            respond_json(req, &origin, 200, json!({ "ok": true, "root": root_str, "files": g.summaries }));
        }
        (Method::Post, "/workspace/sync-check") => {
            let body = read_json_body(&mut req).unwrap_or_else(|_| json!({}));
            let word_text = body["text"].as_str().unwrap_or("");
            let g = state.ws.lock().unwrap();
            respond_json(req, &origin, 200, cross_check_excel_to_word(&g, word_text));
        }
        (Method::Post, "/agent/turn") => {
            let body = match read_json_body(&mut req) {
                Ok(v) => v,
                Err(e) => {
                    respond_json(req, &origin, 400, json!({ "error": e }));
                    return;
                }
            };
            let agent_req: AgentTurnReq = match serde_json::from_value(body) {
                Ok(r) => r,
                Err(e) => {
                    respond_json(req, &origin, 400, json!({ "error": format!("Agent 参数错误: {}", e) }));
                    return;
                }
            };
            match run_agent_turn(&state.root_dir, &state.llama, &agent_req) {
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
            let mut refs_snap = state.refs.lock().unwrap().clone();
            let mut at_ctx = {
                let ws_g = state.ws.lock().unwrap();
                refs_snap.extend(ws_g.docs.clone());
                retrieve_at_mentions(&ws_g, &format!("{} {}", ai_req.prompt, ai_req.text), 2400)
            };
            // Grounded 2-stage DocIndex injection for whole-document Q&A (saves ~90-96% tokens)
            let mut idx_meta: Option<(f64, usize)> = None;
            if ai_req.task != "rewrite" && ai_req.text.trim().is_empty() && !ai_req.prompt.trim().is_empty() {
                let mut guard = state.active_index.lock().unwrap();
                if guard.is_none() {
                    if let Ok(built) = office_com::office_build_active_index() {
                        *guard = Some(built);
                    }
                }
                if let Some(idx) = guard.as_ref() {
                    let grounded = idx.build_grounded_context(&ai_req.prompt, 3200);
                    if let Some(ctx_str) = grounded["context"].as_str() {
                        if !at_ctx.is_empty() {
                            at_ctx.push_str("\n\n");
                        }
                        at_ctx.push_str(ctx_str);
                        at_ctx.push_str("\n请严格基于以上带方括号坐标（如 [P229]、[T6]）的证据作答，并在每条结论末尾保留对应坐标标签，方便用户一键跳转核验。");
                        idx_meta = Some((
                            grounded["tokenSavedPct"].as_f64().unwrap_or(0.0),
                            grounded["hitCount"].as_u64().unwrap_or(0) as usize,
                        ));
                    }
                }
            }
            match run_ai_sync(&state.root_dir, &state.llama, &refs_snap, &at_ctx, &ai_req) {
                Ok(mut v) => {
                    if let Some((saved, hits)) = idx_meta {
                        v["indexUsed"] = json!(true);
                        v["tokenSavedPct"] = json!(saved);
                        v["hitCount"] = json!(hits);
                    }
                    respond_json(req, &origin, 200, v);
                }
                Err(e) => respond_json(req, &origin, 500, json!({ "error": e })),
            }
        }
        (Method::Post, "/ai/stream") => {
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
            let mut refs_snap = state.refs.lock().unwrap().clone();
            let at_ctx = {
                let ws_g = state.ws.lock().unwrap();
                refs_snap.extend(ws_g.docs.clone());
                retrieve_at_mentions(&ws_g, &format!("{} {}", ai_req.prompt, ai_req.text), 2400)
            };
            let reader = run_ai_stream(
                state.root_dir.clone(),
                Arc::clone(&state.llama),
                refs_snap,
                at_ctx,
                ai_req,
            );
            let mut resp = Response::new(StatusCode(200), vec![], reader, None, None);
            if let Ok(h) = Header::from_bytes("Content-Type", "text/event-stream; charset=utf-8") {
                resp.add_header(h);
            }
            if let Ok(h) = Header::from_bytes("Cache-Control", "no-cache") {
                resp.add_header(h);
            }
            add_cors_headers(&mut resp, &origin);
            let _ = req.respond(resp);
        }
        (Method::Get, "/office/status") => {
            respond_json(req, &origin, 200, office_com::office_status());
        }
        (Method::Post, "/office/replace") => {
            let body = match read_json_body(&mut req) {
                Ok(v) => v,
                Err(e) => {
                    respond_json(req, &origin, 400, json!({ "error": e }));
                    return;
                }
            };
            let text = body["text"].as_str().unwrap_or("");
            let track = body["trackChanges"].as_bool().unwrap_or(true);
            match office_com::office_replace(text, track) {
                Ok(v) => respond_json(req, &origin, 200, v),
                Err(e) => respond_json(req, &origin, 500, json!({ "error": e })),
            }
        }
        (Method::Post, "/office/comments") => {
            let body = match read_json_body(&mut req) {
                Ok(v) => v,
                Err(e) => {
                    respond_json(req, &origin, 400, json!({ "error": e }));
                    return;
                }
            };
            let empty = Vec::new();
            let items = body["comments"].as_array().unwrap_or(&empty);
            match office_com::office_add_comments(items) {
                Ok(v) => respond_json(req, &origin, 200, v),
                Err(e) => respond_json(req, &origin, 500, json!({ "error": e })),
            }
        }
        (Method::Post, "/office/audit") => match office_com::office_audit_active_word() {
            Ok(v) => respond_json(req, &origin, 200, v),
            Err(e) => respond_json(req, &origin, 500, json!({ "error": e })),
        },
        (Method::Post, "/office/table") => {
            let body = match read_json_body(&mut req) {
                Ok(v) => v,
                Err(e) => {
                    respond_json(req, &origin, 400, json!({ "error": e }));
                    return;
                }
            };
            let idx = body["tableIndex"].as_i64().unwrap_or(1) as i32;
            match office_com::office_read_table(idx) {
                Ok(v) => respond_json(req, &origin, 200, v),
                Err(e) => respond_json(req, &origin, 500, json!({ "error": e })),
            }
        }
        (Method::Post, "/office/paragraphs") => {
            let body = read_json_body(&mut req).unwrap_or_else(|_| json!({}));
            let start = body["start"].as_i64().unwrap_or(1) as i32;
            let limit = body["limit"].as_i64().unwrap_or(40) as i32;
            let keyword = body["keyword"].as_str().unwrap_or("");
            match office_com::office_read_paragraphs(start, limit, keyword) {
                Ok(v) => respond_json(req, &origin, 200, v),
                Err(e) => respond_json(req, &origin, 500, json!({ "error": e })),
            }
        }
        (Method::Post, "/office/insert-table") => {
            let body = match read_json_body(&mut req) {
                Ok(v) => v,
                Err(e) => {
                    respond_json(req, &origin, 400, json!({ "error": e }));
                    return;
                }
            };
            let rows: Vec<Vec<String>> = body["rows"]
                .as_array()
                .map(|arr| {
                    arr.iter()
                        .map(|r| {
                            r.as_array()
                                .map(|cells| {
                                    cells
                                        .iter()
                                        .map(|c| c.as_str().unwrap_or("").to_string())
                                        .collect()
                                })
                                .unwrap_or_default()
                        })
                        .collect()
                })
                .unwrap_or_default();
            match office_com::office_insert_table(&rows) {
                Ok(v) => respond_json(req, &origin, 200, v),
                Err(e) => respond_json(req, &origin, 500, json!({ "error": e })),
            }
        }
        (Method::Post, "/office/excel/read") => match office_com::office_excel_read_selection() {
            Ok(v) => respond_json(req, &origin, 200, v),
            Err(e) => respond_json(req, &origin, 500, json!({ "error": e })),
        },
        (Method::Post, "/office/excel/formula") => {
            let body = match read_json_body(&mut req) {
                Ok(v) => v,
                Err(e) => {
                    respond_json(req, &origin, 400, json!({ "error": e }));
                    return;
                }
            };
            let cell = body["cell"].as_str().unwrap_or("");
            let formula = body["formula"].as_str().unwrap_or("");
            match office_com::office_excel_set_formula(cell, formula) {
                Ok(v) => respond_json(req, &origin, 200, v),
                Err(e) => respond_json(req, &origin, 500, json!({ "error": e })),
            }
        }
        (Method::Get, "/office/ppt/slide") => match office_com::office_ppt_read_slide() {
            Ok(v) => respond_json(req, &origin, 200, v),
            Err(e) => respond_json(req, &origin, 500, json!({ "error": e })),
        },
        (Method::Post, "/office/ppt/notes") => {
            let body = match read_json_body(&mut req) {
                Ok(v) => v,
                Err(e) => {
                    respond_json(req, &origin, 400, json!({ "error": e }));
                    return;
                }
            };
            let notes = body["notes"].as_str().unwrap_or("");
            match office_com::office_ppt_set_notes(notes) {
                Ok(v) => respond_json(req, &origin, 200, v),
                Err(e) => respond_json(req, &origin, 500, json!({ "error": e })),
            }
        }
        (Method::Post, "/office/compare-ref") => {
            let body = read_json_body(&mut req).unwrap_or_else(|_| json!({}));
            let ref_path = body["refPath"].as_str().unwrap_or("").trim().trim_matches('"');
            let mut ref_text = body["refText"].as_str().unwrap_or("").trim().to_string();
            let mut ref_name = body["refName"].as_str().unwrap_or("参考范本").to_string();
            if ref_text.is_empty() && !ref_path.is_empty() {
                let p = Path::new(ref_path);
                if p.is_file() {
                    ref_name = p
                        .file_name()
                        .and_then(|n| n.to_str())
                        .unwrap_or("参考范本")
                        .to_string();
                    match extract_file_text(p) {
                        Ok(t) => ref_text = t,
                        Err(e) => {
                            respond_json(req, &origin, 400, json!({ "error": format!("读取范本失败: {}", e) }));
                            return;
                        }
                    }
                } else {
                    respond_json(req, &origin, 404, json!({ "error": "找不到指定参考范本文件" }));
                    return;
                }
            }
            if ref_text.is_empty() {
                let docs = state.refs.lock().unwrap();
                if let Some(d) = docs.last() {
                    ref_name = d.name.clone();
                    ref_text = d.chunks.join("\n");
                }
            }
            if ref_text.is_empty() {
                respond_json(req, &origin, 400, json!({ "error": "请先提供参考范本路径或粘贴范本内容" }));
                return;
            }
            let (doc_name, doc_clip) = if let Ok(idx) = office_com::office_build_active_index() {
                let dname = idx.doc_name.clone();
                let grounded = idx.build_grounded_context(&ref_text.chars().take(600).collect::<String>(), 5500);
                let ctx_str = grounded["context"].as_str().unwrap_or("").to_string();
                *state.active_index.lock().unwrap() = Some(idx);
                (dname, ctx_str)
            } else {
                let doc_res = match office_com::office_read_paragraphs(1, 200, "") {
                    Ok(v) => v,
                    Err(e) => {
                        respond_json(req, &origin, 500, json!({ "error": e }));
                        return;
                    }
                };
                let dname = doc_res["docName"].as_str().unwrap_or("当前文档").to_string();
                let doc_text: String = doc_res["paragraphs"]
                    .as_array()
                    .map(|arr| {
                        arr.iter()
                            .filter_map(|p| p["text"].as_str())
                            .collect::<Vec<_>>()
                            .join("\n")
                    })
                    .unwrap_or_default();
                (dname, doc_text.chars().take(6500).collect())
            };
            let ref_clip: String = ref_text.chars().take(6500).collect();
            let ai_req = AiReq {
                task: "custom".into(),
                prompt: format!(
                    "你是资深合同法务与标书审校专家。请将【当前文档】与【参考范本/标准要求】逐条比对，找出关键差异、缺失条款、金额/期限偏差或对我方不利的改动。严格仅输出 JSON 数组，每项包含 quote(当前文档原文精确片段10-30字)、severity(error或warn)、category(diff)、message(差异说明)、suggestion(修改建议)。不要输出任何 Markdown 围栏或多余文字。\n\n【参考范本：{}】\n{}",
                    ref_name, ref_clip
                ),
                text: doc_clip,
                lang: "zh-CN".into(),
                doc_outline: doc_name.clone(),
                use_refs: false,
                messages: Vec::new(),
            };
            match run_ai_sync(&state.root_dir, &state.llama, &[], "", &ai_req) {
                Ok(v) => {
                    let raw = v["text"].as_str().unwrap_or("[]").trim();
                    let cleaned = raw
                        .trim_start_matches("```json")
                        .trim_start_matches("```")
                        .trim_end_matches("```")
                        .trim();
                    let issues: Value = serde_json::from_str(cleaned).unwrap_or_else(|_| {
                        json!([{
                            "quote": "",
                            "severity": "warn",
                            "category": "diff",
                            "message": raw,
                            "suggestion": "请核对上述比对结论"
                        }])
                    });
                    respond_json(
                        req,
                        &origin,
                        200,
                        json!({
                            "ok": true,
                            "docName": doc_name,
                            "refName": ref_name,
                            "issues": issues
                        }),
                    );
                }
                Err(e) => respond_json(req, &origin, 500, json!({ "error": e })),
            }
        }
        (Method::Post, "/office/index/build") => {
            let body = read_json_body(&mut req).unwrap_or_else(|_| json!({}));
            let path_str = body["path"].as_str().unwrap_or("").trim();
            let built = if !path_str.is_empty() {
                doc_index::DocIndex::from_docx_path(Path::new(path_str))
            } else {
                office_com::office_build_active_index()
            };
            match built {
                Ok(idx) => {
                    let summary = idx.summary_json();
                    let skeleton = idx.build_skeleton(1200);
                    *state.active_index.lock().unwrap() = Some(idx);
                    respond_json(req, &origin, 200, json!({ "ok": true, "summary": summary, "skeleton": skeleton }));
                }
                Err(e) => respond_json(req, &origin, 500, json!({ "error": e })),
            }
        }
        (Method::Post, "/office/index/search") => {
            let body = read_json_body(&mut req).unwrap_or_else(|_| json!({}));
            let query = body["query"].as_str().unwrap_or("");
            let top_k = body["topK"].as_u64().unwrap_or(8) as usize;
            let mut guard = state.active_index.lock().unwrap();
            if guard.is_none() {
                if let Ok(idx) = office_com::office_build_active_index() {
                    *guard = Some(idx);
                }
            }
            match guard.as_ref() {
                Some(idx) => {
                    let hits = idx.search(query, top_k);
                    respond_json(req, &origin, 200, json!({ "ok": true, "docName": idx.doc_name, "hits": hits }));
                }
                None => respond_json(req, &origin, 400, json!({ "error": "尚未建立文档索引，请先调用 /office/index/build" })),
            }
        }
        (Method::Post, "/office/index/context") => {
            let body = read_json_body(&mut req).unwrap_or_else(|_| json!({}));
            let query = body["query"].as_str().unwrap_or("");
            let max_chars = body["maxChars"].as_u64().unwrap_or(2800) as usize;
            let mut guard = state.active_index.lock().unwrap();
            if guard.is_none() {
                if let Ok(idx) = office_com::office_build_active_index() {
                    *guard = Some(idx);
                }
            }
            match guard.as_ref() {
                Some(idx) => {
                    let ctx = idx.build_grounded_context(query, max_chars);
                    respond_json(req, &origin, 200, json!({ "ok": true, "data": ctx }));
                }
                None => respond_json(req, &origin, 400, json!({ "error": "尚未建立文档索引，请先调用 /office/index/build" })),
            }
        }
        (Method::Post, "/office/jump") => {
            let body = read_json_body(&mut req).unwrap_or_else(|_| json!({}));
            let para_idx = body["paragraphIndex"].as_i64().unwrap_or(0) as i32;
            let table_idx = body["tableIndex"].as_i64().unwrap_or(0) as i32;
            let quote = body["quote"].as_str().unwrap_or("");
            match office_com::office_jump(para_idx, quote, table_idx) {
                Ok(v) => respond_json(req, &origin, 200, v),
                Err(e) => respond_json(req, &origin, 500, json!({ "error": e })),
            }
        }
        (Method::Post, "/office/fix") => {
            let body = read_json_body(&mut req).unwrap_or_else(|_| json!({}));
            let para_idx = body["paragraphIndex"].as_i64().unwrap_or(0) as i32;
            let quote = body["quote"].as_str().or_else(|| body["find"].as_str()).unwrap_or("");
            let replacement = body["replacement"].as_str().or_else(|| body["replace"].as_str()).unwrap_or("");
            let track = body["trackChanges"].as_bool().unwrap_or(true);
            let expected_hash = body["expectedHash"].as_u64();
            if para_idx > 0 && expected_hash.is_some() {
                let guard = state.active_index.lock().unwrap();
                if let Some(idx) = guard.as_ref() {
                    if let Err(e) = idx.verify_anchor(para_idx as usize, expected_hash, quote) {
                        respond_json(req, &origin, 409, json!({ "error": e }));
                        return;
                    }
                }
            }
            match office_com::office_inline_fix(para_idx, quote, replacement, track) {
                Ok(v) => {
                    if para_idx > 0 {
                        let mut guard = state.active_index.lock().unwrap();
                        if let Some(idx) = guard.as_mut() {
                            if let Some(old) = idx.paragraphs.iter().find(|p| p.paragraph_index == para_idx as usize).map(|p| p.text.clone()) {
                                let updated = old.replacen(quote, replacement, 1);
                                let _ = idx.update_paragraph(para_idx as usize, &updated);
                            }
                        }
                    }
                    respond_json(req, &origin, 200, v);
                }
                Err(e) => respond_json(req, &origin, 500, json!({ "error": e })),
            }
        }
        (Method::Post, "/office/batch-fix") => {
            let body = read_json_body(&mut req).unwrap_or_else(|_| json!({}));
            let track = body["trackChanges"].as_bool().unwrap_or(true);
            let items: Vec<Value> = body["items"]
                .as_array()
                .or_else(|| body["fixes"].as_array())
                .cloned()
                .unwrap_or_default();
            match office_com::office_batch_fix(&items, track) {
                Ok(v) => respond_json(req, &origin, 200, v),
                Err(e) => respond_json(req, &origin, 500, json!({ "error": e })),
            }
        }
        (Method::Post, "/office/undo") => {
            let body = read_json_body(&mut req).unwrap_or_else(|_| json!({}));
            let steps = body["steps"].as_i64().or_else(|| body["times"].as_i64()).unwrap_or(1) as i32;
            match office_com::office_undo(steps) {
                Ok(v) => respond_json(req, &origin, 200, v),
                Err(e) => respond_json(req, &origin, 500, json!({ "error": e })),
            }
        }
        (Method::Post, "/office/drag") => {
            let ok = webview::start_drag();
            respond_json(req, &origin, 200, json!({ "ok": ok }));
        }
        (Method::Post, "/office/open-ui") => {
            let c = load_config(&state.root_dir);
            tray::open_companion_ui(c.port);
            respond_json(
                req,
                &origin,
                200,
                json!({ "ok": true, "pinned": tray::is_companion_pinned(), "mode": tray::get_pin_mode_str() }),
            );
        }
        (Method::Post, "/office/hide") => {
            let hidden = tray::hide_companion_ui();
            respond_json(req, &origin, 200, json!({ "ok": true, "hidden": hidden }));
        }
        (Method::Post, "/office/pick-file") => match tray::pick_reference_file() {
            Ok(p) => respond_json(req, &origin, 200, json!({ "ok": true, "path": p })),
            Err(e) => respond_json(req, &origin, 200, json!({ "ok": false, "path": "", "error": e })),
        },
        (Method::Post, "/office/dock") => {
            let docked = tray::dock_companion_to_office();
            respond_json(req, &origin, 200, json!({ "ok": true, "docked": docked }));
        }
        (Method::Get, "/office/pin") => {
            respond_json(
                req,
                &origin,
                200,
                json!({ "ok": true, "pinned": tray::is_companion_pinned(), "mode": tray::get_pin_mode_str() }),
            );
        }
        (Method::Post, "/office/pin") => {
            let body = read_json_body(&mut req).unwrap_or_else(|_| json!({}));
            let mode = if let Some(m) = body["mode"].as_str() {
                m.to_string()
            } else if let Some(b) = body["pinned"].as_bool() {
                if b { "always".to_string() } else { "off".to_string() }
            } else {
                match tray::get_pin_mode_str() {
                    "smart" => "always".to_string(),
                    "always" => "off".to_string(),
                    _ => "smart".to_string(),
                }
            };
            let found = tray::set_pin_mode(&mode);
            respond_json(
                req,
                &origin,
                200,
                json!({ "ok": true, "pinned": tray::is_companion_pinned(), "mode": tray::get_pin_mode_str(), "found": found }),
            );
        }
        (Method::Get, "/autostart") => {
            respond_json(req, &origin, 200, json!({ "ok": true, "enabled": tray::is_autostart_enabled() }));
        }
        (Method::Post, "/autostart") => {
            let body = read_json_body(&mut req).unwrap_or_else(|_| json!({}));
            let target = body["enabled"]
                .as_bool()
                .unwrap_or_else(|| !tray::is_autostart_enabled());
            match tray::set_autostart(target) {
                Ok(en) => respond_json(req, &origin, 200, json!({ "ok": true, "enabled": en })),
                Err(e) => respond_json(req, &origin, 500, json!({ "error": e })),
            }
        }
        _ => respond_json(req, &origin, 404, json!({ "error": "unknown endpoint" })),
    }
}

fn main() {
    let follow_flag = std::env::args().any(|a| a == "--follow-wps");
    let root_dir = resolve_root_dir();
    let cfg = load_config(&root_dir);

    // Bind port first as an atomic single-instance lock (instant silent exit if already running)
    let bind_addr = format!("127.0.0.1:{}", cfg.port);
    let server = match Server::http(&bind_addr) {
        Ok(s) => s,
        Err(_) => {
            // Another instance is already serving on this port; exit cleanly
            std::process::exit(0);
        }
    };

    let token = load_or_create_token(&root_dir);
    let https_port: u16 = 18443;
    let https_ready = match tls::spawn_https_proxy(&root_dir, cfg.port, https_port) {
        Ok(()) => {
            log_line(&root_dir, &format!("HTTPS Office gateway listening on 127.0.0.1:{}", https_port));
            true
        }
        Err(e) => {
            log_line(&root_dir, &format!("HTTPS Office gateway inactive: {}", e));
            false
        }
    };
    let state = Arc::new(AppState {
        root_dir: root_dir.clone(),
        token,
        https_ready,
        https_port,
        llama: Arc::new(Mutex::new(LlamaState::default())),
        refs: Mutex::new(Vec::new()),
        ws: Mutex::new(WorkspaceState::default()),
        active_index: Mutex::new(None),
    });

    // Spawn pure-Rust native frameless WebView2 sidebar (pre-warmed hidden for <1ms Alt+K)
    webview::spawn_native_companion(cfg.port, root_dir.clone());

    // Native Win32 system tray icon + right-click menu + Alt+K companion hotkey
    {
        let st_u = Arc::clone(&state);
        let st_e = Arc::clone(&state);
        let ui_port = cfg.port;
        tray::spawn_tray(
            Arc::new(move || {
                tray::toggle_companion_ui(ui_port);
            }),
            Arc::new(move || {
                let c = load_config(&st_u.root_dir);
                stop_llama(&st_u.llama, c.local.llama_port);
            }),
            Arc::new(move || {
                let c = load_config(&st_e.root_dir);
                stop_llama(&st_e.llama, c.local.llama_port);
                webview::quit();
                tray::remove_tray_icon();
                std::process::exit(0);
            }),
        );
    }

    // Background lifecycle watcher: follow-WPS auto-exit + idle VRAM unload + Pure Mode guard
    let wd_state = Arc::clone(&state);
    thread::spawn(move || {
        let mut seen_wps = tray::is_wps_running();
        let mut wps_absent_ticks: u32 = 0;
        let mut startup_ticks: u32 = 0;
        let mut pure_ticks: u32 = 0;
        loop {
            thread::sleep(Duration::from_secs(2));
            startup_ticks = startup_ticks.saturating_add(1);
            pure_ticks = pure_ticks.saturating_add(1);
            let cfg_now = load_config(&wd_state.root_dir);

            if cfg_now.pure_mode && pure_ticks >= 7 {
                pure_ticks = 0;
                let _ = purify::kill_wps_bloat_processes();
            }

            let wps_up = tray::is_wps_running();
            if wps_up {
                seen_wps = true;
                wps_absent_ticks = 0;
            } else {
                wps_absent_ticks = wps_absent_ticks.saturating_add(1);
            }

            let should_follow = follow_flag || cfg_now.auto_exit_with_wps;
            if should_follow && ((seen_wps && wps_absent_ticks >= 3) || (follow_flag && !seen_wps && startup_ticks >= 8)) {
                stop_llama(&wd_state.llama, cfg_now.local.llama_port);
                tray::remove_tray_icon();
                log_line(&wd_state.root_dir, "auto-exited cleanly with WPS");
                std::process::exit(0);
            }

            let idle_secs = cfg_now.idle_unload_minutes.max(1) * 60;
            let last_used = wd_state.llama.lock().unwrap().last_used;
            if last_used > 0 && now_secs().saturating_sub(last_used) >= idle_secs {
                stop_llama(&wd_state.llama, cfg_now.local.llama_port);
                log_line(&wd_state.root_dir, "auto-unloaded llama (idle)");
            }
        }
    });

    log_line(&root_dir, &format!("wps-ai-kit v{} listening on {} (follow={})", VERSION, bind_addr, follow_flag));

    for req in server.incoming_requests() {
        let st = Arc::clone(&state);
        thread::spawn(move || handle_request(req, st));
    }
}
