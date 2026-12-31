use serde::{Deserialize, Serialize};
use std::fs;
use std::path::{Path, PathBuf};

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct OpenAiCfg {
    #[serde(default)]
    pub base_url: String,
    #[serde(default)]
    pub api_key: String,
    #[serde(default)]
    pub model: String,
    #[serde(default)]
    pub vision_model: String,
}

impl Default for OpenAiCfg {
    fn default() -> Self {
        Self {
            base_url: String::new(),
            api_key: String::new(),
            model: String::new(),
            vision_model: String::new(),
        }
    }
}

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct LocalCfg {
    #[serde(default = "default_llama_port")]
    pub llama_port: u16,
    #[serde(default = "default_llama_exe")]
    pub llama_exe: String,
    #[serde(default = "default_model_path")]
    pub model_path: String,
    #[serde(default = "default_gpu_layers")]
    pub gpu_layers: i32,
    #[serde(default = "default_ctx_size")]
    pub ctx_size: u32,
    #[serde(default = "default_threads")]
    pub threads: u32,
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

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct AppConfig {
    #[serde(default = "default_port")]
    pub port: u16,
    #[serde(default = "default_provider")]
    pub provider: String,
    #[serde(default = "default_idle_min")]
    pub idle_unload_minutes: u64,
    #[serde(default = "default_auto_unload_on_wps_exit")]
    pub auto_unload_on_wps_exit: bool,
    #[serde(default = "default_auto_exit_with_wps")]
    pub auto_exit_with_wps: bool,
    #[serde(default = "default_pure_mode")]
    pub pure_mode: bool,
    #[serde(default = "default_privacy_mask")]
    pub privacy_mask: bool,
    #[serde(default)]
    pub privacy_terms: Vec<String>,
    #[serde(default)]
    pub openai: OpenAiCfg,
    #[serde(default)]
    pub local: LocalCfg,
}

fn default_port() -> u16 { 18080 }
fn default_provider() -> String { "local".into() }
fn default_idle_min() -> u64 { 5 }
fn default_auto_unload_on_wps_exit() -> bool { true }
fn default_auto_exit_with_wps() -> bool { true }
fn default_pure_mode() -> bool { true }
fn default_privacy_mask() -> bool { true }

impl Default for AppConfig {
    fn default() -> Self {
        Self {
            port: default_port(),
            provider: default_provider(),
            idle_unload_minutes: default_idle_min(),
            auto_unload_on_wps_exit: default_auto_unload_on_wps_exit(),
            auto_exit_with_wps: default_auto_exit_with_wps(),
            pure_mode: default_pure_mode(),
            privacy_mask: default_privacy_mask(),
            privacy_terms: Vec::new(),
            openai: OpenAiCfg::default(),
            local: LocalCfg::default(),
        }
    }
}

pub fn load_config(root: &Path) -> AppConfig {
    let cfg_path = root.join("config.json");
    if let Ok(raw) = fs::read_to_string(&cfg_path) {
        if let Ok(cfg) = serde_json::from_str::<AppConfig>(&raw) {
            return cfg;
        }
    }
    AppConfig::default()
}

pub fn save_config(root: &Path, cfg: &AppConfig) -> Result<(), String> {
    let cfg_path = root.join("config.json");
    let text = serde_json::to_string_pretty(cfg).map_err(|e| format!("序列化失败: {}", e))?;
    fs::write(&cfg_path, format!("{}\n", text)).map_err(|e| format!("写入 config.json 失败: {}", e))
}

pub fn resolve_path(root: &Path, p: &str) -> PathBuf {
    let pb = PathBuf::from(p);
    if pb.is_absolute() { pb } else { root.join(pb) }
}
