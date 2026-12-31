# wps-ai-kit

轻量、零依赖、纯 Rust 驱动的 **WPS Office 本地 AI 助手 & 离线 OCR 插件**（支持 WPS 文字 / 表格 / 演示三件套）。

无需 Node.js、无需 Python、无需 WPS 会员，双击单文件 `wps-ai-kit.exe` 原生无黑窗运行。

## 核心特性

- **纯 Rust 单文件引擎**：编译产物仅 ~2 MB，内置 `windows_subsystem = "windows"`，运行完全无黑窗、低内存占用。
- **截图直出离线 OCR**：调用 Windows 原生 WinRT OCR（~50 ms/张，不上传任何图片），`Win+Shift+S` / 微信 / Snipaste 截完图点一下直接识别，支持一键 AI 纠错校对。
- **安全预览再写入**：选中文字触发 **中英自动互译 / 润色 / 排版大纲 / 摘要要点 / 自定义指令**，先在右侧工作台预览，再选择 **替换选区 / 插入下方 / 复制**，不盲目覆盖破坏原格式。
- **双后端热切换（无需重启）**：
  - **OpenAI 兼容 API 模式**：支持 DeepSeek、OpenAI、Ollama、LM Studio 等任意兼容接口；
  - **本机离线 llama.cpp 模式**：按需拉起本地 GGUF 模型，支持 **空闲自动卸载释放显存** 与一键释放。
- **本地安全加固**：
  - 仅监听 `127.0.0.1:18080`；
  - 安装时自动生成 192-bit 随机本地 Token（`X-Wps-Token` 校验）；
  - 严格限制 `Origin`，阻断外部网页跨域读取剪贴板或探测本地文件。

## 快速安装

1. 从本仓库 **Releases** 下载最新的 `wps-ai-kit-v*-win64.zip` 并解压到任意目录（例如 `C:\Programs\wps-ai-kit`）。
2. 在解压目录执行安装脚本（默认**不添加**开机自启；如需开机静默自启可加 `-AutoStart`）：

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\install.ps1 -StartNow
```

3. 打开 WPS（文字 / 表格 / 演示），首次加载提示信任 `WpsAiKit` 时点 **确定**，顶部功能区右侧即出现 **「本地工具」** 选项卡。

## 配置模型（`config.json`）

修改安装目录下的 `config.json`（即时热生效，无需重启）：

```json
{
  "port": 18080,
  "provider": "openai",
  "idleUnloadMinutes": 5,
  "openai": {
    "baseUrl": "https://api.deepseek.com/v1",
    "apiKey": "sk-your-api-key",
    "model": "deepseek-chat"
  },
  "local": {
    "llamaPort": 8099,
    "llamaExe": "runtime\\llama\\llama-server.exe",
    "modelPath": "models\\Qwen2.5-3B-Instruct-Q4_K_M.gguf",
    "gpuLayers": 99,
    "ctxSize": 4096,
    "threads": 8
  }
}
```

- **使用在线 / Ollama / LM Studio**：保持 `"provider": "openai"` 并填好 `baseUrl`、`apiKey`、`model`。
- **使用本机离线 llama.cpp**：改为 `"provider": "local"`，将 `llama-server.exe` 与任意 `.gguf` 模型放到对应路径即可。

## 从源码构建

```powershell
cargo build --release
powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\install.ps1 -StartNow
```

## 卸载

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\uninstall.ps1
```

## License

MIT
