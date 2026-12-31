# WPS AI Kit v3.0 — Cursor for Office

纯 Rust 单文件（~1.75 MB）本地引擎 + WPS 三端原生 JS 加载项（文字 `wps` / 表格 `et` / 演示 `wpp`）。**零常驻（跟随 WPS 自动启停）、零复制粘贴（原地浮窗 + 实时选区）、零幻觉（Rust 确定性数学校验体检）**。

## v3.0 五大终极支柱

1. **光标原地浮窗（Inline Command Palette）+ 选中即处理**
   - 正文右键「原地浮窗改写」或点击功能区「原地浮窗」，弹出极简命令条：输入指令或 `@文件名` → Enter 流式生成红绿 Diff → **Tab 修订接受 / Esc 取消**，彻底释放侧边栏屏幕空间。
2. **样式 DNA 继承（Style-Preserving Writeback）**
   - 写回正文前自动采集原选区字体、字号、加粗、颜色，写回后原样恢复，改写绝不破坏公文/标书排版；表格单元格自动清洗 `\u0007` 控制符。
3. **Rust 0ms 确定性文档/表格数学校验引擎（`POST /audit`）**
   - **总述 vs 明细交叉验算**：自动抓出如“共计部署 367 台，包含 55+8+242+14+40 = 359 台（差额 -8 台）”的隐蔽算术错误。
   - **Word 表格合计行验算 & 序号断层 & 占位符/混用括号体检**：发现问题点击卡片直跳正文位置，支持一键写入原生批注与一键清理重复标点。
4. **项目文件夹工作区 + `@文件名` 引用 + Excel ↔ Word 三端联动**
   - `POST /workspace/open` 递归索引整个项目目录（`.docx/.xlsx/.pptx/.md/.txt/.csv`，零云端上传），指令栏支持 `@设备清单.xlsx` 定向引用；`POST /workspace/sync-check` 一键交叉核对 Excel 与 Word 数值差异。
5. **智能算力路由 + 云端隐私自动脱敏 + 跟随 WPS 零常驻 + 洁净离线模式**
   - `provider: "auto"` 自动将轻任务留在本地、重任务路由云端；外发云端前自动脱敏手机号/身份证/邮箱及自定义涉密词表，回传后本地无损还原。
   - 基于 Windows 内核 Event 4688 自动随 WPS 启动、关 WPS 6 秒自动卸载显存并清场退出；内置洁净 WPS 纯离线隔离。

- **跟随 WPS 自动启停（零常驻）**：
  - **开 WPS 自动拉起**：基于 Windows 内核进程创建事件（Event 4688 任务计划 `WpsAiKit-FollowWps`）+ WPS 加载项 `OAAssist.ShellExecute` 双保险；未开 WPS 时 0 后台进程、0 MB 内存。
  - **关 WPS 自动退出**：全部 `wps.exe` / `et.exe` / `wpp.exe` 退出 6 秒后，自动卸载 `llama-server.exe` 释放显存、清理托盘图标并优雅退出自身。
  - 端口原子单例锁，WPS 多进程并发拉起时仅保留 1 个后端实例。

- **选中即处理（Selection-First UX）**：
  - 350ms 实时感应正文选区/表格单元格/光标所在段落，**零复制粘贴**；支持右键菜单与 Ribbon 选中直改。
  - 内置词级 **Diff 红绿高亮对比视图**、**审阅批注点击卡片直跳文档定位**、**处理完自动修订写回**开关，以及一键**撤销写入（`doc.Undo`）**。
  - 锁定原始选区 `Range(Start, End)`，切换焦点输入自定义指令（Enter 直出）也不会丢失写回位置；针对 WPS 表格单元格自动清洗 `\x07` 标记。

0. **洁净 WPS 纯离线模式（Pure Mode）**
   - 一键关闭 WPS 官方遥测、稻壳商城、创客贴推广与登录引导弹窗（合法官方注册表开关，不碰任何授权破解）。
   - 自动停止并持续守护清理 `wpscloudsvr.exe` / `wpscenter.exe` / `wpsnotify.exe` / `wpsupdate.exe` 与更新计划任务。
   - 可选纯离线防火墙隔离：仅阻断 WPS 公网出站（完整放行 `127.0.0.1` 回环，本插件本地模型与云端 API 100% 畅通），支持一键恢复默认（`GET /purify/status`、`POST /purify/apply`、`POST /purify/restore`）。

1. **WPS 三端原生深度集成**
   - **文字（Writer）**：原生修订模式（`TrackRevisions = true`）安全替换、合同/公文逐条定位插入原生批注（`Comments.Add`）、文档大纲全局上下文注入。
   - **表格（Spreadsheets）**：读取选中二维单元格区域，AI 生成标准 Excel 公式或清洗结果并写回相邻列。
   - **演示（Presentation）**：一键提取全套幻灯片文本，批量生成并写回每页演讲者备注（`NotesPage`）。
2. **原生 WinRT OCR（~20ms）+ 多模态视觉解析**
   - 进程内直调 Windows WinRT `OcrEngine` 与 Win32 剪贴板（`CF_DIB` / `CF_HDROP` / `CF_UNICODETEXT`），彻底移除 PowerShell 冷启动。
   - 截图直转原生表格（`POST /vision`，Writer 自动生成原生表格 / ET 自动填充单元格）与截图转 LaTeX 公式。
3. **SSE 实时流式输出 + 多轮对话 + 本地 RAG**
   - `POST /ai/stream` 真正分块流式输出，支持随时中止（Abort）与多轮上下文对话。
   - 纯 Rust 零依赖解析 `.docx` / `.pptx` / `.xlsx` / `.md` / `.txt` / `.csv` 参考文档，按需检索切片注入上下文（`/refs/add`、`/refs`、`/refs/clear`）。
4. **零闲置生命周期 + 原生系统托盘 + 可视化配置**
   - 原生 Win32 托盘图标（右键一键释放显存 / 退出）；空闲超时自动卸载本地 `llama-server.exe`，WPS 全系进程退出 60 秒后自动释放显存。
   - 侧边栏内置可视化设置面板（`GET/POST /config`、`POST /test-ai`），支持本地 `llama.cpp` 与云端 OpenAI 兼容 API（DeepSeek / OpenAI / Ollama / vLLM）热切换。
5. **内置 5 套办公技能包（`GET /presets`）**
   - 合同红线逐条批注、公文/方案修订校准、截图直变原生表格、表格智能公式与清洗、PPT 逐页演讲稿（可通过根目录 `presets.json` 自定义扩展）。

## 快速安装

1. 从 Releases 下载 `wps-ai-kit-v2.0.0-win64.zip` 并解压到任意目录。
2. 右键以 PowerShell 运行安装脚本（自动部署 `wps` / `et` / `wpp` 三端加载项、生成随机鉴权 Token 并启动后台托盘服务）：

```powershell
powershell -ExecutionPolicy Bypass -File .\scripts\install.ps1
```

3. 打开 WPS Office，顶部功能区出现 **WPS AI Kit** 选项卡，点击 **AI 侧边栏** 即可在「设置」中配置本地 GGUF 模型或云端 API。

## 卸载

```powershell
powershell -ExecutionPolicy Bypass -File .\scripts\uninstall.ps1
```

## 安全设计

- 仅监听 `127.0.0.1:18080`，拒绝非本机 Origin（返回 `403`）。
- 全写接口强制校验 `X-WPS-Token`（首次安装自动生成 48 位随机十六进制密钥，未授权返回 `401`）。
- 无任何遥测、无云端强制登录、不修改 WPS 授权文件。

## 从源码构建

```powershell
cargo build --release
copy target\release\wps-ai-kit.exe .
```

## License

MIT
