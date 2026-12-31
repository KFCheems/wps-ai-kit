use std::path::Path;
use std::process::Command;
use std::sync::atomic::{AtomicIsize, AtomicU8, Ordering};
use std::sync::Arc;
use std::time::Duration;

#[cfg(windows)]
use std::os::windows::process::CommandExt;

#[cfg(windows)]
const CREATE_NO_WINDOW: u32 = 0x08000000;

static TRAY_HWND: AtomicIsize = AtomicIsize::new(0);
static COMPANION_HWND: AtomicIsize = AtomicIsize::new(0);
// 0 = off, 1 = smart (topmost when Office/WPS or Companion is foreground), 2 = always
static PIN_MODE: AtomicU8 = AtomicU8::new(1);

pub fn get_pin_mode_str() -> &'static str {
    match PIN_MODE.load(Ordering::SeqCst) {
        0 => "off",
        2 => "always",
        _ => "smart",
    }
}

pub fn is_companion_pinned() -> bool {
    PIN_MODE.load(Ordering::SeqCst) != 0
}

pub fn pick_reference_file() -> Result<String, String> {
    #[cfg(windows)]
    {
        let script = r#"
Add-Type -AssemblyName System.Windows.Forms
$dlg = New-Object System.Windows.Forms.OpenFileDialog
$dlg.Title = '选择参考范本或标书文件'
$dlg.Filter = '文档文件 (*.docx;*.doc;*.pdf;*.txt;*.md;*.xlsx)|*.docx;*.doc;*.pdf;*.txt;*.md;*.xlsx|所有文件 (*.*)|*.*'
$dlg.Multiselect = $false
if ($dlg.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
    [Console]::OutputEncoding = [System.Text.Encoding]::UTF8
    Write-Output $dlg.FileName
}
"#;
        let out = Command::new("powershell")
            .args(["-NoProfile", "-STA", "-Command", script])
            .creation_flags(CREATE_NO_WINDOW)
            .output()
            .map_err(|e| format!("无法打开文件选择框: {}", e))?;
        let path = String::from_utf8_lossy(&out.stdout).trim().to_string();
        if path.is_empty() {
            return Err("已取消选择".into());
        }
        Ok(path)
    }
    #[cfg(not(windows))]
    Err("Windows only".into())
}

pub fn is_autostart_enabled() -> bool {
    #[cfg(windows)]
    {
        let out = Command::new("reg")
            .args([
                "query",
                r"HKCU\Software\Microsoft\Windows\CurrentVersion\Run",
                "/v",
                "WpsAiKit",
            ])
            .creation_flags(CREATE_NO_WINDOW)
            .output();
        return out.map(|o| o.status.success()).unwrap_or(false);
    }
    #[cfg(not(windows))]
    false
}

pub fn set_autostart(enabled: bool) -> Result<bool, String> {
    #[cfg(windows)]
    {
        if enabled {
            let exe = std::env::current_exe().map_err(|e| format!("无法获取程序路径: {}", e))?;
            let val = format!("\"{}\"", exe.display());
            let st = Command::new("reg")
                .args([
                    "add",
                    r"HKCU\Software\Microsoft\Windows\CurrentVersion\Run",
                    "/v",
                    "WpsAiKit",
                    "/t",
                    "REG_SZ",
                    "/d",
                    &val,
                    "/f",
                ])
                .creation_flags(CREATE_NO_WINDOW)
                .status()
                .map_err(|e| format!("写入注册表失败: {}", e))?;
            if st.success() {
                Ok(true)
            } else {
                Err("reg add 返回失败".into())
            }
        } else {
            let _ = Command::new("reg")
                .args([
                    "delete",
                    r"HKCU\Software\Microsoft\Windows\CurrentVersion\Run",
                    "/v",
                    "WpsAiKit",
                    "/f",
                ])
                .creation_flags(CREATE_NO_WINDOW)
                .status();
            Ok(false)
        }
    }
    #[cfg(not(windows))]
    {
        let _ = enabled;
        Err("Windows only".into())
    }
}

#[cfg(windows)]
fn hwnd_exe_name(hwnd: windows::Win32::Foundation::HWND) -> String {
    use windows::core::PWSTR;
    use windows::Win32::Foundation::CloseHandle;
    use windows::Win32::System::Threading::{
        OpenProcess, QueryFullProcessImageNameW, PROCESS_NAME_WIN32,
        PROCESS_QUERY_LIMITED_INFORMATION,
    };
    use windows::Win32::UI::WindowsAndMessaging::GetWindowThreadProcessId;

    unsafe {
        let mut pid: u32 = 0;
        let _ = GetWindowThreadProcessId(hwnd, Some(&mut pid));
        if pid == 0 {
            return String::new();
        }
        if let Ok(proc_h) = OpenProcess(PROCESS_QUERY_LIMITED_INFORMATION, false, pid) {
            let mut buf = [0u16; 512];
            let mut len = buf.len() as u32;
            let ok = QueryFullProcessImageNameW(
                proc_h,
                PROCESS_NAME_WIN32,
                PWSTR(buf.as_mut_ptr()),
                &mut len,
            )
            .is_ok();
            let _ = CloseHandle(proc_h);
            if ok && len > 0 {
                let path = String::from_utf16_lossy(&buf[..len as usize]).to_ascii_lowercase();
                return path.rsplit('\\').next().unwrap_or("").to_string();
            }
        }
    }
    String::new()
}

#[cfg(windows)]
fn is_office_exe(exe: &str) -> bool {
    matches!(
        exe,
        "winword.exe" | "excel.exe" | "powerpnt.exe" | "wps.exe" | "et.exe" | "wpp.exe"
    )
}

#[cfg(windows)]
pub fn find_companion_hwnd() -> Option<windows::Win32::Foundation::HWND> {
    use windows::Win32::Foundation::{BOOL, HWND, LPARAM};
    use windows::Win32::UI::WindowsAndMessaging::{EnumWindows, GetWindowTextW, IsWindow};

    let native = crate::webview::native_hwnd();
    if native != 0 {
        let h = HWND(native as *mut core::ffi::c_void);
        if unsafe { IsWindow(h).as_bool() } {
            return Some(h);
        }
    }

    let cached = COMPANION_HWND.load(Ordering::SeqCst);
    if cached != 0 {
        let h = HWND(cached as *mut core::ffi::c_void);
        unsafe {
            if IsWindow(h).as_bool() {
                let mut buf = [0u16; 256];
                let len = GetWindowTextW(h, &mut buf);
                if len > 0 {
                    let title = String::from_utf16_lossy(&buf[..len as usize]);
                    if title.contains("Office 伴生浮窗") || title.contains("WPS AI Kit") {
                        return Some(h);
                    }
                }
            }
        }
        COMPANION_HWND.store(0, Ordering::SeqCst);
    }

    struct SearchCtx {
        found: Option<HWND>,
    }

    unsafe extern "system" fn enum_cb(hwnd: HWND, lparam: LPARAM) -> BOOL {
        let mut buf = [0u16; 256];
        let len = GetWindowTextW(hwnd, &mut buf);
        if len > 0 {
            let title = String::from_utf16_lossy(&buf[..len as usize]);
            if title.contains("Office 伴生浮窗") {
                let ctx = &mut *(lparam.0 as *mut SearchCtx);
                ctx.found = Some(hwnd);
                return BOOL(0);
            }
        }
        BOOL(1)
    }

    let mut ctx = SearchCtx { found: None };
    unsafe {
        let _ = EnumWindows(Some(enum_cb), LPARAM(&mut ctx as *mut _ as isize));
    }
    if let Some(h) = ctx.found {
        COMPANION_HWND.store(h.0 as isize, Ordering::SeqCst);
    }
    ctx.found
}

#[cfg(windows)]
fn find_active_office_hwnd() -> Option<windows::Win32::Foundation::HWND> {
    use windows::Win32::Foundation::{BOOL, HWND, LPARAM, RECT};
    use windows::Win32::UI::WindowsAndMessaging::{
        EnumWindows, GetForegroundWindow, GetWindowRect, IsIconic, IsWindowVisible,
    };

    unsafe {
        let fg = GetForegroundWindow();
        if !fg.0.is_null() && IsWindowVisible(fg).as_bool() && !IsIconic(fg).as_bool() {
            if is_office_exe(&hwnd_exe_name(fg)) {
                return Some(fg);
            }
        }
    }

    struct OfficeCtx {
        found: Option<HWND>,
    }

    unsafe extern "system" fn enum_office(hwnd: HWND, lparam: LPARAM) -> BOOL {
        if !IsWindowVisible(hwnd).as_bool() || IsIconic(hwnd).as_bool() {
            return BOOL(1);
        }
        if is_office_exe(&hwnd_exe_name(hwnd)) {
            let mut rc = RECT::default();
            if GetWindowRect(hwnd, &mut rc).is_ok()
                && (rc.right - rc.left) >= 300
                && (rc.bottom - rc.top) >= 200
            {
                let ctx = &mut *(lparam.0 as *mut OfficeCtx);
                ctx.found = Some(hwnd);
                return BOOL(0);
            }
        }
        BOOL(1)
    }

    let mut ctx = OfficeCtx { found: None };
    unsafe {
        let _ = EnumWindows(Some(enum_office), LPARAM(&mut ctx as *mut _ as isize));
    }
    ctx.found
}

#[cfg(windows)]
fn apply_topmost(hwnd: windows::Win32::Foundation::HWND, topmost: bool) {
    use windows::Win32::UI::WindowsAndMessaging::{
        SetWindowPos, HWND_NOTOPMOST, HWND_TOPMOST, SWP_NOACTIVATE, SWP_NOMOVE, SWP_NOSIZE,
    };
    let insert_after = if topmost { HWND_TOPMOST } else { HWND_NOTOPMOST };
    unsafe {
        let _ = SetWindowPos(
            hwnd,
            insert_after,
            0,
            0,
            0,
            0,
            SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE,
        );
    }
}

#[cfg(windows)]
pub fn set_pin_mode(mode: &str) -> bool {
    let val = match mode {
        "off" | "false" => 0,
        "always" => 2,
        _ => 1,
    };
    PIN_MODE.store(val, Ordering::SeqCst);
    if let Some(hwnd) = find_companion_hwnd() {
        apply_topmost(hwnd, val != 0);
        return true;
    }
    false
}

#[cfg(not(windows))]
pub fn set_pin_mode(mode: &str) -> bool {
    let val = match mode {
        "off" | "false" => 0,
        "always" => 2,
        _ => 1,
    };
    PIN_MODE.store(val, Ordering::SeqCst);
    false
}

#[cfg(windows)]
pub fn dock_companion_to_office() -> bool {
    use windows::Win32::Foundation::RECT;
    use windows::Win32::Graphics::Gdi::{
        GetMonitorInfoW, MonitorFromWindow, MONITORINFO, MONITOR_DEFAULTTONEAREST,
    };
    use windows::Win32::UI::WindowsAndMessaging::{
        GetWindowRect, SetWindowPos, HWND_NOTOPMOST, HWND_TOPMOST, SWP_NOACTIVATE,
    };

    let comp = match find_companion_hwnd() {
        Some(h) => h,
        None => return false,
    };
    let target = find_active_office_hwnd().unwrap_or(comp);

    unsafe {
        let mut rc = RECT::default();
        if GetWindowRect(target, &mut rc).is_err() {
            return false;
        }
        let hmon = MonitorFromWindow(target, MONITOR_DEFAULTTONEAREST);
        let mut mi = MONITORINFO {
            cbSize: std::mem::size_of::<MONITORINFO>() as u32,
            ..Default::default()
        };
        let work = if GetMonitorInfoW(hmon, &mut mi).as_bool() {
            mi.rcWork
        } else {
            RECT {
                left: 0,
                top: 0,
                right: 1920,
                bottom: 1040,
            }
        };

        let width = 440;
        let height = (rc.bottom - rc.top).clamp(620, work.bottom - work.top);
        let mut x = rc.right - width - 6;
        if rc.right + width <= work.right {
            x = rc.right;
        }
        x = x.clamp(work.left, (work.right - width).max(work.left));
        let y = rc.top.clamp(work.top, (work.bottom - height).max(work.top));

        let insert_after = if is_companion_pinned() {
            HWND_TOPMOST
        } else {
            HWND_NOTOPMOST
        };
        let _ = SetWindowPos(comp, insert_after, x, y, width, height, SWP_NOACTIVATE);
        true
    }
}

#[cfg(not(windows))]
pub fn dock_companion_to_office() -> bool {
    false
}

#[cfg(windows)]
pub fn hide_companion_ui() -> bool {
    if crate::webview::is_ready() {
        return crate::webview::hide();
    }
    use windows::Win32::UI::WindowsAndMessaging::{ShowWindow, SW_HIDE};
    if let Some(hwnd) = find_companion_hwnd() {
        unsafe {
            let _ = ShowWindow(hwnd, SW_HIDE);
        }
        return true;
    }
    false
}

#[cfg(not(windows))]
pub fn hide_companion_ui() -> bool {
    false
}

pub fn toggle_companion_ui(port: u16) {
    if crate::webview::is_ready() {
        let _ = crate::webview::toggle();
        return;
    }
    #[cfg(windows)]
    if let Some(hwnd) = find_companion_hwnd() {
        use windows::Win32::UI::WindowsAndMessaging::{
            GetForegroundWindow, IsWindowVisible, SetForegroundWindow, ShowWindow, SW_HIDE,
            SW_RESTORE, SW_SHOW,
        };
        unsafe {
            let visible = IsWindowVisible(hwnd).as_bool();
            let fg = GetForegroundWindow();
            if visible && fg.0 == hwnd.0 {
                let _ = ShowWindow(hwnd, SW_HIDE);
                return;
            }
            let _ = ShowWindow(hwnd, SW_SHOW);
            let _ = ShowWindow(hwnd, SW_RESTORE);
            let _ = dock_companion_to_office();
            let _ = SetForegroundWindow(hwnd);
        }
        return;
    }
    open_companion_ui(port);
}

pub fn open_companion_ui(port: u16) {
    if crate::webview::is_ready() {
        let _ = crate::webview::show();
        return;
    }
    #[cfg(windows)]
    if let Some(hwnd) = find_companion_hwnd() {
        use windows::Win32::UI::WindowsAndMessaging::{
            SetForegroundWindow, ShowWindow, SW_RESTORE, SW_SHOW,
        };
        unsafe {
            let _ = ShowWindow(hwnd, SW_SHOW);
            let _ = ShowWindow(hwnd, SW_RESTORE);
            let _ = dock_companion_to_office();
            let _ = SetForegroundWindow(hwnd);
        }
        return;
    }

    let url = format!("{}://127.0.0.1:{}/addin/ui/companion.html", "http", port);
    let app_arg = format!("--app={}", url);
    let candidates = [
        r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
        r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
        r"C:\Program Files\Google\Chrome\Application\chrome.exe",
    ];
    let mut launched = false;
    for bin in &candidates {
        if Path::new(bin).is_file() {
            if Command::new(bin)
                .args([app_arg.as_str(), "--window-size=440,820"])
                .spawn()
                .is_ok()
            {
                launched = true;
                break;
            }
        }
    }
    if !launched {
        let _ = Command::new("cmd").args(["/c", "start", "", &url]).spawn();
    }
    #[cfg(windows)]
    std::thread::spawn(|| {
        for _ in 0..24 {
            std::thread::sleep(Duration::from_millis(280));
            if dock_companion_to_office() {
                break;
            }
        }
    });
}

#[cfg(windows)]
pub fn remove_tray_icon() {
    use windows::Win32::Foundation::HWND;
    use windows::Win32::UI::Shell::{Shell_NotifyIconW, NIM_DELETE, NOTIFYICONDATAW};
    let raw = TRAY_HWND.swap(0, Ordering::SeqCst);
    if raw != 0 {
        unsafe {
            let nid = NOTIFYICONDATAW {
                cbSize: std::mem::size_of::<NOTIFYICONDATAW>() as u32,
                hWnd: HWND(raw as *mut core::ffi::c_void),
                uID: 1,
                ..Default::default()
            };
            let _ = Shell_NotifyIconW(NIM_DELETE, &nid);
        }
    }
}

#[cfg(not(windows))]
pub fn remove_tray_icon() {}

#[cfg(windows)]
pub fn is_wps_running() -> bool {
    use windows::Win32::Foundation::CloseHandle;
    use windows::Win32::System::Diagnostics::ToolHelp::{
        CreateToolhelp32Snapshot, Process32FirstW, Process32NextW, PROCESSENTRY32W,
        TH32CS_SNAPPROCESS,
    };

    unsafe {
        let snap = match CreateToolhelp32Snapshot(TH32CS_SNAPPROCESS, 0) {
            Ok(h) => h,
            Err(_) => return false,
        };
        let mut entry = PROCESSENTRY32W {
            dwSize: std::mem::size_of::<PROCESSENTRY32W>() as u32,
            ..Default::default()
        };
        let mut found = false;
        if Process32FirstW(snap, &mut entry).is_ok() {
            loop {
                let len = entry
                    .szExeFile
                    .iter()
                    .position(|&c| c == 0)
                    .unwrap_or(entry.szExeFile.len());
                let name = String::from_utf16_lossy(&entry.szExeFile[..len]).to_ascii_lowercase();
                if is_office_exe(&name) {
                    found = true;
                    break;
                }
                if Process32NextW(snap, &mut entry).is_err() {
                    break;
                }
            }
        }
        let _ = CloseHandle(snap);
        found
    }
}

#[cfg(not(windows))]
pub fn is_wps_running() -> bool {
    false
}

#[cfg(windows)]
pub fn spawn_tray(
    on_open_ui: Arc<dyn Fn() + Send + Sync>,
    on_unload: Arc<dyn Fn() + Send + Sync>,
    on_exit: Arc<dyn Fn() + Send + Sync>,
) {
    use std::sync::OnceLock;
    use windows::core::PCWSTR;
    use windows::Win32::Foundation::{HWND, LPARAM, LRESULT, POINT, WPARAM};
    use windows::Win32::System::LibraryLoader::GetModuleHandleW;
    use windows::Win32::UI::Input::KeyboardAndMouse::{
        RegisterHotKey, UnregisterHotKey, MOD_ALT, MOD_NOREPEAT,
    };
    use windows::Win32::UI::Shell::{
        Shell_NotifyIconW, NIF_ICON, NIF_MESSAGE, NIF_TIP, NIM_ADD, NIM_DELETE, NOTIFYICONDATAW,
    };
    use windows::Win32::UI::WindowsAndMessaging::{
        AppendMenuW, CreatePopupMenu, CreateWindowExW, DefWindowProcW, DestroyMenu,
        DispatchMessageW, GetCursorPos, GetForegroundWindow, GetMessageW, IsWindowVisible,
        LoadIconW, PostQuitMessage, RegisterClassW, SetForegroundWindow, TrackPopupMenu,
        TranslateMessage, CW_USEDEFAULT, IDI_APPLICATION, MF_STRING, MSG, TPM_BOTTOMALIGN,
        TPM_LEFTALIGN, WINDOW_EX_STYLE, WM_APP, WM_COMMAND, WM_DESTROY, WM_HOTKEY,
        WM_LBUTTONDBLCLK, WM_RBUTTONUP, WNDCLASSW, WS_OVERLAPPED,
    };

    const WM_TRAY: u32 = WM_APP + 1;
    const HOTKEY_COMPANION: i32 = 1;
    const VK_K: u32 = 0x4B;
    const CMD_OPEN_UI: usize = 1000;
    const CMD_DOCK_UI: usize = 1003;
    const CMD_AUTOSTART: usize = 1004;
    const CMD_UNLOAD: usize = 1001;
    const CMD_EXIT: usize = 1002;

    static OPEN_UI_CB: OnceLock<Arc<dyn Fn() + Send + Sync>> = OnceLock::new();
    static UNLOAD_CB: OnceLock<Arc<dyn Fn() + Send + Sync>> = OnceLock::new();
    static EXIT_CB: OnceLock<Arc<dyn Fn() + Send + Sync>> = OnceLock::new();
    let _ = OPEN_UI_CB.set(on_open_ui);
    let _ = UNLOAD_CB.set(on_unload);
    let _ = EXIT_CB.set(on_exit);

    // Smart-pin watcher: in "smart" mode, keep companion TopMost only when Office/WPS or Companion is foreground
    std::thread::spawn(|| {
        let mut last_top: Option<bool> = None;
        loop {
            std::thread::sleep(Duration::from_millis(350));
            let mode = PIN_MODE.load(Ordering::SeqCst);
            if mode != 1 {
                last_top = None;
                continue;
            }
            if let Some(comp) = find_companion_hwnd() {
                if !unsafe { IsWindowVisible(comp).as_bool() } {
                    last_top = None;
                    continue;
                }
                let fg = unsafe { GetForegroundWindow() };
                let should_top = fg.0 == comp.0 || is_office_exe(&hwnd_exe_name(fg));
                if last_top != Some(should_top) {
                    apply_topmost(comp, should_top);
                    last_top = Some(should_top);
                }
            } else {
                last_top = None;
            }
        }
    });

    fn to_wide(s: &str) -> Vec<u16> {
        s.encode_utf16().chain(std::iter::once(0)).collect()
    }

    unsafe extern "system" fn wnd_proc(
        hwnd: HWND,
        msg: u32,
        wparam: WPARAM,
        lparam: LPARAM,
    ) -> LRESULT {
        match msg {
            WM_HOTKEY => {
                if wparam.0 as i32 == HOTKEY_COMPANION {
                    if let Some(cb) = OPEN_UI_CB.get() {
                        let c = Arc::clone(cb);
                        std::thread::spawn(move || c());
                    }
                }
                LRESULT(0)
            }
            WM_TRAY => {
                let ev = lparam.0 as u32;
                if ev == WM_LBUTTONDBLCLK {
                    if let Some(cb) = OPEN_UI_CB.get() {
                        let c = Arc::clone(cb);
                        std::thread::spawn(move || c());
                    }
                } else if ev == WM_RBUTTONUP {
                    if let Ok(menu) = CreatePopupMenu() {
                        let auto_lbl = if is_autostart_enabled() {
                            "开机自启 (已开启 · 点击关闭)"
                        } else {
                            "开机自启 (未开启 · 点击开启)"
                        };
                        let lbl_ui = to_wide("显示 / 隐藏伴生浮窗 (Alt+K)");
                        let lbl_dock = to_wide("贴边吸附到 Office 右侧");
                        let lbl_auto = to_wide(auto_lbl);
                        let lbl_unload = to_wide("释放本地显存 (Unload GPU)");
                        let lbl_exit = to_wide("退出 wps-ai-kit");
                        let _ = AppendMenuW(menu, MF_STRING, CMD_OPEN_UI, PCWSTR(lbl_ui.as_ptr()));
                        let _ = AppendMenuW(menu, MF_STRING, CMD_DOCK_UI, PCWSTR(lbl_dock.as_ptr()));
                        let _ = AppendMenuW(menu, MF_STRING, CMD_AUTOSTART, PCWSTR(lbl_auto.as_ptr()));
                        let _ = AppendMenuW(menu, MF_STRING, CMD_UNLOAD, PCWSTR(lbl_unload.as_ptr()));
                        let _ = AppendMenuW(menu, MF_STRING, CMD_EXIT, PCWSTR(lbl_exit.as_ptr()));
                        let mut pt = POINT::default();
                        let _ = GetCursorPos(&mut pt);
                        let _ = SetForegroundWindow(hwnd);
                        let _ = TrackPopupMenu(
                            menu,
                            TPM_LEFTALIGN | TPM_BOTTOMALIGN,
                            pt.x,
                            pt.y,
                            0,
                            hwnd,
                            None,
                        );
                        let _ = DestroyMenu(menu);
                    }
                }
                LRESULT(0)
            }
            WM_COMMAND => {
                let id = wparam.0 & 0xFFFF;
                if id == CMD_OPEN_UI {
                    if let Some(cb) = OPEN_UI_CB.get() {
                        let c = Arc::clone(cb);
                        std::thread::spawn(move || c());
                    }
                } else if id == CMD_DOCK_UI {
                    std::thread::spawn(|| {
                        let _ = dock_companion_to_office();
                    });
                } else if id == CMD_AUTOSTART {
                    std::thread::spawn(|| {
                        let cur = is_autostart_enabled();
                        let _ = set_autostart(!cur);
                    });
                } else if id == CMD_UNLOAD {
                    if let Some(cb) = UNLOAD_CB.get() {
                        let c = Arc::clone(cb);
                        std::thread::spawn(move || c());
                    }
                } else if id == CMD_EXIT {
                    let _ = UnregisterHotKey(hwnd, HOTKEY_COMPANION);
                    let nid = NOTIFYICONDATAW {
                        cbSize: std::mem::size_of::<NOTIFYICONDATAW>() as u32,
                        hWnd: hwnd,
                        uID: 1,
                        ..Default::default()
                    };
                    let _ = Shell_NotifyIconW(NIM_DELETE, &nid);
                    if let Some(cb) = EXIT_CB.get() {
                        cb();
                    }
                    PostQuitMessage(0);
                }
                LRESULT(0)
            }
            WM_DESTROY => {
                let _ = UnregisterHotKey(hwnd, HOTKEY_COMPANION);
                PostQuitMessage(0);
                LRESULT(0)
            }
            _ => DefWindowProcW(hwnd, msg, wparam, lparam),
        }
    }

    std::thread::spawn(move || unsafe {
        let hinst = match GetModuleHandleW(None) {
            Ok(h) => h,
            Err(_) => return,
        };
        let cls_name = to_wide("WpsAiKitTrayWindow");
        let wc = WNDCLASSW {
            lpfnWndProc: Some(wnd_proc),
            hInstance: hinst.into(),
            lpszClassName: PCWSTR(cls_name.as_ptr()),
            ..Default::default()
        };
        let _ = RegisterClassW(&wc);

        let hwnd = match CreateWindowExW(
            WINDOW_EX_STYLE(0),
            PCWSTR(cls_name.as_ptr()),
            PCWSTR(cls_name.as_ptr()),
            WS_OVERLAPPED,
            CW_USEDEFAULT,
            CW_USEDEFAULT,
            0,
            0,
            None,
            None,
            hinst,
            None,
        ) {
            Ok(h) => h,
            Err(_) => return,
        };

        TRAY_HWND.store(hwnd.0 as isize, Ordering::SeqCst);
        let _ = RegisterHotKey(hwnd, HOTKEY_COMPANION, MOD_ALT | MOD_NOREPEAT, VK_K);

        let mut tip = [0u16; 128];
        let tip_w = to_wide("wps-ai-kit v4.0 (Alt+K 秒呼/秒隐)");
        let copy_len = tip_w.len().min(127);
        tip[..copy_len].copy_from_slice(&tip_w[..copy_len]);

        let icon = LoadIconW(None, IDI_APPLICATION).unwrap_or_default();
        let nid = NOTIFYICONDATAW {
            cbSize: std::mem::size_of::<NOTIFYICONDATAW>() as u32,
            hWnd: hwnd,
            uID: 1,
            uFlags: NIF_ICON | NIF_MESSAGE | NIF_TIP,
            uCallbackMessage: WM_TRAY,
            hIcon: icon,
            szTip: tip,
            ..Default::default()
        };
        let _ = Shell_NotifyIconW(NIM_ADD, &nid);

        let mut msg = MSG::default();
        while GetMessageW(&mut msg, None, 0, 0).into() {
            let _ = TranslateMessage(&msg);
            DispatchMessageW(&msg);
        }
    });
}

#[cfg(not(windows))]
pub fn spawn_tray(
    _on_open_ui: Arc<dyn Fn() + Send + Sync>,
    _on_unload: Arc<dyn Fn() + Send + Sync>,
    _on_exit: Arc<dyn Fn() + Send + Sync>,
) {
}
