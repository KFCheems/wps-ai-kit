use std::path::Path;
use std::process::Command;
use std::sync::atomic::{AtomicBool, AtomicIsize, Ordering};
use std::sync::Arc;
use std::time::Duration;

static TRAY_HWND: AtomicIsize = AtomicIsize::new(0);
static COMPANION_PINNED: AtomicBool = AtomicBool::new(true);

pub fn is_companion_pinned() -> bool {
    COMPANION_PINNED.load(Ordering::SeqCst)
}

#[cfg(windows)]
pub fn find_companion_hwnd() -> Option<windows::Win32::Foundation::HWND> {
    use windows::Win32::Foundation::{BOOL, HWND, LPARAM};
    use windows::Win32::UI::WindowsAndMessaging::{EnumWindows, GetWindowTextW, IsWindowVisible};

    struct SearchCtx {
        found: Option<HWND>,
    }

    unsafe extern "system" fn enum_cb(hwnd: HWND, lparam: LPARAM) -> BOOL {
        if !IsWindowVisible(hwnd).as_bool() {
            return BOOL(1);
        }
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
    ctx.found
}

#[cfg(windows)]
pub fn set_companion_pinned(pinned: bool) -> bool {
    use windows::Win32::UI::WindowsAndMessaging::{
        SetWindowPos, HWND_NOTOPMOST, HWND_TOPMOST, SWP_NOACTIVATE, SWP_NOMOVE, SWP_NOSIZE,
    };

    COMPANION_PINNED.store(pinned, Ordering::SeqCst);
    if let Some(hwnd) = find_companion_hwnd() {
        let insert_after = if pinned { HWND_TOPMOST } else { HWND_NOTOPMOST };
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
        return true;
    }
    false
}

#[cfg(not(windows))]
pub fn set_companion_pinned(pinned: bool) -> bool {
    COMPANION_PINNED.store(pinned, Ordering::SeqCst);
    false
}

pub fn open_companion_ui(port: u16) {
    #[cfg(windows)]
    if let Some(hwnd) = find_companion_hwnd() {
        use windows::Win32::UI::WindowsAndMessaging::{
            SetForegroundWindow, ShowWindow, SW_RESTORE,
        };
        unsafe {
            let _ = ShowWindow(hwnd, SW_RESTORE);
            let _ = SetForegroundWindow(hwnd);
        }
        let _ = set_companion_pinned(is_companion_pinned());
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
                .args([app_arg.as_str(), "--window-size=460,780"])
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
        let want_pin = is_companion_pinned();
        for _ in 0..24 {
            std::thread::sleep(Duration::from_millis(300));
            if set_companion_pinned(want_pin) {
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
                if name == "wps.exe"
                    || name == "et.exe"
                    || name == "wpp.exe"
                    || name == "winword.exe"
                    || name == "excel.exe"
                    || name == "powerpnt.exe"
                {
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
        DispatchMessageW, GetCursorPos, GetMessageW, LoadIconW, PostQuitMessage, RegisterClassW,
        SetForegroundWindow, TrackPopupMenu, TranslateMessage, CW_USEDEFAULT, IDI_APPLICATION,
        MF_STRING, MSG, TPM_BOTTOMALIGN, TPM_LEFTALIGN, WINDOW_EX_STYLE, WM_APP, WM_COMMAND,
        WM_DESTROY, WM_HOTKEY, WM_LBUTTONDBLCLK, WM_RBUTTONUP, WNDCLASSW, WS_OVERLAPPED,
    };

    const WM_TRAY: u32 = WM_APP + 1;
    const HOTKEY_COMPANION: i32 = 1;
    const VK_K: u32 = 0x4B;
    const CMD_OPEN_UI: usize = 1000;
    const CMD_UNLOAD: usize = 1001;
    const CMD_EXIT: usize = 1002;

    static OPEN_UI_CB: OnceLock<Arc<dyn Fn() + Send + Sync>> = OnceLock::new();
    static UNLOAD_CB: OnceLock<Arc<dyn Fn() + Send + Sync>> = OnceLock::new();
    static EXIT_CB: OnceLock<Arc<dyn Fn() + Send + Sync>> = OnceLock::new();
    let _ = OPEN_UI_CB.set(on_open_ui);
    let _ = UNLOAD_CB.set(on_unload);
    let _ = EXIT_CB.set(on_exit);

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
                        let lbl_ui = to_wide("打开 Office AI 伴生浮窗 (Alt+K)");
                        let lbl_unload = to_wide("释放本地显存 (Unload GPU)");
                        let lbl_exit = to_wide("退出 wps-ai-kit");
                        let _ = AppendMenuW(menu, MF_STRING, CMD_OPEN_UI, PCWSTR(lbl_ui.as_ptr()));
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
        let tip_w = to_wide("wps-ai-kit v3.3 (WPS + Office 伴生浮窗 Alt+K)");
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
