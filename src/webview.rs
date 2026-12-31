#[cfg(windows)]
mod imp {
    use std::path::PathBuf;
    use std::sync::atomic::{AtomicBool, AtomicIsize, Ordering};
    use std::sync::OnceLock;
    use tao::dpi::LogicalSize;
    use tao::event::{Event, WindowEvent};
    use tao::event_loop::{ControlFlow, EventLoopBuilder, EventLoopProxy};
    use tao::platform::windows::{EventLoopBuilderExtWindows, WindowExtWindows};
    use tao::window::WindowBuilder;
    use wry::{DragDropEvent, WebContext, WebViewBuilder};

    #[derive(Debug)]
    enum UiEvent {
        Show,
        Hide,
        Toggle,
        Drag,
        SetTopMost(bool),
        EvalJs(String),
        Quit,
    }

    static PROXY: OnceLock<EventLoopProxy<UiEvent>> = OnceLock::new();
    static NATIVE_HWND: AtomicIsize = AtomicIsize::new(0);
    static READY: AtomicBool = AtomicBool::new(false);

    pub fn is_ready() -> bool {
        READY.load(Ordering::SeqCst)
    }

    pub fn native_hwnd() -> isize {
        NATIVE_HWND.load(Ordering::SeqCst)
    }

    pub fn show() -> bool {
        if let Some(p) = PROXY.get() {
            let _ = p.send_event(UiEvent::Show);
            return true;
        }
        false
    }

    pub fn hide() -> bool {
        if let Some(p) = PROXY.get() {
            let _ = p.send_event(UiEvent::Hide);
            return true;
        }
        false
    }

    pub fn toggle() -> bool {
        if let Some(p) = PROXY.get() {
            let _ = p.send_event(UiEvent::Toggle);
            return true;
        }
        false
    }

    pub fn start_drag() -> bool {
        if let Some(p) = PROXY.get() {
            let _ = p.send_event(UiEvent::Drag);
            return true;
        }
        false
    }

    pub fn set_topmost(topmost: bool) -> bool {
        if let Some(p) = PROXY.get() {
            let _ = p.send_event(UiEvent::SetTopMost(topmost));
            return true;
        }
        false
    }

    pub fn quit() {
        if let Some(p) = PROXY.get() {
            let _ = p.send_event(UiEvent::Quit);
        }
    }

    fn apply_win11_rounded_corners(hwnd_raw: isize) {
        use windows::Win32::Foundation::HWND;
        use windows::Win32::Graphics::Dwm::{
            DwmSetWindowAttribute, DWMWA_BORDER_COLOR, DWMWA_WINDOW_CORNER_PREFERENCE,
            DWMWCP_ROUND,
        };
        let hwnd = HWND(hwnd_raw as *mut core::ffi::c_void);
        unsafe {
            let pref: u32 = DWMWCP_ROUND.0 as u32;
            let _ = DwmSetWindowAttribute(
                hwnd,
                DWMWA_WINDOW_CORNER_PREFERENCE,
                &pref as *const u32 as *const core::ffi::c_void,
                std::mem::size_of::<u32>() as u32,
            );
            // Subtle slate-200 border color (0x00E2E8F0 in COLORREF BGR: 0x00F0E8E2)
            let border_color: u32 = 0x00E6DDD6;
            let _ = DwmSetWindowAttribute(
                hwnd,
                DWMWA_BORDER_COLOR,
                &border_color as *const u32 as *const core::ffi::c_void,
                std::mem::size_of::<u32>() as u32,
            );
        }
    }

    pub fn spawn_native_companion(port: u16, root_dir: PathBuf) {
        std::thread::spawn(move || {
            let event_loop = EventLoopBuilder::<UiEvent>::with_user_event()
                .with_any_thread(true)
                .build();
            let proxy = event_loop.create_proxy();

            let window = match WindowBuilder::new()
                .with_title("WPS AI Kit · Office 伴生浮窗")
                .with_decorations(false)
                .with_resizable(true)
                .with_inner_size(LogicalSize::new(430.0, 820.0))
                .with_min_inner_size(LogicalSize::new(360.0, 540.0))
                .with_visible(false)
                .with_always_on_top(true)
                .build(&event_loop)
            {
                Ok(w) => w,
                Err(_) => return,
            };

            let hwnd_raw = window.hwnd();
            NATIVE_HWND.store(hwnd_raw, Ordering::SeqCst);
            apply_win11_rounded_corners(hwnd_raw);

            let data_dir = root_dir.join("webview2-data");
            let _ = std::fs::create_dir_all(&data_dir);
            let mut web_ctx = WebContext::new(Some(data_dir));

            let url = format!("{}://127.0.0.1:{}/addin/ui/companion.html", "http", port);
            let ipc_proxy = proxy.clone();
            let dnd_proxy = proxy.clone();

            let webview = match WebViewBuilder::with_web_context(&mut web_ctx)
                .with_url(&url)
                .with_devtools(cfg!(debug_assertions))
                .with_ipc_handler(move |req| {
                    let msg = req.body().trim();
                    match msg {
                        "drag" => {
                            let _ = ipc_proxy.send_event(UiEvent::Drag);
                        }
                        "hide" => {
                            let _ = ipc_proxy.send_event(UiEvent::Hide);
                        }
                        "dock" => {
                            std::thread::spawn(|| {
                                let _ = crate::tray::dock_companion_to_office();
                            });
                        }
                        _ => {}
                    }
                })
                .with_drag_drop_handler(move |ev| match ev {
                    DragDropEvent::Drop { paths, .. } => {
                        if let Some(first) = paths.first() {
                            let p_str = first.to_string_lossy().to_string();
                            if let Ok(js_arg) = serde_json::to_string(&p_str) {
                                let js = format!(
                                    "window.__onNativeFileDrop && window.__onNativeFileDrop({});",
                                    js_arg
                                );
                                let _ = dnd_proxy.send_event(UiEvent::EvalJs(js));
                            }
                        }
                        true
                    }
                    DragDropEvent::Enter { .. } => {
                        let _ = dnd_proxy.send_event(UiEvent::EvalJs(
                            "window.__onNativeDragState && window.__onNativeDragState(true);".into(),
                        ));
                        true
                    }
                    DragDropEvent::Leave => {
                        let _ = dnd_proxy.send_event(UiEvent::EvalJs(
                            "window.__onNativeDragState && window.__onNativeDragState(false);".into(),
                        ));
                        true
                    }
                    _ => false,
                })
                .build(&window)
            {
                Ok(wv) => wv,
                Err(_) => {
                    NATIVE_HWND.store(0, Ordering::SeqCst);
                    return;
                }
            };

            let _ = PROXY.set(proxy);
            READY.store(true, Ordering::SeqCst);

            event_loop.run(move |event, _, control_flow| {
                *control_flow = ControlFlow::Wait;
                match event {
                    Event::WindowEvent {
                        event: WindowEvent::CloseRequested,
                        ..
                    } => {
                        window.set_visible(false);
                    }
                    Event::UserEvent(ev) => match ev {
                        UiEvent::Show => {
                            window.set_visible(true);
                            window.set_minimized(false);
                            let _ = crate::tray::dock_companion_to_office();
                            window.set_focus();
                        }
                        UiEvent::Hide => {
                            window.set_visible(false);
                        }
                        UiEvent::Toggle => {
                            if window.is_visible() && window.is_focused() {
                                window.set_visible(false);
                            } else {
                                window.set_visible(true);
                                window.set_minimized(false);
                                let _ = crate::tray::dock_companion_to_office();
                                window.set_focus();
                            }
                        }
                        UiEvent::Drag => {
                            let _ = window.drag_window();
                        }
                        UiEvent::SetTopMost(top) => {
                            window.set_always_on_top(top);
                        }
                        UiEvent::EvalJs(script) => {
                            let _ = webview.evaluate_script(&script);
                        }
                        UiEvent::Quit => {
                            *control_flow = ControlFlow::Exit;
                        }
                    },
                    _ => {}
                }
            });
        });
    }
}

#[cfg(not(windows))]
mod imp {
    use std::path::PathBuf;
    pub fn is_ready() -> bool { false }
    pub fn native_hwnd() -> isize { 0 }
    pub fn show() -> bool { false }
    pub fn hide() -> bool { false }
    pub fn toggle() -> bool { false }
    pub fn start_drag() -> bool { false }
    pub fn set_topmost(_topmost: bool) -> bool { false }
    pub fn quit() {}
    pub fn spawn_native_companion(_port: u16, _root_dir: PathBuf) {}
}

pub use imp::*;
