use serde_json::{json, Value};

#[cfg(windows)]
mod imp {
    use super::*;
    use crate::audit::{run_deterministic_audit, AuditReq};
    use std::sync::atomic::{AtomicU8, Ordering};
    use windows::core::{BSTR, GUID, Interface, PCWSTR, PWSTR, VARIANT};
    use windows::Win32::Foundation::CloseHandle;
    use windows::Win32::System::Com::{
        CLSIDFromProgID, CoInitializeEx, CoUninitialize, IDispatch, COINIT_APARTMENTTHREADED,
        DISPATCH_FLAGS, DISPATCH_METHOD, DISPATCH_PROPERTYGET, DISPATCH_PROPERTYPUT, DISPPARAMS,
    };
    use windows::Win32::System::Ole::{GetActiveObject, DISPID_PROPERTYPUT};
    use windows::Win32::System::Threading::{
        OpenProcess, QueryFullProcessImageNameW, PROCESS_NAME_WIN32,
        PROCESS_QUERY_LIMITED_INFORMATION,
    };
    use windows::Win32::UI::WindowsAndMessaging::{GetForegroundWindow, GetWindowThreadProcessId};

    const LOCALE_USER: u32 = 0x0400;
    // 0 = auto/none, 1 = word, 2 = excel, 3 = powerpoint
    static LAST_HOST: AtomicU8 = AtomicU8::new(0);

    struct ComScope;
    impl ComScope {
        fn enter() -> Self {
            unsafe {
                let _ = CoInitializeEx(None, COINIT_APARTMENTTHREADED);
            }
            ComScope
        }
    }
    impl Drop for ComScope {
        fn drop(&mut self) {
            unsafe {
                CoUninitialize();
            }
        }
    }

    fn to_wide(s: &str) -> Vec<u16> {
        s.encode_utf16().chain(std::iter::once(0)).collect()
    }

    fn foreground_host_hint() -> u8 {
        unsafe {
            let hwnd = GetForegroundWindow();
            if hwnd.0.is_null() {
                return LAST_HOST.load(Ordering::SeqCst);
            }
            let mut pid: u32 = 0;
            let _ = GetWindowThreadProcessId(hwnd, Some(&mut pid));
            if pid == 0 {
                return LAST_HOST.load(Ordering::SeqCst);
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
                    let exe = path.rsplit('\\').next().unwrap_or("");
                    let detected = match exe {
                        "winword.exe" | "wps.exe" => 1,
                        "excel.exe" | "et.exe" => 2,
                        "powerpnt.exe" | "wpp.exe" => 3,
                        _ => 0,
                    };
                    if detected != 0 {
                        LAST_HOST.store(detected, Ordering::SeqCst);
                        return detected;
                    }
                }
            }
        }
        LAST_HOST.load(Ordering::SeqCst)
    }

    fn get_active_dispatch(prog_id: &str) -> Option<IDispatch> {
        let wide = to_wide(prog_id);
        unsafe {
            let clsid = CLSIDFromProgID(PCWSTR(wide.as_ptr())).ok()?;
            let mut unk = None;
            GetActiveObject(&clsid, None, &mut unk).ok()?;
            let unk = unk?;
            unk.cast::<IDispatch>().ok()
        }
    }

    fn get_word_app() -> Option<IDispatch> {
        get_active_dispatch("Word.Application").or_else(|| get_active_dispatch("KWPS.Application"))
    }

    fn get_excel_app() -> Option<IDispatch> {
        get_active_dispatch("Excel.Application").or_else(|| get_active_dispatch("KET.Application"))
    }

    fn get_ppt_app() -> Option<IDispatch> {
        get_active_dispatch("PowerPoint.Application")
            .or_else(|| get_active_dispatch("KWPP.Application"))
    }

    fn get_dispid(disp: &IDispatch, name: &str) -> Result<i32, String> {
        let wide = to_wide(name);
        let ptr = PCWSTR(wide.as_ptr());
        let mut dispid: i32 = 0;
        unsafe {
            disp.GetIDsOfNames(&GUID::zeroed(), &ptr, 1, LOCALE_USER, &mut dispid)
                .map_err(|e| format!("COM 找不到成员 {}: {}", name, e))?;
        }
        Ok(dispid)
    }

    fn invoke(
        disp: &IDispatch,
        name: &str,
        flags: DISPATCH_FLAGS,
        mut args_fwd: Vec<VARIANT>,
    ) -> Result<VARIANT, String> {
        let dispid = get_dispid(disp, name)?;
        args_fwd.reverse();
        let mut named_put = [DISPID_PROPERTYPUT];
        let params = DISPPARAMS {
            rgvarg: if args_fwd.is_empty() {
                std::ptr::null_mut()
            } else {
                args_fwd.as_mut_ptr()
            },
            rgdispidNamedArgs: if flags == DISPATCH_PROPERTYPUT {
                named_put.as_mut_ptr()
            } else {
                std::ptr::null_mut()
            },
            cArgs: args_fwd.len() as u32,
            cNamedArgs: if flags == DISPATCH_PROPERTYPUT { 1 } else { 0 },
        };
        let mut result = VARIANT::default();
        let mut excep = Default::default();
        let mut arg_err: u32 = 0;
        unsafe {
            disp.Invoke(
                dispid,
                &GUID::zeroed(),
                LOCALE_USER,
                flags,
                &params,
                Some(&mut result),
                Some(&mut excep),
                Some(&mut arg_err),
            )
            .map_err(|e| {
                let desc = excep.bstrDescription.to_string();
                if !desc.is_empty() {
                    format!("COM 调用 {} 失败: {} ({})", name, desc, e)
                } else {
                    format!("COM 调用 {} 失败: {}", name, e)
                }
            })?;
        }
        Ok(result)
    }

    fn get_prop(disp: &IDispatch, name: &str) -> Result<VARIANT, String> {
        invoke(disp, name, DISPATCH_PROPERTYGET, Vec::new())
    }

    fn get_prop_obj(disp: &IDispatch, name: &str) -> Result<IDispatch, String> {
        let v = get_prop(disp, name)?;
        IDispatch::try_from(&v).map_err(|e| format!("属性 {} 不是 COM 对象: {}", name, e))
    }

    fn put_prop(disp: &IDispatch, name: &str, val: VARIANT) -> Result<(), String> {
        let _ = invoke(disp, name, DISPATCH_PROPERTYPUT, vec![val])?;
        Ok(())
    }

    fn call_method(disp: &IDispatch, name: &str, args: Vec<VARIANT>) -> Result<VARIANT, String> {
        invoke(disp, name, DISPATCH_METHOD | DISPATCH_PROPERTYGET, args)
    }

    fn call_method_obj(disp: &IDispatch, name: &str, args: Vec<VARIANT>) -> Result<IDispatch, String> {
        let v = call_method(disp, name, args)?;
        IDispatch::try_from(&v).map_err(|e| format!("方法 {} 未返回 COM 对象: {}", name, e))
    }

    fn var_to_string(v: &VARIANT) -> String {
        if let Ok(b) = BSTR::try_from(v) {
            return b.to_string();
        }
        if let Ok(n) = i32::try_from(v) {
            return n.to_string();
        }
        if let Ok(f) = f64::try_from(v) {
            return f.to_string();
        }
        String::new()
    }

    fn var_to_i32(v: &VARIANT) -> i32 {
        i32::try_from(v).unwrap_or(0)
    }

    fn var_to_bool(v: &VARIANT) -> bool {
        bool::try_from(v).unwrap_or(false)
    }

    fn clean_word_text(raw: &str) -> String {
        raw.replace("\r\x07", "")
            .replace('\x07', "")
            .replace('\r', "\n")
            .trim()
            .to_string()
    }

    fn protection_info(code: i32) -> (&'static str, bool, &'static str) {
        match code {
            -1 => ("none", true, ""),
            0 => ("revisions", true, "仅允许修订模式修改"),
            1 => ("comments", false, "文档处于「仅允许批注」受限状态，请改用审阅批注"),
            2 => ("forms", false, "文档处于「仅允许填写窗体」受限状态"),
            3 => ("readonly", false, "文档处于「只读/受限区域」保护状态，请定位至可编辑黄色高亮区"),
            _ => ("unknown", true, ""),
        }
    }

    fn probe_word() -> Option<Value> {
        let word = get_word_app()?;
        let doc = get_prop_obj(&word, "ActiveDocument").ok()?;
        let name = get_prop(&doc, "Name").map(|v| var_to_string(&v)).unwrap_or_default();
        let prot = get_prop(&doc, "ProtectionType").map(|v| var_to_i32(&v)).unwrap_or(-1);
        let (mode, writable, reason) = protection_info(prot);
        let p_count = get_prop_obj(&doc, "Paragraphs")
            .and_then(|p| get_prop(&p, "Count"))
            .map(|v| var_to_i32(&v))
            .unwrap_or(0);
        let t_count = get_prop_obj(&doc, "Tables")
            .and_then(|t| get_prop(&t, "Count"))
            .map(|v| var_to_i32(&v))
            .unwrap_or(0);
        let mut sel_text = String::new();
        if let Ok(sel) = get_prop_obj(&word, "Selection") {
            if let Ok(v) = get_prop(&sel, "Text") {
                sel_text = clean_word_text(&var_to_string(&v));
            }
            if sel_text.is_empty() {
                if let Ok(ps) = get_prop_obj(&sel, "Paragraphs") {
                    if let Ok(p1) = call_method_obj(&ps, "Item", vec![VARIANT::from(1i32)]) {
                        if let Ok(rng) = get_prop_obj(&p1, "Range") {
                            if let Ok(v) = get_prop(&rng, "Text") {
                                sel_text = clean_word_text(&var_to_string(&v));
                            }
                        }
                    }
                }
            }
        }
        LAST_HOST.store(1, Ordering::SeqCst);
        Some(json!({
            "active": true,
            "host": "word",
            "docName": name,
            "protectionType": prot,
            "protectionMode": mode,
            "writable": writable,
            "protectionReason": reason,
            "paragraphs": p_count,
            "tables": t_count,
            "selectionText": sel_text,
            "selectionLen": sel_text.chars().count()
        }))
    }

    fn probe_excel() -> Option<Value> {
        let excel = get_excel_app()?;
        let wb = get_prop_obj(&excel, "ActiveWorkbook").ok()?;
        let name = get_prop(&wb, "Name").map(|v| var_to_string(&v)).unwrap_or_default();
        let sheet_name = get_prop_obj(&excel, "ActiveSheet")
            .and_then(|s| get_prop(&s, "Name"))
            .map(|v| var_to_string(&v))
            .unwrap_or_default();
        let mut addr = String::new();
        let mut sel_text = String::new();
        if let Ok(sel) = get_prop_obj(&excel, "Selection") {
            addr = get_prop(&sel, "Address").map(|v| var_to_string(&v)).unwrap_or_default();
            sel_text = get_prop(&sel, "Text").map(|v| var_to_string(&v)).unwrap_or_default();
            if sel_text.is_empty() {
                if let Ok(v) = get_prop(&sel, "Value") {
                    sel_text = var_to_string(&v);
                }
            }
        }
        LAST_HOST.store(2, Ordering::SeqCst);
        Some(json!({
            "active": true,
            "host": "excel",
            "docName": name,
            "sheetName": sheet_name,
            "address": addr,
            "writable": true,
            "selectionText": sel_text.trim(),
            "selectionLen": sel_text.trim().chars().count()
        }))
    }

    fn probe_ppt() -> Option<Value> {
        let ppt = get_ppt_app()?;
        let pres = get_prop_obj(&ppt, "ActivePresentation").ok()?;
        let name = get_prop(&pres, "Name").map(|v| var_to_string(&v)).unwrap_or_default();
        let slides = get_prop_obj(&pres, "Slides")
            .and_then(|s| get_prop(&s, "Count"))
            .map(|v| var_to_i32(&v))
            .unwrap_or(0);
        let mut slide_idx = 0;
        let mut sel_text = String::new();
        if let Ok(win) = get_prop_obj(&ppt, "ActiveWindow") {
            if let Ok(view) = get_prop_obj(&win, "View") {
                if let Ok(slide) = get_prop_obj(&view, "Slide") {
                    slide_idx = get_prop(&slide, "SlideIndex").map(|v| var_to_i32(&v)).unwrap_or(0);
                }
            }
            if let Ok(sel) = get_prop_obj(&win, "Selection") {
                if let Ok(tr) = get_prop_obj(&sel, "TextRange") {
                    if let Ok(v) = get_prop(&tr, "Text") {
                        sel_text = v_clean_ppt(&var_to_string(&v));
                    }
                }
            }
        }
        LAST_HOST.store(3, Ordering::SeqCst);
        Some(json!({
            "active": true,
            "host": "powerpoint",
            "docName": name,
            "slides": slides,
            "slideIndex": slide_idx,
            "writable": true,
            "selectionText": sel_text,
            "selectionLen": sel_text.chars().count()
        }))
    }

    fn v_clean_ppt(raw: &str) -> String {
        raw.replace('\r', "\n").replace('\x0b', "\n").trim().to_string()
    }

    pub fn office_status() -> Value {
        let _com = ComScope::enter();
        let hint = foreground_host_hint();
        let order: [u8; 3] = match hint {
            2 => [2, 1, 3],
            3 => [3, 1, 2],
            _ => [1, 2, 3],
        };
        for h in order {
            let res = match h {
                1 => probe_word(),
                2 => probe_excel(),
                3 => probe_ppt(),
                _ => None,
            };
            if let Some(v) = res {
                return v;
            }
        }

        json!({
            "active": false,
            "host": "none",
            "docName": "",
            "writable": false,
            "selectionText": "",
            "selectionLen": 0
        })
    }

    pub fn office_replace(text: &str, track_changes: bool) -> Result<Value, String> {
        let _com = ComScope::enter();
        let hint = foreground_host_hint();
        let order: [u8; 3] = match hint {
            2 => [2, 1, 3],
            3 => [3, 1, 2],
            _ => [1, 2, 3],
        };

        for h in order {
            if h == 1 {
                if let Some(word) = get_word_app() {
                    if let Ok(doc) = get_prop_obj(&word, "ActiveDocument") {
                        let prot = get_prop(&doc, "ProtectionType").map(|v| var_to_i32(&v)).unwrap_or(-1);
                        let (_mode, writable, reason) = protection_info(prot);
                        if !writable {
                            return Err(reason.to_string());
                        }
                        let sel = get_prop_obj(&word, "Selection")?;
                        let undo = get_prop_obj(&word, "UndoRecord").ok();
                        if let Some(ref u) = undo {
                            let _ = call_method(u, "StartCustomRecord", vec![VARIANT::from(BSTR::from("WPS AI Kit 修订"))]);
                        }
                        let prev_track = get_prop(&doc, "TrackRevisions").map(|v| var_to_bool(&v)).unwrap_or(false);
                        let need_track = track_changes && prot != 0;
                        if need_track && !prev_track {
                            let _ = put_prop(&doc, "TrackRevisions", VARIANT::from(true));
                        }
                        let put_res = put_prop(&sel, "Text", VARIANT::from(BSTR::from(text)));
                        if need_track && !prev_track {
                            let _ = put_prop(&doc, "TrackRevisions", VARIANT::from(false));
                        }
                        if let Some(ref u) = undo {
                            let _ = call_method(u, "EndCustomRecord", Vec::new());
                        }
                        put_res?;
                        return Ok(json!({
                            "ok": true,
                            "host": "word",
                            "tracked": track_changes || prot == 0
                        }));
                    }
                }
            } else if h == 2 {
                if let Some(excel) = get_excel_app() {
                    if let Ok(sel) = get_prop_obj(&excel, "Selection") {
                        put_prop(&sel, "Value", VARIANT::from(BSTR::from(text)))?;
                        return Ok(json!({ "ok": true, "host": "excel" }));
                    }
                }
            } else if h == 3 {
                if let Some(ppt) = get_ppt_app() {
                    if let Ok(win) = get_prop_obj(&ppt, "ActiveWindow") {
                        if let Ok(sel) = get_prop_obj(&win, "Selection") {
                            if let Ok(tr) = get_prop_obj(&sel, "TextRange") {
                                put_prop(&tr, "Text", VARIANT::from(BSTR::from(text)))?;
                                return Ok(json!({ "ok": true, "host": "powerpoint" }));
                            }
                        }
                    }
                }
            }
        }
        Err("未检测到活动中的 Microsoft Office / WPS 窗口".to_string())
    }

    pub fn office_add_comments(items: &[Value]) -> Result<Value, String> {
        let _com = ComScope::enter();
        let word = get_word_app().ok_or_else(|| "未检测到正在运行的 Word / WPS".to_string())?;
        let doc = get_prop_obj(&word, "ActiveDocument")?;
        let comments = get_prop_obj(&doc, "Comments")?;
        let undo = get_prop_obj(&word, "UndoRecord").ok();
        if let Some(ref u) = undo {
            let _ = call_method(u, "StartCustomRecord", vec![VARIANT::from(BSTR::from("WPS AI Kit 批注"))]);
        }
        let mut added = 0usize;
        for it in items {
            let quote = it["quote"].as_str().unwrap_or("").trim();
            let note = it["comment"]
                .as_str()
                .or_else(|| it["message"].as_str())
                .unwrap_or("")
                .trim();
            if note.is_empty() {
                continue;
            }
            let mut target_range: Option<IDispatch> = None;
            if !quote.is_empty() {
                if let Ok(rng) = get_prop_obj(&doc, "Content") {
                    if let Ok(find) = get_prop_obj(&rng, "Find") {
                        let _ = call_method(&find, "ClearFormatting", Vec::new());
                        let q_short: String = quote.chars().take(64).collect();
                        let _ = put_prop(&find, "Text", VARIANT::from(BSTR::from(q_short.as_str())));
                        let _ = put_prop(&find, "Forward", VARIANT::from(true));
                        let _ = put_prop(&find, "Wrap", VARIANT::from(1i32));
                        if let Ok(v) = call_method(&find, "Execute", Vec::new()) {
                            if var_to_bool(&v) {
                                target_range = Some(rng);
                            }
                        }
                    }
                }
            }
            if target_range.is_none() {
                if let Ok(sel) = get_prop_obj(&word, "Selection") {
                    target_range = get_prop_obj(&sel, "Range").ok();
                }
            }
            if let Some(rng) = target_range {
                let rng_var = VARIANT::from(rng);
                let txt_var = VARIANT::from(BSTR::from(note));
                if call_method(&comments, "Add", vec![rng_var, txt_var]).is_ok() {
                    added += 1;
                }
            }
        }
        if let Some(ref u) = undo {
            let _ = call_method(u, "EndCustomRecord", Vec::new());
        }
        Ok(json!({ "ok": true, "added": added }))
    }

    pub fn office_build_active_index() -> Result<crate::doc_index::DocIndex, String> {
        let _com = ComScope::enter();
        let word = get_word_app().ok_or_else(|| "未检测到正在运行的 Word / WPS".to_string())?;
        let doc = get_prop_obj(&word, "ActiveDocument")?;
        let title = get_prop(&doc, "Name").map(|v| var_to_string(&v)).unwrap_or_default();
        let full_name = get_prop(&doc, "FullName").map(|v| var_to_string(&v)).unwrap_or_default();
        let saved = get_prop(&doc, "Saved").map(|v| var_to_bool(&v)).unwrap_or(false);

        // Fast path 1 (~11ms): direct disk OOXML parse for saved .docx
        if saved && full_name.to_ascii_lowercase().ends_with(".docx") {
            let p = std::path::Path::new(&full_name);
            if p.is_file() {
                if let Ok(idx) = crate::doc_index::DocIndex::from_docx_path(p) {
                    return Ok(idx);
                }
            }
        }
        // Fast path 2 (~150ms): single COM read of ActiveDocument.WordOpenXML (works for unsaved edits & .doc)
        if let Ok(xml_var) = get_prop(&doc, "WordOpenXML") {
            let xml = var_to_string(&xml_var);
            if xml.contains("<w:body") {
                if let Ok(idx) = crate::doc_index::DocIndex::from_ooxml_xml(&title, &xml) {
                    return Ok(idx);
                }
            }
        }
        Err("无法通过 OOXML 快速导出当前文档".into())
    }

    pub fn office_audit_active_word() -> Result<Value, String> {
        // Try fast OOXML DocIndex path first (~15ms vs ~11,000ms COM loop)
        if let Ok(idx) = office_build_active_index() {
            let paragraphs: Vec<(i32, String)> = idx
                .paragraphs
                .iter()
                .map(|p| (p.paragraph_index as i32, p.text.clone()))
                .collect();
            let tables: Vec<Vec<Vec<String>>> = idx.tables.iter().map(|t| t.grid.clone()).collect();
            let table_summaries: Vec<Value> = idx
                .tables
                .iter()
                .map(|t| {
                    json!({
                        "index": t.table_index,
                        "rows": t.rows,
                        "cols": t.cols,
                        "preview": t.preview
                    })
                })
                .collect();
            let req = AuditReq {
                text: String::new(),
                paragraphs: paragraphs.clone(),
                tables,
            };
            let mut res = run_deterministic_audit(&req);
            // Merge 0ms financial RMB & cross-table sum precision checks at the top
            let mut precision_issues = idx.audit_precision_issues();
            if !precision_issues.is_empty() {
                if let Some(arr) = res["issues"].as_array_mut() {
                    precision_issues.append(arr);
                    *arr = precision_issues;
                }
            }
            res["document"] = json!(idx.doc_name);
            res["docName"] = json!(idx.doc_name);
            res["paragraphCount"] = json!(paragraphs.len());
            res["tableSummaries"] = json!(table_summaries);
            res["indexStats"] = idx.summary_json();
            res["fastPath"] = json!("ooxml-index");
            return Ok(res);
        }

        let _com = ComScope::enter();
        let word = get_word_app().ok_or_else(|| "未检测到正在运行的 Word / WPS".to_string())?;
        let doc = get_prop_obj(&word, "ActiveDocument")?;
        let title = get_prop(&doc, "Name").map(|v| var_to_string(&v)).unwrap_or_default();

        let mut paragraphs: Vec<(i32, String)> = Vec::new();
        if let Ok(ps) = get_prop_obj(&doc, "Paragraphs") {
            let count = get_prop(&ps, "Count").map(|v| var_to_i32(&v)).unwrap_or(0).min(1500);
            for i in 1..=count {
                if let Ok(p) = call_method_obj(&ps, "Item", vec![VARIANT::from(i)]) {
                    if let Ok(rng) = get_prop_obj(&p, "Range") {
                        if let Ok(v) = get_prop(&rng, "Text") {
                            let t = clean_word_text(&var_to_string(&v));
                            if !t.is_empty() {
                                paragraphs.push((i, t));
                            }
                        }
                    }
                }
            }
        }

        let mut tables = Vec::new();
        let mut table_summaries = Vec::new();
        if let Ok(ts) = get_prop_obj(&doc, "Tables") {
            let t_count = get_prop(&ts, "Count").map(|v| var_to_i32(&v)).unwrap_or(0).min(50);
            for ti in 1..=t_count {
                if let Ok(tbl) = call_method_obj(&ts, "Item", vec![VARIANT::from(ti)]) {
                    let r_max = get_prop_obj(&tbl, "Rows")
                        .and_then(|r| get_prop(&r, "Count"))
                        .map(|v| var_to_i32(&v))
                        .unwrap_or(0)
                        .min(80);
                    let c_max = get_prop_obj(&tbl, "Columns")
                        .and_then(|c| get_prop(&c, "Count"))
                        .map(|v| var_to_i32(&v))
                        .unwrap_or(0)
                        .min(16);
                    let mut rows = Vec::new();
                    for r in 1..=r_max {
                        let mut row = Vec::new();
                        for c in 1..=c_max {
                            let txt = call_method_obj(&tbl, "Cell", vec![VARIANT::from(r), VARIANT::from(c)])
                                .and_then(|cell| get_prop_obj(&cell, "Range"))
                                .and_then(|rng| get_prop(&rng, "Text"))
                                .map(|v| clean_word_text(&var_to_string(&v)))
                                .unwrap_or_default();
                            row.push(txt);
                        }
                        rows.push(row);
                    }
                    let hdr = rows
                        .first()
                        .map(|r| {
                            r.iter()
                                .filter(|s| !s.is_empty())
                                .take(3)
                                .cloned()
                                .collect::<Vec<_>>()
                                .join(" · ")
                        })
                        .unwrap_or_default();
                    table_summaries.push(json!({
                        "index": ti,
                        "rows": r_max,
                        "cols": c_max,
                        "preview": hdr
                    }));
                    tables.push(rows);
                }
            }
        }

        let req = AuditReq {
            text: String::new(),
            paragraphs: paragraphs.clone(),
            tables,
        };
        let mut res = run_deterministic_audit(&req);
        res["document"] = json!(title);
        res["docName"] = json!(title);
        res["paragraphCount"] = json!(paragraphs.len());
        res["tableSummaries"] = json!(table_summaries);
        Ok(res)
    }

    fn locate_word_range(doc: &IDispatch, paragraph_index: i32, quote: &str) -> Result<IDispatch, String> {
        let base_rng = if paragraph_index > 0 {
            let ps = get_prop_obj(doc, "Paragraphs")?;
            let p = call_method_obj(&ps, "Item", vec![VARIANT::from(paragraph_index)])?;
            get_prop_obj(&p, "Range")?
        } else {
            get_prop_obj(doc, "Content")?
        };
        let q = quote.trim();
        if !q.is_empty() {
            if let Ok(find) = get_prop_obj(&base_rng, "Find") {
                let _ = call_method(&find, "ClearFormatting", Vec::new());
                let q_short: String = q.chars().take(64).collect();
                let _ = put_prop(&find, "Text", VARIANT::from(BSTR::from(q_short.as_str())));
                let _ = put_prop(&find, "Forward", VARIANT::from(true));
                let _ = put_prop(&find, "Wrap", VARIANT::from(0i32)); // wdFindStop within paragraph
                if let Ok(v) = call_method(&find, "Execute", Vec::new()) {
                    if var_to_bool(&v) {
                        return Ok(base_rng);
                    }
                }
            }
        }
        Ok(base_rng)
    }

    pub fn office_jump(paragraph_index: i32, quote: &str, table_index: i32) -> Result<Value, String> {
        let _com = ComScope::enter();
        let word = get_word_app().ok_or_else(|| "未检测到正在运行的 Word / WPS".to_string())?;
        let doc = get_prop_obj(&word, "ActiveDocument")?;
        let target_rng = if table_index > 0 {
            let ts = get_prop_obj(&doc, "Tables")?;
            let tbl = call_method_obj(&ts, "Item", vec![VARIANT::from(table_index)])?;
            get_prop_obj(&tbl, "Range")?
        } else {
            locate_word_range(&doc, paragraph_index, quote)?
        };
        let _ = call_method(&target_rng, "Select", Vec::new());
        if let Ok(win) = get_prop_obj(&word, "ActiveWindow") {
            let _ = call_method(&win, "ScrollIntoView", vec![VARIANT::from(target_rng), VARIANT::from(true)]);
        }
        Ok(json!({
            "ok": true,
            "paragraphIndex": paragraph_index,
            "tableIndex": table_index
        }))
    }

    pub fn office_inline_fix(
        paragraph_index: i32,
        quote: &str,
        replacement: &str,
        track_changes: bool,
    ) -> Result<Value, String> {
        if quote.trim().is_empty() {
            return Err("缺少待替换原文定位片段".into());
        }
        let _com = ComScope::enter();
        let word = get_word_app().ok_or_else(|| "未检测到正在运行的 Word / WPS".to_string())?;
        let doc = get_prop_obj(&word, "ActiveDocument")?;
        let prot = get_prop(&doc, "ProtectionType").map(|v| var_to_i32(&v)).unwrap_or(-1);
        let (_m, writable, reason) = protection_info(prot);
        if !writable {
            return Err(reason.to_string());
        }
        let rng = locate_word_range(&doc, paragraph_index, quote)?;
        let found_txt = get_prop(&rng, "Text").map(|v| var_to_string(&v)).unwrap_or_default();
        if !found_txt.contains(quote.trim()) {
            return Err(format!("第 {} 段未匹配到「{}」", paragraph_index, quote));
        }
        let undo = get_prop_obj(&word, "UndoRecord").ok();
        if let Some(ref u) = undo {
            let _ = call_method(u, "StartCustomRecord", vec![VARIANT::from(BSTR::from("WPS AI Kit 原地修复"))]);
        }
        let prev_track = get_prop(&doc, "TrackRevisions").map(|v| var_to_bool(&v)).unwrap_or(false);
        let need_track = track_changes && prot != 0;
        if need_track && !prev_track {
            let _ = put_prop(&doc, "TrackRevisions", VARIANT::from(true));
        }
        let put_res = put_prop(&rng, "Text", VARIANT::from(BSTR::from(replacement)));
        if need_track && !prev_track {
            let _ = put_prop(&doc, "TrackRevisions", VARIANT::from(false));
        }
        if let Some(ref u) = undo {
            let _ = call_method(u, "EndCustomRecord", Vec::new());
        }
        put_res?;
        let _ = call_method(&rng, "Select", Vec::new());
        if let Ok(win) = get_prop_obj(&word, "ActiveWindow") {
            let _ = call_method(&win, "ScrollIntoView", vec![VARIANT::from(rng), VARIANT::from(true)]);
        }
        Ok(json!({
            "ok": true,
            "tracked": track_changes || prot == 0,
            "paragraphIndex": paragraph_index,
            "replaced": quote,
            "with": replacement
        }))
    }

    pub fn office_batch_fix(items: &[Value], track_changes: bool) -> Result<Value, String> {
        let _com = ComScope::enter();
        let word = get_word_app().ok_or_else(|| "未检测到正在运行的 Word / WPS".to_string())?;
        let doc = get_prop_obj(&word, "ActiveDocument")?;
        let prot = get_prop(&doc, "ProtectionType").map(|v| var_to_i32(&v)).unwrap_or(-1);
        let (_m, writable, reason) = protection_info(prot);
        if !writable {
            return Err(reason.to_string());
        }
        let undo = get_prop_obj(&word, "UndoRecord").ok();
        if let Some(ref u) = undo {
            let _ = call_method(u, "StartCustomRecord", vec![VARIANT::from(BSTR::from("WPS AI Kit 批量格式修复"))]);
        }
        let prev_track = get_prop(&doc, "TrackRevisions").map(|v| var_to_bool(&v)).unwrap_or(false);
        let need_track = track_changes && prot != 0;
        if need_track && !prev_track {
            let _ = put_prop(&doc, "TrackRevisions", VARIANT::from(true));
        }
        let mut fixed = 0usize;
        for it in items {
            let pidx = it["paragraphIndex"].as_i64().unwrap_or(0) as i32;
            let q = it["quote"].as_str().unwrap_or("").trim();
            let rep = it["replacement"].as_str().unwrap_or("");
            if q.is_empty() { continue; }
            if let Ok(rng) = locate_word_range(&doc, pidx, q) {
                let ft = get_prop(&rng, "Text").map(|v| var_to_string(&v)).unwrap_or_default();
                if ft.contains(q) && put_prop(&rng, "Text", VARIANT::from(BSTR::from(rep))).is_ok() {
                    fixed += 1;
                }
            }
        }
        if need_track && !prev_track {
            let _ = put_prop(&doc, "TrackRevisions", VARIANT::from(false));
        }
        if let Some(ref u) = undo {
            let _ = call_method(u, "EndCustomRecord", Vec::new());
        }
        Ok(json!({ "ok": true, "fixed": fixed, "tracked": track_changes || prot == 0 }))
    }

    pub fn office_undo(times: i32) -> Result<Value, String> {
        let _com = ComScope::enter();
        let word = get_word_app().ok_or_else(|| "未检测到正在运行的 Word / WPS".to_string())?;
        let doc = get_prop_obj(&word, "ActiveDocument")?;
        let n = times.clamp(1, 5);
        let _ = call_method(&doc, "Undo", vec![VARIANT::from(n)])?;
        Ok(json!({ "ok": true, "undone": n }))
    }

    pub fn office_read_paragraphs(start: i32, limit: i32, keyword: &str) -> Result<Value, String> {
        let _com = ComScope::enter();
        let word = get_word_app().ok_or_else(|| "未检测到正在运行的 Word / WPS".to_string())?;
        let doc = get_prop_obj(&word, "ActiveDocument")?;
        let title = get_prop(&doc, "Name").map(|v| var_to_string(&v)).unwrap_or_default();
        let ps = get_prop_obj(&doc, "Paragraphs")?;
        let total = get_prop(&ps, "Count").map(|v| var_to_i32(&v)).unwrap_or(0);
        let kw = keyword.trim().to_ascii_lowercase();
        let start_idx = start.max(1);
        let max_items = limit.clamp(1, 200) as usize;
        let scan_end = if kw.is_empty() {
            (start_idx + max_items as i32 - 1).min(total)
        } else {
            total.min(1500)
        };
        let mut out = Vec::new();
        for i in start_idx..=scan_end {
            if out.len() >= max_items {
                break;
            }
            if let Ok(p) = call_method_obj(&ps, "Item", vec![VARIANT::from(i)]) {
                if let Ok(rng) = get_prop_obj(&p, "Range") {
                    if let Ok(v) = get_prop(&rng, "Text") {
                        let txt = clean_word_text(&var_to_string(&v));
                        if txt.is_empty() {
                            continue;
                        }
                        if kw.is_empty() || txt.to_ascii_lowercase().contains(&kw) {
                            out.push(json!({ "index": i, "text": txt }));
                        }
                    }
                }
            }
        }
        Ok(json!({
            "ok": true,
            "docName": title,
            "totalParagraphs": total,
            "paragraphs": out
        }))
    }

    pub fn office_read_table(table_index: i32) -> Result<Value, String> {
        let _com = ComScope::enter();
        let word = get_word_app().ok_or_else(|| "未检测到正在运行的 Word / WPS".to_string())?;
        let doc = get_prop_obj(&word, "ActiveDocument")?;
        let ts = get_prop_obj(&doc, "Tables")?;
        let count = get_prop(&ts, "Count").map(|v| var_to_i32(&v)).unwrap_or(0);
        if table_index < 1 || table_index > count {
            return Err(format!("文档共 {} 个表格，索引 {} 越界", count, table_index));
        }
        let tbl = call_method_obj(&ts, "Item", vec![VARIANT::from(table_index)])?;
        let r_max = get_prop_obj(&tbl, "Rows")
            .and_then(|r| get_prop(&r, "Count"))
            .map(|v| var_to_i32(&v))
            .unwrap_or(0)
            .min(100);
        let c_max = get_prop_obj(&tbl, "Columns")
            .and_then(|c| get_prop(&c, "Count"))
            .map(|v| var_to_i32(&v))
            .unwrap_or(0)
            .min(20);
        let mut rows = Vec::new();
        for r in 1..=r_max {
            let mut row = Vec::new();
            for c in 1..=c_max {
                let txt = call_method_obj(&tbl, "Cell", vec![VARIANT::from(r), VARIANT::from(c)])
                    .and_then(|cell| get_prop_obj(&cell, "Range"))
                    .and_then(|rng| get_prop(&rng, "Text"))
                    .map(|v| clean_word_text(&var_to_string(&v)))
                    .unwrap_or_default();
                row.push(txt);
            }
            rows.push(row);
        }
        Ok(json!({
            "ok": true,
            "tableIndex": table_index,
            "totalTables": count,
            "rows": rows
        }))
    }

    pub fn office_insert_table(rows: &[Vec<String>]) -> Result<Value, String> {
        if rows.is_empty() {
            return Err("表格行数据为空".to_string());
        }
        let num_rows = rows.len().min(60) as i32;
        let num_cols = rows.iter().map(|r| r.len()).max().unwrap_or(0).clamp(1, 20) as i32;
        let _com = ComScope::enter();
        let word = get_word_app().ok_or_else(|| "未检测到正在运行的 Word / WPS".to_string())?;
        let doc = get_prop_obj(&word, "ActiveDocument")?;
        let prot = get_prop(&doc, "ProtectionType").map(|v| var_to_i32(&v)).unwrap_or(-1);
        let (_m, writable, reason) = protection_info(prot);
        if !writable {
            return Err(reason.to_string());
        }
        let sel = get_prop_obj(&word, "Selection")?;
        let rng = get_prop_obj(&sel, "Range")?;
        let tables = get_prop_obj(&doc, "Tables")?;
        let undo = get_prop_obj(&word, "UndoRecord").ok();
        if let Some(ref u) = undo {
            let _ = call_method(u, "StartCustomRecord", vec![VARIANT::from(BSTR::from("WPS AI Kit 插入表格"))]);
        }
        let tbl = call_method_obj(
            &tables,
            "Add",
            vec![VARIANT::from(rng), VARIANT::from(num_rows), VARIANT::from(num_cols)],
        )?;
        for (ri, r) in rows.iter().take(num_rows as usize).enumerate() {
            for (ci, val) in r.iter().take(num_cols as usize).enumerate() {
                if let Ok(cell) = call_method_obj(
                    &tbl,
                    "Cell",
                    vec![VARIANT::from((ri + 1) as i32), VARIANT::from((ci + 1) as i32)],
                ) {
                    if let Ok(cr) = get_prop_obj(&cell, "Range") {
                        let _ = put_prop(&cr, "Text", VARIANT::from(BSTR::from(val.as_str())));
                    }
                }
            }
        }
        if let Some(ref u) = undo {
            let _ = call_method(u, "EndCustomRecord", Vec::new());
        }
        Ok(json!({ "ok": true, "rows": num_rows, "cols": num_cols }))
    }

    pub fn office_excel_read_selection() -> Result<Value, String> {
        let _com = ComScope::enter();
        let excel = get_excel_app().ok_or_else(|| "未检测到正在运行的 Excel / ET".to_string())?;
        let wb = get_prop_obj(&excel, "ActiveWorkbook")?;
        let wb_name = get_prop(&wb, "Name").map(|v| var_to_string(&v)).unwrap_or_default();
        let sheet = get_prop_obj(&excel, "ActiveSheet")?;
        let sheet_name = get_prop(&sheet, "Name").map(|v| var_to_string(&v)).unwrap_or_default();
        let sel = get_prop_obj(&excel, "Selection")?;
        let addr = get_prop(&sel, "Address").map(|v| var_to_string(&v)).unwrap_or_default();
        let r_cnt = get_prop_obj(&sel, "Rows")
            .and_then(|r| get_prop(&r, "Count"))
            .map(|v| var_to_i32(&v))
            .unwrap_or(1)
            .min(100);
        let c_cnt = get_prop_obj(&sel, "Columns")
            .and_then(|c| get_prop(&c, "Count"))
            .map(|v| var_to_i32(&v))
            .unwrap_or(1)
            .min(26);
        let mut rows = Vec::new();
        for r in 1..=r_cnt {
            let mut row = Vec::new();
            for c in 1..=c_cnt {
                let txt = call_method_obj(&sel, "Cells", vec![VARIANT::from(r), VARIANT::from(c)])
                    .and_then(|cell| get_prop(&cell, "Text"))
                    .map(|v| var_to_string(&v).trim().to_string())
                    .unwrap_or_default();
                row.push(txt);
            }
            rows.push(row);
        }
        Ok(json!({
            "ok": true,
            "workbook": wb_name,
            "sheet": sheet_name,
            "address": addr,
            "rows": rows
        }))
    }

    pub fn office_excel_set_formula(cell: &str, formula: &str) -> Result<Value, String> {
        let _com = ComScope::enter();
        let excel = get_excel_app().ok_or_else(|| "未检测到正在运行的 Excel / ET".to_string())?;
        let sheet = get_prop_obj(&excel, "ActiveSheet")?;
        let rng = call_method_obj(&sheet, "Range", vec![VARIANT::from(BSTR::from(cell))])?;
        put_prop(&rng, "Formula", VARIANT::from(BSTR::from(formula)))?;
        let val = get_prop(&rng, "Text").map(|v| var_to_string(&v)).unwrap_or_default();
        Ok(json!({ "ok": true, "cell": cell, "formula": formula, "result": val }))
    }

    pub fn office_ppt_read_slide() -> Result<Value, String> {
        let _com = ComScope::enter();
        let ppt = get_ppt_app().ok_or_else(|| "未检测到正在运行的 PowerPoint / WPP".to_string())?;
        let pres = get_prop_obj(&ppt, "ActivePresentation")?;
        let name = get_prop(&pres, "Name").map(|v| var_to_string(&v)).unwrap_or_default();
        let total = get_prop_obj(&pres, "Slides")
            .and_then(|s| get_prop(&s, "Count"))
            .map(|v| var_to_i32(&v))
            .unwrap_or(0);
        let win = get_prop_obj(&ppt, "ActiveWindow")?;
        let view = get_prop_obj(&win, "View")?;
        let slide = get_prop_obj(&view, "Slide")?;
        let idx = get_prop(&slide, "SlideIndex").map(|v| var_to_i32(&v)).unwrap_or(1);

        let mut texts = Vec::new();
        if let Ok(shapes) = get_prop_obj(&slide, "Shapes") {
            let s_cnt = get_prop(&shapes, "Count").map(|v| var_to_i32(&v)).unwrap_or(0).min(60);
            for i in 1..=s_cnt {
                if let Ok(sh) = call_method_obj(&shapes, "Item", vec![VARIANT::from(i)]) {
                    if let Ok(tf) = get_prop_obj(&sh, "TextFrame") {
                        if let Ok(tr) = get_prop_obj(&tf, "TextRange") {
                            if let Ok(v) = get_prop(&tr, "Text") {
                                let t = v_clean_ppt(&var_to_string(&v));
                                if !t.is_empty() {
                                    texts.push(t);
                                }
                            }
                        }
                    }
                }
            }
        }

        let mut notes = String::new();
        if let Ok(np) = get_prop_obj(&slide, "NotesPage") {
            if let Ok(shapes) = get_prop_obj(&np, "Shapes") {
                if let Ok(ph) = get_prop_obj(&shapes, "Placeholders") {
                    if let Ok(sh2) = call_method_obj(&ph, "Item", vec![VARIANT::from(2i32)]) {
                        if let Ok(tf) = get_prop_obj(&sh2, "TextFrame") {
                            if let Ok(tr) = get_prop_obj(&tf, "TextRange") {
                                if let Ok(v) = get_prop(&tr, "Text") {
                                    notes = v_clean_ppt(&var_to_string(&v));
                                }
                            }
                        }
                    }
                }
            }
        }

        Ok(json!({
            "ok": true,
            "docName": name,
            "slideIndex": idx,
            "totalSlides": total,
            "texts": texts,
            "notes": notes
        }))
    }

    pub fn office_ppt_set_notes(notes: &str) -> Result<Value, String> {
        let _com = ComScope::enter();
        let ppt = get_ppt_app().ok_or_else(|| "未检测到正在运行的 PowerPoint / WPP".to_string())?;
        let win = get_prop_obj(&ppt, "ActiveWindow")?;
        let view = get_prop_obj(&win, "View")?;
        let slide = get_prop_obj(&view, "Slide")?;
        let idx = get_prop(&slide, "SlideIndex").map(|v| var_to_i32(&v)).unwrap_or(1);
        let np = get_prop_obj(&slide, "NotesPage")?;
        let shapes = get_prop_obj(&np, "Shapes")?;
        let ph = get_prop_obj(&shapes, "Placeholders")?;
        let sh2 = call_method_obj(&ph, "Item", vec![VARIANT::from(2i32)])?;
        let tf = get_prop_obj(&sh2, "TextFrame")?;
        let tr = get_prop_obj(&tf, "TextRange")?;
        put_prop(&tr, "Text", VARIANT::from(BSTR::from(notes)))?;
        Ok(json!({ "ok": true, "slideIndex": idx }))
    }
}

#[cfg(windows)]
pub use imp::{
    office_add_comments, office_audit_active_word, office_batch_fix, office_build_active_index,
    office_excel_read_selection, office_excel_set_formula, office_inline_fix, office_insert_table,
    office_jump, office_ppt_read_slide, office_ppt_set_notes, office_read_paragraphs,
    office_read_table, office_replace, office_status, office_undo,
};

#[cfg(not(windows))]
pub fn office_build_active_index() -> Result<crate::doc_index::DocIndex, String> {
    Err("Windows only (use path parameter on Linux)".into())
}

#[cfg(not(windows))]
pub fn office_status() -> Value { json!({ "active": false, "host": "none" }) }
#[cfg(not(windows))]
pub fn office_replace(_text: &str, _track: bool) -> Result<Value, String> { Err("Windows only".into()) }
#[cfg(not(windows))]
pub fn office_add_comments(_items: &[Value]) -> Result<Value, String> { Err("Windows only".into()) }
#[cfg(not(windows))]
pub fn office_audit_active_word() -> Result<Value, String> { Err("Windows only".into()) }
#[cfg(not(windows))]
pub fn office_jump(_p: i32, _q: &str, _t: i32) -> Result<Value, String> { Err("Windows only".into()) }
#[cfg(not(windows))]
pub fn office_inline_fix(_p: i32, _q: &str, _r: &str, _t: bool) -> Result<Value, String> { Err("Windows only".into()) }
#[cfg(not(windows))]
pub fn office_batch_fix(_items: &[Value], _t: bool) -> Result<Value, String> { Err("Windows only".into()) }
#[cfg(not(windows))]
pub fn office_undo(_n: i32) -> Result<Value, String> { Err("Windows only".into()) }
#[cfg(not(windows))]
pub fn office_read_paragraphs(_s: i32, _l: i32, _k: &str) -> Result<Value, String> { Err("Windows only".into()) }
#[cfg(not(windows))]
pub fn office_read_table(_idx: i32) -> Result<Value, String> { Err("Windows only".into()) }
#[cfg(not(windows))]
pub fn office_insert_table(_rows: &[Vec<String>]) -> Result<Value, String> { Err("Windows only".into()) }
#[cfg(not(windows))]
pub fn office_excel_read_selection() -> Result<Value, String> { Err("Windows only".into()) }
#[cfg(not(windows))]
pub fn office_excel_set_formula(_cell: &str, _formula: &str) -> Result<Value, String> { Err("Windows only".into()) }
#[cfg(not(windows))]
pub fn office_ppt_read_slide() -> Result<Value, String> { Err("Windows only".into()) }
#[cfg(not(windows))]
pub fn office_ppt_set_notes(_notes: &str) -> Result<Value, String> { Err("Windows only".into()) }
