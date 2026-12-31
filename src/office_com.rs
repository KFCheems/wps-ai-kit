use serde_json::{json, Value};

#[cfg(windows)]
mod imp {
    use super::*;
    use crate::audit::{run_deterministic_audit, AuditReq};
    use windows::core::{BSTR, GUID, Interface, PCWSTR, VARIANT};
    use windows::Win32::System::Com::{
        CLSIDFromProgID, CoInitializeEx, CoUninitialize, IDispatch, COINIT_APARTMENTTHREADED,
        DISPATCH_FLAGS, DISPATCH_METHOD, DISPATCH_PROPERTYGET, DISPATCH_PROPERTYPUT, DISPPARAMS,
    };
    use windows::Win32::System::Ole::{GetActiveObject, DISPID_PROPERTYPUT};

    const LOCALE_USER: u32 = 0x0400;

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

    fn get_active_dispatch(prog_id: &str) -> Option<IDispatch> {
        unsafe {
            let w = to_wide(prog_id);
            let clsid = CLSIDFromProgID(PCWSTR(w.as_ptr())).ok()?;
            let mut unk = None;
            GetActiveObject(&clsid, None, &mut unk).ok()?;
            unk?.cast::<IDispatch>().ok()
        }
    }

    fn get_dispid(disp: &IDispatch, name: &str) -> Result<i32, String> {
        unsafe {
            let w = to_wide(name);
            let mut ptr = PCWSTR(w.as_ptr());
            let mut id = 0i32;
            disp.GetIDsOfNames(&GUID::zeroed(), &mut ptr, 1, LOCALE_USER, &mut id)
                .map_err(|e| format!("COM 成员 {} 不存在: {}", name, e))?;
            Ok(id)
        }
    }

    fn invoke(
        disp: &IDispatch,
        name: &str,
        flags: DISPATCH_FLAGS,
        mut args_ltr: Vec<VARIANT>,
    ) -> Result<VARIANT, String> {
        let id = get_dispid(disp, name)?;
        args_ltr.reverse(); // COM DISPPARAMS expects right-to-left order
        let mut dp = DISPPARAMS {
            rgvarg: if args_ltr.is_empty() {
                std::ptr::null_mut()
            } else {
                args_ltr.as_mut_ptr()
            },
            rgdispidNamedArgs: std::ptr::null_mut(),
            cArgs: args_ltr.len() as u32,
            cNamedArgs: 0,
        };
        let mut named_put = DISPID_PROPERTYPUT;
        if flags.0 & DISPATCH_PROPERTYPUT.0 != 0 {
            dp.rgdispidNamedArgs = &mut named_put;
            dp.cNamedArgs = 1;
        }
        let mut res = VARIANT::default();
        unsafe {
            disp.Invoke(id, &GUID::zeroed(), LOCALE_USER, flags, &dp, Some(&mut res), None, None)
                .map_err(|e| format!("COM 调用 {} 失败: {}", name, e))?;
        }
        Ok(res)
    }

    fn get_prop(disp: &IDispatch, name: &str) -> Result<VARIANT, String> {
        invoke(disp, name, DISPATCH_PROPERTYGET, Vec::new())
    }

    fn get_prop_obj(disp: &IDispatch, name: &str) -> Result<IDispatch, String> {
        let v = get_prop(disp, name)?;
        IDispatch::try_from(&v).map_err(|_| format!("{} 不是 COM 对象", name))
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
        IDispatch::try_from(&v).map_err(|_| format!("{} 未返回 COM 对象", name))
    }

    fn var_to_string(v: &VARIANT) -> String {
        if let Ok(b) = BSTR::try_from(v) {
            return b.to_string();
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
        raw.replace('\u{0007}', "")
            .replace("\r\n", "\n")
            .replace('\r', "\n")
            .trim()
            .to_string()
    }

    fn protection_info(code: i32) -> (&'static str, bool, &'static str) {
        match code {
            -1 => ("none", true, ""),
            0 => ("revisions_only", true, "文档仅允许修订模式"),
            1 => ("comments_only", false, "文档处于仅允许批注保护状态，不可直接改写正文"),
            2 => ("forms_only", false, "文档处于窗体受限编辑状态，仅可编辑开放区域"),
            3 => ("read_only", false, "文档处于编辑受限（只读）状态，仅黄色可编辑区域允许修改"),
            _ => ("unknown", false, "文档存在写保护"),
        }
    }

    pub fn office_status() -> Value {
        let _com = ComScope::enter();
        if let Some(word) = get_active_dispatch("Word.Application") {
            if let Ok(doc) = get_prop_obj(&word, "ActiveDocument") {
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
                return json!({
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
                });
            }
        }

        if let Some(excel) = get_active_dispatch("Excel.Application") {
            if let Ok(wb) = get_prop_obj(&excel, "ActiveWorkbook") {
                let name = get_prop(&wb, "Name").map(|v| var_to_string(&v)).unwrap_or_default();
                let mut addr = String::new();
                let mut sel_text = String::new();
                if let Ok(sel) = get_prop_obj(&excel, "Selection") {
                    addr = get_prop(&sel, "Address").map(|v| var_to_string(&v)).unwrap_or_default();
                    sel_text = get_prop(&sel, "Text").map(|v| var_to_string(&v)).unwrap_or_default();
                }
                return json!({
                    "active": true,
                    "host": "excel",
                    "docName": name,
                    "address": addr,
                    "writable": true,
                    "selectionText": sel_text.trim(),
                    "selectionLen": sel_text.trim().chars().count()
                });
            }
        }

        if let Some(ppt) = get_active_dispatch("PowerPoint.Application") {
            if let Ok(pres) = get_prop_obj(&ppt, "ActivePresentation") {
                let name = get_prop(&pres, "Name").map(|v| var_to_string(&v)).unwrap_or_default();
                let slides = get_prop_obj(&pres, "Slides")
                    .and_then(|s| get_prop(&s, "Count"))
                    .map(|v| var_to_i32(&v))
                    .unwrap_or(0);
                return json!({
                    "active": true,
                    "host": "powerpoint",
                    "docName": name,
                    "slides": slides,
                    "writable": true,
                    "selectionText": "",
                    "selectionLen": 0
                });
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
        if let Some(word) = get_active_dispatch("Word.Application") {
            let doc = get_prop_obj(&word, "ActiveDocument")?;
            let prot = get_prop(&doc, "ProtectionType").map(|v| var_to_i32(&v)).unwrap_or(-1);
            let (mode, _, reason) = protection_info(prot);
            if mode == "comments_only" {
                return Ok(json!({ "ok": false, "protected": true, "mode": mode, "reason": reason }));
            }

            let undo_rec = get_prop_obj(&word, "UndoRecord").ok();
            let mut undo_started = false;
            if let Some(ref ur) = undo_rec {
                if call_method(ur, "StartCustomRecord", vec![VARIANT::from(BSTR::from("WPS AI Kit: 修订替换"))]).is_ok() {
                    undo_started = true;
                }
            }

            let mut prev_track = false;
            let mut changed_track = false;
            if track_changes && mode != "revisions_only" {
                if let Ok(v) = get_prop(&doc, "TrackRevisions") {
                    prev_track = var_to_bool(&v);
                    if put_prop(&doc, "TrackRevisions", VARIANT::from(true)).is_ok() {
                        changed_track = true;
                    }
                }
            }

            let write_res = (|| -> Result<(), String> {
                let sel = get_prop_obj(&word, "Selection")?;
                let sel_raw = get_prop(&sel, "Text").map(|v| clean_word_text(&var_to_string(&v))).unwrap_or_default();
                if !sel_raw.is_empty() {
                    put_prop(&sel, "Text", VARIANT::from(BSTR::from(text)))
                } else {
                    let ps = get_prop_obj(&sel, "Paragraphs")?;
                    let p1 = call_method_obj(&ps, "Item", vec![VARIANT::from(1i32)])?;
                    let rng = get_prop_obj(&p1, "Range")?;
                    put_prop(&rng, "Text", VARIANT::from(BSTR::from(format!("{}\r", text))))
                }
            })();

            if changed_track {
                let _ = put_prop(&doc, "TrackRevisions", VARIANT::from(prev_track));
            }
            if undo_started {
                if let Some(ref ur) = undo_rec {
                    let _ = call_method(ur, "EndCustomRecord", Vec::new());
                }
            }

            return match write_res {
                Ok(()) => Ok(json!({ "ok": true, "host": "word", "tracked": track_changes })),
                Err(e) => {
                    let is_prot = prot != -1 || e.contains("protect") || e.contains("800A17FD") || e.contains("800A11FD");
                    Ok(json!({
                        "ok": false,
                        "protected": is_prot,
                        "mode": mode,
                        "reason": if is_prot && !reason.is_empty() { reason.to_string() } else { e }
                    }))
                }
            };
        }

        if let Some(excel) = get_active_dispatch("Excel.Application") {
            let sel = get_prop_obj(&excel, "Selection")?;
            put_prop(&sel, "Value2", VARIANT::from(BSTR::from(text)))?;
            return Ok(json!({ "ok": true, "host": "excel" }));
        }

        Err("未检测到正在运行的 Microsoft Word 或 Excel 活动文档".into())
    }

    pub fn office_add_comments(items: &[Value]) -> Result<Value, String> {
        let _com = ComScope::enter();
        let word = get_active_dispatch("Word.Application")
            .ok_or_else(|| "未检测到正在运行的 Microsoft Word".to_string())?;
        let doc = get_prop_obj(&word, "ActiveDocument")?;
        let comments = get_prop_obj(&doc, "Comments")?;
        let sel = get_prop_obj(&word, "Selection")?;
        let prot = get_prop(&doc, "ProtectionType").map(|v| var_to_i32(&v)).unwrap_or(-1);
        let (_, _, reason) = protection_info(prot);

        let undo_rec = get_prop_obj(&word, "UndoRecord").ok();
        let mut undo_started = false;
        if let Some(ref ur) = undo_rec {
            if call_method(ur, "StartCustomRecord", vec![VARIANT::from(BSTR::from("WPS AI Kit: 批量批注"))]).is_ok() {
                undo_started = true;
            }
        }

        let mut added = 0usize;
        let mut last_err = String::new();
        for it in items {
            let quote = it["quote"].as_str().unwrap_or("").trim();
            let issue = it["issue"].as_str().or_else(|| it["category"].as_str()).unwrap_or("审阅意见");
            let sugg = it["suggestion"].as_str().or_else(|| it["detail"].as_str()).unwrap_or("");
            let note = format!("【{}】\n建议：{}", issue, sugg);

            let mut target_rng = None;
            if !quote.is_empty() {
                if let Ok(content) = get_prop_obj(&doc, "Content") {
                    if let Ok(dup) = get_prop_obj(&content, "Duplicate") {
                        if let Ok(find) = get_prop_obj(&dup, "Find") {
                            let _ = call_method(&find, "ClearFormatting", Vec::new());
                            let short_q: String = quote.chars().take(100).collect();
                            let _ = put_prop(&find, "Text", VARIANT::from(BSTR::from(short_q)));
                            if let Ok(found_v) = call_method(&find, "Execute", Vec::new()) {
                                if var_to_bool(&found_v) {
                                    target_rng = Some(dup);
                                }
                            }
                        }
                    }
                }
            }
            let rng = match target_rng {
                Some(r) => r,
                None => match get_prop_obj(&sel, "Range") {
                    Ok(r) => r,
                    Err(e) => {
                        last_err = e;
                        continue;
                    }
                },
            };
            match call_method(&comments, "Add", vec![VARIANT::from(rng), VARIANT::from(BSTR::from(note))]) {
                Ok(_) => added += 1,
                Err(e) => last_err = e,
            }
        }

        if undo_started {
            if let Some(ref ur) = undo_rec {
                let _ = call_method(ur, "EndCustomRecord", Vec::new());
            }
        }

        if added == 0 && !last_err.is_empty() {
            return Ok(json!({
                "ok": false,
                "added": 0,
                "protected": prot != -1,
                "reason": if prot != -1 && !reason.is_empty() { reason.to_string() } else { last_err }
            }));
        }
        Ok(json!({ "ok": true, "added": added }))
    }

    pub fn office_audit_active_word() -> Result<Value, String> {
        let _com = ComScope::enter();
        let word = get_active_dispatch("Word.Application")
            .ok_or_else(|| "未检测到正在运行的 Microsoft Word".to_string())?;
        let doc = get_prop_obj(&word, "ActiveDocument")?;
        let title = get_prop(&doc, "Name").map(|v| var_to_string(&v)).unwrap_or_default();

        let mut paragraphs = Vec::new();
        if let Ok(ps) = get_prop_obj(&doc, "Paragraphs") {
            let count = get_prop(&ps, "Count").map(|v| var_to_i32(&v)).unwrap_or(0).min(600);
            for i in 1..=count {
                if let Ok(p) = call_method_obj(&ps, "Item", vec![VARIANT::from(i)]) {
                    if let Ok(rng) = get_prop_obj(&p, "Range") {
                        if let Ok(v) = get_prop(&rng, "Text") {
                            let t = clean_word_text(&var_to_string(&v));
                            if !t.is_empty() {
                                paragraphs.push(t);
                            }
                        }
                    }
                }
            }
        }

        let mut tables = Vec::new();
        if let Ok(ts) = get_prop_obj(&doc, "Tables") {
            let t_count = get_prop(&ts, "Count").map(|v| var_to_i32(&v)).unwrap_or(0).min(30);
            for ti in 1..=t_count {
                if let Ok(tbl) = call_method_obj(&ts, "Item", vec![VARIANT::from(ti)]) {
                    let r_max = get_prop_obj(&tbl, "Rows")
                        .and_then(|r| get_prop(&r, "Count"))
                        .map(|v| var_to_i32(&v))
                        .unwrap_or(0)
                        .min(60);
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
                    tables.push(rows);
                }
            }
        }

        let req = AuditReq {
            text: paragraphs.join("\n"),
            tables,
        };
        let mut res = run_deterministic_audit(&req);
        res["document"] = json!(title);
        res["docName"] = json!(title);
        Ok(res)
    }

    pub fn office_read_table(table_index: i32) -> Result<Value, String> {
        let _com = ComScope::enter();
        let word = get_active_dispatch("Word.Application")
            .ok_or_else(|| "未检测到正在运行的 Microsoft Word".to_string())?;
        let doc = get_prop_obj(&word, "ActiveDocument")?;
        let ts = get_prop_obj(&doc, "Tables")?;
        let total = get_prop(&ts, "Count").map(|v| var_to_i32(&v)).unwrap_or(0);
        if table_index < 1 || table_index > total {
            return Err(format!("表格序号超出范围，当前文档共 {} 个表格", total));
        }
        let tbl = call_method_obj(&ts, "Item", vec![VARIANT::from(table_index)])?;
        let r_max = get_prop_obj(&tbl, "Rows")
            .and_then(|r| get_prop(&r, "Count"))
            .map(|v| var_to_i32(&v))
            .unwrap_or(0)
            .min(50);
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
        Ok(json!({ "ok": true, "tableIndex": table_index, "totalTables": total, "rows": rows }))
    }

    pub fn office_excel_set_formula(cell: &str, formula: &str) -> Result<Value, String> {
        let _com = ComScope::enter();
        let excel = get_active_dispatch("Excel.Application")
            .ok_or_else(|| "未检测到正在运行的 Microsoft Excel".to_string())?;
        let sh = get_prop_obj(&excel, "ActiveSheet")?;
        let rng = call_method_obj(&sh, "Range", vec![VARIANT::from(BSTR::from(cell))])?;
        put_prop(&rng, "Formula", VARIANT::from(BSTR::from(formula)))?;
        Ok(json!({ "ok": true, "cell": cell, "formula": formula }))
    }
}

#[cfg(windows)]
pub use imp::*;

#[cfg(not(windows))]
pub fn office_status() -> Value { json!({ "active": false, "host": "none" }) }
#[cfg(not(windows))]
pub fn office_replace(_text: &str, _track: bool) -> Result<Value, String> { Err("Windows only".into()) }
#[cfg(not(windows))]
pub fn office_add_comments(_items: &[Value]) -> Result<Value, String> { Err("Windows only".into()) }
#[cfg(not(windows))]
pub fn office_audit_active_word() -> Result<Value, String> { Err("Windows only".into()) }
#[cfg(not(windows))]
pub fn office_read_table(_idx: i32) -> Result<Value, String> { Err("Windows only".into()) }
#[cfg(not(windows))]
pub fn office_excel_set_formula(_cell: &str, _formula: &str) -> Result<Value, String> { Err("Windows only".into()) }
