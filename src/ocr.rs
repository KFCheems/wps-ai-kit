use base64::Engine;
use serde_json::{json, Value};
use std::fs;
use std::path::{Path, PathBuf};

pub const ALLOWED_EXTS: &[&str] = &["png", "jpg", "jpeg", "bmp", "tif", "tiff", "webp"];

pub fn is_cjk(c: char) -> bool {
    matches!(c as u32, 0x3400..=0x9FFF | 0xFF00..=0xFFEF)
}

pub fn clean_cjk_spaces(s: &str) -> String {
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

pub enum ClipboardImageResult {
    TempFile(PathBuf, String),  // (path, source_kind) -> caller deletes temp file
    ExistingFile(PathBuf, String),
}

#[cfg(windows)]
pub fn read_clipboard_image() -> Result<ClipboardImageResult, String> {
    use windows::Win32::Foundation::{HANDLE, HGLOBAL};
    use windows::Win32::Graphics::Gdi::BITMAPINFOHEADER;
    use windows::Win32::System::DataExchange::{
        CloseClipboard, GetClipboardData, IsClipboardFormatAvailable, OpenClipboard,
    };
    use windows::Win32::System::Memory::{GlobalLock, GlobalSize, GlobalUnlock};
    use windows::Win32::UI::Shell::{DragQueryFileW, HDROP};

    const CF_DIB: u32 = 8;
    const CF_HDROP: u32 = 15;
    const CF_UNICODETEXT: u32 = 13;

    unsafe {
        if OpenClipboard(None).is_err() {
            return Err("无法打开剪贴板（可能正被其他程序占用）".into());
        }
        let result = (|| -> Result<ClipboardImageResult, String> {
            // 1) Direct screenshot / bitmap in clipboard (CF_DIB)
            if IsClipboardFormatAvailable(CF_DIB).is_ok() {
                let h: HANDLE = GetClipboardData(CF_DIB).map_err(|_| "读取剪贴板图像失败")?;
                let hg = HGLOBAL(h.0);
                let size = GlobalSize(hg);
                if size < std::mem::size_of::<BITMAPINFOHEADER>() {
                    return Err("剪贴板位图数据异常".into());
                }
                let ptr = GlobalLock(hg);
                if ptr.is_null() {
                    return Err("锁定剪贴板内存失败".into());
                }
                let dib = std::slice::from_raw_parts(ptr as *const u8, size).to_vec();
                let _ = GlobalUnlock(hg);

                let bih_size = u32::from_le_bytes([dib[0], dib[1], dib[2], dib[3]]) as usize;
                let bit_count = u16::from_le_bytes([dib[14], dib[15]]) as usize;
                let clr_used = u32::from_le_bytes([dib[32], dib[33], dib[34], dib[35]]) as usize;
                let palette_bytes = if bit_count <= 8 {
                    let entries = if clr_used > 0 { clr_used } else { 1usize << bit_count };
                    entries * 4
                } else {
                    clr_used * 4
                };
                let compression = u32::from_le_bytes([dib[16], dib[17], dib[18], dib[19]]);
                let mask_bytes = if bih_size == 40 && compression == 3 { 12 } else { 0 };
                let pixel_offset = (14 + bih_size + palette_bytes + mask_bytes) as u32;
                let file_size = (14 + dib.len()) as u32;

                let mut bmp = Vec::with_capacity(file_size as usize);
                bmp.extend_from_slice(b"BM");
                bmp.extend_from_slice(&file_size.to_le_bytes());
                bmp.extend_from_slice(&0u32.to_le_bytes());
                bmp.extend_from_slice(&pixel_offset.to_le_bytes());
                bmp.extend_from_slice(&dib);

                let mut rnd = [0u8; 4];
                let _ = getrandom::getrandom(&mut rnd);
                let tmp = std::env::temp_dir().join(format!(
                    "wpsaikit_clip_{:02x}{:02x}{:02x}{:02x}.bmp",
                    rnd[0], rnd[1], rnd[2], rnd[3]
                ));
                fs::write(&tmp, &bmp).map_err(|e| format!("写入临时位图失败: {}", e))?;
                return Ok(ClipboardImageResult::TempFile(tmp, "clipboard-image".into()));
            }

            // 2) Copied image file in Explorer (CF_HDROP)
            if IsClipboardFormatAvailable(CF_HDROP).is_ok() {
                if let Ok(h) = GetClipboardData(CF_HDROP) {
                    let hdrop = HDROP(h.0);
                    let count = DragQueryFileW(hdrop, 0xFFFF_FFFF, None);
                    for i in 0..count {
                        let len = DragQueryFileW(hdrop, i, None) as usize;
                        if len > 0 {
                            let mut buf = vec![0u16; len + 1];
                            DragQueryFileW(hdrop, i, Some(&mut buf));
                            let s = String::from_utf16_lossy(&buf[..len]);
                            let p = PathBuf::from(&s);
                            let ext = p.extension().and_then(|e| e.to_str()).unwrap_or("").to_ascii_lowercase();
                            if p.is_file() && ALLOWED_EXTS.contains(&ext.as_str()) {
                                return Ok(ClipboardImageResult::ExistingFile(p, "clipboard-file".into()));
                            }
                        }
                    }
                }
            }

            // 3) Copied image path text (CF_UNICODETEXT)
            if IsClipboardFormatAvailable(CF_UNICODETEXT).is_ok() {
                if let Ok(h) = GetClipboardData(CF_UNICODETEXT) {
                    let hg = HGLOBAL(h.0);
                    let ptr = GlobalLock(hg) as *const u16;
                    if !ptr.is_null() {
                        let mut len = 0usize;
                        while *ptr.add(len) != 0 && len < 4096 {
                            len += 1;
                        }
                        let s = String::from_utf16_lossy(std::slice::from_raw_parts(ptr, len));
                        let _ = GlobalUnlock(hg);
                        let trimmed = s.trim().trim_matches('"').trim_matches('\'');
                        let p = PathBuf::from(trimmed);
                        let ext = p.extension().and_then(|e| e.to_str()).unwrap_or("").to_ascii_lowercase();
                        if p.is_file() && ALLOWED_EXTS.contains(&ext.as_str()) {
                            return Ok(ClipboardImageResult::ExistingFile(p, "clipboard-path".into()));
                        }
                    }
                }
            }

            Err("剪贴板里没有截图或图片路径（可直接 Win+Shift+S 截图后再点）".into())
        })();
        let _ = CloseClipboard();
        result
    }
}

#[cfg(windows)]
pub fn ocr_file_native(path: &Path, source_kind: &str) -> Result<Value, String> {
    use windows::core::HSTRING;
    use windows::Globalization::Language;
    use windows::Graphics::Imaging::BitmapDecoder;
    use windows::Media::Ocr::OcrEngine;
    use windows::Storage::{FileAccessMode, StorageFile};
    use windows::Win32::System::Com::{CoInitializeEx, COINIT_MULTITHREADED};

    let abs = fs::canonicalize(path).unwrap_or_else(|_| path.to_path_buf());
    // Strip \\?\ prefix because StorageFile::GetFileFromPathAsync dislikes verbatim prefix
    let clean_str = abs.to_string_lossy().to_string();
    let win_path = clean_str.strip_prefix("\\\\?\\").unwrap_or(&clean_str);

    unsafe {
        let _ = CoInitializeEx(None, COINIT_MULTITHREADED);
    }

    let hpath = HSTRING::from(win_path);
    let file = StorageFile::GetFileFromPathAsync(&hpath)
        .map_err(|e| format!("打开图片失败: {}", e))?
        .get()
        .map_err(|e| format!("读取图片句柄失败: {}", e))?;

    let stream = file
        .OpenAsync(FileAccessMode::Read)
        .map_err(|e| format!("打开文件流失败: {}", e))?
        .get()
        .map_err(|e| format!("文件流就绪失败: {}", e))?;

    let decoder = BitmapDecoder::CreateAsync(&stream)
        .map_err(|e| format!("创建解码器失败: {}", e))?
        .get()
        .map_err(|e| format!("图像解码失败: {}", e))?;

    let bitmap = decoder
        .GetSoftwareBitmapAsync()
        .map_err(|e| format!("获取位图失败: {}", e))?
        .get()
        .map_err(|e| format!("位图转换失败: {}", e))?;

    let engine = OcrEngine::TryCreateFromUserProfileLanguages()
        .or_else(|_| {
            let lang = Language::CreateLanguage(&HSTRING::from("zh-Hans-CN"))?;
            OcrEngine::TryCreateFromLanguage(&lang)
        })
        .map_err(|_| "本机未安装可用的 Windows OCR 语言包".to_string())?;

    let lang_tag = engine
        .RecognizerLanguage()
        .and_then(|l| l.LanguageTag())
        .map(|s| s.to_string())
        .unwrap_or_default();

    let res = engine
        .RecognizeAsync(&bitmap)
        .map_err(|e| format!("启动 OCR 失败: {}", e))?
        .get()
        .map_err(|e| format!("OCR 识别失败: {}", e))?;

    let ocr_lines = res.Lines().map_err(|e| format!("读取识别行失败: {}", e))?;
    let mut lines = Vec::new();
    for line in ocr_lines {
        if let Ok(t) = line.Text() {
            lines.push(clean_cjk_spaces(&t.to_string()));
        }
    }
    let text = lines.join("\n");
    Ok(json!({
        "lines": lines,
        "text": text,
        "source": source_kind,
        "lang": lang_tag,
        "engine": "native-winrt"
    }))
}

#[cfg(windows)]
pub fn ocr_clipboard_native() -> Result<Value, String> {
    match read_clipboard_image()? {
        ClipboardImageResult::TempFile(p, src) => {
            let r = ocr_file_native(&p, &src);
            let _ = fs::remove_file(&p);
            r
        }
        ClipboardImageResult::ExistingFile(p, src) => ocr_file_native(&p, &src),
    }
}

#[cfg(windows)]
pub fn clipboard_image_as_data_url() -> Result<(String, String), String> {
    let (path, is_tmp, src) = match read_clipboard_image()? {
        ClipboardImageResult::TempFile(p, s) => (p, true, s),
        ClipboardImageResult::ExistingFile(p, s) => (p, false, s),
    };
    let bytes = fs::read(&path).map_err(|e| format!("读取图像字节失败: {}", e))?;
    let ext = path
        .extension()
        .and_then(|e| e.to_str())
        .unwrap_or("png")
        .to_ascii_lowercase();
    if is_tmp {
        let _ = fs::remove_file(&path);
    }
    let mime = match ext.as_str() {
        "jpg" | "jpeg" => "image/jpeg",
        "bmp" => "image/bmp",
        "webp" => "image/webp",
        _ => "image/png",
    };
    let b64 = base64::engine::general_purpose::STANDARD.encode(&bytes);
    Ok((format!("data:{};base64,{}", mime, b64), src))
}

#[cfg(not(windows))]
pub fn ocr_file_native(_path: &Path, _source_kind: &str) -> Result<Value, String> {
    Err("Windows WinRT OCR only".into())
}

#[cfg(not(windows))]
pub fn ocr_clipboard_native() -> Result<Value, String> {
    Err("Windows WinRT OCR only".into())
}

#[cfg(not(windows))]
pub fn clipboard_image_as_data_url() -> Result<(String, String), String> {
    Err("Windows clipboard only".into())
}
