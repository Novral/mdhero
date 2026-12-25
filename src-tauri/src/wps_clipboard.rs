#[tauri::command]
pub async fn add_wps_document(
    window: tauri::WebviewWindow,
    marker: String,
    body: String,
) -> Result<(), String> {
    #[cfg(windows)]
    {
        let hwnd = window.hwnd().map_err(|err| err.to_string())?.0 as usize;
        tauri::async_runtime::spawn_blocking(move || native::publish(hwnd, &marker, &body))
            .await
            .map_err(|err| err.to_string())?
            .map_err(|err| err.to_string())?;
    }
    #[cfg(not(windows))]
    let _ = (window, marker, body);
    Ok(())
}

#[cfg(windows)]
mod native {
    use std::io::{self, Cursor, Write};
    use std::time::Duration;
    use windows_sys::Win32::{
        Foundation::{GlobalFree, HGLOBAL, HWND},
        System::{DataExchange::*, Memory::*},
    };
    use zip::{write::SimpleFileOptions, CompressionMethod, ZipWriter};

    // WPS Writer consumes an in-memory DOCX in its native clipboard format.
    fn document(body: &str) -> io::Result<Vec<u8>> {
        let mut zip = ZipWriter::new(Cursor::new(Vec::new()));
        let options = SimpleFileOptions::default().compression_method(CompressionMethod::Stored);
        zip.start_file("[Content_Types].xml", options)?;
        zip.write_all(br#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
          <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
          <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
        </Types>"#)?;
        zip.start_file("_rels/.rels", options)?;
        zip.write_all(br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
          <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
        </Relationships>"#)?;
        zip.start_file("word/document.xml", options)?;
        write!(
            zip,
            r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><w:body>{body}</w:body></w:document>"#
        )?;
        Ok(zip.finish()?.into_inner())
    }

    struct Clipboard;

    impl Drop for Clipboard {
        fn drop(&mut self) {
            unsafe { CloseClipboard() };
        }
    }

    // Keep ownership until SetClipboardData succeeds, including on early exits.
    struct Block(HGLOBAL);

    impl Drop for Block {
        fn drop(&mut self) {
            unsafe { GlobalFree(self.0) };
        }
    }

    impl Block {
        fn new(bytes: &[u8]) -> io::Result<Self> {
            unsafe {
                let handle = GlobalAlloc(GMEM_MOVEABLE | GMEM_ZEROINIT, bytes.len());
                if handle.is_null() {
                    return Err(io::Error::last_os_error());
                }
                let block = Self(handle);
                let dst = GlobalLock(handle);
                if dst.is_null() {
                    return Err(io::Error::last_os_error());
                }
                std::ptr::copy_nonoverlapping(bytes.as_ptr(), dst.cast(), bytes.len());
                GlobalUnlock(handle);
                Ok(block)
            }
        }

        fn set(self, format: u32) -> io::Result<()> {
            if unsafe { SetClipboardData(format, self.0) }.is_null() {
                return Err(io::Error::last_os_error());
            }
            std::mem::forget(self);
            Ok(())
        }
    }

    impl Clipboard {
        // Only used for WebView's HGLOBAL-backed HTML and Unicode text.
        fn read(&self, format: u32) -> Option<Vec<u8>> {
            unsafe {
                let handle = GetClipboardData(format);
                if handle.is_null() {
                    return None;
                }
                let size = GlobalSize(handle);
                if size == 0 || size > isize::MAX as usize {
                    return None;
                }
                let src = GlobalLock(handle);
                if src.is_null() {
                    return None;
                }
                let bytes = std::slice::from_raw_parts(src.cast(), size).to_vec();
                GlobalUnlock(handle);
                Some(bytes)
            }
        }
    }

    pub(super) fn publish(hwnd: usize, marker: &str, body: &str) -> io::Result<()> {
        const UNICODE_TEXT: u32 = 13;
        if !marker.starts_with("<!--mdhero-") || marker.len() != 50 {
            return Err(io::Error::other("Invalid copy marker"));
        }
        let html_format = unsafe { RegisterClipboardFormatA(c"HTML Format".as_ptr().cast()) };
        let wps_format =
            unsafe { RegisterClipboardFormatA(c"Kingsoft WPS 9.0 Format".as_ptr().cast()) };
        if html_format == 0 || wps_format == 0 {
            return Err(io::Error::last_os_error());
        }
        let wps = Block::new(&document(body)?)?;
        for attempt in 0..8 {
            if attempt > 0 {
                std::thread::sleep(Duration::from_millis(10));
            }
            if unsafe { OpenClipboard(hwnd as HWND) } == 0 {
                continue;
            }
            let clipboard = Clipboard;
            let Some(html) = clipboard.read(html_format) else {
                continue;
            };
            // A newer copy must win, even if this IPC arrived out of order.
            if !html
                .windows(marker.len())
                .any(|part| part == marker.as_bytes())
            {
                continue;
            }
            let Some(text) = clipboard.read(UNICODE_TEXT) else {
                continue;
            };
            // OLE clients ignore formats appended to a WebView data object.
            // Republish its exact CF_HTML (including byte offsets) and text.
            let html = Block::new(&html)?;
            let text = Block::new(&text)?;
            if unsafe { EmptyClipboard() } == 0 {
                return Err(io::Error::last_os_error());
            }
            let html_result = html.set(html_format);
            let text_result = text.set(UNICODE_TEXT);
            return html_result.and(text_result).and(wps.set(wps_format));
        }
        Ok(())
    }
}
