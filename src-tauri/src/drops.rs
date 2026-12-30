//! Tells where a dropped file is.
//!
//! A page sees what is in a dropped file but not where it is, so it hands the
//! file to WebView2, which knows. The page cannot make up a file with a path.

use std::path::{Path, PathBuf};

use tauri::WebviewWindow;
use webview2_com::{
    take_pwstr, Microsoft::Web::WebView2::Win32::*, WebMessageReceivedEventHandler,
};
use windows_core::{Interface, PWSTR};

fn path_of(objects: &ICoreWebView2ObjectCollectionView) -> windows_core::Result<PathBuf> {
    unsafe {
        let file: ICoreWebView2File = objects.GetValueAtIndex(0)?.cast()?;
        let mut path = PWSTR::null();
        file.Path(&mut path)?;
        Ok(PathBuf::from(take_pwstr(path)))
    }
}

/// `answer` turns a path into what the page is told in a "shelldrop" event.
/// Files out of an archive or a mail have no path, and the page is told null.
pub fn listen<T: serde::Serialize>(
    window: &WebviewWindow,
    answer: impl Fn(&WebviewWindow, &Path) -> Option<T> + Send + 'static,
) -> tauri::Result<()> {
    let page = window.clone();
    let received = move |args: Option<ICoreWebView2WebMessageReceivedEventArgs>| {
        let Some(args) = args else { return Ok(()) };
        let args: ICoreWebView2WebMessageReceivedEventArgs2 = args.cast()?;
        // Other messages come without objects.
        let Ok(objects) = (unsafe { args.AdditionalObjects() }) else {
            return Ok(());
        };
        let known = path_of(&objects)
            .ok()
            .filter(|path| path.is_absolute())
            .and_then(|path| answer(&page, &path));
        let detail = serde_json::to_string(&known).unwrap_or_else(|_| "null".into());
        let _ = page.eval(format!(
            "dispatchEvent(new CustomEvent('shelldrop', {{ detail: {detail} }}))"
        ));
        Ok(())
    };
    window.with_webview(move |webview| unsafe {
        let handler =
            WebMessageReceivedEventHandler::create(Box::new(move |_, args| received(args)));
        if let Ok(webview) = webview.controller().CoreWebView2() {
            let _ = webview.add_WebMessageReceived(&handler, &mut 0);
        }
    })
}
