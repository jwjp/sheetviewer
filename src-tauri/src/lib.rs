use std::{
    path::{Path, PathBuf},
    sync::Mutex,
};

use tauri::{ipc::Response, Manager, State};
use tauri_plugin_updater::{Update, UpdaterExt};

const MAX_FILE_BYTES: u64 = 30 * 1024 * 1024;
const SUPPORTED_EXTENSIONS: &[&str] = &[
    "csv", "tsv", "txt", "xlsx", "xls", "xlsm", "xlsb", "ods", "cell",
];

struct StartupFile(Option<PathBuf>);
struct ReadyUpdate(Mutex<Option<(Update, Vec<u8>)>>);

fn supported_file(path: &Path) -> bool {
    path.extension()
        .and_then(|extension| extension.to_str())
        .is_some_and(|extension| {
            SUPPORTED_EXTENSIONS
                .iter()
                .any(|item| extension.eq_ignore_ascii_case(item))
        })
}

fn allowed_external_link(url: &str) -> bool {
    let url = url.trim();
    if url.len() > 2048 || url.chars().any(|ch| ch.is_control()) {
        return false;
    }
    let rest = url
        .strip_prefix("https://")
        .or_else(|| url.strip_prefix("http://"))
        .or_else(|| url.strip_prefix("mailto:"));
    matches!(rest, Some(rest) if !rest.is_empty())
}

#[tauri::command]
fn open_link(url: String) -> Result<(), String> {
    let url = url.trim().to_string();
    if !allowed_external_link(&url) {
        return Err("Only web and email links can be opened".into());
    }
    #[cfg(windows)]
    {
        std::process::Command::new("rundll32")
            .args(["url.dll,FileProtocolHandler", &url])
            .spawn()
            .map_err(|error| error.to_string())?;
        return Ok(());
    }
    #[cfg(not(windows))]
    {
        let _ = url;
        Err("Opening links is only available in the Windows app".into())
    }
}

#[tauri::command]
fn startup_file_name(state: State<'_, StartupFile>) -> Option<String> {
    state
        .0
        .as_ref()?
        .file_name()
        .map(|name| name.to_string_lossy().into_owned())
}

#[tauri::command(async)]
fn read_startup_file(state: State<'_, StartupFile>) -> Result<Response, String> {
    let path = state.0.as_ref().ok_or("No file was passed to the app")?;
    let size = std::fs::metadata(path)
        .map_err(|error| error.to_string())?
        .len();
    if size > MAX_FILE_BYTES {
        return Err("The file exceeds the 30 MB limit".into());
    }
    let bytes = std::fs::read(path).map_err(|error| error.to_string())?;
    Ok(Response::new(bytes))
}

#[tauri::command]
async fn prepare_update(app: tauri::AppHandle) -> Result<Option<String>, String> {
    let updater = app.updater().map_err(|error| error.to_string())?;
    let Some(update) = updater.check().await.map_err(|error| error.to_string())? else {
        return Ok(None);
    };

    let bytes = update
        .download(|_, _| {}, || {})
        .await
        .map_err(|error| error.to_string())?;
    let version = update.version.clone();
    let ready = app.state::<ReadyUpdate>();
    *ready.0.lock().map_err(|error| error.to_string())? = Some((update, bytes));
    Ok(Some(version))
}

fn export_name(name: &str) -> String {
    let cleaned: String = name
        .chars()
        .map(|ch| {
            if "<>:\"/\\|?*".contains(ch) || ch.is_control() {
                '_'
            } else {
                ch
            }
        })
        .take(120)
        .collect();
    if cleaned.trim_matches('_').is_empty() {
        "sheet.csv".to_string()
    } else {
        cleaned
    }
}

#[tauri::command]
fn save_text_file(default_name: String, contents: String) -> Result<bool, String> {
    if contents.len() > 32 * 1024 * 1024 {
        return Err("The export is too large to save".into());
    }
    let name = export_name(&default_name);
    let Some(path) = rfd::FileDialog::new()
        .set_title("Export displayed values")
        .set_file_name(name)
        .add_filter("CSV", &["csv"])
        .save_file()
    else {
        return Ok(false);
    };
    std::fs::write(path, contents.as_bytes()).map_err(|error| error.to_string())?;
    Ok(true)
}

#[tauri::command]
fn install_update(state: State<'_, ReadyUpdate>) -> Result<(), String> {
    let mut ready = state.0.lock().map_err(|error| error.to_string())?;
    let (update, bytes) = ready.as_ref().ok_or("No update has been downloaded")?;
    update.install(bytes).map_err(|error| error.to_string())?;
    *ready = None;
    Ok(())
}

#[cfg_attr(mobile, tauri::mobile_entry_point)]
pub fn run() {
    let startup_file = std::env::args_os()
        .skip(1)
        .map(PathBuf::from)
        .find(|path| supported_file(path));
    tauri::Builder::default()
        .manage(StartupFile(startup_file))
        .manage(ReadyUpdate(Mutex::new(None)))
        .plugin(tauri_plugin_updater::Builder::new().build())
        .invoke_handler(tauri::generate_handler![
            startup_file_name,
            read_startup_file,
            prepare_update,
            install_update,
            open_link,
            save_text_file
        ])
        .run(tauri::generate_context!())
        .expect("failed to run Sheetview");
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn startup_files_are_limited_to_known_extensions() {
        for name in ["a.csv", "표.CELL", "C:\\data\\book.v2.XlSx"] {
            assert!(supported_file(Path::new(name)), "{name}");
        }
        for name in ["a.exe", "csv", "a.csv.lnk", "a.", ""] {
            assert!(!supported_file(Path::new(name)), "{name}");
        }
    }

    #[test]
    fn only_web_and_email_links_reach_the_system_handler() {
        for url in [
            "https://example.com/a?b=1",
            "http://example.com",
            "mailto:a@example.com",
        ] {
            assert!(allowed_external_link(url), "{url}");
        }
        for url in [
            "file:///C:/Windows/System32/calc.exe",
            "C:\\Windows\\System32\\calc.exe",
            "javascript:alert(1)",
            "ms-settings:",
            "\\\\server\\share",
            "https://",
            "https://example.com/\r\nnext",
            "",
        ] {
            assert!(!allowed_external_link(url), "{url}");
        }
        assert!(!allowed_external_link(&format!(
            "https://{}",
            "a".repeat(2048)
        )));
    }

    #[test]
    fn export_names_cannot_leave_the_chosen_folder() {
        assert_eq!(export_name("매출-Sheet1.csv"), "매출-Sheet1.csv");
        assert_eq!(export_name("..\\..\\a/b:c.csv"), ".._.._a_b_c.csv");
        assert_eq!(export_name("///"), "sheet.csv");
        assert_eq!(export_name(""), "sheet.csv");
        assert_eq!(export_name(&"가".repeat(500)).chars().count(), 120);
    }
}
