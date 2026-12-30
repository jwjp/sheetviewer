#[cfg(windows)]
mod drops;
mod reopen;

use std::{
    io::Write,
    path::{Path, PathBuf},
    sync::Mutex,
};

use reopen::{OpenDocuments, REOPEN};
use tauri::{ipc::Response, Manager, State};
use tauri_plugin_updater::{Update, UpdaterExt};

const MAX_FILE_BYTES: u64 = 30 * 1024 * 1024;
const MAX_EXPORT_BYTES: u64 = 512 * 1024 * 1024;
const MAX_RECENT: usize = 8;
const SUPPORTED_EXTENSIONS: &[&str] = &[
    "csv", "tsv", "txt", "xlsx", "xls", "xlsm", "xlsb", "ods", "cell",
];

struct StartupFile(Mutex<Option<PathBuf>>);
type OpenFiles = OpenDocuments<PathBuf>;
struct ReadyUpdate(Mutex<Option<(Update, Vec<u8>)>>);
struct PickedBytes(Mutex<Option<Vec<u8>>>);
// An export is written next to its destination and renamed when it is complete,
// so a failed export leaves an existing file as it was.
struct TextExport {
    file: std::fs::File,
    partial: PathBuf,
    path: PathBuf,
    bytes: u64,
}

impl TextExport {
    fn create(path: PathBuf) -> Result<Self, String> {
        let name = path.file_name().ok_or("The export needs a file name")?;
        let mut partial_name = name.to_os_string();
        partial_name.push(format!(".{}.part", std::process::id()));
        let partial = path.with_file_name(partial_name);
        let file = std::fs::File::create(&partial).map_err(|error| error.to_string())?;
        Ok(Self {
            file,
            partial,
            path,
            bytes: 0,
        })
    }

    fn finish(self) -> Result<(), String> {
        let Self {
            file,
            partial,
            path,
            ..
        } = self;
        let result = file.sync_all().and_then(|()| {
            drop(file);
            std::fs::rename(&partial, &path)
        });
        if result.is_err() {
            let _ = std::fs::remove_file(&partial);
        }
        result.map_err(|error| error.to_string())
    }

    fn cancel(self) {
        drop(self.file);
        let _ = std::fs::remove_file(self.partial);
    }
}
struct ActiveExport(Mutex<Option<TextExport>>);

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

impl StartupFile {
    fn get(&self) -> Option<PathBuf> {
        self.0
            .lock()
            .unwrap_or_else(|error| error.into_inner())
            .clone()
    }
}

#[tauri::command]
fn startup_file_name(state: State<'_, StartupFile>) -> Option<String> {
    state
        .get()?
        .file_name()
        .map(|name| name.to_string_lossy().into_owned())
}

fn read_limited(path: &Path) -> Result<Vec<u8>, String> {
    let size = std::fs::metadata(path)
        .map_err(|error| error.to_string())?
        .len();
    if size > MAX_FILE_BYTES {
        return Err("The file exceeds the 30 MB limit".into());
    }
    std::fs::read(path).map_err(|error| error.to_string())
}

#[tauri::command]
fn set_window_title(window: tauri::WebviewWindow, name: String) -> Result<(), String> {
    window
        .set_title(&window_title(&name))
        .map_err(|error| error.to_string())
}

fn window_title(name: &str) -> String {
    let name: String = name.chars().filter(|ch| !ch.is_control()).take(200).collect();
    format!("{name} — Sheetview")
}

#[tauri::command(async)]
fn read_startup_file(
    state: State<'_, StartupFile>,
    open: State<'_, OpenFiles>,
) -> Result<Response, String> {
    let path = state.get().ok_or("No file was passed to the app")?;
    let bytes = read_limited(&path)?;
    let _ = open.set(&path);
    Ok(Response::new(bytes))
}

#[tauri::command]
async fn prepare_update(app: tauri::AppHandle) -> Result<Option<String>, String> {
    let updater = app
        .updater_builder()
        .installer_arg(REOPEN)
        .build()
        .map_err(|error| error.to_string())?;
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

fn recent_store_path() -> Option<PathBuf> {
    let base = std::env::var_os("APPDATA").map(PathBuf::from).or_else(|| {
        std::env::var_os("HOME")
            .map(|home| PathBuf::from(home).join("AppData").join("Roaming"))
    });
    base.map(|dir| dir.join("Sheetview").join("recent.json"))
}

fn load_recent(path: &Path) -> Vec<(String, String)> {
    let Ok(text) = std::fs::read_to_string(path) else {
        return Vec::new();
    };
    let Ok(value) = serde_json::from_str::<serde_json::Value>(&text) else {
        return Vec::new();
    };
    value
        .as_array()
        .map(|items| {
            items
                .iter()
                .filter_map(|item| {
                    Some((
                        item.get("path")?.as_str()?.to_string(),
                        item.get("name")?.as_str()?.to_string(),
                    ))
                })
                .collect()
        })
        .unwrap_or_default()
}

fn same_recent_file(stored: &str, candidate: &Path) -> bool {
    let Ok(stored_path) = std::fs::canonicalize(stored) else {
        return false;
    };
    let Ok(candidate_path) = std::fs::canonicalize(candidate) else {
        return false;
    };
    stored_path == candidate_path
}

/// Every window is a process of its own, and an update opens several at once.
/// They take turns, and readers never see half a list.
fn remember_recent_at(store: &Path, file: &Path) -> Result<(), String> {
    if !supported_file(file) {
        return Err("Unsupported file".into());
    }
    if let Some(parent) = store.parent() {
        std::fs::create_dir_all(parent).map_err(|error| error.to_string())?;
    }
    let turn = std::fs::File::create(store.with_extension("lock"))
        .map_err(|error| error.to_string())?;
    turn.lock().map_err(|error| error.to_string())?;
    let canonical = std::fs::canonicalize(file).map_err(|error| error.to_string())?;
    let name = canonical
        .file_name()
        .map(|item| item.to_string_lossy().into_owned())
        .unwrap_or_else(|| "sheet".to_string());
    let canonical_text = canonical.to_string_lossy().into_owned();
    let mut entries = load_recent(store);
    entries.retain(|(path, _)| path != &canonical_text && !same_recent_file(path, &canonical));
    entries.insert(0, (canonical_text, name));
    entries.truncate(MAX_RECENT);
    let json = serde_json::Value::Array(
        entries
            .into_iter()
            .map(|(path, name)| serde_json::json!({ "path": path, "name": name }))
            .collect(),
    );
    let draft = store.with_extension("new");
    std::fs::write(&draft, serde_json::to_string_pretty(&json).unwrap_or_else(|_| "[]".into()))
        .and_then(|()| std::fs::rename(&draft, store))
        .map_err(|error| error.to_string())
}

fn recent_file_bytes(store: &Path, requested: &Path) -> Result<Vec<u8>, String> {
    if !supported_file(requested) {
        return Err("Unsupported file".into());
    }
    let entries = load_recent(store);
    if !entries
        .iter()
        .any(|(path, _)| same_recent_file(path, requested))
    {
        return Err("That file is not in the recent list".into());
    }
    read_limited(requested)
}

fn append_export(file: &mut std::fs::File, written: &mut u64, chunk: &str) -> Result<(), String> {
    let next = written.saturating_add(chunk.len() as u64);
    if next > MAX_EXPORT_BYTES {
        return Err("The export is too large to save".into());
    }
    file.write_all(chunk.as_bytes())
        .map_err(|error| error.to_string())?;
    *written = next;
    Ok(())
}

#[tauri::command]
fn startup_file_path(state: State<'_, StartupFile>) -> Option<String> {
    state.get().map(|path| path.to_string_lossy().into_owned())
}

#[tauri::command]
fn clear_recent_files() -> Result<(), String> {
    let store = recent_store_path().ok_or("Recent files are unavailable")?;
    match std::fs::remove_file(store) {
        Err(error) if error.kind() != std::io::ErrorKind::NotFound => Err(error.to_string()),
        _ => Ok(()),
    }
}

#[tauri::command(async)]
fn read_recent_file(path: String, open: State<'_, OpenFiles>) -> Result<Response, String> {
    let store = recent_store_path().ok_or("Recent files are unavailable")?;
    let bytes = recent_file_bytes(&store, Path::new(&path))?;
    let _ = open.set(&PathBuf::from(path));
    Ok(Response::new(bytes))
}

#[tauri::command]
fn pick_spreadsheet(
    state: State<'_, PickedBytes>,
    open: State<'_, OpenFiles>,
) -> Result<Option<serde_json::Value>, String> {
    let Some(path) = rfd::FileDialog::new()
        .set_title("Open spreadsheet")
        .add_filter(
            "Spreadsheets",
            &["csv", "tsv", "txt", "xlsx", "xls", "xlsm", "xlsb", "ods", "cell"],
        )
        .pick_file()
    else {
        return Ok(None);
    };
    if !supported_file(&path) {
        return Err(
            "Supported files: CSV, TSV, TXT, XLSX, XLS, XLSM, XLSB, ODS, and CELL.".into(),
        );
    }
    let bytes = read_limited(&path)?;
    let _ = open.set(&path);
    if let Some(store) = recent_store_path() {
        let _ = remember_recent_at(&store, &path);
    }
    let name = path
        .file_name()
        .map(|item| item.to_string_lossy().into_owned())
        .unwrap_or_else(|| "sheet".to_string());
    *state.0.lock().map_err(|error| error.to_string())? = Some(bytes);
    Ok(Some(serde_json::json!({
        "name": name,
        "path": path.to_string_lossy(),
    })))
}

#[tauri::command(async)]
fn take_picked_file(state: State<'_, PickedBytes>) -> Result<Response, String> {
    let bytes = state
        .0
        .lock()
        .map_err(|error| error.to_string())?
        .take()
        .ok_or("No file has been chosen")?;
    Ok(Response::new(bytes))
}

#[tauri::command]
fn begin_text_export(
    default_name: String,
    state: State<'_, ActiveExport>,
) -> Result<bool, String> {
    let name = export_name(&default_name);
    let Some(path) = rfd::FileDialog::new()
        .set_title("Export displayed values")
        .set_file_name(name)
        .add_filter("CSV", &["csv"])
        .save_file()
    else {
        return Ok(false);
    };
    let mut active = state.0.lock().map_err(|error| error.to_string())?;
    if let Some(unfinished) = active.take() {
        unfinished.cancel();
    }
    *active = Some(TextExport::create(path)?);
    Ok(true)
}

#[tauri::command(async)]
fn write_text_export(chunk: String, state: State<'_, ActiveExport>) -> Result<(), String> {
    let mut guard = state.0.lock().map_err(|error| error.to_string())?;
    let export = guard.as_mut().ok_or("No export is open")?;
    append_export(&mut export.file, &mut export.bytes, &chunk)
}

#[tauri::command(async)]
fn finish_text_export(state: State<'_, ActiveExport>) -> Result<(), String> {
    let mut guard = state.0.lock().map_err(|error| error.to_string())?;
    guard.take().ok_or("No export is open")?.finish()
}

#[tauri::command]
fn cancel_text_export(state: State<'_, ActiveExport>) -> Result<(), String> {
    let mut guard = state.0.lock().map_err(|error| error.to_string())?;
    if let Some(export) = guard.take() {
        export.cancel();
    }
    Ok(())
}

#[tauri::command]
fn install_update(
    state: State<'_, ReadyUpdate>,
    open: State<'_, OpenFiles>,
) -> Result<(), String> {
    let mut ready = state.0.lock().map_err(|error| error.to_string())?;
    let (update, bytes) = ready.as_ref().ok_or("No update has been downloaded")?;
    // Not being able to open the documents again is no reason to refuse the update.
    let _ = open.keep_for_update();
    // This only returns when the installer could not be started.
    update.install(bytes).map_err(|error| {
        open.forget_update();
        error.to_string()
    })?;
    *ready = None;
    Ok(())
}

/// A dropped file is listed like one that was picked.
fn dropped_file(open: &OpenFiles, path: &Path) -> Option<String> {
    if !supported_file(path) || !path.is_file() {
        return None;
    }
    remember_recent_at(&recent_store_path()?, path).ok()?;
    let _ = open.set(&path.to_path_buf());
    Some(path.to_string_lossy().into_owned())
}

#[cfg_attr(mobile, tauri::mobile_entry_point)]
pub fn run() {
    let startup_file = std::env::args_os()
        .skip(1)
        .map(PathBuf::from)
        .find(|path| supported_file(path))
        .map(|path| std::path::absolute(&path).unwrap_or(path));
    tauri::Builder::default()
        .manage(StartupFile(Mutex::new(startup_file)))
        .manage(ReadyUpdate(Mutex::new(None)))
        .manage(PickedBytes(Mutex::new(None)))
        .manage(ActiveExport(Mutex::new(None)))
        .plugin(tauri_plugin_updater::Builder::new().build())
        .setup(|app| {
            let open = OpenFiles::new(app.path().app_config_dir().ok());
            let startup = app.state::<StartupFile>();
            if let Some(path) = open.after_update(|path| path.is_file()) {
                *startup.0.lock().unwrap_or_else(|error| error.into_inner()) = Some(path);
            }
            if let (Some(path), Some(store)) = (startup.get(), recent_store_path()) {
                let _ = remember_recent_at(&store, &path);
            }
            app.manage(open);
            #[cfg(windows)]
            for window in app.webview_windows().values() {
                drops::listen(window, |window, path| {
                    dropped_file(&window.state::<OpenFiles>(), path)
                })?;
            }
            Ok(())
        })
        .invoke_handler(tauri::generate_handler![
            startup_file_name,
            startup_file_path,
            read_startup_file,
            prepare_update,
            install_update,
            open_link,
            set_window_title,
            clear_recent_files,
            read_recent_file,
            pick_spreadsheet,
            take_picked_file,
            begin_text_export,
            write_text_export,
            finish_text_export,
            cancel_text_export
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

    #[test]
    fn recent_files_can_be_read_only_after_the_app_records_them() {
        let dir = std::env::temp_dir().join(format!(
            "sheetview-recent-{}-{}",
            std::process::id(),
            "store"
        ));
        let _ = std::fs::remove_dir_all(&dir);
        std::fs::create_dir_all(&dir).unwrap();
        let kept = dir.join("kept.csv");
        let other = dir.join("other.csv");
        std::fs::write(&kept, "a,b\n").unwrap();
        std::fs::write(&other, "c,d\n").unwrap();
        let store = dir.join("recent.json");
        remember_recent_at(&store, &kept).unwrap();
        assert_eq!(recent_file_bytes(&store, &kept).unwrap(), b"a,b\n");
        assert!(recent_file_bytes(&store, &other).is_err());
        let _ = std::fs::remove_dir_all(&dir);
    }

    #[test]
    fn an_export_replaces_the_old_file_only_when_it_is_complete() {
        let dir = std::env::temp_dir().join(format!("sheetview-replace-{}", std::process::id()));
        let _ = std::fs::remove_dir_all(&dir);
        std::fs::create_dir_all(&dir).unwrap();
        let path = dir.join("out.csv");
        std::fs::write(&path, "old").unwrap();

        let mut export = TextExport::create(path.clone()).unwrap();
        append_export(&mut export.file, &mut export.bytes, "half").unwrap();
        export.cancel();
        assert_eq!(std::fs::read_to_string(&path).unwrap(), "old");

        let mut export = TextExport::create(path.clone()).unwrap();
        append_export(&mut export.file, &mut export.bytes, "new").unwrap();
        export.finish().unwrap();
        assert_eq!(std::fs::read_to_string(&path).unwrap(), "new");
        assert_eq!(std::fs::read_dir(&dir).unwrap().count(), 1);
        let _ = std::fs::remove_dir_all(&dir);
    }

    #[test]
    fn window_titles_drop_control_characters() {
        assert_eq!(window_title("매출\n.xlsx"), "매출.xlsx — Sheetview");
    }

    #[test]
    fn export_chunks_stop_at_the_size_cap() {
        let dir = std::env::temp_dir().join(format!("sheetview-export-{}", std::process::id()));
        let _ = std::fs::remove_dir_all(&dir);
        std::fs::create_dir_all(&dir).unwrap();
        let path = dir.join("out.csv");
        let mut file = std::fs::File::create(&path).unwrap();
        let mut written = 0;
        append_export(&mut file, &mut written, "a,b\r\n").unwrap();
        assert_eq!(written, 5);
        written = MAX_EXPORT_BYTES;
        assert!(append_export(&mut file, &mut written, "x").is_err());
        let _ = std::fs::remove_dir_all(&dir);
    }
}
