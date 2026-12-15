//! Pitview desktop shell.
//!
//! The web front end does all the rendering. Rust only:
//! - reads a file the user chose (whitelisted extensions, size cap), off the main thread,
//! - writes an edited file, only where the user said in a Save dialog (see save.rs),
//! - asks before the window closes while changes are unsaved,
//! - hands over paths passed on the command line or by "Open with",
//! - keeps a single window: a second launch forwards its files to the first,
//! - stops the window from ever navigating away from the app or opening new windows.

use std::io::Read;
use std::path::{Path, PathBuf};
use std::sync::atomic::{AtomicBool, Ordering};
use std::sync::Mutex;

use tauri::webview::{NewWindowResponse, Url};
use tauri::{Emitter, Manager, WebviewWindowBuilder, WindowEvent};

mod save;

const ALLOWED_EXT: &[&str] = &["docx", "docm", "doc", "xlsx", "xlsm", "xls", "csv", "pptx", "pptm", "ppt"];
/// Largest file Pitview opens. The front end checks the same limit for dropped files.
const MAX_BYTES: u64 = 100 * 1024 * 1024;

/// Paths the app was launched with, taken once by the front end.
#[derive(Default)]
struct InitialFiles(Mutex<Vec<String>>);

/// True while a file has changes that aren't saved.
#[derive(Default)]
struct Unsaved(AtomicBool);

fn is_allowed(path: &Path) -> bool {
    path.extension()
        .and_then(|e| e.to_str())
        .map(|e| ALLOWED_EXT.contains(&e.to_ascii_lowercase().as_str()))
        .unwrap_or(false)
}

/// Keep only existing files with a supported extension, made absolute against `cwd`.
fn collect_paths<I: IntoIterator<Item = String>>(args: I, cwd: &Path) -> Vec<String> {
    args.into_iter()
        .filter(|a| !a.starts_with('-'))
        .map(|a| {
            let p = PathBuf::from(&a);
            if p.is_absolute() { p } else { cwd.join(p) }
        })
        .filter(|p| p.is_file() && is_allowed(p))
        .map(|p| p.to_string_lossy().into_owned())
        .collect()
}

/// Reads a whole file after checking its type and size. Plain function so it can be tested.
fn read_bytes(path: &Path) -> Result<Vec<u8>, String> {
    if !is_allowed(path) {
        return Err("That file type isn't supported.".into());
    }
    let file = std::fs::File::open(path).map_err(|e| format!("Can't open the file: {e}"))?;
    let meta = file.metadata().map_err(|e| format!("Can't open the file: {e}"))?;
    if !meta.is_file() {
        return Err("That isn't a file.".into());
    }
    if meta.len() > MAX_BYTES {
        return Err("The file is larger than 100 MB, the most Pitview opens.".into());
    }
    // Read at most one byte past the limit, in case the file grows while we read it.
    let mut bytes = Vec::with_capacity(meta.len() as usize);
    file.take(MAX_BYTES + 1)
        .read_to_end(&mut bytes)
        .map_err(|e| format!("Can't read the file: {e}"))?;
    if bytes.len() as u64 > MAX_BYTES {
        return Err("The file is larger than 100 MB, the most Pitview opens.".into());
    }
    Ok(bytes)
}

/// Async so the read runs on a worker thread; sync commands would run on the main
/// thread and freeze the window while a large file loads.
#[tauri::command]
async fn read_file(path: String) -> Result<tauri::ipc::Response, String> {
    let bytes = tauri::async_runtime::spawn_blocking(move || read_bytes(Path::new(&path)))
        .await
        .map_err(|e| format!("Can't read the file: {e}"))??;
    Ok(tauri::ipc::Response::new(bytes))
}

/// The only pages the window may show: the bundled app, or the dev server in debug builds.
fn is_app_url(url: &Url) -> bool {
    match url.scheme() {
        "tauri" => url.host_str() == Some("localhost"),
        "http" | "https" => {
            url.host_str() == Some("tauri.localhost")
                || (cfg!(debug_assertions)
                    && url.host_str() == Some("localhost")
                    && url.port() == Some(5173))
        }
        "about" => url.as_str() == "about:blank",
        _ => false,
    }
}

#[tauri::command]
fn initial_files(state: tauri::State<'_, InitialFiles>) -> Vec<String> {
    std::mem::take(&mut *state.0.lock().unwrap())
}

#[tauri::command]
fn set_unsaved(state: tauri::State<'_, Unsaved>, on: bool) {
    state.0.store(on, Ordering::Relaxed);
}

/// Closes the window once the front end has dealt with unsaved changes.
#[tauri::command]
fn close_window(window: tauri::WebviewWindow) -> Result<(), String> {
    window.destroy().map_err(|e| e.to_string())
}

#[cfg_attr(mobile, tauri::mobile_entry_point)]
pub fn run() {
    let cwd = std::env::current_dir().unwrap_or_default();
    let initial = collect_paths(std::env::args().skip(1), &cwd);

    let app = tauri::Builder::default()
        // Must be registered first: a second launch sends its files here and exits.
        .plugin(tauri_plugin_single_instance::init(|app, argv, cwd| {
            let files = collect_paths(argv.into_iter().skip(1), Path::new(&cwd));
            if !files.is_empty() {
                let _ = app.emit("open-files", files);
            }
            if let Some(w) = app.get_webview_window("main") {
                let _ = w.unminimize();
                let _ = w.set_focus();
            }
        }))
        .plugin(tauri_plugin_dialog::init())
        .plugin(tauri_plugin_opener::init())
        .manage(InitialFiles(Mutex::new(initial)))
        .manage(Unsaved::default())
        .manage(save::SaveSpots::default())
        .invoke_handler(tauri::generate_handler![
            read_file,
            initial_files,
            set_unsaved,
            close_window,
            save::choose_save_path,
            save::write_file
        ])
        // Only waits for the page when something is unsaved, so a busy page can always be closed.
        .on_window_event(|window, event| {
            if let WindowEvent::CloseRequested { api, .. } = event {
                if window.state::<Unsaved>().0.load(Ordering::Relaxed) {
                    api.prevent_close();
                    let _ = window.emit("close-requested", ());
                }
            }
        })
        // The window is built here (tauri.conf.json sets "create": false) so it can refuse
        // navigation and new windows. Document links open in the system browser instead,
        // through the opener plugin, and only on Ctrl+click.
        .setup(|app| {
            let config = app
                .config()
                .app
                .windows
                .iter()
                .find(|w| w.label == "main")
                .cloned()
                .ok_or("missing main window config")?;
            WebviewWindowBuilder::from_config(app.handle(), &config)?
                .on_navigation(is_app_url)
                .on_new_window(|_url, _features| NewWindowResponse::Deny)
                .build()?;
            Ok(())
        })
        .build(tauri::generate_context!())
        .expect("error while building Pitview");

    app.run(|_app, _event| {
        // macOS "Open with" / double-click delivers files as an event, not argv.
        #[cfg(any(target_os = "macos", target_os = "ios"))]
        if let tauri::RunEvent::Opened { urls } = &_event {
            let files: Vec<String> = urls
                .iter()
                .filter_map(|u| u.to_file_path().ok())
                .filter(|p| is_allowed(p))
                .map(|p| p.to_string_lossy().into_owned())
                .collect();
            if !files.is_empty() {
                let state = _app.state::<InitialFiles>();
                state.0.lock().unwrap().extend(files.clone());
                let _ = _app.emit("open-files", files);
            }
        }
    });
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn only_office_extensions_are_allowed() {
        assert!(is_allowed(Path::new("a.docx")));
        assert!(is_allowed(Path::new("B.XLSX")));
        assert!(is_allowed(Path::new("c.pptm")));
        assert!(is_allowed(Path::new("old.doc")));
        assert!(is_allowed(Path::new("old.XLS")));
        assert!(is_allowed(Path::new("old.ppt")));
        assert!(!is_allowed(Path::new("d.exe")));
        assert!(!is_allowed(Path::new("noext")));
        assert!(!is_allowed(Path::new("e.docx.lnk")));
    }

    #[test]
    fn flags_and_missing_files_are_ignored() {
        let cwd = std::env::temp_dir();
        let got = collect_paths(vec!["--flag".into(), "missing.docx".into()], &cwd);
        assert!(got.is_empty());
    }

    #[test]
    fn read_refuses_other_types() {
        assert!(read_bytes(Path::new("/etc/passwd")).is_err());
    }

    #[test]
    fn read_refuses_files_over_the_limit() {
        let dir = std::env::temp_dir().join("pitview-test-big");
        std::fs::create_dir_all(&dir).unwrap();
        let p = dir.join("big.xlsx");
        let f = std::fs::File::create(&p).unwrap();
        f.set_len(MAX_BYTES + 1).unwrap(); // sparse, so it takes no disk space
        let err = read_bytes(&p).unwrap_err();
        assert!(err.contains("100 MB"), "{err}");
        std::fs::remove_file(&p).unwrap();
    }

    #[test]
    fn read_returns_small_files() {
        let dir = std::env::temp_dir().join("pitview-test-small");
        std::fs::create_dir_all(&dir).unwrap();
        let p = dir.join("a.csv");
        std::fs::write(&p, b"a,b\n1,2\n").unwrap();
        assert_eq!(read_bytes(&p).unwrap(), b"a,b\n1,2\n");
        std::fs::remove_file(&p).unwrap();
    }

    #[test]
    fn read_command_runs_off_the_main_thread() {
        let res = tauri::async_runtime::block_on(read_file("/nope/missing.docx".into()));
        assert!(res.is_err());
    }

    #[test]
    fn only_the_app_may_load_in_the_window() {
        let ok = |s: &str| is_app_url(&Url::parse(s).unwrap());
        assert!(ok("tauri://localhost/index.html"));
        assert!(ok("http://tauri.localhost/"));
        assert!(ok("https://tauri.localhost/"));
        assert!(!ok("https://example.com/"));
        assert!(!ok("http://tauri.localhost.evil.com/"));
        assert!(!ok("file:///etc/passwd"));
        assert!(!ok("mailto:a@b.c"));
        assert!(!ok("javascript:alert(1)"));
    }
}
