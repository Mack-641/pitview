//! Saving edited files.
//!
//! The front end never names a path to write. It asks for a Save dialog, the person picks
//! the place, and the page gets back a number standing for that place. Later writes quote
//! the number. So even a page that went wrong could only write where the person said.

use std::collections::HashMap;
use std::io::Write;
use std::path::{Path, PathBuf};
use std::sync::Mutex;
use std::time::SystemTime;

use tauri::ipc::{InvokeBody, Request};
use tauri_plugin_dialog::DialogExt;

const SAVE_EXT: &[(&str, &str)] = &[
    ("docx", "Word document"),
    ("docm", "Word document with macros"),
    ("xlsx", "Excel workbook"),
    ("xlsm", "Excel workbook with macros"),
    ("csv", "CSV file"),
    ("pptx", "PowerPoint presentation"),
    ("pptm", "PowerPoint presentation with macros"),
];

type Stamp = (SystemTime, u64);

struct Spot {
    path: PathBuf,
    /// The file as Pitview last wrote it, to notice changes made by other programs.
    written: Option<Stamp>,
}

#[derive(Default)]
pub struct SaveSpots(Mutex<(u32, HashMap<u32, Spot>)>);

#[derive(serde::Serialize)]
pub struct Chosen {
    id: u32,
}

fn extension(path: &Path) -> Option<&'static (&'static str, &'static str)> {
    let ext = path.extension()?.to_str()?.to_ascii_lowercase();
    SAVE_EXT.iter().find(|(e, _)| *e == ext)
}

fn stamp(path: &Path) -> Option<Stamp> {
    let m = std::fs::metadata(path).ok()?;
    Some((m.modified().ok()?, m.len()))
}

/// The picked path with the file's own extension. A name typed without it gets it added.
fn with_extension(picked: PathBuf, ext: &str) -> Result<PathBuf, String> {
    if picked.extension().and_then(|e| e.to_str()).is_some_and(|e| e.eq_ignore_ascii_case(ext)) {
        return Ok(picked);
    }
    let mut name = picked.file_name().ok_or("That isn't a file name.")?.to_os_string();
    name.push(".");
    name.push(ext);
    let path = picked.with_file_name(name);
    // The dialog only asked about replacing the name as typed.
    if path.exists() {
        return Err(format!("{} already exists. Choose another name.", path.display()));
    }
    Ok(path)
}

/// Shows the Save dialog. Async, so it doesn't block the window while the dialog is open.
#[tauri::command]
pub async fn choose_save_path(
    window: tauri::WebviewWindow,
    spots: tauri::State<'_, SaveSpots>,
    name: String,
    dir: Option<String>,
) -> Result<Option<Chosen>, String> {
    let name = Path::new(&name).file_name().and_then(|n| n.to_str()).ok_or("That isn't a file name.")?.to_string();
    let (ext, label) = *extension(Path::new(&name)).ok_or("Pitview can't save that kind of file.")?;
    let mut dialog = window.dialog().file().set_parent(&window).set_title("Save").set_file_name(&name).add_filter(label, &[ext]);
    if let Some(d) = dir.map(PathBuf::from).filter(|d| d.is_dir()) {
        dialog = dialog.set_directory(d);
    }
    let Some(picked) = dialog.blocking_save_file() else { return Ok(None) };
    let path = with_extension(picked.into_path().map_err(|e| e.to_string())?, ext)?;
    let mut s = spots.0.lock().unwrap();
    s.0 += 1;
    let id = s.0;
    s.1.insert(id, Spot { path, written: None });
    Ok(Some(Chosen { id }))
}

/// Writes next to the target first and then swaps the files, so a crash or a full disk
/// can't leave a half-written document behind.
fn write_safely(path: &Path, bytes: &[u8], known: Option<Stamp>) -> Result<Stamp, String> {
    if bytes.is_empty() || bytes.len() as u64 > super::MAX_BYTES {
        return Err("The file is empty or larger than 100 MB.".into());
    }
    if known.is_some() && path.exists() && stamp(path) != known {
        return Err("This file changed outside Pitview since you last saved it.".into());
    }
    let dir = path.parent().ok_or("That folder doesn't exist.")?;
    let temp = dir.join(format!("~pitview-{}-{}.tmp", std::process::id(), path.file_name().and_then(|n| n.to_str()).unwrap_or("file")));
    let result = (|| {
        let mut f = std::fs::File::create(&temp)?;
        f.write_all(bytes)?;
        f.sync_all()?;
        drop(f);
        std::fs::rename(&temp, path)
    })();
    if let Err(e) = result {
        let _ = std::fs::remove_file(&temp);
        return Err(match e.kind() {
            std::io::ErrorKind::PermissionDenied => "The file is open in another program, or the folder doesn't allow saving. Close it there, or save under another name.".into(),
            _ => format!("{e}"),
        });
    }
    stamp(path).ok_or_else(|| "The saved file can't be read back.".into())
}

/// The request body is the file itself; the header says which chosen place it goes to.
#[tauri::command]
pub async fn write_file(request: Request<'_>, spots: tauri::State<'_, SaveSpots>) -> Result<String, String> {
    let id: u32 = request
        .headers()
        .get("x-save-id")
        .and_then(|v| v.to_str().ok())
        .and_then(|v| v.parse().ok())
        .ok_or("No place to save was chosen.")?;
    let InvokeBody::Raw(bytes) = request.body() else {
        return Err("The file didn't arrive in one piece.".into());
    };
    let bytes = bytes.clone();
    let (path, known) = {
        let s = spots.0.lock().unwrap();
        let spot = s.1.get(&id).ok_or("No place to save was chosen.")?;
        (spot.path.clone(), spot.written)
    };
    let target = path.clone();
    let written = tauri::async_runtime::spawn_blocking(move || write_safely(&target, &bytes, known))
        .await
        .map_err(|e| e.to_string())??;
    if let Some(spot) = spots.0.lock().unwrap().1.get_mut(&id) {
        spot.written = Some(written);
    }
    Ok(path.to_string_lossy().into_owned())
}

#[cfg(test)]
mod tests {
    use super::*;

    fn folder(name: &str) -> PathBuf {
        let d = std::env::temp_dir().join(format!("pitview-save-{name}-{}", std::process::id()));
        let _ = std::fs::remove_dir_all(&d);
        std::fs::create_dir_all(&d).unwrap();
        d
    }

    #[test]
    fn only_newer_office_types_and_csv_can_be_saved() {
        for ok in ["a.docx", "B.XLSX", "c.csv", "d.pptm"] {
            assert!(extension(Path::new(ok)).is_some(), "{ok}");
        }
        for no in ["a.doc", "a.xls", "a.ppt", "a.exe", "a.docx.lnk", "a"] {
            assert!(extension(Path::new(no)).is_none(), "{no}");
        }
    }

    #[test]
    fn a_missing_or_wrong_extension_is_added() {
        let d = folder("ext");
        assert_eq!(with_extension(d.join("a.DOCX"), "docx").unwrap(), d.join("a.DOCX"));
        assert_eq!(with_extension(d.join("a"), "docx").unwrap(), d.join("a.docx"));
        assert_eq!(with_extension(d.join("a.exe"), "docx").unwrap(), d.join("a.exe.docx"));
        std::fs::write(d.join("b.docx"), b"x").unwrap();
        assert!(with_extension(d.join("b"), "docx").is_err());
        std::fs::remove_dir_all(d).unwrap();
    }

    #[test]
    fn saving_replaces_the_file_and_leaves_nothing_behind() {
        let d = folder("swap");
        let p = d.join("a.csv");
        std::fs::write(&p, b"old").unwrap();
        let s = write_safely(&p, b"new one", None).unwrap();
        assert_eq!(std::fs::read(&p).unwrap(), b"new one");
        write_safely(&p, b"newer", Some(s)).unwrap();
        assert_eq!(std::fs::read_dir(&d).unwrap().count(), 1);
        std::fs::remove_dir_all(d).unwrap();
    }

    #[test]
    fn a_file_changed_by_another_program_is_not_overwritten() {
        let d = folder("conflict");
        let p = d.join("a.csv");
        let s = write_safely(&p, b"mine", None).unwrap();
        std::fs::write(&p, b"someone else's").unwrap();
        let err = write_safely(&p, b"mine again", Some(s)).unwrap_err();
        assert!(err.contains("changed outside Pitview"), "{err}");
        assert_eq!(std::fs::read(&p).unwrap(), b"someone else's");
        std::fs::remove_dir_all(d).unwrap();
    }

    #[test]
    fn empty_files_are_never_written() {
        let d = folder("empty");
        let p = d.join("a.csv");
        std::fs::write(&p, b"keep").unwrap();
        assert!(write_safely(&p, b"", None).is_err());
        assert_eq!(std::fs::read(&p).unwrap(), b"keep");
        std::fs::remove_dir_all(d).unwrap();
    }
}
