// The desktop app: shows dist/bga_viewer.html in a window and lets it work on a local file.
// The page's side of this is src/desktop.js.
#![cfg_attr(not(debug_assertions), windows_subsystem = "windows")]

mod files;

use std::path::PathBuf;
use std::sync::atomic::{AtomicBool, Ordering};
use std::sync::Mutex;

use serde::Serialize;
use tauri::ipc::{InvokeBody, Request, Response};
use tauri::{DragDropEvent, Emitter, Manager, State, WebviewWindow, WindowEvent};

const EXTENSIONS: [&str; 7] = ["xlsx", "xlsm", "xls", "ods", "csv", "tsv", "txt"];

/// The files the user chose (dialog, drop or command line). The page refers to them by number and
/// never passes a path, so it can only reach these.
#[derive(Default)]
struct Files {
    chosen: Mutex<Vec<Chosen>>,
    startup: Mutex<Option<Handle>>,
    page_ready: AtomicBool,
}
struct Chosen {
    path: PathBuf,
    backed_up: bool,
}
#[derive(Clone, Serialize)]
struct Handle {
    id: usize,
    name: String,
    path: String,
}

impl Files {
    fn add(&self, path: PathBuf) -> Handle {
        let mut chosen = self.chosen.lock().unwrap();
        let name = path.file_name().unwrap_or_default().to_string_lossy().into_owned();
        let shown = path.display().to_string();
        chosen.push(Chosen { path, backed_up: false });
        Handle { id: chosen.len() - 1, name, path: shown }
    }
    fn path(&self, id: usize) -> Result<PathBuf, String> {
        self.chosen.lock().unwrap().get(id).map(|c| c.path.clone()).ok_or_else(|| "unknown file".into())
    }
}

/// The file given on the command line ("Open with"), once. Also tells us that the page is running.
#[tauri::command]
fn startup(files: State<Files>) -> Option<Handle> {
    files.page_ready.store(true, Ordering::Relaxed);
    files.startup.lock().unwrap().take()
}

#[tauri::command]
async fn pick(window: WebviewWindow, files: State<'_, Files>) -> Result<Option<Handle>, String> {
    let file = rfd::AsyncFileDialog::new()
        .set_parent(&window)
        .add_filter("Ballout (Excel, CSV)", &EXTENSIONS)
        .add_filter("All files", &["*"])
        .pick_file()
        .await;
    Ok(file.map(|f| files.add(f.path().to_path_buf())))
}

#[tauri::command]
async fn stamp(id: usize, files: State<'_, Files>) -> Result<String, String> {
    files::stamp(&files.path(id)?).map_err(|e| e.to_string())
}

#[tauri::command]
async fn read(id: usize, files: State<'_, Files>) -> Result<Response, String> {
    std::fs::read(files.path(id)?).map(Response::new).map_err(|e| e.to_string())
}

fn body<'a>(request: &'a Request) -> Result<&'a [u8], String> {
    match request.body() {
        InvokeBody::Raw(b) => Ok(b),
        _ => Err("expected bytes".into()),
    }
}
fn header<'a>(request: &'a Request, name: &str) -> Result<&'a str, String> {
    request.headers().get(name).and_then(|v| v.to_str().ok()).ok_or_else(|| format!("no {name}"))
}

/// Saves over the original. Returns its new stamp, or nothing if another program changed it meanwhile.
#[tauri::command]
async fn save(request: Request<'_>, files: State<'_, Files>) -> Result<Option<String>, String> {
    let id: usize = header(&request, "file-id")?.parse().map_err(|_| "bad file id")?;
    let path = files.path(id)?;
    let backup = !files.chosen.lock().unwrap()[id].backed_up;
    match files::save(&path, body(&request)?, header(&request, "file-stamp")?, backup).map_err(|e| e.to_string())? {
        files::Saved::Conflict => Ok(None),
        files::Saved::Done(stamp) => {
            files.chosen.lock().unwrap()[id].backed_up = true;
            Ok(Some(stamp))
        }
    }
}

/// Asks where to, and saves a copy there. Returns false if the user cancelled.
#[tauri::command]
async fn save_copy(window: WebviewWindow, request: Request<'_>, files: State<'_, Files>) -> Result<bool, String> {
    // the name is not sent as a header, which can't hold every character: it follows from the original
    let id: Option<usize> = header(&request, "file-id")?.parse().ok();
    let mut dialog = rfd::AsyncFileDialog::new().set_parent(&window);
    if let Some(path) = id.and_then(|id| files.path(id).ok()) {
        let stem = path.file_stem().unwrap_or_default().to_string_lossy().into_owned();
        let ext = path.extension().unwrap_or_default().to_string_lossy().into_owned();
        dialog = dialog.set_file_name(format!("{stem}_export.{ext}")).add_filter(ext.to_uppercase(), &[ext]);
        if let Some(dir) = path.parent() {
            dialog = dialog.set_directory(dir);
        }
    } else {
        dialog = dialog.set_file_name("demo_export.csv").add_filter("CSV", &["csv"]);
    }
    let Some(target) = dialog.save_file().await else { return Ok(false) };
    files::replace(target.path(), body(&request)?).map_err(|e| e.to_string())?;
    Ok(true)
}

/// Closes the window, after the page asked about unsaved changes.
#[tauri::command]
fn quit(window: WebviewWindow) {
    let _ = window.destroy();
}

fn main() {
    let files = Files::default();
    if let Some(path) = std::env::args_os().nth(1).map(PathBuf::from).filter(|p| p.is_file()) {
        let path = std::path::absolute(&path).unwrap_or(path);
        let handle = files.add(path);
        *files.startup.lock().unwrap() = Some(handle);
    }
    tauri::Builder::default()
        .manage(files)
        .invoke_handler(tauri::generate_handler![startup, pick, stamp, read, save, save_copy, quit])
        .on_window_event(|window, event| {
            let files = window.state::<Files>();
            match event {
                WindowEvent::DragDrop(DragDropEvent::Drop { paths, .. }) => {
                    if let Some(p) = paths.iter().find(|p| p.is_file()) {
                        let _ = window.emit("file-dropped", files.add(p.clone()));
                    }
                }
                WindowEvent::CloseRequested { api, .. } if files.page_ready.load(Ordering::Relaxed) => {
                    api.prevent_close();
                    let _ = window.emit("close-requested", ());
                }
                _ => {}
            }
        })
        .run(tauri::generate_context!())
        .expect("could not start");
}
