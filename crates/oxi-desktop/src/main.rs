// This Source Code Form is subject to the terms of the Mozilla Public
// License, v. 2.0. If a copy of the MPL was not distributed with this
// file, You can obtain one at https://mozilla.org/MPL/2.0/.

#![cfg_attr(not(debug_assertions), windows_subsystem = "windows")]

use std::collections::HashMap;
use std::path::{Path, PathBuf};
use std::sync::atomic::{AtomicUsize, Ordering};
use std::sync::Mutex;

use tauri::menu::{Menu, MenuItem, PredefinedMenuItem, Submenu};
use tauri::{Manager, WebviewUrl, WebviewWindowBuilder};
use tauri_plugin_dialog::{DialogExt, MessageDialogButtons};
use tauri_plugin_updater::UpdaterExt;

mod runtime_fonts;

/// The three editors, each a page of the one bundle. The Start-menu entries
/// start the app at one of them (`--app=docs`), and a file opened from the
/// file manager picks one by its extension, so the one app looks like three
/// from the outside while the engine and the installer stay single.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
enum Editor {
    Docs,
    Sheets,
    Slides,
}

impl Editor {
    fn from_flag(name: &str) -> Option<Self> {
        match name {
            "docs" => Some(Self::Docs),
            "sheets" => Some(Self::Sheets),
            "slides" => Some(Self::Slides),
            _ => None,
        }
    }

    /// The editor a file opens in, by the extensions registered for it in
    /// tauri.conf.json (`bundle.fileAssociations`).
    fn for_file(path: &Path) -> Option<Self> {
        let ext = path.extension()?.to_str()?.to_ascii_lowercase();
        match ext.as_str() {
            "docx" => Some(Self::Docs),
            "xlsx" | "xlsm" => Some(Self::Sheets),
            "pptx" => Some(Self::Slides),
            _ => None,
        }
    }

    fn name(self) -> &'static str {
        match self {
            Self::Docs => "docs",
            Self::Sheets => "sheets",
            Self::Slides => "slides",
        }
    }

    fn title(self) -> &'static str {
        match self {
            Self::Docs => "Oxidocs",
            Self::Sheets => "Oxicells",
            Self::Slides => "Oxislides",
        }
    }
}

/// What the app was asked to open, read from its command line: the editor to
/// start in and the file to open there. A file decides the editor; a flag
/// alone opens that editor on a new document; neither opens the launcher.
fn read_command_line(args: impl IntoIterator<Item = String>) -> (Option<Editor>, Option<PathBuf>) {
    let mut editor = None;
    let mut file = None;
    for arg in args {
        if let Some(name) = arg.strip_prefix("--app=") {
            editor = Editor::from_flag(name).or(editor);
        } else if !arg.starts_with('-') && file.is_none() {
            let path = PathBuf::from(&arg);
            if Editor::for_file(&path).is_some() {
                file = Some(path);
            }
        }
    }
    // The file decides, whatever a flag beside it says.
    if let Some(path) = &file {
        editor = Editor::for_file(path);
    }
    (editor, file)
}

/// The file each window was opened on, until its editor takes it. Keyed by
/// window label, so a window opened later on another file gets its own.
#[derive(Default)]
struct Launches(Mutex<HashMap<String, (Editor, PathBuf)>>);

/// The name of the file this window was opened on, if `editor` is the editor
/// it belongs to. A window the person has since moved to another editor (from
/// the menu or the launcher) does not hand the file to the wrong one.
#[tauri::command]
fn launch_file(
    window: tauri::WebviewWindow,
    launches: tauri::State<Launches>,
    editor: String,
) -> Option<String> {
    let held = launches.0.lock().ok()?;
    let (kind, path) = held.get(window.label())?;
    if kind.name() != editor {
        return None;
    }
    Some(path.file_name()?.to_string_lossy().into_owned())
}

/// The bytes of the file this window was opened on. Taken once: a reload
/// afterwards starts the editor as usual rather than reopening the file over
/// whatever the person has done since.
#[tauri::command]
fn launch_file_bytes(
    window: tauri::WebviewWindow,
    launches: tauri::State<Launches>,
) -> Result<tauri::ipc::Response, String> {
    let (_, path) = launches
        .0
        .lock()
        .map_err(|e| e.to_string())?
        .remove(window.label())
        .ok_or("no file to open")?;
    std::fs::read(&path)
        .map(tauri::ipc::Response::new)
        .map_err(|e| format!("{}: {e}", path.display()))
}

static WINDOWS: AtomicUsize = AtomicUsize::new(0);

/// A window on `editor` (or the launcher), holding `file` for it to open.
/// The first is "main"; later ones (another file opened while the app runs,
/// which macOS sends to the running app) get their own label.
fn open_window(
    app: &tauri::AppHandle,
    editor: Option<Editor>,
    file: Option<PathBuf>,
) -> tauri::Result<tauri::WebviewWindow> {
    let n = WINDOWS.fetch_add(1, Ordering::SeqCst);
    let label = if n == 0 { "main".to_string() } else { format!("doc-{n}") };
    if let (Some(kind), Some(path)) = (editor, file) {
        if let Ok(mut held) = app.state::<Launches>().0.lock() {
            held.insert(label.clone(), (kind, path));
        }
    }
    let page = match editor {
        Some(kind) => format!("web/{}.html", kind.name()),
        None => "web/index.html".to_string(),
    };
    WebviewWindowBuilder::new(app, label, WebviewUrl::App(page.into()))
        .title(editor.map_or("Oxidocs", Editor::title))
        .inner_size(1280.0, 900.0)
        .resizable(true)
        .build()
}

/// A file handed to the running app (macOS "Open With" / double-click while it
/// runs). A window still on the launcher has nothing to lose and takes it;
/// otherwise the file gets a window of its own, as an office suite does.
#[cfg(any(target_os = "macos", target_os = "ios"))]
fn open_in_running_app(app: &tauri::AppHandle, path: PathBuf) {
    let Some(kind) = Editor::for_file(&path) else { return };
    let idle = app.webview_windows().into_values().find(|w| {
        w.url().map_or(false, |u| u.path().ends_with("/web/index.html") || u.path() == "/index.html")
    });
    match idle {
        Some(window) => {
            if let Ok(mut held) = app.state::<Launches>().0.lock() {
                held.insert(window.label().to_string(), (kind, path));
            }
            let _ = window.set_title(kind.title());
            let _ = window.eval(&format!("location.href = '/web/{}.html'", kind.name()));
        }
        None => {
            let _ = open_window(app, Some(kind), Some(path));
        }
    }
}

fn main() {
    let (editor, file) = read_command_line(std::env::args().skip(1));
    let app = tauri::Builder::default()
        .manage(Launches::default())
        .invoke_handler(tauri::generate_handler![
            runtime_fonts::load_font_program,
            launch_file,
            launch_file_bytes
        ])
        .plugin(tauri_plugin_updater::Builder::new().build())
        .plugin(tauri_plugin_dialog::init())
        .menu(build_menu)
        .on_menu_event(|app, event| {
            // Every editor is a sibling page, so one relative hop reaches it
            // whichever one is open.
            let (script, title) = match event.id().as_ref() {
                "go-home" => ("location.href = '/web/index.html'", Some("Oxidocs")),
                "go-docs" => ("location.href = '/web/docs.html'", Some(Editor::Docs.title())),
                "go-sheets" => ("location.href = '/web/sheets.html'", Some(Editor::Sheets.title())),
                "go-slides" => ("location.href = '/web/slides.html'", Some(Editor::Slides.title())),
                "reload" => ("location.reload()", None),
                _ => return,
            };
            // The menu acts on the window it was chosen in.
            let windows = app.webview_windows();
            let window = windows
                .values()
                .find(|w| w.is_focused().unwrap_or(false))
                .or_else(|| windows.get("main"));
            if let Some(window) = window {
                if let Some(title) = title {
                    let _ = window.set_title(title);
                }
                let _ = window.eval(script);
            }
        })
        .setup(move |app| {
            open_window(app.handle(), editor, file.clone())?;
            let handle = app.handle().clone();
            tauri::async_runtime::spawn(async move {
                check_for_updates(handle).await;
            });
            Ok(())
        })
        .build(tauri::generate_context!())
        .expect("error while building Oxidocs Desktop");
    app.run(|_app, _event| {
        #[cfg(any(target_os = "macos", target_os = "ios"))]
        if let tauri::RunEvent::Opened { urls } = _event {
            for url in urls {
                if let Ok(path) = url.to_file_path() {
                    open_in_running_app(_app, path);
                }
            }
        }
    });
}

#[cfg(test)]
mod tests {
    use super::*;

    fn read(args: &[&str]) -> (Option<Editor>, Option<PathBuf>) {
        read_command_line(args.iter().map(|a| a.to_string()))
    }

    #[test]
    fn the_start_menu_entries_pick_an_editor() {
        assert_eq!(read(&["--app=docs"]), (Some(Editor::Docs), None));
        assert_eq!(read(&["--app=sheets"]), (Some(Editor::Sheets), None));
        assert_eq!(read(&["--app=slides"]), (Some(Editor::Slides), None));
        assert_eq!(read(&[]), (None, None));
        assert_eq!(read(&["--app=nothing"]), (None, None));
    }

    #[test]
    fn a_file_picks_its_editor_by_extension() {
        let (editor, file) = read(&[r"C:\Users\a\Report.DOCX"]);
        assert_eq!(editor, Some(Editor::Docs));
        assert_eq!(file, Some(PathBuf::from(r"C:\Users\a\Report.DOCX")));
        assert_eq!(read(&["/home/a/book.xlsm"]).0, Some(Editor::Sheets));
        assert_eq!(read(&["deck.pptx"]).0, Some(Editor::Slides));
        // The file wins over a flag that disagrees with it.
        assert_eq!(read(&["--app=docs", "deck.pptx"]).0, Some(Editor::Slides));
        assert_eq!(read(&["deck.pptx", "--app=docs"]).0, Some(Editor::Slides));
        // A file no editor opens is not held.
        assert_eq!(read(&["notes.txt"]), (None, None));
    }
}

/// The three editors the window switches between, appended to the platform's
/// default menu so the standard edit and window items stay available.
fn build_menu(app: &tauri::AppHandle) -> tauri::Result<Menu<tauri::Wry>> {
    let apps = Submenu::with_items(
        app,
        "アプリ / Apps",
        true,
        &[
            &MenuItem::with_id(app, "go-home", "ホーム / Home", true, None::<&str>)?,
            &PredefinedMenuItem::separator(app)?,
            &MenuItem::with_id(app, "go-docs", "Oxidocs (.docx)", true, None::<&str>)?,
            &MenuItem::with_id(app, "go-sheets", "Oxicells (.xlsx)", true, None::<&str>)?,
            &MenuItem::with_id(app, "go-slides", "Oxislides (.pptx)", true, None::<&str>)?,
            &PredefinedMenuItem::separator(app)?,
            &MenuItem::with_id(app, "reload", "再読み込み / Reload", true, Some("F5"))?,
        ],
    )?;
    // Help is the last thing on a menu bar everywhere, so the apps go in front
    // of it rather than after, which is where appending would leave them.
    let menu = Menu::default(app)?;
    let before_help = menu.items()?.len().saturating_sub(1);
    menu.insert(&apps, before_help)?;
    Ok(menu)
}

/// Startup update check: signed manifest from GitHub Releases (see
/// `plugins.updater` in tauri.conf.json). Silent when up to date or offline;
/// asks before downloading and before restarting.
async fn check_for_updates(app: tauri::AppHandle) {
    let Ok(updater) = app.updater() else { return };
    let Ok(Some(update)) = updater.check().await else { return };
    let version = update.version.clone();

    let install = app
        .dialog()
        .message(format!(
            "新しいバージョン {version} が利用可能です。今すぐ更新しますか？\n\
             A new version ({version}) is available. Update now?"
        ))
        .title("Oxidocs")
        .buttons(MessageDialogButtons::OkCancelCustom(
            "Update / 更新".into(),
            "Later / 後で".into(),
        ))
        .blocking_show();
    if !install {
        return;
    }

    match update.download_and_install(|_, _| {}, || {}).await {
        Ok(()) => {
            let restart = app
                .dialog()
                .message(
                    "更新をインストールしました。再起動して適用しますか？\n\
                     The update is installed. Restart Oxidocs to apply it?",
                )
                .title("Oxidocs")
                .buttons(MessageDialogButtons::OkCancelCustom(
                    "Restart / 再起動".into(),
                    "Later / 後で".into(),
                ))
                .blocking_show();
            if restart {
                app.restart();
            }
        }
        Err(err) => {
            app.dialog()
                .message(format!(
                    "更新に失敗しました。次回起動時に再試行します。\n\
                     The update failed and will be retried on next launch.\n\n{err}"
                ))
                .title("Oxidocs")
                .blocking_show();
        }
    }
}
