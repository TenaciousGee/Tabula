//! Built-in Open / Save As dialog, used when the desktop provides no native file dialog
//! (no xdg-desktop-portal and no zenity), so Tabula works standalone.

use super::App;
use crate::{Dlg, FileItemVM, State};
use slint::{ComponentHandle, ModelRc, SharedString, VecModel};
use std::path::{Path, PathBuf};

const OPEN_EXTS: &[&str] = &["xlsx", "xlsm", "xls", "ods", "csv", "tsv", "txt"];
const SAVE_EXTS: &[&str] = &["xlsx", "ods", "xls", "csv"];

fn home() -> PathBuf {
    std::env::var("HOME").map(PathBuf::from).unwrap_or_else(|_| PathBuf::from("/"))
}

/// True when a native file chooser can be shown (xdg portal or zenity available).
pub fn native_dialogs_available() -> bool {
    if std::env::var("TABULA_BUILTIN_DIALOGS").map(|v| v != "0").unwrap_or(false) {
        return false;
    }
    let in_path = |bin: &str| std::env::var("PATH").map(|p| p.split(':').any(|d| Path::new(d).join(bin).is_file())).unwrap_or(false);
    if in_path("zenity") || in_path("kdialog") {
        return true;
    }
    let mut dirs: Vec<PathBuf> = std::env::var("XDG_DATA_DIRS")
        .unwrap_or_else(|_| "/usr/local/share:/usr/share".into())
        .split(':')
        .map(PathBuf::from)
        .collect();
    dirs.push(home().join(".local/share"));
    dirs.iter().any(|d| d.join("dbus-1/services/org.freedesktop.portal.Desktop.service").is_file())
}

fn human_size(n: u64) -> String {
    if n < 1024 {
        format!("{} B", n)
    } else if n < 1024 * 1024 {
        format!("{:.0} KB", n as f64 / 1024.0)
    } else {
        format!("{:.1} MB", n as f64 / 1048576.0)
    }
}

fn expand(p: &str) -> PathBuf {
    if let Some(rest) = p.strip_prefix("~/") {
        return home().join(rest);
    }
    if p == "~" {
        return home();
    }
    PathBuf::from(p)
}

impl App {
    pub fn fd_open(&mut self, save: bool, suggested: &str) {
        self.fd_merge = false;
        self.fd_export = None;
        self.fd_import = None;
        let start = self
            .wb
            .path
            .as_ref()
            .and_then(|p| p.parent().map(|x| x.to_path_buf()))
            .or_else(|| self.recent.first().and_then(|r| Path::new(r).parent().map(|x| x.to_path_buf())))
            .filter(|p| p.is_dir())
            .unwrap_or_else(|| {
                let docs = home().join("Documents");
                if docs.is_dir() { docs } else { home() }
            });
        let mut places: Vec<(String, PathBuf)> = vec![("Home".into(), home())];
        for (n, d) in [("Documents", "Documents"), ("Desktop", "Desktop"), ("Downloads", "Downloads")] {
            let p = home().join(d);
            if p.is_dir() {
                places.push((n.into(), p));
            }
        }
        places.push(("Computer (/)".into(), PathBuf::from("/")));
        self.fd_places = places.iter().map(|p| p.1.clone()).collect();
        let __ui = self.ui();
        let d = __ui.global::<Dlg>();
        d.set_fd_places(ModelRc::new(VecModel::from(places.iter().map(|p| SharedString::from(p.0.as_str())).collect::<Vec<_>>())));
        d.set_fd_save(save);
        d.set_fd_title(if save { "Save As".into() } else { "Open".into() });
        d.set_fd_name(suggested.into());
        let ext = Path::new(suggested).extension().map(|e| e.to_string_lossy().to_lowercase()).unwrap_or_else(|| "xlsx".into());
        d.set_fd_type(SAVE_EXTS.iter().position(|e| *e == ext).unwrap_or(0) as i32);
        d.set_fd_system(save && native_dialogs_available());
        self.fd_new_password = None;
        self.fd_password_setup();
        d.set_fd_kinds("Spreadsheets (*.xlsx *.xlsm *.xls *.ods *.csv *.tsv *.txt)".into());
        d.set_fd_import(false);
        self.fd_list(&start);
        self.set_dialog("file");
    }

    /// The dialog for choosing a file to import: one of `import::KINDS`, or any of them.
    pub fn fd_import(&mut self, kind: Option<usize>) {
        self.fd_open(false, "");
        self.fd_import = Some(kind);
        let ui = self.ui();
        ui.global::<Dlg>().set_fd_title(match kind {
            Some(k) => format!("Import: {}", tabula::import::KINDS[k].0).into(),
            None => "Import Data".into(),
        });
        let d = ui.global::<Dlg>();
        d.set_fd_import(true);
        d.set_fd_kinds(match kind {
            Some(k) => tabula::import::KINDS[k].1.iter().map(|e| format!("*.{}", e)).collect::<Vec<_>>().join(" ").into(),
            None => "CSV, text, PDF, spreadsheets, web pages, JSON, XML, Word".into(),
        });
        let dir = self.fd_dir.clone();
        self.fd_list(&dir);
    }

    fn fd_list(&mut self, dir: &Path) {
        let __ui = self.ui();
        let d = __ui.global::<Dlg>();
        let save = d.get_fd_save();
        // which files are listed
        let exts: Vec<&str> = match self.fd_import {
            None => OPEN_EXTS.to_vec(),
            Some(Some(k)) => tabula::import::KINDS[k].1.to_vec(),
            Some(None) => tabula::import::KINDS.iter().flat_map(|k| k.1.iter().copied()).collect(),
        };
        let mut dirs = vec![];
        let mut files = vec![];
        if let Ok(rd) = std::fs::read_dir(dir) {
            for e in rd.flatten() {
                let name = e.file_name().to_string_lossy().to_string();
                if name.starts_with('.') {
                    continue;
                }
                let path = e.path();
                let md = std::fs::metadata(&path).ok();
                if path.is_dir() {
                    dirs.push((name, path, md));
                } else {
                    let ext = path.extension().map(|x| x.to_string_lossy().to_lowercase()).unwrap_or_default();
                    let ok = if save { SAVE_EXTS.contains(&ext.as_str()) || OPEN_EXTS.contains(&ext.as_str()) } else { exts.contains(&ext.as_str()) };
                    if ok {
                        files.push((name, path, md));
                    }
                }
            }
        } else {
            self.status = format!("Can't open folder {}", dir.display());
        }
        dirs.sort_by_key(|a| a.0.to_lowercase());
        files.sort_by_key(|a| a.0.to_lowercase());
        let mut items = vec![];
        self.fd_entries.clear();
        for (name, path, md) in dirs.into_iter().chain(files) {
            let is_dir = path.is_dir();
            let modified = md
                .as_ref()
                .and_then(|m| m.modified().ok())
                .map(|t| chrono::DateTime::<chrono::Local>::from(t).format("%d/%m/%Y %H:%M").to_string())
                .unwrap_or_default();
            let size = if is_dir { String::new() } else { md.map(|m| human_size(m.len())).unwrap_or_default() };
            items.push(FileItemVM { name: name.into(), is_dir, size: size.into(), modified: modified.into() });
            self.fd_entries.push(path);
        }
        d.set_fd_items(ModelRc::new(VecModel::from(items)));
        d.set_fd_sel(-1);
        d.set_fd_dir(dir.to_string_lossy().to_string().into());
        self.fd_dir = dir.to_path_buf();
    }

    pub fn fd_activate(&mut self, i: usize) {
        if let Some(p) = self.fd_entries.get(i).cloned() {
            if p.is_dir() {
                self.fd_list(&p);
            } else {
                let __ui = self.ui();
                __ui.global::<Dlg>().set_fd_name(p.file_name().map(|n| n.to_string_lossy().to_string()).unwrap_or_default().into());
                self.fd_command("fd-ok");
            }
        }
    }

    pub fn fd_place(&mut self, i: usize) {
        if let Some(p) = self.fd_places.get(i).cloned() {
            self.fd_list(&p);
        }
    }

    /// Commands from the built-in file dialog. Returns false if not a file-dialog command.
    pub fn fd_command(&mut self, cmd: &str) -> bool {
        let __ui = self.ui();
        let d = __ui.global::<Dlg>();
        let st = __ui.global::<State>();
        match cmd {
            "fd-up" => {
                if let Some(p) = self.fd_dir.parent().map(|p| p.to_path_buf()) {
                    self.fd_list(&p);
                }
            }
            "fd-go" => {
                let p = expand(d.get_fd_dir().trim());
                if p.is_dir() {
                    self.fd_list(&p);
                } else {
                    self.status = format!("Folder not found: {}", p.display());
                }
            }
            "fd-type" => {
                let ext = SAVE_EXTS[d.get_fd_type().clamp(0, 3) as usize];
                let name = d.get_fd_name().to_string();
                let stem = Path::new(&name).file_stem().map(|s| s.to_string_lossy().to_string()).unwrap_or_else(|| "Book1".into());
                d.set_fd_name(format!("{}.{}", stem, ext).into());
            }
            "fd-ok" => {
                let name = d.get_fd_name().trim().to_string();
                if name.is_empty() {
                    let sel = d.get_fd_sel();
                    if sel >= 0 {
                        self.fd_activate(sel as usize);
                    }
                    return true;
                }
                let mut path = if name.starts_with('/') || name.starts_with('~') { expand(&name) } else { self.fd_dir.join(&name) };
                if path.is_dir() {
                    self.fd_list(&path);
                    d.set_fd_name("".into());
                    return true;
                }
                if d.get_fd_save() {
                    let want = SAVE_EXTS[d.get_fd_type().clamp(0, 3) as usize];
                    let has = path.extension().map(|e| e.to_string_lossy().to_lowercase());
                    if !has.as_deref().map(|e| SAVE_EXTS.contains(&e)).unwrap_or(false) {
                        let mut s = path.into_os_string();
                        s.push(format!(".{}", want));
                        path = PathBuf::from(s);
                    }
                    if !self.fd_password(&tabula::io::ext(&path)) {
                        return true;
                    }
                    st.set_dialog("".into());
                    if path.exists() {
                        self.fd_pending_path = Some(path.clone());
                        d.set_msg_title("Confirm Save As".into());
                        d.set_msg_text(format!("{} already exists.\nDo you want to replace it?", path.file_name().map(|n| n.to_string_lossy().to_string()).unwrap_or_default()).into());
                        d.set_msg_buttons(2);
                        self.confirm = Some("fd-overwrite".into());
                        self.set_dialog("message");
                    } else {
                        self.fd_finish_save(path);
                    }
                } else if path.is_file() {
                    st.set_dialog("".into());
                    if std::mem::take(&mut self.fd_merge) {
                        self.merge_styles_from(&path);
                    } else if self.fd_import.take().is_some() {
                        self.start_import(&path, None);
                    } else {
                        self.open_path(&path);
                    }
                    self.focus_grid();
                } else {
                    self.status = format!("File not found: {}", path.display());
                }
            }
            "fd-system" => {
                let name = d.get_fd_name().to_string();
                // the password is settled first, as that dialog can't ask for it
                if !self.fd_password(&if d.get_fd_protect() { "xlsx".to_string() } else { String::new() }) {
                    return true;
                }
                if let Some(p) = self.system_save_dialog(&name) {
                    if !self.fd_password(&tabula::io::ext(&p)) {
                        return true;
                    }
                    st.set_dialog("".into());
                    self.fd_finish_save(p);
                }
            }
            _ => return false,
        }
        self.refresh();
        true
    }

    pub fn fd_finish_save(&mut self, path: PathBuf) {
        if let Some(which) = self.fd_export.take() {
            self.export_sheets(which, path);
            self.focus_grid();
            return;
        }
        if let Some(p) = self.fd_new_password.take() {
            self.wb.password = p;
            let ui = self.ui();
            ui.global::<Dlg>().set_pw_one("".into());
            ui.global::<Dlg>().set_pw_two("".into());
        }
        if self.save_to(&path) {
            if self.fd_then_pending {
                self.fd_then_pending = false;
                if let Some(p) = self.pending.take() {
                    self.after_saving(p);
                }
            }
        }
        self.focus_grid();
    }

    /// Called when the file dialog is cancelled.
    pub fn fd_cancelled(&mut self) {
        if self.fd_then_pending {
            self.fd_then_pending = false;
            self.pending = None;
        }
        self.fd_merge = false;
        self.fd_export = None;
        self.fd_import = None;
    }
}
