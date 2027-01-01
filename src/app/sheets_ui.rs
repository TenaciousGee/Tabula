//! Sheet tabs: selecting several, what's done to all of them, and taking copies to another
//! workbook, in another window or a file of its own.
//!
//! Each window is a process of its own. They find one another through a folder of the user's
//! where each keeps a note of what it has open, and leave sheets for one another there.

use super::jobs::{Job, JobKind, JobResult};
use super::{App, Drag};
use crate::{Dlg, State};
use slint::{ComponentHandle, ModelRc, SharedString, VecModel};
use std::path::PathBuf;
use tabula::sheetcopy;

/// Another Tabula window.
#[derive(Clone, Debug)]
pub struct Other {
    pub pid: u32,
    pub title: String,
    pub sheets: Vec<String>,
}

/// What to do once the sheets have been written.
#[derive(Clone, Debug, Default)]
pub struct Sent {
    pub what: String,
    pub notes: Vec<String>,
    /// Sheets to take out of this workbook, when they were moved.
    pub remove: Vec<String>,
}

/// The folder the windows share, which only the user can read.
fn folder() -> Option<PathBuf> {
    use std::os::unix::fs::{DirBuilderExt, MetadataExt, PermissionsExt};
    let base = std::env::var_os("XDG_RUNTIME_DIR").map(PathBuf::from).filter(|p| p.is_dir()).or_else(|| std::env::var_os("HOME").map(|h| PathBuf::from(h).join(".cache")))?;
    let dir = base.join("tabula-windows");
    if !dir.is_dir() {
        std::fs::DirBuilder::new().recursive(true).mode(0o700).create(&dir).ok()?;
    }
    let m = std::fs::symlink_metadata(&dir).ok()?;
    if !m.is_dir() || m.uid() != std::fs::metadata("/proc/self").ok()?.uid() {
        return None;
    }
    let _ = std::fs::set_permissions(&dir, std::fs::Permissions::from_mode(0o700));
    Some(dir)
}

fn alive(pid: u32) -> bool {
    // "123 (tabula) S …": one that has ended may still be listed as Z
    std::fs::read_to_string(format!("/proc/{}/stat", pid)).is_ok_and(|s| s.split_once(" (").is_some_and(|x| x.1.starts_with("tabula")) && !s.contains(") Z"))
}

/// The other windows open now.
fn others() -> Vec<Other> {
    let Some(rd) = folder().and_then(|d| std::fs::read_dir(d).ok()) else { return vec![] };
    let me = std::process::id();
    let mut v: Vec<Other> = rd
        .flatten()
        .filter_map(|e| {
            let p = e.path();
            if p.extension()? != "window" {
                return None;
            }
            let pid: u32 = p.file_stem()?.to_str()?.parse().ok()?;
            if pid == me {
                return None;
            }
            if !alive(pid) {
                let _ = std::fs::remove_file(&p);
                return None;
            }
            let text = std::fs::read_to_string(&p).ok()?;
            let mut lines = text.lines();
            Some(Other { pid, title: lines.next()?.to_string(), sheets: lines.map(str::to_string).collect() })
        })
        .collect();
    v.sort_by(|a, b| a.title.to_lowercase().cmp(&b.title.to_lowercase()).then(a.pid.cmp(&b.pid)));
    v
}

/// Taken down when the window closes.
pub fn unpublish() {
    if let Some(d) = folder() {
        let _ = std::fs::remove_file(d.join(format!("{}.window", std::process::id())));
    }
}

fn sheets_text(n: usize) -> String {
    if n == 1 { "1 sheet".into() } else { format!("{} sheets", n) }
}

impl App {
    /// The tabs selected, with the active one always among them.
    pub fn tabs_selected(&self) -> Vec<usize> {
        let ok = self.tabs_count == self.wb.sheets.len() && self.tabs_sel.contains(&self.wb.active);
        let v: Vec<usize> = self.tabs_sel.iter().copied().filter(|i| ok && *i < self.wb.sheets.len() && !self.wb.sheets[*i].hidden).collect();
        if v.is_empty() { vec![self.wb.active] } else { v }
    }

    pub fn tab_selected(&self, i: usize) -> bool {
        self.tabs_selected().contains(&i)
    }

    pub fn select_tabs(&mut self, v: impl IntoIterator<Item = usize>) {
        self.tabs_sel = v.into_iter().collect();
        self.tabs_count = self.wb.sheets.len();
        let n = self.tabs_selected().len();
        self.status = if n > 1 { format!("{} selected", sheets_text(n)) } else { String::new() };
    }

    pub fn tab_click(&mut self, i: usize, shift: bool, ctrl: bool) {
        if self.edit.is_some() {
            // switching sheets while pointing in a formula keeps the edit (cross-sheet references)
            if !self.edit_text().starts_with('=') {
                self.commit_edit(0, 0, false);
            }
        }
        if i >= self.wb.sheets.len() {
            return;
        }
        let mut now = self.tabs_selected();
        if self.edit.is_some() || !(shift || ctrl) {
            // a click on one of those selected goes to it and keeps them, unless that's all of them
            let keep = now.contains(&i) && now.len() > 1 && now.len() < self.visible_sheets().len();
            self.wb.active = i;
            if !keep {
                self.select_tabs([i]);
            }
        } else if shift {
            let (a, b) = (self.wb.active.min(i), self.wb.active.max(i));
            let v: Vec<usize> = self.visible_sheets().into_iter().filter(|x| (a..=b).contains(x)).collect();
            self.select_tabs(v);
        } else if now.contains(&i) {
            if now.len() > 1 {
                now.retain(|x| *x != i);
                if self.wb.active == i {
                    self.wb.active = *now.iter().find(|x| **x > i).unwrap_or(&now[now.len() - 1]);
                }
                self.select_tabs(now);
            }
        } else {
            now.push(i);
            self.select_tabs(now);
        }
        self.refresh();
    }

    /// The menu of a tab that isn't one of those selected is for that tab alone.
    pub fn tab_menu(&mut self, i: usize) {
        self.tab_menu_index = i;
        if i < self.wb.sheets.len() && !self.tab_selected(i) && self.edit.is_none() {
            self.wb.active = i;
            self.select_tabs([i]);
        }
        self.refresh();
    }

    fn removable(&mut self, which: &[usize], doing: &str) -> bool {
        if self.visible_sheets().iter().all(|i| which.contains(i)) {
            self.message("Tabula", &format!("A workbook must contain at least one visible worksheet, so the last one can't be {}.", doing));
            return false;
        }
        true
    }

    fn delete_tabs(&mut self, which: &[usize]) {
        self.checkpoint();
        for i in which.iter().rev() {
            sheetcopy::delete(&mut self.wb, *i);
        }
        self.fix_active_visible();
        self.select_tabs([]);
        self.after_change();
    }

    pub fn sheets_command(&mut self, cmd: &str) -> bool {
        let ui = self.ui();
        let d = ui.global::<Dlg>();
        let st = ui.global::<State>();
        let which = self.tabs_selected();
        match cmd {
            "tabs-all" => {
                let v = self.visible_sheets();
                self.select_tabs(v);
            }
            "tabs-one" => {
                let i = self.wb.active;
                self.select_tabs([i]);
            }
            "delete-sheet" | "tab-delete" => {
                if self.removable(&which, "deleted") {
                    self.delete_tabs(&which);
                }
            }
            "hide-sheet" | "tab-hide" => {
                if self.removable(&which, "hidden") {
                    self.checkpoint();
                    for i in &which {
                        self.wb.sheets[*i].hidden = true;
                    }
                    self.fix_active_visible();
                    self.select_tabs([]);
                }
            }
            "tab-duplicate" => {
                self.checkpoint();
                for i in which.iter().rev() {
                    self.duplicate(*i, *i + 1);
                }
                let v: Vec<usize> = which.iter().enumerate().map(|(k, i)| i + k + 1).collect();
                self.wb.active = v[0];
                self.select_tabs(v);
                self.after_change();
            }
            "tab-move-left" | "tab-move-right" => {
                let left = cmd == "tab-move-left";
                let free = if left { !which.contains(&0) } else { !which.contains(&(self.wb.sheets.len() - 1)) };
                if free {
                    self.checkpoint();
                    let order: Vec<usize> = if left { which.clone() } else { which.iter().rev().copied().collect() };
                    for i in order {
                        self.wb.sheets.swap(i, if left { i - 1 } else { i + 1 });
                    }
                    let go = |i: usize| if left { i - 1 } else { i + 1 };
                    self.wb.active = go(self.wb.active);
                    self.select_tabs(which.iter().map(|i| go(*i)));
                }
            }
            "sheet-move" => {
                self.move_to = others();
                let mut books = vec![SharedString::from(format!("{} (this workbook)", self.file_title().trim_end_matches(" •"))), "(new workbook)".into()];
                // (two windows can have files of the same name)
                for (k, o) in self.move_to.iter().enumerate() {
                    let twin = self.move_to.iter().take(k).filter(|x| x.title == o.title).count();
                    books.push(if twin > 0 { format!("{} [{}]", o.title, twin + 1) } else { o.title.clone() }.into());
                }
                d.set_mv_books(ModelRc::new(VecModel::from(books)));
                d.set_mv_book(0);
                d.set_mv_copy(true);
                d.set_mv_what(if which.len() == 1 { self.wb.sheets[which[0]].name.clone() } else { sheets_text(which.len()) }.into());
                self.move_book();
                self.set_dialog("sheet-move");
            }
            "sheet-move-book" => self.move_book(),
            "sheet-move-ok" => {
                st.set_dialog("".into());
                self.focus_grid();
                self.move_sheets(which);
            }
            "sheet-export" => {
                let stem = if which.len() == 1 { self.wb.sheets[which[0]].name.clone() } else { format!("{} sheets", self.wb.path.as_ref().and_then(|p| p.file_stem()).map(|s| s.to_string_lossy().to_string()).unwrap_or_else(|| "Book1".into())) };
                self.fd_open(true, &format!("{}.xlsx", stem.replace('/', "-")));
                self.fd_export = Some(which);
                d.set_fd_title("Export to New File".into());
            }
            _ => return false,
        }
        true
    }

    /// A copy of a sheet within the workbook.
    fn duplicate(&mut self, i: usize, at: usize) {
        let mut copy = self.wb.sheets[i].clone();
        let name = self.wb.sheets[i].name.clone();
        copy.name = self.wb.unique_sheet_name(&format!("{} (2)", name));
        self.wb.sheets.insert(at, copy);
        tabula::tables::rename_copies(&mut self.wb, at);
        tabula::slicer::rename_copies(&mut self.wb, at);
        tabula::names::follow_copy(&mut self.wb, at, &name);
    }

    /// The places in the workbook chosen in Move or Copy.
    fn move_book(&mut self) {
        let ui = self.ui();
        let d = ui.global::<Dlg>();
        let b = d.get_mv_book();
        let mut v: Vec<SharedString> = match b {
            0 => self.visible_sheets().iter().map(|i| SharedString::from(self.wb.sheets[*i].name.as_str())).collect(),
            1 => vec![],
            _ => self.move_to.get(b as usize - 2).map(|o| o.sheets.iter().map(SharedString::from).collect()).unwrap_or_default(),
        };
        v.push("(move to end)".into());
        d.set_mv_sel(v.len() as i32 - 1);
        d.set_mv_sheets(ModelRc::new(VecModel::from(v)));
    }

    fn move_sheets(&mut self, which: Vec<usize>) {
        let ui = self.ui();
        let d = ui.global::<Dlg>();
        let (b, copy, sel) = (d.get_mv_book(), d.get_mv_copy(), d.get_mv_sel().max(0) as usize);
        let before = slint::Model::row_data(&d.get_mv_sheets(), sel).filter(|_| sel + 1 < slint::Model::row_count(&d.get_mv_sheets())).map(|s| s.to_string());
        if b == 0 {
            // within the workbook
            let mut at = before.as_ref().and_then(|n| self.wb.sheet_index(n)).unwrap_or(self.wb.sheets.len());
            self.checkpoint();
            let mut now = vec![];
            if copy {
                let names: Vec<String> = which.iter().map(|i| self.wb.sheets[*i].name.clone()).collect();
                for n in names {
                    let i = self.wb.sheet_index(&n).unwrap();
                    self.duplicate(i, at);
                    now.push(at);
                    at += 1;
                }
            } else {
                let active = self.wb.sheets[self.wb.active].name.clone();
                at -= which.iter().filter(|i| **i < at).count();
                let mut moving = vec![];
                for i in which.iter().rev() {
                    moving.push(self.wb.sheets.remove(*i));
                }
                for s in moving {
                    self.wb.sheets.insert(at, s);
                }
                now.extend(at..at + which.len());
                self.wb.active = self.wb.sheet_index(&active).unwrap_or(at);
            }
            if copy {
                self.wb.active = now[0];
            }
            self.select_tabs(now);
            self.after_change();
            self.ensure_tab_visible();
            return;
        }
        if !copy && !self.removable(&which, "moved away") {
            return;
        }
        if self.busy() {
            self.message("Tabula", "Please wait until the current file has finished, then try again.");
            return;
        }
        let Some(dir) = folder() else {
            self.message("Tabula", "There's nowhere to leave the sheets for the other window. Use Export to New File… to save them as a file.");
            return;
        };
        let (pid, title) = if b == 1 {
            let child = std::env::current_exe().and_then(|exe| std::process::Command::new(exe).spawn());
            match child {
                Ok(c) => (c.id(), "a new workbook".to_string()),
                Err(e) => {
                    self.message("Tabula", &format!("Couldn't open a new window.\n\n{}", e));
                    return;
                }
            }
        } else {
            let Some(o) = self.move_to.get(b as usize - 2).cloned() else { return };
            if !alive(o.pid) {
                self.message("Tabula", &format!("{} isn't open any more.", o.title));
                return;
            }
            (o.pid, o.title)
        };
        let (wb, notes) = sheetcopy::separate(&self.wb, &which);
        let what = format!("{} {} to {}", if copy { "Copied" } else { "Moved" }, sheets_text(which.len()), title);
        let remove = if copy { vec![] } else { which.iter().map(|i| self.wb.sheets[*i].name.clone()).collect() };
        let stamp = std::time::SystemTime::now().duration_since(std::time::UNIX_EPOCH).map_or(0, |d| d.as_millis());
        let file = dir.join(format!("{}-{}.xlsx", pid, stamp));
        let note = dir.join(format!("{}-{}.sheets", pid, stamp));
        let text = format!("{}\n{}\n{}\n", self.file_title().trim_end_matches(" •"), if b == 1 { "new" } else { "add" }, before.unwrap_or_default());
        self.start_send(Sent { what, notes, remove }, move || {
            tabula::io::save(&wb, &file)?;
            // the other window looks for the note, so it's written last and all at once
            let part = note.with_extension("part");
            std::fs::write(&part, text).and_then(|_| std::fs::rename(&part, &note)).map_err(|e| e.to_string())
        });
    }

    fn start_send(&mut self, sent: Sent, f: impl FnOnce() -> Result<(), String> + Send + 'static) {
        self.show_busy("Copying sheets…");
        self.job = Some(Job { kind: JobKind::Send(sent), handle: std::thread::spawn(move || JobResult::Sent(f())) });
    }

    /// Export to New File, once the file has been chosen.
    pub fn export_sheets(&mut self, which: Vec<usize>, path: PathBuf) {
        if self.busy() {
            self.message("Tabula", "Please wait until the current file has finished, then try again.");
            return;
        }
        if self.wb.path.as_ref() == Some(&path) {
            self.message("Tabula", "That's the workbook the sheets are in. Choose another name for the new file.");
            return;
        }
        let (mut wb, mut notes) = sheetcopy::separate(&self.wb, &which);
        wb.password = self.fd_new_password.take().flatten();
        let what = format!("Exported {} to {}", sheets_text(which.len()), path.display());
        let gone = tabula::io::losses(&wb, &tabula::io::ext(&path));
        if !gone.is_empty() {
            notes.push(format!("This kind of file doesn't have: {}. An .xlsx file keeps it all.", gone.join(", ")));
        }
        self.start_send(Sent { what, notes, remove: vec![] }, move || tabula::io::save(&wb, &path).map(|_| ()));
    }

    pub fn finish_send(&mut self, sent: Sent, r: Result<(), String>) {
        match r {
            Err(e) => self.message("Tabula", &format!("The sheets couldn't be written.\n\n{}", e)),
            Ok(()) => {
                let v: Vec<usize> = sent.remove.iter().filter_map(|n| self.wb.sheet_index(n)).collect();
                if !v.is_empty() {
                    let mut v = v;
                    v.sort();
                    self.delete_tabs(&v);
                }
                self.status = sent.what.clone();
                if !sent.notes.is_empty() {
                    self.message(&sent.what, &sent.notes.join("\n\n"));
                }
            }
        }
    }

    /// Called a couple of times a second: keeps this window's note up to date and takes in
    /// sheets left for it.
    pub fn poll_windows(&mut self) {
        let Some(dir) = folder() else { return };
        let me = std::process::id();
        let text = std::iter::once(self.file_title().trim_end_matches(" •").to_string()).chain(self.visible_sheets().iter().map(|i| self.wb.sheets[*i].name.clone())).collect::<Vec<_>>().join("\n");
        if text != self.published && std::fs::write(dir.join(format!("{}.window", me)), &text).is_ok() {
            self.published = text;
        }
        let ui = self.ui();
        if self.busy() || self.calc.is_some() || self.edit.is_some() || self.drag != Drag::None || !ui.global::<State>().get_dialog().is_empty() {
            return;
        }
        let Ok(rd) = std::fs::read_dir(&dir) else { return };
        let own = format!("{}-", me);
        let mut left: Vec<PathBuf> = rd.flatten().map(|e| e.path()).filter(|p| p.extension().is_some_and(|x| x == "sheets") && p.file_name().is_some_and(|n| n.to_string_lossy().starts_with(&own))).collect();
        left.sort();
        for note in left {
            let text = std::fs::read_to_string(&note).unwrap_or_default();
            let file = note.with_extension("xlsx");
            let r = tabula::io::open(&file);
            let _ = std::fs::remove_file(&note);
            let _ = std::fs::remove_file(&file);
            let mut lines = text.lines();
            let (from, how, before) = (lines.next().unwrap_or(""), lines.next().unwrap_or(""), lines.next().unwrap_or(""));
            match r {
                Ok(src) => self.take_in(&src, from, how == "new", before),
                Err(e) => self.message("Tabula", &format!("Sheets from {} couldn't be read.\n\n{}", from, e)),
            }
        }
    }

    fn take_in(&mut self, src: &tabula::workbook::Workbook, from: &str, new: bool, before: &str) {
        let n = src.sheets.iter().filter(|s| !s.hidden).count();
        if new && self.wb.path.is_none() && self.undo.is_empty() && self.wb.sheets.iter().all(|s| s.cells.is_empty()) {
            let path = self.wb.path.clone();
            self.wb = src.clone();
            self.wb.path = path;
            self.wb.lost.clear();
            self.wb.dirty = true;
            self.fix_active_visible();
        } else {
            if self.wb.protection.is_some() {
                self.message("Tabula", &format!("Sheets from {} couldn't be added, as this workbook's structure is protected.", from));
                return;
            }
            self.checkpoint();
            let at = Some(before).filter(|b| !b.is_empty()).and_then(|b| self.wb.sheet_index(b)).unwrap_or(self.wb.sheets.len());
            let all: Vec<usize> = (0..src.sheets.len()).collect();
            let (places, _) = sheetcopy::bring(&mut self.wb, src, &all, at);
            let shown: Vec<usize> = places.into_iter().filter(|i| !self.wb.sheets[*i].hidden).collect();
            self.wb.active = shown.first().copied().unwrap_or(self.wb.active);
            self.select_tabs(shown);
        }
        self.after_change();
        self.ensure_tab_visible();
        self.status = format!("{} arrived from {}", sheets_text(n), from);
        self.refresh();
    }
}
