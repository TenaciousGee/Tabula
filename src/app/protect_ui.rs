//! Passwords and protection in the window: opening protected files, giving the file a password,
//! protecting sheets and the workbook, and refusing changes they don't allow.

use super::{App, Drag};
use crate::{CheckItemVM, Dlg, State};
use slint::{ComponentHandle, Model, ModelRc, VecModel};
use std::path::{Path, PathBuf};
use tabula::address::Range;
use tabula::protect::{self, ALLOW, Allow, BookProtection, Key, SheetProtection};

/// What the password dialog was opened for.
#[derive(Clone, Debug, Default, PartialEq)]
pub enum Asking {
    #[default]
    Nothing,
    Open(PathBuf),
    /// A file to import from.
    Import(PathBuf),
    File,
    Unsheet(usize),
    Book,
    Unbook,
}

const FORGET: &str = "Keep the password somewhere safe: it can't be recovered if it's lost.";

impl App {
    // ---- refusing changes ----

    /// Puts back what a change did to something protected, and says so. True if it did.
    pub fn guard(&mut self) -> bool {
        if !self.guard_due {
            return false;
        }
        let Some(old) = self.undo.last() else { return false };
        if old.protection.is_none() && old.sheets.iter().all(|s| !s.protected()) {
            self.guard_due = false;
            return false;
        }
        let Some(why) = protect::refusal(old, &self.wb, old.active) else { return false };
        let (dirty, active) = (old.dirty, old.active);
        self.guard_due = false;
        self.undo();
        self.redo.clear();
        self.wb.active = active;
        self.wb.dirty = dirty;
        self.status.clear();
        self.message("Tabula", why);
        true
    }

    /// Whether the active sheet's protection allows something; says so if it doesn't.
    pub fn may(&mut self, a: Allow) -> bool {
        let ok = self.wb.sheet().may(a);
        if !ok {
            self.message("Tabula", protect::SHEET_SAYS);
        }
        ok
    }

    pub fn refuse(&mut self) {
        self.message("Tabula", protect::SHEET_SAYS);
        self.refresh();
    }

    /// Whether rows or columns can be put in or taken out of the active sheet; says so if not.
    pub fn may_insert_delete(&mut self, rows: bool, insert: bool, g: Range) -> bool {
        if !self.wb.sheet().protected() {
            return true;
        }
        let a = match (rows, insert) {
            (true, true) => Allow::InsertRows,
            (true, false) => Allow::DeleteRows,
            (false, true) => Allow::InsertColumns,
            (false, false) => Allow::DeleteColumns,
        };
        if !self.may(a) {
            return false;
        }
        if !insert && self.has_locked(g) {
            self.message("Tabula", "Rows and columns with locked cells can't be deleted while the sheet is protected.");
            return false;
        }
        true
    }

    fn has_locked(&self, g: Range) -> bool {
        // (as far as there are cells; those beyond are as locked as cells are by default, which
        // doesn't stop Excel)
        let (r, c) = self.wb.sheet().used_extent();
        let used = Range::new(0, 0, r.max(1) - 1, c.max(1) - 1);
        g.intersect(&used).is_some_and(|g| protect::any_locked(&self.wb, self.wb.active, g))
    }

    /// The next cell that can be changed, along the rows and round to the start: where Tab goes on
    /// a protected sheet.
    pub fn next_unlocked(&self, back: bool) -> Option<(u32, u32)> {
        let si = self.wb.active;
        let sh = self.wb.sheet();
        let (rows, cols) = sh.used_extent();
        let open = sh.edit_ranges.iter().flat_map(|e| &e.ranges).fold((rows, cols), |a, g| (a.0.max(g.r2.min(100_000) + 1), a.1.max(g.c2.min(1000) + 1)));
        let (rows, cols) = (open.0 as u64, open.1 as u64);
        let n = rows * cols;
        if n == 0 {
            return None;
        }
        let (r, c) = self.cursor();
        let from = (r as u64).min(rows) * cols + (c as u64).min(cols - 1);
        (1..=n.min(500_000)).map(|k| if back { (from + n * 2 - k) % n } else { (from + k) % n }).map(|i| ((i / cols) as u32, (i % cols) as u32)).find(|(r, c)| !sh.row_hidden(*r) && !sh.col_hidden(*c) && sh.merge_at(*r, *c).is_none_or(|m| (m.r1, m.c1) == (*r, *c)) && !protect::locked(&self.wb, si, *r, *c))
    }

    // ---- asking for passwords ----

    fn ask(&mut self, why: Asking, title: &str, text: &str, confirm: bool, remove: bool) {
        let ui = self.ui();
        let d = ui.global::<Dlg>();
        d.set_pw_title(title.into());
        d.set_pw_text(text.into());
        d.set_pw_one("".into());
        d.set_pw_two("".into());
        d.set_pw_confirm(confirm);
        d.set_pw_remove(remove);
        d.set_pw_error("".into());
        self.asking = why;
        self.set_dialog("password");
    }

    /// Asks for the password of a file being opened, saying what was wrong with the last one.
    pub fn ask_to_open(&mut self, p: &Path, error: &str) {
        let name = p.file_name().map(|n| n.to_string_lossy().to_string()).unwrap_or_default();
        self.ask(Asking::Open(p.to_path_buf()), "Password", &format!("\"{}\" is protected. Type its password to open it.", name), false, false);
        self.ui().global::<Dlg>().set_pw_error(error.into());
    }

    pub fn ask_to_import(&mut self, p: &Path, error: &str) {
        let name = p.file_name().map(|n| n.to_string_lossy().to_string()).unwrap_or_default();
        self.ask(Asking::Import(p.to_path_buf()), "Password", &format!("\"{}\" is protected. Type its password to import from it.", name), false, false);
        self.ui().global::<Dlg>().set_pw_error(error.into());
    }

    /// Protection isn't something that can be undone, or that undoing something else may take off.
    fn protection_changed(&mut self, status: &str) {
        self.undo.clear();
        self.redo.clear();
        self.guard_due = false;
        self.wb.dirty = true;
        self.status = status.into();
        self.ui().global::<State>().set_dialog("".into());
        self.focus_grid();
    }

    /// The new password for the file, from two boxes; None (with an error said) if it won't do.
    fn typed_password(&self, one: &str, two: &str) -> Result<String, String> {
        if one.is_empty() {
            return Err("Type a password.".into());
        }
        if one != two {
            return Err("The two passwords aren't the same.".into());
        }
        Ok(one.to_string())
    }

    /// Commands for protection; false if it isn't one of them.
    pub fn protect_command(&mut self, cmd: &str) -> bool {
        let ui = self.ui();
        let d = ui.global::<Dlg>();
        let st = ui.global::<State>();
        let si = self.wb.active;
        match cmd {
            "file-password" => {
                st.set_backstage(false);
                let has = self.wb.password.is_some();
                let ext = self.wb.path.as_ref().map(|p| tabula::io::ext(p)).unwrap_or_default();
                let what = if has { "This file has a password. Type another to change it, or remove it." } else { "Give the file a password, which will be needed to open it." };
                let note = match ext.as_str() {
                    "xls" => " Excel 97-2003 (.xls) files have only weak encryption: save as .xlsx to keep others out.",
                    "csv" | "tsv" | "txt" => " Text files can't have one: save as .xlsx, .ods or .xls.",
                    _ => "",
                };
                self.ask(Asking::File, "File Password", &format!("{} It takes effect the next time you save.{} {}", what, note, FORGET), true, has);
            }
            "protect-sheet" => {
                if let Some(p) = &self.wb.sheet().protection {
                    if p.key.is_set() {
                        self.ask(Asking::Unsheet(si), "Unprotect Sheet", &format!("Type the password that protects the sheet \"{}\".", self.wb.sheet().name), false, false);
                    } else {
                        self.wb.sheet_mut().protection = None;
                        self.protection_changed("The sheet is no longer protected");
                    }
                    return true;
                }
                let usual = SheetProtection::new("");
                d.set_pw_allow(ModelRc::new(VecModel::from(ALLOW.iter().map(|a| CheckItemVM { label: a.4.into(), key: a.1.into(), checked: usual.may(a.0) }).collect::<Vec<_>>())));
                d.set_pw_one("".into());
                d.set_pw_two("".into());
                d.set_pw_error("".into());
                self.set_dialog("protect-sheet");
            }
            "protect-sheet-ok" => {
                let (one, two) = (d.get_pw_one().to_string(), d.get_pw_two().to_string());
                if one != two {
                    d.set_pw_error("The two passwords aren't the same.".into());
                    return true;
                }
                let mut p = SheetProtection::new(&one);
                for (i, v) in d.get_pw_allow().iter().enumerate() {
                    p.set(ALLOW[i].0, v.checked);
                }
                self.wb.sheet_mut().protection = Some(p);
                self.sel_chart = None;
                self.protection_changed("The sheet is protected. Cells that aren't locked (Format Cells > Protection) can still be changed");
            }
            "protect-book" => match &self.wb.protection {
                Some(p) if p.key.is_set() => self.ask(Asking::Unbook, "Unprotect Workbook", "Type the password that protects the workbook's structure.", false, false),
                Some(_) => {
                    self.wb.protection = None;
                    self.protection_changed("The workbook's structure is no longer protected");
                }
                None => self.ask(Asking::Book, "Protect Structure", &format!("Sheets won't be able to be added, deleted, renamed, moved, hidden or shown. A password is optional. {}", FORGET), true, false),
            },
            "pw-remove" => {
                self.wb.password = None;
                self.wb.dirty = true;
                self.asking = Asking::Nothing;
                st.set_dialog("".into());
                self.status = "The password will be taken off the file the next time you save".into();
                self.focus_grid();
            }
            "pw-cancel" => {
                self.asking = Asking::Nothing;
                st.set_dialog("".into());
                self.focus_grid();
            }
            "pw-ok" => {
                let (one, two) = (d.get_pw_one().to_string(), d.get_pw_two().to_string());
                let wrong = |e: &str| {
                    d.set_pw_error(e.into());
                    d.set_pw_one("".into());
                };
                match self.asking.clone() {
                    Asking::Nothing => st.set_dialog("".into()),
                    Asking::Import(p) => {
                        self.asking = Asking::Nothing;
                        st.set_dialog("".into());
                        self.start_import(&p, Some(one));
                        self.focus_grid();
                    }
                    Asking::Open(p) => {
                        if one.is_empty() {
                            d.set_pw_error("Type the password.".into());
                            return true;
                        }
                        self.asking = Asking::Nothing;
                        st.set_dialog("".into());
                        self.start_open_with(&p, Some(one));
                        self.focus_grid();
                    }
                    Asking::File => match self.typed_password(&one, &two) {
                        Err(e) => d.set_pw_error(e.into()),
                        Ok(p) => {
                            let ext = self.wb.path.as_ref().map(|p| tabula::io::ext(p)).unwrap_or_default();
                            if let Some(e) = tabula::io::password_trouble(&p, &ext) {
                                d.set_pw_error(e.into());
                                return true;
                            }
                            self.wb.password = Some(p.into());
                            self.wb.dirty = true;
                            self.asking = Asking::Nothing;
                            st.set_dialog("".into());
                            self.status = "The file will need this password from the next time you save".into();
                            self.focus_grid();
                        }
                    },
                    Asking::Unsheet(i) => match self.wb.sheets.get(i).and_then(|s| s.protection.as_ref()) {
                        Some(p) if !p.key.opens(&one) => wrong(tabula::crypt::WRONG),
                        _ => {
                            if let Some(s) = self.wb.sheets.get_mut(i) {
                                s.protection = None;
                            }
                            self.protection_changed("The sheet is no longer protected");
                        }
                    },
                    Asking::Book => {
                        if one != two {
                            d.set_pw_error("The two passwords aren't the same.".into());
                            return true;
                        }
                        self.wb.protection = Some(BookProtection { key: Key::new(&one), structure: true, windows: false });
                        self.protection_changed("The workbook's structure is protected");
                    }
                    Asking::Unbook => {
                        if self.wb.protection.as_ref().is_some_and(|p| !p.key.opens(&one)) {
                            wrong(tabula::crypt::WRONG);
                        } else {
                            self.wb.protection = None;
                            self.protection_changed("The workbook's structure is no longer protected");
                        }
                    }
                }
            }
            _ => return false,
        }
        true
    }

    /// Ticks or unticks something in the Protect Sheet dialog.
    pub fn protect_toggle(&self, i: usize) {
        let m = self.ui().global::<Dlg>().get_pw_allow();
        if let Some(mut v) = m.row_data(i) {
            v.checked = !v.checked;
            let on = v.checked;
            m.set_row_data(i, v);
            // locked cells can be selected only if the others can, as in Excel
            let other = if i == 0 && on { Some((1, true)) } else if i == 1 && !on { Some((0, false)) } else { None };
            if let Some((j, on)) = other {
                if let Some(mut w) = m.row_data(j) {
                    w.checked = on;
                    m.set_row_data(j, w);
                }
            }
        }
    }

    // ---- the password in Save As ----

    /// Sets up the password boxes of the Save As dialog.
    pub fn fd_password_setup(&self) {
        let ui = self.ui();
        let d = ui.global::<Dlg>();
        d.set_fd_protect(self.wb.password.is_some());
        d.set_fd_has_password(self.wb.password.is_some());
        d.set_pw_one("".into());
        d.set_pw_two("".into());
        d.set_pw_error("".into());
    }

    /// Takes on the password chosen in the Save As dialog, for a file of this type; false (saying
    /// why) if it won't do.
    pub fn fd_password(&mut self, ext: &str) -> bool {
        let ui = self.ui();
        let d = ui.global::<Dlg>();
        let (one, two) = (d.get_pw_one().to_string(), d.get_pw_two().to_string());
        if !d.get_fd_protect() {
            self.fd_new_password = Some(None);
            return true;
        }
        let r = if !matches!(ext, "xlsx" | "ods" | "xls") {
            Err("A CSV file can't have a password. Choose another type, or untick Protect with a password.".to_string())
        } else if one.is_empty() && two.is_empty() && self.wb.password.is_some() {
            Ok(self.wb.password.as_ref().unwrap().to_string())
        } else {
            self.typed_password(&one, &two)
        };
        match r.and_then(|p| tabula::io::password_trouble(&p, ext).map_or(Ok(p), Err)) {
            Ok(p) => {
                self.fd_new_password = Some(Some(p.into()));
                true
            }
            Err(e) => {
                d.set_pw_error(e.into());
                false
            }
        }
    }

    // ---- saving by itself ----

    /// Commands for auto save; false if it isn't one of them.
    pub fn autosave_command(&mut self, cmd: &str) -> bool {
        let ui = self.ui();
        let d = ui.global::<Dlg>();
        match cmd {
            "auto-save" => {
                ui.global::<State>().set_backstage(false);
                d.set_as_mode(self.settings.autosave as i32);
                d.set_as_set(INTERVALS.iter().position(|m| *m == self.settings.autosave_every).unwrap_or(2) as i32);
                d.set_as_own(self.settings.autosave_own as i32);
                self.set_dialog("auto-save");
            }
            "auto-save-ok" => {
                self.settings.set_autosave(d.get_as_mode().clamp(0, 2) as u8);
                self.settings.autosave_every = INTERVALS[(d.get_as_set().max(0) as usize).min(INTERVALS.len() - 1)];
                self.settings.autosave_own = d.get_as_own().clamp(1, 1440) as u32;
                ui.global::<State>().set_dialog("".into());
                self.autosave_changed();
                self.focus_grid();
            }
            // the switch in the title bar
            "auto-save-toggle" => {
                self.settings.set_autosave(if self.settings.autosave == 0 { self.settings.autosave_last } else { 0 });
                self.autosave_changed();
            }
            _ => return false,
        }
        true
    }

    /// Keeps the new choice and says what it means for this workbook.
    fn autosave_changed(&mut self) {
        self.settings.save();
        self.unsaved_since = None;
        self.autosave_told = false;
        self.status = match (self.settings.autosave_minutes(), self.autosave_trouble()) {
            (None, _) => "Auto save is off".into(),
            (_, Some(why)) => format!("Auto save is on, but {}.", why),
            (Some(1), _) => "Changes will be saved within a minute".into(),
            (Some(m), _) => format!("Changes will be saved within {} minutes", m),
        };
    }

    /// Why the workbook can't be saved without asking, if it can't.
    fn autosave_trouble(&self) -> Option<&'static str> {
        let Some(p) = &self.wb.path else { return Some("this workbook hasn't been saved yet. Press Ctrl+S to give it a name") };
        let ext = tabula::io::ext(p);
        let text = matches!(ext.as_str(), "csv" | "tsv" | "txt");
        if ext == "xlsm" {
            return Some("this file's macros would be lost. Use Save As to make an .xlsx file");
        }
        if text && (self.wb.sheets.len() > 1 || self.wb.sheets[0].cells.values().any(|c| c.formula.is_some())) {
            return Some("a text file can't hold all of this. Use Save As to make an .xlsx file");
        }
        if self.lossy_ok.as_ref() != Some(p) && (!self.wb.lost.is_empty() || !tabula::io::losses(&self.wb, &ext).is_empty()) {
            return Some("something in this workbook can't be kept in its file. Press Ctrl+S to see what");
        }
        if self.file_time.is_some() && self.file_time != modified(p) {
            return Some("the file has been changed, moved or deleted by another program. Use Save or Save As to choose what to keep");
        }
        None
    }

    /// Called every few seconds: saves the workbook once changes have waited long enough, when
    /// nothing's in the middle of being done.
    pub fn autosave_tick(&mut self) {
        let Some(minutes) = self.settings.autosave_minutes() else { return };
        if !self.wb.dirty {
            self.unsaved_since = None;
            return;
        }
        let since = *self.unsaved_since.get_or_insert_with(std::time::Instant::now);
        if since.elapsed().as_secs() < autosave_unit() * minutes as u64 {
            return;
        }
        let ui = self.ui();
        let st = ui.global::<State>();
        let doing = self.edit.is_some() || self.note_edit.is_some() || self.busy() || self.calc.is_some() || self.drag != Drag::None || !st.get_dialog().is_empty() || st.get_menu_open() || st.get_backstage();
        if doing {
            return;
        }
        if let Some(why) = self.autosave_trouble() {
            if !self.autosave_told {
                self.autosave_told = true;
                self.status = format!("Not auto-saved: {}.", why);
                self.refresh();
            }
            return;
        }
        let p = self.wb.path.clone().unwrap();
        self.unsaved_since = None;
        self.autosaving = self.start_save(&p);
    }
}

/// The intervals offered, in minutes.
pub const INTERVALS: [u32; 8] = [1, 2, 5, 10, 15, 20, 30, 60];

/// Seconds to a minute (fewer when Tabula is being tested).
fn autosave_unit() -> u64 {
    std::env::var("TABULA_AUTOSAVE_UNIT").ok().and_then(|v| v.parse().ok()).unwrap_or(60)
}

/// When a file was last changed.
pub fn modified(p: &Path) -> Option<std::time::SystemTime> {
    std::fs::metadata(p).and_then(|m| m.modified()).ok()
}
