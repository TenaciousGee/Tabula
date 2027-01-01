//! Cell notes (comments): the red corner marker, hover pop-ups, showing and hiding, editing
//! in place, moving between notes and deleting them.

use super::App;
use crate::{NoteVM, State};
use slint::{ComponentHandle, ModelRc, VecModel};
use tabula::workbook::Comment;

/// The user's name for new notes: the full name from the system account if there is one.
pub fn user_name() -> String {
    let user = std::env::var("USER").or_else(|_| std::env::var("LOGNAME")).unwrap_or_default();
    if let Ok(pw) = std::fs::read_to_string("/etc/passwd") {
        for line in pw.lines() {
            let f: Vec<&str> = line.split(':').collect();
            if f.len() > 4 && f[0] == user {
                let full = f[4].split(',').next().unwrap_or("").trim();
                if !full.is_empty() {
                    return full.to_string();
                }
            }
        }
    }
    if user.is_empty() { "User".into() } else { user }
}

const BOX_W: f32 = 180.0;

fn box_height(text: &str, editing: bool) -> f32 {
    let lines: usize = text.split('\n').map(|l| (l.chars().count() / 28).max(0) + 1).sum();
    let h = 24.0 + lines as f32 * 15.0 + 8.0;
    if editing { h.max(96.0).min(260.0) } else { h.clamp(46.0, 260.0) }
}

impl App {
    fn note_cell_visible(&self, r: u32, c: u32) -> bool {
        let sh = self.wb.sheet();
        !sh.row_hidden(r) && !sh.col_hidden(c)
    }

    /// Notes shown over the grid: the one being edited, the one under the pointer, notes set
    /// to show, or every note when Show All Notes is on.
    pub fn render_notes(&self) {
        let ui = self.ui();
        let st = ui.global::<State>();
        let si = self.wb.active;
        let sh = self.wb.sheet();
        let mut want: Vec<(u32, u32, bool)> = vec![];
        for ((r, c), cm) in sh.comments.iter() {
            let editing = self.note_edit == Some((si, *r, *c));
            if editing || cm.visible || self.show_all_notes || self.note_hover == Some((*r, *c)) {
                want.push((*r, *c, editing));
            }
        }
        if let Some((s, r, c)) = self.note_edit {
            if s == si && !sh.comments.contains_key(&(r, c)) {
                want.push((r, c, true));
            }
        }
        let (vw, vh) = (self.view_w, self.view_h);
        let z = sh.zoom.max(0.1);
        let mut out = vec![];
        for (r, c, editing) in want {
            if !self.note_cell_visible(r, c) {
                continue;
            }
            let (x, y) = (self.gpos_far(true, c + 1), self.gpos_far(false, r));
            if x < -BOX_W || y < -300.0 || x > vw + 40.0 || y > vh + 20.0 {
                continue;
            }
            let cm = sh.comments.get(&(r, c)).cloned().unwrap_or_default();
            let text = if editing { st.get_note_text().to_string() } else { cm.text.clone() };
            let h = box_height(&text, editing) * z.min(1.5);
            let bx = x + 14.0 * z;
            let by = (y - 8.0 * z).max(2.0);
            out.push(NoteVM {
                x: bx,
                y: by,
                w: BOX_W * z.min(1.5),
                h,
                ax: x,
                ay: y,
                author: cm.author.clone().into(),
                text: cm.text.into(),
                editing,
            });
        }
        st.set_notes(ModelRc::new(VecModel::from(out)));
    }

    /// Pointer moving over the grid without a button pressed.
    pub fn grid_hover(&mut self, x: f32, y: f32) {
        self.link_hover(x, y);
        let hit = match (self.layout.row_at(y), self.layout.col_at(x)) {
            (Some(r), Some(c)) => {
                let sh = self.wb.sheet();
                // a merged cell shows the note of its top-left cell
                let (r, c) = sh.merges.iter().find(|m| m.contains(r, c)).map(|m| (m.r1, m.c1)).unwrap_or((r, c));
                if sh.comments.contains_key(&(r, c)) { Some((r, c)) } else { None }
            }
            _ => None,
        };
        if hit != self.note_hover {
            self.note_hover = hit;
            self.render_notes();
        }
    }

    pub fn note_begin(&mut self) {
        if !self.may(tabula::protect::Allow::Objects) {
            return;
        }
        if self.edit.is_some() {
            self.commit_edit(0, 0, false);
        }
        let si = self.wb.active;
        let (r, c) = self.cursor();
        let text = self.wb.sheet().comments.get(&(r, c)).map(|c| c.text.clone()).unwrap_or_default();
        self.note_edit = Some((si, r, c));
        let __ui = self.ui();
        __ui.global::<State>().set_note_text(text.into());
        self.status = "Type the note, then click elsewhere or press Esc to finish".into();
    }

    /// Finish editing a note (keeps what was typed).
    pub fn note_commit(&mut self) {
        let Some((si, r, c)) = self.note_edit.take() else { return };
        self.focus_grid();
        let text = self.ui().global::<State>().get_note_text().to_string();
        let text = text.trim_end().to_string();
        let old = self.wb.sheets.get(si).and_then(|s| s.comments.get(&(r, c))).cloned();
        if old.as_ref().map(|o| o.text == text).unwrap_or(text.is_empty()) {
            self.status.clear();
            return;
        }
        self.checkpoint();
        let sh = &mut self.wb.sheets[si];
        let author = old.as_ref().map(|o| o.author.clone()).unwrap_or_else(user_name);
        let visible = old.map(|o| o.visible).unwrap_or(false);
        sh.comments.insert((r, c), Comment { author, text, visible });
        self.wb.dirty = true;
        self.status.clear();
    }

    fn sorted_notes(&self) -> Vec<(u32, u32)> {
        self.wb.sheet().comments.keys().copied().collect()
    }

    pub fn notes_command(&mut self, cmd: &str) -> bool {
        match cmd {
            "note-new" | "note-edit" => self.note_begin(),
            "note-done" => self.note_commit(),
            "note-cancel" => {
                self.note_edit = None;
                self.focus_grid();
                self.status.clear();
            }
            "note-delete" => {
                let areas = self.sel_areas();
                let keys: Vec<(u32, u32)> = self.wb.sheet().comments.keys().filter(|(r, c)| areas.iter().any(|a| a.contains(*r, *c))).copied().collect();
                if keys.is_empty() {
                    self.status = "There are no notes in the selection".into();
                } else {
                    self.checkpoint();
                    for k in &keys {
                        self.wb.sheet_mut().comments.remove(k);
                    }
                    self.wb.dirty = true;
                    self.status = format!("Deleted {} note{}", keys.len(), if keys.len() == 1 { "" } else { "s" });
                }
            }
            "notes-delete-sheet" | "notes-delete-all" => {
                let n: usize = if cmd == "notes-delete-sheet" { self.wb.sheet().comments.len() } else { self.wb.sheets.iter().map(|s| s.comments.len()).sum() };
                if n == 0 {
                    self.status = "There are no notes to delete".into();
                } else {
                    self.checkpoint();
                    if cmd == "notes-delete-sheet" {
                        self.wb.sheet_mut().comments.clear();
                    } else {
                        for s in self.wb.sheets.iter_mut() {
                            s.comments.clear();
                        }
                    }
                    self.wb.dirty = true;
                    self.status = format!("Deleted {} note{}", n, if n == 1 { "" } else { "s" });
                }
                self.note_edit = None;
            }
            "note-toggle" => {
                let at = self.cursor();
                if self.wb.sheet().comments.contains_key(&at) {
                    self.checkpoint();
                    if let Some(cm) = self.wb.sheet_mut().comments.get_mut(&at) {
                        cm.visible = !cm.visible;
                    }
                    self.wb.dirty = true;
                } else {
                    self.status = "The active cell has no note".into();
                }
            }
            "notes-show-all" => self.show_all_notes = !self.show_all_notes,
            "note-next" | "note-prev" => {
                let list = self.sorted_notes();
                if list.is_empty() {
                    self.status = "There are no notes on this sheet".into();
                    return true;
                }
                let cur = self.cursor();
                let pick = if cmd == "note-next" { list.iter().find(|k| **k > cur).or(list.first()) } else { list.iter().rev().find(|k| **k < cur).or(list.last()) };
                if let Some((r, c)) = pick.copied() {
                    self.select_cell(r, c);
                    self.ensure_visible(r, c);
                    self.note_hover = Some((r, c));
                }
            }
            _ => return false,
        }
        true
    }
}
