//! The Quick Access Toolbar in the title bar. Users choose its buttons from the arrow at
//! its end (as in Excel) or from "More Commands…", and the choice is kept in the settings file.

use super::commands::{chk, mi, sep};
use super::App;
use crate::{Dlg, MenuEntryVM, State};
use slint::{ComponentHandle, ModelRc, VecModel};

/// The commands that can go on the toolbar: (command, label, icon, tooltip body).
pub const QAT_COMMANDS: &[(&str, &str, &str, &str)] = &[
    ("new", "New", "new", "Start a new, blank workbook."),
    ("open", "Open", "open", "Open a workbook from your computer."),
    ("save", "Save", "save", "Save this workbook."),
    ("save-as", "Save As", "save-as", "Save a copy of this workbook under another name or in another format."),
    ("print-preview", "Print Preview and Print", "preview", "See how the pages will look and print them."),
    ("undo", "Undo", "undo", "Reverse your last action."),
    ("redo", "Redo", "redo", "Do again what you just undid."),
    ("filter", "Filter", "filter", "Turn filtering on or off for the current range."),
    ("filter-clear", "Clear Filter", "filter-clear", "Clear the filters in the current range so every row shows again."),
    ("sort-az", "Sort Ascending", "sort-az", "Sort from lowest to highest."),
    ("sort-dialog", "Sort…", "sort", "Sort by several columns or with custom options."),
    ("cut", "Cut", "cut", "Move the selection to the clipboard."),
    ("copy", "Copy", "copy", "Copy the selection to the clipboard."),
    ("paste", "Paste", "paste", "Paste from the clipboard."),
    ("paste-values", "Paste Values", "paste-values", "Paste only the values."),
    ("format-painter", "Format Painter", "painter", "Copy formatting from one place and apply it to another."),
    ("convert-text", "Convert to Text", "convert-text", "Turn the selected cells into text."),
    ("track", "Track Calculation", "track", "Follow a cell back to its data and on to what uses it."),
    ("flash-fill", "Flash Fill", "flash-fill", "Fill in a column from an example or two."),
    ("text-to-columns", "Text to Columns", "text-cols", "Split one column of text into several."),
    ("insert-fn", "Insert Function", "func", "Choose a function and fill in its arguments."),
    ("calculate", "Calculate Now", "calc", "Calculate the whole workbook now."),
    ("find", "Find", "find", "Find text or numbers in the sheet."),
    ("freeze-panes", "Freeze Panes", "freeze", "Keep rows and columns in view while you scroll."),
    ("page-break-preview", "Page Break Preview", "page-break-preview", "See and move where the pages will break when printed."),
    ("data-validation", "Data Validation", "validation", "Choose what can be typed into cells."),
    ("edit-links", "Edit Links", "links", "See and update links to other workbooks."),
    ("valign-all-top", "Top Align All Cells", "align-all-top", "Align every cell on every sheet to the top."),
    ("valign-all-middle", "Middle Align All Cells", "align-all-middle", "Align every cell on every sheet to the middle."),
    ("valign-all-bottom", "Bottom Align All Cells", "align-all-bottom", "Align every cell on every sheet to the bottom."),
    ("import", "Import Data", "import", "Bring in data from a CSV, text, PDF or other file."),
    ("spelling", "Fix Misspellings", "spelling", "Find entries that are nearly the same as another and rename them."),
    ("bloat", "Find Unused Data", "unused", "Look for sheets the rest of the workbook doesn't use."),
    ("focus-cell", "Focus Cell", "focus-cell", "Highlight the row and column of the selected cell."),
    ("options", "Options", "gear", "Theme, colours and other preferences."),
];

pub const QAT_DEFAULT: &[&str] = &["save", "save-as", "filter-clear", "undo", "redo"];

pub fn qat_info(cmd: &str) -> Option<&'static (&'static str, &'static str, &'static str, &'static str)> {
    QAT_COMMANDS.iter().find(|q| q.0 == cmd)
}

/// The shortcut shown in a button's tooltip.
fn shortcut(cmd: &str) -> &'static str {
    match cmd {
        "new" => "Ctrl+N",
        "open" => "Ctrl+O",
        "save" => "Ctrl+S",
        "save-as" => "F12",
        "print-preview" => "Ctrl+P",
        "undo" => "Ctrl+Z",
        "redo" => "Ctrl+Y",
        "filter" => "Ctrl+Shift+L",
        "cut" => "Ctrl+X",
        "copy" => "Ctrl+C",
        "paste" => "Ctrl+V",
        "paste-values" => "Ctrl+Shift+V",
        "insert-fn" => "Shift+F3",
        "calculate" => "F9",
        "find" => "Ctrl+F",
        _ => "",
    }
}

fn entry(cmd: &str) -> MenuEntryVM {
    let (c, label, icon, body) = qat_info(cmd).copied().unwrap_or((cmd, cmd, "", ""));
    let sc = shortcut(c);
    let tip = if sc.is_empty() { label.to_string() } else { format!("{} ({})", label, sc) };
    // label: tooltip title, shortcut: tooltip body
    MenuEntryVM { label: tip.into(), cmd: c.into(), icon: icon.into(), shortcut: body.into(), ..Default::default() }
}

impl App {
    /// Puts the toolbar buttons into the title bar.
    pub fn push_qat(&self) {
        let ui = self.ui();
        let items: Vec<MenuEntryVM> = self.settings.qat.iter().filter(|c| qat_info(c).is_some()).map(|c| entry(c)).collect();
        ui.global::<State>().set_qat(ModelRc::new(VecModel::from(items)));
    }

    pub fn qat_menu(&self, kind: &str) -> Option<Vec<MenuEntryVM>> {
        if kind != "qat" {
            return None;
        }
        let mut v = vec![MenuEntryVM { label: "Customise Quick Access Toolbar".into(), cmd: "@heading".into(), ..Default::default() }];
        for c in ["new", "open", "save", "save-as", "print-preview", "undo", "redo", "filter-clear", "sort-az", "convert-text", "calculate", "page-break-preview"] {
            let (_, label, _, _) = qat_info(c).copied().unwrap();
            let mut e = chk(label, &format!("qat-toggle:{}", c), self.settings.qat.iter().any(|q| q == c));
            if !e.checked {
                e.icon = "".into();
            }
            v.push(e);
        }
        v.push(sep());
        v.push(mi("More Commands…", "qat-more"));
        v.push(mi("Reset to Default", "qat-reset"));
        Some(v)
    }

    fn save_qat(&mut self) {
        self.settings.save();
        self.push_qat();
    }

    fn push_qat_dialog(&self) {
        let ui = self.ui();
        let d = ui.global::<Dlg>();
        let cur: Vec<MenuEntryVM> = self.qat_edit.iter().map(|c| plain(c)).collect();
        let avail: Vec<MenuEntryVM> = QAT_COMMANDS.iter().filter(|q| !self.qat_edit.iter().any(|c| c == q.0)).map(|q| plain(q.0)).collect();
        d.set_qat_cur(ModelRc::new(VecModel::from(cur)));
        d.set_qat_avail(ModelRc::new(VecModel::from(avail)));
    }

    pub fn qat_command(&mut self, cmd: &str) -> bool {
        if let Some(c) = cmd.strip_prefix("qat-toggle:") {
            if let Some(i) = self.settings.qat.iter().position(|q| q == c) {
                self.settings.qat.remove(i);
            } else {
                // keep the catalogue's order relative to the buttons already there
                let rank = |x: &str| QAT_COMMANDS.iter().position(|q| q.0 == x).unwrap_or(usize::MAX);
                let at = self.settings.qat.iter().position(|q| rank(q) > rank(c)).unwrap_or(self.settings.qat.len());
                self.settings.qat.insert(at, c.to_string());
            }
            self.save_qat();
            return true;
        }
        let d_sel = |app: &App| {
            let ui = app.ui();
            let d = ui.global::<Dlg>();
            (d.get_qat_avail_sel(), d.get_qat_cur_sel())
        };
        match cmd {
            "qat-reset" => {
                self.settings.qat = QAT_DEFAULT.iter().map(|s| s.to_string()).collect();
                self.save_qat();
            }
            "qat-more" => {
                self.qat_edit = self.settings.qat.clone();
                {
                    let ui = self.ui();
                    let d = ui.global::<Dlg>();
                    d.set_qat_avail_sel(0);
                    d.set_qat_cur_sel(0);
                }
                self.push_qat_dialog();
                self.set_dialog("qat");
            }
            "qat-add" => {
                let (a, _) = d_sel(self);
                let avail: Vec<&str> = QAT_COMMANDS.iter().map(|q| q.0).filter(|c| !self.qat_edit.iter().any(|e| e == c)).collect();
                if let Some(c) = avail.get(a.max(0) as usize) {
                    self.qat_edit.push(c.to_string());
                    let ui = self.ui();
                    let d = ui.global::<Dlg>();
                    d.set_qat_cur_sel(self.qat_edit.len() as i32 - 1);
                    d.set_qat_avail_sel(a.min(avail.len() as i32 - 2).max(0));
                }
                self.push_qat_dialog();
            }
            "qat-remove" => {
                let (_, c) = d_sel(self);
                if (c as usize) < self.qat_edit.len() && c >= 0 {
                    self.qat_edit.remove(c as usize);
                    let ui = self.ui();
                    ui.global::<Dlg>().set_qat_cur_sel(c.min(self.qat_edit.len() as i32 - 1).max(0));
                }
                self.push_qat_dialog();
            }
            "qat-up" | "qat-down" => {
                let (_, c) = d_sel(self);
                let c = c as usize;
                let to = if cmd == "qat-up" { c.checked_sub(1) } else { Some(c + 1).filter(|t| *t < self.qat_edit.len()) };
                if let (true, Some(t)) = (c < self.qat_edit.len(), to) {
                    self.qat_edit.swap(c, t);
                    let ui = self.ui();
                    ui.global::<Dlg>().set_qat_cur_sel(t as i32);
                }
                self.push_qat_dialog();
            }
            "qat-default" => {
                self.qat_edit = QAT_DEFAULT.iter().map(|s| s.to_string()).collect();
                self.push_qat_dialog();
            }
            "qat-ok" => {
                self.settings.qat = std::mem::take(&mut self.qat_edit);
                self.save_qat();
                self.set_dialog("");
                self.focus_grid();
            }
            _ => return false,
        }
        true
    }
}

fn plain(cmd: &str) -> MenuEntryVM {
    let (c, label, icon, _) = qat_info(cmd).copied().unwrap_or((cmd, cmd, "", ""));
    MenuEntryVM { label: label.into(), cmd: c.into(), icon: icon.into(), ..Default::default() }
}
