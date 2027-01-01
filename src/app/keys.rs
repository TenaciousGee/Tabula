//! Keyboard shortcuts (Excel-compatible), cell editing, mouse handling on the grid and headers.

use super::{App, Drag, Edit, EditMode};
use crate::{Dlg, State};
use slint::platform::Key;
use slint::{ComponentHandle, SharedString};
use tabula::address::{CellRef, MAX_COLS, MAX_ROWS, Range};

pub fn key_is(t: &str, k: Key) -> bool {
    let s: SharedString = k.into();
    t == s.as_str()
}

#[derive(Clone, Copy, Default)]
pub struct Mods {
    pub ctrl: bool,
    pub shift: bool,
    pub alt: bool,
}

impl App {
    // -----------------------------------------------------------------------
    // Grid keyboard handling (not editing)
    // -----------------------------------------------------------------------
    pub fn on_key(&mut self, t: &str, m: Mods) -> bool {
        let ui = self.ui();
        let dialog = ui.global::<State>().get_dialog().to_string();
        let menu_open = ui.global::<State>().get_menu_open() || ui.global::<State>().get_palette_open();
        if menu_open {
            if key_is(t, Key::Escape) {
                // a list or palette in front of the context menu goes first
                let st = ui.global::<State>();
                if st.get_sub_open() || st.get_palette_open() {
                    st.set_sub_open(false);
                    st.set_palette_open(false);
                } else {
                    st.set_menu_open(false);
                }
                return true;
            }
            return true;
        }
        if ui.global::<State>().get_backstage() {
            if key_is(t, Key::Escape) {
                self.command("backstage-close");
            }
            return true;
        }
        if !dialog.is_empty() {
            return self.dialog_key(&dialog, t, m);
        }
        if self.ref_pick.is_some() && key_is(t, Key::Escape) {
            // picking for Select Data Source: back to the dialog
            if let Some(field) = self.ref_pick.take().and_then(|k| k.strip_prefix("sd-").map(|f| f.to_string())) {
                self.sd_pick_done(&field, true);
                return true;
            }
            self.ref_pick = None;
            self.status.clear();
            self.refresh();
            return true;
        }
        if self.note_edit.is_some() && key_is(t, Key::Escape) {
            self.note_commit();
            self.refresh();
            return true;
        }
        if let Some(h) = self.chart_key(t, m.ctrl) {
            return h;
        }
        if let Some(h) = self.slicer_key(t, m) {
            return h;
        }
        // Key tips (Alt sequences)
        if key_is(t, Key::Alt) {
            self.alt_down_clean = true;
            return true;
        }
        if let Some(seq) = self.keytip.clone() {
            if key_is(t, Key::Escape) {
                self.keytip = None;
                self.refresh();
                return true;
            }
            if t.chars().count() == 1 && t.chars().next().map(|c| c.is_alphanumeric()).unwrap_or(false) {
                let s = format!("{}{}", seq, t.to_ascii_uppercase());
                self.keytip_step(&s);
                return true;
            }
            self.keytip = None;
        }
        self.alt_down_clean = false;
        if m.alt && !m.ctrl && t.chars().count() == 1 && t.chars().next().unwrap().is_ascii_alphabetic() && !m.shift {
            let s = t.to_ascii_uppercase();
            self.keytip = Some(String::new());
            self.keytip_step(&s);
            return true;
        }
        let ctrl = m.ctrl;
        let shift = m.shift;
        let sel = self.sel();
        let cur = self.cursor();
        let lower = t.to_lowercase();
        // --- navigation ---
        let arrows = [(Key::UpArrow, -1i32, 0i32), (Key::DownArrow, 1, 0), (Key::LeftArrow, 0, -1), (Key::RightArrow, 0, 1)];
        for (k, dr, dc) in arrows {
            if key_is(t, k) {
                if m.alt && shift && !ctrl {
                    if dc == 1 {
                        self.command("group");
                    } else if dc == -1 {
                        self.command("ungroup");
                    }
                    return true;
                }
                if m.alt && dr == 1 && self.cursor_list().is_some() {
                    // Alt+Down on a cell with a validation list opens the list
                    self.open_validation_list();
                    return true;
                }
                if m.alt && dr == 1 && self.pivot_arrow(cur.0, cur.1).is_some() {
                    let (cx, ry) = (self.layout.col_pos(cur.1).map_or(100.0, |p| p.0), self.layout.row_pos(cur.0).map_or(0.0, |p| p.0 + p.1));
                    let (ax, ay) = { let ui = self.ui(); let st = ui.global::<State>(); (st.get_grid_abs_x(), st.get_grid_abs_y()) };
                    self.open_pivot_arrow(cur.0, cur.1, ax + cx, ay + ry);
                    return true;
                }
                if m.alt && dr == 1 {
                    // Alt+Down: open AutoFilter dropdown
                    {
                        if self.wb.sheet().filter_button(cur.0, cur.1).is_some() {
                            let (x, y) = self.layout.col_pos(cur.1).map(|(x, w)| (x + w, 0.0)).unwrap_or((100.0, 0.0));
                            let yy = self.layout.row_pos(cur.0).map(|(y, h)| y + h).unwrap_or(0.0) + y + 160.0;
                            self.open_filter_popup(cur.0, cur.1, x + 40.0, yy);
                            return true;
                        }
                    }
                }
                self.move_by(dr, dc, shift, ctrl);
                return true;
            }
        }
        if key_is(t, Key::PageDown) || key_is(t, Key::PageUp) {
            let down = key_is(t, Key::PageDown);
            if ctrl {
                self.command(if down { "next-sheet" } else { "prev-sheet" });
                return true;
            }
            if m.alt {
                let n = self.layout.cols.iter().filter(|c| c.0 >= self.wb.sheet().freeze_cols).count().max(1) as i32;
                self.page(0, if down { n } else { -n }, shift);
                return true;
            }
            let n = self.layout.rows.iter().filter(|r| r.0 >= self.wb.sheet().freeze_rows).count().max(2) as i32 - 1;
            self.page(if down { n } else { -n }, 0, shift);
            return true;
        }
        if key_is(t, Key::Home) {
            let sh = self.wb.sheet();
            let target = if ctrl { (sh.freeze_rows.min(MAX_ROWS - 1), sh.freeze_cols.min(MAX_COLS - 1)) } else { (cur.0, sh.freeze_cols.min(cur.1)) };
            let target = if ctrl && sh.freeze_rows == 0 && sh.freeze_cols == 0 { (0, 0) } else { target };
            self.go(target, shift);
            return true;
        }
        if key_is(t, Key::End) && ctrl {
            let (ur, uc) = self.wb.sheet().used_extent();
            self.go((ur.saturating_sub(1), uc.saturating_sub(1)), shift);
            return true;
        }
        if key_is(t, Key::Return) {
            if self.marquee && self.clip.is_some() && !ctrl {
                self.command("paste");
                self.marquee = false;
                self.clip = None;
                return true;
            }
            self.cycle_in_selection(if shift { -1 } else { 1 }, 0);
            return true;
        }
        if key_is(t, Key::Tab) || key_is(t, Key::Backtab) {
            let back = shift || key_is(t, Key::Backtab);
            if !back && self.table_tab() {
                return true;
            }
            self.cycle_in_selection(0, if back { -1 } else { 1 });
            return true;
        }
        if key_is(t, Key::Escape) {
            if self.marquee {
                self.marquee = false;
                self.status.clear();
            }
            self.painter = None;
            self.refresh();
            return true;
        }
        if key_is(t, Key::Delete) {
            self.command("clear-contents");
            return true;
        }
        if key_is(t, Key::Backspace) {
            if shift {
                let c = self.cursor();
                self.set_selection(c, c, c);
                self.refresh();
                return true;
            }
            if ctrl {
                self.ensure_visible(cur.0, cur.1);
                self.refresh();
                return true;
            }
            self.begin_edit(EditMode::Enter, Some(String::new()));
            return true;
        }
        // --- function keys ---
        let fkeys = [
            (Key::F2, "f2"),
            (Key::F4, "f4"),
            (Key::F5, "f5"),
            (Key::F9, "f9"),
            (Key::F11, "f11"),
            (Key::F12, "f12"),
            (Key::F3, "f3"),
            (Key::F1, "f1"),
        ];
        for (k, name) in fkeys {
            if key_is(t, k) && m.alt {
                match (name, ctrl) {
                    ("f1", false) => self.command("chart-quick"),
                    ("f5", false) => self.command("pivot-refresh"),
                    ("f5", true) => self.command("pivot-refresh-all"),
                    ("f9", true) => self.command("calculate-full"),
                    _ => {}
                }
                return true;
            }
            if key_is(t, k) {
                match (name, ctrl, shift) {
                    ("f2", false, false) => self.begin_edit(EditMode::Edit, None),
                    ("f2", false, true) => self.command("note-new"),
                    ("f2", true, false) => self.command("print-preview"),
                    ("f4", true, _) => self.command("close"),
                    ("f4", false, true) => self.command("find-next"),
                    ("f4", false, false) => {
                        if let Some(a) = self.last_action.clone() {
                            self.command(&a);
                        }
                    }
                    ("f5", false, false) => self.command("goto"),
                    ("f5", false, true) => self.command("find"),
                    ("f9", _, true) => self.command("calculate-sheet"),
                    ("f9", _, _) => self.command("calculate"),
                    ("f11", _, true) => self.command("new-sheet"),
                    ("f11", false, false) => self.command("chart-sheet"),
                    ("f12", _, _) => self.command("save-as"),
                    ("f3", true, false) => self.command("name-manager"),
                    ("f3", true, true) => self.command("names-create"),
                    ("f3", false, false) => self.open_menu("names", 110.0, 180.0),
                    ("f3", false, true) => self.command("insert-function"),
                    ("f1", true, _) => self.command("toggle-ribbon"),
                    _ => {}
                }
                return true;
            }
        }
        // --- Ctrl shortcuts ---
        if ctrl {
            let key = lower.as_str();
            let cmd: Option<&str> = match (key, shift, m.alt) {
                ("v", false, true) => Some("paste-special"),
                ("c", false, false) => Some("copy"),
                ("x", false, false) => Some("cut"),
                ("v", false, false) => Some("paste"),
                ("v", true, false) => Some("paste-values"),
                ("z", false, false) => Some("undo"),
                ("y", false, false) => Some("redo"),
                ("s", false, false) => Some("save"),
                ("o", false, false) => Some("open"),
                ("n", false, false) => Some("new"),
                ("w", false, false) => Some("close"),
                ("p", false, false) => Some("print"),
                ("f", false, false) => Some("find"),
                ("h", false, false) => Some("replace"),
                ("g", false, false) => Some("goto"),
                ("a", false, false) => Some("ctrl-a"),
                ("b", false, false) | ("2", false, false) => Some("bold"),
                ("i", false, false) | ("3", false, false) => Some("italic"),
                ("u", false, false) | ("4", false, false) => Some("underline"),
                ("5", false, false) => Some("strike"),
                ("1", false, false) => Some("format-cells"),
                ("f", true, false) | ("p", true, false) => Some("format-cells:font"),
                ("d", false, false) => Some("fill-down"),
                ("r", false, false) => Some("fill-right"),
                ("l", true, false) => Some("filter"),
                ("9", false, false) => Some("hide-rows"),
                ("0", false, false) => Some("hide-cols"),
                ("9", true, false) | ("(", _, false) => Some("unhide-rows"),
                ("0", true, false) | (")", _, false) => Some("unhide-cols"),
                ("8", false, false) => Some("toggle-outline-symbols"),
                ("`", false, false) | ("¬", _, false) => Some("show-formulas"),
                ("~", _, false) | ("`", true, false) => Some("fmt-general"),
                ("$", _, false) | ("4", true, false) => Some("fmt-currency"),
                ("%", _, false) | ("5", true, false) => Some("fmt-percent"),
                ("^", _, false) | ("6", true, false) => Some("fmt-scientific"),
                ("#", _, false) | ("3", true, false) => Some("fmt-date"),
                ("@", _, false) | ("2", true, false) => Some("fmt-time"),
                ("!", _, false) | ("1", true, false) => Some("fmt-number"),
                ("&", _, false) | ("7", true, false) => Some("border-outside"),
                ("_", _, false) | ("-", true, false) => Some("border-none"),
                ("-", false, false) => Some("delete-cells-dialog"),
                ("+", _, false) | ("=", true, false) => Some("insert-cells-dialog"),
                ("*", _, false) => Some("select-region"),
                (" ", false, false) => Some("select-cols"),
                (" ", true, false) => Some("select-all"),
                (";", false, false) => Some("insert-date"),
                (":", _, false) | (";", true, false) => Some("insert-time"),
                ("'", false, false) => Some("copy-formula-above"),
                ("\"", _, false) | ("'", true, false) => Some("copy-value-above"),
                ("u", true, false) => Some("toggle-fbar-size"),
                ("t", false, false) | ("l", false, false) => Some("table-insert"),
                ("k", false, false) => Some("link"),
                ("e", false, false) => Some("flash-fill"),
                _ => None,
            };
            if let Some(c) = cmd {
                self.command(c);
                return true;
            }
            return false;
        }
        if m.alt && (t == "=" || (t == "+" && shift)) {
            self.command("autosum");
            return true;
        }
        if shift && t == " " {
            self.command("select-rows");
            return true;
        }
        if m.alt {
            return false;
        }
        // printable character starts editing
        let printable = !t.is_empty() && t.chars().all(|c| !c.is_control() && !('\u{F700}'..='\u{F8FF}').contains(&c));
        if printable {
            self.begin_edit(EditMode::Enter, Some(t.to_string()));
            let _ = sel;
            return true;
        }
        false
    }

    pub fn on_key_up(&mut self, t: &str) -> bool {
        if key_is(t, Key::Alt) && self.alt_down_clean {
            self.alt_down_clean = false;
            self.keytip = if self.keytip.is_some() { None } else { Some(String::new()) };
            self.refresh();
            return true;
        }
        false
    }

    fn keytip_step(&mut self, seq: &str) {
        let map: &[(&str, &str)] = &[
            ("F", "backstage"),
            ("FS", "save"),
            ("FA", "save-as"),
            ("FO", "open"),
            ("FN", "new"),
            ("FC", "close"),
            ("FX", "exit"),
            ("H", "tab:1"),
            ("HV", "*"),
            ("HVP", "paste"),
            ("HVV", "paste-values"),
            ("HVF", "paste-formulas"),
            ("HVT", "paste-transpose"),
            ("HVR", "paste-formats"),
            ("HVN", "paste-negative"),
            ("HVS", "paste-special"),
            ("HX", "cut"),
            ("HC", "copy"),
            ("HFP", "format-painter"),
            ("H1", "bold"),
            ("H2", "italic"),
            ("H3", "underline"),
            ("HB", "*"),
            ("HBA", "border-all"),
            ("HBN", "border-none"),
            ("HBO", "border-bottom"),
            ("HBP", "border-top"),
            ("HBL", "border-left"),
            ("HBR", "border-right"),
            ("HBS", "border-outside"),
            ("HBT", "border-thick-box"),
            ("HBB", "border-bottom_double"),
            ("HBH", "border-thick-bottom"),
            ("HBD", "border-top_bottom"),
            ("HBU", "border-top_double_bottom"),
            ("HH", "palette:fill"),
            ("HJ", "cell-styles"),
            ("HF", "*"),
            ("HFC", "palette:font"),
            ("HFG", "font-grow"),
            ("HFK", "font-shrink"),
            ("HFN", "format-cells:font"),
            ("HFD", "*"),
            ("WE", "*"),
            ("WEF", "focus-cell"),
            ("HFDF", "find"),
            ("HFDR", "replace"),
            ("HFDG", "goto"),
            ("HA", "*"),
            ("HAL", "align-left"),
            ("HAC", "align-center"),
            ("HAR", "align-right"),
            ("HAT", "valign-top"),
            ("HAM", "valign-middle"),
            ("HAB", "valign-bottom"),
            ("HW", "wrap"),
            ("HM", "*"),
            ("HMC", "merge-center"),
            ("HMA", "merge-across"),
            ("HMM", "merge-cells"),
            ("HMU", "unmerge"),
            ("H5", "indent-inc"),
            ("H6", "indent-dec"),
            ("HN", "menu:numfmt"),
            ("HK", "fmt-comma"),
            ("HP", "fmt-percent"),
            ("HA1", "fmt-accounting"),
            ("H0", "dec-inc"),
            ("H9", "dec-dec"),
            ("HL", "menu:cond"),
            ("HI", "*"),
            ("HII", "insert-cells-dialog"),
            ("HIR", "insert-rows"),
            ("HIC", "insert-cols"),
            ("HIS", "new-sheet"),
            ("HD", "*"),
            ("HDD", "delete-cells-dialog"),
            ("HDR", "delete-rows"),
            ("HDC", "delete-cols"),
            ("HDS", "delete-sheet"),
            ("HO", "*"),
            ("HOH", "row-height"),
            ("HOA", "autofit-rows"),
            ("HOW", "col-width"),
            ("HOI", "autofit-cols"),
            ("HOR", "rename-sheet"),
            ("HOE", "format-cells"),
            ("HU", "*"),
            ("HUS", "autosum"),
            ("HUA", "autosum:AVERAGE"),
            ("HUC", "autosum:COUNT"),
            ("HUM", "autosum:MAX"),
            ("HUI", "autosum:MIN"),
            ("HE", "*"),
            ("HEA", "clear-all"),
            ("HEF", "clear-formats"),
            ("HEC", "clear-contents"),
            ("HS", "*"),
            ("HSS", "sort-az"),
            ("HSO", "sort-za"),
            ("HSU", "sort-dialog"),
            ("HSF", "filter"),
            ("HSC", "filter-clear"),
            ("HSY", "filter-reapply"),
            ("A", "tab:3"),
            ("AS", "*"),
            ("ASA", "sort-az"),
            ("ASD", "sort-za"),
            ("ASS", "sort-dialog"),
            ("AT", "filter"),
            ("AC", "filter-clear"),
            ("AY", "filter-reapply"),
            ("AE", "text-to-columns"),
            ("AM", "remove-duplicates"),
            ("AG", "*"),
            ("AGG", "group"),
            ("AU", "*"),
            ("AUU", "ungroup"),
            ("AUC", "clear-outline"),
            ("AJ", "show-detail"),
            ("AH", "hide-detail"),
            ("M", "tab:2"),
            ("MU", "*"),
            ("MUS", "autosum"),
            ("MF", "insert-function"),
            ("MH", "show-formulas"),
            ("MB", "calculate"),
            ("W", "tab:4"),
            ("WF", "*"),
            ("WFF", "freeze-toggle"),
            ("WFR", "freeze-top-row"),
            ("WFC", "freeze-first-col"),
            ("WV", "*"),
            ("WVG", "toggle-gridlines"),
            ("WVF", "toggle-formula-bar"),
            ("WVH", "toggle-headings"),
            ("WQ", "zoom-in"),
            ("WJ", "zoom-100"),
            ("WG", "zoom-selection"),
            ("E", "*"),
            ("ES", "paste-special"),
            ("ED", "delete-cells-dialog"),
            ("EA", "*"),
            ("EAA", "clear-all"),
            ("EAF", "clear-formats"),
            ("EAC", "clear-contents"),
            ("I", "*"),
            ("IR", "insert-rows"),
            ("IC", "insert-cols"),
            ("O", "*"),
            ("OC", "*"),
            ("OCA", "autofit-cols"),
            ("ORA", "autofit-rows"),
            ("OR", "*"),
            ("OE", "format-cells"),
        ];
        match map.iter().find(|(k, _)| *k == seq) {
            Some((_, "*")) => {
                self.keytip = Some(seq.to_string());
            }
            Some((_, cmd)) => {
                let is_tab = cmd.starts_with("tab:");
                if let Some(tab) = cmd.strip_prefix("tab:") {
                    self.ui().global::<State>().set_ribbon_tab(tab.parse().unwrap_or(1));
                    self.keytip = Some(seq.to_string());
                } else {
                    self.keytip = None;
                }
                if !is_tab {
                    if let Some(p) = cmd.strip_prefix("palette:") {
                        let (x, y) = (300.0, 140.0);
                        self.open_palette(p, x, y);
                    } else if let Some(mn) = cmd.strip_prefix("menu:") {
                        self.open_menu(mn, 380.0, 140.0);
                    } else {
                        self.command(cmd);
                    }
                }
            }
            None => {
                self.keytip = None;
            }
        }
        self.refresh();
    }

    fn dialog_key(&mut self, dialog: &str, t: &str, m: Mods) -> bool {
        if dialog == "select-data" && (key_is(t, Key::Escape) || key_is(t, Key::Return)) {
            let sub = self.ui().global::<Dlg>().get_sd_sub().to_string();
            let cmd = match (sub.is_empty(), key_is(t, Key::Escape)) {
                (true, true) => "sd-cancel",
                (true, false) => "sd-ok",
                (false, true) => "sd-sub-cancel",
                (false, false) => "sd-sub-ok",
            };
            self.command(cmd);
            return true;
        }
        if key_is(t, Key::Escape) {
            self.command(match &*dialog {
                "name-edit" => "name-cancel",
                "settings" => "set-cancel",
                "import" => "import-cancel",
                _ => "dialog-cancel",
            });
            return true;
        }
        if dialog == "function" {
            for (k, by) in [(Key::UpArrow, -1), (Key::DownArrow, 1), (Key::PageUp, -15), (Key::PageDown, 15)] {
                if key_is(t, k) {
                    self.fn_step(by);
                    return true;
                }
            }
        }
        if dialog == "name-manager" {
            let __ui = self.ui();
            let d = __ui.global::<Dlg>();
            if key_is(t, Key::UpArrow) {
                d.set_nm_sel((d.get_nm_sel() - 1).max(0));
                return true;
            }
            if key_is(t, Key::DownArrow) {
                d.set_nm_sel((d.get_nm_sel() + 1).min(slint::Model::row_count(&d.get_nm_rows()) as i32 - 1));
                return true;
            }
            if key_is(t, Key::Delete) {
                self.command("name-delete");
                return true;
            }
        }
        if key_is(t, Key::Return) {
            let ok = match dialog {
                "paste-special" => "ps-ok",
                "goto" => "goto-ok",
                "slicer-list" => "slicer-list-ok",
                "slicer-settings" => "slicer-settings-ok",
                "format-cells" => "fc-ok",
                "cell-style" => "cs-ok",
                "sort" => "sort-ok",
                "dedupe" => "dd-ok",
                "text-to-columns" => {
                    if self.ui().global::<Dlg>().get_tc_step() < 3 { "tc-next" } else { "tc-ok" }
                }
                "cond-format" => "ce-ok",
                "cond-quick" => "cq-ok",
                "cond-manage" => "cm-ok",
                "insert-cells" => "insert-ok",
                "delete-cells" => "delete-ok",
                "input" => "input-ok",
                "pivot-create" => "pc-ok",
                "table-create" => "table-ok",
                "name-edit" => "name-ok",
                "names-create" => "names-create-ok",
                "name-manager" => "name-edit",
                "pivot-field" => "pf-ok",
                "pivot-filter" => "pvf-ok",
                "pivot-calc" => "pvc-add",
                "pivot-group" => "pvb-ok",
                "pivot-layout" => "pvl-ok",
                // the highlighted button
                "message" => match self.ui().global::<Dlg>().get_msg_buttons() {
                    3 => "msg-save",
                    4 => "msg-saveas",
                    _ => "msg-ok",
                },
                "find" => "find-next",
                "import" => "import-ok",
                "settings" => "set-ok",
                "spelling" => "spelling-scan",
                "function" => "fn-ok",
                "sheet-move" => "sheet-move-ok",
                "filter" => "flt-ok",
                "sheets" => "sheets-ok",
                "file" => "fd-ok",
                _ => "",
            };
            if !ok.is_empty() {
                self.command(ok);
            }
            return true;
        }
        // legacy Alt+E,S,V style: letters choose options in Paste Special
        if dialog == "paste-special" && !m.ctrl {
            let __ui = self.ui();
            let d = __ui.global::<Dlg>();
            match t.to_ascii_lowercase().as_str() {
                "a" => d.set_ps_what(0),
                "f" => d.set_ps_what(1),
                "v" => d.set_ps_what(2),
                "t" => d.set_ps_what(3),
                "u" => d.set_ps_what(4),
                "h" => d.set_ps_what(5),
                "w" => d.set_ps_what(6),
                "n" => d.set_ps_what(8),
                "o" => d.set_ps_op(0),
                "d" => d.set_ps_op(1),
                "s" => d.set_ps_op(2),
                "m" => d.set_ps_op(3),
                "i" => d.set_ps_op(4),
                "b" => d.set_ps_skip(!d.get_ps_skip()),
                "e" => d.set_ps_transpose(!d.get_ps_transpose()),
                _ => return false,
            }
            return true;
        }
        if dialog == "insert-cells" || dialog == "delete-cells" {
            let __ui = self.ui();
            let d = __ui.global::<Dlg>();
            match t.to_ascii_lowercase().as_str() {
                "i" | "l" => d.set_ins_mode(0),
                "d" | "u" => d.set_ins_mode(1),
                "r" => d.set_ins_mode(2),
                "c" => d.set_ins_mode(3),
                _ => return false,
            }
            return true;
        }
        false
    }

    // -----------------------------------------------------------------------
    // Movement
    // -----------------------------------------------------------------------
    pub fn move_by(&mut self, dr: i32, dc: i32, extend: bool, jump: bool) {
        let sh = self.wb.sheet();
        let from = if extend { sh.sel_end } else { sh.cursor };
        let mut target = if jump {
            tabula::ops::ctrl_jump(sh, from.0, from.1, dr, dc)
        } else {
            let mut r = from.0 as i64;
            let mut c = from.1 as i64;
            // skip hidden rows/cols and merged areas
            loop {
                r += dr as i64;
                c += dc as i64;
                if r < 0 || c < 0 || r >= MAX_ROWS as i64 || c >= MAX_COLS as i64 {
                    r = r.clamp(0, MAX_ROWS as i64 - 1);
                    c = c.clamp(0, MAX_COLS as i64 - 1);
                    break;
                }
                if (dr != 0 && sh.row_hidden(r as u32)) || (dc != 0 && sh.col_hidden(c as u32)) {
                    continue;
                }
                if !extend && !tabula::protect::selectable(&self.wb, self.wb.active, r as u32, c as u32) {
                    continue;
                }
                if !extend {
                    if let Some(m) = sh.merge_at(from.0, from.1) {
                        if m.contains(r as u32, c as u32) {
                            continue;
                        }
                    }
                }
                break;
            }
            (r as u32, c as u32)
        };
        if !extend {
            if let Some(m) = sh.merge_at(target.0, target.1) {
                target = (m.r1, m.c1);
            }
        }
        self.go(target, extend);
    }

    pub fn go(&mut self, target: (u32, u32), extend: bool) {
        if extend {
            let sh = self.wb.sheet_mut();
            sh.sel_end = target;
            self.ensure_visible(target.0, target.1);
        } else {
            self.select_cell(target.0, target.1);
        }
        self.refresh();
    }

    fn page(&mut self, dr: i32, dc: i32, extend: bool) {
        let sh = self.wb.sheet_mut();
        sh.off_x = 0.0;
        sh.off_y = 0.0;
        if dr != 0 {
            sh.top_row = (sh.top_row as i64 + dr as i64).clamp(sh.freeze_rows as i64, MAX_ROWS as i64 - 1) as u32;
        }
        if dc != 0 {
            sh.left_col = (sh.left_col as i64 + dc as i64).clamp(sh.freeze_cols as i64, MAX_COLS as i64 - 1) as u32;
        }
        let from = if extend { sh.sel_end } else { sh.cursor };
        let r = (from.0 as i64 + dr as i64).clamp(0, MAX_ROWS as i64 - 1) as u32;
        let c = (from.1 as i64 + dc as i64).clamp(0, MAX_COLS as i64 - 1) as u32;
        self.go((r, c), extend);
    }

    /// Enter/Tab movement: inside a multi-cell selection the cursor cycles through it.
    pub fn cycle_in_selection(&mut self, dr: i32, dc: i32) {
        let sel = self.sel();
        let (r, c) = self.cursor();
        if sel.rows() == 1 && sel.cols() == 1 {
            // Tab goes from one cell that can be changed to the next on a protected sheet
            if dc != 0 && self.wb.sheet().protected() {
                if let Some(to) = self.next_unlocked(dc < 0) {
                    self.go(to, false);
                    return;
                }
            }
            self.move_by(dr, dc, false, false);
            return;
        }
        let (mut nr, mut nc) = (r as i64 + dr as i64, c as i64 + dc as i64);
        if dr != 0 {
            if nr > sel.r2 as i64 {
                nr = sel.r1 as i64;
                nc += 1;
                if nc > sel.c2 as i64 {
                    nc = sel.c1 as i64;
                }
            } else if nr < sel.r1 as i64 {
                nr = sel.r2 as i64;
                nc -= 1;
                if nc < sel.c1 as i64 {
                    nc = sel.c2 as i64;
                }
            }
        } else if nc > sel.c2 as i64 {
            nc = sel.c1 as i64;
            nr += 1;
            if nr > sel.r2 as i64 {
                nr = sel.r1 as i64;
            }
        } else if nc < sel.c1 as i64 {
            nc = sel.c2 as i64;
            nr -= 1;
            if nr < sel.r1 as i64 {
                nr = sel.r2 as i64;
            }
        }
        self.wb.sheet_mut().cursor = (nr as u32, nc as u32);
        self.ensure_visible(nr as u32, nc as u32);
        self.refresh();
    }

    // -----------------------------------------------------------------------
    // Editing
    // -----------------------------------------------------------------------
    pub fn begin_edit(&mut self, mode: EditMode, initial: Option<String>) {
        self.begin_edit_at(mode, initial, false);
    }

    /// Editing started by a click in the formula bar: the caret (or a drag selection) stays
    /// where the click put it.
    pub fn begin_edit_keep_caret(&mut self) {
        self.begin_edit_inner(EditMode::Edit, None, true, false);
    }

    pub fn begin_edit_at(&mut self, mode: EditMode, initial: Option<String>, in_bar: bool) {
        self.begin_edit_inner(mode, initial, in_bar, true);
    }

    fn begin_edit_inner(&mut self, mode: EditMode, initial: Option<String>, in_bar: bool, caret_to_end: bool) {
        if self.pivot_blocks_edit() {
            self.refresh();
            return;
        }
        let si = self.wb.active;
        let (r, c) = self.cursor();
        if tabula::protect::locked(&self.wb, si, r, c) {
            self.refuse();
            return;
        }
        self.ensure_visible(r, c);
        let text = match initial {
            Some(t) => t,
            None if tabula::protect::formula_hidden(&self.wb, si, r, c) => String::new(),
            None => self.wb.input_text(si, r, c),
        };
        self.drag = Drag::None;
        self.edit = Some(Edit { sheet: si, r, c, mode, in_bar, point: None });
        self.status.clear();
        let ui = self.ui();
        let st = ui.global::<State>();
        st.set_edit_text(text.clone().into());
        st.set_editing(true);
        st.set_edit_in_bar(in_bar);
        self.refresh();
        let st = ui.global::<State>();
        if !caret_to_end {
            return;
        }
        st.set_edit_focus_serial(st.get_edit_focus_serial() + 1);
        st.set_edit_caret(text.len() as i32);
        st.set_edit_caret_serial(st.get_edit_caret_serial() + 1);
    }

    pub fn edit_text(&self) -> String {
        self.ui().global::<State>().get_edit_text().to_string()
    }

    pub fn commit_edit(&mut self, dr: i32, dc: i32, fill_selection: bool) {
        let Some(e) = self.edit.take() else { return };
        self.flash = None;
        self.flash_no = None;
        let text = self.edit_text();
        let text = autoclose_parens(&text);
        // validate formula
        if let Some(f) = text.strip_prefix('=') {
            if !f.is_empty() {
                if let Err(err) = tabula::formula::parse(f) {
                    self.edit = Some(e);
                    self.message("Tabula", &format!("There's a problem with this formula.\n\n{}", err));
                    return;
                }
            }
        }
        self.checkpoint();
        if fill_selection {
            for sel in self.sel_areas() {
                tabula::ops::fill_input(&mut self.wb, e.sheet, sel, &text, (e.r, e.c));
            }
        } else {
            let unformatted = self.wb.sheets[e.sheet].style_id(e.r, e.c) == 0;
            self.wb.set_input(e.sheet, e.r, e.c, &text);
            // Options > Editing: a cell with no formatting of its own takes the formatting of the
            // cell above
            if unformatted && e.r > 0 && self.settings.format_above > 0 && !text.is_empty() {
                let above = self.wb.sheets[e.sheet].style_id(e.r - 1, e.c);
                if above != 0 {
                    let a = self.wb.style(above).clone();
                    let kind = self.settings.format_above;
                    tabula::ops::modify_style(&mut self.wb, e.sheet, Range::cell(e.r, e.c), |s| copy_style_parts(s, &a, kind));
                }
            }
            // Excel turns on wrap when the text contains a line break
            if text.contains('\n') {
                tabula::ops::modify_style(&mut self.wb, e.sheet, Range::cell(e.r, e.c), |s| s.wrap = true);
            }
        }
        self.wb.active = e.sheet;
        // tables take in what's typed beside them, and fill a column with a formula
        tabula::tables::sync_headings(&mut self.wb);
        if !fill_selection && !text.is_empty() && !self.wb.sheets[e.sheet].protected() {
            tabula::tables::after_entry(&mut self.wb, e.sheet, Range::cell(e.r, e.c));
        }
        self.after_change();
        if self.wb.manual_calc {
            // Manual calculation: a new formula still shows its own result, as in Excel
            let cells: Vec<(u32, u32)> = if fill_selection { self.sel_areas().iter().flat_map(|a| (a.r1..=a.r2).flat_map(move |r| (a.c1..=a.c2).map(move |c| (r, c)))).take(100_000).collect() } else { vec![(e.r, e.c)] };
            for (r, c) in cells {
                self.wb.calc_cell(e.sheet, r, c);
            }
        }
        // a formula linking to another workbook reads its value from that file straight away
        if text.starts_with('=') && tabula::links::has_external(&text) {
            for l in tabula::links::list(&self.wb) {
                if l.cells.contains(&(e.sheet, e.r, e.c)) && tabula::links::status(&self.wb, &l) == "OK" {
                    let _ = tabula::links::update_values(&mut self.wb, &l);
                }
            }
        }
        if !fill_selection {
            self.widen_for_numbers(e.r, e.r, e.c, e.c);
        }
        let __ui = self.ui();
        let st = __ui.global::<State>();
        st.set_editing(false);
        st.set_edit_in_bar(false);
        if !fill_selection && (dr != 0 || dc != 0) {
            self.cycle_in_selection(dr, dc);
        }
        self.focus_grid();
        self.recheck_circles();
        self.refresh();
        // data validation: an entry that breaks the cell's rule brings up its alert
        if !fill_selection {
            self.link_typed(e.sheet, e.r, e.c, &text);
            self.validate_entry(e.sheet, e.r, e.c, &text, e.in_bar);
        }
    }

    pub fn cancel_edit(&mut self) {
        if let Some(e) = self.edit.take() {
            self.wb.active = e.sheet;
        }
        self.flash = None;
        self.flash_no = None;
        let __ui = self.ui();
        let st = __ui.global::<State>();
        st.set_editing(false);
        st.set_edit_in_bar(false);
        self.focus_grid();
        self.refresh();
    }

    /// Excel widens a default-width column when a date or formatted number won't fit.
    pub fn widen_for_numbers(&mut self, r1: u32, r2: u32, c1: u32, c2: u32) {
        let si = self.wb.active;
        if !self.wb.sheet().may(tabula::protect::Allow::FormatColumns) {
            return;
        }
        for c in c1..=c2.min(c1 + 200) {
            if self.wb.sheet().col_widths.contains_key(&c) {
                continue;
            }
            let mut need: f32 = 0.0;
            for r in r1..=r2.min(r1 + 5000) {
                let sh = self.wb.sheet();
                if let Some(tabula::value::Value::Number(_)) = sh.value_ref(r, c) {
                    let st = self.wb.style(sh.style_id(r, c));
                    if st.num_fmt.eq_ignore_ascii_case("general") {
                        continue;
                    }
                    let size = st.font_size as f32 / 10.0 * 96.0 / 72.0;
                    let txt = self.wb.display(si, r, c).text;
                    need = need.max(super::render::measure(&txt, &st.font_name, size, st.bold, st.italic) + 6.0);
                }
            }
            if need > self.wb.sheet().def_col_width.unwrap_or(tabula::workbook::DEFAULT_COL_WIDTH) {
                self.wb.sheet_mut().col_widths.insert(c, need.ceil());
            }
        }
    }

    /// Recalculate and re-apply filters after a data change.
    pub fn after_change(&mut self) {
        if self.guard() {
            return;
        }
        tabula::tables::sync_headings(&mut self.wb);
        self.tidy_slicers();
        self.wb.dirty = true;
        self.run_calc(super::calc::CalcKind::Auto);
        self.marquee = self.marquee && self.clip.as_ref().map(|c| !c.cut).unwrap_or(false);
    }

    pub fn on_edit_key(&mut self, t: &str, m: Mods) -> bool {
        let Some(e) = self.edit.clone() else { return false };
        let caret = self.ui().global::<State>().get_edit_cursor().max(0) as usize;
        if !m.ctrl && !m.alt && !m.shift {
            for (k, name) in [(Key::UpArrow, "up"), (Key::DownArrow, "down"), (Key::Tab, "tab"), (Key::Escape, "esc")] {
                if key_is(t, k) && self.hint_key(name) {
                    return true;
                }
            }
        }
        if key_is(t, Key::Return) && !m.ctrl && !m.alt && !m.shift && self.flash_accept() {
            return true;
        }
        if key_is(t, Key::Escape) && self.flash_refuse() {
            return true;
        }
        if m.ctrl && !m.alt && !m.shift && t.eq_ignore_ascii_case("e") {
            self.commit_edit(0, 0, false);
            if self.edit.is_none() {
                self.command("flash-fill");
            }
            return true;
        }
        if key_is(t, Key::Return) {
            if m.alt {
                // newline inside the cell
                let mut s = self.edit_text();
                let c = caret.min(s.len());
                s.insert(c, '\n');
                let __ui = self.ui();
                let st = __ui.global::<State>();
                st.set_edit_text(s.into());
                st.set_edit_caret(c as i32 + 1);
                st.set_edit_caret_serial(st.get_edit_caret_serial() + 1);
                return true;
            }
            self.commit_edit(if m.shift { -1 } else { 1 }, 0, m.ctrl);
            return true;
        }
        if key_is(t, Key::Tab) || key_is(t, Key::Backtab) {
            let back = m.shift || key_is(t, Key::Backtab);
            // in a table's last cell, Tab goes to a new row
            let last = !back && self.wb.sheets[e.sheet].table_at(e.r, e.c).is_some_and(|t| e.r == t.data().r2 && e.c == t.range.c2);
            self.commit_edit(0, if last { 0 } else if back { -1 } else { 1 }, false);
            if last && self.edit.is_none() {
                self.table_tab();
            }
            return true;
        }
        if key_is(t, Key::Escape) {
            self.cancel_edit();
            return true;
        }
        if key_is(t, Key::F3) && !m.ctrl && !m.shift {
            self.open_menu("names", 110.0, 180.0);
            return true;
        }
        if key_is(t, Key::F4) && !m.ctrl {
            let s = self.edit_text();
            let (ns, nc) = tabula::formula::refs::cycle_abs(&s, caret.min(s.len()));
            let __ui = self.ui();
            let st = __ui.global::<State>();
            st.set_edit_text(ns.into());
            st.set_edit_caret(nc as i32);
            st.set_edit_caret_serial(st.get_edit_caret_serial() + 1);
            return true;
        }
        if key_is(t, Key::F2) {
            if let Some(ed) = self.edit.as_mut() {
                ed.mode = if ed.mode == EditMode::Edit { EditMode::Enter } else { EditMode::Edit };
                ed.point = None;
            }
            self.render_chrome();
            return true;
        }
        if m.ctrl && (t == ";" || t == ":") {
            let now = if t == ":" || m.shift { tabula::numfmt::format_number(tabula::numfmt::now_serial().fract(), "hh:mm").text } else { tabula::numfmt::format_number(tabula::numfmt::today_serial(), "dd/mm/yyyy").text };
            self.insert_at_caret(&now, caret);
            return true;
        }
        if m.ctrl && t.eq_ignore_ascii_case("a") && e.mode == EditMode::Enter {
            return false;
        }
        // arrow keys: Enter mode commits & moves, or points at cells in a formula
        let arrows = [(Key::UpArrow, -1i32, 0i32), (Key::DownArrow, 1, 0), (Key::LeftArrow, 0, -1), (Key::RightArrow, 0, 1)];
        for (k, dr, dc) in arrows {
            if key_is(t, k) {
                if e.mode == EditMode::Edit || e.in_bar {
                    return false;
                }
                let text = self.edit_text();
                if text.starts_with('=') && (e.point.is_some() || can_point(&text, caret)) {
                    self.point_move(dr, dc, m.shift, caret);
                    return true;
                }
                self.commit_edit(0, 0, false);
                self.move_by(dr, dc, m.shift, m.ctrl);
                return true;
            }
        }
        false
    }

    fn insert_at_caret(&mut self, s: &str, caret: usize) {
        let mut text = self.edit_text();
        let c = caret.min(text.len());
        text.insert_str(c, s);
        let __ui = self.ui();
        let st = __ui.global::<State>();
        st.set_edit_text(text.into());
        st.set_edit_caret((c + s.len()) as i32);
        st.set_edit_caret_serial(st.get_edit_caret_serial() + 1);
    }

    /// Formula point mode via arrow keys.
    fn point_move(&mut self, dr: i32, dc: i32, extend: bool, caret: usize) {
        let Some(mut e) = self.edit.clone() else { return };
        let text = self.edit_text();
        let (start, end, anchor, cur) = match e.point {
            Some(p) => p,
            None => (caret, caret, (e.r, e.c), (e.r, e.c)),
        };
        let nr = (cur.0 as i64 + dr as i64).clamp(0, MAX_ROWS as i64 - 1) as u32;
        let nc = (cur.1 as i64 + dc as i64).clamp(0, MAX_COLS as i64 - 1) as u32;
        let anchor = if extend { anchor } else { (nr, nc) };
        let rf = ref_text(anchor, (nr, nc), self.wb.active, e.sheet, &self.wb);
        let new = format!("{}{}{}", &text[..start.min(text.len())], rf, &text[end.min(text.len())..]);
        e.point = Some((start, start + rf.len(), anchor, (nr, nc)));
        self.edit = Some(e);
        let __ui = self.ui();
        let st = __ui.global::<State>();
        st.set_edit_text(new.into());
        st.set_edit_caret((start + rf.len()) as i32);
        st.set_edit_caret_serial(st.get_edit_caret_serial() + 1);
        self.set_selection(anchor, (nr, nc), anchor);
        self.ensure_visible(nr, nc);
        self.refresh();
    }

    pub fn on_edit_changed(&mut self) {
        if let Some(e) = self.edit.as_mut() {
            e.point = None;
        }
        // recolour references and their outlines as the formula changes
        let was = !self.formula_refs.is_empty();
        self.update_formula_highlight();
        if was || !self.formula_refs.is_empty() {
            self.render_grid();
        }
        self.update_hints();
        self.update_flash();
    }

    // -----------------------------------------------------------------------
    // Mouse on grid
    // -----------------------------------------------------------------------
    pub fn grid_pointer(&mut self, kind: &str, x: f32, y: f32, shift: bool, ctrl: bool) {
        let (Some(r), Some(c)) = (self.layout.row_at(y), self.layout.col_at(x)) else { return };
        if kind == "up" {
            self.adding_area = false;
        }
        if kind == "down" {
            self.quick_fmt = false;
        }
        if self.pbp_pointer(kind, x, y) {
            return;
        }
        if matches!(kind, "down" | "right") && self.note_edit.is_some() {
            self.note_commit();
        }
        // chart data ranges: drag a range's corner handle, or pick a range for the Format pane
        if kind == "down" && self.sel_chart.is_some() && self.ref_pick.is_none() {
            if let Some(b) = self.ref_handle_at(x, y) {
                self.checkpoint();
                self.drag = Drag::RefResize { series: b.series, which: b.which, r1: b.range.r1, c1: b.range.c1 };
                return;
            }
        }
        if let Drag::RefResize { series, which, r1, c1 } = self.drag {
            match kind {
                "move" => {
                    self.ref_drag_to(series, which, r1, c1, r, c);
                    self.refresh();
                }
                "up" => {
                    self.drag = Drag::None;
                    self.after_change();
                    self.refresh();
                }
                _ => {}
            }
            return;
        }
        if matches!(kind, "down" | "right") && self.slicer_ui.sel.take().is_some() {
            self.refresh();
        }
        if matches!(kind, "down" | "right") && self.sel_chart.is_some() && self.ref_pick.is_none() {
            self.sel_chart = None;
            self.refresh();
        }
        match kind {
            "down" if self.edit.is_none() && self.painter.is_none() && matches!(self.hover_kind(x, y), 1 | 3) => {
                let hk = self.hover_kind(x, y);
                let sh = self.wb.sheet();
                let sel = self.sel();
                let src = if sel.rows() == 1 && sel.cols() == 1 { sh.merge_at(sel.r1, sel.c1).unwrap_or(sel) } else { sel };
                self.drag = if hk == 3 { Drag::Fill { src } } else { Drag::Move { grab: (r, c), src } };
                self.ghost = Some(src);
                self.refresh();
            }
            "down" => {
                // AutoFilter drop-down buttons in the header row
                if self.edit.is_none() {
                    {
                        if self.wb.sheet().filter_button(r, c).is_some() {
                            let z = self.wb.sheet().zoom;
                            if let (Some((cx, cw)), Some((ry, rh))) = (self.layout.col_pos(c), self.layout.row_pos(r)) {
                                if x >= cx + cw - 18.0 * z.max(1.0) && y >= ry + rh - 18.0 {
                                    let __ui = self.ui();
                                    let st = __ui.global::<State>();
                                    let (ax, ay) = (st.get_grid_abs_x(), st.get_grid_abs_y());
                                    self.select_cell(r, c);
                                    self.open_filter_popup(r, c, ax + cx + cw, ay + ry + rh);
                                    return;
                                }
                            }
                        }
                    }
                }
                if self.edit.is_none() && self.pivot_arrow(r, c).is_some() {
                    if let (Some((cx, cw)), Some((ry, rh))) = (self.layout.col_pos(c), self.layout.row_pos(r)) {
                        if x >= cx + cw - 18.0 && y >= ry + rh - 18.0 {
                            let (ax, ay) = { let ui = self.ui(); let st = ui.global::<State>(); (st.get_grid_abs_x(), st.get_grid_abs_y()) };
                            self.open_pivot_arrow(r, c, ax + cx, ay + ry + rh);
                            self.refresh();
                            return;
                        }
                    }
                }
                if self.edit.is_none() && self.pivot_button_hit(r, c, x) {
                    self.pivot_toggle_at(r, c);
                    self.refresh();
                    return;
                }
                // pointing at cells while editing a formula
                if let Some(e) = self.edit.clone() {
                    let text = self.edit_text();
                    let caret = self.ui().global::<State>().get_edit_cursor().max(0) as usize;
                    if text.starts_with('=') && (e.point.is_some() || can_point(&text, caret)) {
                        let (start, end) = match e.point {
                            Some((s, en, _, _)) => (s, en),
                            None => (caret, caret),
                        };
                        let rf = ref_text((r, c), (r, c), self.wb.active, e.sheet, &self.wb);
                        let new = format!("{}{}{}", &text[..start.min(text.len())], rf, &text[end.min(text.len())..]);
                        let mut e2 = e.clone();
                        e2.point = Some((start, start + rf.len(), (r, c), (r, c)));
                        self.edit = Some(e2);
                        let __ui = self.ui();
                        let st = __ui.global::<State>();
                        st.set_edit_text(new.into());
                        st.set_edit_focus_serial(st.get_edit_focus_serial() + 1);
                        st.set_edit_caret((start + rf.len()) as i32);
                        st.set_edit_caret_serial(st.get_edit_caret_serial() + 1);
                        self.drag = Drag::Point;
                        self.set_selection((r, c), (r, c), (r, c));
                        self.refresh();
                        return;
                    }
                    self.commit_edit(0, 0, false);
                }
                self.link_press = if ctrl || shift || self.painter.is_some() || self.ref_pick.is_some() { None } else { self.link_under(x, y).map(|l| (l.0, l.1, std::time::Instant::now())) };
                if ctrl && !shift {
                    self.begin_area();
                }
                if shift {
                    self.wb.sheet_mut().sel_end = (r, c);
                } else {
                    let (mr, mc) = self.wb.sheet().merge_at(r, c).map(|m| (m.r1, m.c1)).unwrap_or((r, c));
                    if !tabula::protect::selectable(&self.wb, self.wb.active, mr, mc) {
                        self.link_press = None;
                        return;
                    }
                    self.select_cell(r, c);
                }
                self.drag = Drag::Cells;
                self.refresh();
            }
            "move" => {
                match self.drag.clone() {
                    Drag::Fill { src } => {
                        let dst = fill_target(src, r, c);
                        if self.ghost != Some(dst) {
                            self.ghost = Some(dst);
                            self.autoscroll(x, y);
                            self.refresh();
                        }
                    }
                    Drag::Move { grab, src } => {
                        let dr = (r as i64 - grab.0 as i64).clamp(-(src.r1 as i64), (MAX_ROWS - 1 - src.r2) as i64);
                        let dc = (c as i64 - grab.1 as i64).clamp(-(src.c1 as i64), (MAX_COLS - 1 - src.c2) as i64);
                        let dst = Range::new((src.r1 as i64 + dr) as u32, (src.c1 as i64 + dc) as u32, (src.r2 as i64 + dr) as u32, (src.c2 as i64 + dc) as u32);
                        if self.ghost != Some(dst) {
                            self.ghost = Some(dst);
                            self.autoscroll(x, y);
                            self.refresh();
                        }
                    }
                    Drag::Cells => {
                        let sh = self.wb.sheet_mut();
                        if sh.sel_end != (r, c) {
                            sh.sel_end = (r, c);
                            self.autoscroll(x, y);
                            self.refresh();
                        }
                    }
                    Drag::Point => {
                        if let Some(mut e) = self.edit.clone() {
                            if let Some((s, en, anchor, cur)) = e.point {
                                if cur != (r, c) {
                                    let text = self.edit_text();
                                    let rf = ref_text(anchor, (r, c), self.wb.active, e.sheet, &self.wb);
                                    let new = format!("{}{}{}", &text[..s.min(text.len())], rf, &text[en.min(text.len())..]);
                                    e.point = Some((s, s + rf.len(), anchor, (r, c)));
                                    self.edit = Some(e);
                                    let __ui = self.ui();
                                    let st = __ui.global::<State>();
                                    st.set_edit_text(new.into());
                                    st.set_edit_caret((s + rf.len()) as i32);
                                    st.set_edit_caret_serial(st.get_edit_caret_serial() + 1);
                                    self.set_selection(anchor, (r, c), anchor);
                                    self.refresh();
                                }
                            }
                        }
                    }
                    _ => {}
                }
            }
            "up" if matches!(self.drag, Drag::Fill { .. } | Drag::Move { .. }) => {
                let drag = std::mem::replace(&mut self.drag, Drag::None);
                let ghost = self.ghost.take();
                match (drag, ghost) {
                    (Drag::Fill { src }, Some(dst)) if dst != src => self.do_autofill(src, dst, ctrl),
                    (Drag::Move { src, .. }, Some(dst)) if dst != src => {
                        let si = self.wb.active;
                        let sh = self.wb.sheet();
                        let conflict = (dst.r1..=dst.r2).any(|rr| (dst.c1..=dst.c2).any(|cc| !src.contains(rr, cc) && !sh.is_blank_at(rr, cc)));
                        self.pending_move = Some((src, dst, ctrl));
                        if conflict {
                            let __ui = self.ui();
                            let d = __ui.global::<Dlg>();
                            d.set_msg_title("Tabula".into());
                            d.set_msg_text("There's already data here. Do you want to replace it?".into());
                            d.set_msg_buttons(2);
                            self.confirm = Some("move".into());
                            self.set_dialog("message");
                        } else {
                            self.finish_move();
                        }
                        let _ = si;
                    }
                    _ => {}
                }
                self.refresh();
            }
            "up" => {
                if self.drag == Drag::Cells {
                    if let Some(p) = self.painter.take() {
                        self.checkpoint();
                        let sel = self.sel();
                        let si = self.wb.active;
                        tabula::ops::paste(&mut self.wb, &p, si, sel, tabula::ops::PasteOpts { what: tabula::ops::PasteWhat::Formats, ..Default::default() });
                        self.after_change();
                    }
                }
                self.drag = Drag::None;
                // a click on a linked cell follows the link; holding the button down selects it
                if let Some((lr, lc, t)) = self.link_press.take() {
                    if t.elapsed().as_millis() < 700 && self.edit.is_none() && self.link_under(x, y).is_some_and(|l| (l.0, l.1) == (lr, lc)) {
                        if let Some((_, _, l)) = self.link_under(x, y) {
                            self.follow_link(&l);
                        }
                    }
                }
                self.refresh();
            }
            "double" if self.edit.is_none() && self.hover_kind(x, y) == 3 => {
                self.drag = Drag::None;
                self.ghost = None;
                let sel = self.sel();
                if let Some(dst) = tabula::fill::auto_extent(&self.wb, self.wb.active, sel) {
                    self.do_autofill(sel, dst, false);
                }
                self.refresh();
            }
            "double" => {
                self.drag = Drag::None;
                if self.edit.is_none() && self.pivot_at(self.wb.active, r, c).is_some() {
                    self.select_cell(r, c);
                    // (on the button itself, each click has done its work already)
                    if !self.pivot_button_hit(r, c, x) && !self.pivot_toggle_at(r, c) {
                        self.command("pivot-details");
                    }
                    self.refresh();
                    return;
                }
                if self.edit.is_none() {
                    self.select_cell(r, c);
                    self.begin_edit(EditMode::Edit, None);
                }
            }
            "right" => {
                if !self.sel_areas().iter().any(|a| a.contains(r, c)) {
                    self.select_cell(r, c);
                } else {
                    // keep the selection (as Excel does) but make the clicked cell the active one,
                    // so it's clear which cell the menu's commands start from
                    let (r, c) = self.wb.sheet().merge_at(r, c).map(|m| (m.r1, m.c1)).unwrap_or((r, c));
                    self.wb.sheet_mut().cursor = (r, c);
                }
                self.refresh();
            }
            _ => {}
        }
    }

    fn autoscroll(&mut self, x: f32, y: f32) {
        let sh = self.wb.sheet_mut();
        if y >= self.view_h - 4.0 || y < 0.0 {
            sh.off_y = 0.0;
        }
        if x >= self.view_w - 4.0 || x < 0.0 {
            sh.off_x = 0.0;
        }
        if y > 0.0 && y >= self.view_h - 4.0 && sh.top_row < MAX_ROWS - 1 {
            sh.top_row += 1;
        } else if y < 0.0 && sh.top_row > sh.freeze_rows {
            sh.top_row -= 1;
        }
        if x >= self.view_w - 4.0 && sh.left_col < MAX_COLS - 1 {
            sh.left_col += 1;
        } else if x < 0.0 && sh.left_col > sh.freeze_cols {
            sh.left_col -= 1;
        }
    }

    pub fn grid_scroll(&mut self, dx: f32, dy: f32, ctrl: bool, shift: bool) {
        if std::env::var("TABULA_DEBUG").is_ok() { eprintln!("wheel dx={dx} dy={dy}"); }
        if ctrl {
            let z = self.wb.sheet().zoom;
            let nz = if dy > 0.0 { z + 0.1 } else { z - 0.1 };
            self.wb.sheet_mut().zoom = nz.clamp(0.1, 4.0);
            self.refresh();
            return;
        }
        let (dx, dy) = if shift { (dy, dx) } else { (dx, dy) };
        // pixel deltas (wheel notches arrive as larger steps); content follows the pointer device exactly
        let moved_r = if dy != 0.0 { self.scroll_px(false, -dy) } else { false };
        let moved_c = if dx != 0.0 { self.scroll_px(true, -dx) } else { false };
        if moved_r || moved_c {
            self.refresh();
        } else {
            self.refresh_offsets();
        }
    }

    /// Scroll by pixels; returns true if the first visible row/column changed.
    pub fn scroll_px(&mut self, cols: bool, px: f32) -> bool {
        let sh = self.wb.sheet_mut();
        let z = sh.zoom;
        let (freeze, max) = if cols { (sh.freeze_cols, MAX_COLS) } else { (sh.freeze_rows, MAX_ROWS) };
        let mut idx = if cols { sh.left_col } else { sh.top_row }.max(freeze);
        let mut off = if cols { sh.off_x } else { sh.off_y } + px;
        let size = |sh: &tabula::workbook::Sheet, i: u32| (if cols { sh.col_width(i) } else { sh.row_height(i) }) * z;
        let start = idx;
        loop {
            let w = size(sh, idx);
            if off >= w && w >= 0.0 {
                if idx + 1 >= max {
                    off = 0.0;
                    break;
                }
                off -= w;
                idx += 1;
                continue;
            }
            if off < 0.0 {
                if idx <= freeze {
                    off = 0.0;
                    break;
                }
                idx -= 1;
                off += size(sh, idx);
                continue;
            }
            break;
        }
        if cols {
            sh.left_col = idx;
            sh.off_x = off;
        } else {
            sh.top_row = idx;
            sh.off_y = off;
        }
        idx != start
    }

    /// Scroll-bar thumb: fractional row/column index for smooth dragging.
    pub fn scroll_to(&mut self, cols: bool, v: f32) {
        let sh = self.wb.sheet_mut();
        let z = sh.zoom;
        let (freeze, max) = if cols { (sh.freeze_cols, MAX_COLS) } else { (sh.freeze_rows, MAX_ROWS) };
        let v = v.max(freeze as f32);
        let idx = (v.floor() as u32).clamp(freeze, max - 1);
        let frac = v - v.floor();
        let size = (if cols { sh.col_width(idx) } else { sh.row_height(idx) }) * z;
        let old = if cols { sh.left_col } else { sh.top_row };
        if cols {
            sh.left_col = idx;
            sh.off_x = frac * size;
        } else {
            sh.top_row = idx;
            sh.off_y = frac * size;
        }
        if old != idx {
            self.refresh();
        } else {
            self.refresh_offsets();
        }
    }

    /// 0 = normal, 1 = over the selection border (move), 3 = over the fill handle.
    pub fn hover_kind(&self, x: f32, y: f32) -> i32 {
        if self.edit.is_some() {
            return 0;
        }
        if let Some(h) = self.pbp_hit(x, y) {
            return if h.vertical { 4 } else { 5 };
        }
        if let Some((hx, hy)) = self.handle_at {
            if (x - hx).abs() <= 5.0 && (y - hy).abs() <= 5.0 {
                return 3;
            }
        }
        if let Some((x1, y1, x2, y2)) = self.sel_box {
            let outer = x >= x1 - 4.0 && x <= x2 + 4.0 && y >= y1 - 4.0 && y <= y2 + 4.0;
            let inner = x > x1 + 3.0 && x < x2 - 3.0 && y > y1 + 3.0 && y < y2 - 3.0;
            if outer && !inner {
                return 1;
            }
        }
        if self.painter.is_none() && self.link_under(x, y).is_some() {
            return 6;
        }
        0
    }

    pub fn do_autofill(&mut self, src: Range, dst: Range, ctrl: bool) {
        self.checkpoint();
        let si = self.wb.active;
        let out = tabula::fill::autofill(&mut self.wb, si, src, dst, ctrl);
        self.widen_for_numbers(out.r1, out.r2, out.c1, out.c2);
        let cur = self.cursor();
        self.set_selection((out.r1, out.c1), (out.r2, out.c2), if out.contains(cur.0, cur.1) { cur } else { (out.r1, out.c1) });
        self.after_change();
    }

    /// What's said beside the pointer while cells are dragged.
    pub fn drag_tip(&self) -> String {
        match (&self.drag, self.ghost) {
            // the rows or columns it adds (or, dragging back, leaves)
            (Drag::Fill { src }, Some(g)) if g != *src => {
                if g.rows() == src.rows() {
                    counted(if g.cols() > src.cols() { g.cols() - src.cols() } else { g.cols() }, "column")
                } else {
                    counted(if g.rows() > src.rows() { g.rows() - src.rows() } else { g.rows() }, "row")
                }
            }
            (Drag::Move { src, .. }, Some(g)) if g != *src => g.to_a1(),
            (Drag::Cells | Drag::Point, _) => {
                let s = self.sel();
                match (s.rows(), s.cols()) {
                    (1, 1) => String::new(),
                    (r, 1) => counted(r, "row"),
                    (1, c) => counted(c, "column"),
                    (r, c) => format!("{} × {}", counted(r, "row"), counted(c, "column")),
                }
            }
            _ => String::new(),
        }
    }

    pub fn finish_move(&mut self) {
        let Some((src, dst, copy)) = self.pending_move.take() else { return };
        self.checkpoint();
        let si = self.wb.active;
        let clip = tabula::ops::copy(&self.wb, si, src, !copy);
        tabula::ops::paste(&mut self.wb, &clip, si, Range::cell(dst.r1, dst.c1), tabula::ops::PasteOpts::default());
        let cur = self.cursor();
        let nc = ((cur.0 as i64 + dst.r1 as i64 - src.r1 as i64) as u32, (cur.1 as i64 + dst.c1 as i64 - src.c1 as i64) as u32);
        self.set_selection((dst.r1, dst.c1), (dst.r2, dst.c2), nc);
        self.after_change();
        self.refresh();
    }

    // -----------------------------------------------------------------------
    // Headers: select / resize
    // -----------------------------------------------------------------------
    pub fn near_border(&self, is_col: bool, pos: f32) -> Option<(u32, f32, f32)> {
        if !self.wb.sheet().may(if is_col { tabula::protect::Allow::FormatColumns } else { tabula::protect::Allow::FormatRows }) {
            return None;
        }
        if is_col {
            self.layout.cols.iter().find(|(_, x, w)| (pos - (x + w)).abs() <= 4.0).map(|(c, x, w)| (*c, *x, *w))
        } else {
            self.layout.rows.iter().find(|(_, y, h)| (pos - (y + h)).abs() <= 3.0).map(|(r, y, h)| (*r, *y, *h))
        }
    }

    /// A right-click while a menu is open: close it and open the right menu where the pointer is,
    /// as if the menu hadn't been there. Positions are window coordinates.
    pub fn menu_right_click(&mut self, ax: f32, ay: f32) {
        let (gx, gy, chh, rhw, heads) = {
            let ui = self.ui();
            let st = ui.global::<crate::State>();
            (st.get_grid_abs_x(), st.get_grid_abs_y(), st.get_col_header_h(), st.get_row_header_w(), st.get_show_headings())
        };
        let (x, y) = (ax - gx, ay - gy);
        let inside_x = x >= 0.0 && x < self.view_w;
        let inside_y = y >= 0.0 && y < self.view_h;
        if inside_x && inside_y {
            self.grid_pointer("right", x, y, false, false);
            self.open_menu("context-cell", ax, ay);
        } else if heads && inside_x && y < 0.0 && y >= -chh {
            self.header_pointer("right", true, x, y, false, false);
            self.open_menu("context-col", ax, ay);
        } else if heads && inside_y && x < 0.0 && x >= -rhw {
            self.header_pointer("right", false, x, y, false, false);
            self.open_menu("context-row", ax, ay);
        }
    }

    pub fn header_pointer(&mut self, kind: &str, is_col: bool, x: f32, y: f32, shift: bool, ctrl: bool) {
        if kind == "up" {
            self.adding_area = false;
        }
        if kind == "down" && ctrl && !shift && self.near_border(is_col, if is_col { x } else { y }).is_none() {
            self.begin_area();
        }
        let pos = if is_col { x } else { y };
        let zoom = self.wb.sheet().zoom;
        if self.edit.is_some() && kind == "down" {
            self.commit_edit(0, 0, false);
        }
        match kind {
            "down" => {
                if let Some((i, _, size)) = self.near_border(is_col, pos) {
                    self.drag = if is_col { Drag::ColResize { col: i, start: pos, orig: size / zoom } } else { Drag::RowResize { row: i, start: pos, orig: size / zoom } };
                    let __ui = self.ui();
                    let st = __ui.global::<State>();
                    st.set_resize_guide(true);
                    st.set_resize_vertical(is_col);
                    st.set_resize_pos(pos);
                    st.set_resize_label(resize_label(is_col, size / zoom).into());
                    return;
                }
                if !self.wb.sheet().may(tabula::protect::Allow::SelectLocked) {
                    return;
                }
                if is_col {
                    let Some(c) = self.layout.col_at(x) else { return };
                    let anchor_c = if shift { self.wb.sheet().sel_anchor.1 } else { c };
                    let top = self.wb.sheet().top_row;
                    self.set_selection((0, anchor_c), (MAX_ROWS - 1, c), (top.max(self.wb.sheet().freeze_rows).min(if shift { self.cursor().0 } else { top }), anchor_c));
                    let cr = self.layout.rows.first().map(|r| r.0).unwrap_or(0);
                    self.wb.sheet_mut().cursor = (cr, anchor_c);
                    self.drag = Drag::ColSel(anchor_c);
                } else {
                    let Some(r) = self.layout.row_at(y) else { return };
                    let anchor_r = if shift { self.wb.sheet().sel_anchor.0 } else { r };
                    let lc = self.layout.cols.first().map(|c| c.0).unwrap_or(0);
                    self.set_selection((anchor_r, 0), (r, MAX_COLS - 1), (anchor_r, lc));
                    self.drag = Drag::RowSel(anchor_r);
                }
                self.refresh();
            }
            "move" => match self.drag.clone() {
                Drag::ColResize { start, orig, .. } | Drag::RowResize { start, orig, .. } => {
                    let _ = orig;
                    let __ui = self.ui();
                    let st = __ui.global::<State>();
                    let p = pos.max(start - orig * zoom);
                    st.set_resize_pos(p.max(start - orig * zoom + 2.0));
                    // the new size, as it will be set when the mouse is let go
                    let px = ((orig * zoom + (p - start)) / zoom).max(0.0).round();
                    st.set_resize_label(resize_label(matches!(self.drag, Drag::ColResize { .. }), px).into());
                }
                Drag::ColSel(a) => {
                    if let Some(c) = self.layout.col_at(x) {
                        self.set_selection((0, a), (MAX_ROWS - 1, c), self.cursor());
                        self.refresh();
                    }
                }
                Drag::RowSel(a) => {
                    if let Some(r) = self.layout.row_at(y) {
                        self.set_selection((a, 0), (r, MAX_COLS - 1), self.cursor());
                        self.refresh();
                    }
                }
                _ => {}
            },
            "up" => {
                match self.drag.clone() {
                    Drag::ColResize { col, start, orig } => {
                        let nw = ((orig * zoom + (pos - start)) / zoom).max(0.0).round();
                        self.resize_cols(col, nw);
                    }
                    Drag::RowResize { row, start, orig } => {
                        let nh = ((orig * zoom + (pos - start)) / zoom).max(0.0).round();
                        self.resize_rows(row, nh);
                    }
                    _ => {}
                }
                self.ui().global::<State>().set_resize_guide(false);
                self.drag = Drag::None;
                self.refresh();
            }
            "double" => {
                if let Some((i, _, _)) = self.near_border(is_col, pos) {
                    self.ui().global::<State>().set_resize_guide(false);
                    self.drag = Drag::None;
                    let sel = self.sel();
                    if is_col {
                        let cols = if sel.is_full_cols() && i >= sel.c1 && i <= sel.c2 { (sel.c1, sel.c2) } else { (i, i) };
                        self.checkpoint();
                        for c in cols.0..=cols.1 {
                            self.autofit_col(c);
                        }
                    } else {
                        let rows = if sel.is_full_rows() && i >= sel.r1 && i <= sel.r2 { (sel.r1, sel.r2) } else { (i, i) };
                        self.checkpoint();
                        for r in rows.0..=rows.1 {
                            self.autofit_row(r);
                        }
                    }
                    self.refresh();
                }
            }
            "right" => {
                let sel = self.sel();
                if is_col {
                    if let Some(c) = self.layout.col_at(x) {
                        if !(sel.is_full_cols() && c >= sel.c1 && c <= sel.c2) {
                            self.set_selection((0, c), (MAX_ROWS - 1, c), (self.layout.rows.first().map(|r| r.0).unwrap_or(0), c));
                        }
                    }
                } else if let Some(r) = self.layout.row_at(y) {
                    if !(sel.is_full_rows() && r >= sel.r1 && r <= sel.r2) {
                        self.set_selection((r, 0), (r, MAX_COLS - 1), (r, self.layout.cols.first().map(|c| c.0).unwrap_or(0)));
                    }
                }
                self.refresh();
            }
            _ => {}
        }
    }

    fn resize_cols(&mut self, col: u32, w: f32) {
        self.checkpoint();
        let sel = self.sel();
        let cols: Vec<u32> = if sel.is_full_cols() && col >= sel.c1 && col <= sel.c2 { (sel.c1..=sel.c2).collect() } else { vec![col] };
        let sh = self.wb.sheet_mut();
        for c in cols {
            if w <= 0.0 {
                sh.hidden_cols.insert(c);
            } else {
                sh.hidden_cols.remove(&c);
                sh.col_widths.insert(c, w);
            }
        }
    }

    fn resize_rows(&mut self, row: u32, h: f32) {
        self.checkpoint();
        let sel = self.sel();
        let rows: Vec<u32> = if sel.is_full_rows() && row >= sel.r1 && row <= sel.r2 { (sel.r1..=sel.r2).collect() } else { vec![row] };
        let sh = self.wb.sheet_mut();
        for r in rows {
            if h <= 0.0 {
                sh.hidden_rows.insert(r);
            } else {
                sh.hidden_rows.remove(&r);
                sh.row_heights.insert(r, h);
            }
        }
    }

    /// Logical width of the screen the window is on (for limiting AutoFit).
    pub fn screen_width(&self) -> f32 {
        use slint::winit_030::WinitWindowAccessor;
        let ui = self.ui();
        ui.window()
            .with_winit_window(|w| {
                w.current_monitor().or_else(|| w.primary_monitor()).map(|m| {
                    let sz = m.size();
                    sz.width as f32 / m.scale_factor().max(0.5) as f32
                })
            })
            .flatten()
            .filter(|w| *w > 200.0)
            .unwrap_or(1920.0)
    }

    /// Widen or narrow a column to its longest entry, at most half the screen's width.
    pub fn autofit_col(&mut self, c: u32) {
        let si = self.wb.active;
        let zoom = self.wb.sheet().zoom.max(0.1);
        let cap = (self.screen_width() / 2.0 / zoom).max(40.0);
        let sh = self.wb.sheet();
        let mut best: f32 = 0.0;
        let (rows_used, _) = sh.data_extent();
        let rows: Vec<u32> = (0..rows_used)
            .filter(|r| sh.cells.contains_key(&(*r, c)))
            .chain(sh.spill.keys().filter(|(_, cc)| *cc == c).map(|(r, _)| *r))
            .collect();
        for r in rows {
            if sh.merge_at(r, c).is_some() || sh.row_hidden(r) {
                continue;
            }
            let st = self.wb.style(sh.style_id(r, c));
            if st.wrap {
                continue;
            }
            let f = self.wb.display(si, r, c);
            if f.text.is_empty() {
                continue;
            }
            let size = st.font_size as f32 / 10.0 * 96.0 / 72.0;
            let longest = f.text.split('\n').map(|l| super::render::measure(l, &st.font_name, size, st.bold, st.italic)).fold(0.0f32, f32::max);
            let button = self.pivot_button_room(r, c) + if self.pivot_arrow(r, c).is_some() { 14.0 } else { 0.0 };
            let w = longest + 9.0 + st.indent as f32 * 9.0 + button;
            best = best.max(w);
        }
        let sh = self.wb.sheet_mut();
        if best > 0.0 {
            sh.col_widths.insert(c, best.ceil().min(cap));
        } else {
            sh.col_widths.remove(&c);
        }
    }

    /// The height a row's fonts and wrapped text need, as Excel has it.
    fn font_height(&self, r: u32) -> f32 {
        let sh = self.wb.sheet();
        let mut best = sh.def_row_height.unwrap_or(tabula::workbook::DEFAULT_ROW_HEIGHT);
        for ((_, c), cell) in sh.row_cells(r, 0, MAX_COLS - 1) {
            let st = self.wb.style(cell.style);
            if sh.merge_at(r, *c).is_some() || sh.col_hidden(*c) {
                continue;
            }
            let line = (st.font_size as f32 * 0.172).ceil();
            best = best.max(line);
            if st.wrap {
                let text = self.wb.display(self.wb.active, r, *c).text;
                let size = st.font_size as f32 / 10.0 * 96.0 / 72.0;
                let w = (sh.col_width(*c) - 6.0 - st.indent as f32 * 9.0).max(10.0);
                let lines: usize = text.split('\n').map(|l| super::render::wrap_line_count(l, &st.font_name, size, st.bold, st.italic, w)).sum();
                if lines > 1 {
                    best = best.max((line * lines as f32 + 2.0).min(546.0));
                }
            }
        }
        best
    }

    /// The selected rows whose height nobody has set, with what it is now: taken before a change
    /// of format, for `fit_rows` after it.
    pub fn rows_to_fit(&self) -> Vec<(u32, f32)> {
        let sh = self.wb.sheet();
        let mut out: Vec<(u32, f32)> = vec![];
        // (rows past the last one used have nothing to fit)
        let last = sh.cells.keys().map(|k| k.0).max().unwrap_or(0);
        for a in self.sel_areas() {
            let end = a.r2.min(last);
            if a.r1 > end || end - a.r1 > 5000 {
                continue;
            }
            for r in a.r1..=end {
                let h = self.font_height(r);
                if sh.row_heights.get(&r).is_none_or(|x| (x - h).abs() < 0.5) {
                    out.push((r, h));
                }
            }
        }
        out
    }

    /// Rows grow (or go back) with the size of their fonts, as Excel's do.
    pub fn fit_rows(&mut self, before: Vec<(u32, f32)>) {
        for (r, was) in before {
            let h = self.font_height(r);
            if h == was {
                continue;
            }
            let sh = self.wb.sheet_mut();
            if h == sh.def_row_height.unwrap_or(tabula::workbook::DEFAULT_ROW_HEIGHT) {
                sh.row_heights.remove(&r);
            } else {
                sh.row_heights.insert(r, h);
            }
        }
    }

    /// Fit a row to its wrapped text. Rows without wrapped text go back to the standard
    /// height (taller only if a cell's font needs it).
    pub fn autofit_row(&mut self, r: u32) {
        let si = self.wb.active;
        let sh = self.wb.sheet();
        let std_h = sh.def_row_height.unwrap_or(tabula::workbook::DEFAULT_ROW_HEIGHT);
        let mut best: f32 = std_h;
        let cells: Vec<u32> = sh.row_cells(r, 0, MAX_COLS - 1).map(|((_, c), _)| *c).collect();
        for c in cells {
            if sh.merge_at(r, c).is_some() || sh.col_hidden(c) {
                continue;
            }
            let st = self.wb.style(sh.style_id(r, c));
            let size = st.font_size as f32 / 10.0 * 96.0 / 72.0;
            let line_h = size * 1.3;
            let mut lines = 1.0;
            if st.wrap {
                let text = self.wb.display(si, r, c).text;
                if text.is_empty() {
                    continue;
                }
                let w = (sh.col_width(c) - 6.0 - st.indent as f32 * 9.0).max(10.0);
                lines = text
                    .split('\n')
                    .map(|l| super::render::wrap_line_count(l, &st.font_name, size, st.bold, st.italic, w) as f32)
                    .sum::<f32>()
                    .max(1.0);
            }
            best = best.max(lines * line_h + 5.0);
        }
        let sh = self.wb.sheet_mut();
        if (best - std_h).abs() < 0.5 {
            sh.row_heights.remove(&r);
        } else {
            sh.row_heights.insert(r, best.ceil());
        }
    }
}

/// Can the user point at a cell at this caret position? (after an operator, '(' or ',')
pub fn can_point(text: &str, caret: usize) -> bool {
    let before = text[..caret.min(text.len())].trim_end();
    match before.chars().last() {
        Some(c) => "=+-*/^&(,:<>;".contains(c),
        None => false,
    }
}

fn ref_text(a: (u32, u32), b: (u32, u32), active: usize, edit_sheet: usize, wb: &tabula::workbook::Workbook) -> String {
    let r = Range::new(a.0, a.1, b.0, b.1);
    let body = if r.rows() == 1 && r.cols() == 1 { CellRef::new(r.r1, r.c1).to_a1() } else { r.to_a1() };
    if active != edit_sheet {
        format!("{}!{}", tabula::formula::parser::quote_sheet(&wb.sheets[active].name), body)
    } else {
        body
    }
}

/// Excel auto-closes missing parentheses on commit.
fn autoclose_parens(s: &str) -> String {
    if !s.starts_with('=') {
        return s.to_string();
    }
    let mut depth = 0i32;
    let mut in_str = false;
    for c in s.chars() {
        match c {
            '"' => in_str = !in_str,
            '(' if !in_str => depth += 1,
            ')' if !in_str => depth -= 1,
            _ => {}
        }
    }
    if depth > 0 && !in_str { format!("{}{}", s, ")".repeat(depth as usize)) } else { s.to_string() }
}

/// "1 row", "3 columns".
fn counted(k: u32, one: &str) -> String {
    format!("{} {}{}", k, one, if k == 1 { "" } else { "s" })
}

/// Target range while dragging the fill handle from `src` to cell (r, c).
pub fn fill_target(src: Range, r: u32, c: u32) -> Range {
    let down = r as i64 - src.r2 as i64;
    let up = src.r1 as i64 - r as i64;
    let right = c as i64 - src.c2 as i64;
    let left = src.c1 as i64 - c as i64;
    let v = down.max(up);
    let h = right.max(left);
    if v <= 0 && h <= 0 {
        // inside the selection: shrink (erase) along the dominant direction
        let rows_in = src.r2 as i64 - r as i64;
        let cols_in = src.c2 as i64 - c as i64;
        if rows_in >= cols_in && src.rows() > 1 {
            return Range::new(src.r1, src.c1, r.max(src.r1), src.c2);
        }
        if src.cols() > 1 {
            return Range::new(src.r1, src.c1, src.r2, c.max(src.c1));
        }
        return src;
    }
    if v >= h {
        if down >= up { Range::new(src.r1, src.c1, r, src.c2) } else { Range::new(r, src.c1, src.r2, src.c2) }
    } else if right >= left {
        Range::new(src.r1, src.c1, src.r2, c)
    } else {
        Range::new(src.r1, c, src.r2, src.c2)
    }
}

/// "Width: 48.00 pt (64 px)" or "Height: 15.00 pt (20 px)" beside the pointer while resizing.
pub fn resize_label(is_col: bool, px: f32) -> String {
    format!("{}: {:.2} pt ({} px)", if is_col { "Width" } else { "Height" }, px * 0.75, px.round() as i64)
}

/// Copies part of `from` onto `s`: 1 all, 2 font, 3 borders and shading, 4 font, borders and
/// shading, 5 number format. A number format the entry itself gave (a date, a percentage) stays.
pub fn copy_style_parts(s: &mut tabula::workbook::Style, from: &tabula::workbook::Style, kind: u8) {
    let font = matches!(kind, 1 | 2 | 4);
    let borders = matches!(kind, 1 | 3 | 4);
    let number = matches!(kind, 1 | 5);
    if font {
        s.font_name = from.font_name.clone();
        s.font_size = from.font_size;
        s.bold = from.bold;
        s.italic = from.italic;
        s.underline = from.underline;
        s.strike = from.strike;
        s.script = from.script;
        s.font_color = from.font_color;
    }
    if borders {
        s.fill = from.fill;
        s.left = from.left.clone();
        s.right = from.right.clone();
        s.top = from.top.clone();
        s.bottom = from.bottom.clone();
    }
    if number && s.num_fmt == "General" {
        s.num_fmt = from.num_fmt.clone();
    }
    if kind == 1 {
        s.h_align = from.h_align;
        s.v_align = from.v_align;
        s.wrap = from.wrap;
        s.indent = from.indent;
        s.rotation = from.rotation;
    }
}
