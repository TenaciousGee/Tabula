//! Defined names in the window: the Name Manager, the Name Box, and names in formulas.

use super::{App, EditMode};
use crate::{Dlg, NameVM, State};
use slint::{ComponentHandle, ModelRc, SharedString, VecModel};
use tabula::address::parse_range;
use tabula::formula::parser::quote_sheet;
use tabula::names;
use tabula::value::Value;

/// Where a name is defined: its sheet (or None for the workbook) and place there.
type At = (Option<usize>, usize);

impl App {
    /// Every name people can see, sorted, with where it is.
    fn listed_names(&self) -> Vec<(String, At)> {
        let mut v: Vec<(String, At)> = std::iter::once(None)
            .chain((0..self.wb.sheets.len()).map(Some))
            .flat_map(|s| names::list(&self.wb, s).iter().enumerate().filter(|(_, d)| d.listed()).map(move |(k, d)| (d.name.clone(), (s, k))).collect::<Vec<_>>())
            .collect();
        v.sort_by_key(|(n, at)| (n.to_lowercase(), at.0));
        v
    }

    /// Names that can be used on the active sheet without saying which sheet they're from.
    pub fn usable_names(&self) -> Vec<String> {
        let si = self.wb.active;
        let mut v: Vec<String> = self.listed_names().into_iter().filter(|(_, at)| at.0.is_none_or(|s| s == si)).map(|x| x.0).collect();
        v.extend(self.wb.sheets.iter().flat_map(|s| s.tables.iter().map(|t| t.name.clone())));
        v.sort_by_key(|n| n.to_lowercase());
        v.dedup_by(|a, b| a.eq_ignore_ascii_case(b));
        v
    }

    /// What a name gives now, as the Name Manager shows it.
    fn name_value(&self, at: At) -> String {
        let d = &names::list(&self.wb, at.0)[at.1];
        let show = |v: &Value| match v {
            Value::Text(t) => format!("\"{}\"", t),
            v => v.display_raw(),
        };
        if let Some((s, r)) = d.area.as_ref().and_then(|(s, r)| Some((self.wb.sheet_index(s)?, *r))) {
            if (r.r1, r.c1) == (r.r2, r.c2) {
                return show(&self.wb.sheets[s].value(r.r1, r.c1));
            }
            let (rows, cols) = (r.rows().min(3), r.cols().min(3));
            let body: Vec<String> = (0..rows).map(|i| (0..cols).map(|j| show(&self.wb.sheets[s].value(r.r1 + i, r.c1 + j))).collect::<Vec<_>>().join(",")).collect();
            return format!("{{{}{}}}", body.join(";"), if r.rows() > rows || r.cols() > cols { "…" } else { "" });
        }
        if d.frozen {
            return "(kept as saved)".into();
        }
        if d.relative || d.ast.is_none() {
            return "{…}".into();
        }
        let (r, c) = self.cursor();
        let mut ev = tabula::formula::eval::Evaluator::new(&self.wb);
        ev.use_stored = true;
        let v = ev.eval_name(at.0.unwrap_or(self.wb.active), r, c, d);
        v.map(|v| show(&v)).unwrap_or_else(|| "{…}".into())
    }

    fn refresh_names(&self) {
        let (r, c) = self.cursor();
        let rows: Vec<NameVM> = self
            .listed_names()
            .into_iter()
            .map(|(name, at)| {
                let d = &names::list(&self.wb, at.0)[at.1];
                NameVM {
                    name: name.into(),
                    value: self.name_value(at).into(),
                    refers: format!("={}", names::rebase(&d.refers, r as i64, c as i64)).into(),
                    scope: at.0.map(|s| self.wb.sheets[s].name.clone()).unwrap_or_else(|| "Workbook".into()).into(),
                    comment: d.comment.clone().into(),
                }
            })
            .collect();
        let ui = self.ui();
        let d = ui.global::<Dlg>();
        if d.get_nm_sel() >= rows.len() as i32 {
            d.set_nm_sel(rows.len() as i32 - 1);
        }
        d.set_nm_rows(ModelRc::new(VecModel::from(rows)));
    }

    /// The New Name or Edit Name dialog.
    fn name_dialog(&mut self, at: Option<At>, manager: bool) {
        let (r, c) = self.cursor();
        let si = self.wb.active;
        let sel = self.sel();
        let ui = self.ui();
        let d = ui.global::<Dlg>();
        let (name, refers, comment, scope) = match at {
            Some(at) => {
                let n = &names::list(&self.wb, at.0)[at.1];
                (n.name.clone(), names::rebase(&n.refers, r as i64, c as i64), n.comment.clone(), at.0.map_or(0, |s| s as i32 + 1))
            }
            None => {
                // a label above or to the left makes a likely name
                let sh = self.wb.sheet();
                let label = |r: Option<u32>, c: Option<u32>| match sh.value(r?, c?) {
                    Value::Text(t) => names::from_label(&t),
                    _ => None,
                };
                let guess = label(sel.r1.checked_sub(1), Some(sel.c1)).filter(|_| sel.rows() > 1).or_else(|| label(Some(sel.r1), sel.c1.checked_sub(1))).or_else(|| label(sel.r1.checked_sub(1), Some(sel.c1)));
                let guess = guess.filter(|g| names::find(&self.wb, si, g).is_none()).unwrap_or_default();
                (guess, format!("{}!{}", quote_sheet(&sh.name), names::absolute(sel)), String::new(), 0)
            }
        };
        d.set_nm_name(name.into());
        d.set_nm_refers(format!("={}", refers).into());
        d.set_nm_comment(comment.into());
        let scopes: Vec<SharedString> = std::iter::once("Workbook".into()).chain(self.wb.sheets.iter().map(|s| s.name.clone().into())).collect();
        d.set_nm_scopes(ModelRc::new(VecModel::from(scopes)));
        d.set_nm_scope(scope);
        d.set_nm_editing(at.is_some());
        d.set_nm_error("".into());
        self.name_edit = (at, manager);
        self.set_dialog("name-edit");
    }

    fn close_name_dialog(&mut self) {
        if self.name_edit.1 {
            self.refresh_names();
            self.set_dialog("name-manager");
        } else {
            self.ui().global::<State>().set_dialog("".into());
        }
        self.focus_grid();
    }

    /// Commands for names; false if it isn't one of them.
    pub fn name_command(&mut self, cmd: &str) -> bool {
        let ui = self.ui();
        let d = ui.global::<Dlg>();
        let picked = || self.listed_names().get(d.get_nm_sel().max(0) as usize).map(|x| x.1).filter(|_| d.get_nm_sel() >= 0);
        match cmd {
            "name-manager" => {
                d.set_nm_sel(0);
                self.refresh_names();
                self.set_dialog("name-manager");
            }
            "name-define" => self.name_dialog(None, false),
            "name-new" => self.name_dialog(None, true),
            "name-edit" => {
                if let Some(at) = picked() {
                    self.name_dialog(Some(at), true);
                }
            }
            "name-delete" => {
                if let Some(at) = picked() {
                    self.checkpoint();
                    names::remove(&mut self.wb, at);
                    self.after_change();
                    self.refresh_names();
                }
            }
            "name-goto" => {
                if let Some(at) = picked() {
                    let n = names::list(&self.wb, at.0)[at.1].clone();
                    ui.global::<State>().set_dialog("".into());
                    self.goto_ref(&at.0.map(|s| format!("{}!{}", quote_sheet(&self.wb.sheets[s].name), n.name)).unwrap_or(n.name));
                    self.focus_grid();
                }
            }
            "name-cancel" => self.close_name_dialog(),
            "name-ok" => {
                let (at, _) = self.name_edit;
                let scope = (d.get_nm_scope() as usize).checked_sub(1);
                let name = d.get_nm_name().trim().to_string();
                let refers = match names::from_input(&self.wb, self.wb.active, self.cursor(), &d.get_nm_refers()) {
                    Ok(f) => f,
                    Err(e) => {
                        d.set_nm_error(e.replace("\n\n", " ").into());
                        return true;
                    }
                };
                self.checkpoint();
                match names::set(&mut self.wb, at, scope, &name, &refers, &d.get_nm_comment()) {
                    Ok(()) => {
                        self.after_change();
                        self.close_name_dialog();
                    }
                    Err(e) => {
                        self.undo.pop();
                        d.set_nm_error(e.into());
                    }
                }
            }
            "names-create" => {
                let sel = self.sel();
                let sh = self.wb.sheet();
                let text = |r: u32, c: u32| matches!(sh.value_ref(r, c), Some(Value::Text(_)));
                let (r, c) = (sel.r1 + (sel.rows() > 1) as u32, sel.c1 + (sel.cols() > 1) as u32);
                d.set_nc_top(sel.rows() > 1 && text(sel.r1, c));
                d.set_nc_left(sel.cols() > 1 && text(r, sel.c1));
                d.set_nc_bottom(false);
                d.set_nc_right(false);
                self.set_dialog("names-create");
            }
            "names-create-ok" => {
                ui.global::<State>().set_dialog("".into());
                let (si, sel) = (self.wb.active, self.sel());
                // whole rows and columns only as far as they're used
                let (ur, uc) = self.wb.sheet().used_extent();
                let sel = tabula::address::Range { r2: sel.r2.min(ur.max(sel.r1 + 1) - 1), c2: sel.c2.min(uc.max(sel.c1 + 1) - 1), ..sel };
                self.checkpoint();
                let n = names::from_selection(&mut self.wb, si, sel, d.get_nc_top(), d.get_nc_left(), d.get_nc_bottom(), d.get_nc_right());
                if n == 0 {
                    self.undo.pop();
                    self.message("Create from Selection", "No names were made. Select the labels along with the cells they describe, and tick where the labels are.");
                } else {
                    self.after_change();
                    self.status = format!("{} name{} made", n, if n == 1 { "" } else { "s" });
                    self.refresh();
                }
                self.focus_grid();
            }
            c if c.starts_with("use-name:") => self.insert_formula_text(&c[9..]),
            c if c.starts_with("goto-name:") => {
                self.goto_ref(&c[10..]);
                self.focus_grid();
            }
            _ => return false,
        }
        true
    }

    /// What's typed in the Name Box: cells or a name to go to, or a new name for the selection.
    pub fn name_box(&mut self, t: &str) {
        let t = t.trim();
        let si = self.wb.active;
        let known = parse_range(&t.replace('$', "")).is_some() || t.contains('!') || names::area(&self.wb, si, t).is_some() || names::find(&self.wb, si, t).is_some();
        if t.is_empty() || known {
            if !t.is_empty() {
                self.goto_ref(t);
            }
            return self.refresh();
        }
        if let Some(p) = names::problem(t) {
            self.message("Tabula", &p);
            return self.refresh();
        }
        let refers = format!("{}!{}", quote_sheet(&self.wb.sheet().name), names::absolute(self.sel()));
        self.checkpoint();
        match names::set(&mut self.wb, None, None, t, &refers, "") {
            Ok(()) => {
                self.status = format!("{} now stands for {}", t, refers);
                self.after_change();
            }
            Err(e) => {
                self.undo.pop();
                self.message("Tabula", &e);
            }
        }
        self.refresh();
    }

    /// Puts text in the formula being typed, or starts one with it.
    pub fn insert_formula_text(&mut self, ins: &str) {
        let ui = self.ui();
        let st = ui.global::<State>();
        if self.edit.is_some() {
            let mut t = self.edit_text();
            let mut caret = (st.get_edit_cursor().max(0) as usize).min(t.len());
            if !t.starts_with('=') {
                t = format!("={}", t);
                caret += 1;
            }
            let mut caret = caret.max(1);
            while !t.is_char_boundary(caret) {
                caret -= 1;
            }
            t.insert_str(caret, ins);
            st.set_edit_text(t.into());
            st.set_edit_focus_serial(st.get_edit_focus_serial() + 1);
            st.set_edit_caret((caret + ins.len()) as i32);
            st.set_edit_caret_serial(st.get_edit_caret_serial() + 1);
        } else {
            self.begin_edit(EditMode::Edit, Some(format!("={}", ins)));
        }
        self.refresh();
    }
}
