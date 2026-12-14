//! Data validation in the app: the Data Validation dialog, checking entries as they're
//! committed (with Excel's Stop / Warning / Information alerts), the input message beside
//! the cell, the in-cell list dropdown, and Circle Invalid Data.

use super::App;
use super::commands::{mi, sep};
use crate::{Dlg, MenuEntryVM, State};
use slint::{ComponentHandle, ModelRc, SharedString, VecModel};
use tabula::address::Range;
use tabula::validation::{DvAlert, DvKind, DvOp, Validation, invalid_cells};
use tabula::value::Value;

/// An entry that broke its cell's rule, waiting for the user's answer to the alert.
#[derive(Clone, Debug)]
pub struct PendingEntry {
    pub sheet: usize,
    pub r: u32,
    pub c: u32,
    pub text: String,
    pub in_bar: bool,
}

fn strs(v: Vec<&str>) -> ModelRc<SharedString> {
    ModelRc::new(VecModel::from(v.into_iter().map(SharedString::from).collect::<Vec<_>>()))
}

impl App {
    pub fn open_validation_dialog(&mut self) {
        if self.edit.is_some() {
            self.commit_edit(0, 0, false);
        }
        let sh = self.wb.sheet();
        let (r, c) = sh.cursor;
        let v = sh.validation_at(r, c).cloned().unwrap_or_default();
        let ui = self.ui();
        let d = ui.global::<Dlg>();
        d.set_dv_kinds(strs(DvKind::ALL.iter().map(|k| k.label()).collect()));
        d.set_dv_ops(strs(DvOp::ALL.iter().map(|k| k.label()).collect()));
        d.set_dv_tab(0);
        d.set_dv_allow(DvKind::ALL.iter().position(|k| *k == v.kind).unwrap_or(0) as i32);
        d.set_dv_op(DvOp::ALL.iter().position(|k| *k == v.op).unwrap_or(0) as i32);
        d.set_dv_f1(v.f1.clone().into());
        d.set_dv_f2(v.f2.clone().into());
        d.set_dv_ignore_blank(v.ignore_blank);
        d.set_dv_dropdown(v.dropdown);
        d.set_dv_show_input(v.show_input);
        d.set_dv_in_title(v.input_title.clone().into());
        d.set_dv_in_msg(v.input_msg.clone().into());
        d.set_dv_show_error(v.show_error);
        d.set_dv_alert(match v.alert {
            DvAlert::Stop => 0,
            DvAlert::Warning => 1,
            DvAlert::Information => 2,
        });
        d.set_dv_err_title(v.error_title.clone().into());
        d.set_dv_err_msg(v.error_msg.clone().into());
        // like Excel: say so when the selection mixes rules
        let areas = self.sel_areas();
        let mixed = sh.validations.iter().filter(|x| areas.iter().any(|a| x.ranges.iter().any(|g| g.intersect(a).is_some()))).count() > 1;
        d.set_dv_note(if mixed { "The selection contains more than one type of validation. OK applies these settings to all of it.".into() } else { "".into() });
        d.set_dv_error("".into());
        self.set_dialog("dv");
    }

    fn rule_from_dialog(&self) -> Result<Validation, String> {
        let ui = self.ui();
        let d = ui.global::<Dlg>();
        let kind = DvKind::ALL[d.get_dv_allow().clamp(0, 7) as usize];
        let op = DvOp::ALL[d.get_dv_op().clamp(0, 7) as usize];
        let v = Validation {
            ranges: vec![],
            kind,
            op,
            f1: d.get_dv_f1().trim().to_string(),
            f2: if kind.has_op() && op.two_values() { d.get_dv_f2().trim().to_string() } else { String::new() },
            ignore_blank: d.get_dv_ignore_blank(),
            dropdown: d.get_dv_dropdown(),
            show_input: d.get_dv_show_input(),
            input_title: d.get_dv_in_title().to_string(),
            input_msg: d.get_dv_in_msg().to_string(),
            show_error: d.get_dv_show_error(),
            alert: match d.get_dv_alert() {
                1 => DvAlert::Warning,
                2 => DvAlert::Information,
                _ => DvAlert::Stop,
            },
            error_title: d.get_dv_err_title().to_string(),
            error_msg: d.get_dv_err_msg().to_string(),
        };
        // check the limits make sense, as Excel's dialog does
        let need = |s: &str, what: &str| -> Result<(), String> {
            if s.is_empty() {
                return Err(format!("Enter the {}.", what));
            }
            if s.starts_with('=') {
                return tabula::formula::parse(&s[1..]).map(|_| ()).map_err(|e| format!("There's a problem with the formula: {}", e));
            }
            Ok(())
        };
        match kind {
            DvKind::Any => {}
            DvKind::List => need(&v.f1, "list source (items separated by commas, or a range such as =$A$1:$A$10)")?,
            DvKind::Custom => {
                need(&v.f1, "formula")?;
                if !v.f1.starts_with('=') {
                    return Err("A custom rule needs a formula starting with =.".into());
                }
            }
            _ => {
                let names = match (kind, op.two_values()) {
                    (DvKind::Date, true) => ("start date", "end date"),
                    (DvKind::Time, true) => ("start time", "end time"),
                    (DvKind::TextLength, true) => ("minimum length", "maximum length"),
                    (_, true) => ("minimum", "maximum"),
                    _ => ("value", ""),
                };
                need(&v.f1, names.0)?;
                if op.two_values() {
                    need(&v.f2, names.1)?;
                }
                for s in [&v.f1, &v.f2] {
                    if !s.is_empty() && !s.starts_with('=') && tabula::value::parse_number_text(s).is_none() {
                        return Err(format!("\"{}\" isn't a valid {}.", s, if matches!(kind, DvKind::Date) { "date" } else if kind == DvKind::Time { "time" } else { "number" }));
                    }
                }
            }
        }
        Ok(v)
    }

    pub fn validation_command(&mut self, cmd: &str) -> bool {
        match cmd {
            "data-validation" => self.open_validation_dialog(),
            "dv-ok" => match self.rule_from_dialog() {
                Ok(v) => {
                    self.checkpoint();
                    let areas = self.sel_areas();
                    self.wb.sheet_mut().set_validation(&areas, Some(v));
                    self.wb.dirty = true;
                    self.close_dialog();
                    self.status = "Data validation set".into();
                }
                Err(e) => {
                    let ui = self.ui();
                    let d = ui.global::<Dlg>();
                    d.set_dv_error(e.into());
                    d.set_dv_tab(0);
                }
            },
            "dv-clear-all" => {
                let ui = self.ui();
                let d = ui.global::<Dlg>();
                d.set_dv_allow(0);
                d.set_dv_op(0);
                d.set_dv_f1("".into());
                d.set_dv_f2("".into());
                d.set_dv_ignore_blank(true);
                d.set_dv_dropdown(true);
                d.set_dv_show_input(true);
                d.set_dv_in_title("".into());
                d.set_dv_in_msg("".into());
                d.set_dv_show_error(true);
                d.set_dv_alert(0);
                d.set_dv_err_title("".into());
                d.set_dv_err_msg("".into());
                d.set_dv_error("".into());
            }
            "dv-circle" => {
                let si = self.wb.active;
                let cells = invalid_cells(&self.wb, si, 255);
                self.status = match cells.len() {
                    0 => "No invalid data found".into(),
                    255 => "Circled the first 255 cells with invalid data".into(),
                    n => format!("{} cell{} with invalid data", n, if n == 1 { "" } else { "s" }),
                };
                self.dv_circles = cells.into_iter().map(|(r, c)| (si, r, c)).collect();
            }
            "dv-uncircle" => self.dv_circles.clear(),
            "dv-list" => self.open_validation_list(),
            c if c.starts_with("dv-pick:") => {
                let i: usize = c[8..].parse().unwrap_or(usize::MAX);
                if let Some(v) = self.dv_items.get(i).cloned() {
                    let (r, c) = self.wb.sheet().cursor;
                    let si = self.wb.active;
                    let text = match &v {
                        Value::Text(t) => t.clone(),
                        v => v.display_raw(),
                    };
                    self.checkpoint();
                    self.wb.set_input(si, r, c, &text);
                    self.after_change();
                    self.recheck_circles();
                }
            }
            // answers to the error alert
            "dv-retry" | "dv-no" => self.dv_reject(true),
            "dv-cancel" => self.dv_reject(false),
            "dv-yes" | "dv-accept" => {
                self.dv_pending = None;
                self.close_dialog();
                self.recheck_circles();
            }
            _ => return false,
        }
        true
    }

    fn close_dialog(&mut self) {
        let ui = self.ui();
        ui.global::<State>().set_dialog("".into());
        self.focus_grid();
    }

    /// After an entry is committed: check it against the cell's rule; if it breaks it, show
    /// the alert (the entry is undone unless the user accepts it).
    pub fn validate_entry(&mut self, sheet: usize, r: u32, c: u32, text: &str, in_bar: bool) -> bool {
        let Some(v) = self.wb.sheets[sheet].validation_at(r, c).cloned() else { return true };
        let val = self.wb.sheets[sheet].value_ref(r, c).cloned().unwrap_or(Value::Empty);
        if !v.show_error || v.check(&self.wb, sheet, r, c, &val) {
            return true;
        }
        self.dv_pending = Some(PendingEntry { sheet, r, c, text: text.to_string(), in_bar });
        let ui = self.ui();
        let d = ui.global::<Dlg>();
        d.set_dva_title(if v.error_title.is_empty() { "Tabula".into() } else { v.error_title.clone().into() });
        let msg = if v.error_msg.is_empty() { v.default_error() } else { v.error_msg.clone() };
        d.set_dva_msg(if v.alert == DvAlert::Warning { format!("{}\n\nContinue?", msg).into() } else { msg.into() });
        d.set_dva_style(match v.alert {
            DvAlert::Stop => 0,
            DvAlert::Warning => 1,
            DvAlert::Information => 2,
        });
        self.set_dialog("dv-alert");
        false
    }

    /// Take the entry back; with `retry`, return to editing it.
    fn dv_reject(&mut self, retry: bool) {
        let Some(p) = self.dv_pending.take() else {
            self.close_dialog();
            return;
        };
        self.close_dialog();
        // the entry was committed after a checkpoint: put the workbook back as it was
        if let Some(prev) = self.undo.pop() {
            let path = self.wb.path.clone();
            self.wb = prev;
            self.wb.path = path;
            self.rev += 1;
        }
        self.wb.active = p.sheet;
        self.select_cell(p.r, p.c);
        if retry {
            self.begin_edit_at(super::EditMode::Enter, Some(p.text.clone()), p.in_bar);
            let ui = self.ui();
            let st = ui.global::<State>();
            // Excel selects the whole entry so it can be retyped
            st.set_edit_select_all_serial(st.get_edit_select_all_serial() + 1);
        }
        self.refresh();
    }

    /// Drop circles from cells that are now valid.
    pub fn recheck_circles(&mut self) {
        if self.dv_circles.is_empty() {
            return;
        }
        let wb = &self.wb;
        self.dv_circles.retain(|&(s, r, c)| match wb.sheets.get(s).and_then(|sh| sh.validation_at(r, c)) {
            Some(v) => !v.check(wb, s, r, c, &wb.sheets[s].value_ref(r, c).cloned().unwrap_or(Value::Empty)),
            None => false,
        });
    }

    /// The list rule of the cursor cell, if it shows a dropdown arrow.
    pub fn cursor_list(&self) -> Option<Validation> {
        let sh = self.wb.sheet();
        let (r, c) = sh.cursor;
        sh.validation_at(r, c).filter(|v| v.kind == DvKind::List && v.dropdown).cloned()
    }

    pub fn open_validation_list(&mut self) {
        let Some(v) = self.cursor_list() else { return };
        let si = self.wb.active;
        let (r, c) = self.wb.sheet().cursor;
        self.dv_items = v.list_items(&self.wb, si, r, c);
        if self.dv_items.is_empty() {
            return;
        }
        let l = self.compute_layout();
        let cell = self.wb.sheet().merge_at(r, c).unwrap_or(Range::cell(r, c));
        let (x, y, _, h) = self.range_rect(&l, cell);
        let ui = self.ui();
        let st = ui.global::<State>();
        let (ax, ay) = (st.get_grid_abs_x(), st.get_grid_abs_y());
        self.open_menu("dv-list", ax + x, ay + y + h);
    }

    pub fn validation_menu(&self, kind: &str) -> Option<Vec<MenuEntryVM>> {
        Some(match kind {
            "dv-menu" => vec![mi("Data Validation…", "data-validation"), sep(), mi("Circle Invalid Data", "dv-circle"), mi("Clear Validation Circles", "dv-uncircle")],
            "dv-list" => self
                .dv_items
                .iter()
                .enumerate()
                .take(500)
                .map(|(i, v)| {
                    let t = match v {
                        Value::Text(t) => t.clone(),
                        v => v.display_raw(),
                    };
                    let mut e = mi(&t, &format!("dv-pick:{}", i));
                    e.icon = "".into();
                    e
                })
                .collect(),
            _ => return None,
        })
    }

    /// Input message and dropdown arrow for the cursor cell (set during each grid render).
    pub fn render_validation_hints(&self, l: &super::Layout) {
        let ui = self.ui();
        let st = ui.global::<State>();
        let sh = self.wb.sheet();
        let (r, c) = sh.cursor;
        let cell = sh.merge_at(r, c).unwrap_or(Range::cell(r, c));
        let v = sh.validation_at(r, c);
        let visible = l.rows.iter().any(|x| x.0 >= cell.r1 && x.0 <= cell.r2) && l.cols.iter().any(|x| x.0 >= cell.c1 && x.0 <= cell.c2);
        let (x, y, w, h) = self.range_rect(l, cell);
        match v {
            Some(v) if visible && v.show_input && (!v.input_title.is_empty() || !v.input_msg.is_empty()) && matches!(self.drag, super::Drag::None) => {
                st.set_dv_tip_show(true);
                st.set_dv_tip_title(v.input_title.clone().into());
                st.set_dv_tip_msg(v.input_msg.clone().into());
                st.set_dv_tip_x(x + w.min(60.0) + 8.0);
                st.set_dv_tip_y(y + h + 6.0);
            }
            _ => st.set_dv_tip_show(false),
        }
        let arrow = v.map(|v| v.kind == DvKind::List && v.dropdown).unwrap_or(false) && visible && self.edit.is_none();
        st.set_dv_arrow_show(arrow);
        if arrow {
            st.set_dv_arrow_x(x + w + 1.0);
            st.set_dv_arrow_y(y);
            st.set_dv_arrow_h(h.max(16.0));
        }
        // circles around invalid entries on this sheet
        let si = self.wb.active;
        let circles: Vec<crate::RectVM> = self
            .dv_circles
            .iter()
            .filter(|(s, _, _)| *s == si)
            .map(|&(_, r, c)| {
                let (x, y, w, h) = self.range_rect(l, Range::cell(r, c));
                crate::RectVM { show: true, x: x - 4.0, y: y - 3.0, w: w + 8.0, h: h + 6.0 }
            })
            .collect();
        st.set_dv_circles(ModelRc::new(VecModel::from(circles)));
    }
}
