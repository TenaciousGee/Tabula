//! Select Data Source (Chart Design > Select Data, or right-click a chart > Select Data…), as
//! in Excel: the chart data range, Switch Row/Column, the legend entries (series) with Add,
//! Edit, Remove and reordering, the horizontal (category) axis labels, ticks to show or hide
//! each series and category, and Hidden and Empty Cells. Changes show in the chart straight
//! away; Cancel puts the chart back as it was.

use super::App;
use crate::{CheckItemVM, Dlg, State};
use slint::{ComponentHandle, ModelRc, VecModel};
use tabula::chart::{self, Blanks, Chart, ChartKind, Element};

/// The chart being edited, and how it was when the dialog opened.
pub struct SelectData {
    pub sheet: usize,
    pub chart: usize,
    pub orig: Chart,
    /// the series being edited (None while adding one)
    pub editing: Option<usize>,
    /// which dialog to come back to after picking a range on the sheet
    pub back_to: String,
    /// whether the workbook had unsaved changes before (Cancel puts that back too)
    pub was_dirty: bool,
}

impl App {
    fn sd_chart(&self) -> Option<&Chart> {
        let sd = self.select_data.as_ref()?;
        self.wb.sheets.get(sd.sheet)?.charts.get(sd.chart)
    }

    fn sd_chart_mut(&mut self) -> Option<&mut Chart> {
        let sd = self.select_data.as_ref()?;
        let (si, ci) = (sd.sheet, sd.chart);
        self.wb.sheets.get_mut(si)?.charts.get_mut(ci)
    }

    fn sd_error(&self, e: &str) {
        let ui = self.ui();
        ui.global::<Dlg>().set_sd_error(e.into());
    }

    /// Shows the chart's change at once.
    fn sd_changed(&mut self) {
        self.wb.dirty = true;
        self.rev += 1;
        self.fmt_key.clear();
        self.sd_sync();
        let sel = self.sd_sel();
        self.sd_select_on_chart(sel);
        self.refresh();
    }

    /// The series chosen in the list is selected on the chart too: outlined, with its cells
    /// shaded on the sheet, so it's clear which line (or bars) it is.
    fn sd_select_on_chart(&mut self, i: usize) {
        let Some(sd) = self.select_data.as_ref() else { return };
        let ci = sd.chart;
        let n = self.sd_chart().map(|c| c.series.len()).unwrap_or(0);
        self.sel_chart = Some(ci);
        self.sel_chart_sheet = self.wb.active;
        self.quick_fmt = false;
        self.chart_el = if i < n { Some((Element::Series(i), None)) } else { Some((Element::Area, None)) };
        self.fmt_key.clear();
    }

    /// A click on the sheet behind the dialog: on the chart, it picks the series clicked, as
    /// clicking a series does when no dialog is open.
    pub fn sd_backdrop_click(&mut self, ax: f32, ay: f32) {
        let Some(sd) = self.select_data.as_ref() else { return };
        if self.wb.active != sd.sheet || !self.ui().global::<State>().get_dialog().eq("select-data") {
            return;
        }
        let ci = sd.chart;
        let Some(ch) = self.wb.sheet().charts.get(ci).cloned() else { return };
        let (gx, gy) = {
            let ui = self.ui();
            let st = ui.global::<State>();
            (st.get_grid_abs_x(), st.get_grid_abs_y())
        };
        let zoom = self.wb.sheet().zoom.max(0.1);
        let x = self.gpos_far(true, ch.col) + ch.dx * zoom;
        let y = self.gpos_far(false, ch.row) + ch.dy * zoom;
        let (lx, ly) = (ax - gx - x, ay - gy - y);
        if lx < 0.0 || ly < 0.0 || lx > ch.w * zoom || ly > ch.h * zoom {
            return;
        }
        let hit = self.chart_cache.get(ci).and_then(|c| c.as_ref()).and_then(|c| c.drawing.hit(lx, ly));
        if let Some((Element::Series(i), _)) = hit {
            {
                let ui = self.ui();
                ui.global::<Dlg>().set_sd_series_sel(i as i32);
            }
            self.sd_select_on_chart(i);
            self.refresh();
        }
    }

    pub fn open_select_data(&mut self) {
        let Some(ci) = self.sel_chart else {
            self.status = "Select a chart first".into();
            return;
        };
        let si = self.wb.active;
        let Some(ch) = self.wb.sheet().charts.get(ci).cloned() else { return };
        if ch.pivot_data.is_some() && !ch.pivot.is_empty() {
            self.message("Tabula", "This is a PivotChart: its data comes from the PivotTable. Change the PivotTable's fields to change the chart.");
            return;
        }
        let was_dirty = self.wb.dirty;
        self.checkpoint();
        self.select_data = Some(SelectData { sheet: si, chart: ci, orig: ch.clone(), editing: None, back_to: "select-data".into(), was_dirty });
        {
            let ui = self.ui();
            let d = ui.global::<Dlg>();
            d.set_sd_range(ch.source.as_ref().map(|r| format!("={}", r.to_formula())).unwrap_or_default().into());
            d.set_sd_series_sel(0);
            d.set_sd_sub("".into());
            d.set_sd_error("".into());
        }
        self.sd_sync();
        self.sd_select_on_chart(0);
        self.set_dialog("select-data");
        self.refresh();
    }

    /// Fills the dialog's lists from the chart.
    fn sd_sync(&self) {
        let Some(ch) = self.sd_chart() else { return };
        let data = chart::resolve(&self.wb, ch);
        let series: Vec<CheckItemVM> = ch
            .series
            .iter()
            .enumerate()
            .map(|(i, s)| CheckItemVM { label: data.get(i).map(|d| d.name.clone()).unwrap_or_else(|| format!("Series{}", i + 1)).into(), key: i.to_string().into(), checked: !s.fmt.hidden })
            .collect();
        let cats: Vec<CheckItemVM> = chart::category_labels(&self.wb, ch)
            .into_iter()
            .enumerate()
            .map(|(j, c)| CheckItemVM { label: if c.is_empty() { (j + 1).to_string().into() } else { c.into() }, key: j.to_string().into(), checked: !ch.hidden_cats.contains(&j) })
            .collect();
        let ui = self.ui();
        let d = ui.global::<Dlg>();
        let n = series.len() as i32;
        d.set_sd_series(ModelRc::new(VecModel::from(series)));
        d.set_sd_cats(ModelRc::new(VecModel::from(cats)));
        d.set_sd_series_sel(d.get_sd_series_sel().min(n - 1).max(0));
        d.set_sd_scatter(ch.kind == ChartKind::Scatter);
        d.set_sd_can_switch(ch.source.is_some());
        d.set_sd_blanks(match ch.blanks {
            Blanks::Gap => 0,
            Blanks::Zero => 1,
            Blanks::Span => 2,
        });
        d.set_sd_hidden(ch.show_hidden);
    }

    fn sd_sel(&self) -> usize {
        let ui = self.ui();
        ui.global::<Dlg>().get_sd_series_sel().max(0) as usize
    }

    fn sd_sheet_name(&self) -> String {
        self.select_data.as_ref().map(|s| self.wb.sheets[s.sheet].name.clone()).unwrap_or_default()
    }

    /// Applies the text in "Chart data range": the chart is rebuilt from that range.
    fn sd_apply_range(&mut self) {
        let text = {
            let ui = self.ui();
            ui.global::<Dlg>().get_sd_range().to_string()
        };
        if text.trim().is_empty() {
            return;
        }
        let Some(r) = self.parse_ref(&text) else {
            self.sd_error("That reference isn't valid. Enter a range such as =Sheet1!$A$1:$F$7.");
            return;
        };
        self.sd_error("");
        let wb = self.wb.clone();
        if let Some(ch) = self.sd_chart_mut() {
            ch.source = Some(r);
            ch.hidden_cats.clear();
            Self::rebuild_series(&wb, ch, None);
        }
        self.sd_changed();
    }

    fn sd_open_sub(&mut self, sub: &str) {
        let ui = self.ui();
        let d = ui.global::<Dlg>();
        d.set_sd_error("".into());
        d.set_sd_sub(sub.into());
    }

    pub fn select_data_command(&mut self, cmd: &str) -> bool {
        if !cmd.starts_with("sd-") {
            return false;
        }
        if self.select_data.is_none() {
            return true;
        }
        let sheet = self.sd_sheet_name();
        match cmd {
            "sd-range" => self.sd_apply_range(),
            c if c.starts_with("sd-select:") => {
                let i: usize = c[10..].parse().unwrap_or(0);
                self.sd_select_on_chart(i);
                self.refresh();
            }
            "sd-switch" => {
                let wb = self.wb.clone();
                let ok = match self.sd_chart_mut() {
                    Some(ch) if ch.source.is_some() => {
                        let rows = !ch.by_rows;
                        ch.hidden_cats.clear();
                        Self::rebuild_series(&wb, ch, Some(rows));
                        true
                    }
                    _ => false,
                };
                if ok {
                    self.sd_changed();
                } else {
                    self.sd_error("Switch Row/Column needs the chart to come from one range. Enter it in Chart data range first.");
                }
            }
            c if c.starts_with("sd-series-toggle:") => {
                let i: usize = c[17..].parse().unwrap_or(usize::MAX);
                if let Some(s) = self.sd_chart_mut().and_then(|ch| ch.series.get_mut(i)) {
                    s.fmt.hidden = !s.fmt.hidden;
                }
                self.sd_changed();
            }
            c if c.starts_with("sd-cat-toggle:") => {
                let j: usize = c[14..].parse().unwrap_or(usize::MAX);
                if let Some(ch) = self.sd_chart_mut() {
                    if let Some(p) = ch.hidden_cats.iter().position(|x| *x == j) {
                        ch.hidden_cats.remove(p);
                    } else {
                        ch.hidden_cats.push(j);
                        ch.hidden_cats.sort_unstable();
                    }
                }
                self.sd_changed();
            }
            "sd-add" | "sd-edit" => {
                let i = self.sd_sel();
                let adding = cmd == "sd-add";
                let (name, vals, cats) = match self.sd_chart().and_then(|ch| ch.series.get(i)).filter(|_| !adding) {
                    Some(s) => {
                        let reftext = |r: &Option<chart::DataRef>| r.as_ref().map(|r| format!("={}", r.to_formula())).unwrap_or_default();
                        (if s.name_ref.is_some() { reftext(&s.name_ref) } else { s.name_text.clone() }, reftext(&s.vals), reftext(&s.cats))
                    }
                    None if adding => (String::new(), "={1}".to_string(), String::new()),
                    None => return true,
                };
                if let Some(sd) = self.select_data.as_mut() {
                    sd.editing = if adding { None } else { Some(i) };
                }
                {
                    let ui = self.ui();
                    let d = ui.global::<Dlg>();
                    d.set_sd_e_title(if adding { "Add Series".into() } else { "Edit Series".into() });
                    d.set_sd_e_name(name.into());
                    d.set_sd_e_vals(if adding { String::new() } else { vals }.into());
                    d.set_sd_e_cats(cats.into());
                }
                self.sd_open_sub("series");
            }
            "sd-remove" | "sd-up" | "sd-down" => {
                let i = self.sd_sel();
                let mut sel = i;
                if let Some(ch) = self.sd_chart_mut() {
                    let n = ch.series.len();
                    match cmd {
                        "sd-remove" if i < n => {
                            ch.series.remove(i);
                            sel = i.min(ch.series.len().saturating_sub(1));
                        }
                        "sd-up" if i > 0 && i < n => {
                            ch.series.swap(i, i - 1);
                            sel = i - 1;
                        }
                        "sd-down" if i + 1 < n => {
                            ch.series.swap(i, i + 1);
                            sel = i + 1;
                        }
                        _ => return true,
                    }
                    ch.source = None;
                }
                {
                    let ui = self.ui();
                    let d = ui.global::<Dlg>();
                    d.set_sd_series_sel(sel as i32);
                    d.set_sd_range("".into());
                }
                self.sd_changed();
            }
            "sd-cats-edit" => {
                let cats = self.sd_chart().and_then(|ch| ch.series.iter().find_map(|s| s.cats.clone())).map(|r| format!("={}", r.to_formula())).unwrap_or_default();
                {
                    let ui = self.ui();
                    ui.global::<Dlg>().set_sd_c_range(cats.into());
                }
                self.sd_open_sub("cats");
            }
            "sd-blanks-open" => self.sd_open_sub("blanks"),
            "sd-sub-cancel" => self.sd_open_sub(""),
            "sd-sub-ok" => {
                let sub = {
                    let ui = self.ui();
                    ui.global::<Dlg>().get_sd_sub().to_string()
                };
                match sub.as_str() {
                    "series" => self.sd_save_series(&sheet),
                    "cats" => {
                        let text = {
                            let ui = self.ui();
                            ui.global::<Dlg>().get_sd_c_range().to_string()
                        };
                        let r = if text.trim().is_empty() {
                            None
                        } else {
                            match chart::parse_ref_text(&text, &sheet) {
                                Some(r) => Some(r),
                                None => {
                                    self.sd_error("That reference isn't valid. Enter a range such as =Sheet1!$A$2:$A$13.");
                                    return true;
                                }
                            }
                        };
                        if let Some(ch) = self.sd_chart_mut() {
                            for s in ch.series.iter_mut() {
                                s.cats = r.clone();
                            }
                            ch.hidden_cats.clear();
                            ch.source = None;
                        }
                        {
                            let ui = self.ui();
                            ui.global::<Dlg>().set_sd_range("".into());
                        }
                        self.sd_open_sub("");
                        self.sd_changed();
                    }
                    "blanks" => {
                        let (b, h) = {
                            let ui = self.ui();
                            let d = ui.global::<Dlg>();
                            (d.get_sd_blanks(), d.get_sd_hidden())
                        };
                        if let Some(ch) = self.sd_chart_mut() {
                            ch.blanks = match b {
                                1 => Blanks::Zero,
                                2 => Blanks::Span,
                                _ => Blanks::Gap,
                            };
                            ch.show_hidden = h;
                        }
                        self.sd_open_sub("");
                        self.sd_changed();
                    }
                    _ => self.sd_open_sub(""),
                }
            }
            c if c.starts_with("sd-pick:") => {
                let field = c[8..].to_string();
                let back = {
                    let ui = self.ui();
                    ui.global::<State>().get_dialog().to_string()
                };
                if let Some(sd) = self.select_data.as_mut() {
                    sd.back_to = back;
                }
                self.ref_pick = Some(format!("sd-{}", field));
                self.set_dialog("");
                self.status = "Drag across the cells to use, then let go (Esc returns to the dialog)".into();
                self.refresh();
            }
            "sd-ok" => {
                if let Some(sd) = self.select_data.take() {
                    let unchanged = self.wb.sheets.get(sd.sheet).and_then(|s| s.charts.get(sd.chart)) == Some(&sd.orig);
                    if unchanged {
                        self.undo.pop();
                        self.wb.dirty = sd.was_dirty;
                    }
                }
                self.set_dialog("");
                self.focus_grid();
                self.refresh();
            }
            "sd-cancel" => {
                if let Some(sd) = self.select_data.take() {
                    if let Some(ch) = self.wb.sheets.get_mut(sd.sheet).and_then(|s| s.charts.get_mut(sd.chart)) {
                        *ch = sd.orig;
                    }
                    self.undo.pop();
                    self.wb.dirty = sd.was_dirty;
                    self.rev += 1;
                    self.fmt_key.clear();
                }
                self.set_dialog("");
                self.focus_grid();
                self.refresh();
            }
            _ => return false,
        }
        true
    }

    /// OK in Edit Series (or Add Series).
    fn sd_save_series(&mut self, sheet: &str) {
        let (name, vals, cats) = {
            let ui = self.ui();
            let d = ui.global::<Dlg>();
            (d.get_sd_e_name().to_string(), d.get_sd_e_vals().to_string(), d.get_sd_e_cats().to_string())
        };
        if vals.trim().is_empty() {
            self.sd_error("Enter the series values, for example =Sheet1!$B$2:$B$13, or pick them with the button.");
            return;
        }
        let Some(sd) = self.select_data.as_ref() else { return };
        let editing = sd.editing;
        let scatter = self.sd_chart().map(|c| c.kind == ChartKind::Scatter).unwrap_or(false);
        let Some(mut ch) = self.sd_chart().cloned() else { return };
        let i = match editing {
            Some(i) => i,
            None => {
                // a new series uses the categories the others have
                let cats = ch.series.iter().find_map(|s| s.cats.clone());
                ch.series.push(chart::Series { cats, ..Default::default() });
                ch.series.len() - 1
            }
        };
        let name_val = if name.trim().is_empty() { format!("Series{}", i + 1) } else { name.clone() };
        let mut steps = vec![("s-name", name_val), ("s-vals", vals)];
        if scatter {
            steps.push(("s-cats", cats));
        }
        for (k, v) in steps {
            if let Err(e) = chart::apply_prop(&mut ch, Element::Series(i), k, &v, sheet) {
                self.sd_error(&e);
                return;
            }
        }
        ch.source = None;
        if let Some(c) = self.sd_chart_mut() {
            *c = ch;
        }
        {
            let ui = self.ui();
            let d = ui.global::<Dlg>();
            d.set_sd_series_sel(i as i32);
            d.set_sd_range("".into());
        }
        self.sd_open_sub("");
        self.sd_changed();
    }

    /// The range picked on the sheet goes into the dialog field it was picked for.
    pub fn sd_pick_done(&mut self, field: &str, cancelled: bool) {
        let back = self.select_data.as_ref().map(|s| s.back_to.clone()).unwrap_or_else(|| "select-data".into());
        self.status.clear();
        if !cancelled {
            let r = chart::DataRef::new(&self.wb.sheet().name, self.sel());
            let text = format!("={}", r.to_formula());
            let ui = self.ui();
            let d = ui.global::<Dlg>();
            match field {
                "range" => d.set_sd_range(text.into()),
                "name" => d.set_sd_e_name(text.into()),
                "vals" => d.set_sd_e_vals(text.into()),
                "cats" => d.set_sd_e_cats(text.into()),
                "crange" => d.set_sd_c_range(text.into()),
                _ => {}
            }
        }
        // the chart stays selected while the dialog is open
        if let Some(sd) = self.select_data.as_ref() {
            self.wb.active = sd.sheet;
            self.sel_chart = Some(sd.chart);
        }
        self.set_dialog(&back);
        if field == "range" && !cancelled {
            self.sd_apply_range();
        }
        self.refresh();
    }
}
