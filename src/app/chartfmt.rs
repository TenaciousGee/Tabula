//! Selecting chart elements (by clicking them or from a list) and the Format pane that edits them.

use super::{App, rgb};
use super::commands::mi;
use crate::{Fmt, MenuEntryVM, State};
use slint::{ComponentHandle, ModelRc, SharedString, VecModel};
use tabula::address::Range;
use tabula::chart::{self, Chart, ChartKind, Element, LegendPos, Series};

fn num(v: Option<f64>) -> String {
    v.map(tabula::value::number_to_string).unwrap_or_default()
}

fn size(v: Option<f32>) -> String {
    v.map(|s| tabula::value::number_to_string(s as f64)).unwrap_or_default()
}

fn strs(v: Vec<String>) -> ModelRc<SharedString> {
    ModelRc::new(VecModel::from(v.into_iter().map(SharedString::from).collect::<Vec<_>>()))
}

impl App {
    fn sel_chart_ref(&self) -> Option<&Chart> {
        self.sel_chart.and_then(|i| self.wb.sheet().charts.get(i))
    }

    /// Elements of the selected chart, with their names.
    fn chart_elements(&self) -> Vec<(Element, String)> {
        let Some(ch) = self.sel_chart_ref() else { return vec![] };
        let data = chart::resolve(&self.wb, ch);
        chart::elements(ch, &data)
    }

    pub fn current_element(&self) -> (Element, Option<usize>) {
        self.chart_el.unwrap_or((Element::Area, None))
    }

    /// A click (or double-click) inside a chart at chart-local coordinates.
    pub fn chart_click(&mut self, i: i32, x: f32, y: f32, double: bool) {
        if !self.wb.sheet().may(tabula::protect::Allow::Objects) {
            return;
        }
        if self.edit.is_some() {
            self.commit_edit(0, 0, false);
        }
        let i = i.max(0) as usize;
        if i >= self.wb.sheet().charts.len() {
            return;
        }
        let was = self.sel_chart == Some(i);
        // the Quick Format popup shows again when the mouse is let go without moving the chart
        self.quick_fmt = false;
        self.sel_chart = Some(i);
        self.slicer_ui.sel = None;
        self.sel_chart_sheet = self.wb.active;
        let hit = self.chart_cache.get(i).and_then(|c| c.as_ref()).and_then(|c| c.drawing.hit(x, y));
        let (el, point) = hit.unwrap_or((Element::Area, None));
        // clicking a selected series again selects the single point under the pointer (as in Excel)
        let prev = if was { self.chart_el } else { None };
        self.chart_el = Some(match (prev, el) {
            (Some((Element::Series(a), _)), Element::Series(b)) if a == b && point.is_some() && !double => (el, point),
            _ => (el, None),
        });
        if double {
            self.fmt_pane = true;
            if let (Element::Series(_), Some(p)) = (el, point) {
                if matches!(prev, Some((Element::Series(_), Some(_)))) {
                    self.chart_el = Some((el, Some(p)));
                }
            }
        }
        self.fmt_error.clear();
        self.refresh();
    }

    /// Bounding box of the selected element inside chart `i`, for its outline.
    pub fn element_box(&self, i: usize) -> Option<(f32, f32, f32, f32)> {
        if self.sel_chart != Some(i) {
            return None;
        }
        let (el, point) = self.chart_el?;
        if el == Element::Area {
            return None;
        }
        self.chart_cache.get(i)?.as_ref()?.drawing.bounds(el, point)
    }

    /// Push the selected element's settings into the Format pane (only when something changed,
    /// so text being typed isn't overwritten).
    pub fn render_fmt_pane(&mut self) {
        let ui = self.ui();
        let st = ui.global::<State>();
        let f = ui.global::<Fmt>();
        let Some(ci) = self.sel_chart else {
            st.set_fmt_pane(false);
            return;
        };
        let Some(ch) = self.wb.sheet().charts.get(ci).cloned() else { return };
        let els = self.chart_elements();
        let (mut el, point) = self.current_element();
        if !els.iter().any(|e| e.0 == el) {
            el = Element::Area;
            self.chart_el = Some((el, None));
        }
        let name = els.iter().find(|e| e.0 == el).map(|e| e.1.clone()).unwrap_or_default();
        st.set_chart_el_name(name.clone().into());
        st.set_fmt_pane(self.fmt_pane);
        f.set_error(self.fmt_error.clone().into());
        if !self.fmt_pane {
            return;
        }
        let key = format!("{}|{}|{:?}|{:?}|{}", self.wb.active, ci, el, point, self.rev);
        if key == self.fmt_key {
            return;
        }
        self.fmt_key = key;
        f.set_elements(strs(els.iter().map(|e| e.1.clone()).collect()));
        f.set_element(els.iter().position(|e| e.0 == el).unwrap_or(0) as i32);
        let sheet = self.wb.sheet().name.clone();
        let _ = sheet;
        let reftext = |r: &Option<chart::DataRef>| r.as_ref().map(|r| format!("={}", r.to_formula())).unwrap_or_default();
        match el {
            Element::Series(i) => {
                f.set_kind("series".into());
                f.set_heading("Format Data Series".into());
                let data = chart::resolve(&self.wb, &ch);
                let s = ch.series.get(i).cloned().unwrap_or_default();
                f.set_s_name(match &s.name_ref {
                    Some(_) => reftext(&s.name_ref),
                    None => data.get(i).map(|d| d.name.clone()).unwrap_or(s.name_text.clone()),
                }
                .into());
                f.set_s_vals(reftext(&s.vals).into());
                f.set_s_cats(reftext(&s.cats).into());
                f.set_cats_label(if ch.kind == ChartKind::Scatter { "X values".into() } else { "Category labels".into() });
                let line = matches!(ch.kind, ChartKind::Line | ChartKind::Scatter);
                f.set_is_line(line);
                f.set_is_round(ch.kind.is_round());
                f.set_s_fill(rgb(chart::fill_of(&ch, i)));
                f.set_s_fill_auto(s.fmt.fill.is_none());
                f.set_s_line(rgb(if line { chart::line_of(&ch, i) } else { s.fmt.line.unwrap_or(0x000000) }));
                f.set_s_line_auto(s.fmt.line.is_none());
                f.set_s_width(size(s.fmt.width).into());
                f.set_s_markers(s.fmt.markers.unwrap_or(ch.markers));
                f.set_is_scatter(ch.kind == tabula::chart::ChartKind::Scatter);
                f.set_s_joined(s.fmt.joined);
                f.set_s_labels(s.fmt.labels.unwrap_or(ch.data_labels));
                f.set_s_shown(!s.fmt.hidden);
                let cats = data.get(i).map(|d| d.cats.clone()).unwrap_or_default();
                let mut pts = vec!["All points".to_string()];
                pts.extend(cats.iter().enumerate().map(|(j, c)| if c.is_empty() { format!("Point {}", j + 1) } else { c.clone() }));
                f.set_points(strs(pts));
                let p = point.map(|p| p + 1).unwrap_or(0);
                f.set_point(p as i32);
                if let Some(j) = point {
                    f.set_p_fill(rgb(chart::point_color(&ch, i, j)));
                    f.set_p_fill_auto(s.fmt.point(j).is_none());
                }
                f.set_can_up(i > 0);
                f.set_can_down(i + 1 < ch.series.len());
                if ch.pivot_data.is_some() && !ch.pivot.is_empty() {
                    self.fmt_error = "This is a PivotChart: its data comes from the PivotTable, so the references here are read only.".into();
                    f.set_error(self.fmt_error.clone().into());
                }
            }
            Element::Title => {
                f.set_kind("title".into());
                f.set_heading("Format Chart Title".into());
                f.set_t_show(ch.show_title);
                let data = chart::resolve(&self.wb, &ch);
                f.set_t_text(chart::title_text(&ch, &data).into());
                f.set_t_size(size(ch.title_fmt.size).into());
                f.set_t_bold(ch.title_fmt.bold.unwrap_or(false));
                f.set_t_color(rgb(ch.title_fmt.color.unwrap_or(0x595959)));
            }
            Element::Legend => {
                f.set_kind("legend".into());
                f.set_heading("Format Legend".into());
                f.set_l_pos(match ch.legend {
                    LegendPos::None => 0,
                    LegendPos::Right => 1,
                    LegendPos::Top => 2,
                    LegendPos::Left => 3,
                    LegendPos::Bottom => 4,
                });
                f.set_l_size(size(ch.legend_fmt.size).into());
                f.set_l_color(rgb(ch.legend_fmt.color.unwrap_or(0x595959)));
            }
            Element::CatAxis | Element::ValAxis => {
                let is_val = el == Element::ValAxis;
                let ax = if is_val { &ch.val_axis } else { &ch.cat_axis };
                f.set_kind("axis".into());
                f.set_heading("Format Axis".into());
                f.set_ax_is_val(is_val);
                f.set_ax_numeric(is_val || ch.kind == ChartKind::Scatter);
                let horizontal = (ch.kind == ChartKind::Bar) == is_val;
                f.set_ax_title(if horizontal { ch.x_title.clone() } else { ch.y_title.clone() }.into());
                f.set_ax_min(num(ax.min).into());
                f.set_ax_max(num(ax.max).into());
                f.set_ax_major(num(ax.major).into());
                f.set_ax_fmt(ax.num_fmt.clone().into());
                f.set_ax_size(size(ax.text.size).into());
                f.set_ax_color(rgb(ax.text.color.unwrap_or(0x595959)));
                f.set_ax_hide(ax.hidden);
                f.set_ax_grid(ch.gridlines);
            }
            Element::Area => {
                f.set_kind("area".into());
                f.set_heading("Format Chart Area".into());
                f.set_a_fill(rgb(ch.area_fill.unwrap_or(0xFFFFFF)));
                f.set_a_border(rgb(ch.area_border.unwrap_or(0xD9D9D9)));
                f.set_a_no_border(ch.no_border);
                f.set_a_style(ch.style as i32);
            }
            Element::Plot => {
                f.set_kind("plot".into());
                f.set_heading("Format Plot Area".into());
                f.set_pl_fill(rgb(ch.plot_fill.unwrap_or(0xFFFFFF)));
                f.set_pl_auto(ch.plot_fill.is_none());
            }
            Element::Labels => {
                f.set_kind("labels".into());
                f.set_heading("Format Data Labels".into());
                f.set_d_show(ch.data_labels || ch.series.iter().any(|s| s.fmt.labels == Some(true)));
                f.set_d_size(size(ch.labels_fmt.size).into());
                f.set_d_color(rgb(ch.labels_fmt.color.unwrap_or(0x595959)));
            }
        }
    }

    /// A change made in the Format pane (or a colour picked for it).
    pub fn fmt_set(&mut self, key: &str, value: &str) {
        let Some(ci) = self.sel_chart else { return };
        if ci >= self.wb.sheet().charts.len() {
            return;
        }
        let (el, point) = self.current_element();
        self.fmt_error.clear();
        match key {
            "pick" => {
                self.begin_ref_pick(value);
                self.refresh();
                return;
            }
            "element" => {
                let els = self.chart_elements();
                if let Some(e) = value.parse::<usize>().ok().and_then(|i| els.get(i)) {
                    self.chart_el = Some((e.0, None));
                }
                self.fmt_key.clear();
                self.refresh();
                return;
            }
            "point" => {
                let p: usize = value.parse().unwrap_or(0);
                self.chart_el = Some((el, if p == 0 { None } else { Some(p - 1) }));
                self.fmt_key.clear();
                self.refresh();
                return;
            }
            "s-up" | "s-down" | "s-delete" | "s-add" => {
                let Element::Series(i) = el else { return };
                self.checkpoint();
                let ch = &mut self.wb.sheet_mut().charts[ci];
                let n = ch.series.len();
                let sel = match key {
                    "s-up" if i > 0 && i < n => {
                        ch.series.swap(i, i - 1);
                        Some(i - 1)
                    }
                    "s-down" if i + 1 < n => {
                        ch.series.swap(i, i + 1);
                        Some(i + 1)
                    }
                    "s-delete" if i < n => {
                        ch.series.remove(i);
                        if ch.series.is_empty() { None } else { Some(i.min(ch.series.len() - 1)) }
                    }
                    "s-add" => {
                        let cats = ch.series.last().and_then(|s| s.cats.clone());
                        ch.series.push(Series { name_text: format!("Series{}", n + 1), cats, ..Default::default() });
                        Some(n)
                    }
                    _ => Some(i),
                };
                ch.source = None;
                self.chart_el = Some(match sel {
                    Some(s) => (Element::Series(s), None),
                    None => (Element::Area, None),
                });
                if key == "s-add" {
                    self.status = "Series added: enter its values in the Format pane".into();
                }
                self.fmt_key.clear();
                self.after_change();
                self.refresh();
                return;
            }
            _ => {}
        }
        // translate pane keys into the element's own keys
        let k = match key {
            "p-fill" => match point {
                Some(j) => format!("p-fill:{}", j),
                None => "s-fill".into(),
            },
            k if k.starts_with("ax-") => format!("{}-{}", if el == Element::ValAxis { "y" } else { "x" }, &k[3..]),
            k => k.to_string(),
        };
        let sheet = self.wb.sheet().name.clone();
        let mut ch = self.wb.sheet().charts[ci].clone();
        let before = ch.clone();
        match chart::apply_prop(&mut ch, el, &k, value, &sheet) {
            Ok(()) => {
                if ch != before {
                    self.checkpoint();
                    self.wb.sheet_mut().charts[ci] = ch;
                    self.fmt_key.clear();
                    self.after_change();
                    self.refresh();
                }
            }
            Err(e) => {
                self.fmt_error = e;
                self.refresh();
            }
        }
    }

    pub fn chart_el_menu(&self) -> Vec<MenuEntryVM> {
        let cur = self.current_element().0;
        self.chart_elements().into_iter().enumerate().map(|(i, (e, n))| super::commands::chk(&n, &format!("chart-el:{}", i), e == cur)).collect()
    }

    pub fn chart_context_extra(&self) -> Vec<MenuEntryVM> {
        let (el, _) = self.current_element();
        let name = self.chart_elements().into_iter().find(|e| e.0 == el).map(|e| e.1).unwrap_or("Chart Area".into());
        let what = match el {
            Element::Series(_) => "Data Series".to_string(),
            _ => name,
        };
        vec![mi(&format!("Format {}…", what), "chart-format")]
    }

    pub fn chart_fmt_command(&mut self, cmd: &str) -> bool {
        match cmd {
            "chart-format" => {
                if self.sel_chart.is_some() {
                    self.fmt_pane = true;
                    self.fmt_key.clear();
                }
            }
            "chart-format-close" => self.fmt_pane = false,
            "chart-filter" => self.open_chart_filters(),
            c if c.starts_with("cf-series:") || c.starts_with("cf-cat:") || c == "cf-all" => {
                let Some(ci) = self.sel_chart else { return true };
                let ch = &mut self.wb.sheet_mut().charts[ci];
                if let Some(i) = c.strip_prefix("cf-series:").and_then(|x| x.parse::<usize>().ok()) {
                    if let Some(s) = ch.series.get_mut(i) {
                        s.fmt.hidden = !s.fmt.hidden;
                    }
                } else if let Some(j) = c.strip_prefix("cf-cat:").and_then(|x| x.parse::<usize>().ok()) {
                    if let Some(p) = ch.hidden_cats.iter().position(|x| *x == j) {
                        ch.hidden_cats.remove(p);
                    } else {
                        ch.hidden_cats.push(j);
                        ch.hidden_cats.sort();
                    }
                } else {
                    for s in ch.series.iter_mut() {
                        s.fmt.hidden = false;
                    }
                    ch.hidden_cats.clear();
                }
                self.wb.dirty = true;
                self.rev += 1;
                self.sync_chart_filters();
            }
            "cf-ok" => {
                let __ui = self.ui();
                __ui.global::<crate::State>().set_dialog("".into());
                self.focus_grid();
            }
            c if c.starts_with("chart-el:") => {
                let els = self.chart_elements();
                if let Some(e) = c[9..].parse::<usize>().ok().and_then(|i| els.get(i)) {
                    self.chart_el = Some((e.0, None));
                    self.fmt_key.clear();
                }
            }
            _ => return false,
        }
        true
    }

    /// The selected chart's data ranges on this sheet: the selected series only, or every series.
    pub fn compute_ref_boxes(&mut self) {
        self.ref_boxes.clear();
        // a formula being edited: outline the cells it refers to on this sheet
        if !self.formula_refs.is_empty() {
            let si = self.wb.active;
            for (i, sp) in self.formula_refs.iter().enumerate() {
                if sp.sheet == Some(si) {
                    let range = Range::new(sp.range.r1, sp.range.c1, sp.range.r2.min(tabula::address::MAX_ROWS - 1), sp.range.c2.min(tabula::address::MAX_COLS - 1));
                    self.ref_boxes.push(super::RefBox { range, series: i, which: 9, colour: Some(sp.colour), tint: true });
                }
            }
            return;
        }
        self.ref_boxes = self.track_boxes();
        let Some(ch) = self.sel_chart_ref().cloned() else { return };
        if !ch.pivot.is_empty() && ch.pivot_data.is_some() {
            return;
        }
        let name = self.wb.sheet().name.clone();
        let only = match self.current_element().0 {
            Element::Series(i) => Some(i),
            _ => None,
        };
        for (i, s) in ch.series.iter().enumerate() {
            if only.map(|o| o != i).unwrap_or(false) {
                continue;
            }
            for (which, r) in [(0u8, &s.name_ref), (1, &s.cats), (2, &s.vals)] {
                if let Some(r) = r {
                    if r.sheet.eq_ignore_ascii_case(&name) && !self.ref_boxes.iter().any(|b| b.range == r.range && b.which == which) {
                        self.ref_boxes.push(super::RefBox { range: r.range, series: i, which, colour: None, tint: only.is_some() });
                    }
                }
            }
        }
    }

    /// The range box whose corner handle is under a grid position.
    pub fn ref_handle_at(&self, x: f32, y: f32) -> Option<super::RefBox> {
        let ca = self.axis(true);
        let ra = self.axis(false);
        let _ = (&ca, &ra);
        for b in self.ref_boxes.iter().rev().filter(|b| b.colour.is_none()) {
            let (hx, hy) = (self.gpos_far(true, b.range.c2 + 1), self.gpos_far(false, b.range.r2 + 1));
            if (x - hx).abs() <= 6.0 && (y - hy).abs() <= 6.0 {
                return Some(b.clone());
            }
        }
        None
    }

    /// Drag a range handle to (r, c): the range grows or shrinks from its top-left corner.
    /// Values and categories that run alongside it in other series follow (as in Excel).
    pub fn ref_drag_to(&mut self, series: usize, which: u8, r1: u32, c1: u32, r: u32, c: u32) {
        let Some(ci) = self.sel_chart else { return };
        // with one series selected, only its own range changes; with the whole chart selected,
        // ranges running alongside follow so every series stays the same length (as in Excel)
        let only_this = matches!(self.current_element().0, Element::Series(_));
        let ch = &mut self.wb.sheet_mut().charts[ci];
        let Some(s) = ch.series.get(series) else { return };
        let slot = match which {
            0 => &s.name_ref,
            1 => &s.cats,
            _ => &s.vals,
        };
        let Some(old) = slot.clone() else { return };
        // a single column (or row) of data keeps its shape: dragging changes only its length
        let col_shape = old.range.cols() == 1 && old.range.rows() > 1;
        let row_shape = old.range.rows() == 1 && old.range.cols() > 1;
        let new = if col_shape && which != 0 {
            Range::new(r1.min(r), old.range.c1, r1.max(r), old.range.c2)
        } else if row_shape && which != 0 {
            Range::new(old.range.r1, c1.min(c), old.range.r2, c1.max(c))
        } else {
            Range::new(r1.min(r), c1.min(c), r1.max(r), c1.max(c))
        };
        if new == old.range {
            return;
        }
        let (dr2, dc2) = (new.r2 as i64 - old.range.r2 as i64, new.c2 as i64 - old.range.c2 as i64);
        let tall = old.range.cols() == 1 && which != 0;
        let wide = old.range.rows() == 1 && which != 0;
        for (k, s) in ch.series.iter_mut().enumerate() {
            for (w, slot) in [(0u8, &mut s.name_ref), (1, &mut s.cats), (2, &mut s.vals)] {
                let Some(rf) = slot.as_mut() else { continue };
                if k == series && w == which {
                    rf.range = new;
                    continue;
                }
                // ranges running alongside (same start) follow the change in length
                if !only_this && w != 0 && which != 0 && rf.sheet.eq_ignore_ascii_case(&old.sheet) {
                    if tall && rf.range.cols() == 1 && rf.range.r1 == old.range.r1 && rf.range.r2 == old.range.r2 {
                        rf.range.r2 = (rf.range.r2 as i64 + dr2).max(rf.range.r1 as i64) as u32;
                    } else if wide && rf.range.rows() == 1 && rf.range.c1 == old.range.c1 && rf.range.c2 == old.range.c2 {
                        rf.range.c2 = (rf.range.c2 as i64 + dc2).max(rf.range.c1 as i64) as u32;
                    }
                }
            }
        }
        ch.source = None;
        self.fmt_key.clear();
    }

    /// Start picking a range on the sheet for a Format pane field (s-name, s-vals, s-cats).
    pub fn begin_ref_pick(&mut self, key: &str) {
        if self.sel_chart.is_none() {
            return;
        }
        self.ref_pick = Some(key.to_string());
        let what = match key {
            "s-name" => "the series name",
            "s-cats" => "the category labels",
            _ => "the series values",
        };
        self.status = format!("Drag across the cells for {}, then let go (Esc cancels)", what);
    }

    /// The selection made while picking becomes the field's reference.
    pub fn finish_ref_pick(&mut self) {
        let Some(key) = self.ref_pick.take() else { return };
        if let Some(field) = key.strip_prefix("sd-") {
            self.sd_pick_done(field, false);
            return;
        }
        let sel = self.sel();
        let r = chart::DataRef::new(&self.wb.sheet().name, sel);
        self.status.clear();
        self.fmt_set(&key, &format!("={}", r.to_formula()));
    }

    pub fn open_chart_filters(&mut self) {
        if self.sel_chart.is_none() {
            return;
        }
        self.checkpoint();
        self.sync_chart_filters();
        self.set_dialog("chart-filter");
    }

    fn sync_chart_filters(&self) {
        let Some(ch) = self.sel_chart_ref() else { return };
        let data = chart::resolve(&self.wb, ch);
        let series: Vec<crate::CheckItemVM> = data
            .iter()
            .enumerate()
            .map(|(i, s)| crate::CheckItemVM { label: s.name.clone().into(), key: i.to_string().into(), checked: !ch.series.get(i).map(|x| x.fmt.hidden).unwrap_or(false) })
            .collect();
        let cats: Vec<crate::CheckItemVM> = chart::category_labels(&self.wb, ch)
            .into_iter()
            .enumerate()
            .map(|(j, c)| crate::CheckItemVM { label: if c.is_empty() { format!("({})", j + 1).into() } else { c.into() }, key: j.to_string().into(), checked: !ch.hidden_cats.contains(&j) })
            .collect();
        let __ui = self.ui();
        let d = __ui.global::<crate::Dlg>();
        d.set_cf_series(slint::ModelRc::new(slint::VecModel::from(series)));
        d.set_cf_cats(slint::ModelRc::new(slint::VecModel::from(cats)));
    }
}

/// The Quick Format popup: a small panel beside a clicked chart element for its colour,
/// line weight, markers, smoothing and data labels, with More Options… for the Format pane.
impl App {
    /// What the popup's colour sets for the selected element: (Format pane key, label).
    fn qf_target(&self) -> Option<(&'static str, &'static str)> {
        let ch = self.sel_chart_ref()?;
        let line = matches!(ch.kind, ChartKind::Line | ChartKind::Scatter);
        Some(match self.current_element() {
            (Element::Series(_), Some(_)) => ("p-fill", "Point colour"),
            (Element::Series(_), None) if line => ("s-line", "Line colour"),
            (Element::Series(_), None) => ("s-fill", "Fill colour"),
            (Element::Title, _) => ("t-color", "Text colour"),
            (Element::Legend, _) => ("l-color", "Text colour"),
            (Element::CatAxis | Element::ValAxis, _) => ("ax-color", "Text colour"),
            (Element::Labels, _) => ("d-color", "Text colour"),
            (Element::Plot, _) => ("pl-fill", "Fill colour"),
            (Element::Area, _) => return None,
        })
    }

    pub fn render_quick_fmt(&self) {
        let ui = self.ui();
        let st = ui.global::<State>();
        let target = if self.quick_fmt && !self.fmt_pane { self.qf_target() } else { None };
        let (Some((_, label)), Some(ch)) = (target, self.sel_chart_ref()) else {
            st.set_qf_open(false);
            return;
        };
        let (el, point) = self.current_element();
        let name = self.chart_elements().into_iter().find(|e| e.0 == el).map(|e| e.1).unwrap_or_default();
        let name = match (el, point) {
            (Element::Series(i), Some(j)) => {
                let data = chart::resolve(&self.wb, ch);
                let cat = data.get(i).and_then(|d| d.cats.get(j)).cloned().unwrap_or_else(|| (j + 1).to_string());
                format!("{}: point {}", name, cat)
            }
            _ => name,
        };
        st.set_qf_open(true);
        st.set_qf_title(name.into());
        st.set_qf_colour_label(label.into());
        let line = matches!(ch.kind, ChartKind::Line | ChartKind::Scatter);
        match el {
            Element::Series(i) if point.is_none() => {
                let s = ch.series.get(i).cloned().unwrap_or_default();
                st.set_qf_series(true);
                st.set_qf_line(line);
                st.set_qf_width(s.fmt.width.unwrap_or(if line { 2.25 } else { 0.0 }));
                st.set_qf_markers(s.fmt.markers.unwrap_or(ch.markers));
                st.set_qf_smooth(s.fmt.smooth.unwrap_or(false));
                st.set_qf_labels(s.fmt.labels.unwrap_or(ch.data_labels));
            }
            _ => {
                st.set_qf_series(false);
                st.set_qf_line(false);
            }
        }
        st.set_qf_bold(match el { Element::Title => ch.title_fmt.bold, Element::Legend => ch.legend_fmt.bold, Element::Labels => ch.labels_fmt.bold, Element::ValAxis => ch.val_axis.text.bold, Element::CatAxis => ch.cat_axis.text.bold, _ => None }.unwrap_or(false));
        st.set_qf_can_bold(matches!(el, Element::Title | Element::Legend | Element::Labels | Element::CatAxis | Element::ValAxis));
    }

    pub fn quick_fmt_command(&mut self, cmd: &str) -> bool {
        if !cmd.starts_with("qf-") {
            return false;
        }
        match cmd {
            "qf-show" => {
                // after a click that didn't move the chart
                self.quick_fmt = self.qf_target().is_some();
            }
            "qf-close" => self.quick_fmt = false,
            "qf-more" => {
                self.quick_fmt = false;
                self.fmt_pane = true;
                self.fmt_key.clear();
            }
            c if c.starts_with("qf-colour:") => {
                if let Some((key, _)) = self.qf_target() {
                    self.fmt_set(key, &c[10..]);
                }
            }
            c if c.starts_with("qf-width:") => self.fmt_set("s-width", &c[9..]),
            "qf-markers" | "qf-smooth" | "qf-labels" => {
                let (el, _) = self.current_element();
                let Some(ch) = self.sel_chart_ref() else { return true };
                let Element::Series(i) = el else { return true };
                let f = ch.series.get(i).map(|s| s.fmt.clone()).unwrap_or_default();
                let (key, now) = match cmd {
                    "qf-markers" => ("s-markers", f.markers.unwrap_or(ch.markers)),
                    "qf-smooth" => ("s-smooth", f.smooth.unwrap_or(false)),
                    _ => ("s-labels", f.labels.unwrap_or(ch.data_labels)),
                };
                self.fmt_set(key, if now { "false" } else { "true" });
            }
            "qf-bold" => {
                let (el, _) = self.current_element();
                let Some(ch) = self.sel_chart_ref() else { return true };
                let (key, now) = match el {
                    Element::Title => ("t-bold", ch.title_fmt.bold.unwrap_or(false)),
                    Element::Legend => ("l-bold", ch.legend_fmt.bold.unwrap_or(false)),
                    Element::Labels => ("d-bold", ch.labels_fmt.bold.unwrap_or(false)),
                    Element::CatAxis | Element::ValAxis => ("ax-bold", if el == Element::ValAxis { ch.val_axis.text.bold } else { ch.cat_axis.text.bold }.unwrap_or(false)),
                    _ => return true,
                };
                self.fmt_set(key, if now { "false" } else { "true" });
            }
            _ => return false,
        }
        self.refresh();
        true
    }
}
