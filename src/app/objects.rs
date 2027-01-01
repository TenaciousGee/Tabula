//! Charts and PivotTables in the app: drawing charts over the grid, selection/move/resize,
//! the Insert / Chart Design / PivotTable Analyze commands, the PivotTable Fields pane and
//! the PivotTable dialogs.

use super::App;
use super::commands::{off, chk, mi, mk, sep};
use crate::{ChartPathVM, ChartTextVM, ChartVM, CheckItemVM, Dlg, MenuEntryVM, PivotFieldVM, State};
use slint::{ComponentHandle, ModelRc, SharedString, VecModel};
use tabula::address::{MAX_COLS, MAX_ROWS, Range, parse_range};
use tabula::ops;
use tabula::chart::{self, Chart, ChartKind, DataRef, Grouping, LegendPos};
use tabula::pivot::{self, Agg, Area, DateGroup, ItemSort, PLayout, Pivot, Role, ShowAs};
use tabula::value::Value;
use tabula::workbook::*;

const PIVOT_FILL: u32 = 0xDDEBF7;
const PIVOT_LINE: u32 = 0x9BC2E6;
const ACCOUNTING: &str = "_-£* #,##0.00_-;-£* #,##0.00_-;_-£* \"-\"??_-;_-@_-";
const VALUE_FORMATS: [(&str, &str); 8] = [
    ("Automatic", ""),
    ("General", "General"),
    ("Number (0.00)", "0.00"),
    ("Number with separator (#,##0.00)", "#,##0.00"),
    ("Whole number (#,##0)", "#,##0"),
    ("Currency (£#,##0.00)", "£#,##0.00"),
    ("Accounting (£)", ACCOUNTING),
    ("Percentage (0.00%)", "0.00%"),
];

fn col(c: u32) -> slint::Color {
    super::rgb(c)
}

fn area_of(i: i32) -> Option<Area> {
    match i {
        0 => Some(Area::Filters),
        1 => Some(Area::Columns),
        2 => Some(Area::Rows),
        3 => Some(Area::Values),
        _ => None,
    }
}

/// Cached drawing for one chart: rebuilt only when the chart or its data change.
pub struct ChartCache {
    pub key: String,
    pub drawing: chart::Drawing,
    pub paths: ModelRc<ChartPathVM>,
    pub texts: ModelRc<ChartTextVM>,
}

/// State for the PivotTable dialogs.
#[derive(Default, Clone)]
pub struct PivotUi {
    /// Sheet and pivot index the Field Settings dialog applies to, with the area and position.
    pub target: Option<(usize, usize, Area, usize)>,
    pub items: Vec<(String, bool)>,
    /// Where the last heading's menu opened, for the one that follows it.
    pub at: (f32, f32),
    pub filter: (super::pivot_ui::FilterKind, Area, usize),
    /// The field being put into ranges, or whose group is being renamed (and from what).
    pub grouping: (Area, usize),
    pub renaming: (u32, String),
    /// The units of time ticked for grouping dates, and the functions for subtotals.
    pub units: [bool; 7],
    pub subs: [bool; 11],
    /// The field that calculated items are being made for, when it's not fields that are.
    pub items_of: Option<(Area, usize)>,
}

impl App {
    /// A new chart's colours: those of Excel's current theme if the workbook has it.
    fn new_chart_style(&self) -> u8 {
        if self.wb.theme_colours()[4..10] == chart::PALETTES[chart::OFFICE as usize] { chart::OFFICE } else { 0 }
    }

    // -----------------------------------------------------------------------
    // Charts: drawing
    // -----------------------------------------------------------------------

    pub fn render_charts(&mut self) {
        let si = self.wb.active;
        let zoom = self.wb.sheet().zoom.max(0.1);
        let ca = self.axis(true);
        let ra = self.axis(false);
        let (fw, fh) = (ca.fsize, ra.fsize);
        let (frz_c, frz_r) = (self.wb.sheet().freeze_cols, self.wb.sheet().freeze_rows);
        if self.sel_chart_sheet != si || self.sel_chart.map(|i| i >= self.wb.sheet().charts.len()).unwrap_or(false) {
            self.sel_chart = None;
        }
        let mut vs = vec![];
        let mut vf = vec![];
        let n = self.wb.sheet().charts.len();
        self.chart_cache.resize_with(n, || None);
        for i in 0..n {
            let ch = self.wb.sheets[si].charts[i].clone();
            let (w, h) = (ch.w * zoom, ch.h * zoom);
            let x = self.gpos_far(true, ch.col) + ch.dx * zoom;
            let y = self.gpos_far(false, ch.row) + ch.dy * zoom;
            let frozen = ch.col < frz_c || ch.row < frz_r;
            // the drawing only depends on the chart's settings, size and data
            let mut look = ch.clone();
            look.col = 0;
            look.row = 0;
            look.dx = 0.0;
            look.dy = 0.0;
            // data is only re-read after the workbook changes
            let key = format!("{}|{}|{}|{:?}", self.rev, si, zoom, look);
            let hit = self.chart_cache[i].as_ref().map(|c| c.key == key).unwrap_or(false);
            if !hit {
                let d = chart::render(&self.wb, &ch, w, h, zoom);
                let paths: Vec<ChartPathVM> = d
                    .paths
                    .iter()
                    .map(|p| ChartPathVM {
                        d: p.d.clone().into(),
                        fill: p.fill.map(col).unwrap_or(slint::Color::from_argb_u8(0, 0, 0, 0)),
                        stroke: p.stroke.map(col).unwrap_or(slint::Color::from_argb_u8(0, 0, 0, 0)),
                        sw: p.width,
                    })
                    .collect();
                let texts: Vec<ChartTextVM> = d
                    .texts
                    .iter()
                    .map(|t| ChartTextVM { x: t.x, y: t.y, w: t.w, h: t.h, text: t.text.clone().into(), size: t.size, color: col(t.color), bold: t.bold, align: t.align as i32, rot: t.rotate, wrap: t.wrap })
                    .collect();
                self.chart_cache[i] = Some(ChartCache { key, drawing: chart::Drawing { paths: vec![], texts: vec![], hits: d.hits, lines: d.lines }, paths: ModelRc::new(VecModel::from(paths)), texts: ModelRc::new(VecModel::from(texts)) });
            }
            let sb = self.element_box(i);
            let cc = self.chart_cache[i].as_ref().unwrap();
            let (sx, sy, sw, sh) = sb.unwrap_or((0.0, 0.0, 0.0, 0.0));
            // the selected element's outline follows its own shape
            let (halo, outline, handles) = match (sb, self.chart_el) {
                (Some(_), Some((el, pt))) => cc.drawing.selection(el, pt),
                _ => (String::new(), String::new(), vec![]),
            };
            let handles: Vec<crate::PtVM> = handles.into_iter().map(|(x, y)| crate::PtVM { x, y }).collect();
            let vm = ChartVM {
                index: i as i32,
                x: if frozen { x } else { x - fw },
                y: if frozen { y } else { y - fh },
                w,
                h,
                selected: self.sel_chart == Some(i),
                paths: cc.paths.clone(),
                texts: cc.texts.clone(),
                sel_show: sb.is_some(),
                sel_x: sx,
                sel_y: sy,
                sel_w: sw,
                sel_h: sh,
                sel_halo: halo.into(),
                sel_outline: outline.into(),
                sel_handles: ModelRc::new(VecModel::from(handles)),
            };
            if frozen {
                vf.push(vm);
            } else {
                vs.push(vm);
            }
        }
        super::render::sync(&self.models.charts_s, vs);
        super::render::sync(&self.models.charts_f, vf);
    }

    /// Cells-area position of a column/row edge, accurate well beyond the visible area.
    pub fn gpos_far(&self, cols: bool, i: u32) -> f32 {
        let sh = self.wb.sheet();
        let z = sh.zoom;
        let (freeze, start, off) = if cols { (sh.freeze_cols, sh.left_col.max(sh.freeze_cols), sh.off_x) } else { (sh.freeze_rows, sh.top_row.max(sh.freeze_rows), sh.off_y) };
        let size = |k: u32| (if cols { sh.col_width(k) } else { sh.row_height(k) }) * z;
        let fs: f32 = (0..freeze).map(size).sum();
        if i < freeze {
            return (0..i).map(size).sum();
        }
        let limit = 20000.0;
        let mut x = 0.0;
        if i >= start {
            let mut k = start;
            while k < i && x < limit {
                x += size(k);
                k += 1;
            }
        } else {
            let mut k = start;
            while k > i && x > -limit {
                k -= 1;
                x -= size(k);
            }
        }
        fs + x - off
    }

    /// Move an anchor (index + offset, 100% zoom pixels) by `delta` pixels along an axis.
    pub(super) fn advance(&self, cols: bool, idx: u32, off: f32, delta: f32) -> (u32, f32) {
        let sh = self.wb.sheet();
        let size = |k: u32| if cols { sh.col_width(k) } else { sh.row_height(k) };
        let max = if cols { MAX_COLS } else { MAX_ROWS };
        let mut i = idx;
        let mut o = off + delta;
        let mut guard = 0;
        while o < 0.0 && i > 0 && guard < 100_000 {
            i -= 1;
            o += size(i);
            guard += 1;
        }
        if o < 0.0 {
            o = 0.0;
        }
        while guard < 200_000 {
            let s = size(i);
            if (s <= 0.0 || o >= s) && i + 1 < max {
                o -= s.max(0.0);
                i += 1;
            } else {
                break;
            }
            guard += 1;
        }
        (i, o.max(0.0))
    }

    pub fn chart_select(&mut self, i: i32) {
        if !self.wb.sheet().may(tabula::protect::Allow::Objects) {
            return;
        }
        if self.edit.is_some() {
            self.commit_edit(0, 0, false);
        }
        let i = i.max(0) as usize;
        if i < self.wb.sheet().charts.len() {
            self.sel_chart = Some(i);
            self.sel_chart_sheet = self.wb.active;
            self.slicer_ui.sel = None;
        }
        self.refresh();
    }

    pub fn chart_move(&mut self, i: i32, dx: f32, dy: f32) {
        if !self.wb.sheet().may(tabula::protect::Allow::Objects) {
            return;
        }
        let i = i as usize;
        if i >= self.wb.sheet().charts.len() {
            return;
        }
        self.checkpoint();
        let z = self.wb.sheet().zoom.max(0.1);
        let ch = self.wb.sheet().charts[i].clone();
        let (c, ox) = self.advance(true, ch.col, ch.dx, dx / z);
        let (r, oy) = self.advance(false, ch.row, ch.dy, dy / z);
        let m = &mut self.wb.sheet_mut().charts[i];
        m.col = c;
        m.dx = ox;
        m.row = r;
        m.dy = oy;
        self.sel_chart = Some(i);
        self.refresh();
    }

    pub fn chart_resize(&mut self, i: i32, gx: f32, gy: f32, gw: f32, gh: f32) {
        if !self.wb.sheet().may(tabula::protect::Allow::Objects) {
            return;
        }
        let i = i as usize;
        if i >= self.wb.sheet().charts.len() {
            return;
        }
        self.checkpoint();
        let z = self.wb.sheet().zoom.max(0.1);
        let ch = self.wb.sheet().charts[i].clone();
        let (c, ox) = self.advance(true, ch.col, ch.dx, gx / z);
        let (r, oy) = self.advance(false, ch.row, ch.dy, gy / z);
        let m = &mut self.wb.sheet_mut().charts[i];
        m.col = c;
        m.dx = ox;
        m.row = r;
        m.dy = oy;
        m.w = (ch.w + gw / z).max(60.0);
        m.h = (ch.h + gh / z).max(40.0);
        self.refresh();
    }

    // -----------------------------------------------------------------------
    // Charts: creating and editing
    // -----------------------------------------------------------------------

    fn chart_source_range(&self) -> Option<Range> {
        let sh = self.wb.sheet();
        let sel = self.sel();
        if sel.rows() * sel.cols() > 1 && !sel.is_full_cols() && !sel.is_full_rows() {
            return Some(sel);
        }
        let (r, c) = sh.cursor;
        if sh.is_blank_at(r, c) && sh.current_region(r, c) == Range::cell(r, c) {
            return None;
        }
        Some(sh.current_region(r, c))
    }

    fn kind_variant(kind: &str, v: u32) -> (ChartKind, Grouping, bool) {
        let g = match v {
            1 => Grouping::Stacked,
            2 => Grouping::Percent,
            _ => Grouping::Clustered,
        };
        match kind {
            "bar" => (ChartKind::Bar, g, true),
            "line" => (ChartKind::Line, g, v != 3),
            "pie" => (if v == 1 { ChartKind::Doughnut } else { ChartKind::Pie }, Grouping::Clustered, true),
            "area" => (ChartKind::Area, g, true),
            "scatter" => (ChartKind::Scatter, Grouping::Clustered, true),
            _ => (ChartKind::Column, g, true),
        }
    }

    /// Insert a chart built from the selection (or the data region around the active cell).
    pub fn insert_chart(&mut self, kind: &str, variant: u32, new_sheet: bool) {
        let si = self.wb.active;
        let sheet_name = self.wb.sheet().name.clone();
        let (k, g, markers) = Self::kind_variant(kind, variant);
        let areas = self.sel_areas();
        let multi = if areas.len() > 1 {
            match chart::build_series_areas(&self.wb, &sheet_name, &areas, k) {
                Some(x) => Some(x),
                None => {
                    self.message("Tabula", "The selected areas need to line up (cover the same rows or the same columns) to make a chart.");
                    return;
                }
            }
        } else {
            None
        };
        let src = if multi.is_some() { areas.iter().copied().reduce(|a, b| Range::new(a.r1.min(b.r1), a.c1.min(b.c1), a.r2.max(b.r2), a.c2.max(b.c2))) } else { self.chart_source_range() };
        self.checkpoint();
        let mut ch = Chart { kind: k, grouping: g, markers, style: self.new_chart_style(), ..Default::default() };
        if let Some((series, rows)) = multi {
            ch.series = series;
            ch.by_rows = rows;
        } else if let Some(r) = src {
            let (series, by_rows) = chart::build_series(&self.wb, &sheet_name, r, k, None);
            ch.series = series;
            ch.by_rows = by_rows;
            ch.source = Some(DataRef::new(&sheet_name, r));
        }
        Self::default_titles(&self.wb, &mut ch);
        if new_sheet {
            // F11: a sheet holding just the chart, sized to the window
            let name = self.wb.unique_sheet_name("Chart1");
            let mut sh = Sheet::new(&name);
            sh.show_gridlines = false;
            ch.col = 0;
            ch.row = 0;
            ch.dx = 8.0;
            ch.dy = 8.0;
            ch.w = (self.view_w - 40.0).max(400.0);
            ch.h = (self.view_h - 40.0).max(260.0);
            sh.charts.push(ch);
            self.wb.sheets.insert(si, sh);
            self.wb.active = si;
        } else {
            // place it beside the data, near the top of the window (as Excel does)
            let sh = self.wb.sheet();
            let top = sh.top_row.max(sh.freeze_rows);
            let left = sh.left_col.max(sh.freeze_cols);
            let (r, c) = match src {
                Some(rg) => (rg.r1.max(top) + 1, (rg.c2 + 2).max(left)),
                None => (top + 1, left + 1),
            };
            // keep the whole chart inside the window
            let z = sh.zoom.max(0.1);
            let mut c = c;
            while c > left && self.gpos_far(true, c) + ch.w * z > self.view_w - 8.0 {
                c -= 1;
            }
            let mut r = r;
            while r > top && self.gpos_far(false, r) + ch.h * z > self.view_h - 8.0 {
                r -= 1;
            }
            ch.row = r;
            ch.col = c;
            self.wb.sheet_mut().charts.push(ch);
        }
        self.sel_chart = Some(self.wb.sheet().charts.len() - 1);
        self.sel_chart_sheet = self.wb.active;
        self.ui().global::<State>().set_ribbon_tab(6);
        self.after_change();
    }

    fn default_titles(wb: &Workbook, ch: &mut Chart) {
        let data = chart::resolve(wb, ch);
        ch.auto_title = data.len() == 1 || (ch.kind.is_round() && !data.is_empty());
        ch.title = if ch.auto_title { data[0].name.clone() } else { "Chart Title".into() };
        ch.legend = if data.len() <= 1 && !ch.kind.is_round() { LegendPos::None } else { LegendPos::Bottom };
    }

    fn sel_chart_mut(&mut self) -> Option<&mut Chart> {
        let i = self.sel_chart?;
        self.wb.sheet_mut().charts.get_mut(i)
    }

    fn edit_chart(&mut self, f: impl FnOnce(&mut Chart)) {
        if self.sel_chart.is_none() {
            self.status = "Select a chart first".into();
            return;
        }
        self.checkpoint();
        if let Some(ch) = self.sel_chart_mut() {
            f(ch);
        }
        self.after_change();
    }

    pub(crate) fn rebuild_series(wb: &Workbook, ch: &mut Chart, by_rows: Option<bool>) {
        if let Some(src) = ch.source.clone() {
            let (series, rows) = chart::build_series(wb, &src.sheet, src.range, ch.kind, by_rows);
            ch.series = series;
            ch.by_rows = rows;
        }
    }

    pub fn delete_chart(&mut self) {
        if let Some(i) = self.sel_chart {
            self.checkpoint();
            if i < self.wb.sheet().charts.len() {
                self.wb.sheet_mut().charts.remove(i);
            }
            self.sel_chart = None;
            self.chart_cache.clear();
            self.after_change();
        }
    }

    /// Keys while a chart is selected. Returns None to let the grid handle the key.
    pub fn chart_key(&mut self, t: &str, ctrl: bool) -> Option<bool> {
        use super::keys::key_is;
        use slint::platform::Key;
        self.sel_chart?;
        if key_is(t, Key::Delete) || key_is(t, Key::Backspace) {
            self.delete_chart();
            return Some(true);
        }
        if key_is(t, Key::Escape) {
            self.sel_chart = None;
            self.refresh();
            return Some(true);
        }
        if ctrl {
            match t.to_ascii_lowercase().as_str() {
                "c" | "x" => {
                    let i = self.sel_chart.unwrap();
                    self.chart_clip = self.wb.sheet().charts.get(i).cloned();
                    self.clip = None;
                    self.marquee = false;
                    if t.eq_ignore_ascii_case("x") {
                        self.delete_chart();
                    } else {
                        self.status = "Chart copied".into();
                        self.refresh();
                    }
                    return Some(true);
                }
                "v" => {
                    self.paste_chart();
                    return Some(true);
                }
                _ => {}
            }
        }
        // any other key returns focus to the cells
        self.sel_chart = None;
        None
    }

    /// Paste a copied chart at the active cell. Returns false when there's no chart to paste.
    pub fn paste_chart(&mut self) -> bool {
        let Some(mut ch) = self.chart_clip.clone() else { return false };
        self.checkpoint();
        let (r, c) = self.cursor();
        ch.row = r;
        ch.col = c;
        ch.dx = 0.0;
        ch.dy = 0.0;
        self.wb.sheet_mut().charts.push(ch);
        self.sel_chart = Some(self.wb.sheet().charts.len() - 1);
        self.sel_chart_sheet = self.wb.active;
        self.after_change();
        true
    }

    // -----------------------------------------------------------------------
    // PivotTables
    // -----------------------------------------------------------------------

    pub fn pivot_at(&self, si: usize, r: u32, c: u32) -> Option<usize> {
        self.wb.sheets.get(si)?.pivots.iter().position(|p| {
            let rg = p.out.unwrap_or(Range::new(p.anchor.0, p.anchor.1, p.anchor.0 + 1, p.anchor.1));
            rg.contains(r, c) || (r, c) == p.anchor
        })
    }

    /// The label under a cell with something to expand or collapse, and its PivotTable.
    pub fn pivot_toggle(&self, r: u32, c: u32) -> Option<(usize, pivot::Toggle)> {
        let pi = self.pivot_at(self.wb.active, r, c)?;
        let p = &self.wb.sheet().pivots[pi];
        let at = (r.checked_sub(p.anchor.0)?, c.checked_sub(p.anchor.1)?);
        // (not when the cell has come to hold something else)
        let t = &p.toggles.0[p.toggles.0.binary_search_by_key(&at, |t| (t.r, t.c)).ok()?];
        let f = if t.rows { &p.rows } else { &p.cols }.get(t.field)?;
        let shown = match self.wb.sheet().value(r, c) {
            Value::Text(x) => x == f.caption(&t.label),
            _ => self.wb.display(self.wb.active, r, c).text.trim() == t.label,
        };
        shown.then(|| (pi, t.clone()))
    }

    fn pivot_toggle_here(&self) -> Option<(usize, pivot::Toggle)> {
        let (r, c) = self.cursor();
        self.pivot_toggle(r, c)
    }

    /// The outer field for Expand Field and Collapse Field: the selected label's, or else the
    /// innermost that has anything to hide.
    fn pivot_field_here(&self) -> Option<(usize, pivot::Toggle)> {
        self.pivot_toggle_here().or_else(|| {
            let pi = self.active_pivot()?;
            let p = &self.wb.sheet().pivots[pi];
            let t = p.toggles.0.iter().filter(|t| t.rows).max_by_key(|t| t.field).or_else(|| p.toggles.0.iter().max_by_key(|t| t.field))?;
            Some((pi, t.clone()))
        })
    }

    /// The room a label leaves for the button that expands or collapses it. The items within a
    /// group leave it too, to stay further in than the group's name.
    pub fn pivot_button_room(&self, r: u32, c: u32) -> f32 {
        let sh = self.wb.sheet();
        let Some(p) = self.pivot_at(self.wb.active, r, c).map(|i| &sh.pivots[i]).filter(|p| p.buttons && !p.toggles.0.is_empty()) else { return 0.0 };
        let within = p.layout == PLayout::Compact && c == p.anchor.1 && self.wb.style(sh.style_id(r, c)).indent > 0;
        if within || self.pivot_toggle(r, c).is_some() { 13.0 } else { 0.0 }
    }

    /// Whether a click at this distance across the grid is on a cell's button.
    pub fn pivot_button_hit(&self, r: u32, c: u32, x: f32) -> bool {
        let Some((pi, _)) = self.pivot_toggle(r, c) else { return false };
        let (sh, Some((cx, _))) = (self.wb.sheet(), self.layout.col_pos(c)) else { return false };
        let z = sh.zoom;
        let from = cx + 2.0 + self.wb.style(sh.style_id(r, c)).indent as f32 * 9.0 * z;
        sh.pivots[pi].buttons && x >= from - 2.0 && x < from + 14.0 * z.max(1.0)
    }

    /// Expands or collapses the label in a cell; false if it isn't one that can be.
    pub fn pivot_toggle_at(&mut self, r: u32, c: u32) -> bool {
        let Some((_, t)) = self.pivot_toggle(r, c) else { return false };
        self.select_cell(r, c);
        self.with_pivot(|p, _| p.toggle(&t));
        true
    }

    /// One of Excel's PivotTables under the cursor that Tabula can only show.
    pub fn kept_pivot(&self) -> Option<&pivot::KeptPivot> {
        let (r, c) = self.cursor();
        self.wb.sheet().kept_pivots.iter().find(|k| k.at.contains(r, c))
    }

    pub fn active_pivot(&self) -> Option<usize> {
        let (r, c) = self.cursor();
        self.pivot_at(self.wb.active, r, c)
    }

    /// Ribbon contexts and the PivotTable Fields pane.
    pub fn render_objects_chrome(&mut self) {
        let ui = self.ui();
        let st = ui.global::<State>();
        let ap = self.active_pivot();
        st.set_chart_selected(self.sel_chart.is_some());
        st.set_pivot_active(ap.is_some());
        st.set_pivot_buttons(ap.is_some_and(|i| self.wb.sheet().pivots[i].buttons));
        self.render_table_tab();
        self.render_slicer_tab();
        let tab = st.get_ribbon_tab();
        if (tab == 6 && self.sel_chart.is_none()) || (tab == 7 && ap.is_none()) {
            st.set_ribbon_tab(1);
        }
        let show = ap.is_some() && self.pivot_fieldlist;
        st.set_pivot_pane(show);
        self.render_fmt_pane();
        self.render_quick_fmt();
        let Some(pi) = ap else { return };
        let p = self.wb.sheet().pivots[pi].clone();
        st.set_pivot_name(p.name.clone().into());
        if !show {
            return;
        }
        let headers = pivot::read_headers(&self.wb, &p.source).unwrap_or_default();
        let columns = headers.iter().enumerate().map(|(i, h)| (h, i as u32)).chain(p.hands.iter().enumerate().map(|(i, h)| (&h.name, pivot::HAND + i as u32))).chain(p.calcs.iter().enumerate().map(|(i, c)| (&c.name, pivot::CALC + i as u32)));
        let fields: Vec<PivotFieldVM> = columns.map(|(h, i)| PivotFieldVM { label: h.clone().into(), checked: p.uses(i), col: i as i32 }).collect();
        super::render::sync(&self.models.pf_fields, fields);
        let names = |v: Vec<String>| -> ModelRc<SharedString> { ModelRc::new(VecModel::from(v.into_iter().map(SharedString::from).collect::<Vec<_>>())) };
        st.set_pf_filters(names(p.area_fields(Area::Filters)));
        st.set_pf_cols(names(p.area_fields(Area::Columns)));
        st.set_pf_rows(names(p.area_fields(Area::Rows)));
        st.set_pf_values(names(p.area_fields(Area::Values)));
    }

    fn pivot_style(&mut self, base: u32, role: Role, fmt: &str, header_last: bool) -> u32 {
        let mut s = self.wb.style(base).clone();
        let line = Border { style: BorderStyle::Thin, color: PIVOT_LINE };
        match role {
            Role::Header | Role::ColItem => {
                s.bold = true;
                s.fill = Some(PIVOT_FILL);
                if header_last {
                    s.bottom = line;
                }
            }
            Role::RowItem { level, parent } => {
                s.bold = parent;
                s.indent = level.min(15);
            }
            Role::Value => {}
            Role::Subtotal | Role::SubtotalLabel => s.bold = true,
            Role::Grand | Role::GrandLabel => {
                s.bold = true;
                s.fill = Some(PIVOT_FILL);
                s.top = line;
            }
            Role::FilterName => s.bold = true,
            Role::FilterValue => {}
            Role::Placeholder => {
                s.italic = true;
                s.font_color = Some(0x595959);
            }
        }
        if !fmt.is_empty() {
            s.num_fmt = fmt.to_string();
        }
        self.wb.intern_style(s)
    }

    /// Recompute a PivotTable and write it to its sheet. Returns Ok(false) when it would
    /// overwrite other data and `force` is false (the caller asks first).
    pub fn refresh_pivot(&mut self, si: usize, pi: usize, force: bool) -> Result<bool, String> {
        pivot::follow(&mut self.wb);
        self.slicer_ui.rev += 1;
        self.wb.sheets[si].pivots[pi].settle_slices();
        let p = self.wb.sheets[si].pivots[pi].clone();
        let src = pivot::read_source(&self.wb, &p.source)?;
        let res = pivot::compute(&p, &src);
        let (ar, ac) = p.anchor;
        let h = res.height.max(1);
        let w = res.width.max(1);
        if ar + h > MAX_ROWS || ac + w > MAX_COLS {
            return Err("The PivotTable doesn't fit on the sheet at that position.".into());
        }
        let region = Range::new(ar, ac, ar + h - 1, ac + w - 1);
        for (j, q) in self.wb.sheets[si].pivots.iter().enumerate() {
            if j != pi && q.out.map(|o| o.intersect(&region).is_some()).unwrap_or(false) {
                return Err("A PivotTable report cannot overlap another PivotTable report.".into());
            }
        }
        if !force {
            let sh = &self.wb.sheets[si];
            let clash = sh.cells.range((region.r1, 0)..=(region.r2, MAX_COLS)).any(|((r, c), cell)| region.contains(*r, *c) && !p.out.map(|o| o.contains(*r, *c)).unwrap_or(false) && !cell.is_blank());
            if clash {
                return Ok(false);
            }
        }
        // clear what the previous refresh wrote
        if let Some(o) = p.out {
            let sh = &mut self.wb.sheets[si];
            let keys: Vec<(u32, u32)> = sh.cells.range((o.r1, 0)..=(o.r2, MAX_COLS)).filter(|((r, c), _)| o.contains(*r, *c)).map(|(k, _)| *k).collect();
            for k in keys {
                sh.cells.remove(&k);
            }
        }
        let header_last_row = res.table_r + res.header_rows.saturating_sub(1);
        let mut first_placeholder = true;
        for oc in &res.cells {
            let (r, c) = (ar + oc.r, ac + oc.c);
            let mut role = oc.role;
            if role == Role::Placeholder && first_placeholder {
                first_placeholder = false;
                role = Role::FilterName;
            }
            let mut sid = self.pivot_style(0, role, &oc.fmt, oc.r == header_last_row && matches!(oc.role, Role::Header | Role::ColItem));
            // numbers among the labels keep in line with the rest
            if matches!((&oc.v, oc.role), (tabula::value::Value::Number(_), Role::RowItem { .. })) && (p.layout == PLayout::Compact || p.rows.iter().any(|f| f.form == Some(PLayout::Compact))) {
                let mut s = self.wb.style(sid).clone();
                s.h_align = tabula::workbook::HAlign::Left;
                sid = self.wb.intern_style(s);
            }
            let cell = self.wb.sheets[si].cell_mut(r, c);
            cell.value = oc.v.clone();
            cell.formula = None;
            cell.ast = None;
            cell.style = sid;
        }
        // header cells that the layout left empty still get the header band
        for c in ac + res.label_cols..ac + w {
            for r in ar + res.table_r..=ar + header_last_row {
                let present = self.wb.sheets[si].cells.contains_key(&(r, c));
                if !present && res.header_rows > 0 {
                    let sid = self.pivot_style(0, Role::ColItem, "", r == ar + header_last_row);
                    self.wb.sheets[si].cell_mut(r, c).style = sid;
                }
            }
        }
        self.wb.sheets[si].pivots[pi].out = Some(region);
        self.wb.sheets[si].pivots[pi].toggles = pivot::Toggles(res.toggles.clone(), res.drops.clone());
        // autofit the report's columns (Excel's default "Autofit column widths on update")
        let empty = p.rows.is_empty() && p.cols.is_empty() && p.values.is_empty();
        let w = if empty { 0 } else { w };
        let prev = self.wb.active;
        self.wb.active = si;
        for c in ac..ac + w {
            self.autofit_col(c);
            let cw = self.wb.sheet().col_width(c);
            if cw < 48.0 {
                self.wb.sheet_mut().col_widths.insert(c, 48.0);
            }
        }
        self.wb.active = prev;
        // PivotCharts follow their PivotTable
        let name = p.name.clone();
        let sheet_name = self.wb.sheets[si].name.clone();
        let body = pivot_chart_range(&res, ar, ac, &p);
        for s in 0..self.wb.sheets.len() {
            for k in 0..self.wb.sheets[s].charts.len() {
                if self.wb.sheets[s].charts[k].pivot == name {
                    let mut ch = self.wb.sheets[s].charts[k].clone();
                    ch.source = body.map(|b| DataRef::new(&sheet_name, b));
                    Self::rebuild_series(&self.wb, &mut ch, Some(false));
                    ch.pivot_data = Some(pivot::chart_series(&p, &res));
                    self.wb.sheets[s].charts[k] = ch;
                }
            }
        }
        self.wb.recalc();
        Ok(true)
    }

    /// Refresh with Excel's prompts: errors are shown, and overwriting data asks first.
    pub(super) fn refresh_pivot_ui(&mut self, si: usize, pi: usize) {
        match self.refresh_pivot(si, pi, false) {
            Ok(true) => {}
            Ok(false) => {
                let __ui = self.ui();
                let d = __ui.global::<Dlg>();
                d.set_msg_title("Tabula".into());
                d.set_msg_text("There's already data in the cells the PivotTable needs.\nDo you want to replace it?".into());
                d.set_msg_buttons(2);
                self.confirm = Some(format!("pivot-replace:{}:{}", si, pi));
                self.set_dialog("message");
            }
            Err(e) => self.message("Tabula", &e),
        }
    }

    pub fn confirm_pivot_replace(&mut self, what: &str) {
        let mut it = what.split(':').skip(1);
        let (Some(si), Some(pi)) = (it.next().and_then(|s| s.parse::<usize>().ok()), it.next().and_then(|s| s.parse::<usize>().ok())) else { return };
        if si < self.wb.sheets.len() && pi < self.wb.sheets[si].pivots.len() {
            if let Err(e) = self.refresh_pivot(si, pi, true) {
                self.message("Tabula", &e);
            }
        }
        self.after_change();
    }

    pub(super) fn with_pivot(&mut self, f: impl FnOnce(&mut Pivot, &pivot::SourceData)) {
        let Some(pi) = self.active_pivot() else {
            self.status = "Select a cell in a PivotTable first".into();
            return;
        };
        let si = self.wb.active;
        pivot::follow(&mut self.wb);
        let p = self.wb.sheet().pivots[pi].clone();
        let src = match pivot::read_source(&self.wb, &p.source) {
            Ok(s) => s,
            Err(e) => {
                self.message("Tabula", &e);
                return;
            }
        };
        self.checkpoint();
        let mut q = p.clone();
        f(&mut q, &src);
        if let Some(why) = q.items_clash().filter(|_| p.items_clash().is_none()) {
            let mut why = why.to_string();
            why[..1].make_ascii_uppercase();
            self.undo.pop();
            self.message("Tabula", &format!("{}. Delete the calculated items first, or leave this as it is.", why));
            return;
        }
        if q.values.len() < 2 {
            q.data_rows = false;
            q.data_at = None;
        }
        // a filter by a value that's gone goes with it
        let names: Vec<String> = q.values.iter().map(|v| v.name.clone()).collect();
        for f in q.rows.iter_mut().chain(q.cols.iter_mut()).chain(q.filters.iter_mut()) {
            f.value.take_if(|v| !names.contains(&v.by));
        }
        self.wb.sheets[si].pivots[pi] = q;
        self.refresh_pivot_ui(si, pi);
        self.after_change();
    }

    pub fn pivot_check(&mut self, col: i32, checked: bool) {
        let col = col.max(0) as u32;
        self.with_pivot(|p, src| {
            if checked {
                let area = if col >= pivot::CALC || src.is_numeric(col) && !src.is_date(col) { Area::Values } else { Area::Rows };
                p.add(src, col, area, None);
            } else {
                p.remove_col(col);
            }
        });
    }

    pub fn pivot_drop(&mut self, src_area: i32, src_idx: i32, dst_area: i32, rel_y: f32) {
        if self.active_pivot().is_none() {
            return;
        }
        let from = area_of(src_area);
        // chip slots start below the 21px title and step 24px
        let mut at = (((rel_y - 24.0) / 24.0).round().max(0.0)) as usize;
        self.with_pivot(|p, src| {
            let (i, to) = (src_idx.max(0) as usize, area_of(dst_area));
            match (from, to) {
                (None, Some(t)) => put_field(p, src, i as u32, t, at),
                (None, None) => {}
                (Some(Area::Values), Some(t)) => {
                    // (a calculated field can only be a value)
                    let Some(col) = p.values.get(i).map(|v| v.col).filter(|c| *c < pivot::CALC || t == Area::Values) else { return };
                    let v = p.values.remove(i);
                    if t == Area::Values {
                        let at = if i < at { at - 1 } else { at };
                        p.values.insert(at.min(p.values.len()), v);
                    } else {
                        put_field(p, src, col, t, at);
                    }
                }
                (Some(a), Some(Area::Values)) => {
                    let Some(k) = p.field_at(a, i) else { return };
                    let col = fields_of(p, a)[k].col;
                    if col >= pivot::HAND {
                        return;
                    }
                    remove_at(p, a, i);
                    p.add(src, col, Area::Values, Some(at));
                }
                (Some(a), Some(t)) => {
                    if a == t && i < at {
                        at = at.saturating_sub(1);
                    }
                    p.move_chip(a, i, t, at);
                }
                (Some(a), None) => remove_at(p, a, i),
            }
        });
    }

    fn pivot_field_menu(&self, a: Area, i: usize) -> Vec<MenuEntryVM> {
        let Some(pi) = self.active_pivot() else { return vec![] };
        let p = &self.wb.sheet().pivots[pi];
        let len = if a == Area::Values { p.values.len() } else { p.chips(a).len() };
        let values = a != Area::Values && p.field_at(a, i).is_none();
        let ai = match a {
            Area::Filters => 0,
            Area::Columns => 1,
            Area::Rows => 2,
            Area::Values => 3,
        };
        let cmd = |op: &str| format!("pv:{}:{}:{}", op, ai, i);
        let mut v = vec![];
        if i > 0 {
            v.push(mi("Move Up", &cmd("up")));
            v.push(mi("Move to Beginning", &cmd("first")));
        }
        if i + 1 < len {
            v.push(mi("Move Down", &cmd("down")));
            v.push(mi("Move to End", &cmd("last")));
        }
        if !v.is_empty() {
            v.push(sep());
        }
        if a != Area::Filters && !values {
            v.push(mi("Move to Report Filter", &cmd("to0")));
        }
        if a != Area::Rows {
            v.push(mi("Move to Row Labels", &cmd("to2")));
        }
        if a != Area::Columns {
            v.push(mi("Move to Column Labels", &cmd("to1")));
        }
        // (groups made by hand are only labels)
        if a != Area::Values && !values && p.field_at(a, i).is_some_and(|k| p.chips(a)[i].is_some() && list_of(p, a)[k].col < pivot::HAND) {
            v.push(mi("Move to Values", &cmd("to3")));
        }
        v.push(sep());
        if values {
            v.push(mi("Remove All Values", &cmd("remove")));
            return v;
        }
        if let Some(k) = p.field_at(a, i).filter(|_| a != Area::Values) {
            v.extend(self.pivot_filter_items(a, k));
            v.push(sep());
        }
        v.push(mi("Remove Field", &cmd("remove")));
        v.push(sep());
        v.push(mi(if a == Area::Values { "Value Field Settings…" } else { "Field Settings…" }, &cmd("settings")));
        v
    }

    fn pivot_chip_command(&mut self, op: &str, a: Area, i: usize) {
        if op == "settings" {
            let field = if a == Area::Values { Some(i) } else { self.active_pivot().and_then(|pi| self.wb.sheet().pivots[pi].field_at(a, i)) };
            if let Some(i) = field {
                self.open_field_settings(a, i);
            }
            return;
        }
        self.with_pivot(|p, src| {
            let len = if a == Area::Values { p.values.len() } else { p.chips(a).len() };
            if i >= len {
                return;
            }
            let at = match op {
                "up" => i.saturating_sub(1),
                "down" => (i + 1).min(len - 1),
                "first" => 0,
                _ => len - 1,
            };
            match op {
                "up" | "down" | "first" | "last" if a == Area::Values => {
                    let v = p.values.remove(i);
                    p.values.insert(at, v);
                }
                "up" | "down" | "first" | "last" => p.move_chip(a, i, a, at),
                "remove" => remove_at(p, a, i),
                t if t.starts_with("to") => {
                    let Some(to) = t[2..].parse::<i32>().ok().and_then(area_of) else { return };
                    if a == Area::Values {
                        if p.values[i].col < pivot::CALC {
                            let col = p.values.remove(i).col;
                            p.add(src, col, to, None);
                        }
                    } else if to != Area::Values {
                        p.move_chip(a, i, to, usize::MAX);
                    } else if let Some(k) = p.field_at(a, i) {
                        let col = fields_of(p, a)[k].col;
                        if col < pivot::HAND {
                            remove_at(p, a, i);
                            p.add(src, col, to, None);
                        }
                    }
                }
                _ => {}
            }
        });
    }

    /// Field Settings for a row, column or filter field, to choose its items.
    pub(super) fn open_items(&mut self, a: Area, i: usize) {
        self.open_field_settings(a, i);
    }

    fn open_field_settings(&mut self, a: Area, i: usize) {
        let si = self.wb.active;
        let Some(pi) = self.active_pivot() else { return };
        let p = self.wb.sheet().pivots[pi].clone();
        let src = match pivot::read_source(&self.wb, &p.source) {
            Ok(s) => s,
            Err(e) => {
                self.message("Tabula", &e);
                return;
            }
        };
        let __ui = self.ui();
        let d = __ui.global::<Dlg>();
        let strs = |v: Vec<String>| -> ModelRc<SharedString> { ModelRc::new(VecModel::from(v.into_iter().map(SharedString::from).collect::<Vec<_>>())) };
        if a == Area::Values {
            let Some(v) = p.values.get(i) else { return };
            d.set_pf_title("Value Field Settings".into());
            d.set_pf_is_value(true);
            d.set_pf_source(p.field_name(&src.headers, v.col).into());
            d.set_pf_name(v.name.clone().into());
            d.set_pf_aggs(strs(Agg::ALL.iter().map(|a| a.name().to_string()).collect()));
            d.set_pf_agg(Agg::ALL.iter().position(|x| *x == v.agg).unwrap_or(0) as i32);
            d.set_pf_showas_list(strs(ShowAs::ALL.iter().map(|a| a.name().to_string()).collect()));
            d.set_pf_showas(ShowAs::ALL.iter().position(|x| *x == v.show_as).unwrap_or(0) as i32);
            let base = p.rows.iter().chain(&p.cols).position(|f| f.name == v.base).unwrap_or(0);
            self.sync_pf_base(&p, &src, base, &v.base_item);
            let mut fl: Vec<String> = VALUE_FORMATS.iter().map(|f| f.0.to_string()).collect();
            let idx = match VALUE_FORMATS.iter().position(|f| f.1 == v.num_fmt) {
                Some(k) => k,
                None => {
                    fl.push(format!("Custom ({})", v.num_fmt));
                    fl.len() - 1
                }
            };
            d.set_pf_fmt_list(strs(fl));
            d.set_pf_fmt(idx as i32);
        } else {
            let f = match a {
                Area::Filters => p.filters.get(i),
                Area::Columns => p.cols.get(i),
                _ => p.rows.get(i),
            };
            let Some(f) = f.cloned() else { return };
            d.set_pf_title("Field Settings".into());
            d.set_pf_is_value(false);
            d.set_pf_source(f.name.clone().into());
            d.set_pf_by_list(strs(p.values.iter().map(|v| v.name.clone()).collect()));
            d.set_pf_by(p.values.iter().position(|v| v.name == f.sort_by).unwrap_or(0) as i32);
            d.set_pf_sort_list(strs(ItemSort::ALL.iter().filter(|s| **s != ItemSort::Manual || !f.order.is_empty()).map(|s| s.name().to_string()).collect()));
            d.set_pf_sort(ItemSort::ALL.iter().position(|x| *x == f.sort).unwrap_or(0) as i32);
            d.set_pf_is_date(src.is_date(f.col));
            d.set_pf_group_list(strs(DateGroup::ALL.iter().map(|g| g.name().to_string()).collect()));
            d.set_pf_group(DateGroup::ALL.iter().position(|x| *x == f.group).unwrap_or(0) as i32);
            self.pivot_ui.target = Some((si, pi, a, i));
            self.pivot_ui.items = pivot::field_items(&p, &src, &f).into_iter().map(|it| { let on = !f.hidden.contains(&it); (it, on) }).collect();
            self.sync_pf_items();
        }
        self.pivot_ui.target = Some((si, pi, a, i));
        self.set_dialog("pivot-field");
    }

    /// The base field and item of "Show Values As", as far as the chosen calculation has them.
    fn sync_pf_base(&self, p: &Pivot, src: &pivot::SourceData, base: usize, item: &pivot::BaseItem) {
        let ui = self.ui();
        let d = ui.global::<Dlg>();
        let strs = |v: Vec<String>| -> ModelRc<SharedString> { ModelRc::new(VecModel::from(v.into_iter().map(SharedString::from).collect::<Vec<_>>())) };
        let how = ShowAs::ALL[d.get_pf_showas().clamp(0, ShowAs::ALL.len() as i32 - 1) as usize];
        let fields: Vec<&pivot::PField> = p.rows.iter().chain(&p.cols).collect();
        d.set_pf_base_list(strs(fields.iter().map(|f| f.name.clone()).collect()));
        d.set_pf_base(if fields.is_empty() { -1 } else { base as i32 });
        let items = fields.get(base).map(|f| pivot::field_items(p, src, f)).unwrap_or_default();
        let at = match item {
            pivot::BaseItem::Previous => 0,
            pivot::BaseItem::Next => 1,
            pivot::BaseItem::Item(i) => items.iter().position(|x| x == i).map_or(0, |i| i + 2),
        };
        d.set_pf_base_items(strs(["(previous)".to_string(), "(next)".into()].into_iter().chain(items).collect()));
        d.set_pf_base_item(at as i32);
        d.set_pf_by_field(how.by_field());
        d.set_pf_by_item(how.by_item());
    }

    /// What the dialog says to compare with.
    fn pf_base_item(&self) -> pivot::BaseItem {
        let ui = self.ui();
        let d = ui.global::<Dlg>();
        match d.get_pf_base_item() {
            i if i < 1 => pivot::BaseItem::Previous,
            1 => pivot::BaseItem::Next,
            i => pivot::BaseItem::Item(slint::Model::row_data(&d.get_pf_base_items(), i as usize).map(|s| s.to_string()).unwrap_or_default()),
        }
    }

    fn pf_base_changed(&mut self) {
        let Some((si, pi, Area::Values, _)) = self.pivot_ui.target else { return };
        let Some(p) = self.wb.sheets.get(si).and_then(|s| s.pivots.get(pi)) else { return };
        let Ok(src) = pivot::read_source(&self.wb, &p.source) else { return };
        let base = self.ui().global::<Dlg>().get_pf_base().max(0) as usize;
        self.sync_pf_base(p, &src, base, &self.pf_base_item());
    }

    fn sync_pf_items(&self) {
        let __ui = self.ui();
        let d = __ui.global::<Dlg>();
        let field = self.pivot_ui.target.and_then(|(si, pi, a, i)| list_of(self.wb.sheets.get(si)?.pivots.get(pi)?, a).get(i));
        let v: Vec<CheckItemVM> = self.pivot_ui.items.iter().map(|(l, on)| CheckItemVM { label: field.map_or(l.as_str(), |f| f.caption(l)).into(), key: "".into(), checked: *on }).collect();
        d.set_pf_items(ModelRc::new(VecModel::from(v)));
    }

    pub fn pf_toggle(&mut self, i: i32) {
        if let Some(it) = self.pivot_ui.items.get_mut(i.max(0) as usize) {
            it.1 = !it.1;
        }
        self.sync_pf_items();
    }

    fn pf_ok(&mut self) -> bool {
        let Some((si, pi, a, i)) = self.pivot_ui.target else { return true };
        if si >= self.wb.sheets.len() || pi >= self.wb.sheets[si].pivots.len() {
            return true;
        }
        let __ui = self.ui();
        let d = __ui.global::<Dlg>();
        let mut p = self.wb.sheets[si].pivots[pi].clone();
        if a == Area::Values {
            let Some(v) = p.values.get(i).cloned() else { return true };
            let agg = Agg::ALL[d.get_pf_agg().clamp(0, Agg::ALL.len() as i32 - 1) as usize];
            let field = p.field_name(&pivot::read_headers(&self.wb, &p.source).unwrap_or_default(), v.col);
            let mut name = d.get_pf_name().trim().to_string();
            // a default name follows the summary function, as in Excel
            if name.is_empty() || (name == v.name && v.name == format!("{} of {}", v.agg.name(), field)) {
                name = format!("{} of {}", agg.name(), field);
            }
            if p.values.iter().enumerate().any(|(k, o)| k != i && o.name == name) || p.area_fields(Area::Rows).contains(&name) || p.area_fields(Area::Columns).contains(&name) {
                self.message("Tabula", "A PivotTable field with that name already exists. Choose a different name.");
                return false;
            }
            let fi = d.get_pf_fmt().max(0) as usize;
            let num_fmt = VALUE_FORMATS.get(fi).map(|f| f.1.to_string()).unwrap_or(v.num_fmt.clone());
            let show_as = ShowAs::ALL[d.get_pf_showas().clamp(0, ShowAs::ALL.len() as i32 - 1) as usize];
            let base = if show_as.by_field() { p.rows.iter().chain(&p.cols).nth(d.get_pf_base().max(0) as usize).map(|f| f.name.clone()).unwrap_or_default() } else { String::new() };
            let base_item = if show_as.by_item() { self.pf_base_item() } else { Default::default() };
            if show_as.by_field() && base.is_empty() {
                self.message("Tabula", "That calculation goes by a field in the rows or columns, and there are none yet.");
                return false;
            }
            // filters by this value follow its name
            for f in p.rows.iter_mut().chain(p.cols.iter_mut()) {
                if let Some(x) = f.value.as_mut().filter(|x| x.by == v.name) {
                    x.by = name.clone();
                }
            }
            p.values[i] = pivot::PValue { col: v.col, name, agg, show_as, num_fmt, base, base_item };
        } else {
            if !self.pivot_ui.items.iter().any(|x| x.1) {
                self.message("Tabula", "You must select at least one item.");
                return false;
            }
            let hidden: std::collections::HashSet<String> = self.pivot_ui.items.iter().filter(|x| !x.1).map(|x| x.0.clone()).collect();
            let sort = ItemSort::ALL[d.get_pf_sort().clamp(0, ItemSort::ALL.len() as i32 - 1) as usize];
            let group = DateGroup::ALL[d.get_pf_group().clamp(0, DateGroup::ALL.len() as i32 - 1) as usize];
            let list = match a {
                Area::Filters => &mut p.filters,
                Area::Columns => &mut p.cols,
                _ => &mut p.rows,
            };
            if let Some(f) = list.get_mut(i) {
                // changing the grouping changes the items, so any filter starts afresh
                let mut sort = sort;
                f.sort_by = p.values.get(d.get_pf_by().max(0) as usize).filter(|_| d.get_pf_by() > 0).map(|v| v.name.clone()).unwrap_or_default();
                if f.group != group {
                    f.forget_items();
                    f.bands = (group == DateGroup::Runs).then_some(pivot::Bands { start: None, end: None, by: 7.0 });
                    if sort == ItemSort::Manual {
                        sort = ItemSort::Asc;
                    }
                } else {
                    if f.hidden != hidden && !hidden.is_empty() {
                        f.label = None;
                        f.value = None;
                    }
                    f.hidden = hidden;
                }
                f.sort = sort;
                f.group = group;
            }
        }
        if let Some(why) = p.items_clash().filter(|_| self.wb.sheets[si].pivots[pi].items_clash().is_none()) {
            self.message("Tabula", &format!("That can't be done, because {}.", why));
            return false;
        }
        self.checkpoint();
        self.wb.sheets[si].pivots[pi] = p;
        self.refresh_pivot_ui(si, pi);
        true
    }

    fn new_pivot_name(&self) -> String {
        let mut n = 1;
        loop {
            let name = format!("PivotTable{}", n);
            if !self.wb.sheets.iter().any(|s| s.pivots.iter().any(|p| p.name.eq_ignore_ascii_case(&name))) {
                return name;
            }
            n += 1;
        }
    }

    pub(crate) fn parse_ref(&self, text: &str) -> Option<DataRef> {
        let t = text.trim().trim_start_matches('=');
        if t.contains('!') {
            let r = DataRef::parse(t).or_else(|| self.named_ref(t))?;
            self.wb.sheet_index(&r.sheet).map(|i| DataRef::new(&self.wb.sheets[i].name, r.range))
        } else {
            parse_range(&t.replace('$', "")).map(|r| DataRef::new(&self.wb.sheet().name, r)).or_else(|| self.named_ref(t))
        }
    }

    /// What a PivotTable's source is known by, if it's a table or was given by name, so that
    /// it grows with it.
    fn source_name(&self, r: &DataRef, typed: &str) -> String {
        let typed = typed.trim().trim_start_matches('=');
        if !typed.contains(['!', ':']) && pivot::named_cells(&self.wb, self.wb.active, typed).as_ref() == Some(r) {
            return typed.to_string();
        }
        self.wb.sheet_index(&r.sheet).and_then(|i| self.wb.sheets[i].tables.iter().find(|t| t.header && t.without_totals() == r.range)).map(|t| t.name.clone()).unwrap_or_default()
    }

    /// The cells a name or table stands for.
    fn named_ref(&self, t: &str) -> Option<DataRef> {
        tabula::names::area(&self.wb, self.wb.active, t).map(|(s, r)| DataRef::new(&self.wb.sheets[s].name, r))
    }

    fn start_pivot_dialog(&mut self) {
        let sh = self.wb.sheet();
        let sel = self.sel();
        let (r, c) = sh.cursor;
        let rg = if sel.rows() * sel.cols() > 1 && !sel.is_full_cols() && !sel.is_full_rows() { sel } else { sh.table_at(r, c).map(|t| t.without_totals()).unwrap_or_else(|| sh.current_region(r, c)) };
        let __ui = self.ui();
        let d = __ui.global::<Dlg>();
        let txt = if sh.is_blank_at(r, c) && rg == Range::cell(r, c) { String::new() } else { DataRef::new(&sh.name, rg).to_formula() };
        d.set_pc_range(txt.into());
        d.set_pc_new(true);
        d.set_pc_dest("".into());
        self.set_dialog("pivot-create");
    }

    fn create_pivot(&mut self) -> bool {
        let __ui = self.ui();
        let d = __ui.global::<Dlg>();
        let Some(src) = self.parse_ref(&d.get_pc_range()) else {
            self.message("Tabula", "The reference isn't valid. Enter a range such as 'Sheet1'!$A$1:$F$200.");
            return false;
        };
        if let Err(e) = pivot::read_source(&self.wb, &src) {
            self.message("Tabula", &e);
            return false;
        }
        let new_sheet = d.get_pc_new();
        let (dest_si, anchor) = if new_sheet {
            (None, (2u32, 0u32))
        } else {
            let Some(dr) = self.parse_ref(&d.get_pc_dest()) else {
                self.message("Tabula", "The destination reference isn't valid. Enter a cell such as Sheet2!$A$3.");
                return false;
            };
            let si = self.wb.sheet_index(&dr.sheet).unwrap_or(self.wb.active);
            (Some(si), (dr.range.r1, dr.range.c1))
        };
        self.checkpoint();
        let si = match dest_si {
            Some(i) => i,
            None => {
                let name = self.wb.unique_sheet_name("Sheet1");
                let at = self.wb.active;
                self.wb.sheets.insert(at, Sheet::new(&name));
                at
            }
        };
        let mut p = Pivot::new(&self.new_pivot_name(), src, anchor);
        p.named = self.source_name(&p.source, &d.get_pc_range());
        self.wb.sheets[si].pivots.push(p);
        let pi = self.wb.sheets[si].pivots.len() - 1;
        self.wb.active = si;
        self.sel_chart = None;
        self.chart_cache.clear();
        self.select_cell(anchor.0, anchor.1);
        self.pivot_fieldlist = true;
        self.ui().global::<State>().set_ribbon_tab(7);
        self.refresh_pivot_ui(si, pi);
        self.after_change();
        true
    }

    /// Show Details: the source records behind a value cell, on a new sheet.
    fn pivot_details(&mut self) {
        let si = self.wb.active;
        let Some(pi) = self.active_pivot() else {
            self.status = "Select a value in a PivotTable first".into();
            return;
        };
        let (r, c) = self.cursor();
        let p = self.wb.sheet().pivots[pi].clone();
        let src = match pivot::read_source(&self.wb, &p.source) {
            Ok(s) => s,
            Err(e) => {
                self.message("Tabula", &e);
                return;
            }
        };
        let res = pivot::compute(&p, &src);
        let Some((rp, cp)) = res.keys.get(&(r.wrapping_sub(p.anchor.0), c.wrapping_sub(p.anchor.1))).cloned() else {
            self.message("Tabula", "Select a value cell in the PivotTable (not a label) to show its details.");
            return;
        };
        let rows = pivot::detail_rows(&p, &src, &rp, &cp);
        if rows.is_empty() {
            self.status = "There are no records behind that cell".into();
            return;
        }
        let Some(ssi) = self.wb.sheet_index(&p.source.sheet) else { return };
        self.checkpoint();
        let name = self.wb.unique_sheet_name("Sheet1");
        let mut sh = Sheet::new(&name);
        let sr = p.source.range;
        let mut bold = self.wb.style(0).clone();
        bold.bold = true;
        bold.fill = Some(PIVOT_FILL);
        bold.bottom = Border { style: BorderStyle::Thin, color: PIVOT_LINE };
        let hs = self.wb.intern_style(bold);
        for (k, h) in src.headers.iter().enumerate() {
            let cell = sh.cell_mut(0, k as u32);
            cell.value = Value::Text(h.clone());
            cell.style = hs;
        }
        for (n, ri) in rows.iter().enumerate() {
            let sr_row = src.rows[*ri];
            for (k, cc) in (sr.c1..=sr.c2).enumerate() {
                let v = self.wb.sheets[ssi].value(sr_row, cc);
                let style = self.wb.sheets[ssi].style_id(sr_row, cc);
                if v.is_empty() && style == 0 {
                    continue;
                }
                let cell = sh.cell_mut(n as u32 + 1, k as u32);
                cell.value = v;
                cell.style = style;
            }
        }
        sh.autofilter = Some(AutoFilter { range: Range::new(0, 0, rows.len() as u32, sr.cols() - 1), filters: Default::default() });
        self.wb.sheets.insert(si, sh);
        self.wb.active = si;
        for k in 0..sr.cols() {
            self.autofit_col(k);
            let w = self.wb.sheet().col_width(k) + 18.0;
            self.wb.sheet_mut().col_widths.insert(k, w);
        }
        self.select_cell(0, 0);
        self.chart_cache.clear();
        self.after_change();
    }

    /// Typing into a PivotTable is blocked, as in Excel.
    pub fn pivot_blocks_edit(&mut self) -> bool {
        if self.active_pivot().is_some() {
            self.message("Tabula", "You can't change this part of a PivotTable. To change the report, use the PivotTable Fields pane.");
            return true;
        }
        false
    }

    /// Clearing cells: a whole PivotTable can be deleted, part of one can't be changed.
    pub fn pivot_blocks_clear(&mut self) -> bool {
        let si = self.wb.active;
        let sel = self.sel();
        let hits: Vec<usize> = self.wb.sheet().pivots.iter().enumerate().filter(|(_, p)| p.out.unwrap_or(Range::cell(p.anchor.0, p.anchor.1)).intersect(&sel).is_some()).map(|(i, _)| i).collect();
        if hits.is_empty() {
            return false;
        }
        let whole = hits.iter().all(|i| {
            let p = &self.wb.sheet().pivots[*i];
            let o = p.out.unwrap_or(Range::cell(p.anchor.0, p.anchor.1));
            sel.intersect(&o) == Some(o)
        });
        if !whole {
            self.message("Tabula", "We can't make this change to the selected cells because it will affect a PivotTable. To delete a PivotTable, select the whole PivotTable and press Delete.");
            return true;
        }
        self.checkpoint();
        for i in hits.into_iter().rev() {
            self.delete_pivot(si, i);
        }
        ops::clear_contents(&mut self.wb, si, sel);
        self.after_change();
        true
    }

    fn delete_pivot(&mut self, si: usize, pi: usize) {
        let p = self.wb.sheets[si].pivots.remove(pi);
        if let Some(o) = p.out {
            let sh = &mut self.wb.sheets[si];
            let keys: Vec<(u32, u32)> = sh.cells.range((o.r1, 0)..=(o.r2, MAX_COLS)).filter(|((r, c), _)| o.contains(*r, *c)).map(|(k, _)| *k).collect();
            for k in keys {
                sh.cells.remove(&k);
            }
        }
        for s in self.wb.sheets.iter_mut() {
            for ch in s.charts.iter_mut() {
                if ch.pivot == p.name {
                    ch.pivot.clear();
                }
            }
        }
    }

    fn insert_pivot_chart(&mut self) {
        let si = self.wb.active;
        let Some(pi) = self.active_pivot() else { return };
        let p = self.wb.sheet().pivots[pi].clone();
        let Ok(src) = pivot::read_source(&self.wb, &p.source) else { return };
        let res = pivot::compute(&p, &src);
        let Some(body) = pivot_chart_range(&res, p.anchor.0, p.anchor.1, &p) else {
            self.message("Tabula", "Add fields to the PivotTable's Rows and Values first.");
            return;
        };
        self.checkpoint();
        let name = self.wb.sheets[si].name.clone();
        let mut ch = Chart { kind: ChartKind::Column, style: self.new_chart_style(), pivot: p.name.clone(), pivot_data: Some(pivot::chart_series(&p, &res)), source: Some(DataRef::new(&name, body)), ..Default::default() };
        Self::rebuild_series(&self.wb, &mut ch, Some(false));
        Self::default_titles(&self.wb, &mut ch);
        if ch.title == "Chart Title" {
            ch.title = "Total".into();
        }
        let out = p.out.unwrap_or(body);
        ch.row = out.r1;
        ch.col = out.c2 + 2;
        self.wb.sheets[si].charts.push(ch);
        self.sel_chart = Some(self.wb.sheets[si].charts.len() - 1);
        self.sel_chart_sheet = si;
        self.ui().global::<State>().set_ribbon_tab(6);
        self.after_change();
    }

    // -----------------------------------------------------------------------
    // Menus and commands
    // -----------------------------------------------------------------------

    pub fn object_menu(&self, kind: &str) -> Vec<MenuEntryVM> {
        if let Some(v) = self.print_menu(kind) {
            return v;
        }
        if let Some(v) = self.pivot_drop_menu(kind) {
            return v;
        }
        if let Some(v) = self.validation_menu(kind) {
            return v;
        }
        if let Some(v) = self.qat_menu(kind) {
            return v;
        }
        if let Some(v) = self.breaks_menu(kind) {
            return v;
        }
        match kind {
            "calc-options" => {
                return vec![
                    chk("Automatic", "calc-auto", !self.wb.manual_calc),
                    chk("Manual", "calc-manual", self.wb.manual_calc),
                    sep(),
                    chk("Enable Iterative Calculation", "calc-iterate", self.wb.iterate),
                    mk("Calculate Every Formula", "calculate-full", "Ctrl+Alt+F9"),
                ]
            }
            "notes-delete" => return vec![mi("Delete Notes in Selection", "note-delete"), mi("Delete All Notes on This Sheet", "notes-delete-sheet"), mi("Delete All Notes in Workbook", "notes-delete-all")],
            "notes-show" => return vec![mi("Show/Hide Note", "note-toggle"), chk("Show All Notes", "notes-show-all", self.show_all_notes)],
            _ => {}
        }
        let ch = self.sel_chart.and_then(|i| self.wb.sheet().charts.get(i));
        match kind {
            "chart-insert:column" => vec![mi("Clustered Column", "chart-insert:column:0"), mi("Stacked Column", "chart-insert:column:1"), mi("100% Stacked Column", "chart-insert:column:2")],
            "chart-insert:bar" => vec![mi("Clustered Bar", "chart-insert:bar:0"), mi("Stacked Bar", "chart-insert:bar:1"), mi("100% Stacked Bar", "chart-insert:bar:2")],
            "chart-insert:line" => vec![mi("Line with Markers", "chart-insert:line:0"), mi("Line", "chart-insert:line:3"), mi("Stacked Line", "chart-insert:line:1"), mi("100% Stacked Line", "chart-insert:line:2")],
            "chart-insert:pie" => vec![mi("Pie", "chart-insert:pie:0"), mi("Doughnut", "chart-insert:pie:1")],
            "chart-insert:area" => vec![mi("Area", "chart-insert:area:0"), mi("Stacked Area", "chart-insert:area:1"), mi("100% Stacked Area", "chart-insert:area:2")],
            "chart-type" => {
                let Some(ch) = ch else { return vec![] };
                let is = |k: ChartKind, g: Grouping| ch.kind == k && (ch.grouping == g || !k.supports_grouping());
                vec![
                    chk("Clustered Column", "chart-type:column:0", is(ChartKind::Column, Grouping::Clustered)),
                    chk("Stacked Column", "chart-type:column:1", is(ChartKind::Column, Grouping::Stacked)),
                    chk("100% Stacked Column", "chart-type:column:2", is(ChartKind::Column, Grouping::Percent)),
                    sep(),
                    chk("Clustered Bar", "chart-type:bar:0", is(ChartKind::Bar, Grouping::Clustered)),
                    chk("Stacked Bar", "chart-type:bar:1", is(ChartKind::Bar, Grouping::Stacked)),
                    chk("100% Stacked Bar", "chart-type:bar:2", is(ChartKind::Bar, Grouping::Percent)),
                    sep(),
                    chk("Line with Markers", "chart-type:line:0", is(ChartKind::Line, Grouping::Clustered) && ch.markers),
                    chk("Line", "chart-type:line:3", is(ChartKind::Line, Grouping::Clustered) && !ch.markers),
                    chk("Stacked Line", "chart-type:line:1", is(ChartKind::Line, Grouping::Stacked)),
                    sep(),
                    chk("Pie", "chart-type:pie:0", ch.kind == ChartKind::Pie),
                    chk("Doughnut", "chart-type:pie:1", ch.kind == ChartKind::Doughnut),
                    sep(),
                    chk("Area", "chart-type:area:0", is(ChartKind::Area, Grouping::Clustered)),
                    chk("Stacked Area", "chart-type:area:1", is(ChartKind::Area, Grouping::Stacked)),
                    sep(),
                    chk("Scatter", "chart-type:scatter:0", ch.kind == ChartKind::Scatter),
                ]
            }
            "chart-elements" => {
                let Some(ch) = ch else { return vec![] };
                vec![
                    chk("Chart Title", "chart-title-toggle", ch.show_title),
                    mi("Edit Chart Title…", "chart-title-edit"),
                    sep(),
                    chk("Axis Title: Horizontal…", "chart-xtitle", !ch.x_title.is_empty()),
                    chk("Axis Title: Vertical…", "chart-ytitle", !ch.y_title.is_empty()),
                    sep(),
                    chk("Data Labels", "chart-labels", ch.data_labels),
                    chk("Gridlines", "chart-gridlines", ch.gridlines),
                    sep(),
                    chk("Legend: None", "chart-legend:none", ch.legend == LegendPos::None),
                    chk("Legend: Right", "chart-legend:right", ch.legend == LegendPos::Right),
                    chk("Legend: Top", "chart-legend:top", ch.legend == LegendPos::Top),
                    chk("Legend: Left", "chart-legend:left", ch.legend == LegendPos::Left),
                    chk("Legend: Bottom", "chart-legend:bottom", ch.legend == LegendPos::Bottom),
                ]
            }
            "chart-colours" => {
                let Some(ch) = ch else { return vec![] };
                [4usize, 0, 1, 2, 3].iter().map(|i| (*i, chart::PALETTE_NAMES[*i])).map(|(i, n)| chk(n, &format!("chart-colours:{}", i), ch.style as usize == i)).collect()
            }
            "chart-el-list" => self.chart_el_menu(),
            "chart" => [self.chart_context_extra(), vec![
                sep(),
                mk("Cut", "chart-cut", "Ctrl+X"),
                mk("Copy", "chart-copy", "Ctrl+C"),
                mk("Delete", "chart-delete", "Delete"),
                sep(),
                mi("Select Data…", "chart-select-data"),
                mi("Chart Filters…", "chart-filter"),
                mi("Switch Row/Column", "chart-switch"),
                mi("Edit Chart Title…", "chart-title-edit"),
                sep(),
                chk("Data Labels", "chart-labels", ch.map(|c| c.data_labels).unwrap_or(false)),
                chk("Gridlines", "chart-gridlines", ch.map(|c| c.gridlines).unwrap_or(false)),
            ]]
            .concat(),
            "pivot-refresh" => vec![mk("Refresh", "pivot-refresh", "Alt+F5"), mk("Refresh All", "pivot-refresh-all", "Ctrl+Alt+F5")],
            "pivot-subtotals" | "pivot-totals" | "pivot-layout" | "pivot-clear" => {
                let Some(pi) = self.active_pivot() else { return vec![] };
                let p = &self.wb.sheet().pivots[pi];
                match kind {
                    "pivot-subtotals" => vec![chk("Do Not Show Subtotals", "pv-sub:0", !p.subtotals), chk("Show All Subtotals at Bottom of Group", "pv-sub:2", p.subtotals && p.below), chk("Show All Subtotals at Top of Group", "pv-sub:1", p.subtotals && !p.below)],
                    "pivot-totals" => vec![
                        chk("Off for Rows and Columns", "pv-gt:0", !p.grand_rows && !p.grand_cols),
                        chk("On for Rows and Columns", "pv-gt:3", p.grand_rows && p.grand_cols),
                        chk("On for Rows Only", "pv-gt:1", p.grand_cols && !p.grand_rows),
                        chk("On for Columns Only", "pv-gt:2", p.grand_rows && !p.grand_cols),
                    ],
                    "pivot-layout" => vec![chk("Show in Compact Form", "pv-lay:0", p.layout == PLayout::Compact), chk("Show in Outline Form", "pv-lay:2", p.layout == PLayout::Outline), chk("Show in Tabular Form", "pv-lay:1", p.layout == PLayout::Tabular), sep(), mi("Insert Blank Line after Each Item", "pv-gap:1"), mi("Remove Blank Lines after Items", "pv-gap:0"), sep(), chk("Filters Down, Then Over", "pv-pages:0", !p.page_over), chk("Filters Over, Then Down", "pv-pages:1", p.page_over), mi("Arrange Filters…", "pivot-page-wrap")],
                    _ => vec![mi("Clear All Fields", "pv-clear"), mi("Delete PivotTable", "pv-delete")],
                }
            }
            "pivot-calcs" => vec![mi("Calculated Field…", "pivot-calc"), off(mi("Calculated Item…", "pivot-calc-item"), self.pivot_item_field().is_none())],
            "pivot-context" => {
                let mut v = vec![mk("Refresh", "pivot-refresh", "Alt+F5"), mi("Show Details", "pivot-details"), sep()];
                if let Some((_, t)) = self.pivot_toggle_here() {
                    v.push(if t.collapsed { mi("Expand", "pv-toggle") } else { mi("Collapse", "pv-toggle") });
                    v.push(mi("Expand Entire Field", "pivot-expand"));
                    v.push(mi("Collapse Entire Field", "pivot-collapse"));
                    v.push(sep());
                }
                if let Some(pi) = self.active_pivot() {
                    let p = &self.wb.sheet().pivots[pi];
                    let (r, c) = self.cursor();
                    // which value field is under the cursor (for Value Field Settings)
                    if let Ok(src) = pivot::read_source(&self.wb, &p.source) {
                        let res = pivot::compute(p, &src);
                        let rel = (r.wrapping_sub(p.anchor.0), c.wrapping_sub(p.anchor.1));
                        if let Some(vi) = res.shows.get(&rel) {
                            v.push(mi("Value Field Settings…", &format!("pv:settings:3:{}", vi)));
                        }
                    }
                }
                let (r, c) = self.cursor();
                if let Some((a, i)) = self.pivot_label_field(r, c) {
                    v.extend(self.pivot_filter_items(a, i));
                    v.push(sep());
                    v.push(mk("Group…", "group", "Alt+Shift+→"));
                    v.push(mk("Ungroup", "ungroup", "Alt+Shift+←"));
                    if self.pivot_group_here().is_some() {
                        v.push(mi("Rename Group…", "pivot-group-rename"));
                    } else {
                        v.push(mi("Rename Item…", "pivot-item-rename"));
                    }
                    if self.pivot_item_field().is_some() {
                        v.push(mi("Calculated Item…", "pivot-calc-item"));
                    }
                    v.push(mi("Subtotals and Layout…", &format!("pvf:layout:{}:{}", if a == Area::Columns { 1 } else { 2 }, i)));
                    v.push(sep());
                }
                v.push(mi(if self.pivot_fieldlist { "Hide Field List" } else { "Show Field List" }, "pivot-field-list"));
                v.push(sep());
                v
            }
            k if k.starts_with("pivot-chip:") => {
                let mut it = k[11..].split(':');
                let (Some(a), Some(i)) = (it.next().and_then(|s| s.parse::<i32>().ok()).and_then(area_of), it.next().and_then(|s| s.parse::<usize>().ok())) else { return vec![] };
                self.pivot_field_menu(a, i)
            }
            k if k.starts_with("pivot-field:") => {
                let c = &k[12..];
                vec![mi("Add to Report Filter", &format!("pv-add:0:{}", c)), mi("Add to Row Labels", &format!("pv-add:2:{}", c)), mi("Add to Column Labels", &format!("pv-add:1:{}", c)), mi("Add to Values", &format!("pv-add:3:{}", c))]
            }
            _ => vec![],
        }
    }

    /// Commands for charts and PivotTables. Returns false if `cmd` isn't one of them.
    pub fn object_command(&mut self, cmd: &str) -> bool {
        if self.datatools_command(cmd) || self.menu_tools_command(cmd) || self.chart_fmt_command(cmd) || self.notes_command(cmd) || self.print_command(cmd) || self.links_command(cmd) || self.validation_command(cmd) || self.settings_command(cmd) || self.qat_command(cmd) || self.select_data_command(cmd) || self.quick_fmt_command(cmd) || self.breaks_command(cmd) {
            return true;
        }
        match cmd {
            c if c.starts_with("chart-insert:") || c.starts_with("chart-type:") => {
                let parts: Vec<&str> = c.split(':').collect();
                let kind = parts.get(1).copied().unwrap_or("column");
                let v: u32 = parts.get(2).and_then(|s| s.parse().ok()).unwrap_or(0);
                if c.starts_with("chart-insert:") {
                    self.insert_chart(kind, v, false);
                } else {
                    let (k, g, markers) = Self::kind_variant(kind, v);
                    let wb = self.wb.clone();
                    self.edit_chart(|ch| {
                        let was_scatter = ch.kind == ChartKind::Scatter;
                        ch.kind = k;
                        ch.grouping = g;
                        ch.markers = markers;
                        if was_scatter != (k == ChartKind::Scatter) {
                            Self::rebuild_series(&wb, ch, Some(ch.by_rows));
                        }
                        if k.is_round() && ch.legend == LegendPos::None {
                            ch.legend = LegendPos::Bottom;
                        }
                    });
                }
            }
            "chart-quick" => self.insert_chart("column", 0, false),
            "chart-sheet" => self.insert_chart("column", 0, true),
            "chart-delete" => self.delete_chart(),
            "chart-copy" | "chart-cut" => {
                if let Some(i) = self.sel_chart {
                    self.chart_clip = self.wb.sheet().charts.get(i).cloned();
                    self.clip = None;
                    if cmd == "chart-cut" {
                        self.delete_chart();
                    }
                }
            }
            "chart-switch" => {
                let wb = self.wb.clone();
                if self.sel_chart.and_then(|i| self.wb.sheet().charts.get(i)).map(|c| c.source.is_none()).unwrap_or(false) {
                    self.message("Tabula", "Switch Row/Column needs the chart's data to be one block of cells. Use Select Data to choose it.");
                    return true;
                }
                self.edit_chart(|ch| {
                    let rows = !ch.by_rows;
                    Self::rebuild_series(&wb, ch, Some(rows));
                    let d = chart::resolve(&wb, ch);
                    if ch.title == "Chart Title" || d.len() == 1 {
                        ch.title = if d.len() == 1 { d[0].name.clone() } else { "Chart Title".into() };
                    }
                    if d.len() > 1 && ch.legend == LegendPos::None {
                        ch.legend = LegendPos::Bottom;
                    }
                });
            }
            "chart-select-data" => self.open_select_data(),
            "chart-title-edit" => {
                let Some(ch) = self.sel_chart.and_then(|i| self.wb.sheet().charts.get(i)).cloned() else { return true };
                self.prompt("chart-title", "Chart Title", "Title:", &ch.title);
            }
            "chart-xtitle" | "chart-ytitle" => {
                let Some(ch) = self.sel_chart.and_then(|i| self.wb.sheet().charts.get(i)).cloned() else { return true };
                let x = cmd == "chart-xtitle";
                self.prompt(cmd, if x { "Horizontal Axis Title" } else { "Vertical Axis Title" }, "Title (blank to remove):", if x { &ch.x_title } else { &ch.y_title });
            }
            "chart-title-toggle" => self.edit_chart(|ch| {
                ch.show_title = !ch.show_title;
                if ch.show_title && ch.title.is_empty() {
                    ch.title = "Chart Title".into();
                }
            }),
            "chart-labels" => self.edit_chart(|ch| ch.data_labels = !ch.data_labels),
            "chart-gridlines" => self.edit_chart(|ch| ch.gridlines = !ch.gridlines),
            c if c.starts_with("chart-legend:") => {
                let pos = match &c[13..] {
                    "none" => LegendPos::None,
                    "top" => LegendPos::Top,
                    "left" => LegendPos::Left,
                    "bottom" => LegendPos::Bottom,
                    _ => LegendPos::Right,
                };
                self.edit_chart(|ch| ch.legend = pos);
            }
            c if c.starts_with("chart-colours:") => {
                let n: u8 = c[14..].parse().unwrap_or(0);
                self.edit_chart(|ch| ch.style = n);
            }
            "pivot-insert" => self.start_pivot_dialog(),
            "pc-ok" => {
                if self.create_pivot() {
                    let __ui = self.ui();
                    let st = __ui.global::<State>();
                    if st.get_dialog() == "pivot-create" {
                        st.set_dialog("".into());
                    }
                }
            }
            "pf-ok" => {
                self.set_dialog("");
                self.pf_ok();
                self.after_change();
            }
            "pf-showas" | "pf-base" => self.pf_base_changed(),
            "pf-layout" => {
                self.set_dialog("");
                if self.pf_ok() {
                    if let Some((_, _, a, i)) = self.pivot_ui.target {
                        self.open_pivot_layout(a, i);
                    }
                }
            }
            "pvl-ok" => self.pivot_layout_ok(),
            "pivot-item-rename" => self.pivot_item_rename(),
            "pivot-calc-item" => self.open_calc_item(),
            "pvb-auto" => self.pivot_ranges_auto(),
            "pvb-ok" => self.pivot_ranges_ok(),
            "pivot-group-rename" => self.pivot_group_rename(),
            "pf-all" | "pf-none" => {
                let on = cmd == "pf-all";
                for it in self.pivot_ui.items.iter_mut() {
                    it.1 = on;
                }
                self.sync_pf_items();
            }
            "pivot-refresh" => {
                if let Some(pi) = self.active_pivot() {
                    let si = self.wb.active;
                    self.checkpoint();
                    self.refresh_pivot_ui(si, pi);
                    self.after_change();
                } else if let Some(k) = self.kept_pivot() {
                    let text = format!("Tabula can't refresh '{}', because {}. It shows as Excel last saved it, and goes back into the file untouched.", k.name, k.why);
                    self.message("Tabula", &text);
                } else {
                    self.status = "Select a cell in a PivotTable first".into();
                }
            }
            "pivot-refresh-all" => {
                self.checkpoint();
                let mut n = 0;
                for si in 0..self.wb.sheets.len() {
                    for pi in 0..self.wb.sheets[si].pivots.len() {
                        if let Err(e) = self.refresh_pivot(si, pi, true) {
                            self.message("Tabula", &e);
                        }
                        n += 1;
                    }
                }
                self.status = format!("Refreshed {} PivotTable{}", n, if n == 1 { "" } else { "s" });
                self.after_change();
            }
            "pivot-source" => {
                let Some(pi) = self.active_pivot() else { return true };
                let p = &self.wb.sheet().pivots[pi];
                let s = if p.named.is_empty() { p.source.to_formula() } else { p.named.clone() };
                self.prompt("pivot-source", "Change PivotTable Data Source", "Table/Range:", &s);
            }
            "pivot-rename" => {
                let Some(pi) = self.active_pivot() else { return true };
                let s = self.wb.sheet().pivots[pi].name.clone();
                self.prompt("pivot-name", "PivotTable Name", "Name:", &s);
            }
            "pivot-field-list" => {
                self.pivot_fieldlist = !self.pivot_fieldlist;
            }
            "pivot-details" => self.pivot_details(),
            "pivot-buttons" => {
                let Some(pi) = self.active_pivot() else { return true };
                self.checkpoint();
                let p = &mut self.wb.sheet_mut().pivots[pi];
                p.buttons = !p.buttons;
                self.after_change();
            }
            "pv-toggle" => {
                let (r, c) = self.cursor();
                self.pivot_toggle_at(r, c);
            }
            "pivot-expand" | "pivot-collapse" => {
                let Some((_, t)) = self.pivot_field_here() else {
                    self.status = "Select a label in an outer row or column field of a PivotTable first".into();
                    return true;
                };
                let open = cmd == "pivot-expand";
                self.with_pivot(|p, src| {
                    let Some(f) = (if t.rows { &p.rows } else { &p.cols }).get(t.field) else { return };
                    let all = if open { Default::default() } else { pivot::field_items(p, src, f).into_iter().collect() };
                    let Some(f) = (if t.rows { &mut p.rows } else { &mut p.cols }).get_mut(t.field) else { return };
                    f.collapsed = all;
                });
            }
            "pivot-chart" => self.insert_pivot_chart(),
            c if c.starts_with("pv-sub:") => {
                let n = c[7..].parse::<u8>().unwrap_or(1);
                self.with_pivot(|p, _| {
                    p.subtotals = n > 0;
                    p.below = n == 2;
                    // it goes for every field, whatever each had
                    for f in p.rows.iter_mut().chain(&mut p.cols) {
                        f.subs = pivot::Subtotals::Report;
                        f.top = None;
                    }
                });
            }
            c if c.starts_with("pv-gt:") => {
                let m: u8 = c[6..].parse().unwrap_or(3);
                self.with_pivot(|p, _| {
                    p.grand_cols = m & 1 != 0;
                    p.grand_rows = m & 2 != 0;
                });
            }
            c if c.starts_with("pv-lay:") => {
                let l = c[7..].parse::<usize>().ok().and_then(|i| PLayout::ALL.get(i).copied()).unwrap_or_default();
                self.with_pivot(|p, _| {
                    p.layout = l;
                    p.rows.iter_mut().for_each(|f| f.form = None);
                });
            }
            c if c.starts_with("pv-gap:") => {
                let on = c.ends_with('1');
                self.with_pivot(|p, _| p.rows.iter_mut().for_each(|f| f.gap = on));
            }
            c if c.starts_with("pv-pages:") => {
                let over = c.ends_with('1');
                self.with_pivot(|p, _| p.page_over = over);
            }
            "pivot-page-wrap" => {
                let Some(pi) = self.active_pivot() else { return true };
                let p = &self.wb.sheet().pivots[pi];
                let (n, over) = (p.page_wrap, p.page_over);
                self.prompt("pivot-page-wrap", "Arrange Filters", if over { "Filters in each row:" } else { "Filters in each column:" }, &n.to_string());
            }
            "pv-clear" => self.with_pivot(|p, _| {
                p.rows.clear();
                p.cols.clear();
                p.values.clear();
                p.filters.clear();
                for s in p.slices.iter_mut() {
                    s.field.hidden.clear();
                    s.field.label = None;
                }
            }),
            "pv-delete" => {
                if let Some(pi) = self.active_pivot() {
                    self.checkpoint();
                    let si = self.wb.active;
                    self.delete_pivot(si, pi);
                    self.after_change();
                }
            }
            c if c.starts_with("pv-add:") => {
                let mut it = c[7..].split(':');
                let (Some(a), Some(col)) = (it.next().and_then(|s| s.parse::<i32>().ok()).and_then(area_of), it.next().and_then(|s| s.parse::<u32>().ok())) else { return true };
                self.with_pivot(|p, src| p.add(src, col, a, None));
            }
            c if c.starts_with("pvf:") => self.pivot_filter_command(&c[4..]),
            "pvf-op" => self.pivot_filter_op(),
            "pvf-ok" => {
                self.pivot_filter_ok();
            }
            "pivot-calc" => self.open_calc_field(),
            c if c.starts_with("pvc-") => self.calc_field_command(&c[4..]),
            c if c.starts_with("pv:") => {
                let parts: Vec<&str> = c[3..].split(':').collect();
                if parts.len() == 3 {
                    if let (Some(a), Ok(i)) = (parts[1].parse::<i32>().ok().and_then(area_of), parts[2].parse::<usize>()) {
                        self.pivot_chip_command(parts[0], a, i);
                    }
                }
            }
            c if c.starts_with("pivot-replace:") => self.confirm_pivot_replace(c),
            _ => return false,
        }
        true
    }

    /// OK in the generic input dialog for chart/PivotTable purposes.
    pub fn object_input(&mut self, purpose: &str, text: &str) -> bool {
        match purpose {
            "chart-title" => self.edit_chart(|ch| {
                ch.title = text.to_string();
                ch.auto_title = false;
                ch.show_title = !text.is_empty();
            }),
            "chart-xtitle" => self.edit_chart(|ch| ch.x_title = text.trim().to_string()),
            "chart-ytitle" => self.edit_chart(|ch| ch.y_title = text.trim().to_string()),
            "chart-data" => {
                let Some(r) = self.parse_ref(text) else {
                    self.message("Tabula", "That reference isn't valid. Enter a range such as Sheet1!$A$1:$C$12.");
                    return true;
                };
                let wb = self.wb.clone();
                self.edit_chart(|ch| {
                    ch.source = Some(r);
                    ch.pivot.clear();
                    ch.pivot_data = None;
                    Self::rebuild_series(&wb, ch, None);
                });
            }
            "pivot-source" => {
                let Some(r) = self.parse_ref(text) else {
                    self.message("Tabula", "The reference isn't valid.");
                    return true;
                };
                let headers = match pivot::read_headers(&self.wb, &r) {
                    Ok(h) => h,
                    Err(e) => {
                        self.message("Tabula", &e);
                        return true;
                    }
                };
                let named = self.source_name(&r, text);
                // fields stay with their headings, wherever those are now
                let Some(pi) = self.active_pivot() else { return true };
                let old = pivot::read_headers(&self.wb, &self.wb.sheet().pivots[pi].source).unwrap_or_default();
                let remap = |col: u32, name: &str| {
                    let head = old.get(col as usize).map(|h| h.as_str()).unwrap_or(name);
                    if col >= pivot::HAND { Some(col) } else { headers.iter().position(|h| h.eq_ignore_ascii_case(head)).map(|i| i as u32) }
                };
                self.with_pivot(|p, _| {
                    for list in [&mut p.rows, &mut p.cols, &mut p.filters] {
                        list.retain_mut(|f| remap(f.col, &f.name).map(|c| f.col = c).is_some());
                    }
                    p.values.retain_mut(|v| remap(v.col, "").map(|c| v.col = c).is_some());
                    p.items.retain_mut(|i| remap(i.col, "").map(|c| i.col = c).is_some());
                    for k in (0..p.hands.len()).rev() {
                        if k >= p.hands.len() || p.hands[k].base >= pivot::HAND {
                            continue;
                        }
                        match remap(p.hands[k].base, "") {
                            Some(c) => p.hands[k].base = c,
                            None => p.remove_hand(k),
                        }
                    }
                    p.source = r.clone();
                    p.named = named.clone();
                });
            }
            "pivot-item-name" => self.pivot_item_named(text.trim()),
            "pivot-page-wrap" => {
                let Some(n) = text.trim().parse::<u32>().ok().filter(|n| *n < 256) else {
                    self.message("Tabula", "Enter a whole number, or 0 to have them all together.");
                    return true;
                };
                self.with_pivot(|p, _| p.page_wrap = n);
            }
            "pivot-group-name" => {
                if !self.pivot_group_named(text.trim()) {
                    return true;
                }
            }
            "pivot-name" => {
                let name = text.trim();
                if name.is_empty() {
                    return true;
                }
                if self.wb.sheets.iter().any(|s| s.pivots.iter().any(|p| p.name.eq_ignore_ascii_case(name))) {
                    self.message("Tabula", "A PivotTable with that name already exists.");
                    return true;
                }
                if let Some(pi) = self.active_pivot() {
                    self.checkpoint();
                    let old = self.wb.sheet().pivots[pi].name.clone();
                    self.wb.sheet_mut().pivots[pi].name = name.to_string();
                    for s in self.wb.sheets.iter_mut() {
                        for ch in s.charts.iter_mut() {
                            if ch.pivot == old {
                                ch.pivot = name.to_string();
                            }
                        }
                    }
                }
            }
            _ => return false,
        }
        self.after_change();
        true
    }
}

fn list_of(p: &Pivot, a: Area) -> &Vec<pivot::PField> {
    match a {
        Area::Filters => &p.filters,
        Area::Columns => &p.cols,
        _ => &p.rows,
    }
}

/// The fields of a label area.
fn fields_of(p: &mut Pivot, a: Area) -> &mut Vec<pivot::PField> {
    match a {
        Area::Filters => &mut p.filters,
        Area::Columns => &mut p.cols,
        _ => &mut p.rows,
    }
}

/// Puts one of the source's columns at a place in an area.
fn put_field(p: &mut Pivot, src: &pivot::SourceData, col: u32, a: Area, at: usize) {
    if a == Area::Values {
        p.add(src, col, a, Some(at));
        return;
    }
    if col >= pivot::CALC {
        return;
    }
    p.add(src, col, a, None);
    if let Some(i) = p.chips(a).iter().position(|c| c.as_ref().is_some_and(|f| f.col == col)) {
        p.move_chip(a, i, a, at);
    }
}

/// Takes away what's at a place in an area; taking away the values as a whole takes them all.
fn remove_at(p: &mut Pivot, a: Area, i: usize) {
    if a == Area::Values {
        if i < p.values.len() {
            p.values.remove(i);
        }
    } else if let Some(k) = p.field_at(a, i) {
        fields_of(p, a).remove(k);
    } else if i < p.chips(a).len() {
        p.values.clear();
    }
}

/// The block of a PivotTable that a PivotChart plots: the last header row plus the body,
/// without grand totals.
fn pivot_chart_range(res: &pivot::PivotResult, ar: u32, ac: u32, p: &Pivot) -> Option<Range> {
    if p.values.is_empty() || res.header_rows == 0 {
        return None;
    }
    let top = ar + res.table_r + res.header_rows - 1;
    let mut bottom = ar + res.height - 1;
    let grands = |l: &[pivot::AxisLine]| l.iter().filter(|x| x.kind == pivot::Line::Grand).count() as u32;
    bottom = bottom.saturating_sub(grands(&res.row_items));
    let mut right = ac + res.width - 1;
    right = right.saturating_sub(grands(&res.col_items));
    if bottom <= top || right < ac + res.label_cols {
        return None;
    }
    Some(Range::new(top, ac, bottom, right))
}

