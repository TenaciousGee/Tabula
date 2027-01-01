//! Slicers and timelines on the sheet: drawing, clicking, moving, their tab and dialogs.

use super::commands::{chk, mi, mk, sep};
use super::keys::{Mods, key_is};
use super::{App, rgb};
use crate::{ChartPathVM, ChartTextVM, CheckItemVM, Dlg, MenuEntryVM, SlicerVM, State};
use slint::platform::Key;
use slint::{ComponentHandle, ModelRc, VecModel};
use std::collections::{HashMap, HashSet};
use tabula::pivot::{self, PField};
use tabula::protect::Allow;
use tabula::slicer::{self, Empty, LEVELS, Slicer, Sources, Timeline, View, Zone, Zones};

#[derive(Default)]
pub struct SlicerUi {
    pub sel: Option<usize>,
    sheet: usize,
    /// Goes up whenever a report is worked out again, which is when its slicers change.
    pub rev: u64,
    /// The slicers whose button for choosing several is down, by name.
    multi: HashSet<String>,
    held: Option<Held>,
    /// The item last clicked, from which Shift chooses a run.
    from: Option<(String, usize)>,
    views: HashMap<String, (String, View)>,
    drawn: HashMap<String, Drawn>,
    /// What the list dialog is for, and what each of its lines stands for.
    list: List,
}

struct Drawn {
    key: String,
    paths: ModelRc<ChartPathVM>,
    texts: ModelRc<ChartTextVM>,
    zones: Zones,
}

/// What the mouse has hold of, until it's let go.
#[derive(Clone)]
enum Held {
    Items { i: usize, from: usize, to: usize, add: bool },
    /// A run of days, from which it grows either way.
    Dates { i: usize, fixed: (f64, f64), now: (f64, f64) },
    Bar { i: usize },
    Nothing,
}

#[derive(Default, Clone)]
enum List {
    #[default]
    None,
    /// New slicers (or timelines) for a report's fields.
    Fields { si: usize, pi: usize, dates: bool, fields: Vec<PField>, on: Vec<bool> },
    /// New slicers for a table's columns.
    Columns { ti: usize, on: Vec<bool> },
    /// The reports a slicer filters.
    Reports { name: String, pivots: Vec<(usize, usize)>, on: Vec<bool> },
    /// The slicers that filter a report.
    Slicers { si: usize, pi: usize, names: Vec<String>, on: Vec<bool> },
}

const CM: f32 = 96.0 / 2.54;

fn cm(px: f32) -> String {
    format!("{:.2} cm", px / CM)
}

impl App {
    // -----------------------------------------------------------------------
    // Drawing
    // -----------------------------------------------------------------------

    pub fn render_slicers(&mut self) {
        let si = self.wb.active;
        let n = self.wb.sheet().slicers.len();
        if self.slicer_ui.sheet != si || self.slicer_ui.sel.is_some_and(|i| i >= n) {
            self.slicer_ui.sel = None;
            self.slicer_ui.held = None;
        }
        self.slicer_ui.sheet = si;
        let (mut vs, mut vf) = (vec![], vec![]);
        if n > 0 {
            let zoom = self.wb.sheet().zoom.max(0.1);
            let (fw, fh) = (self.axis(true).fsize, self.axis(false).fsize);
            let (frz_c, frz_r) = (self.wb.sheet().freeze_cols, self.wb.sheet().freeze_rows);
            let mut read = Sources::new();
            for i in 0..n {
                let s = self.wb.sheets[si].slicers[i].clone();
                let v = self.slicer_shown(i, &mut read);
                let multi = self.slicer_ui.multi.contains(&s.name);
                let key = format!("{} {} {:?} {:?} {:?}", zoom, multi, Slicer { col: 0, row: 0, dx: 0.0, dy: 0.0, kept: None, ..s.clone() }, self.wb.theme_colours(), v);
                if self.slicer_ui.drawn.get(&s.name).is_none_or(|d| d.key != key) {
                    let (d, zones) = slicer::draw(&self.wb, &s, &v, zoom, multi);
                    let colour = |c: Option<u32>| c.map(rgb).unwrap_or(slint::Color::from_argb_u8(0, 0, 0, 0));
                    let paths: Vec<ChartPathVM> = d.paths.iter().map(|p| ChartPathVM { d: p.d.clone().into(), fill: colour(p.fill), stroke: colour(p.stroke), sw: p.width }).collect();
                    let texts: Vec<ChartTextVM> = d.texts.iter().map(|t| ChartTextVM { x: t.x, y: t.y, w: t.w, h: t.h, text: t.text.clone().into(), size: t.size, color: rgb(t.color), bold: t.bold, align: t.align as i32, rot: 0.0, wrap: false }).collect();
                    self.slicer_ui.drawn.insert(s.name.clone(), Drawn { key, paths: ModelRc::new(VecModel::from(paths)), texts: ModelRc::new(VecModel::from(texts)), zones });
                }
                let d = &self.slicer_ui.drawn[&s.name];
                let (x, y) = (self.gpos_far(true, s.col) + s.dx * zoom, self.gpos_far(false, s.row) + s.dy * zoom);
                let frozen = s.col < frz_c || s.row < frz_r;
                let vm = SlicerVM {
                    index: i as i32,
                    x: if frozen { x } else { x - fw },
                    y: if frozen { y } else { y - fh },
                    w: s.w * zoom,
                    h: s.h * zoom,
                    selected: self.slicer_ui.sel == Some(i),
                    locked: s.locked,
                    paths: d.paths.clone(),
                    texts: d.texts.clone(),
                };
                if frozen { vf.push(vm) } else { vs.push(vm) }
            }
        }
        super::render::sync(&self.models.slicers_s, vs);
        super::render::sync(&self.models.slicers_f, vf);
    }

    /// What a slicer has to show, worked out again only when what it's of has changed.
    fn slicer_view(&mut self, i: usize, read: &mut Sources) -> View {
        let s = self.wb.sheet().slicers[i].clone();
        let mut key = format!("{:?} {:?} {:?}", self.wb.path, s.empty, s.desc);
        for (a, b) in slicer::pivots_of(&self.wb, &s.cache) {
            key.push_str(&format!(" {} {}", self.slicer_ui.rev, pivot::to_string("", &self.wb.sheets[a].pivots[b])));
        }
        if let Some((a, b, _)) = slicer::table_of(&self.wb, &s.cache) {
            let t = &self.wb.sheets[a].tables[b];
            key.push_str(&format!(" {} {:?} {:?}", self.rev, t.range, t.filter));
        }
        if let Some((_, v)) = self.slicer_ui.views.get(&s.cache).filter(|v| v.0 == key) {
            return v.clone();
        }
        let v = slicer::view(&self.wb, &s, read);
        self.slicer_ui.views.insert(s.cache.clone(), (key, v.clone()));
        v
    }

    /// The same with what the mouse is choosing, if it's this one.
    fn slicer_shown(&mut self, i: usize, read: &mut Sources) -> View {
        let mut v = self.slicer_view(i, read);
        match self.slicer_ui.held.clone() {
            Some(Held::Items { i: k, from, to, add }) if k == i => {
                let on = chosen(&v, from, to, add);
                v.items.iter_mut().for_each(|x| x.on = on.is_empty() || on.contains(&x.key));
            }
            Some(Held::Dates { i: k, now, .. }) if k == i => v.range = Some(now),
            _ => {}
        }
        v
    }

    pub fn render_slicer_tab(&mut self) {
        let ui = self.ui();
        let st = ui.global::<State>();
        let s = self.slicer_ui.sel.filter(|_| self.slicer_ui.sheet == self.wb.active).and_then(|i| self.wb.sheet().slicers.get(i));
        let kind = s.map_or(0, |s| if s.dates.is_some() { 3 } else if slicer::table_of(&self.wb, &s.cache).is_some() { 2 } else { 1 });
        st.set_slicer_kind(kind);
        let Some(s) = s else {
            if st.get_ribbon_tab() == 11 {
                st.set_ribbon_tab(1);
            }
            return;
        };
        st.set_slicer_caption(s.caption.clone().into());
        st.set_slicer_columns(s.columns.to_string().into());
        st.set_slicer_item_height(cm(s.item_h).into());
        st.set_slicer_width(cm(s.w).into());
        st.set_slicer_height(cm(s.h).into());
        st.set_slicer_header(s.header);
        let t = s.dates.clone().unwrap_or_default();
        st.set_slicer_label(t.label);
        st.set_slicer_levels(t.levels);
        st.set_slicer_bar(t.bar);
    }

    // -----------------------------------------------------------------------
    // The mouse and keys
    // -----------------------------------------------------------------------

    fn select_slicer(&mut self, i: usize) -> bool {
        if self.edit.is_some() {
            self.commit_edit(0, 0, false);
        }
        if i >= self.wb.sheet().slicers.len() {
            return false;
        }
        self.sel_chart = None;
        self.slicer_ui.sel = Some(i);
        self.slicer_ui.sheet = self.wb.active;
        true
    }

    /// A press on a slicer; true if it's on a part that does something.
    pub fn slicer_press(&mut self, i: i32, x: f32, y: f32, ctrl: bool, shift: bool) -> bool {
        let i = i.max(0) as usize;
        if !self.select_slicer(i) {
            return false;
        }
        let s = self.wb.sheet().slicers[i].clone();
        let zone = self.slicer_ui.drawn.get(&s.name).and_then(|d| slicer::hit(&d.zones, x, y));
        let Some(zone) = zone else {
            self.refresh();
            return false;
        };
        self.slicer_ui.held = Some(Held::Nothing);
        if s.kept.is_some() && !matches!(zone, Zone::Up | Zone::Down | Zone::Track | Zone::Level) {
            self.status = "This filters a PivotTable that Tabula can show but not change".into();
            self.refresh();
            return true;
        }
        let mut read = Sources::new();
        match zone {
            Zone::Item(k) => {
                let from = self.slicer_ui.from.clone().filter(|f| shift && f.0 == s.name).map_or(k, |f| f.1);
                self.slicer_ui.from = Some((s.name.clone(), from));
                self.slicer_ui.held = Some(Held::Items { i, from, to: k, add: !shift && (ctrl || self.slicer_ui.multi.contains(&s.name)) });
            }
            Zone::Span(k) => {
                let v = self.slicer_view(i, &mut read);
                let level = s.dates.as_ref().map_or(2, |t| t.level);
                let span = (slicer::start_of(level, k), slicer::start_of(level, k + 1) - 1.0);
                let fixed = v.range.filter(|_| shift).unwrap_or(span);
                self.slicer_ui.held = Some(Held::Dates { i, fixed, now: join(fixed, span) });
            }
            Zone::From | Zone::To => {
                if let Some((a, b)) = self.slicer_view(i, &mut read).range {
                    // the other end stays where it is
                    let fixed = if zone == Zone::From { (b, b) } else { (a, a) };
                    self.slicer_ui.held = Some(Held::Dates { i, fixed, now: (a, b) });
                }
            }
            Zone::Clear => self.clear_slicer(i),
            Zone::Multi => self.toggle_multi(i),
            Zone::Up => self.scroll_slicer(i, -1),
            Zone::Down => self.scroll_slicer(i, 1),
            Zone::Track => {
                self.slicer_ui.held = Some(Held::Bar { i });
                self.slicer_drag(x, y);
            }
            Zone::Level => {
                let ui = self.ui();
                let st = ui.global::<State>();
                let z = self.wb.sheet().zoom;
                let at = (st.get_grid_abs_x() + self.gpos_far(true, s.col) + (s.dx + s.w - 100.0) * z, st.get_grid_abs_y() + self.gpos_far(false, s.row) + (s.dy + if s.header { 50.0 } else { 26.0 }) * z);
                self.open_menu("slicer-level", at.0, at.1);
            }
        }
        self.refresh();
        true
    }

    pub fn slicer_drag(&mut self, x: f32, y: f32) {
        let Some(held) = self.slicer_ui.held.clone() else { return };
        let i = match held {
            Held::Items { i, .. } | Held::Dates { i, .. } | Held::Bar { i } => i,
            Held::Nothing => return,
        };
        let Some(s) = self.wb.sheet().slicers.get(i).cloned() else { return };
        let zones = self.slicer_ui.drawn.get(&s.name).map(|d| d.zones.clone()).unwrap_or_default();
        let new = match held {
            Held::Items { from, add, to, .. } => match slicer::hit(&zones, x, y) {
                Some(Zone::Item(k)) if k != to => Held::Items { i, from, to: k, add },
                _ => return,
            },
            Held::Dates { fixed, now, .. } => {
                let level = s.dates.as_ref().map_or(2, |t| t.level);
                let spans: Vec<(i64, [f32; 4])> = zones.iter().filter_map(|(z, r)| if let Zone::Span(k) = z { Some((*k, *r)) } else { None }).collect();
                let (Some(first), Some(last)) = (spans.first(), spans.last()) else { return };
                // past either end, it goes on to what's out of view
                let k = if x < first.1[0] - 4.0 {
                    self.scroll_slicer(i, -1);
                    first.0
                } else if x > last.1[0] + last.1[2] + 4.0 {
                    self.scroll_slicer(i, 1);
                    last.0
                } else {
                    spans.iter().find(|s| x < s.1[0] + s.1[2]).map_or(last.0, |s| s.0)
                };
                let to = join(fixed, (slicer::start_of(level, k), slicer::start_of(level, k + 1) - 1.0));
                if to == now {
                    self.refresh();
                    return;
                }
                Held::Dates { i, fixed, now: to }
            }
            Held::Bar { .. } => {
                let Some(r) = zones.iter().find(|z| z.0 == Zone::Track).map(|z| z.1) else { return };
                let part = if s.dates.is_some() { (x - r[0] - r[3]) / (r[2] - 2.0 * r[3]) } else { (y - r[1] - r[2]) / (r[3] - 2.0 * r[2]) };
                self.scroll_slicer_to(i, part.clamp(0.0, 1.0));
                self.refresh();
                return;
            }
            Held::Nothing => return,
        };
        self.slicer_ui.held = Some(new);
        self.refresh();
    }

    pub fn slicer_release(&mut self) {
        let Some(held) = self.slicer_ui.held.take() else { return };
        let mut read = Sources::new();
        match held {
            Held::Items { i, from, to, add } if i < self.wb.sheet().slicers.len() => {
                let v = self.slicer_view(i, &mut read);
                let on = chosen(&v, from, to, add);
                let same = if on.is_empty() { !v.filtered } else { v.items.iter().all(|x| x.on == on.contains(&x.key)) };
                if !same {
                    self.apply_slicer(i, |wb, s| slicer::choose(wb, s, &v, &on));
                }
            }
            Held::Dates { i, now, .. } if i < self.wb.sheet().slicers.len() => {
                let v = self.slicer_view(i, &mut read);
                if v.range != Some(now) {
                    // (it goes back to the scroll it's at, or undoing would move it)
                    self.apply_slicer(i, |wb, s| slicer::choose_dates(wb, s, Some(now)));
                }
            }
            _ => {}
        }
        self.refresh();
    }

    /// The wheel over a slicer; false when all of it's in view, so that the sheet scrolls.
    pub fn slicer_scroll(&mut self, i: i32, by: f32) -> bool {
        let i = i.max(0) as usize;
        let Some(s) = self.wb.sheet().slicers.get(i).cloned() else { return false };
        let v = self.slicer_view(i, &mut Sources::new());
        let more = match &s.dates {
            Some(t) => slicer::index_of(t.level, v.bounds.1) - slicer::index_of(t.level, v.bounds.0) > slicer::spans(&s).0,
            None => {
                let (all, room) = slicer::lines(&s, v.items.len());
                all > room
            }
        };
        if more {
            self.scroll_slicer(i, if by > 0.0 { -1 } else { 1 });
            self.refresh();
        }
        more
    }

    /// Moves what's in view by so many lines, or spans of time.
    fn scroll_slicer(&mut self, i: usize, by: i64) {
        let v = self.slicer_view(i, &mut Sources::new());
        let s = &mut self.wb.sheet_mut().slicers[i];
        let first = slicer::first_span(s, &v);
        let (all, room) = slicer::lines(s, v.items.len());
        match &mut s.dates {
            Some(t) => {
                let n = first + by;
                t.from = slicer::start_of(t.level, n.max(slicer::index_of(t.level, v.bounds.0)));
                let from = slicer::first_span(s, &v);
                if let Some(t) = &mut s.dates {
                    t.from = slicer::start_of(t.level, from);
                }
            }
            None => {
                let most = all.saturating_sub(room);
                s.start = (s.start.min(most) as i64 + by).clamp(0, most as i64) as usize;
            }
        }
    }

    /// Moves what's in view to some part of the way along.
    fn scroll_slicer_to(&mut self, i: usize, part: f32) {
        let v = self.slicer_view(i, &mut Sources::new());
        let s = &mut self.wb.sheet_mut().slicers[i];
        let (all, room) = slicer::lines(s, v.items.len());
        let n = slicer::spans(s).0;
        match &mut s.dates {
            Some(t) => {
                let (a, b) = (slicer::index_of(t.level, v.bounds.0), slicer::index_of(t.level, v.bounds.1));
                let seen = n as f32 / (b - a).max(1) as f32;
                let k = a as f32 + ((part - seen / 2.0) * (b - a) as f32).max(0.0);
                t.from = slicer::start_of(t.level, (k.round() as i64).min(b - n).max(a));
            }
            None => {
                let seen = room as f32 / all.max(1) as f32;
                s.start = (((part - seen / 2.0) * all as f32).round().max(0.0) as usize).min(all.saturating_sub(room));
            }
        }
    }

    pub fn slicer_key(&mut self, t: &str, m: Mods) -> Option<bool> {
        let i = self.slicer_ui.sel.filter(|i| self.slicer_ui.sheet == self.wb.active && *i < self.wb.sheet().slicers.len())?;
        if [Key::Control, Key::Shift, Key::Alt, Key::Meta].into_iter().any(|k| key_is(t, k)) {
            return None;
        }
        if key_is(t, Key::Delete) || key_is(t, Key::Backspace) {
            self.delete_slicer(i);
        } else if key_is(t, Key::Escape) {
            self.slicer_ui.sel = None;
        } else if m.alt && t.eq_ignore_ascii_case("c") {
            self.clear_slicer(i);
        } else if m.alt && t.eq_ignore_ascii_case("s") {
            self.toggle_multi(i);
        } else {
            // any other key returns to the cells
            self.slicer_ui.sel = None;
            return None;
        }
        self.refresh();
        Some(true)
    }

    /// Moves one, or changes its size, by so many pixels on the screen.
    pub fn slicer_place(&mut self, i: i32, dx: f32, dy: f32, dw: f32, dh: f32) {
        let i = i.max(0) as usize;
        if !self.wb.sheet().may(Allow::Objects) || i >= self.wb.sheet().slicers.len() || self.wb.sheet().slicers[i].locked {
            return;
        }
        self.checkpoint();
        let z = self.wb.sheet().zoom.max(0.1);
        let s = self.wb.sheet().slicers[i].clone();
        let (c, ox) = self.advance(true, s.col, s.dx, dx / z);
        let (r, oy) = self.advance(false, s.row, s.dy, dy / z);
        let m = &mut self.wb.sheet_mut().slicers[i];
        (m.col, m.dx, m.row, m.dy) = (c, ox, r, oy);
        m.w = (s.w + dw / z).max(60.0);
        m.h = (s.h + dh / z).max(40.0);
        self.refresh();
    }

    // -----------------------------------------------------------------------
    // What they do
    // -----------------------------------------------------------------------

    /// Changes what a slicer lets through, with undo, and works its reports out again.
    fn apply_slicer(&mut self, i: usize, f: impl FnOnce(&mut tabula::workbook::Workbook, &Slicer) -> Vec<(usize, usize)>) {
        let s = self.wb.sheet().slicers[i].clone();
        let shut = slicer::pivots_of(&self.wb, &s.cache).iter().any(|(a, _)| !self.wb.sheets[*a].may(Allow::Pivots)) || slicer::table_of(&self.wb, &s.cache).is_some_and(|(a, ..)| !self.wb.sheets[a].may(Allow::AutoFilter));
        if shut {
            self.message("Tabula", "What this filters is on a protected sheet that doesn't allow it. Unprotect the sheet first (Review > Unprotect Sheet).");
            return;
        }
        if let Some((a, b, _)) = slicer::table_of(&self.wb, &s.cache) {
            if !self.wb.sheets[a].tables[b].header {
                self.message("Tabula", "The table needs its header row before it can be filtered (Table Design > Header Row).");
                return;
            }
        }
        self.checkpoint();
        for (a, b) in f(&mut self.wb, &s) {
            self.refresh_pivot_ui(a, b);
        }
        self.after_change();
    }

    fn clear_slicer(&mut self, i: usize) {
        let v = self.slicer_view(i, &mut Sources::new());
        if !v.filtered {
            return;
        }
        if self.wb.sheet().slicers[i].kept.is_some() {
            self.status = "This filters a PivotTable that Tabula can show but not change".into();
            return;
        }
        self.apply_slicer(i, |wb, s| if s.dates.is_some() { slicer::choose_dates(wb, s, None) } else { slicer::choose(wb, s, &v, &HashSet::new()) });
    }

    fn toggle_multi(&mut self, i: usize) {
        let name = self.wb.sheet().slicers[i].name.clone();
        if self.wb.sheet().slicers[i].dates.is_none() && !self.slicer_ui.multi.remove(&name) {
            self.slicer_ui.multi.insert(name);
        }
    }

    fn delete_slicer(&mut self, i: usize) {
        if !self.wb.sheet().may(Allow::Objects) {
            self.message("Tabula", "This sheet is protected, and doesn't allow objects to be changed.");
            return;
        }
        self.checkpoint();
        self.wb.sheet_mut().slicers.remove(i);
        self.slicer_ui.sel = None;
        self.after_change();
    }

    /// Lets go of slicers whose reports or tables have gone, and the other way round.
    pub fn tidy_slicers(&mut self) {
        for (a, b) in slicer::tidy(&mut self.wb) {
            self.refresh_pivot_ui(a, b);
        }
    }

    /// Changes the selected slicer, with undo.
    fn edit_slicer(&mut self, f: impl FnOnce(&mut Slicer)) {
        let Some(i) = self.slicer_ui.sel else {
            self.status = "Select a slicer or timeline first".into();
            return;
        };
        if !self.wb.sheet().may(Allow::Objects) {
            self.message("Tabula", "This sheet is protected, and doesn't allow objects to be changed.");
            return;
        }
        self.checkpoint();
        f(&mut self.wb.sheet_mut().slicers[i]);
        self.refresh();
    }

    // -----------------------------------------------------------------------
    // Menus, commands and dialogs
    // -----------------------------------------------------------------------

    pub fn slicer_menu(&self, kind: &str) -> Vec<MenuEntryVM> {
        let Some(s) = self.slicer_ui.sel.and_then(|i| self.wb.sheet().slicers.get(i)) else { return vec![] };
        let dates = s.dates.is_some();
        match kind {
            "slicer-level" => LEVELS.iter().enumerate().map(|(k, l)| chk(l, &format!("slicer-level:{}", k), s.dates.as_ref().is_some_and(|t| t.level as usize == k))).collect(),
            "slicer-styles" => slicer::styles(dates).into_iter().map(|(n, l)| chk(&l, &format!("slicer-style:{}", n), n == s.style)).collect(),
            _ => {
                let mut v = vec![mk("Clear Filter", "slicer-clear", "Alt+C")];
                if !dates {
                    v.push(MenuEntryVM { checked: self.slicer_ui.multi.contains(&s.name), ..mk("Multi-Select", "slicer-multi", "Alt+S") });
                }
                v.push(sep());
                if slicer::table_of(&self.wb, &s.cache).is_none() {
                    v.push(mi("Report Connections…", "slicer-links"));
                }
                v.extend([mi(if dates { "Timeline Settings…" } else { "Slicer Settings…" }, "slicer-settings"), sep(), mi("Bring to Front", "slicer-front"), mi("Send to Back", "slicer-back"), sep(), mk(&format!("Remove \"{}\"", s.caption), "slicer-delete", "Delete")]);
                v
            }
        }
    }

    fn show_list(&mut self, title: &str, says: &str, items: Vec<(String, bool)>, list: List) {
        let ui = self.ui();
        let d = ui.global::<Dlg>();
        d.set_sl_title(title.into());
        d.set_sl_says(says.into());
        d.set_sl_items(ModelRc::new(VecModel::from(items.into_iter().map(|(l, on)| CheckItemVM { label: l.into(), key: "".into(), checked: on }).collect::<Vec<_>>())));
        self.slicer_ui.list = list;
        self.set_dialog("slicer-list");
    }

    /// Asks which fields to make slicers (or timelines) for.
    fn insert_slicers(&mut self, dates: bool) {
        let (one, many) = if dates { ("a timeline", "Insert Timelines") } else { ("a slicer", "Insert Slicers") };
        if !self.wb.sheet().may(Allow::Objects) {
            self.message("Tabula", "This sheet is protected, and doesn't allow objects to be changed.");
            return;
        }
        if let Some(pi) = self.active_pivot() {
            let si = self.wb.active;
            let p = self.wb.sheet().pivots[pi].clone();
            let src = match pivot::read_source(&self.wb, &p.source) {
                Ok(s) => s,
                Err(e) => return self.message("Tabula", &e),
            };
            let fields = slicer::choices(&p, &src, dates);
            if fields.is_empty() {
                self.message("Tabula", "A timeline needs a column of dates, and this PivotTable's source has none. Each cell of the column has to be a date.");
                return;
            }
            let n = fields.len();
            self.show_list(many, &format!("Choose the fields to have {} for.", one), fields.iter().map(|f| (f.name.clone(), false)).collect(), List::Fields { si, pi, dates, fields, on: vec![false; n] });
        } else if let Some(ti) = self.active_table().filter(|_| !dates) {
            let t = &self.wb.sheet().tables[ti];
            let names: Vec<(String, bool)> = t.columns.iter().map(|c| (c.name.clone(), false)).collect();
            self.show_list(many, "Choose the columns to have a slicer for.", names.clone(), List::Columns { ti, on: vec![false; names.len()] });
        } else if self.kept_pivot().is_some() {
            self.message("Tabula", "Tabula can show this PivotTable but not change it, so it can't have new slicers.");
        } else if dates {
            self.message("Tabula", "Select a cell in a PivotTable first. A timeline filters a PivotTable by its dates.");
        } else {
            self.message("Tabula", "Select a cell in a PivotTable or a table first. To turn plain data into a table, press Ctrl+T.");
        }
    }

    /// Puts new ones on the sheet beside what they filter, each a little below the last.
    fn place_slicers(&mut self, new: Vec<Slicer>, beside: tabula::address::Range) {
        let sh = self.wb.sheet();
        let z = sh.zoom.max(0.1);
        let (top, left) = (sh.top_row.max(sh.freeze_rows), sh.left_col.max(sh.freeze_cols));
        let (r, mut c) = (beside.r1.max(top) + 1, (beside.c2 + 2).max(left));
        let widest = new.iter().map(|s| s.w).fold(0.0, f32::max) + 24.0 * new.len() as f32;
        while c > left && self.gpos_far(true, c) + widest * z > self.view_w - 8.0 {
            c -= 1;
        }
        for (k, s) in new.into_iter().enumerate() {
            let by = 24.0 * k as f32;
            let ((col, dx), (row, dy)) = (self.advance(true, c, 0.0, by), self.advance(false, r, 0.0, by));
            self.wb.sheet_mut().slicers.push(Slicer { col, dx, row, dy, ..s });
        }
        self.sel_chart = None;
        self.slicer_ui.sheet = self.wb.active;
        self.slicer_ui.sel = Some(self.wb.sheet().slicers.len() - 1);
        self.ui().global::<State>().set_ribbon_tab(11);
    }

    fn list_ok(&mut self) {
        self.set_dialog("");
        let list = std::mem::take(&mut self.slicer_ui.list);
        match list {
            List::Fields { si, pi, dates, fields, on } if on.contains(&true) && self.wb.active == si && pi < self.wb.sheets[si].pivots.len() => {
                self.checkpoint();
                let mut new = vec![];
                for f in fields.into_iter().zip(on).filter(|x| x.1).map(|x| x.0) {
                    // another for the same field shows the same thing
                    let there = self.wb.sheets[si].pivots[pi].slices.iter().find(|x| x.dates == dates && x.field.col == f.col && x.field.group == f.group).map(|x| x.cache.clone());
                    let cache = there.unwrap_or_else(|| slicer::free_cache(&self.wb, &f.name, dates));
                    let mut s = Slicer { name: slicer::free_name(&self.wb, &f.name), cache, caption: f.name.clone(), field: f.name.clone(), ..Default::default() };
                    if dates {
                        s = Slicer { dates: Some(Timeline::default()), w: 351.0, h: 137.0, style: "TimeSlicerStyleLight1".into(), ..s };
                    }
                    slicer::join(&mut self.wb, si, pi, &s, f);
                    if let Some(from) = s.dates.as_ref().map(|_| slicer::view(&self.wb, &s, &mut Sources::new()).bounds.0) {
                        s.dates = Some(Timeline { from, ..Default::default() });
                    }
                    // (put in at once, so that the next one gets another name)
                    self.wb.sheets[si].slicers.push(s.clone());
                    new.push(s);
                }
                let n = self.wb.sheets[si].slicers.len() - new.len();
                self.wb.sheets[si].slicers.truncate(n);
                let p = &self.wb.sheets[si].pivots[pi];
                let at = p.out.unwrap_or(tabula::address::Range::cell(p.anchor.0, p.anchor.1));
                self.place_slicers(new, at);
                self.after_change();
            }
            List::Columns { ti, on } if on.contains(&true) && ti < self.wb.sheet().tables.len() => {
                self.checkpoint();
                let si = self.wb.active;
                let mut new = vec![];
                for ci in (0..on.len()).filter(|k| on[*k]) {
                    let Some(c) = self.wb.sheets[si].tables[ti].columns.get(ci).cloned() else { continue };
                    let cache = if c.slicer.is_empty() { slicer::free_cache(&self.wb, &c.name, false) } else { c.slicer.clone() };
                    self.wb.sheets[si].tables[ti].columns[ci].slicer = cache.clone();
                    let s = Slicer { name: slicer::free_name(&self.wb, &c.name), cache, caption: c.name.clone(), field: c.name.clone(), ..Default::default() };
                    self.wb.sheets[si].slicers.push(s.clone());
                    new.push(s);
                }
                let n = self.wb.sheets[si].slicers.len() - new.len();
                self.wb.sheets[si].slicers.truncate(n);
                let at = self.wb.sheets[si].tables[ti].range;
                self.place_slicers(new, at);
                self.after_change();
            }
            List::Reports { name, pivots, on } => {
                let Some(s) = slicer::all(&self.wb).find(|s| s.name == name).cloned() else { return };
                if !on.contains(&true) {
                    self.message("Tabula", "It has to filter at least one PivotTable. To take it away altogether, delete it.");
                    return;
                }
                let want: Vec<((usize, usize), bool)> = pivots.into_iter().zip(on).collect();
                self.connect(&[(s, want)]);
            }
            List::Slicers { si, pi, names, on } => {
                let all: Vec<_> = names.iter().zip(on).filter_map(|(n, on)| Some((slicer::all(&self.wb).find(|s| s.name == *n)?.clone(), vec![((si, pi), on)]))).collect();
                self.connect(&all);
            }
            _ => {}
        }
    }

    /// Joins reports to slicers, or parts them.
    fn connect(&mut self, list: &[(Slicer, Vec<((usize, usize), bool)>)]) {
        let joined = |wb: &tabula::workbook::Workbook, (a, b): (usize, usize), s: &Slicer| wb.sheets.get(a).and_then(|x| x.pivots.get(b)).is_some_and(|p| p.slices.iter().any(|x| x.cache == s.cache));
        if list.iter().all(|(s, want)| want.iter().all(|(at, on)| joined(&self.wb, *at, s) == *on)) {
            return;
        }
        self.checkpoint();
        let mut changed = vec![];
        for (s, want) in list {
            let first = slicer::pivots_of(&self.wb, &s.cache).first().and_then(|(a, b)| self.wb.sheets[*a].pivots[*b].slices.iter().find(|x| x.cache == s.cache)).map(|x| x.field.clone());
            let Some(field) = first else { continue };
            // joined before any are parted, so that there's one to say what's hidden
            for (at, on) in want.iter().filter(|w| w.1).chain(want.iter().filter(|w| !w.1)) {
                if joined(&self.wb, *at, s) == *on {
                    continue;
                }
                if *on {
                    slicer::join(&mut self.wb, at.0, at.1, s, field.clone());
                } else {
                    self.wb.sheets[at.0].pivots[at.1].slices.retain(|x| x.cache != s.cache);
                }
                changed.push(*at);
            }
        }
        changed.sort_unstable();
        changed.dedup();
        for (a, b) in changed {
            self.refresh_pivot_ui(a, b);
        }
        self.after_change();
    }

    pub fn slicer_input(&mut self, purpose: &str, text: &str) -> bool {
        let size = || text.trim().trim_end_matches("cm").trim().replace(',', ".").parse::<f32>().ok().filter(|x| *x > 0.0 && *x < 200.0).map(|x| x * CM);
        match purpose {
            "slicer-caption" => self.edit_slicer(|s| s.caption = text.to_string()),
            "slicer-columns" => match text.trim().parse::<u32>().ok().filter(|n| (1..=1000).contains(n)) {
                Some(n) => self.edit_slicer(|s| {
                    s.columns = n;
                    s.start = 0;
                }),
                None => self.message("Tabula", "Enter a whole number from 1 to 1000."),
            },
            "slicer-item-height" | "slicer-width" | "slicer-height" => match size() {
                Some(x) => self.edit_slicer(|s| match purpose {
                    "slicer-width" => s.w = x.max(60.0),
                    "slicer-height" => s.h = x.max(40.0),
                    _ => s.item_h = x.clamp(8.0, 400.0),
                }),
                None => self.message("Tabula", "Enter a size in centimetres, such as 1.5."),
            },
            _ => return false,
        }
        true
    }

    pub fn slicer_command(&mut self, cmd: &str) -> bool {
        let sel = self.slicer_ui.sel.and_then(|i| self.wb.sheet().slicers.get(i).cloned().map(|s| (i, s)));
        let (name, arg) = cmd.split_once(':').unwrap_or((cmd, ""));
        match (name, sel) {
            ("slicer-insert", _) => self.insert_slicers(false),
            ("timeline-insert", _) => self.insert_slicers(true),
            ("slicer-select", _) => {
                let i = arg.parse().unwrap_or(usize::MAX);
                self.select_slicer(i);
            }
            ("slicer-tick", _) => {
                if let (List::Fields { on, .. } | List::Columns { on, .. } | List::Reports { on, .. } | List::Slicers { on, .. }, Ok(i)) = (&mut self.slicer_ui.list, arg.parse::<usize>()) {
                    if let Some(x) = on.get_mut(i) {
                        *x = !*x;
                    }
                }
            }
            ("slicer-list-ok", _) => self.list_ok(),
            ("pivot-links", _) => {
                let Some(pi) = self.active_pivot() else {
                    self.status = "Select a cell in a PivotTable first".into();
                    return true;
                };
                let si = self.wb.active;
                let list: Vec<(String, String, bool)> = slicer::all(&self.wb).filter_map(|s| slicer::joinable(&self.wb, s).into_iter().find(|j| (j.0, j.1) == (si, pi)).map(|j| (s.name.clone(), s.caption.clone(), j.2))).collect();
                if list.is_empty() {
                    self.message("Tabula", "There are no slicers or timelines of the same data as this PivotTable. To add one, use Insert Slicer.");
                    return true;
                }
                let lines = list.iter().map(|(n, c, on)| (if n == c { n.clone() } else { format!("{} ({})", c, n) }, *on)).collect();
                self.show_list("Filter Connections", "Choose which slicers and timelines filter this PivotTable.", lines, List::Slicers { si, pi, names: list.iter().map(|l| l.0.clone()).collect(), on: list.iter().map(|l| l.2).collect() });
            }
            ("slicer-links", Some((_, s))) => {
                let all = slicer::joinable(&self.wb, &s);
                if all.is_empty() {
                    self.message("Tabula", "What this filters can't be changed in Tabula.");
                    return true;
                }
                let lines = all.iter().map(|(a, b, on)| (format!("{} on {}", self.wb.sheets[*a].pivots[*b].name, self.wb.sheets[*a].name), *on)).collect();
                self.show_list("Report Connections", &format!("Choose which PivotTables '{}' filters. Those made from the same data are listed.", s.caption), lines, List::Reports { name: s.name, pivots: all.iter().map(|a| (a.0, a.1)).collect(), on: all.iter().map(|a| a.2).collect() });
            }
            ("slicer-settings", Some((_, s))) => {
                let ui = self.ui();
                let d = ui.global::<Dlg>();
                d.set_ss_dates(s.dates.is_some());
                d.set_ss_field(s.field.into());
                d.set_ss_name(s.name.into());
                d.set_ss_caption(s.caption.into());
                d.set_ss_header(s.header);
                d.set_ss_desc(s.desc);
                d.set_ss_locked(s.locked);
                d.set_ss_empty(Empty::ALL.iter().position(|e| *e == s.empty).unwrap_or(0) as i32);
                self.set_dialog("slicer-settings");
            }
            ("slicer-settings-ok", Some((_, s))) => {
                let ui = self.ui();
                let d = ui.global::<Dlg>();
                let name = d.get_ss_name().trim().to_string();
                if name.is_empty() || slicer::all(&self.wb).any(|x| x.name != s.name && x.name.eq_ignore_ascii_case(&name)) {
                    self.message("Tabula", if name.is_empty() { "It needs a name." } else { "Another slicer or timeline has that name." });
                    return true;
                }
                let (caption, header, desc, locked) = (d.get_ss_caption().to_string(), d.get_ss_header(), d.get_ss_desc(), d.get_ss_locked());
                let empty = Empty::ALL.get(d.get_ss_empty().max(0) as usize).copied().unwrap_or_default();
                self.set_dialog("");
                self.edit_slicer(|s| {
                    s.name = name;
                    s.caption = caption;
                    s.header = header;
                    s.locked = locked;
                });
                // how items are sorted and shown is the same in every view of them
                for x in self.wb.sheets.iter_mut().flat_map(|x| &mut x.slicers).filter(|x| x.cache == s.cache && x.kept.is_none()) {
                    x.desc = desc;
                    x.empty = empty;
                }
            }
            ("slicer-caption", Some((_, s))) => self.prompt("slicer-caption", "Caption", "Caption:", &s.caption),
            ("slicer-columns", Some((_, s))) => self.prompt("slicer-columns", "Columns", "Columns:", &s.columns.to_string()),
            ("slicer-item-height", Some((_, s))) => self.prompt("slicer-item-height", "Button Height", "Height:", &cm(s.item_h)),
            ("slicer-width", Some((_, s))) => self.prompt("slicer-width", "Width", "Width:", &cm(s.w)),
            ("slicer-height", Some((_, s))) => self.prompt("slicer-height", "Height", "Height:", &cm(s.h)),
            ("slicer-clear", Some((i, _))) => self.clear_slicer(i),
            ("slicer-multi", Some((i, _))) => self.toggle_multi(i),
            ("slicer-delete", Some((i, _))) => self.delete_slicer(i),
            ("slicer-style", Some(_)) => self.edit_slicer(|s| s.style = arg.to_string()),
            ("slicer-show", Some(_)) => self.edit_slicer(|s| {
                let t = s.dates.get_or_insert_with(Timeline::default);
                match arg {
                    "header" => s.header = !s.header,
                    "label" => t.label = !t.label,
                    "levels" => t.levels = !t.levels,
                    _ => t.bar = !t.bar,
                }
            }),
            ("slicer-level", Some((i, s))) => {
                let v = self.slicer_view(i, &mut Sources::new());
                let level = arg.parse::<u8>().unwrap_or(2).min(3);
                // what's chosen stays in view, or else what was
                let was = s.dates.as_ref().map_or(0.0, |t| slicer::start_of(t.level, slicer::first_span(&s, &v)));
                self.edit_slicer(|s| {
                    if let Some(t) = &mut s.dates {
                        t.level = level;
                        t.from = v.range.map_or(was, |r| slicer::start_of(level, slicer::index_of(level, r.0)));
                    }
                });
            }
            ("slicer-front" | "slicer-back", Some((i, _))) => {
                let last = self.wb.sheet().slicers.len() - 1;
                let to = if name == "slicer-front" { last } else { 0 };
                if to != i {
                    self.checkpoint();
                    let list = &mut self.wb.sheet_mut().slicers;
                    let s = list.remove(i);
                    list.insert(to, s);
                    self.slicer_ui.sel = Some(to);
                }
            }
            (n, None) if n.starts_with("slicer-") => self.status = "Select a slicer or timeline first".into(),
            _ => return false,
        }
        true
    }
}

fn join(a: (f64, f64), b: (f64, f64)) -> (f64, f64) {
    (a.0.min(b.0), a.1.max(b.1))
}

/// The items that a click, or a drag from one to another, leaves chosen; none for all.
fn chosen(v: &View, from: usize, to: usize, add: bool) -> HashSet<String> {
    let run = from.min(to)..=from.max(to);
    if !add {
        return v.items.iter().enumerate().filter(|(k, _)| run.contains(k)).map(|(_, i)| i.key.clone()).collect();
    }
    // all of them go the way that the first one does
    let to = v.items.get(from).is_some_and(|i| !i.on);
    v.items.iter().enumerate().filter(|(k, i)| if run.contains(k) { to } else { i.on }).map(|(_, i)| i.key.clone()).collect()
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn clicks_choose_as_in_excel() {
        let v = View { items: ["a", "b", "c", "d"].iter().map(|k| slicer::ItemState { key: k.to_string(), text: k.to_string(), on: *k != "d", data: true }).collect(), ..Default::default() };
        let sorted = |from, to, add| {
            let mut s: Vec<String> = chosen(&v, from, to, add).into_iter().collect();
            s.sort();
            s.concat()
        };
        assert_eq!(sorted(1, 1, false), "b");
        assert_eq!(sorted(2, 1, false), "bc");
        assert_eq!(sorted(1, 1, true), "ac");
        assert_eq!(sorted(3, 3, true), "abcd");
        // the last to go brings back all of them
        assert_eq!(sorted(0, 2, true), "");
        assert_eq!(join((10.0, 12.0), (5.0, 6.0)), (5.0, 12.0));
    }
}
