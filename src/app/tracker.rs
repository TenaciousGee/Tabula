//! Formulas > Track Calculation: the way a cell's result is worked out, from the first inputs to
//! what's made of it, a step at a time. And the explanation beside a cell with an error.

use super::{App, Drag, RefBox, rgb};
use crate::{CrumbVM, State, TrackVM};
use slint::{ComponentHandle, ModelRc, SharedString, VecModel};
use tabula::address::Range;
use tabula::trace::{self, Kind, Link, Node};
use tabula::value::Value;

const HERE: u32 = 0xE8590C;
const FEEDS: u32 = 0x2F64D8;
const USES: u32 = 0x16A34A;
const WAY: u32 = 0x9A6AD0;

#[derive(Clone, Debug, Default)]
pub struct Tracker {
    trail: Vec<Node>,
    at: usize,
    start: Option<Node>,
    feeds: Vec<Link>,
    uses: Vec<Link>,
    about: String,
    /// The change the lists were made for.
    rev: Option<(u64, usize)>,
}

type Cell = (usize, u32, u32);

impl App {
    fn cell_node(&self, (s, r, c): Cell) -> Node {
        // (a merged cell is where its value is)
        let (r, c) = self.wb.sheets[s].merge_at(r, c).map_or((r, c), |m| (m.r1, m.c1));
        Node::cell(s, r, c)
    }

    /// Opens the tracker on a cell, with the whole way through it.
    pub fn track(&mut self, at: Cell) {
        if self.calc.is_some() {
            self.status = "Tracking waits until the calculation has finished".into();
            return;
        }
        let n = self.cell_node(at);
        let mut t = Tracker { start: Some(n), ..Default::default() };
        {
            tabula::formula::engine::Graph::catch_up(&mut self.wb);
            let users = trace::Users::new(&self.wb);
            let r = trace::route(&self.wb, &users, (n.sheet, n.range.r1, n.range.c1));
            let side = |(cells, steps): (usize, usize)| {
                let more = if r.more { "more than " } else { "" };
                let s = |n: usize| if n == 1 { "" } else { "s" };
                format!("{}{} cell{}, {} step{}", more, cells, s(cells), steps, s(steps))
            };
            t.about = match (r.before.0, r.after.0) {
                (0, 0) => "Nothing feeds this cell, and nothing uses it".into(),
                (0, _) => format!("An input, used by {}", side(r.after)),
                (_, 0) => format!("Fed by {}. Nothing uses it", side(r.before)),
                _ => format!("Fed by {}. Used by {}", side(r.before), side(r.after)),
            };
            (t.trail, t.at) = (r.trail, r.at);
        }
        self.tracker = Some(t);
        self.track_lists();
    }

    /// What feeds the step the tracker is at, and what uses it.
    fn track_lists(&mut self) {
        let Some(t) = &self.tracker else { return };
        let Some(n) = t.trail.get(t.at).copied() else { return };
        let feeds = trace::feeds(&self.wb, &n);
        tabula::formula::engine::Graph::catch_up(&mut self.wb);
        let uses = trace::Users::new(&self.wb).uses(&n);
        let rev = Some((self.rev as u64, self.wb.sheets.len()));
        if let Some(t) = &mut self.tracker {
            (t.feeds, t.uses, t.rev) = (feeds, uses, rev);
            self.wb.tracked = Some(trace::Tracked::new(&self.wb, &t.trail, t.at, t.start.filter(|s| s.sheet < self.wb.sheets.len()).unwrap_or(n)));
        }
    }

    /// Goes to another of the steps shown at the top.
    fn track_at(&mut self, i: usize) {
        if let Some(t) = &mut self.tracker {
            t.at = i.min(t.trail.len().saturating_sub(1));
        }
        self.track_lists();
        self.track_follow();
    }

    /// Steps into something that feeds the current step (or uses it). The way from there on is
    /// worked out again; the other side stays.
    fn track_into(&mut self, i: usize, back: bool) {
        let Some(t) = &self.tracker else { return };
        let Some(l) = (if back { t.feeds.get(i) } else { t.uses.get(i) }).cloned() else { return };
        let Some(n) = l.node else { return };
        if matches!(l.kind, Kind::Chart | Kind::Pivot) {
            self.track_go(n);
            return;
        }
        let at = t.at;
        if back && at > 0 && t.trail[at - 1] == n {
            return self.track_at(at - 1);
        }
        if !back && t.trail.get(at + 1) == Some(&n) {
            return self.track_at(at + 1);
        }
        // the rest of the way beyond it
        let mut on = vec![n];
        if n.is_cell() {
            tabula::formula::engine::Graph::catch_up(&mut self.wb);
            let users = trace::Users::new(&self.wb);
            let r = trace::route(&self.wb, &users, (n.sheet, n.range.r1, n.range.c1));
            on = if back { r.trail[..=r.at].to_vec() } else { r.trail[r.at..].to_vec() };
        }
        if let Some(t) = &mut self.tracker {
            if back {
                let rest = t.trail.split_off(at);
                t.at = on.len() - 1;
                on.extend(rest);
                t.trail = on;
            } else {
                t.trail.truncate(at + 1);
                t.trail.extend(on);
                t.at = at + 1;
            }
        }
        self.track_lists();
        self.track_follow();
    }

    fn track_follow(&mut self) {
        if self.settings.track_follow {
            if let Some(n) = self.tracker.as_ref().and_then(|t| t.trail.get(t.at)).copied() {
                self.track_go(n);
            }
        }
    }

    /// Shows a step on its sheet.
    fn track_go(&mut self, n: Node) {
        if n.sheet >= self.wb.sheets.len() {
            return;
        }
        if self.wb.sheets[n.sheet].hidden {
            self.message("Tabula", &format!("That's on the sheet \"{}\", which is hidden. Right-click a sheet tab and choose Unhide to see it.", self.wb.sheets[n.sheet].name));
            return;
        }
        self.wb.active = n.sheet;
        let g = n.range;
        self.set_selection((g.r1, g.c1), (g.r2, g.c2), (g.r1, g.c1));
        self.ensure_visible(g.r2.min(g.r1 + 12), g.c2.min(g.c1 + 6));
        self.ensure_visible(g.r1, g.c1);
        self.ensure_tab_visible();
        if self.wb.sheet().row_hidden(g.r1) {
            self.status = format!("{} is in a hidden row", g.to_a1());
        } else if self.wb.sheet().col_width(g.c1) <= 0.0 {
            self.status = format!("{} is in a hidden column", g.to_a1());
        }
    }

    pub fn track_command(&mut self, cmd: &str) -> bool {
        let Some(what) = cmd.strip_prefix("track") else { return false };
        let num = |p: &str| what.strip_prefix(p).and_then(|x| x.parse::<usize>().ok());
        let at = self.tracker.as_ref().map_or(0, |t| t.at);
        match what {
            "" | "-here" => {
                let (r, c) = self.cursor();
                self.track((self.wb.active, r, c));
            }
            "-close" => (self.tracker, self.wb.tracked) = (None, None),
            "-back" if at > 0 => self.track_at(at - 1),
            "-on" => self.track_at(at + 1),
            "-start" => {
                if let Some(n) = self.tracker.as_ref().and_then(|t| t.start).filter(|n| n.sheet < self.wb.sheets.len()) {
                    self.track((n.sheet, n.range.r1, n.range.c1));
                    self.track_follow();
                }
            }
            "-goto" => {
                if let Some(n) = self.tracker.as_ref().and_then(|t| t.trail.get(t.at)).copied() {
                    self.track_go(n);
                }
            }
            "-follow" => {
                self.settings.track_follow = !self.settings.track_follow;
                self.settings.save();
                self.track_follow();
            }
            "-error-go" => {
                if let Some(k) = self.err_help.as_ref().and_then(|e| e.1.as_ref()).and_then(|h| h.origin.as_ref()).map(|o| o.0) {
                    self.track_go(Node::cell(k.0, k.1, k.2));
                }
            }
            "-error-close" => {
                let (r, c) = self.cursor();
                self.err_closed = Some((self.wb.active, r, c));
            }
            _ => {
                if let Some(i) = num("-at:") {
                    self.track_at(i);
                } else if let Some(i) = num("-in:") {
                    self.track_into(i, true);
                } else if let Some(i) = num("-out:") {
                    self.track_into(i, false);
                }
            }
        }
        if !matches!(what, "-close" | "-error-close") {
            self.focus_grid();
        }
        true
    }

    /// The outlines on the sheet for the step the tracker is at.
    pub fn track_boxes(&self) -> Vec<RefBox> {
        let Some(t) = &self.tracker else { return vec![] };
        let si = self.wb.active;
        let mut v: Vec<RefBox> = vec![];
        let mut add = |n: &Node, colour: u32, tint: bool| {
            let g = n.range;
            let range = Range::new(g.r1, g.c1, g.r2.min(tabula::address::MAX_ROWS - 1), g.c2.min(tabula::address::MAX_COLS - 1));
            if n.sheet == si && !v.iter().any(|b| b.range == range) && v.len() < 400 {
                v.push(RefBox { range, series: 0, which: 9, colour: Some(colour), tint });
            }
        };
        let Some(here) = t.trail.get(t.at) else { return vec![] };
        add(here, HERE, true);
        if here.is_cell() {
            t.feeds.iter().filter_map(|l| l.node).for_each(|n| add(&n, FEEDS, true));
        }
        t.uses.iter().filter(|l| !matches!(l.kind, Kind::Chart | Kind::Pivot)).filter_map(|l| l.node).for_each(|n| add(&n, USES, true));
        // the rest of the way
        t.trail.iter().for_each(|n| add(n, WAY, false));
        // the current step on top
        v.reverse();
        v
    }

    fn track_vm(&self, l: &Link, i: usize) -> TrackVM {
        let icon = match l.kind {
            Kind::Input => 0,
            Kind::Formula => 1,
            Kind::Range => 2,
            Kind::Constant => 3,
            Kind::Outside => 4,
            Kind::Chart => 5,
            Kind::Pivot => 6,
        };
        let Some(n) = l.node.filter(|_| !matches!(l.kind, Kind::Chart | Kind::Pivot)) else {
            let about = match l.kind {
                Kind::Constant => "A name that stands for a value",
                Kind::Outside => "In another workbook",
                _ => "Click to go to it",
            };
            return TrackVM { place: l.name.as_str().into(), about: about.into(), icon, index: i as i32, open: l.node.is_some(), ..Default::default() };
        };
        let (value, error) = self.node_value(&n);
        let about = match (l.name.as_str(), trace::label(&self.wb, &n)) {
            ("", b) => b,
            (a, b) if b.is_empty() || b == a => a.to_string(),
            (a, b) => format!("{} · {}", a, b),
        };
        TrackVM { place: self.node_place(&n).into(), about: about.into(), value: value.into(), icon, error, open: true, index: i as i32 }
    }

    /// B5, or Sheet2!B5 when it's on a sheet other than the current step's.
    fn node_place(&self, n: &Node) -> String {
        let here = self.tracker.as_ref().and_then(|t| t.trail.get(t.at)).map(|n| n.sheet);
        if here == Some(n.sheet) { n.range.to_a1() } else { trace::address(&self.wb, n) }
    }

    fn node_value(&self, n: &Node) -> (String, bool) {
        if n.is_cell() {
            let v = self.wb.sheets[n.sheet].value(n.range.r1, n.range.c1);
            let t = self.wb.display(n.sheet, n.range.r1, n.range.c1).text;
            (if v.is_empty() { "(empty)".into() } else { t.replace('\n', " ") }, matches!(v, Value::Error(_)))
        } else {
            let v = trace::filled(&self.wb, n, 20_000);
            let bad = v.iter().any(|k| matches!(self.wb.sheets[k.0].value_ref(k.1, k.2), Some(Value::Error(_))));
            (match v.len() { 0 => "(empty)".into(), 1 => "1 cell".into(), 20_000 => "20,000+ cells".into(), n => format!("{} cells", n) }, bad)
        }
    }

    /// Finds the steps again when the workbook has changed. Comes before the grid is drawn, as
    /// that shows where they are.
    pub fn settle_tracker(&mut self) {
        if self.tracker.is_none() || self.calc.is_some() {
            return;
        }
        if self.tracker.as_ref().is_some_and(|t| t.rev != Some((self.rev as u64, self.wb.sheets.len()))) {
            // where the steps are now
            let mut lost = None;
            if let (Some(k), Some(t)) = (&self.wb.tracked, &mut self.tracker) {
                let (now, start) = k.find(&self.wb);
                let here = now.get(k.at).copied().flatten();
                t.start = start;
                if now.iter().all(|n| n.is_some()) && here.is_some() {
                    (t.trail, t.at) = (now.into_iter().flatten().collect(), k.at);
                } else {
                    lost = Some(here.or(start));
                }
            } else if self.tracker.as_ref().is_some_and(|t| t.rev.is_some()) {
                // another workbook has been opened
                lost = Some(None);
            }
            let t = self.tracker.clone().unwrap();
            let gone = t.trail.iter().any(|n| n.sheet >= self.wb.sheets.len());
            if lost.is_none() && (gone || t.trail.windows(2).any(|w| !trace::joined(&self.wb, &w[0], &w[1]))) {
                lost = Some(if gone { t.start } else { t.trail.get(t.at).copied() }.filter(|n| n.sheet < self.wb.sheets.len()));
            }
            match lost {
                None => self.track_lists(),
                Some(Some(n)) => {
                    self.track((n.sheet, n.range.r1, n.range.c1));
                    if let (Some(s), Some(now)) = (t.start, &mut self.tracker) {
                        now.start = Some(s);
                    }
                    self.track_lists();
                }
                // the cells followed have been deleted
                Some(None) => (self.tracker, self.wb.tracked) = (None, None),
            }
        }
    }

    pub fn show_tracker(&mut self) {
        let ui = self.ui();
        let st = ui.global::<State>();
        st.set_track_open(self.tracker.is_some());
        if self.tracker.is_none() || self.calc.is_some() {
            return;
        }
        self.settle_tracker();
        st.set_track_open(self.tracker.is_some());
        let Some(t) = &self.tracker else { return };
        let crumbs: Vec<CrumbVM> = t
            .trail
            .iter()
            .enumerate()
            .map(|(i, n)| {
                let (value, error) = self.node_value(n);
                let label = trace::label(&self.wb, n);
                CrumbVM { place: trace::address(&self.wb, n).into(), about: if label.is_empty() || error { value } else { label }.into(), here: i == t.at, start: t.start == Some(*n), error, index: i as i32 }
            })
            .collect();
        let Some(n) = t.trail.get(t.at).copied() else { return };
        let (value, error) = self.node_value(&n);
        st.set_track_place(trace::address(&self.wb, &n).into());
        st.set_track_label(trace::label(&self.wb, &n).into());
        st.set_track_value(value.into());
        st.set_track_error(error);
        let cell = self.wb.sheets[n.sheet].get(n.range.r1, n.range.c1).filter(|_| n.is_cell());
        let hidden = self.wb.sheets[n.sheet].protected() && cell.is_some_and(|c| self.wb.style(c.style).hidden);
        st.set_track_formula(
            match cell.and_then(|c| c.formula.as_ref()) {
                Some(_) if hidden => "The formula is hidden, as the sheet is protected".into(),
                Some(f) => format!("={}", f),
                None if !n.is_cell() => "These cells are used together".into(),
                None if t.feeds.is_empty() => "A value that's typed in: this is where the calculation starts".into(),
                None => "Filled in by what's on the left".into(),
            }
            .into(),
        );
        st.set_track_about(t.about.as_str().into());
        st.set_track_at(t.at as i32);
        st.set_track_crumbs(ModelRc::new(VecModel::from(crumbs)));
        let list = |v: &[Link]| ModelRc::new(VecModel::from(v.iter().take(trace::MOST).enumerate().map(|(i, l)| self.track_vm(l, i)).collect::<Vec<_>>()));
        let head = |v: &[Link]| if v.len() > trace::MOST { format!("first {}", trace::MOST) } else { v.len().to_string() };
        st.set_track_feeds(list(&t.feeds));
        st.set_track_uses(list(&t.uses));
        st.set_track_feeds_head(if n.is_cell() { format!("What feeds it ({})", head(&t.feeds)) } else { format!("The cells in it ({})", head(&t.feeds)) }.into());
        st.set_track_uses_head(format!("What uses it ({})", head(&t.uses)).into());
        st.set_track_following(self.settings.track_follow);
        let c = [HERE, FEEDS, USES, WAY].map(rgb);
        (st.set_track_c_here(c[0]), st.set_track_c_feeds(c[1]), st.set_track_c_uses(c[2]), st.set_track_c_way(c[3]));
    }

    // ---- errors explained

    /// The explanation beside the selected cell, when it has an error.
    pub fn render_error_help(&mut self, l: &super::Layout) {
        let ui = self.ui();
        let st = ui.global::<State>();
        let si = self.wb.active;
        let (r, c) = self.cursor();
        let at = (si, r, c);
        if self.err_closed.is_some_and(|k| k != at) {
            self.err_closed = None;
        }
        let cell = self.wb.sheet().merge_at(r, c).unwrap_or(Range::cell(r, c));
        let one = self.sel() == cell && self.sel_areas().len() == 1;
        let seen = l.rows.iter().any(|x| x.0 >= cell.r1 && x.0 <= cell.r2) && l.cols.iter().any(|x| x.0 >= cell.c1 && x.0 <= cell.c2);
        let on = self.settings.error_help && one && seen && self.edit.is_none() && self.calc.is_none() && self.err_closed.is_none() && self.sel_chart.is_none() && matches!(self.drag, Drag::None | Drag::Cells) && matches!(self.wb.sheet().value_ref(r, c), Some(Value::Error(_)));
        if !on {
            st.set_err_show(false);
            return;
        }
        let key = (self.rev as u64, at);
        if self.err_help.as_ref().is_none_or(|e| e.0 != key) {
            self.err_help = Some((key, tabula::errhelp::explain(&self.wb, at)));
        }
        let Some(h) = self.err_help.as_ref().and_then(|e| e.1.clone()) else {
            st.set_err_show(false);
            return;
        };
        let list = |v: &[String]| ModelRc::new(VecModel::from(v.iter().map(SharedString::from).collect::<Vec<_>>()));
        st.set_err_title(format!("{}  {}", h.code, h.title).into());
        st.set_err_meaning(h.meaning.as_str().into());
        st.set_err_causes(list(&h.causes));
        st.set_err_tries(list(&h.tries));
        st.set_err_origin(h.origin.map(|o| o.1).unwrap_or_default().into());
        let (x, y, w, ch) = self.range_rect(l, cell);
        st.set_err_x(x);
        st.set_err_y(y);
        st.set_err_w(w);
        st.set_err_h(ch);
        st.set_err_show(true);
    }
}
