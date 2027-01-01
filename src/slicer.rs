//! Slicers and timelines: panels on a sheet that filter PivotTables, or a table, by clicking.
//!
//! What's filtered belongs to the reports and tables themselves (`Pivot::slices`, and a table's
//! own filter buttons); a slicer shows it and changes it. Slicers that go by the same `cache`
//! name show the same thing, as in Excel's files.

use crate::chart::{Drawing, PathPrim, TextPrim, fit_text, rect_d, text_w};
use crate::io::xlsx_styles::apply_tint;
use crate::numfmt::serial_to_ymd;
use crate::pivot::{self, DateGroup, PField, Pivot, Slice, SourceData};
use crate::pivot_calc::{LabelFilter, Op};
use crate::workbook::{AutoFilter, ColFilter, Workbook};
use std::collections::{HashMap, HashSet};
use std::sync::Arc;

#[derive(Clone, Debug, PartialEq)]
pub struct Slicer {
    /// Its own name, which no other has.
    pub name: String,
    pub cache: String,
    pub caption: String,
    /// The column of the source, as files give it.
    pub field: String,
    pub col: u32,
    pub row: u32,
    /// The place in that cell, and the size, in pixels at 100%.
    pub dx: f32,
    pub dy: f32,
    pub w: f32,
    pub h: f32,
    pub header: bool,
    pub style: String,
    pub locked: bool,
    // ---- a slicer's ----
    pub columns: u32,
    pub item_h: f32,
    /// The first item shown, when they don't all fit.
    pub start: usize,
    pub desc: bool,
    pub empty: Empty,
    // ---- a timeline's ----
    pub dates: Option<Timeline>,
    /// It filters only reports that Tabula can show but not change.
    pub kept: Option<Arc<KeptCache>>,
}

/// How items with nothing under them are shown.
#[derive(Clone, Copy, Debug, Default, PartialEq)]
pub enum Empty {
    /// Pale, after the others.
    #[default]
    Last,
    /// Pale, in their places.
    Pale,
    /// As the others are.
    Same,
    Hidden,
}

impl Empty {
    pub const ALL: [Empty; 4] = [Empty::Last, Empty::Pale, Empty::Same, Empty::Hidden];
}

#[derive(Clone, Debug, PartialEq)]
pub struct Timeline {
    /// 0 years, 1 quarters, 2 months, 3 days.
    pub level: u8,
    /// The first date in view.
    pub from: f64,
    pub label: bool,
    pub levels: bool,
    pub bar: bool,
}

impl Default for Timeline {
    fn default() -> Self {
        Timeline { level: 2, from: 0.0, label: true, levels: true, bar: true }
    }
}

/// What a file has of a slicer on reports Tabula can't change.
#[derive(Clone, Debug, PartialEq)]
pub struct KeptCache {
    pub xml: String,
    pub view: View,
}

#[derive(Clone, Debug, PartialEq)]
pub struct ItemState {
    /// What filters know it by.
    pub key: String,
    pub text: String,
    pub on: bool,
    pub data: bool,
}

/// What a slicer has to show just now.
#[derive(Clone, Debug, Default, PartialEq)]
pub struct View {
    pub items: Vec<ItemState>,
    /// A timeline's selection, both ends included; None for all.
    pub range: Option<(f64, f64)>,
    /// From the start of a year to the end of one, the end not included.
    pub bounds: (f64, f64),
    pub filtered: bool,
}

impl Default for Slicer {
    fn default() -> Self {
        Slicer { name: String::new(), cache: String::new(), caption: String::new(), field: String::new(), col: 0, row: 0, dx: 0.0, dy: 0.0, w: 192.0, h: 255.0, header: true, style: "SlicerStyleLight1".into(), locked: false, columns: 1, item_h: 25.0, start: 0, desc: false, empty: Empty::Last, dates: None, kept: None }
    }
}

/// Sources already read, by where they are.
pub type Sources = HashMap<String, Option<Arc<SourceData>>>;

pub fn source_of(wb: &Workbook, p: &Pivot, read: &mut Sources) -> Option<Arc<SourceData>> {
    read.entry(p.source.to_formula()).or_insert_with(|| pivot::read_source(wb, &p.source).ok().map(Arc::new)).clone()
}

// ---------------------------------------------------------------------------
// What's joined to what
// ---------------------------------------------------------------------------

/// The PivotTables that slicers of this name filter.
pub fn pivots_of(wb: &Workbook, cache: &str) -> Vec<(usize, usize)> {
    wb.sheets.iter().enumerate().flat_map(|(si, s)| s.pivots.iter().enumerate().filter(|(_, p)| p.slices.iter().any(|x| x.cache == cache)).map(move |(pi, _)| (si, pi))).collect()
}

/// The table's column that they filter: sheet, table and column.
pub fn table_of(wb: &Workbook, cache: &str) -> Option<(usize, usize, usize)> {
    wb.sheets.iter().enumerate().find_map(|(si, s)| s.tables.iter().enumerate().find_map(|(ti, t)| t.columns.iter().position(|c| !cache.is_empty() && c.slicer == cache).map(|ci| (si, ti, ci))))
}

/// The dates a timeline has chosen.
pub fn chosen_dates(wb: &Workbook, cache: &str) -> Option<(f64, f64)> {
    pivots_of(wb, cache).into_iter().find_map(|(si, pi)| match wb.sheets[si].pivots[pi].slices.iter().find(|x| x.cache == cache)?.field.label {
        Some(LabelFilter::Date { op: Op::Between, a, b }) => Some((a, b)),
        _ => None,
    })
}

pub fn all(wb: &Workbook) -> impl Iterator<Item = &Slicer> {
    wb.sheets.iter().flat_map(|s| &s.slicers)
}

pub fn any(wb: &Workbook) -> bool {
    all(wb).next().is_some()
}

fn free(stem: &str, taken: &dyn Fn(&str) -> bool, apart: &str) -> String {
    let mut name = stem.to_string();
    let mut k = 1;
    while taken(&name) {
        name = format!("{}{}{}", stem, apart, k);
        k += 1;
    }
    name
}

/// A name for another slicer: Region, Region 1, Region 2.
pub fn free_name(wb: &Workbook, stem: &str) -> String {
    free(stem, &|n| all(wb).any(|s| s.name.eq_ignore_ascii_case(n)), " ")
}

/// The name Excel would give what's behind it: Slicer_Region, Slicer_Region1.
pub fn free_cache(wb: &Workbook, field: &str, dates: bool) -> String {
    let word: String = field.chars().map(|c| if c.is_alphanumeric() || c == '_' || c == '.' { c } else { '_' }).collect();
    let taken = |n: &str| all(wb).any(|s| s.cache.eq_ignore_ascii_case(n)) || wb.names.iter().any(|d| d.name.eq_ignore_ascii_case(n)) || wb.sheets.iter().any(|s| s.pivots.iter().any(|p| p.slices.iter().any(|x| x.cache.eq_ignore_ascii_case(n))));
    free(&format!("{}_{}", if dates { "NativeTimeline" } else { "Slicer" }, word), &taken, "")
}

/// Drops slicers with nothing left to filter, and what reports keep for slicers that have gone.
/// Gives the reports that show something different for it.
pub fn tidy(wb: &mut Workbook) -> Vec<(usize, usize)> {
    let plain = !any(wb) && wb.sheets.iter().all(|s| s.pivots.iter().all(|p| p.slices.is_empty()) && s.tables.iter().all(|t| t.columns.iter().all(|c| c.slicer.is_empty())));
    if plain {
        return vec![];
    }
    let mut joined: HashSet<String> = HashSet::new();
    for s in &wb.sheets {
        joined.extend(s.pivots.iter().flat_map(|p| &p.slices).map(|x| x.cache.clone()));
        joined.extend(s.tables.iter().flat_map(|t| &t.columns).map(|c| c.slicer.clone()));
        joined.extend(s.kept_pivots.iter().flat_map(|k| &k.slicers).cloned());
    }
    for s in wb.sheets.iter_mut() {
        s.slicers.retain(|x| joined.contains(&x.cache));
    }
    let there: HashSet<String> = all(wb).map(|s| s.cache.clone()).collect();
    let mut changed = vec![];
    for (si, s) in wb.sheets.iter_mut().enumerate() {
        for (pi, p) in s.pivots.iter_mut().enumerate() {
            let gone: Vec<Slice> = p.slices.iter().filter(|x| !there.contains(&x.cache)).cloned().collect();
            if gone.is_empty() {
                continue;
            }
            p.slices.retain(|x| there.contains(&x.cache));
            for x in gone {
                changed.extend((x.field.label.is_some() || !x.field.hidden.is_empty() && p.reported(&x.field).is_none()).then_some((si, pi)));
                // the dates a timeline had chosen stay on as the field's own filter
                for f in p.rows.iter_mut().chain(&mut p.cols).filter(|f| x.dates && f.col == x.field.col && f.group == DateGroup::None && f.label.is_none()) {
                    f.label = x.field.label.clone();
                }
            }
        }
        for c in s.tables.iter_mut().flat_map(|t| &mut t.columns).filter(|c| !there.contains(&c.slicer)) {
            c.slicer.clear();
        }
        for k in s.kept_pivots.iter_mut() {
            k.slicers.retain(|x| there.contains(x));
        }
    }
    changed.dedup();
    changed
}

/// A copied sheet's slicers are for its own reports and tables.
pub fn rename_copies(wb: &mut Workbook, si: usize) {
    let mut swaps: HashMap<String, String> = HashMap::new();
    for k in 0..wb.sheets[si].slicers.len() {
        let s = wb.sheets[si].slicers[k].clone();
        // (while its name is blank, it's not taken by itself)
        wb.sheets[si].slicers[k].name.clear();
        let name = free_name(wb, &s.name);
        let here = wb.sheets[si].pivots.iter().any(|p| p.slices.iter().any(|x| x.cache == s.cache)) || wb.sheets[si].tables.iter().any(|t| t.columns.iter().any(|c| c.slicer == s.cache));
        let cache = match swaps.get(&s.cache) {
            Some(c) => c.clone(),
            None if here => {
                let c = free_cache(wb, &s.field, s.dates.is_some());
                swaps.insert(s.cache.clone(), c.clone());
                c
            }
            None => s.cache.clone(),
        };
        let x = &mut wb.sheets[si].slicers[k];
        x.name = name;
        x.cache = cache;
    }
    let sh = &mut wb.sheets[si];
    for x in sh.pivots.iter_mut().flat_map(|p| &mut p.slices) {
        if let Some(c) = swaps.get(&x.cache) {
            x.cache = c.clone();
        }
    }
    for c in sh.tables.iter_mut().flat_map(|t| &mut t.columns).filter(|c| !c.slicer.is_empty()) {
        c.slicer = swaps.get(&c.slicer).cloned().unwrap_or_default();
    }
}

/// The fields of a report that a slicer could be for (or a timeline), as they'd be in it.
pub fn choices(p: &Pivot, src: &SourceData, dates: bool) -> Vec<PField> {
    let mut out = vec![];
    for (i, h) in src.headers.iter().enumerate() {
        let col = i as u32;
        if dates {
            if src.is_date(col) {
                out.push(PField { col, name: h.clone(), ..Default::default() });
            }
            continue;
        }
        // a column that's in groups or ranges goes by those
        let used: Vec<&PField> = p.rows.iter().chain(&p.cols).chain(&p.filters).filter(|f| f.col == col).collect();
        if used.is_empty() {
            out.push(PField { col, name: h.clone(), ..Default::default() });
        }
        out.extend(used.into_iter().filter(|f| f.group != DateGroup::YearMonths).map(|f| PField { col, name: f.name.clone(), group: f.group, bands: f.bands, names: f.names.clone(), hidden: f.hidden.clone(), ..Default::default() }));
    }
    if !dates {
        out.extend(p.hands.iter().enumerate().map(|(k, h)| PField { col: pivot::HAND + k as u32, name: h.name.clone(), ..Default::default() }));
    }
    out
}

/// Joins a report to a slicer, which then filters it as it does the others.
pub fn join(wb: &mut Workbook, si: usize, pi: usize, s: &Slicer, field: PField) {
    let like = pivots_of(wb, &s.cache).first().and_then(|(a, b)| wb.sheets[*a].pivots[*b].slices.iter().find(|x| x.cache == s.cache)).cloned();
    let p = &mut wb.sheets[si].pivots[pi];
    if p.slices.iter().any(|x| x.cache == s.cache) {
        return;
    }
    let dates = s.dates.is_some();
    let on = p.reported(&field).is_some();
    let mut x = Slice { cache: s.cache.clone(), field, dates, on };
    if let Some(l) = like {
        x.field.hidden = l.field.hidden;
        x.field.label = l.field.label;
        // (as one that wasn't in the report, so that it brings what it hides)
        x.on = false;
    } else if let Some(f) = p.reported(&x.field).filter(|f| f.group == DateGroup::None && dates).cloned() {
        // dates the field already filters between are the timeline's from now on
        if let Some(LabelFilter::Date { op: Op::Between, .. }) = f.label {
            x.field.label = f.label;
        }
    }
    p.slices.push(x);
    take_label(p, &s.cache);
    p.settle_slices();
}

/// A timeline's dates take the place of its field's own filter by date.
fn take_label(p: &mut Pivot, cache: &str) {
    let Some(x) = p.slices.iter().find(|x| x.cache == cache && x.dates && x.field.label.is_some()).cloned() else { return };
    for f in p.rows.iter_mut().chain(&mut p.cols).filter(|f| f.col == x.field.col && f.group == DateGroup::None) {
        f.label = None;
    }
}

/// Reports with the same source as those a slicer filters, which could be joined to it, and
/// whether they are.
pub fn joinable(wb: &Workbook, s: &Slicer) -> Vec<(usize, usize, bool)> {
    let Some((a, b)) = pivots_of(wb, &s.cache).first().copied() else { return vec![] };
    let first = &wb.sheets[a].pivots[b];
    let Some(f) = first.slices.iter().find(|x| x.cache == s.cache).map(|x| x.field.clone()) else { return vec![] };
    let mut out = vec![];
    for (si, sh) in wb.sheets.iter().enumerate() {
        for (pi, p) in sh.pivots.iter().enumerate() {
            let joined = p.slices.iter().any(|x| x.cache == s.cache);
            // groups made by hand are each report's own
            if joined || p.source == first.source && f.col < pivot::HAND {
                out.push((si, pi, joined));
            }
        }
    }
    out
}

// ---------------------------------------------------------------------------
// What they show and do
// ---------------------------------------------------------------------------

pub fn view(wb: &Workbook, s: &Slicer, read: &mut Sources) -> View {
    if let Some(k) = &s.kept {
        return k.view.clone();
    }
    let joined = pivots_of(wb, &s.cache);
    let mut out = View::default();
    if s.dates.is_some() {
        let (mut lo, mut hi) = (f64::INFINITY, f64::NEG_INFINITY);
        for (si, pi) in joined {
            let p = &wb.sheets[si].pivots[pi];
            let (Some(src), Some(x)) = (source_of(wb, p, read), p.slices.iter().find(|x| x.cache == s.cache)) else { continue };
            for v in src.records.iter().filter_map(|r| r.get(x.field.col as usize)?.0.as_number_opt()) {
                lo = lo.min(v.floor());
                hi = hi.max(v.floor());
            }
            if let Some(LabelFilter::Date { op: Op::Between, a, b }) = x.field.label {
                out.range = Some((a, b));
            }
        }
        if lo <= hi && lo >= 61.0 && hi < 2_958_000.0 {
            out.bounds = (start_of(0, index_of(0, lo)), start_of(0, index_of(0, hi) + 1));
        }
        out.filtered = out.range.is_some();
        return out;
    }
    let mut items: Vec<ItemState> = vec![];
    if let Some((si, ti, ci)) = table_of(wb, &s.cache) {
        items = table_items(wb, si, ti, ci);
    }
    let mut at: HashMap<String, usize> = HashMap::new();
    for (si, pi) in joined {
        let p = &wb.sheets[si].pivots[pi];
        let (Some(src), Some(x)) = (source_of(wb, p, read), p.slices.iter().find(|x| x.cache == s.cache)) else { continue };
        let has = p.slice_has(&src, &s.cache);
        let field = p.reported(&x.field).map_or_else(|| x.field.clone(), |f| PField { hidden: f.hidden.clone(), names: f.names.clone(), bands: f.bands, ..x.field.clone() });
        for l in pivot::field_items(p, &src, &field) {
            match at.get(&l) {
                Some(i) => items[*i].data |= has.contains(&l),
                None => {
                    at.insert(l.clone(), items.len());
                    items.push(ItemState { text: field.caption(&l).to_string(), on: !field.hidden.contains(&l), data: has.contains(&l), key: l });
                }
            }
        }
    }
    out.filtered = items.iter().any(|i| !i.on);
    if s.desc {
        items.reverse();
    }
    match s.empty {
        Empty::Last => items.sort_by_key(|i| !i.data),
        Empty::Same => items.iter_mut().for_each(|i| i.data = true),
        Empty::Hidden => items.retain(|i| i.data),
        Empty::Pale => {}
    }
    out.items = items;
    out
}

fn table_items(wb: &Workbook, si: usize, ti: usize, ci: usize) -> Vec<ItemState> {
    let sh = &wb.sheets[si];
    let t = &sh.tables[ti];
    let data = t.data();
    let col = t.range.c1 + ci as u32;
    let filters = t.filter.as_ref().map(|f| &f.filters);
    let own = filters.and_then(|f| f.get(&col));
    let mut at: HashMap<String, usize> = HashMap::new();
    let mut out: Vec<(pivot::SortKey, ItemState)> = vec![];
    if data.r2 < data.r1 {
        return vec![];
    }
    for r in data.r1..=data.r2 {
        let key = crate::ops::filter_key(wb, si, r, col);
        let i = *at.entry(key.clone()).or_insert_with(|| {
            let shown = wb.display(si, r, col).text;
            let (label, order) = pivot::item_of(&sh.value(r, col), &shown, DateGroup::None, false);
            let on = own.is_none_or(|f| crate::ops::filter_passes(wb, si, r, col, f));
            out.push((order, ItemState { text: label, on, data: false, key }));
            out.len() - 1
        });
        if !out[i].1.data {
            out[i].1.data = filters.is_none_or(|f| f.iter().all(|(c, x)| *c == col || crate::ops::filter_passes(wb, si, r, *c, x)));
        }
    }
    out.sort_by(|a, b| pivot::cmp_key(&a.0, &b.0));
    out.into_iter().map(|x| x.1).collect()
}

/// Shows only these items (all of them when none are given). `v` is what the slicer has now.
/// Gives the reports to work out again.
pub fn choose(wb: &mut Workbook, s: &Slicer, v: &View, on: &HashSet<String>) -> Vec<(usize, usize)> {
    let mut hidden: HashSet<String> = v.items.iter().filter(|i| !on.contains(&i.key)).map(|i| i.key.clone()).collect();
    let every = on.is_empty() || hidden.is_empty();
    if every {
        hidden.clear();
    }
    if let Some((si, ti, ci)) = table_of(wb, &s.cache) {
        let t = &mut wb.sheets[si].tables[ti];
        let col = t.range.c1 + ci as u32;
        if t.header || t.filter.is_some() {
            let range = t.without_totals();
            let f = t.filter.get_or_insert_with(|| AutoFilter { range, filters: HashMap::new() });
            if every { f.filters.remove(&col) } else { f.filters.insert(col, ColFilter::Values(on.clone())) };
        }
        crate::ops::apply_filters(wb, si);
    }
    let joined = pivots_of(wb, &s.cache);
    let mut read = Sources::new();
    for (si, pi) in &joined {
        // items that aren't listed, for having nothing under them, go with those not chosen
        let p = &wb.sheets[*si].pivots[*pi];
        let mut hidden = hidden.clone();
        if let (false, Some(src), Some(x)) = (every, source_of(wb, p, &mut read), p.slices.iter().find(|x| x.cache == s.cache)) {
            hidden.extend(pivot::field_items(p, &src, &x.field).into_iter().filter(|l| !on.contains(l)));
        }
        let p = &mut wb.sheets[*si].pivots[*pi];
        for x in p.slices.iter_mut().filter(|x| x.cache == s.cache) {
            x.field.hidden = hidden.clone();
            x.on = false;
        }
        // with nothing hidden there's nothing for it to bring to the report
        let Some(f) = p.slices.iter().find(|x| x.cache == s.cache).map(|x| x.field.clone()) else { continue };
        for r in p.rows.iter_mut().chain(&mut p.cols).chain(&mut p.filters).filter(|r| r.col == f.col && r.group == f.group) {
            r.hidden = hidden.clone();
        }
        p.settle_slices();
    }
    joined
}

/// Moves a timeline's selection; None takes it away.
pub fn choose_dates(wb: &mut Workbook, s: &Slicer, range: Option<(f64, f64)>) -> Vec<(usize, usize)> {
    let joined = pivots_of(wb, &s.cache);
    for (si, pi) in &joined {
        let p = &mut wb.sheets[*si].pivots[*pi];
        for x in p.slices.iter_mut().filter(|x| x.cache == s.cache) {
            x.field.label = range.map(|(a, b)| LabelFilter::Date { op: Op::Between, a, b });
        }
        take_label(p, &s.cache);
    }
    joined
}

// ---------------------------------------------------------------------------
// Spans of time
// ---------------------------------------------------------------------------

pub const LEVELS: [&str; 4] = ["YEARS", "QUARTERS", "MONTHS", "DAYS"];
const MONTHS: [&str; 12] = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];

/// The number of the year, quarter, month or day that a date is in.
pub fn index_of(level: u8, date: f64) -> i64 {
    let (y, m, _) = serial_to_ymd(date.floor()).unwrap_or((1900, 1, 1));
    let (y, m) = (y as i64, m as i64 - 1);
    match level {
        0 => y,
        1 => y * 4 + m / 3,
        2 => y * 12 + m,
        _ => date.floor() as i64,
    }
}

/// The first day of the year, quarter, month or day of that number.
pub fn start_of(level: u8, i: i64) -> f64 {
    let (y, m) = match level {
        0 => (i, 0),
        1 => (i.div_euclid(4), i.rem_euclid(4) * 3),
        2 => (i.div_euclid(12), i.rem_euclid(12)),
        _ => return i as f64,
    };
    chrono::NaiveDate::from_ymd_opt(y as i32, m as u32 + 1, 1).and_then(|d| Some((d - chrono::NaiveDate::from_ymd_opt(1899, 12, 30)?).num_days() as f64)).unwrap_or(0.0)
}

/// The level whose spans the selection is made of, no broader than the one given.
pub fn level_of(range: (f64, f64), level: u8) -> u8 {
    (level..3).find(|l| start_of(*l, index_of(*l, range.0)) == range.0 && start_of(*l, index_of(*l, range.1) + 1) == range.1 + 1.0).unwrap_or(3)
}

/// The selection in words, such as Jan - Mar 2024.
pub fn range_text(range: (f64, f64), level: u8) -> String {
    let level = level_of(range, level);
    let (a, b) = (serial_to_ymd(range.0).unwrap_or((1900, 1, 1)), serial_to_ymd(range.1).unwrap_or((1900, 1, 1)));
    // each end as its own part and what it shares with the other
    let parts = |d: (i32, u32, u32)| -> (String, String) {
        match level {
            0 => (d.0.to_string(), String::new()),
            1 => (format!("Q{}", (d.1 - 1) / 3 + 1), d.0.to_string()),
            2 => (MONTHS[d.1 as usize - 1].into(), d.0.to_string()),
            _ => (d.2.to_string(), format!("{} {}", MONTHS[d.1 as usize - 1], d.0)),
        }
    };
    let ((x, p), (y, q)) = (parts(a), parts(b));
    let both = |x: &str, p: &str| format!("{} {}", x, p).trim().to_string();
    match (x == y && p == q, p == q) {
        (true, _) => both(&x, &p),
        (_, true) => both(&format!("{} - {}", x, y), &p),
        _ => format!("{} - {}", both(&x, &p), both(&y, &q)),
    }
}

// ---------------------------------------------------------------------------
// Drawing
// ---------------------------------------------------------------------------

/// The parts that can be clicked.
#[derive(Clone, Copy, Debug, PartialEq)]
pub enum Zone {
    Item(usize),
    Multi,
    Clear,
    Up,
    Down,
    /// The rest of a scroll bar.
    Track,
    /// A year, quarter, month or day, by number.
    Span(i64),
    /// The ends of a timeline's selection.
    From,
    To,
    Level,
}

pub type Zones = Vec<(Zone, [f32; 4])>;

pub fn hit(zones: &Zones, x: f32, y: f32) -> Option<Zone> {
    zones.iter().rev().find(|(_, r)| x >= r[0] && x < r[0] + r[2] && y >= r[1] && y < r[1] + r[3]).map(|z| z.0)
}

struct Look {
    line: u32,
    head: u32,
    rule: u32,
    /// Fill, edge and text of items chosen, not chosen, and the same with no data.
    on: (u32, u32, u32),
    off: (u32, u32, u32),
    on_pale: (u32, u32, u32),
    off_pale: (u32, u32, u32),
    accent: u32,
}

/// Excel's own styles; anything else looks like the usual one.
fn look(wb: &Workbook, style: &str) -> Look {
    let theme = wb.theme_colours();
    let at = |k: usize| theme.get(k).copied().unwrap_or(0x4472C4);
    let digits = style.trim_start_matches(|c: char| !c.is_ascii_digit());
    let n = digits.parse::<usize>().unwrap_or(1).clamp(1, 6);
    let other = style.contains("Other");
    let accent = if other { apply_tint(at(0), -0.5) } else { at(3 + n) };
    let (white, dark) = (0xFFFFFF, 0x000000);
    let grey = 0x959595;
    let pale = (0xFFFFFF, 0xE0E0E0, grey);
    let t = |x: f64| apply_tint(accent, x);
    if style.contains("Dark") {
        Look { line: accent, head: dark, rule: accent, on: (accent, accent, white), off: (t(0.8), t(0.6), dark), on_pale: (t(0.4), t(0.4), white), off_pale: pale, accent }
    } else {
        Look { line: if other { 0xBFBFBF } else { t(0.4) }, head: dark, rule: t(0.4), on: (t(0.6), t(0.4), dark), off: (0xFFFFFF, 0xCCCCCC, dark), on_pale: (t(0.8), t(0.6), grey), off_pale: pale, accent }
    }
}

/// The styles to choose from, by name, for slicers or timelines.
pub fn styles(dates: bool) -> Vec<(String, String)> {
    let stem = if dates { "TimeSlicerStyle" } else { "SlicerStyle" };
    let mut v: Vec<(String, String)> = [("Light", 6), ("Dark", 6)].iter().flat_map(|(f, n)| (1..=*n).map(move |i| (format!("{}{}{}", stem, f, i), format!("{} {}", f, i)))).collect();
    if !dates {
        v.extend((1..=2).map(|i| (format!("SlicerStyleOther{}", i), format!("Other {}", i))));
    }
    v
}

/// The fill and edge that show a style in a menu.
pub fn swatch(wb: &Workbook, style: &str) -> (u32, u32) {
    let l = look(wb, style);
    (l.on.0, l.on.1)
}

struct Pen {
    d: Drawing,
    z: f32,
}

impl Pen {
    fn rect(&mut self, r: [f32; 4], fill: Option<u32>, stroke: Option<u32>) {
        self.d.paths.push(PathPrim { d: rect_d(r[0], r[1], r[2], r[3]), fill, stroke, width: if stroke.is_some() { 1.0 } else { 0.0 } });
    }
    fn path(&mut self, d: String, fill: Option<u32>, stroke: Option<u32>, width: f32) {
        self.d.paths.push(PathPrim { d, fill, stroke, width });
    }
    fn text(&mut self, r: [f32; 4], s: &str, size: f32, color: u32, bold: bool, align: u8) {
        let size = size * self.z;
        self.d.texts.push(TextPrim { x: r[0], y: r[1], w: r[2], h: r[3], text: fit_text(s, size, r[2] + 2.0), size, color, bold, align, rotate: 0.0, wrap: false });
    }
    fn arrow(&mut self, r: [f32; 4], dir: u8, color: u32) {
        let (cx, cy, s) = (r[0] + r[2] / 2.0, r[1] + r[3] / 2.0, 3.0 * self.z);
        let p = match dir {
            0 => [(cx - s, cy + s * 0.6), (cx, cy - s * 0.7), (cx + s, cy + s * 0.6)],
            1 => [(cx - s, cy - s * 0.6), (cx, cy + s * 0.7), (cx + s, cy - s * 0.6)],
            2 => [(cx + s * 0.6, cy - s), (cx - s * 0.7, cy), (cx + s * 0.6, cy + s)],
            _ => [(cx - s * 0.6, cy - s), (cx + s * 0.7, cy), (cx - s * 0.6, cy + s)],
        };
        self.path(format!("M {:.1} {:.1} L {:.1} {:.1} L {:.1} {:.1} Z", p[0].0, p[0].1, p[1].0, p[1].1, p[2].0, p[2].1), Some(color), None, 0.0);
    }
    /// A funnel with a cross, for taking the filter away.
    fn funnel(&mut self, r: [f32; 4], on: bool) {
        let (x, y, k) = (r[0] + r[2] / 2.0 - 7.0 * self.z, r[1] + r[3] / 2.0 - 7.0 * self.z, self.z);
        let c = if on { 0x444444 } else { 0xBDBDBD };
        let p = |a: f32, b: f32| format!("{:.1} {:.1}", x + a * k, y + b * k);
        self.path(format!("M {} L {} L {} L {} L {} L {} Z", p(0.5, 1.0), p(11.5, 1.0), p(7.2, 6.5), p(7.2, 12.5), p(4.8, 10.5), p(4.8, 6.5)), Some(if on { 0xE8E8E8 } else { 0xF7F7F7 }), Some(c), 1.0 * k);
        let red = if on { 0xD13438 } else { 0xBDBDBD };
        self.path(format!("M {} L {} M {} L {}", p(9.0, 8.5), p(13.5, 13.0), p(13.5, 8.5), p(9.0, 13.0)), None, Some(red), 1.6 * k);
    }
    /// A short list with ticks, for choosing several.
    fn ticks(&mut self, r: [f32; 4], on: bool) {
        if on {
            self.rect(r, Some(0xFFE8A6), Some(0xE0B84C));
        }
        let (x, y, k) = (r[0] + r[2] / 2.0 - 7.0 * self.z, r[1] + r[3] / 2.0 - 7.0 * self.z, self.z);
        let p = |a: f32, b: f32| format!("{:.1} {:.1}", x + a * k, y + b * k);
        for i in 0..3 {
            let o = i as f32 * 4.6 + 0.5;
            self.path(format!("M {} L {} L {}", p(0.5, o + 1.8), p(1.9, o + 3.2), p(4.2, o + 0.4)), None, Some(0x217346), 1.3 * k);
            self.path(format!("M {} L {}", p(6.2, o + 2.0), p(13.5, o + 2.0)), None, Some(0x555555), 1.3 * k);
        }
    }
}

/// How many lines of items there are, and how many there's room for.
pub fn lines(s: &Slicer, items: usize) -> (usize, usize) {
    let top = if s.header { 34.0 } else { 8.0 };
    let all = items.div_ceil(s.columns.max(1) as usize);
    (all, (((s.h - top - 6.0) / (s.item_h + 2.0)).floor() as usize).max(1))
}

/// How many spans a timeline has room for, and how wide each is, at 100%.
pub fn spans(s: &Slicer) -> (i64, f32) {
    let w = match s.dates.as_ref().map_or(2, |t| t.level) {
        0 => 58.0,
        1 => 46.0,
        2 => 36.0,
        _ => 26.0,
    };
    let room = (s.w - 20.0).max(w);
    let n = (room / w).floor().max(1.0);
    (n as i64, room / n)
}

/// The first span in view: where it was left, as long as that leaves none of the room empty.
pub fn first_span(s: &Slicer, v: &View) -> i64 {
    let t = s.dates.clone().unwrap_or_default();
    let (a, b) = (index_of(t.level, v.bounds.0), index_of(t.level, v.bounds.1));
    let n = spans(s).0;
    index_of(t.level, t.from.max(v.bounds.0)).min(b - n).max(a)
}

/// Draws one at a zoom, with the places that can be clicked. `multi` is the state of its
/// button for choosing several.
pub fn draw(wb: &Workbook, s: &Slicer, v: &View, z: f32, multi: bool) -> (Drawing, Zones) {
    let (w, h) = (s.w * z, s.h * z);
    let l = look(wb, &s.style);
    let mut p = Pen { d: Drawing::default(), z };
    let mut zones: Zones = vec![];
    p.rect([0.5, 0.5, w - 1.0, h - 1.0], Some(0xFFFFFF), Some(l.line));
    if s.header {
        let clear = [w - 28.0 * z, 4.0 * z, 23.0 * z, 23.0 * z];
        let mut right = clear[0];
        p.funnel(clear, v.filtered);
        zones.push((Zone::Clear, clear));
        if s.dates.is_none() {
            let m = [w - 53.0 * z, 4.0 * z, 23.0 * z, 23.0 * z];
            p.ticks(m, multi);
            zones.push((Zone::Multi, m));
            right = m[0];
        }
        p.text([9.0 * z, 3.0 * z, right - 12.0 * z, 25.0 * z], &s.caption, 14.67, l.head, true, 0);
        if s.dates.is_none() {
            p.path(format!("M {:.1} {:.1} L {:.1} {:.1}", 6.0 * z, 30.0 * z, w - 6.0 * z, 30.0 * z), None, Some(l.rule), 1.0);
        }
    }
    let gone = "What this filters isn't available";
    if s.dates.is_some() {
        if v.bounds.1 <= v.bounds.0 {
            p.text([9.0 * z, 34.0 * z, w - 18.0 * z, 22.0 * z], gone, 13.0, 0x767676, false, 0);
        } else {
            timeline(&mut p, s, v, &l, &mut zones);
        }
        return (p.d, zones);
    }
    if v.items.is_empty() {
        p.text([9.0 * z, 34.0 * z, w - 18.0 * z, 22.0 * z], gone, 13.0, 0x767676, false, 0);
        return (p.d, zones);
    }
    let top = if s.header { 34.0 * z } else { 8.0 * z };
    let (all, room) = lines(s, v.items.len());
    let bar = all > room;
    let first = s.start.min(all.saturating_sub(room));
    let cols = s.columns.max(1) as usize;
    let width = w - 14.0 * z - if bar { 15.0 * z } else { 0.0 };
    let step = (width + 2.0 * z) / cols as f32;
    let tall = s.item_h * z;
    for (k, i) in v.items.iter().enumerate().skip(first * cols).take(room * cols) {
        let r = [7.0 * z + (k % cols) as f32 * step, top + (k / cols - first) as f32 * (tall + 2.0 * z), (step - 2.0 * z).max(2.0), tall];
        let c = match (i.on, i.data) {
            (true, true) => l.on,
            (false, true) => l.off,
            (true, false) => l.on_pale,
            _ => l.off_pale,
        };
        p.rect(r, Some(c.0), Some(c.1));
        p.text([r[0] + 5.0 * z, r[1], r[2] - 8.0 * z, r[3]], &i.text, 14.67_f32.min(s.item_h * 0.75), c.2, false, 0);
        zones.push((Zone::Item(k), [r[0], r[1], r[2] + 2.0 * z, r[3] + 2.0 * z]));
    }
    if bar {
        let r = [w - 19.0 * z, top, 13.0 * z, h - top - 7.0 * z];
        let a = 13.0 * z;
        p.rect(r, Some(0xF3F3F3), None);
        let track = (r[3] - 2.0 * a).max(1.0);
        let thumb = (track * room as f32 / all as f32).max(12.0 * z).min(track);
        let y = r[1] + a + (track - thumb) * first as f32 / (all - room) as f32;
        p.rect([r[0] + 2.0 * z, y, r[2] - 4.0 * z, thumb], Some(0xC1C1C1), None);
        let (up, down) = ([r[0], r[1], r[2], a], [r[0], r[1] + r[3] - a, r[2], a]);
        p.arrow(up, 0, 0x606060);
        p.arrow(down, 1, 0x606060);
        zones.extend([(Zone::Track, r), (Zone::Up, up), (Zone::Down, down)]);
    }
    (p.d, zones)
}

fn timeline(p: &mut Pen, s: &Slicer, v: &View, l: &Look, zones: &mut Zones) {
    let z = p.z;
    let t = s.dates.clone().unwrap_or_default();
    let (w, h) = (s.w * z, s.h * z);
    let (n, cw) = spans(s);
    let cw = cw * z;
    let first = first_span(s, v);
    let last = index_of(t.level, v.bounds.1);
    let mut y = if s.header { 30.0 * z } else { 6.0 * z };
    if t.label || t.levels {
        let r = [w - 98.0 * z, y, 88.0 * z, 18.0 * z];
        if t.label {
            let text = v.range.map_or("All Periods".into(), |r| range_text(r, t.level));
            p.text([10.0 * z, y, if t.levels { w - 112.0 * z } else { w - 20.0 * z }, 18.0 * z], &text, 13.0, 0x404040, false, 0);
        }
        if t.levels {
            p.text([r[0], y, r[2] - 13.0 * z, r[3]], LEVELS[t.level.min(3) as usize], 12.0, l.accent, false, 2);
            p.arrow([w - 21.0 * z, y, 12.0 * z, r[3]], 1, l.accent);
            zones.push((Zone::Level, r));
        }
        y += 20.0 * z;
    }
    // the broader spans above: years, or months above days
    let above = |i: i64| -> i64 {
        match t.level {
            3 => index_of(2, i as f64),
            k => index_of(0, start_of(k, i)),
        }
    };
    if t.level > 0 {
        let mut k = 0;
        while k < n && first + k < last {
            let a = above(first + k);
            let run = (k..n).take_while(|j| first + j < last && above(first + j) == a).count() as i64;
            let text = if t.level == 3 { format!("{} {}", MONTHS[a.rem_euclid(12) as usize], a.div_euclid(12)) } else { a.to_string() };
            let x = 10.0 * z + k as f32 * cw;
            // cut short where the next begins
            if text_w(&text, 11.0 * z) <= run as f32 * cw + 2.0 * z {
                p.text([x + 1.0 * z, y, run as f32 * cw, 15.0 * z], &text, 11.0, 0x595959, false, 0);
            }
            k += run.max(1);
        }
    }
    y += 15.0 * z;
    let bar = t.bar;
    let foot = if bar { 22.0 * z } else { 8.0 * z };
    let tall = (h - y - 15.0 * z - foot).clamp(8.0 * z, 40.0 * z);
    let picked = v.range.unwrap_or((v.bounds.0, v.bounds.1 - 1.0));
    for k in 0..n {
        let i = first + k;
        if i >= last {
            break;
        }
        let (a, b) = (start_of(t.level, i), start_of(t.level, i + 1));
        let x = 10.0 * z + k as f32 * cw;
        let text = match t.level {
            0 => i.to_string(),
            1 => format!("Q{}", i.rem_euclid(4) + 1),
            2 => MONTHS[i.rem_euclid(12) as usize].to_uppercase(),
            _ => serial_to_ymd(a).map_or(String::new(), |d| d.2.to_string()),
        };
        p.text([x, y, cw, 15.0 * z], &text, 11.0, 0x404040, false, 1);
        let r = [x + 0.5, y + 15.0 * z, cw - 1.0, tall];
        p.rect(r, Some(0xE4E4E4), None);
        // only as much of it as is chosen
        let (from, to) = (picked.0.max(a), (picked.1 + 1.0).min(b));
        if to > from {
            let at = |d: f64| x + cw * ((d - a) / (b - a)) as f32;
            let whole = [at(from) + 0.5, r[1], at(to) - at(from) - 1.0, tall];
            p.rect(whole, Some(if v.range.is_some() { l.accent } else { apply_tint(l.accent, 0.4) }), None);
        }
        zones.push((Zone::Span(i), [x, y, cw, 15.0 * z + tall]));
        if v.range.is_some() {
            let grip = 7.0 * z;
            for (d, z1, side) in [(picked.0, Zone::From, 0.0), (picked.1 + 1.0, Zone::To, 1.0)] {
                let inside = if side == 0.0 { d >= a && d < b } else { d > a && d <= b };
                if inside {
                    let e = x + cw * ((d - a) / (b - a)) as f32;
                    let g = [e - grip * side - grip * (1.0 - side) * 0.3 + if side == 1.0 { grip * 0.3 } else { 0.0 }, r[1], grip, tall];
                    p.path(format!("M {0:.1} {1:.1} L {0:.1} {2:.1}", e + if side == 0.0 { 2.5 * z } else { -2.5 * z }, r[1] + tall * 0.25, r[1] + tall * 0.75), None, Some(0xFFFFFF), 1.5 * z);
                    zones.push((z1, g));
                }
            }
        }
    }
    if bar {
        let r = [10.0 * z, h - 17.0 * z, w - 20.0 * z, 12.0 * z];
        let a = 12.0 * z;
        let start = index_of(t.level, v.bounds.0);
        let all = (last - start).max(1);
        p.rect(r, Some(0xF3F3F3), None);
        if all > n {
            let track = (r[2] - 2.0 * a).max(1.0);
            let thumb = (track * n as f32 / all as f32).max(14.0 * z).min(track);
            p.rect([r[0] + a + (track - thumb) * (first - start) as f32 / (all - n) as f32, r[1] + 2.0 * z, thumb, r[3] - 4.0 * z], Some(0xC1C1C1), None);
        }
        let (back, on) = ([r[0], r[1], a, r[3]], [r[0] + r[2] - a, r[1], a, r[3]]);
        p.arrow(back, 2, if first > start { 0x606060 } else { 0xC8C8C8 });
        p.arrow(on, 3, if first + n < last { 0x606060 } else { 0xC8C8C8 });
        zones.extend([(Zone::Track, r), (Zone::Up, back), (Zone::Down, on)]);
    }
}

// ---------------------------------------------------------------------------
// As text, for the files that have no place for them
// ---------------------------------------------------------------------------

fn esc(s: &str) -> String {
    s.chars().map(|c| if matches!(c, '%' | ',' | '\n' | '\r') { format!("%{:02X}", c as u32) } else { c.to_string() }).collect()
}

fn unesc(s: &str) -> String {
    ["%2C", "%0A", "%0D", "%25"].iter().zip([",", "\n", "\r", "%"]).fold(s.to_string(), |s, (a, b)| s.replace(a, b))
}

/// One line: the sheet, the table and column it filters if it's a table's, and the rest.
pub fn to_string(wb: &Workbook, sheet: &str, s: &Slicer) -> String {
    let table = table_of(wb, &s.cache).map(|(a, b, c)| (wb.sheets[a].tables[b].name.clone(), c.to_string())).unwrap_or_default();
    let t = s.dates.as_ref().map(|t| format!("{} {} {}{}{}", t.level, t.from, t.label as u8, t.levels as u8, t.bar as u8)).unwrap_or_default();
    let place = [s.dx, s.dy, s.w, s.h, s.item_h].map(|x| x.to_string());
    let v = [sheet, &table.0, &table.1, &s.name, &s.cache, &s.caption, &s.field, &s.col.to_string(), &s.row.to_string(), &place[0], &place[1], &place[2], &place[3], &place[4], &format!("{}{}{}", s.header as u8, s.locked as u8, s.desc as u8), &s.style, &s.columns.to_string(), &s.start.to_string(), &Empty::ALL.iter().position(|e| *e == s.empty).unwrap_or(0).to_string(), &t].map(esc);
    v.join(",")
}

/// Puts back those that `to_string` made, unless they're there already.
pub fn restore(wb: &mut Workbook, text: &str) {
    for line in text.lines() {
        let v: Vec<String> = line.split(',').map(unesc).collect();
        if v.len() < 20 {
            continue;
        }
        let Some(si) = wb.sheet_index(&v[0]) else { continue };
        if all(wb).any(|s| s.name == v[3]) {
            continue;
        }
        let num = |i: usize| v[i].parse::<f32>().unwrap_or(0.0);
        let flag = |i: usize, k: usize| v[i].as_bytes().get(k) == Some(&b'1');
        let t: Vec<&str> = v[19].split(' ').collect();
        let s = Slicer {
            name: v[3].clone(),
            cache: v[4].clone(),
            caption: v[5].clone(),
            field: v[6].clone(),
            col: num(7) as u32,
            row: num(8) as u32,
            dx: num(9),
            dy: num(10),
            w: num(11).max(40.0),
            h: num(12).max(30.0),
            item_h: num(13).max(8.0),
            header: flag(14, 0),
            locked: flag(14, 1),
            desc: flag(14, 2),
            style: v[15].clone(),
            columns: (num(16) as u32).max(1),
            start: num(17) as usize,
            empty: Empty::ALL.get(num(18) as usize).copied().unwrap_or_default(),
            dates: (t.len() == 3).then(|| {
                let on = |k: usize| t[2].as_bytes().get(k) == Some(&b'1');
                Timeline { level: t[0].parse::<u8>().unwrap_or(2).min(3), from: t[1].parse().unwrap_or(0.0), label: on(0), levels: on(1), bar: on(2) }
            }),
            kept: None,
        };
        if let (Some((a, b)), Ok(c)) = (crate::tables::find(wb, &v[1]).filter(|_| !v[1].is_empty()), v[2].parse::<usize>()) {
            if let Some(c) = wb.sheets[a].tables[b].columns.get_mut(c) {
                c.slicer = s.cache.clone();
            }
        }
        wb.sheets[si].slicers.push(s);
    }
    tidy(wb);
}
