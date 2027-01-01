//! PivotTable filters and calculated fields: the arrows on a report's headings, their menus and
//! the dialogs.

use super::App;
use super::commands::{chk, mi, off, sep};
use crate::{CheckItemVM, Dlg, MenuEntryVM};
use slint::{ComponentHandle, ModelRc, SharedString, VecModel};
use tabula::pivot::{self, Agg, Area, Bands, CALC, CalcField, DateGroup, HAND, ItemSort, LabelFilter, PField, PLayout, PValue, Subtotals, Pivot, ValueFilter};
use tabula::pivot_calc::{Op, PERIODS, TopUnit, ValueTest, compile, quoted, read_item};
use tabula::value::{Value, parse_number_text};

fn code(a: Area) -> u8 {
    match a {
        Area::Filters => 0,
        Area::Columns => 1,
        _ => 2,
    }
}

fn area(s: &str) -> Area {
    match s {
        "0" => Area::Filters,
        "1" => Area::Columns,
        _ => Area::Rows,
    }
}

fn list(p: &Pivot, a: Area) -> &Vec<PField> {
    match a {
        Area::Filters => &p.filters,
        Area::Columns => &p.cols,
        _ => &p.rows,
    }
}

fn list_mut(p: &mut Pivot, a: Area) -> &mut Vec<PField> {
    match a {
        Area::Filters => &mut p.filters,
        Area::Columns => &mut p.cols,
        _ => &mut p.rows,
    }
}

fn strings(v: impl IntoIterator<Item = String>) -> ModelRc<SharedString> {
    ModelRc::new(VecModel::from(v.into_iter().map(SharedString::from).collect::<Vec<_>>()))
}

/// Which dialog is showing, over which field.
#[derive(Clone, Copy, Debug, PartialEq, Eq, Default)]
pub enum FilterKind {
    #[default]
    Label,
    Date,
    Value,
    Top,
}

/// The ways dates can be grouped, in the order the dialog lists them.
const UNITS: [DateGroup; 7] = [DateGroup::Seconds, DateGroup::Minutes, DateGroup::Hours, DateGroup::YearDays, DateGroup::Months, DateGroup::Quarters, DateGroup::Years];

fn day(n: f64) -> SharedString {
    tabula::numfmt::format_number(n.floor(), "dd/mm/yyyy").text.into()
}

fn ticks<'a>(v: impl Iterator<Item = (&'a str, bool)>) -> ModelRc<CheckItemVM> {
    ModelRc::new(VecModel::from(v.map(|(l, on)| CheckItemVM { label: l.into(), key: "".into(), checked: on }).collect::<Vec<_>>()))
}

/// The lowest and highest number in a column.
fn ends(src: &pivot::SourceData, col: u32) -> (f64, f64) {
    src.records.iter().filter_map(|r| r.get(col as usize)?.0.as_number_opt()).fold((f64::INFINITY, f64::NEG_INFINITY), |(a, b), n| (a.min(n), b.max(n)))
}

/// The row or column field whose label is in a cell, and the item.
fn label_at(p: &Pivot, res: &pivot::PivotResult, r: u32, c: u32) -> Option<(Area, usize, String)> {
    let (r, c) = (r.checked_sub(p.anchor.0)?, c.checked_sub(p.anchor.1)?);
    let top = res.table_r + res.header_rows;
    // a level of an axis, without the values' own
    let field = |level: usize, rows: bool| match p.values_at(rows) {
        Some(v) if v == level => None,
        Some(v) if v < level => Some(level - 1),
        _ => Some(level),
    };
    if r >= top && c < res.label_cols {
        let l = res.row_items.get((r - top) as usize)?;
        // a column can hold the labels of several levels, and a line has its own
        let level = if res.columns.get(l.level) == Some(&(c as usize)) { l.level } else { res.columns.iter().rposition(|x| *x == c as usize)? };
        if l.kind == pivot::Line::Blank {
            return None;
        }
        return field(level, true).filter(|i| *i < l.path.len()).map(|i| (Area::Rows, i, l.path[i].clone()));
    }
    if r > res.table_r && r < top && c >= res.label_cols && !p.cols.is_empty() {
        let l = res.col_items.get((c - res.label_cols) as usize)?;
        return field((r - res.table_r - 1) as usize, false).filter(|i| *i < l.path.len()).map(|i| (Area::Columns, i, l.path[i].clone()));
    }
    None
}

impl App {
    /// The arrow in a cell, if it's one of a report's headings that has one: its field (all of
    /// an area's when none is given), and whether anything is filtered.
    pub fn pivot_arrow(&self, r: u32, c: u32) -> Option<(pivot::Drop, bool)> {
        let pi = self.pivot_at(self.wb.active, r, c)?;
        let p = &self.wb.sheet().pivots[pi];
        let at = (r.checked_sub(p.anchor.0)?, c.checked_sub(p.anchor.1)?);
        let d = p.toggles.1[p.toggles.1.binary_search_by_key(&at, |d| (d.r, d.c)).ok()?];
        if self.wb.sheet().value(r, c).is_empty() {
            return None;
        }
        let l = list(p, d.area);
        Some((d, match d.field {
            Some(i) => l.get(i).is_some_and(|f| f.filtered()),
            None => l.iter().any(|f| f.filtered()),
        }))
    }

    pub fn open_pivot_arrow(&mut self, r: u32, c: u32, x: f32, y: f32) -> bool {
        let Some((d, _)) = self.pivot_arrow(r, c) else { return false };
        self.select_cell(r, c);
        self.pivot_ui.at = (x, y);
        self.open_menu(&format!("pivot-drop:{}:{}", code(d.area), d.field.map(|f| f.to_string()).unwrap_or_default()), x, y);
        true
    }

    fn pivot_field(&self, a: Area, i: usize) -> Option<(&Pivot, &PField)> {
        let p = &self.wb.sheet().pivots[self.active_pivot()?];
        Some((p, list(p, a).get(i)?))
    }

    /// Whether a field's items are dates as they stand.
    fn pivot_field_dated(&self, a: Area, i: usize) -> bool {
        let Some((p, f)) = self.pivot_field(a, i) else { return false };
        f.group == DateGroup::None && pivot::read_source(&self.wb, &p.source).is_ok_and(|s| s.is_date(f.col))
    }

    /// The filter part of a field's menus.
    pub fn pivot_filter_items(&self, a: Area, i: usize) -> Vec<MenuEntryVM> {
        let Some((p, f)) = self.pivot_field(a, i) else { return vec![] };
        let cmd = |op: &str| format!("pvf:{}:{}:{}", op, code(a), i);
        let mut v = vec![];
        if a != Area::Filters {
            let dated = matches!(f.label, Some(LabelFilter::Date { .. } | LabelFilter::Period(_))) || self.pivot_field_dated(a, i);
            v.push(chk(if dated { "Date Filters…" } else { "Label Filters…" }, &cmd(if dated { "date" } else { "label" }), f.label.is_some()));
            let top = matches!(f.value, Some(ValueFilter { test: ValueTest::Top { .. }, .. }));
            v.push(off(chk("Value Filters…", &cmd("value"), f.value.is_some() && !top), p.values.is_empty()));
            v.push(off(chk("Top 10…", &cmd("top"), top), p.values.is_empty()));
        }
        v.push(chk("Select Items…", &cmd("items"), !f.hidden.is_empty()));
        v.push(off(mi(&format!("Clear Filter from '{}'", f.name), &cmd("clear")), !f.filtered()));
        v
    }

    pub fn pivot_drop_menu(&self, kind: &str) -> Option<Vec<MenuEntryVM>> {
        let (a, i) = kind.strip_prefix("pivot-drop:")?.split_once(':')?;
        let a = area(a);
        let Ok(i) = i.parse::<usize>() else {
            // several fields share the heading: choose one first
            let p = &self.wb.sheet().pivots[self.active_pivot()?];
            return Some(list(p, a).iter().enumerate().map(|(i, f)| chk(&format!("Sort or Filter '{}'…", f.name), &format!("pvf:menu:{}:{}", code(a), i), f.filtered())).collect());
        };
        let (_, f) = self.pivot_field(a, i)?;
        let mut v = vec![];
        if a != Area::Filters {
            v.push(chk("Sort A to Z", &format!("pvf:az:{}:{}", code(a), i), f.sort == ItemSort::Asc));
            v.push(chk("Sort Z to A", &format!("pvf:za:{}:{}", code(a), i), f.sort == ItemSort::Desc));
            v.push(mi("More Sort Options…", &format!("pvf:items:{}:{}", code(a), i)));
            v.push(sep());
        }
        v.extend(self.pivot_filter_items(a, i));
        Some(v)
    }

    /// The row or column field whose label is in a cell.
    pub fn pivot_label_field(&self, r: u32, c: u32) -> Option<(Area, usize)> {
        let p = &self.wb.sheet().pivots[self.active_pivot()?];
        let res = pivot::compute(p, &pivot::read_source(&self.wb, &p.source).ok()?);
        label_at(p, &res, r, c).map(|l| (l.0, l.1))
    }

    /// The labels among the selected cells: the field they're of and the items. None when
    /// they're of more than one.
    fn pivot_labels_selected(&self) -> Option<(Area, usize, Vec<String>)> {
        let p = &self.wb.sheet().pivots[self.active_pivot()?];
        let res = pivot::compute(p, &pivot::read_source(&self.wb, &p.source).ok()?);
        let within = p.out?;
        let mut found: Option<(Area, usize, Vec<String>)> = None;
        for s in self.sel_areas().iter().filter_map(|s| s.intersect(&within)) {
            for (r, c) in (s.r1..=s.r2).flat_map(|r| (s.c1..=s.c2).map(move |c| (r, c))) {
                // (tabular form leaves an outer label blank where it repeats)
                let Some((a, i, l)) = label_at(p, &res, r, c).filter(|_| !self.wb.sheet().value(r, c).is_empty()) else { continue };
                match &mut found {
                    None => found = Some((a, i, vec![l])),
                    Some(f) if (f.0, f.1) != (a, i) => return None,
                    Some(f) if !f.2.contains(&l) => f.2.push(l),
                    _ => {}
                }
            }
        }
        found
    }

    /// Where a group made by hand is in the report.
    fn pivot_group_cell(&self, item: &str) -> Option<(u32, u32)> {
        let p = &self.wb.sheet().pivots[self.active_pivot()?];
        let res = pivot::compute(p, &pivot::read_source(&self.wb, &p.source).ok()?);
        let own = res.cells.iter().filter(|c| c.v == Value::Text(item.into())).map(|c| (p.anchor.0 + c.r, p.anchor.1 + c.c));
        own.into_iter().find(|(r, c)| label_at(p, &res, *r, *c).is_some_and(|l| list(p, l.0)[l.1].col >= HAND))
    }

    /// The group made by hand whose label is under the cursor.
    pub fn pivot_group_here(&self) -> Option<(u32, String)> {
        let p = &self.wb.sheet().pivots[self.active_pivot()?];
        let (r, c) = self.cursor();
        let res = pivot::compute(p, &pivot::read_source(&self.wb, &p.source).ok()?);
        let (a, i, l) = label_at(p, &res, r, c)?;
        let col = list(p, a)[i].col;
        p.hand(col)?.groups.iter().any(|g| g.0 == l).then_some((col, l))
    }

    pub fn pivot_group_rename(&mut self) {
        let Some((col, name)) = self.pivot_group_here() else { return };
        self.pivot_ui.renaming = (col, name.clone());
        self.prompt("pivot-group-name", "Rename Group", "Name:", &name);
    }

    pub fn pivot_group_named(&mut self, name: &str) -> bool {
        let (col, old) = self.pivot_ui.renaming.clone();
        if name.is_empty() || name == old {
            return false;
        }
        let Some(p) = self.active_pivot().map(|i| &self.wb.sheet().pivots[i]) else { return false };
        let field = PField { col, ..Default::default() };
        let taken = pivot::read_source(&self.wb, &p.source).is_ok_and(|s| pivot::field_items(p, &s, &field).iter().any(|i| *i != old && i.eq_ignore_ascii_case(name)));
        if taken {
            self.message("Tabula", &format!("There's already an item called '{}'. Choose a different name.", name));
            return false;
        }
        self.with_pivot(|p, _| p.rename_group(col, &old, name));
        true
    }

    /// Group and Ungroup, on the labels selected in a report.
    pub fn pivot_group(&mut self, ungroup: bool) {
        let cannot = "Tabula can't group that selection. Select labels of one row or column field: several to put them together, or one number or date to group them all into ranges.";
        let Some((a, i, items)) = self.pivot_labels_selected() else {
            self.message("Tabula", if ungroup { "Select the name of a group first." } else { cannot });
            return;
        };
        let Some((p, f)) = self.pivot_field(a, i) else { return };
        let Ok(src) = pivot::read_source(&self.wb, &p.source) else { return };
        let (col, bands, group) = (f.col, f.bands, f.group);
        let hand = p.hand(col).map(|h| items.iter().filter(|l| h.groups.iter().any(|g| g.0 == **l)).cloned().collect::<Vec<_>>());
        if ungroup {
            match hand {
                Some(names) if !names.is_empty() => self.with_pivot(|p, _| p.ungroup_items(col, &names)),
                _ if bands.is_some() => self.set_ranges(a, i, None),
                _ if hand.is_none() && group != DateGroup::None => self.with_pivot(|p, src| {
                    // years, months and so on are all the one column
                    let mut first = true;
                    for l in [&mut p.rows, &mut p.cols, &mut p.filters] {
                        l.retain(|f| f.col != col || std::mem::take(&mut first));
                    }
                    let name = src.headers.get(col as usize).cloned().unwrap_or_default();
                    for f in p.rows.iter_mut().chain(p.cols.iter_mut()).chain(p.filters.iter_mut()).filter(|f| f.col == col) {
                        *f = PField { col, name: name.clone(), sort: f.sort, ..Default::default() };
                    }
                }),
                _ => self.message("Tabula", "That isn't a group. Select the name of a group, or a range of numbers or dates."),
            }
            return;
        }
        let numbers = src.is_numeric(col) && !src.is_date(col);
        let made_items = p.items.iter().any(|x| x.col == col);
        if made_items && (items.len() == 1 || group != DateGroup::None || bands.is_some()) {
            self.message("Tabula", "A field with calculated items can't be grouped into ranges or dates.");
        } else if group != DateGroup::None || items.len() == 1 && src.is_date(col) {
            self.open_dates(a, i, &src);
        } else if bands.is_some() || items.len() == 1 && numbers {
            self.open_ranges(a, i, &src);
        } else if items.len() == 1 {
            self.message("Tabula", "Select two or more items to put together as a group.");
        } else {
            let mut made = None;
            self.with_pivot(|p, src| {
                let all = pivot::field_items(p, src, &PField { col, ..Default::default() });
                made = p.group_items(&src.headers, col, &items, &all);
            });
            // the new group is ready to be named
            if let Some(at) = made.and_then(|name| self.pivot_group_cell(&name)) {
                self.select_cell(at.0, at.1);
            }
        }
    }

    fn set_ranges(&mut self, a: Area, i: usize, bands: Option<Bands>) {
        self.with_pivot(|p, _| {
            if let Some(f) = list_mut(p, a).get_mut(i) {
                // the items are different ones now, so whatever was said of them no longer holds
                *f = PField { col: f.col, name: f.name.clone(), sort: if f.sort == ItemSort::Manual { ItemSort::Asc } else { f.sort }, bands, ..Default::default() };
            }
        });
    }

    fn open_ranges(&mut self, a: Area, i: usize, src: &pivot::SourceData) {
        let Some((_, f)) = self.pivot_field(a, i) else { return };
        let (min, max) = ends(src, f.col);
        let b = f.bands.unwrap_or_else(|| {
            let wide = max - min;
            Bands { start: None, end: None, by: if wide > 0.0 { 10f64.powi(wide.log10().ceil() as i32 - 1) } else { 1.0 } }
        });
        let title = format!("Grouping ({})", f.name);
        let ui = self.ui();
        let d = ui.global::<Dlg>();
        let num = |n: f64| SharedString::from(tabula::value::number_to_string(n));
        d.set_pvb_title(title.into());
        d.set_pvb_error("".into());
        d.set_pvb_auto_start(b.start.is_none());
        d.set_pvb_auto_end(b.end.is_none());
        d.set_pvb_start(num(b.start.unwrap_or(min)));
        d.set_pvb_end(num(b.end.unwrap_or(max)));
        d.set_pvb_by(num(b.by));
        d.set_pvb_dated(false);
        self.pivot_ui.grouping = (a, i);
        self.set_dialog("pivot-group");
    }

    /// The Grouping dialog for dates, over a field or any of those that share its column.
    fn open_dates(&mut self, a: Area, i: usize, src: &pivot::SourceData) {
        let Some((p, f)) = self.pivot_field(a, i) else { return };
        let (min, max) = ends(src, f.col);
        let has = |g: DateGroup| p.rows.iter().chain(&p.cols).chain(&p.filters).any(|x| x.col == f.col && x.group == g);
        let mut units = UNITS.map(has);
        units[3] |= has(DateGroup::Runs);
        if has(DateGroup::YearMonths) {
            (units[4], units[6]) = (true, true);
        }
        if units == [false; 7] {
            units[if max.floor() == min.floor() { 2 } else { 4 }] = true;
        }
        let b = f.bands.unwrap_or(Bands { start: None, end: None, by: 1.0 });
        let title = format!("Grouping ({})", src.headers[f.col as usize]);
        let ui = self.ui();
        let d = ui.global::<Dlg>();
        d.set_pvb_title(title.into());
        d.set_pvb_error("".into());
        d.set_pvb_auto_start(b.start.is_none());
        d.set_pvb_auto_end(b.end.is_none());
        d.set_pvb_start(day(b.start.unwrap_or(min)));
        d.set_pvb_end(day(b.end.unwrap_or(max + 1.0)));
        d.set_pvb_by(tabula::value::number_to_string(b.by).into());
        d.set_pvb_dated(true);
        self.pivot_ui.units = units;
        self.pivot_ui.grouping = (a, i);
        self.sync_units();
        self.set_dialog("pivot-group");
    }

    fn sync_units(&self) {
        let names = ["Seconds", "Minutes", "Hours", "Days", "Months", "Quarters", "Years"];
        let ui = self.ui();
        let d = ui.global::<Dlg>();
        d.set_pvb_units(ticks(names.iter().copied().zip(self.pivot_ui.units)));
        let only_days = self.pivot_ui.units == [false, false, false, true, false, false, false];
        d.set_pvb_counted(only_days);
    }

    pub fn pivot_unit(&mut self, i: i32) {
        if let Some(u) = self.pivot_ui.units.get_mut(i.max(0) as usize) {
            *u = !*u;
        }
        self.sync_units();
    }

    fn pivot_dates_ok(&mut self) {
        let (a, i) = self.pivot_ui.grouping;
        let ui = self.ui();
        let d = ui.global::<Dlg>();
        let num = |s: SharedString| parse_number_text(s.trim()).map(|x| x.0);
        let units = self.pivot_ui.units;
        let (start, end) = (num(d.get_pvb_start()), num(d.get_pvb_end()));
        let by = if d.get_pvb_counted() { num(d.get_pvb_by()) } else { Some(1.0) };
        let wrong = match (start, end, by) {
            _ if units == [false; 7] => "Tick at least one way to group the dates.",
            (Some(s), Some(e), _) if e < s => "The end has to be after the start.",
            (_, _, Some(b)) if b < 1.0 || b.fract() != 0.0 || b > 32_767.0 => "'Number of days' has to be a whole number, 1 or more.",
            (Some(_), Some(_), Some(_)) => "",
            _ => "Enter dates such as 31/12/2026, and a number of days.",
        };
        if !wrong.is_empty() {
            d.set_pvb_error(wrong.into());
            return;
        }
        let by = by.unwrap_or(1.0);
        let b = Bands { start: start.filter(|_| !d.get_pvb_auto_start()), end: end.filter(|_| !d.get_pvb_auto_end()), by };
        let bands = Some(b).filter(|b| b.start.is_some() || b.end.is_some() || by > 1.0);
        self.set_dialog("");
        self.with_pivot(|p, src| {
            let Some(col) = list(p, a).get(i).map(|f| f.col) else { return };
            // each way of grouping is a field, the longest outermost
            let wanted: Vec<DateGroup> = UNITS.iter().zip(units).rev().filter(|x| x.1).map(|x| if by > 1.0 { DateGroup::Runs } else { *x.0 }).collect();
            let head = src.headers[col as usize].clone();
            let mut have: Vec<PField> = vec![];
            let mut at = None;
            for area in [Area::Rows, Area::Columns, Area::Filters] {
                let l = list_mut(p, area);
                let mut k = 0;
                l.retain(|f| {
                    let own = f.col == col;
                    if own {
                        if area == a && at.is_none() {
                            at = Some(k);
                        }
                        have.push(f.clone());
                    }
                    k += 1;
                    !own
                });
            }
            let taken: Vec<String> = src.headers.iter().chain(p.calcs.iter().map(|c| &c.name)).chain(p.hands.iter().map(|h| &h.name)).chain(p.values.iter().map(|v| &v.name)).cloned().collect();
            let last = wanted.len().saturating_sub(1);
            let new = wanted.into_iter().enumerate().map(|(k, g)| {
                let old = have.iter().find(|f| f.group == g && f.bands == bands).cloned();
                let name = if k == last { head.clone() } else {
                    let base = g.name();
                    (1..).map(|n| if n == 1 { base.to_string() } else { format!("{}{}", base, n) }).find(|n| !taken.iter().any(|t| t.eq_ignore_ascii_case(n))).unwrap_or_default()
                };
                PField { col, name, group: g, bands, ..old.unwrap_or_default() }
            });
            let l = list_mut(p, a);
            let at = at.unwrap_or(l.len()).min(l.len());
            l.splice(at..at, new.collect::<Vec<_>>());
        });
    }

    // -----------------------------------------------------------------------
    // A field's subtotals and layout, and its items' names
    // -----------------------------------------------------------------------

    pub fn open_pivot_layout(&mut self, a: Area, i: usize) {
        let Some((p, f)) = self.pivot_field(a, i) else { return };
        let mut on = [false; 11];
        let subs = match &f.subs {
            Subtotals::By(l) => {
                l.iter().for_each(|x| on[Agg::ALL.iter().position(|a| a == x).unwrap_or(0)] = true);
                2
            }
            Subtotals::Report if p.subtotals => 0,
            Subtotals::Automatic => 0,
            _ => 1,
        };
        let form = PLayout::ALL.iter().position(|l| *l == f.form.unwrap_or(p.layout)).unwrap_or(0);
        let ui = self.ui();
        let d = ui.global::<Dlg>();
        d.set_pvl_title(format!("Subtotals and Layout ({})", f.name).into());
        d.set_pvl_subs(subs);
        d.set_pvl_top(f.top.unwrap_or(!p.below));
        d.set_pvl_inner(i + 1 >= list(p, a).len());
        d.set_pvl_rows(a == Area::Rows);
        d.set_pvl_form(form as i32);
        d.set_pvl_gap(f.gap);
        d.set_pvl_all(f.all);
        self.pivot_ui.grouping = (a, i);
        self.pivot_ui.subs = on;
        self.sync_subs();
        self.set_dialog("pivot-layout");
    }

    fn sync_subs(&self) {
        self.ui().global::<Dlg>().set_pvl_aggs(ticks(Agg::ALL.iter().map(|a| a.name()).zip(self.pivot_ui.subs)));
    }

    pub fn pivot_sub(&mut self, i: i32) {
        if let Some(u) = self.pivot_ui.subs.get_mut(i.max(0) as usize) {
            *u = !*u;
        }
        self.ui().global::<Dlg>().set_pvl_subs(2);
        self.sync_subs();
    }

    pub fn pivot_layout_ok(&mut self) {
        let (a, i) = self.pivot_ui.grouping;
        let ui = self.ui();
        let d = ui.global::<Dlg>();
        let by: Vec<Agg> = Agg::ALL.iter().zip(self.pivot_ui.subs).filter(|x| x.1).map(|x| *x.0).collect();
        let (subs, top, form, gap, all) = (d.get_pvl_subs(), d.get_pvl_top(), PLayout::ALL[d.get_pvl_form().clamp(0, 2) as usize], d.get_pvl_gap(), d.get_pvl_all());
        self.set_dialog("");
        self.with_pivot(|p, _| {
            let (has, below, layout) = (p.subtotals, p.below, p.layout);
            let Some(f) = list_mut(p, a).get_mut(i) else { return };
            f.subs = match subs {
                2 if !by.is_empty() => Subtotals::By(by),
                0 if !has => Subtotals::Automatic,
                1 | 2 if has => Subtotals::None,
                _ => Subtotals::Report,
            };
            f.top = Some(top).filter(|t| *t == below);
            f.form = Some(form).filter(|x| *x != layout);
            (f.gap, f.all) = (gap, all);
        });
    }

    pub fn pivot_item_rename(&mut self) {
        let (r, c) = self.cursor();
        let Some(p) = self.active_pivot().map(|i| &self.wb.sheet().pivots[i]) else { return };
        let Ok(src) = pivot::read_source(&self.wb, &p.source) else { return };
        let Some((a, i, item)) = label_at(p, &pivot::compute(p, &src), r, c) else { return };
        let now = list(p, a)[i].caption(&item).to_string();
        self.pivot_ui.grouping = (a, i);
        self.pivot_ui.renaming = (0, item);
        self.prompt("pivot-item-name", "Rename Item", "Show as:", &now);
    }

    /// Gives an item another name in the report; none, or its own, puts it back.
    pub fn pivot_item_named(&mut self, name: &str) {
        let (a, i) = self.pivot_ui.grouping;
        let item = self.pivot_ui.renaming.1.clone();
        let Some((p, f)) = self.pivot_field(a, i) else { return };
        let same = |x: &str| x.eq_ignore_ascii_case(name);
        let taken = !name.is_empty() && pivot::read_source(&self.wb, &p.source).is_ok_and(|s| pivot::field_items(p, &s, f).iter().any(|o| *o != item && (same(o) || same(f.caption(o)))));
        if taken {
            self.message("Tabula", &format!("There's already an item called '{}'. Choose a different name.", name));
            return;
        }
        self.with_pivot(|p, _| {
            if let Some(f) = list_mut(p, a).get_mut(i) {
                if name.is_empty() || name == item { f.names.remove(&item) } else { f.names.insert(item, name.to_string()) };
            }
        });
    }

    /// A box ticked again has the source's own number.
    pub fn pivot_ranges_auto(&mut self) {
        let (a, i) = self.pivot_ui.grouping;
        let Some((p, f)) = self.pivot_field(a, i) else { return };
        let Ok(src) = pivot::read_source(&self.wb, &p.source) else { return };
        let (min, max) = ends(&src, f.col);
        let ui = self.ui();
        let d = ui.global::<Dlg>();
        let num = |n: f64| SharedString::from(tabula::value::number_to_string(n));
        if d.get_pvb_auto_start() {
            d.set_pvb_start(if d.get_pvb_dated() { day(min) } else { num(min) });
        }
        if d.get_pvb_auto_end() {
            d.set_pvb_end(if d.get_pvb_dated() { day(max + 1.0) } else { num(max) });
        }
    }

    pub fn pivot_ranges_ok(&mut self) {
        if self.ui().global::<Dlg>().get_pvb_dated() {
            return self.pivot_dates_ok();
        }
        let (a, i) = self.pivot_ui.grouping;
        let ui = self.ui();
        let d = ui.global::<Dlg>();
        let num = |s: SharedString| parse_number_text(s.trim()).map(|x| x.0);
        let (start, end, by) = (num(d.get_pvb_start()), num(d.get_pvb_end()), num(d.get_pvb_by()));
        let wrong = match (start, end, by) {
            (Some(s), Some(e), Some(b)) if e < s || b <= 0.0 => if b <= 0.0 { "'By' has to be more than 0." } else { "The end has to be above the start." },
            (Some(s), Some(e), Some(b)) if (e - s) / b > 30_000.0 => "That makes more ranges than a PivotTable can have. Use a larger number for 'By'.",
            (Some(_), Some(_), Some(_)) => "",
            _ => "Enter a number in each box.",
        };
        if !wrong.is_empty() {
            d.set_pvb_error(wrong.into());
            return;
        }
        let bands = Bands { start: start.filter(|_| !d.get_pvb_auto_start()), end: end.filter(|_| !d.get_pvb_auto_end()), by: by.unwrap_or(1.0) };
        self.set_dialog("");
        self.set_ranges(a, i, Some(bands));
    }

    pub fn pivot_filter_command(&mut self, rest: &str) {
        let mut it = rest.split(':');
        let (op, a, i) = (it.next().unwrap_or(""), area(it.next().unwrap_or("")), it.next().and_then(|i| i.parse::<usize>().ok()).unwrap_or(0));
        match op {
            "menu" => {
                let (x, y) = self.pivot_ui.at;
                self.open_menu(&format!("pivot-drop:{}:{}", code(a), i), x, y);
            }
            "az" | "za" => {
                let sort = if op == "az" { ItemSort::Asc } else { ItemSort::Desc };
                self.with_pivot(|p, _| {
                    if let Some(f) = list_mut(p, a).get_mut(i) {
                        f.sort = sort;
                    }
                });
            }
            "clear" => self.with_pivot(|p, _| {
                if let Some(f) = list_mut(p, a).get_mut(i) {
                    f.hidden.clear();
                    f.label = None;
                    f.value = None;
                }
            }),
            "items" => self.open_items(a, i),
            "layout" => self.open_pivot_layout(a, i),
            "label" => self.open_pivot_filter(FilterKind::Label, a, i),
            "date" => self.open_pivot_filter(FilterKind::Date, a, i),
            "value" => self.open_pivot_filter(FilterKind::Value, a, i),
            "top" => self.open_pivot_filter(FilterKind::Top, a, i),
            _ => {}
        }
    }

    fn open_pivot_filter(&mut self, kind: FilterKind, a: Area, i: usize) {
        let Some((p, f)) = self.pivot_field(a, i).map(|(p, f)| (p.clone(), f.clone())) else { return };
        let ui = self.ui();
        let d = ui.global::<Dlg>();
        let title = match kind {
            FilterKind::Label => "Label Filter",
            FilterKind::Date => "Date Filter",
            FilterKind::Value => "Value Filter",
            FilterKind::Top => "Top 10 Filter",
        };
        d.set_pvf_title(format!("{} ({})", title, f.name).into());
        d.set_pvf_kind(kind as i32);
        d.set_pvf_error("".into());
        d.set_pvf_by_list(strings(p.values.iter().map(|v| v.name.clone())));
        let by = f.value.as_ref().and_then(|v| p.values.iter().position(|x| x.name == v.by)).unwrap_or(0);
        d.set_pvf_by(by as i32);
        let (mut at, mut one, mut two) = (0, String::new(), String::new());
        let num = |n: f64| tabula::value::number_to_string(n);
        let date = |n: f64| tabula::numfmt::format_number(n, "dd/mm/yyyy").text;
        match kind {
            FilterKind::Label => {
                d.set_pvf_ops(strings(Op::ALL.iter().map(|o| o.name().to_string())));
                if let Some(LabelFilter::Text { op, a, b }) = &f.label {
                    (at, one, two) = (Op::ALL.iter().position(|o| o == op).unwrap_or(0), a.clone(), b.clone());
                }
            }
            FilterKind::Date => {
                d.set_pvf_ops(strings(Op::NUMBERS.iter().map(|o| o.date_name().to_string()).chain(PERIODS.iter().map(|p| p.1.to_string()))));
                match &f.label {
                    Some(LabelFilter::Date { op, a, b }) => (at, one, two) = (Op::NUMBERS.iter().position(|o| o == op).unwrap_or(0), date(*a), if op.two() { date(*b) } else { String::new() }),
                    Some(LabelFilter::Period(n)) => at = Op::NUMBERS.len() + PERIODS.iter().position(|p| p.0 == n).unwrap_or(0),
                    _ => {}
                }
            }
            FilterKind::Value => {
                d.set_pvf_ops(strings(Op::NUMBERS.iter().map(|o| o.name().to_string())));
                if let Some(ValueFilter { test: ValueTest::Compare { op, a, b }, .. }) = &f.value {
                    (at, one, two) = (Op::NUMBERS.iter().position(|o| o == op).unwrap_or(0), num(*a), if op.two() { num(*b) } else { String::new() });
                }
            }
            FilterKind::Top => {
                d.set_pvf_ops(strings(["Top".to_string(), "Bottom".into()]));
                one = "10".into();
                d.set_pvf_unit(0);
                if let Some(ValueFilter { test: ValueTest::Top { bottom, n, unit }, .. }) = &f.value {
                    (at, one) = (*bottom as usize, num(*n));
                    d.set_pvf_unit(*unit as i32);
                }
            }
        }
        d.set_pvf_op(at as i32);
        d.set_pvf_a(one.into());
        d.set_pvf_b(two.into());
        self.pivot_ui.filter = (kind, a, i);
        self.pivot_filter_op();
        self.set_dialog("pivot-filter");
    }

    /// How many boxes the chosen test needs.
    pub fn pivot_filter_op(&mut self) {
        let ui = self.ui();
        let d = ui.global::<Dlg>();
        let at = d.get_pvf_op().max(0) as usize;
        let ops: &[Op] = if self.pivot_ui.filter.0 == FilterKind::Label { &Op::ALL } else { &Op::NUMBERS };
        d.set_pvf_boxes(match self.pivot_ui.filter.0 {
            FilterKind::Top => 1,
            _ => ops.get(at).map_or(0, |o| 1 + o.two() as i32),
        });
    }

    /// Applies the dialog; false leaves it open to be put right.
    pub fn pivot_filter_ok(&mut self) -> bool {
        let (kind, a, i) = self.pivot_ui.filter;
        let ui = self.ui();
        let d = ui.global::<Dlg>();
        let at = d.get_pvf_op().max(0) as usize;
        let boxes = d.get_pvf_boxes();
        let (one, two) = (d.get_pvf_a().trim().to_string(), d.get_pvf_b().trim().to_string());
        let wrong = |t: &str| {
            d.set_pvf_error(t.into());
            false
        };
        let numbers = |what: &str| -> Result<(f64, f64), String> {
            let n = |t: &str| parse_number_text(t).map(|x| x.0).ok_or_else(|| if t.is_empty() { format!("Enter {}.", what) } else { format!("'{}' isn't {}.", t, what) });
            Ok((n(&one)?, if boxes > 1 { n(&two)? } else { 0.0 }))
        };
        let by = self.pivot_field(a, i).and_then(|(p, _)| p.values.get(d.get_pvf_by().max(0) as usize)).map(|v| v.name.clone()).unwrap_or_default();
        let (mut label, mut value) = (None, None);
        match kind {
            FilterKind::Label => {
                if one.is_empty() || boxes > 1 && two.is_empty() {
                    return wrong("Enter the text to compare labels with.");
                }
                label = Some(LabelFilter::Text { op: Op::ALL[at.min(Op::ALL.len() - 1)], a: one, b: if boxes > 1 { two } else { String::new() } });
            }
            FilterKind::Date => match Op::NUMBERS.get(at) {
                Some(op) => match numbers("a date, such as 31/12/2026") {
                    Ok((x, y)) => label = Some(LabelFilter::Date { op: *op, a: x.floor(), b: y.floor() }),
                    Err(e) => return wrong(&e),
                },
                None => label = Some(LabelFilter::Period(PERIODS[(at - Op::NUMBERS.len()).min(PERIODS.len() - 1)].0.into())),
            },
            FilterKind::Value => match numbers("a number") {
                Ok((x, y)) => value = Some(ValueFilter { by, test: ValueTest::Compare { op: Op::NUMBERS[at.min(7)], a: x, b: y } }),
                Err(e) => return wrong(&e),
            },
            FilterKind::Top => match numbers("a number") {
                Ok((n, _)) => {
                    let unit = [TopUnit::Items, TopUnit::Percent, TopUnit::Sum][d.get_pvf_unit().clamp(0, 2) as usize];
                    if n <= 0.0 || unit == TopUnit::Items && n.fract() != 0.0 || unit == TopUnit::Percent && n > 100.0 {
                        return wrong(match unit {
                            TopUnit::Items => "Enter a whole number, 1 or more.",
                            TopUnit::Percent => "Enter a percentage up to 100.",
                            TopUnit::Sum => "Enter a number above 0.",
                        });
                    }
                    value = Some(ValueFilter { by, test: ValueTest::Top { bottom: at == 1, n, unit } });
                }
                Err(e) => return wrong(&e),
            },
        }
        self.set_dialog("");
        self.with_pivot(|p, _| {
            if let Some(f) = list_mut(p, a).get_mut(i) {
                // a field has one kind of filter at a time, as Excel has it unless told otherwise
                f.hidden.clear();
                f.label = label;
                f.value = value;
            }
        });
        true
    }

    // -----------------------------------------------------------------------
    // Calculated fields
    // -----------------------------------------------------------------------

    pub fn open_calc_field(&mut self) {
        let Some(pi) = self.active_pivot() else {
            self.status = "Select a cell in a PivotTable first".into();
            return;
        };
        let p = self.wb.sheet().pivots[pi].clone();
        let Ok(headers) = pivot::read_headers(&self.wb, &p.source) else {
            self.message("Tabula", "The PivotTable's source can't be read.");
            return;
        };
        let mut n = 1;
        let name = loop {
            let t = format!("Field{}", n);
            if !headers.iter().chain(p.calcs.iter().map(|c| &c.name)).any(|h| h.eq_ignore_ascii_case(&t)) {
                break t;
            }
            n += 1;
        };
        let ui = self.ui();
        let d = ui.global::<Dlg>();
        d.set_pvc_name(name.into());
        d.set_pvc_formula("".into());
        d.set_pvc_error("".into());
        d.set_pvc_items(false);
        d.set_pvc_title("Calculated Fields".into());
        self.pivot_ui.items_of = None;
        self.sync_calc_lists(-1);
        self.set_dialog("pivot-calc");
    }

    /// The field under the cursor that can have calculated items.
    pub fn pivot_item_field(&self) -> Option<(Area, usize)> {
        let (r, c) = self.cursor();
        let (a, i) = self.pivot_label_field(r, c)?;
        let (p, f) = self.pivot_field(a, i)?;
        (p.hand(f.col).is_none() && f.group == DateGroup::None && f.bands.is_none()).then_some((a, i))
    }

    pub fn open_calc_item(&mut self) {
        let Some((a, i)) = self.pivot_item_field() else {
            self.message("Tabula", "Select a label of the row or column field to add an item to. A field grouped into ranges or dates can't have calculated items.");
            return;
        };
        let Some((p, f)) = self.pivot_field(a, i) else { return };
        let n = (1..).find(|n| !p.items.iter().any(|x| x.name.eq_ignore_ascii_case(&format!("Formula{}", n)))).unwrap_or(1);
        let title = format!("Calculated Items in '{}'", f.name);
        let ui = self.ui();
        let d = ui.global::<Dlg>();
        d.set_pvc_name(format!("Formula{}", n).into());
        d.set_pvc_formula("".into());
        d.set_pvc_error("".into());
        d.set_pvc_items(true);
        d.set_pvc_title(title.into());
        self.pivot_ui.items_of = Some((a, i));
        self.sync_item_lists("");
        self.set_dialog("pivot-calc");
    }

    fn sync_item_lists(&self, sel: &str) {
        let Some((p, f)) = self.pivot_ui.items_of.and_then(|(a, i)| self.pivot_field(a, i)) else { return };
        let Ok(src) = pivot::read_source(&self.wb, &p.source) else { return };
        let own: Vec<&pivot::CalcItem> = p.items.iter().filter(|x| x.col == f.col).collect();
        let ui = self.ui();
        let d = ui.global::<Dlg>();
        d.set_pvc_fields(strings(pivot::field_items(p, &src, f)));
        d.set_pvc_list(strings(own.iter().map(|c| format!("{}  = {}", c.name, c.formula))));
        d.set_pvc_sel(own.iter().position(|c| c.name == sel).map_or(-1, |i| i as i32));
    }

    fn calc_item_command(&mut self, op: &str, i: usize) {
        let Some((p, f)) = self.pivot_ui.items_of.and_then(|(a, i)| self.pivot_field(a, i)).map(|(p, f)| (p.clone(), f.clone())) else { return };
        let Ok(src) = pivot::read_source(&self.wb, &p.source) else { return };
        let ui = self.ui();
        let d = ui.global::<Dlg>();
        d.set_pvc_error("".into());
        let order = pivot::field_items(&p, &src, &f);
        let own: Vec<usize> = (0..p.items.len()).filter(|k| p.items[*k].col == f.col).collect();
        match op {
            "field" => {
                if let Some(n) = order.get(i) {
                    d.set_pvc_formula(format!("{}{}", if d.get_pvc_formula().is_empty() { "=".into() } else { d.get_pvc_formula() }, quoted(n)).into());
                }
            }
            "pick" => {
                if let Some(c) = own.get(i).map(|k| &p.items[*k]) {
                    d.set_pvc_name(c.name.clone().into());
                    d.set_pvc_formula(format!("={}", c.formula).into());
                    d.set_pvc_sel(i as i32);
                }
            }
            "delete" => {
                let Some(k) = own.get(d.get_pvc_sel().max(0) as usize).copied().filter(|_| d.get_pvc_sel() >= 0) else { return };
                let name = p.items[k].name.clone();
                let rest: Vec<String> = order.iter().filter(|o| **o != name).cloned().collect();
                let heads = [f.name.as_str(), src.headers[f.col as usize].as_str()];
                if own.iter().any(|j| *j != k && read_item(&p.items[*j].formula, &heads, &order, &p.items[*j].name).is_ok() && read_item(&p.items[*j].formula, &heads, &rest, &p.items[*j].name).is_err()) {
                    d.set_pvc_error(format!("Another calculated item uses '{}', so it can't be deleted.", name).into());
                    return;
                }
                self.with_pivot(|p, _| p.remove_item(k));
                self.sync_item_lists("");
            }
            "add" => {
                let name = d.get_pvc_name().trim().to_string();
                let formula = d.get_pvc_formula().trim().trim_start_matches('=').trim().to_string();
                let old = own.iter().any(|k| p.items[*k].name.eq_ignore_ascii_case(&name));
                let wrong = if name.is_empty() {
                    Some("Give the item a name.".to_string())
                } else if !old && order.iter().any(|o| o.eq_ignore_ascii_case(&name)) {
                    Some(format!("The field already has an item called '{}'. Choose another name.", name))
                } else {
                    let mut all = order.clone();
                    if !old {
                        all.push(name.clone());
                    }
                    read_item(&formula, &[&f.name, &src.headers[f.col as usize]], &all, &name).err()
                };
                let item = pivot::CalcItem { col: f.col, name: name.clone(), formula };
                let wrong = wrong.or_else(|| {
                    let mut q = p.clone();
                    q.items.push(item.clone());
                    q.items_clash().map(|w| format!("That can't be added, because {}.", w))
                });
                if let Some(e) = wrong {
                    d.set_pvc_error(e.into());
                    return;
                }
                self.with_pivot(|p, src| p.set_item(src, item));
                self.sync_item_lists(&name);
            }
            _ => {}
        }
    }

    fn sync_calc_lists(&self, sel: i32) {
        let Some(p) = self.active_pivot().map(|i| &self.wb.sheet().pivots[i]) else { return };
        let headers = pivot::read_headers(&self.wb, &p.source).unwrap_or_default();
        let ui = self.ui();
        let d = ui.global::<Dlg>();
        d.set_pvc_fields(strings(headers.into_iter().chain(p.calcs.iter().map(|c| c.name.clone()))));
        d.set_pvc_list(strings(p.calcs.iter().map(|c| format!("{}  = {}", c.name, c.formula))));
        d.set_pvc_sel(sel);
    }

    pub fn calc_field_command(&mut self, cmd: &str) {
        let Some(pi) = self.active_pivot() else { return };
        let p = self.wb.sheet().pivots[pi].clone();
        let headers = pivot::read_headers(&self.wb, &p.source).unwrap_or_default();
        let ui = self.ui();
        let d = ui.global::<Dlg>();
        d.set_pvc_error("".into());
        let (op, i) = cmd.split_once(':').map(|(a, b)| (a, b.parse::<usize>().unwrap_or(0))).unwrap_or((cmd, 0));
        if self.pivot_ui.items_of.is_some() {
            return self.calc_item_command(op, i);
        }
        match op {
            // a field's name goes on the end of the formula
            "field" => {
                let names: Vec<&String> = headers.iter().chain(p.calcs.iter().map(|c| &c.name)).collect();
                if let Some(n) = names.get(i) {
                    d.set_pvc_formula(format!("{}{}", if d.get_pvc_formula().is_empty() { "=".into() } else { d.get_pvc_formula() }, quoted(n)).into());
                }
            }
            "pick" => {
                if let Some(c) = p.calcs.get(i) {
                    d.set_pvc_name(c.name.clone().into());
                    d.set_pvc_formula(format!("={}", c.formula).into());
                    d.set_pvc_sel(i as i32);
                }
            }
            "delete" => {
                let k = d.get_pvc_sel();
                if k < 0 || k as usize >= p.calcs.len() {
                    return;
                }
                let name = p.calcs[k as usize].name.clone();
                let used = p.calcs.iter().any(|c| c.name != name && compile(&c.formula, &headers, &p.calcs, None).is_ok() && compile(&c.formula, &headers, &p.calcs.iter().filter(|x| x.name != name).cloned().collect::<Vec<_>>(), None).is_err());
                if used {
                    d.set_pvc_error(format!("Another calculated field uses '{}', so it can't be deleted.", name).into());
                    return;
                }
                self.with_pivot(|p, _| p.remove_calc(k as usize));
                self.sync_calc_lists(-1);
            }
            "add" => {
                let name = d.get_pvc_name().trim().to_string();
                let formula = d.get_pvc_formula().trim().trim_start_matches('=').trim().to_string();
                if name.is_empty() {
                    d.set_pvc_error("Give the field a name.".into());
                    return;
                }
                if headers.iter().any(|h| h.eq_ignore_ascii_case(&name)) {
                    d.set_pvc_error(format!("The source already has a column called '{}'. Choose another name.", name).into());
                    return;
                }
                let old = p.calcs.iter().position(|c| c.name.eq_ignore_ascii_case(&name));
                let mut calcs = p.calcs.clone();
                if old.is_none() {
                    calcs.push(CalcField { name: name.clone(), formula: String::new() });
                }
                let k = old.unwrap_or(calcs.len() - 1);
                let done = match compile(&formula, &headers, &calcs, Some(k)) {
                    Ok(c) => c,
                    Err(e) => {
                        d.set_pvc_error(e.into());
                        return;
                    }
                };
                calcs[k].formula = done.text;
                self.with_pivot(|p, _| {
                    p.calcs = calcs;
                    if old.is_none() {
                        // a new one shows straight away, as in Excel
                        let mut vname = format!("Sum of {}", name);
                        while p.values.iter().any(|v| v.name.eq_ignore_ascii_case(&vname)) {
                            vname.push('2');
                        }
                        p.values.push(PValue { col: CALC + k as u32, name: vname, ..Default::default() });
                    }
                });
                self.sync_calc_lists(k as i32);
            }
            _ => {}
        }
    }
}
