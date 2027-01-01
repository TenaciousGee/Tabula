//! Sheets as a whole: renaming and deleting them with everything that refers to them, and taking
//! them to another workbook.

use crate::address::Range;
use crate::chart::DataRef;
use crate::formula::refs::{invalidate_sheet, rename_sheet};
use crate::formula::{parse, parser};
use crate::workbook::*;
use std::collections::{BTreeMap, HashMap};
use std::sync::Arc;

fn same(a: &str, b: &str) -> bool {
    a.to_lowercase() == b.to_lowercase()
}

fn change_formulas(sh: &mut Sheet, f: &dyn Fn(&str) -> String) {
    sh.cells.for_each_mut(|_, cell| {
        if let Some(old) = &cell.formula {
            let new = f(old);
            if new != *old {
                cell.ast = parse(&new).ok().map(Arc::new);
                cell.formula = Some(new);
            }
        }
    });
}

/// Gives a sheet another name, and everything that refers to it.
pub fn rename(wb: &mut Workbook, i: usize, new: &str) {
    let old = wb.sheets[i].name.clone();
    if old == new {
        return;
    }
    wb.sheets[i].name = new.to_string();
    wb.moves = crate::trace::next_move();
    if let Some(t) = &mut wb.tracked {
        t.rename(&old, new);
    }
    crate::names::rewrite(wb, false, &|f| rename_sheet(f, &old, new));
    wb.rewrite_rules(&|_, f| rename_sheet(f, &old, new));
    for l in wb.sheets.iter_mut().flat_map(|s| &mut s.links).filter(|l| l.target.is_empty()) {
        l.place = rename_sheet(&l.place, &old, new);
    }
    for n in wb.sheets.iter_mut().flat_map(|s| &mut s.charts).flat_map(|c| &mut c.named) {
        n.0 = rename_sheet(&n.0, &old, new);
    }
    wb.for_each_ref_mut(|r| {
        if r.sheet.eq_ignore_ascii_case(&old) {
            r.sheet = new.to_string();
        }
        true
    });
    for s in &mut wb.sheets {
        change_formulas(s, &|f| rename_sheet(f, &old, new));
    }
}

/// Deletes a sheet; what referred to it becomes #REF!.
pub fn delete(wb: &mut Workbook, i: usize) {
    let name = wb.sheets[i].name.clone();
    wb.sheets.remove(i);
    crate::names::rewrite(wb, false, &|f| invalidate_sheet(f, &name));
    wb.rewrite_rules(&|_, f| invalidate_sheet(f, &name));
    // formulas may have used the sheet's own names
    crate::names::refresh(wb);
    crate::tables::touch_formulas(wb);
    for s in &mut wb.sheets {
        change_formulas(s, &|f| invalidate_sheet(f, &name));
    }
    if wb.active > i {
        wb.active -= 1;
    }
    wb.active = wb.active.min(wb.sheets.len() - 1);
}

/// Takes copies of sheets of `src` (in the order given) into `dst`, before its sheet `at`.
/// Returns where they are now, and what the person should know about them.
///
/// Formulas that use a sheet left behind become links to the source's file or, where it has
/// none yet, keep their results. Charts, PivotTables and lists that use one bring its values with
/// them, on a hidden sheet.
pub fn bring(dst: &mut Workbook, src: &Workbook, which: &[usize], at: usize) -> (Vec<usize>, Vec<String>) {
    let mut wb = src.clone();
    let mut notes = vec![];
    let chosen: Vec<usize> = which.iter().copied().filter(|i| *i < wb.sheets.len()).collect();
    let outside: Vec<String> = (0..wb.sheets.len()).filter(|i| !chosen.contains(i)).map(|i| wb.sheets[i].name.clone()).collect();
    let is_out = |n: &str| outside.iter().any(|o| same(o, n));

    // ---- names of sheets and tables that are taken in the other workbook
    for i in &chosen {
        let own = wb.sheets[*i].name.clone();
        let base = match own.rsplit_once(" (") {
            Some((b, n)) if n.strip_suffix(')').is_some_and(|n| n.parse::<u32>().is_ok()) => b.to_string(),
            _ => own.clone(),
        };
        let mut new = own.clone();
        let mut k = 2;
        while dst.sheet_index(&new).is_some() || wb.sheets.iter().enumerate().any(|(j, s)| j != *i && same(&s.name, &new)) {
            let end = format!(" ({})", k);
            new = base.chars().take(31 - end.len()).collect::<String>() + &end;
            k += 1;
        }
        rename(&mut wb, *i, &new);
        for t in 0..wb.sheets[*i].tables.len() {
            let name = wb.sheets[*i].tables[t].name.clone();
            let taken = |w: &Workbook, n: &str| crate::tables::find(w, n).is_some() || w.names.iter().any(|d| same(&d.name, n));
            if taken(dst, &name) {
                let stem = name.trim_end_matches(|c: char| c.is_ascii_digit()).to_string();
                let free = (1..).map(|k| format!("{}{}", stem, k)).find(|n| !taken(dst, n) && !taken(&wb, n)).unwrap();
                let _ = crate::tables::rename(&mut wb, *i, t, &free);
            }
        }
    }

    // ---- formulas that use what's left behind
    let plain = src.sheets.iter().any(|s| !s.tables.is_empty() && is_out(&s.name));
    let book = src.path.as_ref().map(|p| {
        let dir = p.parent().map(|d| d.to_string_lossy().to_string()).filter(|d| !d.is_empty()).map(|d| format!("{}/", d.trim_end_matches('/'))).unwrap_or_default();
        format!("{}[{}]", dir, p.file_name().map(|n| n.to_string_lossy().to_string()).unwrap_or_default())
    });
    let uses = |f: &str| {
        let hit = std::cell::Cell::new(false);
        if f.contains('!') {
            parser::rewrite_refs(f, |r| {
                hit.set(hit.get() | r.sheet.as_deref().is_some_and(is_out));
                r.clone()
            });
            parser::rewrite_names(f, |n| {
                hit.set(hit.get() | crate::names::split(n).0.as_deref().is_some_and(is_out));
                None
            });
        }
        hit.get()
    };
    // names of the whole workbook that end up outside
    let away: Vec<String> = wb.names.iter().filter(|d| uses(&d.refers)).map(|d| d.name.clone()).collect();
    let uses_away = |f: &str| {
        let hit = std::cell::Cell::new(false);
        if !away.is_empty() {
            parser::rewrite_names(f, |n| {
                hit.set(hit.get() | away.iter().any(|a| same(a, n)));
                None
            });
        }
        hit.get()
    };
    let (mut linked, mut kept) = (0, 0);
    for i in &chosen {
        let mut found: Vec<((u32, u32), String)> = vec![];
        for (k, c) in wb.sheets[*i].cells.iter() {
            let Some(f) = &c.formula else { continue };
            let g = if plain { crate::tables::to_plain(&wb, *i, k.0, k.1, f) } else { std::borrow::Cow::Borrowed(f.as_str()) };
            let f = if uses(&g) { &g } else { f.as_str() };
            if uses(f) || uses_away(f) {
                found.push((*k, f.to_string()));
            }
        }
        for (k, f) in found {
            let link = book.as_ref().filter(|_| !uses_away(&f)).map(|b| parser::rewrite_refs(&f, |r| {
                let mut n = r.clone();
                if let Some(s) = r.sheet.as_ref().filter(|s| is_out(s)) {
                    n.sheet = Some(format!("{}{}", b, s));
                }
                n
            }));
            let c = wb.sheets[*i].cells.get_mut(&k).unwrap();
            match link.filter(|g| crate::links::has_external(g) && !uses(g)) {
                Some(g) => {
                    c.ast = parse(&g).ok().map(Arc::new);
                    c.formula = Some(g);
                    linked += 1;
                }
                None => {
                    c.ast = None;
                    c.formula = None;
                    kept += 1;
                }
            }
        }
    }
    let formulas = |n: usize| if n == 1 { "1 formula uses".to_string() } else { format!("{} formulas use", n) };
    if linked > 0 {
        notes.push(format!("{} sheets that weren't copied, so {} now linked to {}.", formulas(linked), if linked == 1 { "it's" } else { "they're" }, src.path.as_ref().and_then(|p| p.file_name()).map(|n| n.to_string_lossy().to_string()).unwrap_or_default()));
    }
    if kept > 0 {
        notes.push(format!("{} something that wasn't copied and can't be linked to, so {} kept as the result.", formulas(kept), if kept == 1 { "it was" } else { "they were" }));
    }

    // ---- charts, PivotTables and rules that do: the values come along
    let mut wanted: BTreeMap<String, Vec<Range>> = BTreeMap::new();
    let mut only = Workbook::plain();
    only.sheets = chosen.iter().map(|i| wb.sheets[*i].clone()).collect();
    only.for_each_ref_mut(|r: &mut DataRef| {
        if is_out(&r.sheet) {
            wanted.entry(r.sheet.to_lowercase()).or_default().push(r.range);
        }
        true
    });
    let from_rules = std::cell::RefCell::new(&mut wanted);
    only.rewrite_rules(&|_, f| {
        parser::rewrite_refs(f, |r| {
            if let Some(s) = r.sheet.as_ref().filter(|s| is_out(s) && !r.invalid) {
                from_rules.borrow_mut().entry(s.to_lowercase()).or_default().push(r.range());
            }
            r.clone()
        })
    });
    let mut extra = vec![];
    for (name, ranges) in &wanted {
        let Some(o) = src.sheet_index(name) else { continue };
        let from = &src.sheets[o];
        let mut k = 1;
        let new = loop {
            let end = if k == 1 { " (values)".to_string() } else { format!(" (values {})", k) };
            let n = from.name.chars().take(31 - end.len()).collect::<String>() + &end;
            if dst.sheet_index(&n).is_none() && wb.sheet_index(&n).is_none() {
                break n;
            }
            k += 1;
        };
        let mut sh = Sheet::new(&new);
        sh.hidden = true;
        let used = from.used_extent();
        for r in ranges {
            for (key, c) in from.cells.range((r.r1, 0)..=(r.r2.min(used.0), u32::MAX)).filter(|x| r.contains(x.0.0, x.0.1)) {
                sh.cells.insert(*key, Cell { formula: None, ast: None, ..c.clone() });
            }
        }
        for s in &mut only.sheets {
            // (only what isn't a cell's formula is left to point there)
            for n in s.charts.iter_mut().flat_map(|c| &mut c.named) {
                n.0 = rename_sheet(&n.0, &from.name, &new);
            }
        }
        only.for_each_ref_mut(|r| {
            if same(&r.sheet, name) {
                r.sheet = new.clone();
            }
            true
        });
        only.rewrite_rules(&|_, f| rename_sheet(f, &from.name, &new));
        notes.push(format!("A chart, PivotTable or rule uses cells on {}, so a hidden sheet with their values came along: {}.", from.name, new));
        extra.push(sh);
    }
    let mut sheets = std::mem::take(&mut only.sheets);

    // ---- names of the whole workbook
    let used = |sheets: &[Sheet], own: &str| {
        let hit = std::cell::Cell::new(false);
        let look = |f: &str| {
            parser::rewrite_names(f, |n| {
                hit.set(hit.get() | same(n, own));
                None
            });
        };
        for s in sheets {
            s.cells.values().filter_map(|c| c.formula.as_deref()).take_while(|_| !hit.get()).for_each(look);
            s.validations.iter().flat_map(|v| [&v.f1, &v.f2]).filter_map(|f| f.trim().strip_prefix('=')).for_each(look);
            for c in &s.cond_formats {
                c.rule.clone().map_formulas(&|f| {
                    look(f);
                    f.to_string()
                });
            }
            s.charts.iter().flat_map(|c| &c.named).for_each(|n| look(&n.0));
            s.names.iter().for_each(|d| look(&d.refers));
        }
        hit.get()
    };
    let mut take: Vec<crate::names::DefinedName> = vec![];
    loop {
        let more: Vec<_> = wb.names.iter().filter(|d| !take.iter().any(|t| same(&t.name, &d.name)) && !uses(&d.refers)).filter(|d| used(&sheets, &d.name) || {
            let hit = std::cell::Cell::new(false);
            for t in &take {
                parser::rewrite_names(&t.refers, |n| {
                    hit.set(hit.get() | same(n, &d.name));
                    None
                });
            }
            hit.get()
        }).cloned().collect();
        if more.is_empty() {
            break;
        }
        take.extend(more);
    }
    for d in take {
        match dst.names.iter().find(|x| same(&x.name, &d.name)) {
            Some(x) if x.refers == d.refers => {}
            // it means something else there: the copies have it to themselves
            Some(_) => sheets.iter_mut().filter(|s| !s.names.iter().any(|x| same(&x.name, &d.name))).for_each(|s| s.names.push(d.clone())),
            None if crate::tables::find(dst, &d.name).is_some() => sheets.iter_mut().for_each(|s| s.names.push(d.clone())),
            None => dst.names.push(d),
        }
    }

    // ---- looks
    let mut map: HashMap<u32, u32> = HashMap::new();
    let mut used_styles = vec![];
    let count = sheets.len();
    sheets.extend(extra);
    for sh in &mut sheets {
        let mut id = |old: u32| {
            *map.entry(old).or_insert_with(|| {
                let s = src.styles.get(old as usize).cloned().unwrap_or_default();
                used_styles.extend(s.cell_style.clone());
                dst.intern_style(s)
            })
        };
        sh.cells.for_each_mut(|_, c| c.style = id(c.style));
        sh.row_styles.values_mut().chain(sh.col_styles.values_mut()).for_each(|s| *s = id(*s));
        for t in &sh.tables {
            if let Some(n) = &t.style {
                if let Some(s) = src.table_styles.iter().find(|s| same(&s.name, n)).filter(|_| !dst.table_styles.iter().any(|s| same(&s.name, n))) {
                    dst.table_styles.push(s.clone());
                }
            }
        }
    }
    for s in crate::cell_styles::in_file(src) {
        if used_styles.iter().any(|u| same(u, &s.name)) && crate::cell_styles::find(dst, &s.name).is_none() {
            crate::cell_styles::store(dst, None, s);
        }
    }

    // ---- into the workbook
    let at = at.min(dst.sheets.len());
    let clash: Vec<bool> = sheets.iter().map(|s| s.slicers.iter().any(|x| crate::slicer::all(dst).any(|y| same(&x.name, &y.name) || same(&x.cache, &y.cache)))).collect();
    let behind: Vec<Sheet> = sheets.split_off(count);
    dst.sheets.extend(behind);
    for (k, mut s) in sheets.into_iter().enumerate() {
        s.cells.mark_all_changed();
        dst.sheets.insert(at + k, s);
    }
    if dst.active >= at {
        dst.active = (dst.active + count).min(dst.sheets.len() - 1);
    }
    for (k, c) in clash.iter().take(count).enumerate() {
        if *c {
            crate::slicer::rename_copies(dst, at + k);
        }
    }
    crate::names::refresh(dst);
    crate::tables::touch_formulas(dst);
    (( at..at + count).collect(), notes)
}

/// A workbook of its own with copies of some sheets.
pub fn separate(src: &Workbook, which: &[usize]) -> (Workbook, Vec<String>) {
    let mut wb = Workbook::plain();
    wb.theme = src.theme.clone();
    wb.set_default_style(src.styles.first().cloned().unwrap_or_default());
    wb.cell_styles = src.cell_styles.clone();
    wb.manual_calc = src.manual_calc;
    (wb.iterate, wb.iterate_count, wb.iterate_delta) = (src.iterate, src.iterate_count, src.iterate_delta);
    // out of the way, as the copies may have its name
    wb.sheets[0].name = "\u{1}".into();
    let (at, notes) = bring(&mut wb, src, which, 0);
    wb.sheets.remove(at.len());
    wb.active = 0;
    if wb.sheets.iter().take(at.len()).all(|s| s.hidden) {
        wb.sheets[0].hidden = false;
    }
    crate::names::refresh(&mut wb);
    wb.dirty = true;
    (wb, notes)
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::value::Value;

    fn book() -> Workbook {
        let mut wb = Workbook::new();
        wb.sheets[0].name = "Data".into();
        wb.sheets.push(Sheet::new("Sums"));
        wb.sheets.push(Sheet::new("More"));
        wb.set_input(0, 0, 0, "5");
        wb.set_input(0, 1, 0, "7");
        wb.set_input(1, 0, 0, "=SUM(Data!A1:A2)");
        wb.set_input(1, 1, 0, "=A1*Rate");
        wb.set_input(1, 2, 0, "=More!A1+1");
        wb.set_input(2, 0, 0, "3");
        crate::names::set(&mut wb, None, None, "Rate", "More!$A$1", "").unwrap();
        crate::ops::modify_style(&mut wb, 1, Range::cell(0, 0), |s| s.bold = true);
        wb.recalc_full();
        wb
    }

    #[test]
    fn to_another_workbook() {
        let mut src = book();
        src.path = Some("/tmp/My Book.xlsx".into());
        let mut dst = Workbook::new();
        dst.sheets[0].name = "Data".into();
        dst.set_input(0, 0, 0, "100");
        let (at, notes) = bring(&mut dst, &src, &[0, 1], 1);
        assert_eq!(at, [1, 2]);
        assert_eq!(dst.sheets.iter().map(|s| s.name.as_str()).collect::<Vec<_>>(), ["Data", "Data (2)", "Sums"]);
        dst.recalc_full();
        let f = |r| dst.sheets[2].cells.get(&(r, 0)).unwrap().formula.clone();
        // it goes on using the sheet that came with it
        assert_eq!(f(0).unwrap(), "SUM('Data (2)'!A1:A2)");
        assert_eq!(dst.sheets[2].value(0, 0), Value::Number(12.0));
        assert_eq!(f(2).unwrap(), "'/tmp/[My Book.xlsx]More'!A1+1");
        assert_eq!(dst.sheets[2].value(2, 0), Value::Number(4.0));
        assert_eq!(dst.sheets[2].value(1, 0), Value::Number(36.0));
        assert!(dst.style(dst.sheets[2].style_id(0, 0)).bold);
        assert_eq!(notes.len(), 2, "{notes:?}");
        assert_eq!(src.sheets[0].name, "Data");
    }

    #[test]
    fn on_its_own() {
        let src = book();
        let (mut wb, notes) = separate(&src, &[1]);
        wb.recalc_full();
        assert_eq!(wb.sheets.len(), 1);
        assert_eq!(wb.sheets[0].name, "Sums");
        // never saved, so there's nothing to link to: the results stay
        assert_eq!(wb.sheets[0].value(0, 0), Value::Number(12.0));
        assert_eq!(wb.sheets[0].value(2, 0), Value::Number(4.0));
        assert_eq!(notes.len(), 1);
        let (mut all, notes) = separate(&src, &[0, 1, 2]);
        all.recalc_full();
        assert!(notes.is_empty(), "{notes:?}");
        assert_eq!(all.names.len(), 1);
        assert_eq!(all.sheets[1].value(1, 0), Value::Number(36.0));
    }

    #[test]
    fn charts_bring_their_values() {
        let mut src = book();
        let ch = crate::chart::Chart { series: crate::chart::build_series(&src, "Data", Range { r1: 0, c1: 0, r2: 1, c2: 0 }, Default::default(), None).0, ..Default::default() };
        src.sheets[1].charts.push(ch);
        let (wb, _) = separate(&src, &[1]);
        assert_eq!(wb.sheets.len(), 2);
        assert!(wb.sheets[1].hidden);
        let v = wb.sheets[0].charts[0].series[0].vals.as_ref().unwrap();
        assert_eq!(v.sheet, "Data (values)");
        assert_eq!(crate::chart::ref_values_ex(&wb, v, true).len(), 2);
        assert_eq!(wb.sheets[1].value(1, 0), Value::Number(7.0));
    }
}
