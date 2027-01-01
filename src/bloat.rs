//! Review > Find Unused Data: whole sheets that have nothing to do with the rest of the workbook,
//! for the user to go through and delete.
//!
//! A sheet is listed only when nothing on it is used by another sheet and it takes nothing from
//! elsewhere. One used cell is enough to keep a sheet off the list: a sheet of data from another
//! system is often only partly used, and the rest of it isn't waste.

use crate::address::Range;
use crate::formula::Expr;
use crate::formula::engine::formula_refs;
use crate::workbook::{Sheet, Workbook};

#[derive(Clone, Debug)]
pub struct Finding {
    pub sheet: String,
    pub detail: String,
    /// There's nothing on it, so deleting it can't take anything away.
    pub empty: bool,
}

#[derive(Clone, Debug, Default)]
pub struct Report {
    pub findings: Vec<Finding>,
    /// Formulas with INDIRECT or OFFSET, which can reach cells no one can tell from their text.
    pub indirect: usize,
}

fn count(n: usize, one: &str, many: &str) -> String {
    format!("{} {}", crate::numfmt::format_number(n as f64, "#,##0").text, if n == 1 { one } else { many })
}

/// Places in this workbook that a formula links to, as in =HYPERLINK("#Sheet2!A1").
fn links_in(e: &Expr, out: &mut Vec<String>) {
    match e {
        Expr::Str(s) => out.extend(s.strip_prefix('#').map(str::to_string)),
        Expr::Func(_, a) => a.iter().for_each(|x| links_in(x, out)),
        Expr::Call(f, a) => {
            links_in(f, out);
            a.iter().for_each(|x| links_in(x, out));
        }
        Expr::Neg(x) | Expr::Pct(x) => links_in(x, out),
        Expr::Bin(_, a, b) | Expr::Range(a, b) => {
            links_in(a, out);
            links_in(b, out);
        }
        _ => {}
    }
}

/// What a sheet is joined to: other sheets, by number, and whether it uses other workbooks.
#[derive(Default)]
struct Joined {
    to: std::collections::HashSet<usize>,
    outside: bool,
    indirect: usize,
}

fn joined(wb: &Workbook, s: usize) -> Joined {
    use rayon::prelude::*;
    let sh = &wb.sheets[s];
    let formulas: Vec<_> = sh.cells.iter().filter(|(_, c)| c.formula.is_some()).collect();
    let mut all = formulas
        .par_chunks(2048)
        .map(|part| {
            let mut j = Joined::default();
            for ((r, c), cell) in part {
                let text = cell.formula.as_deref().unwrap_or("");
                j.outside |= crate::links::has_external(text);
                let Some(ast) = &cell.ast else {
                    // one Tabula can't read: any sheet it names counts
                    let low = text.to_lowercase();
                    j.to.extend((0..wb.sheets.len()).filter(|t| {
                        let n = wb.sheets[*t].name.to_lowercase();
                        low.contains(&format!("{}!", n)) || low.contains(&format!("{}'!", n.replace('\'', "''")))
                    }));
                    continue;
                };
                let f = formula_refs(wb, (s, *r, *c), ast);
                j.to.extend(f.refs.iter().map(|x| x.0));
                if f.dynamic {
                    j.indirect += 1;
                    // where it reaches now
                    j.to.extend(crate::trace::feeds(wb, &crate::trace::Node::cell(s, *r, *c)).into_iter().filter_map(|l| l.node).map(|n| n.sheet));
                }
                if text.contains("\"#") {
                    let mut v = vec![];
                    links_in(ast, &mut v);
                    j.to.extend(v.iter().filter_map(|p| crate::weblinks::place(wb, s, p)).map(|x| x.0));
                }
            }
            j
        })
        .reduce(Joined::default, |mut a, b| {
            a.to.extend(b.to);
            a.outside |= b.outside;
            a.indirect += b.indirect;
            a
        });
    // charts, PivotTables and links on the sheet
    let mut refs = vec![];
    for c in &sh.charts {
        refs.extend(c.series.iter().flat_map(|s| [&s.name_ref, &s.cats, &s.vals]).flatten().chain(&c.source).chain(c.named.iter().map(|n| &n.1)));
    }
    refs.extend(sh.pivots.iter().map(|p| &p.source));
    refs.extend(sh.kept_pivots.iter().filter_map(|p| p.source.as_ref()));
    all.to.extend(refs.into_iter().filter_map(|r| wb.sheet_index(&r.sheet)));
    all.to.extend(sh.links.iter().filter(|l| l.target.is_empty()).filter_map(|l| crate::weblinks::place(wb, s, &l.place)).map(|x| x.0));
    // a slicer filters tables and PivotTables wherever they are, so what it's for stays
    all.outside |= !sh.slicers.is_empty() || sh.kept_pivots.iter().any(|p| p.source.is_none());
    all.to.remove(&s);
    all
}

fn blank(sh: &Sheet) -> bool {
    sh.cells.iter().all(|c| c.1.is_blank()) && sh.charts.is_empty() && sh.pivots.is_empty() && sh.kept_pivots.is_empty() && sh.slicers.is_empty() && sh.comments.is_empty() && !sh.chartsheet
}

pub fn review(wb: &Workbook) -> Report {
    let n = wb.sheets.len();
    let mut by: Vec<Joined> = (0..n).map(|s| joined(wb, s)).collect();
    // data validation and conditional formatting (looked at in a copy, as the way to visit their
    // formulas can change them)
    let rules = std::cell::RefCell::new(vec![]);
    wb.clone().rewrite_rules(&|own, f| {
        if let (Some(s), Ok(e)) = (wb.sheet_index(own), crate::formula::parse(f)) {
            rules.borrow_mut().extend(formula_refs(wb, (s, 0, 0), &e).refs.into_iter().map(|(t, _): (usize, Range)| (s, t)).filter(|(s, t)| s != t));
        }
        f.to_string()
    });
    for (s, t) in rules.into_inner() {
        by[s].to.insert(t);
    }

    let mut report = Report { indirect: by.iter().map(|j| j.indirect).sum(), ..Default::default() };
    let filled = wb.sheets.iter().filter(|s| !blank(s)).count();
    for (s, sh) in wb.sheets.iter().enumerate() {
        let used = by.iter().any(|j| j.to.contains(&s));
        if used || !by[s].to.is_empty() || by[s].outside || n < 2 {
            continue;
        }
        let empty = blank(sh);
        // the only sheet with anything on it is the workbook
        if !empty && filled < 2 {
            continue;
        }
        let cells = sh.cells.iter().filter(|c| !c.1.is_blank()).count();
        let formulas = sh.cells.iter().filter(|c| c.1.formula.is_some()).count();
        let mut detail = if empty {
            "There's nothing on it, and nothing uses it.".to_string()
        } else {
            let mut what = count(cells, "filled cell", "filled cells");
            if !sh.charts.is_empty() {
                what.push_str(&format!(" and {}", count(sh.charts.len(), "chart", "charts")));
            }
            format!("{}. Nothing in the workbook uses it, and it takes no data from elsewhere{}.", what, if formulas > 0 { ": its formulas only use the sheet itself" } else { "" })
        };
        if sh.hidden {
            detail.push_str(" It's hidden.");
        }
        report.findings.push(Finding { sheet: sh.name.clone(), detail, empty });
    }
    report.findings.sort_by_key(|f| !f.empty);
    report
}

/// Deletes the sheets chosen. Returns those that had to stay.
pub fn delete(wb: &mut Workbook, which: &[String]) -> Vec<String> {
    let mut left = vec![];
    for s in which {
        let Some(si) = wb.sheet_index(s) else { continue };
        if wb.sheets.iter().enumerate().any(|(i, x)| i != si && !x.hidden) {
            crate::sheetcopy::delete(wb, si);
        } else {
            left.push(format!("{} (a workbook needs at least one sheet that shows)", s));
        }
    }
    left
}

#[cfg(test)]
mod tests {
    use super::*;

    fn book(sheets: &[&str]) -> Workbook {
        let mut wb = Workbook::new();
        wb.sheets = sheets.iter().map(|n| Sheet::new(n)).collect();
        wb
    }

    fn names(wb: &Workbook) -> Vec<String> {
        review(wb).findings.iter().map(|f| f.sheet.clone()).collect()
    }

    #[test]
    fn only_sheets_with_no_connections() {
        let mut wb = book(&["Finance", "Report", "Old", "Sums", "Blank", "Linked", "Lists"]);
        for r in 0..30 {
            // a wide import, of which one column is used
            for c in 0..12 {
                wb.set_input(0, r, c, &(r * c).to_string());
            }
            wb.set_input(0, r, 20, "spare block");
            wb.set_input(2, r, 0, "1");
            wb.set_input(3, r, 0, "2");
            wb.set_input(6, r, 0, "Yes");
        }
        wb.set_input(1, 0, 0, "=SUM(Finance!C1:C30)");
        wb.set_input(1, 5, 5, "a note nothing uses");
        wb.set_input(3, 0, 2, "=SUM(A1:A30)");
        // takes its data from another workbook
        wb.set_input(5, 0, 0, "='/data/[Other.xlsx]Sheet1'!A1");
        // a list for data validation on another sheet
        wb.sheets[1].validations.push(crate::validation::Validation { f1: "=Lists!$A$1:$A$3".into(), ..Default::default() });
        // unused names don't matter either way
        crate::names::set(&mut wb, None, None, "Unused", "Finance!$A$1", "").unwrap();
        wb.recalc_full();
        assert_eq!(names(&wb), ["Blank", "Old", "Sums"]);
        assert!(review(&wb).findings[0].empty);
        let all = names(&wb);
        assert!(delete(&mut wb, &all).is_empty());
        wb.recalc_full();
        assert_eq!(wb.sheets.iter().map(|s| s.name.as_str()).collect::<Vec<_>>(), ["Finance", "Report", "Linked", "Lists"]);
        assert_eq!(wb.sheets[1].value(0, 0), crate::value::Value::Number(870.0));
        assert!(names(&wb).is_empty());
    }

    #[test]
    fn one_way_is_enough() {
        // used through a name, through INDIRECT, by a link, by a formula that can't be read, and a
        // hidden sheet that only takes from others
        let mut wb = book(&["Main", "Named", "Far", "It's here", "Odd", "Hidden"]);
        for s in 1..5 {
            wb.set_input(s, 0, 0, "5");
        }
        crate::names::set(&mut wb, None, None, "Rate", "Named!$A$1", "").unwrap();
        wb.set_input(0, 0, 0, "=Rate*2");
        wb.set_input(0, 1, 0, "=SUM(INDIRECT(\"Far!A1:A9\"))");
        wb.set_input(0, 2, 0, "=HYPERLINK(\"#'It''s here'!A1\",\"Go\")");
        wb.set_cell_formula(0, 3, 0, Some("SUM(Odd!A1#)".into()), crate::value::Value::Number(5.0));
        wb.set_input(5, 0, 0, "=Main!A1");
        wb.sheets[5].hidden = true;
        wb.recalc_full();
        assert!(wb.sheets[0].get(3, 0).unwrap().ast.is_none());
        assert_eq!((names(&wb).len(), review(&wb).indirect), (0, 1), "{:?}", names(&wb));
    }
}
