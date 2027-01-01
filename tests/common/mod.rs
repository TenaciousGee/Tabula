//! Compares two workbooks the way a person would: what each cell shows and how it looks.
#![allow(dead_code)]
use tabula::value::Value;
use tabula::workbook::*;

/// Differences between two workbooks, described. `loose` allows for what another program
/// changes when it converts a file (sizes to a pixel or two, formats spelt another way).
pub fn differences(a: &Workbook, b: &Workbook, loose: bool) -> Vec<String> {
    let mut out = vec![];
    if a.sheets.len() != b.sheets.len() {
        return vec![format!("{} sheets, {} sheets", a.sheets.len(), b.sheets.len())];
    }
    for (i, (x, y)) in a.sheets.iter().zip(&b.sheets).enumerate() {
        let mut say = |w: String| out.push(format!("{}: {}", x.name, w));
        if x.name != y.name || x.hidden != y.hidden || x.tab_color != y.tab_color || x.show_gridlines != y.show_gridlines || (x.zoom - y.zoom).abs() > 0.005 {
            say(format!("name, colour or view: {:?} {:?}", (&x.name, x.hidden, x.tab_color, x.show_gridlines, x.zoom), (&y.name, y.hidden, y.tab_color, y.show_gridlines, y.zoom)));
        }
        if (x.freeze_rows, x.freeze_cols) != (y.freeze_rows, y.freeze_cols) {
            say("frozen panes".into());
        }
        let (r1, c1) = x.used_extent();
        let (r2, c2) = y.used_extent();
        let (rows, cols) = (r1.max(r2) + 2, c1.max(c2) + 2);
        let near = if loose { 1.6 } else { 0.51 };
        for c in 0..cols {
            if (x.col_width(c) - y.col_width(c)).abs() > near || x.col_hidden(c) != y.col_hidden(c) || x.col_outline.get(&c) != y.col_outline.get(&c) {
                say(format!("column {}: {} {} hidden {} {}", c, x.col_width(c), y.col_width(c), x.col_hidden(c), y.col_hidden(c)));
            }
        }
        for r in 0..rows {
            if (!loose && (x.row_height(r) - y.row_height(r)).abs() > near) || x.row_hidden(r) != y.row_hidden(r) || x.row_outline.get(&r) != y.row_outline.get(&r) {
                say(format!("row {}: {} {} hidden {} {}", r, x.row_height(r), y.row_height(r), x.row_hidden(r), y.row_hidden(r)));
            }
            for c in 0..cols {
                let at = format!("{}{}", tabula::address::col_to_letters(c), r + 1);
                let (v, w) = (x.value(r, c), y.value(r, c));
                let same = match (&v, &w) {
                    (Value::Number(p), Value::Number(q)) => (p - q).abs() <= 1e-9 * p.abs().max(1.0),
                    _ => v == w,
                };
                if !same {
                    say(format!("{} value {:?} {:?}", at, v, w));
                }
                let f = |s: &Sheet| s.get(r, c).and_then(|c| c.formula.clone());
                if f(x) != f(y) {
                    say(format!("{} formula {:?} {:?}", at, f(x), f(y)));
                }
                let (mut s, mut t) = (a.style(x.style_id(r, c)).clone(), b.style(y.style_id(r, c)).clone());
                let (p, q) = (a.display(i, r, c), b.display(i, r, c));
                if (&p.text, p.color) != (&q.text, q.color) {
                    say(format!("{} shows {:?} {:?} ({} / {})", at, p.text, q.text, s.num_fmt, t.num_fmt));
                }
                if loose {
                    // spelt another way, but shown the same (checked above)
                    t.num_fmt = s.num_fmt.clone();
                    t.fixed_date = s.fixed_date;
                    // automatic text colour is black either way
                    s.font_color = s.font_color.filter(|c| *c != 0);
                    t.font_color = t.font_color.filter(|c| *c != 0);
                }
                if s != t {
                    let (s, t) = (format!("{:?}", s), format!("{:?}", t));
                    let d: Vec<String> = s.split(", ").zip(t.split(", ")).filter(|x| x.0 != x.1).map(|x| format!("{} / {}", x.0, x.1)).collect();
                    say(format!("{} style {}", at, d.join("; ")));
                }
            }
        }
        let sorted = |s: &Sheet| {
            let mut m = s.merges.clone();
            m.sort_by_key(|m| (m.r1, m.c1));
            m
        };
        if sorted(x) != sorted(y) {
            say(format!("merges {:?} {:?}", x.merges, y.merges));
        }
        if x.cond_formats != y.cond_formats {
            say(format!("conditional formats\n      {:?}\n      {:?}", x.cond_formats, y.cond_formats));
        }
        if x.autofilter != y.autofilter || x.filtered_rows != y.filtered_rows {
            say(format!("filter {:?} {:?}", x.autofilter, y.autofilter));
        }
        if x.comments != y.comments {
            say("notes".into());
        }
        if !loose && x.page != y.page {
            say(format!("page {:?} {:?}", x.page, y.page));
        }
        if x.print_area != y.print_area {
            say("print area".into());
        }
    }
    out
}
