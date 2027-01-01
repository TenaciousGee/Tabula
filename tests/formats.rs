//! Formatting carried in from Excel files, and kept when Tabula saves them.

use std::path::Path;
use tabula::workbook::*;

fn resave(wb: &Workbook, name: &str) -> Workbook {
    let p = std::env::temp_dir().join(format!("tabula_{}_{}.xlsx", name, std::process::id()));
    tabula::io::save(wb, &p).unwrap();
    let back = tabula::io::open(&p).unwrap();
    let _ = std::fs::remove_file(p);
    back
}

/// Every cell's look, row and column formats, rules and view settings.
fn same(a: &Workbook, b: &Workbook) {
    assert_eq!(a.sheets.len(), b.sheets.len());
    assert_eq!(a.style(0), b.style(0), "default style");
    for (x, y) in a.sheets.iter().zip(&b.sheets) {
        for r in 0..60 {
            assert_eq!(x.row_height(r), y.row_height(r), "{} row {}", x.name, r);
            for c in 0..20 {
                assert_eq!(a.style(x.style_id(r, c)), b.style(y.style_id(r, c)), "{} {:?}", x.name, (r, c));
            }
        }
        for c in 0..30 {
            assert_eq!(x.col_width(c), y.col_width(c), "{} column {}", x.name, c);
        }
        assert_eq!((x.show_gridlines, x.zoom), (y.show_gridlines, y.zoom));
        assert_eq!(x.cond_formats, y.cond_formats);
        assert_eq!(x.merges, y.merges);
    }
}

#[test]
fn excel_formatting_is_read_and_kept() {
    let wb = tabula::io::open(Path::new("tests/data/excel_formats.xlsx")).unwrap();
    let s = &wb.sheets[0];
    let st = |r: u32, c: u32| wb.style(s.style_id(r, c));
    // cells based on the Comma style, whose "apply" flags are off
    assert_eq!(wb.display(0, 3, 3).text, "01/12/2026");
    assert_eq!((st(3, 3).font_name.as_str(), st(3, 3).font_size), ("Arial", 100));
    assert!(wb.display(0, 5, 3).text.contains("2,083,609"));
    assert_eq!(st(2, 3).fill, Some(0xBFBFBF));
    assert_eq!(st(8, 3).bottom.style, BorderStyle::Double);
    assert_eq!((st(21, 10).rotation, st(21, 12).rotation), (90, -90));
    let r = &wb.sheets[1];
    assert!(!r.show_gridlines);
    assert_eq!(r.zoom, 1.1);
    assert_eq!(r.cond_formats.len(), 6);
    assert_eq!(wb.style(r.style_id(8, 7)).fill, Some(0xB8CCE4)); // column H
    assert_eq!(wb.style(r.style_id(2, 7)).fill, None); // but not H3
    assert!(wb.style(r.style_id(14, 2)).fill.is_some()); // row 15
    same(&wb, &resave(&wb, "formats"));
}

#[test]
fn conditional_results() {
    let wb = tabula::io::open(Path::new("tests/data/excel_formats.xlsx")).unwrap();
    let v = tabula::condfmt::evaluate(&wb, 1, tabula::address::Range::new(0, 0, 20, 8));
    // values are 37, 74, 11, 48, 85, 22...
    assert!(v.get(&(0, 0)).is_none());
    assert_eq!((v[&(1, 0)].fill, v[&(1, 0)].bold), (Some(0xFFC7CE), true));
    assert_eq!(v[&(7, 1)].fill, Some(0x63BE7B)); // the largest
    assert!(v[&(1, 2)].icon.is_some() && !v[&(1, 2)].hide_value && v[&(1, 3)].hide_value);
    assert!(v[&(0, 5)].strike && v[&(0, 5)].borders[3].style == BorderStyle::Thin);
    assert!(v.get(&(1, 5)).is_none());
}

/// Kept results are thrown away when a cell they depend on changes.
#[test]
fn conditional_results_follow_edits() {
    let mut wb = tabula::io::open(Path::new("tests/data/excel_formats.xlsx")).unwrap();
    let area = tabula::address::Range::new(0, 0, 20, 8);
    assert!(!tabula::condfmt::evaluate(&wb, 1, area).contains_key(&(0, 0)));
    wb.set_input(1, 0, 0, "61");
    assert!(tabula::condfmt::evaluate(&wb, 1, area).contains_key(&(0, 0)));
}

/// "Align all cells" and the new-spreadsheet setting reach blank cells, and are saved.
#[test]
fn whole_workbook_alignment() {
    let mut wb = tabula::io::open(Path::new("tests/data/excel_formats.xlsx")).unwrap();
    wb.restyle_all(|s| s.v_align = VAlign::Top);
    for s in &wb.sheets {
        for (r, c) in [(0, 0), (8, 3), (14, 2), (5000, 100)] {
            assert_eq!(wb.style(s.style_id(r, c)).v_align, VAlign::Top);
        }
    }
    same(&wb, &resave(&wb, "align"));

    let mut wb = Workbook::new();
    wb.set_default_style(Style { v_align: VAlign::Top, font_name: "Arial".into(), font_size: 100, ..Default::default() });
    wb.set_input(0, 0, 0, "text");
    wb.set_input(0, 1, 0, "12");
    // a cell made to look like the usual standard must not turn into the workbook's own
    tabula::ops::modify_style(&mut wb, 0, tabula::address::Range::cell(1, 0), |s| *s = Style::default());
    let back = resave(&wb, "default");
    same(&wb, &back);
    assert_eq!(back.style(back.sheets[0].style_id(1, 0)).v_align, VAlign::Bottom);
    assert_eq!(back.style(back.sheets[0].style_id(500, 5)).font_name, "Arial");
}
