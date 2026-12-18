//! Convert to Text, Values and Formats paste, and manual page breaks.

use tabula::address::Range;
use tabula::ops::{self, PasteOpts, PasteWhat};
use tabula::value::Value;
use tabula::workbook::{FitMode, Workbook};

fn dir() -> std::path::PathBuf {
    let d = std::env::temp_dir().join("tabula_round9_test");
    std::fs::create_dir_all(&d).unwrap();
    d
}

#[test]
fn convert_to_text_keeps_what_is_shown_as_text() {
    let mut wb = Workbook::new();
    wb.set_input(0, 0, 0, "00123");
    wb.set_input(0, 1, 0, "4567");
    wb.set_input(0, 2, 0, "=A2*2");
    wb.set_input(0, 0, 1, "12.5");
    wb.set_input(0, 1, 1, "hello");
    wb.recalc();
    ops::convert_to_text(&mut wb, 0, Range::new(0, 0, 1_048_575, 1));
    let sh = &wb.sheets[0];
    assert_eq!(sh.value(1, 0), Value::Text("4567".into()));
    assert_eq!(sh.value(2, 0), Value::Text("9134".into()));
    assert!(sh.get(2, 0).unwrap().formula.is_none());
    assert_eq!(sh.value(0, 1), Value::Text("12.5".into()));
    assert_eq!(sh.value(1, 1), Value::Text("hello".into()));
    assert_eq!(wb.style(sh.style_id(1, 0)).num_fmt, "@");
    // nothing spilt into the neighbouring column
    assert!(sh.value(1, 2).is_empty());
}

#[test]
fn paste_values_and_formats() {
    let mut wb = Workbook::new();
    wb.set_input(0, 0, 0, "5");
    wb.set_input(0, 1, 0, "=A1*3");
    let mut st = wb.style(0).clone();
    st.bold = true;
    st.num_fmt = "0.00".into();
    let sid = wb.intern_style(st);
    wb.sheets[0].cell_mut(1, 0).style = sid;
    wb.recalc();
    let clip = ops::copy(&wb, 0, Range::new(1, 0, 1, 0), false);
    ops::paste(&mut wb, &clip, 0, Range::cell(4, 2), PasteOpts { what: PasteWhat::ValuesAndFormats, ..Default::default() });
    let c = wb.sheets[0].get(4, 2).unwrap();
    assert!(c.formula.is_none());
    assert_eq!(c.value, Value::Number(15.0));
    let s = wb.style(c.style);
    assert!(s.bold);
    assert_eq!(s.num_fmt, "0.00");
}

fn tall() -> Workbook {
    let mut wb = Workbook::new();
    for r in 0..200 {
        wb.set_input(0, r, 0, &r.to_string());
        wb.set_input(0, r, 3, "x");
    }
    wb
}

#[test]
fn manual_breaks_start_new_pages() {
    let mut wb = tall();
    let area = tabula::print::sheet_area(&wb, 0, false).unwrap();
    let auto = tabula::print::paginate(&wb, 0, area).unwrap();
    let first_auto = auto.row_blocks[1][0];
    assert!(first_auto > 20);
    wb.sheets[0].page.row_breaks = vec![10];
    wb.sheets[0].page.col_breaks = vec![2];
    let p = tabula::print::paginate(&wb, 0, area).unwrap();
    assert_eq!(p.row_blocks[1][0], 10);
    assert_eq!(p.col_blocks.len(), 2);
    assert_eq!(p.col_blocks[1][0], 2);
    // fitting to a page ignores manual breaks, as Excel does
    wb.sheets[0].page.fit = FitMode::OnePage;
    let f = tabula::print::paginate(&wb, 0, area).unwrap();
    assert_eq!(f.row_blocks.len(), 1);
    assert_eq!(f.col_blocks.len(), 1);
}

#[test]
fn breaks_and_view_round_trip_and_follow_inserted_rows() {
    let mut wb = tall();
    wb.sheets[0].page.row_breaks = vec![10, 50];
    wb.sheets[0].page.col_breaks = vec![2];
    wb.sheets[0].page_break_preview = true;
    wb.sheets[0].print_area = Some(Range::new(0, 0, 150, 3));
    let p = dir().join("breaks.xlsx");
    tabula::io::save(&wb, &p).unwrap();
    let mut back = tabula::io::open(&p).unwrap();
    assert_eq!(back.sheets[0].page.row_breaks, vec![10, 50]);
    assert_eq!(back.sheets[0].page.col_breaks, vec![2]);
    assert!(back.sheets[0].page_break_preview);
    ops::insert_delete(&mut back, 0, tabula::formula::refs::Axis::Rows, 5, 3);
    assert_eq!(back.sheets[0].page.row_breaks, vec![13, 53]);
    assert_eq!(back.sheets[0].print_area, Some(Range::new(0, 0, 153, 3)));
    ops::insert_delete(&mut back, 0, tabula::formula::refs::Axis::Rows, 12, -2);
    assert_eq!(back.sheets[0].page.row_breaks, vec![12, 51]);
}
