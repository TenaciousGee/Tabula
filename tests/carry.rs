//! What goes along with cells: validation, conditional formatting, notes and merged areas.
use tabula::address::Range;
use tabula::ops::{self, PasteOpts, PasteWhat};
use tabula::validation::*;
use tabula::workbook::*;

fn check(f: &str, ranges: Vec<Range>) -> Validation {
    Validation { kind: DvKind::Custom, f1: f.into(), ranges, ..Default::default() }
}

/// The rule's formula as a cell has it.
fn at(wb: &Workbook, s: usize, r: u32, c: u32) -> Option<String> {
    let v = wb.sheets[s].validation_at(r, c)?;
    let g = v.ranges[0];
    Some(format!("={}", tabula::formula::refs::shift_formula(&v.f1[1..], r as i64 - g.r1 as i64, c as i64 - g.c1 as i64)))
}

fn cond(wb: &Workbook, s: usize, r: u32, c: u32) -> Vec<String> {
    wb.sheets[s]
        .cond_formats
        .iter()
        .filter(|x| x.range.contains(r, c))
        .map(|x| match &x.rule {
            CfRule::Formula(f) => format!("={}", tabula::formula::refs::shift_formula(f.trim_start_matches('='), r as i64 - x.range.r1 as i64, c as i64 - x.range.c1 as i64)),
            r => format!("{:?}", r),
        })
        .collect()
}

fn book() -> Workbook {
    let mut wb = Workbook::new();
    wb.sheets.push(Sheet::new("Two"));
    let sh = &mut wb.sheets[0];
    sh.validations.push(check("=B1>$H$1", vec![Range::new(0, 0, 9, 0)]));
    sh.cond_formats.push(CondFormat { range: Range::new(0, 0, 9, 1), rule: CfRule::Formula("=$A1>5".into()), format: Default::default(), ..Default::default() });
    sh.comments.insert((2, 0), Comment { text: "hello".into(), ..Default::default() });
    sh.merges.push(Range::new(4, 1, 5, 2));
    for r in 0..10 {
        wb.set_input(0, r, 0, "1");
    }
    wb
}

fn text(f: &str) -> Option<String> {
    Some(f.into())
}

#[test]
fn copying() {
    let mut wb = book();
    let clip = ops::copy(&wb, 0, Range::new(2, 0, 5, 2), false);
    ops::paste(&mut wb, &clip, 0, Range::cell(20, 5), PasteOpts::default());
    assert_eq!(at(&wb, 0, 20, 5), text("=G21>$H$1"));
    assert_eq!(at(&wb, 0, 23, 5), text("=G24>$H$1"));
    assert_eq!(at(&wb, 0, 24, 5), None);
    assert_eq!(cond(&wb, 0, 21, 6), ["=$A22>5"]);
    assert_eq!(wb.sheets[0].comments[&(20, 5)].text, "hello");
    assert_eq!(wb.sheets[0].merges, [Range::new(4, 1, 5, 2), Range::new(22, 6, 23, 7)]);
    assert_eq!(at(&wb, 0, 2, 0), text("=B3>$H$1"));
    // one cell onto many, joined to the rule it came from
    let clip = ops::copy(&wb, 0, Range::cell(0, 0), false);
    ops::paste(&mut wb, &clip, 0, Range::new(30, 0, 99_999, 0), PasteOpts { what: PasteWhat::Validation, ..Default::default() });
    assert_eq!(at(&wb, 0, 70_000, 0), text("=B70001>$H$1"));
    assert!(wb.sheets[0].get(40, 0).is_none());
    assert_eq!(wb.sheets[0].validations.len(), 1);
    // cells without rules take them away
    let clip = ops::copy(&wb, 0, Range::cell(0, 8), false);
    ops::paste(&mut wb, &clip, 0, Range::cell(1, 0), PasteOpts::default());
    assert_eq!((at(&wb, 0, 1, 0), at(&wb, 0, 2, 0), cond(&wb, 0, 1, 0).len()), (None, text("=B3>$H$1"), 0));
    assert_eq!(cond(&wb, 0, 1, 1), ["=$A2>5"]);
    // values alone leave rules be
    ops::paste(&mut wb, &clip, 0, Range::cell(3, 0), PasteOpts { what: PasteWhat::Values, ..Default::default() });
    assert_eq!(at(&wb, 0, 3, 0), text("=B4>$H$1"));
}

#[test]
fn repeating_and_turning() {
    let mut wb = Workbook::new();
    wb.sheets[0].validations.push(check("=C2>0", vec![Range::cell(1, 0)]));
    wb.set_input(0, 1, 1, "x");
    let clip = ops::copy(&wb, 0, Range::new(0, 0, 1, 1), false);
    ops::paste(&mut wb, &clip, 0, Range::new(10, 0, 15, 3), PasteOpts::default());
    let have: Vec<_> = (10..16).flat_map(|r| (0..4).map(move |c| (r, c))).filter(|k| at(&wb, 0, k.0, k.1).is_some()).collect();
    assert_eq!(have, [(11, 0), (11, 2), (13, 0), (13, 2), (15, 0), (15, 2)]);
    assert_eq!(at(&wb, 0, 13, 2), text("=E14>0"));
    ops::paste(&mut wb, &clip, 0, Range::cell(20, 5), PasteOpts { transpose: true, ..Default::default() });
    assert!(at(&wb, 0, 20, 6).is_some() && at(&wb, 0, 21, 5).is_none());
}

#[test]
fn moving() {
    let mut wb = book();
    // the rule's own column B goes with it; H1 stays
    let clip = ops::copy(&wb, 0, Range::new(0, 0, 3, 1), true);
    ops::paste(&mut wb, &clip, 1, Range::cell(5, 2), PasteOpts::default());
    assert_eq!(at(&wb, 1, 5, 2), text("=D6>Sheet1!$H$1"));
    assert_eq!((at(&wb, 0, 0, 0), at(&wb, 0, 4, 0)), (None, text("=B5>$H$1")));
    assert_eq!(cond(&wb, 1, 6, 3), ["=$C7>5"]);
    assert!(cond(&wb, 0, 1, 0).is_empty() && !wb.sheets[0].comments.contains_key(&(2, 0)));
    assert_eq!(wb.sheets[1].comments[&(7, 2)].text, "hello");
    // onto itself, one row down
    let mut wb = book();
    let clip = ops::copy(&wb, 0, Range::new(0, 0, 9, 2), true);
    ops::paste(&mut wb, &clip, 0, Range::cell(1, 0), PasteOpts::default());
    assert_eq!((at(&wb, 0, 0, 0), at(&wb, 0, 1, 0), at(&wb, 0, 10, 0)), (None, text("=B2>$H$1"), text("=B11>$H$1")));
    assert_eq!(wb.sheets[0].merges, [Range::new(5, 1, 6, 2)]);
}

#[test]
fn filling() {
    let mut wb = book();
    ops::fill(&mut wb, 0, Range::new(9, 0, 14, 0), true);
    assert_eq!((at(&wb, 0, 14, 0), cond(&wb, 0, 14, 0)), (text("=B15>$H$1"), vec!["=$A15>5".to_string()]));
    assert_eq!(wb.sheets[0].validations.len(), 1);
    // upwards, two cells at a time
    let mut wb = Workbook::new();
    wb.sheets[0].validations.push(check("=C11>0", vec![Range::cell(10, 0)]));
    wb.set_input(0, 10, 0, "1");
    wb.set_input(0, 11, 0, "2");
    tabula::fill::autofill(&mut wb, 0, Range::new(10, 0, 11, 0), Range::new(5, 0, 11, 0), false);
    let have: Vec<u32> = (0..15).filter(|r| at(&wb, 0, *r, 0).is_some()).collect();
    assert_eq!((have, at(&wb, 0, 6, 0)), (vec![6, 8, 10], text("=C7>0")));
}

#[test]
fn whole_columns() {
    let mut wb = book();
    wb.sheets[0].validations[0].ranges = vec![Range::new(0, 0, tabula::address::MAX_ROWS - 1, 0)];
    let col = |c| Range::new(0, c, tabula::address::MAX_ROWS - 1, c);
    // eight rows in use, which goes into the sheet's rows without remainder
    ops::clear_contents(&mut wb, 0, Range::new(8, 0, 9, 0));
    let clip = ops::copy(&wb, 0, col(0), false);
    ops::paste(&mut wb, &clip, 0, col(5), PasteOpts::default());
    assert_eq!(at(&wb, 0, 1_000_000, 5), text("=G1000001>$H$1"));
    assert!(wb.sheets[0].get(7, 5).is_some() && wb.sheets[0].get(8, 5).is_none());
    assert_eq!(wb.sheets[0].validations.len(), 1);
}

#[test]
fn filtered_rows_are_left_out() {
    let mut wb = book();
    wb.sheets[0].filtered_rows.insert(1);
    let clip = ops::copy(&wb, 0, Range::new(0, 0, 2, 0), false);
    ops::paste(&mut wb, &clip, 0, Range::cell(20, 0), PasteOpts::default());
    assert_eq!((at(&wb, 0, 21, 0), at(&wb, 0, 22, 0)), (text("=B22>$H$1"), None));
    assert_eq!(wb.sheets[0].comments[&(21, 0)].text, "hello");
}
