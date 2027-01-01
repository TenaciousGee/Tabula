//! Data validation rules in every file type, and as the sheet changes.
use std::path::{Path, PathBuf};
use tabula::address::{MAX_COLS, MAX_ROWS, Range};
use tabula::formula::refs::Axis;
use tabula::io::{losses, open, save};
use tabula::ops;
use tabula::validation::*;
use tabula::value::Value;
use tabula::workbook::*;

fn data(n: &str) -> PathBuf {
    Path::new(env!("CARGO_MANIFEST_DIR")).join("tests/data").join(n)
}

fn temp(n: &str) -> PathBuf {
    let d = std::env::temp_dir().join(format!("tabula-rules-{}", std::process::id()));
    std::fs::create_dir_all(&d).unwrap();
    d.join(n)
}

fn again(wb: &Workbook, n: &str) -> Workbook {
    let p = temp(n);
    save(wb, &p).unwrap();
    let b = open(&p).unwrap();
    assert!(!b.lost.iter().any(|l| l.contains("validation")), "{}: {:?}", n, b.lost);
    b
}

/// Each cell's rule, as it applies there (so however the cells are grouped).
fn same(what: &str, a: &Workbook, b: &Workbook) {
    for (si, (x, y)) in a.sheets.iter().zip(&b.sheets).enumerate() {
        for r in 0..30 {
            for c in 0..12 {
                let show = |s: &Sheet| {
                    s.validation_at(r, c).map(|v| {
                        let g = v.ranges[0];
                        let f = |t: &str| match t.strip_prefix('=') {
                            Some(t) => tabula::formula::refs::shift_formula(t, r as i64 - g.r1 as i64, c as i64 - g.c1 as i64),
                            None => t.to_string(),
                        };
                        Validation { ranges: vec![], f1: f(&v.f1).replace(", ", ","), f2: f(&v.f2), ..v.clone() }
                    })
                };
                assert_eq!(show(x), show(y), "{}: sheet {} row {} column {}", what, si + 1, r + 1, c + 1);
            }
        }
    }
}

#[test]
fn from_libreoffice() {
    let a = open(&data("rules.xlsx")).unwrap();
    assert_eq!(a.sheets[0].validations.len(), 13);
    for f in ["rules_lo.ods", "rules_lo.xls"] {
        let mut b = open(&data(f)).unwrap();
        assert!(!b.lost.iter().any(|l| l.contains("validation")), "{:?}", b.lost);
        // (LibreOffice leaves out this alert, and says blanks are allowed where there's no rule)
        for w in &mut b.sheets[0].validations {
            if w.kind == DvKind::Any {
                w.ignore_blank = true;
            }
        }
        same(f, &a, &b);
    }
}

#[test]
fn round_trips() {
    let a = open(&data("rules.xlsx")).unwrap();
    for ext in ["xlsx", "ods", "xls"] {
        assert!(!losses(&a, ext).iter().any(|l| l.contains("validation")));
        let b = again(&a, &format!("rt.{}", ext));
        same(ext, &a, &b);
        assert_eq!(b.sheets[0].validations.len(), 13);
        // and still work
        let lists = |r: u32| b.sheets[0].validation_at(r, 0).unwrap().list_items(&b, 0, r, 0).len();
        assert_eq!((lists(0), lists(5), lists(6)), (4, 3, 3), "{}", ext);
        let v = b.sheets[0].validation_at(7, 0).unwrap();
        assert!(v.check(&b, 0, 7, 0, &Value::Number(10.0)) && !v.check(&b, 0, 7, 0, &Value::Number(11.0)), "{}", ext);
    }
}

#[test]
fn whole_columns_overlaps_and_contents() {
    let mut a = Workbook::new();
    let rule = |g: Vec<Range>, f1: &str| Validation { ranges: g, kind: DvKind::Whole, op: DvOp::Greater, f1: f1.into(), input_msg: "Two  spaces\n\n and\ttab & <b>".into(), ..Default::default() };
    let sh = &mut a.sheets[0];
    sh.validations.push(rule(vec![Range::new(4, 1, 6, 5)], "=A5+$A$1"));
    // whole column, whole row, and one overlapping the first
    sh.validations.push(rule(vec![Range::new(0, 3, MAX_ROWS - 1, 3)], "2"));
    sh.validations.push(rule(vec![Range::new(9, 0, 9, MAX_COLS - 1)], "3"));
    sh.validations.push(Validation { kind: DvKind::List, f1: "=Other!$A$1:$A$9".into(), ranges: vec![Range::new(20, 7, 25, 7), Range::new(1, 8, 2, 9)], ..Default::default() });
    a.sheets.push(Sheet::new("Other"));
    for (r, c, t) in [(4, 2, "x"), (5, 3, "7"), (9, 9, "y"), (12, 0, "z")] {
        a.set_input(0, r, c, t);
    }
    a.sheets[0].merges.push(Range::new(5, 4, 6, 5));
    for ext in ["ods", "xls"] {
        let t = std::time::Instant::now();
        let b = again(&a, &format!("wide.{}", ext));
        assert!(t.elapsed().as_secs() < 5, "{}: {:?}", ext, t.elapsed());
        same(ext, &a, &b);
        for (r, c) in [(MAX_ROWS - 1, 3), (9, MAX_COLS - 1), (500_000, 3)] {
            assert!(b.sheets[0].validation_at(r, c).is_some(), "{} {} {}", ext, r, c);
        }
        assert!(b.sheets[0].validation_at(MAX_ROWS - 1, 4).is_none());
    }
}

#[test]
fn what_xls_cannot_hold() {
    let mut a = Workbook::new();
    let long = (0..60).map(|i| format!("Item{}", i)).collect::<Vec<_>>().join(",");
    a.sheets[0].validations.push(Validation { kind: DvKind::List, f1: long.clone(), ranges: vec![Range::cell(0, 0)], ..Default::default() });
    assert!(losses(&a, "xls").iter().any(|l| l.contains("validation")));
    assert_eq!(again(&a, "long.ods").sheets[0].validations[0].f1, long);
}

#[test]
fn rules_follow_edits() {
    let mut wb = Workbook::new();
    wb.sheets.push(Sheet::new("Lists"));
    wb.sheets[0].validations.push(Validation { kind: DvKind::List, f1: "=Lists!$A$1:$A$3".into(), ranges: vec![Range::cell(0, 0)], ..Default::default() });
    wb.sheets[0].validations.push(Validation { kind: DvKind::Custom, f1: "=B3>$C$1".into(), ranges: vec![Range::new(2, 0, 8, 0)], ..Default::default() });
    ops::insert_delete(&mut wb, 1, Axis::Rows, 0, 2);
    assert_eq!(wb.sheets[0].validations[0].f1, "=Lists!$A$3:$A$5");
    ops::insert_delete(&mut wb, 0, Axis::Rows, 1, 1);
    assert_eq!((wb.sheets[0].validations[1].f1.as_str(), wb.sheets[0].validations[1].ranges[0]), ("=B4>$C$1", Range::new(3, 0, 9, 0)));
    // the first cells go: the rest keep looking at their own rows
    ops::insert_delete(&mut wb, 0, Axis::Rows, 2, -3);
    assert_eq!((wb.sheets[0].validations[1].f1.as_str(), wb.sheets[0].validations[1].ranges[0]), ("=B3>$C$1", Range::new(2, 0, 6, 0)));
    for r in 2..5 {
        wb.set_input(1, r, 0, "x");
    }
    let clip = ops::copy(&wb, 1, Range::new(2, 0, 4, 0), true);
    ops::paste(&mut wb, &clip, 1, Range::cell(0, 3), Default::default());
    assert_eq!(wb.sheets[0].validations[0].f1, "=Lists!$D$1:$D$3");
}
