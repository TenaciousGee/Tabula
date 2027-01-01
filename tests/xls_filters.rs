//! Filters in .xls files.
use std::path::Path;
use tabula::address::Range;
use tabula::io::{losses, open, save};
use tabula::ops::apply_filters;
use tabula::workbook::*;

fn again(wb: &Workbook, n: &str) -> Workbook {
    let d = std::env::temp_dir().join(format!("tabula-xls-filters-{}", std::process::id()));
    std::fs::create_dir_all(&d).unwrap();
    save(wb, &d.join(n)).unwrap();
    open(&d.join(n)).unwrap()
}

fn sample(f: Option<ColFilter>) -> Workbook {
    let mut wb = Workbook::new();
    wb.sheets[0].name = "A b".into();
    for (r, row) in [["Name", "Amount"], ["Alpha", "10"], ["Beta", "20"], ["Gamma", "30"], ["", "40"], ["alphabet", "50"], ["B*d", "60"]].iter().enumerate() {
        for (c, t) in row.iter().enumerate() {
            wb.set_input(0, r as u32 + 1, c as u32 + 1, t);
        }
    }
    let mut a = AutoFilter { range: Range::new(1, 1, 7, 2), filters: Default::default() };
    let col = if matches!(&f, Some(ColFilter::Custom { op, .. }) if op.contains("than")) { 2 } else { 1 };
    if let Some(f) = f {
        a.filters.insert(col, f);
    }
    wb.sheets[0].autofilter = Some(a);
    apply_filters(&mut wb, 0);
    wb
}

#[test]
fn conditions_and_ticks_come_back() {
    let c = |op: &str, v: &str| ColFilter::Custom { op: op.into(), value: v.into() };
    let set = |v: &[&str]| ColFilter::Values(v.iter().map(|x| x.to_string()).collect());
    let p = |a: &str, b: &str| (a.to_string(), b.to_string());
    for (i, f) in [
        None,
        Some(c("contains", "alpha")),
        Some(c("begins with", "Be")),
        Some(c("does not contain", "a")),
        Some(c("equals", "")),
        Some(c("does not equal", "")),
        Some(c("greater than", "25.5")),
        Some(c("less than or equal to", "30")),
        Some(ColFilter::Both { and: true, first: p("contains", "a"), second: p("does not equal", "Beta") }),
        Some(ColFilter::Both { and: false, first: p("begins with", "G"), second: p("begins with", "Zoë 日") }),
        Some(set(&["alpha"])),
        Some(set(&["alpha", "beta"])),
        Some(set(&["", "gamma"])),
        // all but one, or two
        Some(set(&["alpha", "beta", "gamma", "alphabet", "b*d"])),
        Some(set(&["alpha", "beta", "gamma", "alphabet"])),
    ]
    .into_iter()
    .enumerate()
    {
        let mut a = sample(f.clone());
        a.sheets[0].comments.insert((2, 2), Comment { author: "Me".into(), text: "Kept too".into(), visible: false });
        assert!(losses(&a, "xls").is_empty(), "{:?}: {:?}", f, losses(&a, "xls"));
        let mut b = again(&a, &format!("{}.xls", i));
        let (x, y) = (&a.sheets[0], &b.sheets[0]);
        assert_eq!(x.autofilter.as_ref().unwrap().range, y.autofilter.as_ref().unwrap().range, "{:?}", f);
        assert_eq!(x.filtered_rows, y.filtered_rows, "{:?}", f);
        assert!(y.hidden_rows.is_empty(), "{:?}", f);
        assert_eq!(x.comments, y.comments);
        assert_eq!(f.is_some(), !y.autofilter.as_ref().unwrap().filters.is_empty(), "{:?}", f);
        let rows = y.filtered_rows.clone();
        apply_filters(&mut b, 0);
        assert_eq!(b.sheets[0].filtered_rows, rows, "{:?} became {:?}", f, b.sheets[0].autofilter);
        assert!(b.names.iter().all(|n| !n.name.contains("Filter")));
    }
}

#[test]
fn what_doesnt_fit_is_said_and_stays_hidden() {
    let a = sample(Some(ColFilter::Values(["alpha", "beta", "gamma"].iter().map(|x| x.to_string()).collect())));
    assert!(losses(&a, "xls").iter().any(|l| l.contains("two values")), "{:?}", losses(&a, "xls"));
    let b = again(&a, "many.xls");
    assert!(b.sheets[0].autofilter.is_some());
    for r in 0..10 {
        assert_eq!(a.sheets[0].row_hidden(r), b.sheets[0].row_hidden(r), "row {}", r);
    }
}

#[test]
fn read_from_libreoffice() {
    let dir = Path::new(env!("CARGO_MANIFEST_DIR")).join("tests/data");
    let (a, mut b) = (open(&dir.join("filters.xlsx")).unwrap(), open(&dir.join("filters_lo.xls")).unwrap());
    let mut held = 0;
    for i in 0..a.sheets.len() {
        assert!(b.sheets[i].autofilter.is_some(), "{}", a.sheets[i].name);
        // (LibreOffice drops the ~ from this one's "contains ~*", so it no longer says what it did)
        if !b.sheets[i].filtered_rows.is_empty() && a.sheets[i].name != "Either" {
            held += 1;
            let rows = b.sheets[i].filtered_rows.clone();
            apply_filters(&mut b, i);
            assert_eq!(b.sheets[i].filtered_rows, rows, "{}: {:?}", a.sheets[i].name, b.sheets[i].autofilter);
        }
    }
    assert!(held >= 6, "{} of {}", held, a.sheets.len());
}
