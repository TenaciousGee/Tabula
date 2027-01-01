//! Defined names: read, calculated, edited and saved.
use std::path::{Path, PathBuf};
use tabula::address::Range;
use tabula::formula::refs::Axis;
use tabula::io::{open, save};
use tabula::names::{self, DefinedName};
use tabula::ops;
use tabula::value::{Value, XlError};
use tabula::workbook::*;

fn data(n: &str) -> PathBuf {
    Path::new(env!("CARGO_MANIFEST_DIR")).join("tests/data").join(n)
}

fn temp(n: &str) -> PathBuf {
    let d = std::env::temp_dir().join(format!("tabula-names-{}", std::process::id()));
    std::fs::create_dir_all(&d).unwrap();
    d.join(n)
}

fn formula(wb: &Workbook, s: usize, r: u32, c: u32) -> String {
    wb.sheets[s].get(r, c).and_then(|x| x.formula.clone()).unwrap_or_default()
}

fn get<'a>(wb: &'a Workbook, n: &str) -> &'a DefinedName {
    names::lookup(wb, 0, n).unwrap_or_else(|| panic!("{} isn't there", n))
}

fn n(x: f64) -> Value {
    Value::Number(x)
}

/// Works everything out afresh and checks it.
fn check(wb: &mut Workbook, what: &str) {
    wb.recalc_full();
    let want = [n(20.0), n(150.0), n(180.0), Value::Text("Hello".into()), Value::Text("left".into()), n(150.0)];
    for (i, w) in want.iter().enumerate() {
        let got = wb.sheets[0].value(2 + i as u32, 2);
        let ok = match (&got, w) {
            (Value::Number(a), Value::Number(b)) => (a - b).abs() < 1e-9,
            _ => got == *w,
        };
        assert!(ok, "{}: C{} {} is {:?}, not {:?}", what, i + 3, formula(wb, 0, 2 + i as u32, 2), got, w);
    }
    for (r, w) in [(8, 0.2), (10, 300.0), (11, 30.0), (13, 5.0)] {
        assert_eq!(wb.sheets[0].value(r, 2), n(w), "{}: {}", what, formula(wb, 0, r, 2));
    }
    // (an .xls file can't have a name that isn't defined)
    if !what.contains("xls ") && !what.ends_with("xls") {
        assert_eq!(wb.sheets[0].value(14, 2), Value::Error(XlError::Name), "{}", what);
    }
}

#[test]
fn read_and_worked_out() {
    for f in ["names.xlsx", "names_lo.ods", "names_lo.xls"] {
        let mut wb = open(&data(f)).unwrap();
        assert!(!wb.lost.iter().any(|l| l.contains("name")), "{}: {:?}", f, wb.lost);
        assert_eq!(formula(&wb, 0, 2, 2), "100*VAT_Rate", "{}", f);
        assert_eq!(formula(&wb, 0, 9, 2), "SUM('My data'!Local)", "{}", f);
        assert_eq!(formula(&wb, 1, 0, 3), "SUM(Local)", "{}", f);
        assert_eq!(get(&wb, "vat_rate").refers, "Main!$B$1", "{}", f);
        assert!(wb.sheets.iter().all(|s| s.names.iter().any(|d| d.name == "Local")), "{}", f);
        check(&mut wb, f);
    }
    let wb = open(&data("names.xlsx")).unwrap();
    assert_eq!(get(&wb, "VAT_Rate").comment, "Standard rate");
    assert!(get(&wb, "Secret").hidden);
    assert_eq!(get(&wb, "Gone").refers, "Main!#REF!");
}

#[test]
fn round_trips() {
    for from in ["names.xlsx", "names_lo.ods", "names_lo.xls"] {
        for ext in ["xlsx", "ods", "xls"] {
            let what = format!("{} to {}", from, ext);
            let mut a = open(&data(from)).unwrap();
            a.recalc();
            let p = temp(&format!("{}.{}", from.replace('.', "_"), ext));
            save(&a, &p).unwrap();
            let mut b = open(&p).unwrap();
            check(&mut b, &what);
            // (an .xls file can't have a name that isn't defined)
            for (r, c) in (2..if ext == "xls" { 14 } else { 15 }).map(|r| (r, 2)) {
                assert_eq!(formula(&b, 0, r, c), formula(&a, 0, r, c), "{}", what);
            }
            // (LibreOffice spoils the one whose cells are gone)
            for d in a.names.iter().filter(|d| (from == "names.xlsx" || d.name != "Gone") && (ext != "xls" || !d.name.starts_with("_xlnm"))) {
                let e = names::lookup(&b, 0, &d.name).unwrap_or_else(|| panic!("{}: {} is lost", what, d.name));
                if d.name != "Gone" {
                    assert_eq!((&e.refers, e.hidden), (&d.refers, d.hidden), "{}: {}", what, d.name);
                }
                if ext != "xls" {
                    assert_eq!(e.comment, d.comment, "{}: {}", what, d.name);
                }
            }
            {
                let t = |w: &Workbook| w.sheets[0].names.iter().filter(|d| d.name.contains("Titles")).map(|d| d.refers.replace('\'', "")).collect::<Vec<_>>();
                assert_eq!(t(&a), t(&b), "{}", what);
            }
        }
    }
}

#[test]
fn follow_edits() {
    let mut wb = open(&data("names.xlsx")).unwrap();
    ops::insert_delete(&mut wb, 1, Axis::Rows, 2, 3);
    ops::insert_delete(&mut wb, 0, Axis::Cols, 0, 1);
    assert_eq!(get(&wb, "Amounts").refers, "'My data'!$A$1:$A$8");
    assert_eq!(get(&wb, "VAT_Rate").refers, "Main!$C$1");
    assert_eq!(get(&wb, "LeftCell").refers, "Main!XFD1");
    wb.recalc();
    assert_eq!(wb.sheets[0].value(3, 3), n(150.0));
    // cut and paste
    let cell = |r, c| Range { r1: r, c1: c, r2: r, c2: c };
    let clip = ops::copy(&wb, 0, cell(0, 2), true);
    ops::paste(&mut wb, &clip, 1, cell(20, 4), Default::default());
    assert_eq!(get(&wb, "VAT_Rate").refers, "'My data'!$E$21");
    wb.recalc();
    assert_eq!(wb.sheets[0].value(2, 3), n(20.0));
    // deleting what a name is for
    ops::insert_delete(&mut wb, 1, Axis::Cols, 4, -1);
    wb.recalc();
    assert_eq!(wb.sheets[0].value(2, 3), Value::Error(XlError::Ref));
}

#[test]
fn changes_recalculate() {
    let mut wb = open(&data("names.xlsx")).unwrap();
    wb.recalc();
    wb.sheets[0].cells.get_mut(&(0, 1)).unwrap().value = n(0.5);
    wb.sheets[0].cells.mark_changed((0, 1));
    wb.recalc();
    assert_eq!(wb.sheets[0].value(2, 2), n(50.0));
    assert_eq!(wb.sheets[0].value(4, 2), n(225.0));
    // a new definition
    let at = names::find(&wb, 0, "VAT_Rate");
    names::set(&mut wb, at, None, "Tax", "0.1", "").unwrap();
    assert_eq!(formula(&wb, 0, 2, 2), "100*Tax");
    assert_eq!(get(&wb, "Gross").refers, "SUM(Amounts)*(1+Tax)");
    wb.recalc();
    assert_eq!(wb.sheets[0].value(2, 2), n(10.0));
    // one that was missing
    names::set(&mut wb, None, None, "NoSuchName", "Main!$B$1", "").unwrap();
    wb.recalc();
    assert_eq!(wb.sheets[0].value(14, 2), n(0.5));
    let at = names::find(&wb, 0, "Tax").unwrap();
    names::remove(&mut wb, at);
    wb.recalc();
    assert_eq!(wb.sheets[0].value(2, 2), Value::Error(XlError::Name));
    // going round in circles stops
    names::set(&mut wb, None, None, "Loop", "Loop+1", "").unwrap();
    wb.set_input(0, 30, 0, "=Loop");
    wb.recalc();
}

#[test]
fn spelling() {
    for ok in ["Rate", "_x", "VAT_2026", "a.b", "Größe", "ABCD1", "Q1_Sales", "\\x"] {
        assert_eq!(names::problem(ok), None, "{}", ok);
    }
    for bad in ["", "A1", "xfd1", "R", "c", "R1C1", "two words", "1st", "a-b", "TRUE", "R12", "$A"] {
        assert!(names::problem(bad).is_some(), "{}", bad);
    }
    assert_eq!(names::from_label("Unit price (£)").as_deref(), Some("Unit_price"));
    assert_eq!(names::from_label("2026").as_deref(), Some("_2026"));
    assert_eq!(names::from_label("Q1").as_deref(), Some("_Q1"));
}

#[test]
fn made_from_labels_and_input() {
    let mut wb = Workbook::new();
    for (r, c, t) in [(0, 0, "Item"), (0, 1, "Unit price"), (1, 0, "Pen"), (1, 1, "2"), (2, 0, "Ink"), (2, 1, "5")] {
        wb.set_input(0, r, c, t);
    }
    assert_eq!(names::from_selection(&mut wb, 0, Range { r1: 0, c1: 0, r2: 2, c2: 1 }, true, true, false, false), 3);
    assert_eq!(get(&wb, "Unit_price").refers, "Sheet1!$B$2:$B$3");
    assert_eq!(get(&wb, "Ink").refers, "Sheet1!$B$3");
    assert_eq!(names::name_of(&wb, 0, Range { r1: 2, c1: 1, r2: 2, c2: 1 }), Some("Ink"));
    assert_eq!(names::area(&wb, 0, "unit_PRICE"), Some((0, Range { r1: 1, c1: 1, r2: 2, c2: 1 })));
    assert_eq!(names::from_input(&wb, 0, (4, 4), "=D5").unwrap(), "Sheet1!XFD1");
    assert_eq!(names::from_input(&wb, 0, (4, 4), "20%").unwrap(), "0.2");
    assert_eq!(names::from_input(&wb, 0, (4, 4), "hi").unwrap(), "\"hi\"");
    assert!(names::from_input(&wb, 0, (0, 0), "=1+").is_err());
    assert!(names::set(&mut wb, None, None, "ink", "1", "").is_err());
    assert!(names::set(&mut wb, None, Some(0), "ink", "1", "").is_ok());
}

/// Charts can take their data from names, which may grow.
#[test]
fn charts_follow_names() {
    let mut wb = open(&data("chart_names.xlsx")).unwrap();
    let vals = |wb: &Workbook| wb.sheets[0].charts[0].series[0].vals.clone().unwrap().to_formula();
    assert_eq!(vals(&wb), "Data!$B$2:$B$7");
    wb.set_input(0, 7, 1, "49");
    wb.recalc();
    assert_eq!(vals(&wb), "Data!$B$2:$B$8");
    let p = temp("chart_names.xlsx");
    save(&wb, &p).unwrap();
    let b = open(&p).unwrap();
    assert_eq!(b.sheets[0].charts[0].named, wb.sheets[0].charts[0].named);
    assert_eq!(b.sheets[0].charts[0].named.len(), 2);
    assert_eq!(vals(&b), "Data!$B$2:$B$8");
}

/// A name used by validation and conditional formatting is followed when it's renamed.
#[test]
fn rules_use_names() {
    let mut wb = open(&data("names.xlsx")).unwrap();
    let v = tabula::validation::Validation { kind: tabula::validation::DvKind::List, f1: "=Amounts".into(), dropdown: true, ranges: vec![Range { r1: 0, c1: 5, r2: 0, c2: 5 }], ..Default::default() };
    assert_eq!(v.list_items(&wb, 0, 0, 0).len(), 5);
    wb.sheets[0].validations.push(v);
    let at = names::find(&wb, 0, "Amounts");
    let f = get(&wb, "Amounts").refers.clone();
    names::set(&mut wb, at, None, "Sums", &f, "").unwrap();
    assert_eq!(wb.sheets[0].validations.last().unwrap().f1, "=Sums");
    for ext in ["xlsx"] {
        let p = temp(&format!("rules.{}", ext));
        save(&wb, &p).unwrap();
        assert_eq!(open(&p).unwrap().sheets[0].validations.last().unwrap().f1, "=Sums", "{}", ext);
    }
}

/// Names Tabula can't work out leave the results in the file alone.
#[test]
fn unknown_definitions_keep_results() {
    let mut wb = Workbook::new();
    wb.set_input(0, 0, 0, "=Twice(4)+1");
    wb.names.push(DefinedName::new("Odd", "NEWFANGLED(Sheet1!$A$2)"));
    wb.names.push(DefinedName::new("Away", "'[other.xlsx]Data'!$A$1"));
    names::refresh(&mut wb);
    wb.set_input(0, 1, 0, "=Odd*2");
    wb.set_input(0, 2, 0, "=Away");
    for r in [1, 2] {
        wb.sheets[0].cells.get_mut(&(r, 0)).unwrap().value = n(7.0);
    }
    wb.recalc_full();
    let p = temp("odd.xlsx");
    save(&wb, &p).unwrap();
    let mut b = open(&p).unwrap();
    b.recalc_full();
    for r in [1, 2] {
        assert_eq!(b.sheets[0].value(r, 0), n(7.0));
    }
    assert_eq!(get(&b, "Odd").refers, "NEWFANGLED(Sheet1!$A$2)");
    assert!(get(&b, "Away").refers.contains("other.xlsx"), "{}", get(&b, "Away").refers);
}
