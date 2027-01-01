//! Protected sheets and workbooks: kept in the three formats, and changes refused or let through.
use std::path::{Path, PathBuf};
use tabula::address::Range;
use tabula::io::{losses, open, save};
use tabula::protect::{Allow, BOOK_SAYS, BookProtection, EditRange, Key, SHEET_SAYS, SheetProtection, any_locked, formula_hidden, locked, refusal, selectable};
use tabula::workbook::*;

fn data(n: &str) -> Workbook {
    open(&Path::new(env!("CARGO_MANIFEST_DIR")).join("tests/data").join(n)).unwrap()
}

fn temp(n: &str) -> PathBuf {
    let d = std::env::temp_dir().join(format!("tabula-prot-{}", std::process::id()));
    std::fs::create_dir_all(&d).unwrap();
    d.join(n)
}

#[test]
fn read_as_excel_writes_it() {
    let wb = data("protected.xlsx");
    let p = wb.sheets[0].protection.as_ref().unwrap();
    assert!(p.key.opens("Sesame") && !p.key.opens("sesame"));
    let may: Vec<Allow> = tabula::protect::ALLOW.iter().map(|a| a.0).filter(|a| p.may(*a)).collect();
    assert_eq!(may, [Allow::SelectUnlocked, Allow::FormatColumns, Allow::InsertRows, Allow::Sort, Allow::AutoFilter]);
    assert!(wb.sheets[1].protection.as_ref().unwrap().key.opens("Sesame") && !wb.sheets[1].protection.as_ref().unwrap().key.opens("Sesam"));
    assert!(wb.sheets[2].protection.is_none());
    let b = wb.protection.as_ref().unwrap();
    assert!(b.structure && b.key.opens("Book") && !b.key.opens("book"));
    assert!(wb.sharing.as_ref().unwrap().contains("readOnlyRecommended"));
    // the password may be left off by some programs' files, but never let anything through
    let l = |r, c| locked(&wb, 0, r, c);
    assert_eq!((l(0, 0), l(0, 1), l(1, 1), l(2, 3), l(0, 5), l(2, 4), l(9, 9)), (true, false, true, false, false, true, true));
    assert!(formula_hidden(&wb, 0, 1, 1) && selectable(&wb, 0, 0, 1) && !selectable(&wb, 0, 0, 0));
    assert!(any_locked(&wb, 0, Range::new(0, 0, 0, 1)) && !any_locked(&wb, 0, Range::cell(0, 1)) && any_locked(&wb, 0, Range::new(0, 0, 1048575, 0)));
}

#[test]
fn read_from_libreoffice() {
    for e in ["ods", "xls", "xlsx"] {
        let wb = data(&format!("protected_lo.{}", e));
        let p = wb.sheets[0].protection.as_ref().unwrap_or_else(|| panic!("{}", e));
        assert!(p.key.opens("Password1") && !p.key.opens("password1"), "{}", e);
        assert!(p.may(Allow::SelectLocked) && p.may(Allow::SelectUnlocked) && !p.may(Allow::FormatCells) && !p.may(Allow::InsertRows), "{}", e);
        assert!(!wb.sheets[1].protection.as_ref().unwrap().key.is_set(), "{}", e);
        assert_eq!((locked(&wb, 0, 0, 0), locked(&wb, 0, 1, 1), formula_hidden(&wb, 0, 2, 1)), (true, false, true), "{}", e);
        // (LibreOffice leaves the workbook's protection out of its .xlsx files)
        if e != "xlsx" {
            let b = wb.protection.as_ref().unwrap();
            assert!(b.structure && b.key.opens("Bookpass") && !b.key.opens("bookpass"), "{}", e);
        }
        assert!(wb.password.is_none());
    }
}

fn sample() -> Workbook {
    let mut wb = Workbook::new();
    for r in 0..5 {
        wb.set_input(0, r, 0, &r.to_string());
        wb.set_input(0, r, 1, &format!("=A{}*2", r + 1));
    }
    wb.sheets.push(Sheet::new("Other"));
    tabula::ops::modify_style(&mut wb, 0, Range::new(0, 0, 4, 0), |s| s.locked = false);
    wb.recalc();
    let mut p = SheetProtection::new("Zoë 7");
    for a in [Allow::FormatColumns, Allow::InsertRows, Allow::Sort, Allow::Objects] {
        p.set(a, true);
    }
    wb.sheets[0].protection = Some(p);
    wb.sheets[1].protection = Some(SheetProtection::new(""));
    wb.protection = Some(BookProtection { key: Key::new("Büch"), structure: true, windows: false });
    wb
}

#[test]
fn kept_in_every_format() {
    let mut a = sample();
    a.sheets[0].edit_ranges = vec![EditRange { ranges: vec![Range::new(0, 4, 3, 5)], password: false, rest: " name=\"R &amp; D\"".into() }];
    a.sharing = Some("<fileSharing userName=\"Zo\" reservationPassword=\"83AF\"/>".into());
    for e in ["xlsx", "xls", "ods"] {
        let p = temp(&format!("kept.{}", e));
        save(&a, &p).unwrap();
        let b = open(&p).unwrap();
        for (x, y) in a.sheets.iter().zip(&b.sheets) {
            assert_eq!(x.protection.as_ref().unwrap().allowed, y.protection.as_ref().unwrap().allowed, "{} {}", e, x.name);
        }
        let (k, b2) = (&b.sheets[0].protection.as_ref().unwrap().key, b.protection.as_ref().unwrap());
        assert!(k.is_set() && k.opens("Zoë 7") && !k.opens("Zoe 7"), "{}", e);
        assert!(!b.sheets[1].protection.as_ref().unwrap().key.is_set(), "{}", e);
        assert!(b2.structure && b2.key.opens("Büch") && !b2.key.opens("Buch"), "{}", e);
        let lost = losses(&a, e);
        assert_eq!(lost.iter().any(|l| l.contains("ranges that may")), e != "xlsx", "{} {:?}", e, lost);
        assert!(!lost.iter().any(|l| l.contains("the password that")), "{} {:?}", e, lost);
        if e == "xlsx" {
            assert_eq!((&b.sheets[0].edit_ranges, &b.sharing), (&a.sheets[0].edit_ranges, &a.sharing));
        }
        // from one format to the others, the password's check goes along where it can
        for f in ["xlsx", "xls", "ods"] {
            let q = temp(&format!("kept-{}.{}", e, f));
            save(&b, &q).unwrap();
            let c = open(&q).unwrap();
            let k = &c.sheets[0].protection.as_ref().unwrap().key;
            assert!(k.opens("Zoë 7"));
            assert_eq!(k.is_set(), !losses(&b, f).iter().any(|l| l.contains("the password that")), "{} to {}", e, f);
        }
    }
}

#[test]
fn what_may_be_changed() {
    let old = sample();
    let edit = |f: &dyn Fn(&mut Workbook)| {
        let mut n = old.clone();
        f(&mut n);
        n.recalc();
        refusal(&old, &n, 0)
    };
    let yes = None;
    let no = Some(SHEET_SAYS);
    assert_eq!(edit(&|_| {}), yes);
    // (the formula beside it changes its value, which is no one's doing)
    assert_eq!(edit(&|w| w.set_input(0, 1, 0, "99")), yes);
    assert_eq!(edit(&|w| w.set_input(0, 1, 1, "99")), no);
    assert_eq!(edit(&|w| w.set_input(0, 1, 1, "=A2*3")), no);
    assert_eq!(edit(&|w| w.set_input(0, 20, 20, "new")), no);
    assert_eq!(edit(&|w| w.set_input(1, 0, 0, "x")), no);
    assert_eq!(edit(&|w| w.set_input(0, 1, 0, "01/02/2024")), yes);
    let bold = |w: &mut Workbook| tabula::ops::modify_style(w, 0, Range::cell(1, 0), |s| s.bold = true);
    assert_eq!(edit(&bold), no);
    assert_eq!(edit(&|w| { w.sheets[0].col_widths.insert(3, 50.0); }), yes);
    assert_eq!(edit(&|w| { w.sheets[0].row_heights.insert(3, 50.0); }), no);
    assert_eq!(edit(&|w| { w.sheets[0].hidden_rows.insert(3); }), no);
    assert_eq!(edit(&|w| { w.sheets[0].comments.insert((1, 1), Default::default()); }), yes);
    assert_eq!(edit(&|w| { w.sheets[1].comments.insert((1, 1), Default::default()); }), no);
    assert_eq!(edit(&|w| w.sheets[0].merges.push(Range::new(0, 0, 1, 0))), no);
    assert_eq!(edit(&|w| w.sheets[0].protection = None), no);
    let book = Some(BOOK_SAYS);
    assert_eq!(edit(&|w| w.sheets.push(Sheet::new("New"))), book);
    assert_eq!(edit(&|w| w.sheets.swap(0, 1)), book);
    assert_eq!(edit(&|w| w.sheets[1].hidden = true), book);
    assert_eq!(edit(&|w| w.sheets[1].name = "Else".into()), book);
    assert_eq!(edit(&|w| { w.sheets[1].freeze_rows = 2; w.sheets[1].zoom = 2.0; w.active = 1; }), yes);
    // on a sheet that isn't being worked on, formulas may follow what they refer to
    let mut n = old.clone();
    n.set_input(0, 1, 1, "=A3*2");
    assert_eq!(refusal(&old, &n, 1), None);
}
