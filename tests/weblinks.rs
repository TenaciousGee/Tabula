//! Links on cells, in the three formats, and as cells are copied and moved.
use std::path::{Path, PathBuf};
use tabula::address::Range;
use tabula::io::{losses, open, save};
use tabula::ops;
use tabula::value::Value;
use tabula::weblinks::{WebLink, follow, place};
use tabula::workbook::*;

fn data(n: &str) -> Workbook {
    open(&Path::new(env!("CARGO_MANIFEST_DIR")).join("tests/data").join(n)).unwrap()
}

fn temp(n: &str) -> PathBuf {
    let d = std::env::temp_dir().join(format!("tabula-links-{}", std::process::id()));
    std::fs::create_dir_all(&d).unwrap();
    d.join(n)
}

fn sorted(s: &Sheet) -> Vec<WebLink> {
    let mut v = s.links.clone();
    v.sort_by_key(|l| (l.range.r1, l.range.c1));
    v
}

#[test]
fn read_from_files_made_elsewhere() {
    for f in ["links.xlsx", "links_lo.ods", "links_lo.xls"] {
        let wb = data(f);
        let at = |r| follow(&wb, 0, r, 0).unwrap_or_else(|| panic!("{}: no link on row {}", f, r + 1));
        assert_eq!(at(0).address(), "https://example.com/a?b=1&c=2#top", "{}", f);
        assert_eq!(at(1).target, "mailto:someone@example.com?subject=Hello", "{}", f);
        assert_eq!(place(&wb, 0, &at(2).place), Some((1, Range::new(1, 1, 2, 2))), "{}: {:?}", f, at(2));
        assert!(at(2).target.is_empty());
        assert_eq!(at(5).target, "https://example.com/f", "{}", f);
        assert_eq!(wb.sheets[0].value(5, 0), Value::Text("Formula".into()), "{}", f);
        assert_eq!(wb.sheets[0].value(0, 0), Value::Text("Web".into()), "{}", f);
        if f == "links.xlsx" {
            assert_eq!(at(0).tip, "A tip");
            assert_eq!(at(3).target, "https://example.com/number");
            assert_eq!(at(4).target, "docs/read me.pdf");
        }
    }
}

fn sample() -> Workbook {
    let mut wb = Workbook::new();
    wb.sheets[0].name = "One".into();
    wb.sheets.push(Sheet::new("It's two"));
    for (r, t) in ["Web", "Mail", "Place", "Whole", "File"].iter().enumerate() {
        wb.set_input(0, r as u32, 0, t);
    }
    let l = |r, a: &str, tip: &str| WebLink { tip: tip.into(), ..WebLink::new(Range::cell(r, 0), a) };
    wb.sheets[0].links = vec![
        l(0, "https://example.com/?a=1&b=\"2\"#part", "Click <me> & see"),
        l(1, "someone@example.com", ""),
        l(2, "#'It''s two'!B2", "Go"),
        l(3, "www.example.org", ""),
        l(4, "/home/me/My file.pdf", ""),
    ];
    wb
}

#[test]
fn saved_and_read_back() {
    let a = sample();
    for ext in ["xlsx", "xls", "ods"] {
        assert!(!losses(&a, ext).iter().any(|l| l.contains("link")), "{}: {:?}", ext, losses(&a, ext));
        let p = temp(&format!("links.{}", ext));
        save(&a, &p).unwrap();
        let b = open(&p).unwrap();
        let (x, y) = (sorted(&a.sheets[0]), sorted(&b.sheets[0]));
        assert_eq!(x, y, "{}", ext);
        for r in 0..5 {
            assert_eq!(a.sheets[0].value(r, 0), b.sheets[0].value(r, 0), "{}", ext);
        }
    }
}

#[test]
fn a_block_of_cells_with_one_link() {
    let mut a = sample();
    a.sheets[0].links = vec![WebLink::new(Range::new(1, 1, 3, 2), "https://example.com")];
    for ext in ["xlsx", "xls"] {
        let p = temp(&format!("block.{}", ext));
        save(&a, &p).unwrap();
        assert_eq!(open(&p).unwrap().sheets[0].links, a.sheets[0].links, "{}", ext);
    }
    a.sheets[0].clear_links(Range::cell(2, 1));
    assert!(a.sheets[0].link_at(2, 1).is_none());
    assert_eq!((1..4).flat_map(|r| (1..3).map(move |c| (r, c))).filter(|(r, c)| a.sheets[0].link_at(*r, *c).is_some()).count(), 5);
}

#[test]
fn follow_their_cells() {
    let mut wb = sample();
    ops::insert_delete(&mut wb, 0, tabula::formula::refs::Axis::Rows, 1, 2);
    assert_eq!(wb.sheets[0].link_at(3, 0).unwrap().target, "mailto:someone@example.com");
    assert!(wb.sheets[0].link_at(1, 0).is_none());
    let clip = ops::copy(&wb, 0, Range::cell(0, 0), false);
    ops::paste(&mut wb, &clip, 1, Range::cell(4, 4), Default::default());
    assert_eq!(wb.sheets[1].link_at(4, 4).unwrap().tip, "Click <me> & see");
    assert!(wb.sheets[0].link_at(0, 0).is_some());
}

#[test]
fn hyperlink_function() {
    let mut wb = sample();
    wb.set_input(0, 0, 3, "https://example.com/x");
    wb.set_input(0, 1, 3, "=HYPERLINK(D1,\"Shown \"&1+1)");
    wb.set_input(0, 2, 3, "=HYPERLINK(D1)");
    wb.set_input(0, 3, 3, "=HYPERLINK(\"#One!A1\",7)");
    wb.recalc();
    assert_eq!(wb.sheets[0].value(1, 3), Value::Text("Shown 2".into()));
    assert_eq!(wb.sheets[0].value(2, 3), Value::Text("https://example.com/x".into()));
    assert_eq!(wb.sheets[0].value(3, 3), Value::Number(7.0));
    assert_eq!(follow(&wb, 0, 1, 3).unwrap().target, "https://example.com/x");
    assert_eq!(follow(&wb, 0, 3, 3).unwrap().place, "One!A1");
}
