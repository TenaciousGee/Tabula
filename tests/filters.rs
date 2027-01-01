//! Filters set in Excel: read, applied the same way, and saved as they were.
mod common;
use std::path::{Path, PathBuf};
use tabula::io::{open, save};
use tabula::ops::{apply_filters, filter_passes};
use tabula::workbook::*;

fn file() -> PathBuf {
    Path::new(env!("CARGO_MANIFEST_DIR")).join("tests/data/filters.xlsx")
}

fn temp(n: &str) -> PathBuf {
    let d = std::env::temp_dir().join(format!("tabula-filters-{}", std::process::id()));
    std::fs::create_dir_all(&d).unwrap();
    d.join(n)
}

fn part(p: &Path, n: &str) -> String {
    let mut z = zip::ZipArchive::new(std::fs::File::open(p).unwrap()).unwrap();
    std::io::read_to_string(z.by_name(n).unwrap()).unwrap()
}

#[test]
fn every_kind_is_read_and_agrees_with_the_file() {
    let mut wb = open(&file()).unwrap();
    assert_eq!(wb.sheets.len(), 12);
    for i in 0..wb.sheets.len() {
        let s = &wb.sheets[i];
        assert_eq!(s.autofilter.as_ref().unwrap().filters.len(), 1, "{}", s.name);
        assert!(s.hidden_rows.is_empty() && !s.filtered_rows.is_empty(), "{}", s.name);
        // filtering again hides the very same rows
        let before = s.filtered_rows.clone();
        apply_filters(&mut wb, i);
        assert_eq!(wb.sheets[i].filtered_rows, before, "{}", wb.sheets[i].name);
    }
    let f = |n: &str| wb.sheets[wb.sheet_index(n).unwrap()].autofilter.as_ref().unwrap().filters.values().next().unwrap().clone();
    let pair = |a: &str, b: &str| (a.to_string(), b.to_string());
    assert_eq!(f("Contains"), ColFilter::Custom { op: "contains".into(), value: "Ltd".into() });
    assert_eq!(f("Between"), ColFilter::Both { and: true, first: pair("greater than or equal to", "500"), second: pair("less than", "1500") });
    assert_eq!(f("Either"), ColFilter::Both { and: false, first: pair("begins with", "Beta"), second: pair("contains", "*") });
    assert_eq!(f("Not blank"), ColFilter::Custom { op: "does not equal".into(), value: String::new() });
    assert_eq!(f("Colour"), ColFilter::Color { cell: true, color: Some(0xFFFF00) });
    assert_eq!(f("Text colour"), ColFilter::Color { cell: false, color: Some(0xFF0000) });
    assert!(matches!(f("Top"), ColFilter::Kept { .. }) && matches!(f("Average"), ColFilter::Kept { .. }));
}

#[test]
fn saved_as_they_were() {
    let a = open(&file()).unwrap();
    for ext in ["xlsx", "ods"] {
        let p = temp(&format!("saved.{}", ext));
        save(&a, &p).unwrap();
        let b = open(&p).unwrap();
        for (x, y) in a.sheets.iter().zip(&b.sheets) {
            assert_eq!((&x.autofilter, &x.filtered_rows, &x.hidden_rows), (&y.autofilter, &y.filtered_rows, &y.hidden_rows), "{} {}", ext, x.name);
        }
    }
    let p = temp("saved.xlsx");
    let all: String = (1..=12).map(|i| part(&p, &format!("xl/worksheets/sheet{}.xml", i))).collect();
    for x in [
        r#"<filterColumn colId="0"><filters blank="1"><filter val="Alpha Ltd"/></filters></filterColumn>"#,
        r#"<filters><filter val="£100.50"/><filter val="£201.00"/></filters>"#,
        r#"<dateGroupItem year="2026" month="3" day="2" dateTimeGrouping="day"/>"#,
        r#"<customFilter val="*Ltd*"/>"#,
        r#"<customFilters and="1"><customFilter operator="greaterThanOrEqual" val="500"/><customFilter operator="lessThan" val="1500"/></customFilters>"#,
        r#"<customFilters><customFilter val="Beta*"/><customFilter val="*~**"/></customFilters>"#,
        r#"<customFilter operator="greaterThan" val="46300"/>"#,
        r#"<customFilter operator="notEqual" val=" "/>"#,
        r#"filterVal="2613""#,
        r#"type="aboveAverage""#,
        r#"<colorFilter dxfId="0"/>"#,
        r#"<colorFilter dxfId="1" cellColor="0"/>"#,
    ] {
        assert!(all.contains(x), "{}\n{:?}", x, all.split("<autoFilter").skip(1).map(|s| s.split("</autoFilter>").next().unwrap()).collect::<Vec<_>>());
    }
    assert!(!all.contains("tabula filter"));
    let st = part(&p, "xl/styles.xml");
    assert!(st.contains(r#"<dxfs count="2"><dxf><fill><patternFill patternType="solid"><fgColor rgb="FFFFFF00"/>"#), "{}", &st[st.find("<dxfs").unwrap()..]);
}

/// A filter made in Tabula, dates included, and a second one beside Excel's.
#[test]
fn filters_made_here() {
    let mut wb = open(&file()).unwrap();
    let i = wb.sheet_index("Top").unwrap();
    let key = wb.display(i, 28, 1).text.to_lowercase();
    wb.sheets[i].autofilter.as_mut().unwrap().filters.insert(1, ColFilter::Values([key].into_iter().collect()));
    apply_filters(&mut wb, i);
    assert_eq!(wb.sheets[i].filtered_rows.len(), 29);
    let p = temp("made.xlsx");
    save(&wb, &p).unwrap();
    let b = open(&p).unwrap();
    assert_eq!(b.sheets[i].autofilter, wb.sheets[i].autofilter);
    assert_eq!(b.sheets[i].filtered_rows, wb.sheets[i].filtered_rows);
    // clearing the new one brings back the rows only it hid
    let mut b = b;
    b.sheets[i].autofilter.as_mut().unwrap().filters.remove(&1);
    apply_filters(&mut b, i);
    assert_eq!(b.sheets[i].filtered_rows.len(), 25);
    let f = &b.sheets[i].autofilter.as_ref().unwrap().filters[&2];
    assert!(filter_passes(&b, i, 30, 2, f) && !filter_passes(&b, i, 3, 2, f));
}

/// The same filters as LibreOffice writes them.
#[test]
fn from_libreoffice() {
    let a = open(&file()).unwrap();
    let mut b = open(&Path::new(env!("CARGO_MANIFEST_DIR")).join("tests/data/filters_libreoffice.ods")).unwrap();
    for i in 0..b.sheets.len() {
        let n = b.sheets[i].name.clone();
        let rows = &a.sheets[i].filtered_rows;
        if n == "Average" {
            // LibreOffice has no such filter: the rows are simply hidden
            assert_eq!(&b.sheets[i].hidden_rows, rows);
            continue;
        }
        assert_eq!(&b.sheets[i].filtered_rows, rows, "{}", n);
        // (LibreOffice reads "~*" as two letters, and can lose the text's colour)
        if n != "Either" && n != "Text colour" {
            apply_filters(&mut b, i);
            assert_eq!(&b.sheets[i].filtered_rows, rows, "{} reapplied", n);
        }
    }
}
