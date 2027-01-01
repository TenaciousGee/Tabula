//! Excel tables: read, calculated, edited and saved.
mod common;
use std::path::{Path, PathBuf};
use tabula::address::Range;
use tabula::formula::refs::Axis;
use tabula::io::{open, save};
use tabula::ops;
use tabula::tables::{self, Looks};
use tabula::value::{Value, XlError};
use tabula::workbook::*;

fn file() -> PathBuf {
    Path::new(env!("CARGO_MANIFEST_DIR")).join("tests/data/tables.xlsx")
}

fn temp(n: &str) -> PathBuf {
    let d = std::env::temp_dir().join(format!("tabula-tables-{}", std::process::id()));
    std::fs::create_dir_all(&d).unwrap();
    d.join(n)
}

fn part(p: &Path, n: &str) -> String {
    let mut z = zip::ZipArchive::new(std::fs::File::open(p).unwrap()).unwrap();
    std::io::read_to_string(z.by_name(n).unwrap()).unwrap()
}

fn num(wb: &Workbook, s: usize, r: u32, c: u32) -> f64 {
    match wb.sheets[s].value(r, c) {
        Value::Number(n) => n,
        v => panic!("row {} column {}: {:?}", r + 1, c + 1, v),
    }
}

fn formula(wb: &Workbook, s: usize, r: u32, c: u32) -> String {
    wb.sheets[s].get(r, c).and_then(|x| x.formula.clone()).unwrap_or_default()
}

fn look(wb: &Workbook, r: u32, c: u32) -> Style {
    Looks::new(wb, 0).style(r, c, wb.style(wb.sheets[0].style_id(r, c))).into_owned()
}

#[test]
fn read_and_calculated() {
    let wb = open(&file()).unwrap();
    let s = &wb.sheets[0];
    assert_eq!(s.tables.iter().map(|t| (t.name.as_str(), t.range.to_a1(), t.header, t.totals)).collect::<Vec<_>>(), [("SalesData", "B3:F14".into(), true, true), ("Rates", "H3:I6".into(), true, false)]);
    let t = &s.tables[0];
    assert_eq!(t.columns[4].formula.as_deref(), Some("[@Qty]*[@[Unit price]]"));
    assert_eq!(formula(&wb, 0, 5, 5), "[@Qty]*[@[Unit price]]");
    assert_eq!(s.filtered_rows.len(), 3);
    assert_eq!(t.filter.as_ref().unwrap().filters.len(), 1);
    // sum of 2.5 n squared, with the hidden rows only out of the totals row
    let all: f64 = (1..=10).map(|n| 2.5 * (n * n) as f64).sum();
    let shown: f64 = (1..=10).filter(|n| n % 3 != 0).map(|n| 2.5 * (n * n) as f64).sum();
    assert_eq!((num(&wb, 0, 13, 5), num(&wb, 0, 12, 5)), (shown, 250.0));
    let want = [all, 55.0 * 3.5, 5.0, 2.5 * (1.0 + 16.0 + 49.0 + 100.0), 12.0, 0.2, 0.3, shown];
    for (r, w) in want.iter().enumerate() {
        assert!((num(&wb, 1, r as u32, 0) - w).abs() < 1e-9, "row {}: {} not {}", r + 1, num(&wb, 1, r as u32, 0), w);
    }
    assert_eq!(wb.sheets[1].value(8, 0), Value::Error(XlError::Ref));
    assert_eq!(num(&wb, 1, 9, 0), 3.0);
}

#[test]
fn styles() {
    let wb = open(&file()).unwrap();
    // Medium 9 in the file's own blue: heading, first column, stripes by the rows that show
    let head = look(&wb, 2, 2);
    assert_eq!((head.fill, head.font_color, head.bold, head.bottom.style), (Some(0x4472C4), Some(0xFFFFFF), true, BorderStyle::Thick));
    assert_eq!(look(&wb, 4, 1).fill, Some(0x4472C4));
    // (to within a shade of Excel's own)
    let near = |a: u32, b: u32| [16, 8, 0].iter().all(|s| ((a >> s & 255) as i32 - (b >> s & 255) as i32).abs() <= 1);
    for (r, c) in [(3, 0xB4C6E7), (4, 0xD9E1F2), (6, 0xB4C6E7), (7, 0xD9E1F2)] {
        assert!(near(look(&wb, r, 3).fill.unwrap(), c), "row {}: {:06X}", r + 1, look(&wb, r, 3).fill.unwrap());
    }
    // the workbook's own style: two rows to a stripe
    let h = look(&wb, 2, 7);
    assert_eq!((h.fill, h.font_color), (Some(0x7030A0), Some(0xFFFFFF)));
    assert_eq!([3, 4, 6].map(|r| look(&wb, r, 8).fill), [Some(0xE4DFEC), Some(0xE4DFEC), None].map(|x| x));
    assert_eq!(look(&wb, 3, 8).right, Border { style: BorderStyle::Thin, color: 0x7030A0 });
    // every built-in style can be shown
    for n in tables::builtin_names() {
        assert!(tables::style(&wb, &n).is_some(), "{}", n);
    }
    assert_eq!(tables::builtin_names().len(), 60);
}

#[test]
fn saved_as_they_were() {
    let a = open(&file()).unwrap();
    for ext in ["xlsx", "ods"] {
        let p = temp(&format!("t.{}", ext));
        save(&a, &p).unwrap();
        let b = open(&p).unwrap();
        assert_eq!(a.sheets[0].tables, b.sheets[0].tables, "{}", ext);
        assert_eq!(a.sheets[0].filtered_rows, b.sheets[0].filtered_rows);
        for r in 0..10 {
            assert_eq!(a.sheets[1].value(r, 0), b.sheets[1].value(r, 0), "{} row {}", ext, r + 1);
            if ext == "xlsx" {
                assert_eq!(formula(&a, 1, r, 0), formula(&b, 1, r, 0));
            }
        }
        if ext == "xlsx" {
            assert_eq!(a.table_styles, b.table_styles);
            assert_eq!(a.theme, b.theme);
        } else {
            assert_eq!(formula(&b, 1, 0, 0), "SUM(Sales!$F$4:$F$13)");
        }
    }
    let p = temp("t.xlsx");
    let t = part(&p, "xl/tables/table1.xml");
    for x in [
        r#"displayName="SalesData" ref="B3:F14" totalsRowCount="1">"#,
        r#"<autoFilter ref="B3:F13"><filterColumn colId="0"><filters><filter val="North"/><filter val="South"/></filters></filterColumn></autoFilter>"#,
        r#"<tableColumn id="1" name="Region" totalsRowLabel="Total"/>"#,
        r#"<tableColumn id="3" name="Qty" totalsRowFunction="sum"/>"#,
        r#"totalsRowFunction="custom"><totalsRowFormula>SalesData[[#Totals],[Total]]/SalesData[[#Totals],[Qty]]</totalsRowFormula>"#,
        r#"<calculatedColumnFormula>SalesData[[#This Row],[Qty]]*SalesData[[#This Row],[Unit price]]</calculatedColumnFormula>"#,
        r#"<tableStyleInfo name="TableStyleMedium9" showFirstColumn="1" showLastColumn="0" showRowStripes="1" showColumnStripes="0"/>"#,
    ] {
        assert!(t.contains(x), "{}\n{}", x, t);
    }
    let s = part(&p, "xl/worksheets/sheet1.xml");
    assert!(s.contains("<f>SalesData[[#This Row],[Qty]]*SalesData[[#This Row],[Unit price]]</f>"));
    assert!(s.contains(r#"<tableParts count="2">"#) && s.ends_with("</tableParts></worksheet>"));
    assert!(tabula::io::losses(&a, "xls").iter().any(|l| l.contains("tables")));
    // .xls has no tables: ordinary references in their place
    let p = temp("t.xls");
    save(&a, &p).unwrap();
    let b = open(&p).unwrap();
    assert_eq!(formula(&b, 0, 3, 5), "$D4*$E4");
    assert_eq!(formula(&b, 1, 0, 0), "SUM(Sales!$F$4:$F$13)");
}

fn small() -> Workbook {
    let mut wb = Workbook::new();
    for (r, row) in [["Item", "Qty", "Price"], ["a", "2", "10"], ["b", "3", "20"], ["c", "4", "30"]].iter().enumerate() {
        for (c, t) in row.iter().enumerate() {
            wb.set_input(0, r as u32, c as u32, t);
        }
    }
    assert_eq!(tables::create(&mut wb, 0, Range::new(0, 0, 3, 2), true, None).unwrap(), "Table1");
    wb
}

fn enter(wb: &mut Workbook, r: u32, c: u32, t: &str) {
    wb.set_input(0, r, c, t);
    tables::sync_headings(wb);
    tables::after_entry(wb, 0, Range::cell(r, c));
    wb.recalc();
}

#[test]
fn growing_and_calculated_columns() {
    let mut wb = small();
    enter(&mut wb, 0, 5, "=SUM(Table1[Qty])");
    assert_eq!(num(&wb, 0, 0, 5), 9.0);
    // a heading beside the table adds a column, and a formula fills it
    enter(&mut wb, 0, 3, "Value");
    enter(&mut wb, 1, 3, "=[@Qty]*[@Price]");
    assert_eq!([1, 2, 3].map(|r| num(&wb, 0, r, 3)), [20.0, 60.0, 120.0]);
    // typing below adds a row, with the formula, and what refers to the table sees it
    enter(&mut wb, 4, 0, "d");
    enter(&mut wb, 4, 1, "10");
    enter(&mut wb, 4, 2, "5");
    assert_eq!(wb.sheets[0].tables[0].range.to_a1(), "A1:D5");
    assert_eq!((num(&wb, 0, 4, 3), num(&wb, 0, 0, 5)), (50.0, 19.0));
    // a row put in the middle, and one deleted
    ops::insert_delete(&mut wb, 0, Axis::Rows, 2, 1);
    wb.recalc();
    assert_eq!((formula(&wb, 0, 2, 3), wb.sheets[0].tables[0].range.r2), ("[@Qty]*[@Price]".into(), 5));
    enter(&mut wb, 2, 1, "100");
    assert_eq!(num(&wb, 0, 0, 5), 119.0);
    ops::insert_delete(&mut wb, 0, Axis::Rows, 1, -2);
    wb.recalc();
    assert_eq!((num(&wb, 0, 0, 5), wb.sheets[0].tables[0].range.r2), (17.0, 3));
    // columns
    ops::insert_delete(&mut wb, 0, Axis::Cols, 1, 1);
    assert_eq!(wb.sheets[0].tables[0].columns.iter().map(|c| c.name.as_str()).collect::<Vec<_>>(), ["Item", "Column1", "Qty", "Price", "Value"]);
    assert_eq!(wb.sheets[0].value(0, 1), Value::Text("Column1".into()));
    wb.recalc();
    assert_eq!(num(&wb, 0, 0, 6), 17.0);
    // without the column it adds up, a formula says so
    ops::insert_delete(&mut wb, 0, Axis::Cols, 2, -1);
    wb.recalc();
    assert_eq!(wb.sheets[0].value(0, 5), Value::Error(XlError::Ref));
}

#[test]
fn names_and_headings() {
    let mut wb = small();
    enter(&mut wb, 0, 5, "=SUM(Table1[Qty])");
    enter(&mut wb, 1, 5, "=ROWS(Table1)");
    enter(&mut wb, 0, 3, "Value");
    enter(&mut wb, 1, 3, "=[@Qty]+1");
    enter(&mut wb, 0, 1, "Number sold");
    assert_eq!(formula(&wb, 0, 0, 5), "SUM(Table1[Number sold])");
    assert_eq!(formula(&wb, 0, 3, 3), "[@[Number sold]]+1");
    assert_eq!((num(&wb, 0, 0, 5), num(&wb, 0, 3, 3)), (9.0, 5.0));
    // repeated or emptied headings get names of their own
    enter(&mut wb, 0, 2, "Item");
    enter(&mut wb, 0, 0, "");
    assert_eq!(wb.sheets[0].tables[0].columns.iter().map(|c| c.name.as_str()).collect::<Vec<_>>(), ["Column1", "Number sold", "Item2", "Value"]);
    tables::rename(&mut wb, 0, 0, "Orders").unwrap();
    wb.recalc();
    assert_eq!((formula(&wb, 0, 0, 5), formula(&wb, 0, 1, 5)), ("SUM(Orders[Number sold])".into(), "ROWS(Orders)".into()));
    assert_eq!(num(&wb, 0, 1, 5), 3.0);
    for bad in ["A1", "My table", "1st", "", "R", "TRUE"] {
        assert!(tables::rename(&mut wb, 0, 0, bad).is_err(), "{}", bad);
    }
    // a copy of the sheet has a table of its own
    let mut copy = wb.sheets[0].clone();
    copy.name = "Copy".into();
    wb.sheets.push(copy);
    tables::rename_copies(&mut wb, 1);
    assert_eq!((wb.sheets[1].tables[0].name.as_str(), formula(&wb, 1, 0, 5)), ("Orders1", "SUM(Orders1[Number sold])".into()));
}

#[test]
fn totals_headers_and_back_to_cells() {
    let mut wb = small();
    enter(&mut wb, 4, 5, "below");
    tables::set_totals(&mut wb, 0, 0, true);
    wb.recalc();
    assert_eq!((wb.sheets[0].value(4, 0), formula(&wb, 0, 4, 2), num(&wb, 0, 4, 2)), (Value::Text("Total".into()), "SUBTOTAL(109,[Price])".into(), 60.0));
    // Tab in the last cell puts a row above the totals
    assert_eq!(tables::add_row(&mut wb, 0, 0), 4);
    enter(&mut wb, 4, 2, "40");
    assert_eq!((num(&wb, 0, 5, 2), wb.sheets[0].tables[0].range.r2), (100.0, 5));
    tables::set_totals(&mut wb, 0, 0, false);
    assert!(wb.sheets[0].is_blank_at(5, 2) && wb.sheets[0].tables[0].range.r2 == 4);
    tables::set_header(&mut wb, 0, 0, false);
    assert!(wb.sheets[0].is_blank_at(0, 0) && wb.sheets[0].tables[0].range.r1 == 1);
    tables::set_header(&mut wb, 0, 0, true);
    assert_eq!((wb.sheets[0].value(0, 1), wb.sheets[0].tables[0].range.r1), (Value::Text("Qty".into()), 0));
    enter(&mut wb, 0, 7, "=SUM(Table1[Price])");
    let was = look(&wb, 0, 0);
    tables::to_range(&mut wb, 0, 0);
    wb.recalc();
    assert!(wb.sheets[0].tables.is_empty());
    assert_eq!((formula(&wb, 0, 0, 7), num(&wb, 0, 0, 7)), ("SUM($C$2:$C$5)".into(), 100.0));
    assert_eq!(look(&wb, 0, 0), was);
}

/// A block with no headings gets a row for them.
#[test]
fn made_without_headings() {
    let mut wb = Workbook::new();
    for r in 0..3 {
        wb.set_input(0, r, 0, &format!("{}", r + 1));
    }
    wb.set_input(0, 0, 3, "=SUM(A1:A3)");
    tables::create(&mut wb, 0, Range::new(0, 0, 2, 0), false, None).unwrap();
    wb.recalc();
    assert_eq!((wb.sheets[0].value(0, 0), wb.sheets[0].tables[0].range.to_a1()), (Value::Text("Column1".into()), "A1:A4".into()));
    assert_eq!((num(&wb, 0, 3, 0), num(&wb, 0, 0, 3)), (3.0, 6.0));
    assert!(tables::create(&mut wb, 0, Range::new(2, 0, 5, 1), true, None).is_err());
}

/// Each table filters and sorts by itself.
#[test]
fn two_filters() {
    let mut wb = open(&file()).unwrap();
    wb.sheets[0].filter_at_mut(2, 1).unwrap().filters.clear();
    ops::apply_filters(&mut wb, 0);
    assert!(wb.sheets[0].filtered_rows.is_empty());
    assert_eq!(ops::filter_values(&wb, 0, 2, 7).len(), 3);
    wb.sheets[0].filter_at_mut(4, 8).unwrap().filters.insert(7, ColFilter::Values(["north".to_string()].into()));
    ops::apply_filters(&mut wb, 0);
    assert_eq!(wb.sheets[0].filtered_rows, [4, 5].into());
    assert_eq!(ops::data_region(&wb.sheets[0], Range::cell(5, 2)).to_a1(), "B3:F13");
}

/// Removing duplicates makes the table shorter; cutting and pasting moves it.
#[test]
fn duplicates_and_moving() {
    let mut wb = small();
    enter(&mut wb, 4, 0, "a");
    enter(&mut wb, 4, 1, "2");
    enter(&mut wb, 4, 2, "10");
    enter(&mut wb, 0, 6, "=SUM(Table1[Qty])");
    let r = wb.sheets[0].tables[0].range;
    assert_eq!(ops::remove_duplicates(&mut wb, 0, r, &[0, 1, 2], true).0, 1);
    wb.recalc();
    assert_eq!((wb.sheets[0].tables[0].range.to_a1(), num(&wb, 0, 0, 6)), ("A1:C4".into(), 9.0));
    let clip = ops::copy(&wb, 0, Range::new(0, 0, 3, 2), true);
    ops::paste(&mut wb, &clip, 0, Range::cell(10, 1), ops::PasteOpts::default());
    enter(&mut wb, 12, 2, "30");
    assert_eq!((wb.sheets[0].tables[0].range.to_a1(), num(&wb, 0, 0, 6)), ("B11:D14".into(), 36.0));
}
