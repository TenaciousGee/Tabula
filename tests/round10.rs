//! Series names in hidden cells, row and column groups read from .xlsx, and Excel's
//! built-in short date.

use tabula::address::Range;
use tabula::chart::{Chart, DataRef, Series, resolve};
use tabula::workbook::Workbook;

fn dir() -> std::path::PathBuf {
    let d = std::env::temp_dir().join("tabula_round10_test");
    std::fs::create_dir_all(&d).unwrap();
    d
}

fn liquidity() -> Workbook {
    let mut wb = Workbook::new();
    wb.set_input(0, 0, 1, "Actual");
    wb.set_input(0, 0, 2, "Adjusted");
    for r in 1..6 {
        wb.set_input(0, r, 0, &format!("W{}", r));
        wb.set_input(0, r, 1, &(r * 10).to_string());
        wb.set_input(0, r, 2, &(r * 12).to_string());
    }
    wb.recalc();
    wb
}

fn chart() -> Chart {
    let series = (1..3)
        .map(|c| Series {
            name_ref: Some(DataRef::new("Sheet1", Range::cell(0, c))),
            cats: Some(DataRef::new("Sheet1", Range::new(1, 0, 5, 0))),
            vals: Some(DataRef::new("Sheet1", Range::new(1, c, 5, c))),
            ..Default::default()
        })
        .collect();
    Chart { series, ..Default::default() }
}

#[test]
fn series_names_in_hidden_rows_still_show() {
    let mut wb = liquidity();
    // the heading row is inside a collapsed group
    wb.sheets[0].hidden_rows.insert(0);
    let names: Vec<String> = resolve(&wb, &chart()).into_iter().map(|s| s.name).collect();
    assert_eq!(names, vec!["Actual", "Adjusted"]);
}

#[test]
fn hidden_data_is_left_out_unless_the_chart_shows_it() {
    let mut wb = liquidity();
    wb.sheets[0].hidden_rows.insert(2);
    let ch = chart();
    assert_eq!(resolve(&wb, &ch)[0].vals.len(), 4);
    let ch = Chart { show_hidden: true, ..chart() };
    assert_eq!(resolve(&wb, &ch)[0].vals.len(), 5);
}

#[test]
fn groups_round_trip_through_xlsx() {
    let mut wb = liquidity();
    for r in 2..5 {
        wb.sheets[0].row_outline.insert(r, 1);
    }
    wb.sheets[0].row_outline.insert(3, 2);
    wb.sheets[0].col_outline.insert(1, 1);
    wb.sheets[0].col_outline.insert(2, 1);
    wb.sheets[0].hidden_rows.insert(3);
    let p = dir().join("groups.xlsx");
    tabula::io::save(&wb, &p).unwrap();
    let back = tabula::io::open(&p).unwrap();
    let sh = &back.sheets[0];
    assert_eq!(sh.row_outline.get(&2), Some(&1));
    assert_eq!(sh.row_outline.get(&3), Some(&2));
    assert_eq!(sh.row_outline.get(&4), Some(&1));
    assert_eq!(sh.row_outline.get(&5), None);
    assert_eq!(sh.col_outline.get(&1), Some(&1));
    assert_eq!(sh.col_outline.get(&2), Some(&1));
    assert!(sh.hidden_rows.contains(&3));
}

#[test]
fn excel_groups_are_read() {
    // an Excel file with rows 2-4 grouped (one level) and row 3 nested in a second level
    let p = dir().join("excel_groups.xlsx");
    let wb = liquidity();
    tabula::io::save(&wb, &p).unwrap();
    // put Excel's own row markup in the saved sheet
    let f = std::fs::File::open(&p).unwrap();
    let mut z = zip::ZipArchive::new(f).unwrap();
    let out_p = dir().join("excel_groups2.xlsx");
    let mut out = zip::ZipWriter::new(std::fs::File::create(&out_p).unwrap());
    for i in 0..z.len() {
        let mut e = z.by_index(i).unwrap();
        let name = e.name().to_string();
        let mut data = vec![];
        std::io::Read::read_to_end(&mut e, &mut data).unwrap();
        if name == "xl/worksheets/sheet1.xml" {
            let s = String::from_utf8(data).unwrap();
            let s = s
                .replace("<row r=\"2\"", "<row r=\"2\" outlineLevel=\"1\"")
                .replace("<row r=\"3\"", "<row r=\"3\" hidden=\"1\" outlineLevel=\"2\"")
                .replace("<row r=\"4\"", "<row r=\"4\" outlineLevel=\"1\"");
            data = s.into_bytes();
        }
        out.start_file(name, zip::write::SimpleFileOptions::default()).unwrap();
        std::io::Write::write_all(&mut out, &data).unwrap();
    }
    out.finish().unwrap();
    let back = tabula::io::open(&out_p).unwrap();
    let sh = &back.sheets[0];
    assert_eq!(sh.row_outline.get(&1), Some(&1));
    assert_eq!(sh.row_outline.get(&2), Some(&2));
    assert_eq!(sh.row_outline.get(&3), Some(&1));
    assert!(sh.hidden_rows.contains(&2));
}

#[test]
fn excel_short_date_follows_the_region() {
    let mut wb = Workbook::new();
    wb.set_input(0, 0, 0, "46000");
    let mut st = wb.style(0).clone();
    st.num_fmt = tabula::io::xlsx::short_date().into();
    let sid = wb.intern_style(st);
    wb.sheets[0].cell_mut(0, 0).style = sid;
    let p = dir().join("dates.xlsx");
    tabula::io::save(&wb, &p).unwrap();
    // saved as Excel's built-in short date (number format 14)
    let f = std::fs::File::open(&p).unwrap();
    let mut z = zip::ZipArchive::new(f).unwrap();
    let mut styles = String::new();
    std::io::Read::read_to_string(&mut z.by_name("xl/styles.xml").unwrap(), &mut styles).unwrap();
    assert!(styles.contains("numFmtId=\"14\""), "{}", styles);
    let back = tabula::io::open(&p).unwrap();
    let f = &back.style(back.sheets[0].style_id(0, 0)).num_fmt;
    assert_eq!(f, tabula::io::xlsx::short_date());
}

#[test]
fn empty_cells_and_hidden_data_settings_round_trip() {
    use tabula::chart::Blanks;
    let mut wb = liquidity();
    wb.set_input(0, 3, 1, "");
    wb.recalc();
    let mut ch = chart();
    // gaps by default; zero puts a 0 where the cell is empty
    assert_eq!(resolve(&wb, &ch)[0].vals[2], None);
    ch.blanks = Blanks::Zero;
    assert_eq!(resolve(&wb, &ch)[0].vals[2], Some(0.0));
    for (b, xml) in [(Blanks::Zero, "zero"), (Blanks::Span, "span")] {
        let mut wb2 = wb.clone();
        let mut c = chart();
        c.blanks = b;
        c.show_hidden = true;
        c.kind = tabula::chart::ChartKind::Line;
        wb2.sheets[0].charts.push(c);
        let p = dir().join(format!("blanks_{}.xlsx", xml));
        tabula::io::save(&wb2, &p).unwrap();
        let f = std::fs::File::open(&p).unwrap();
        let mut z = zip::ZipArchive::new(f).unwrap();
        let mut x = String::new();
        std::io::Read::read_to_string(&mut z.by_name("xl/charts/chart1.xml").unwrap(), &mut x).unwrap();
        assert!(x.contains(&format!("<c:dispBlanksAs val=\"{}\"/>", xml)), "{}", x);
        // as Excel writes it: no <c:plotVisOnly val="1"/> when hidden data is shown
        assert!(!x.contains("<c:plotVisOnly"));
        let back = tabula::io::open(&p).unwrap();
        assert_eq!(back.sheets[0].charts[0].blanks, b);
        assert!(back.sheets[0].charts[0].show_hidden);
    }
}
