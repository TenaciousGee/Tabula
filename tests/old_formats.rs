//! Opening and saving .ods and .xls files keeps their formatting.
mod common;
use common::differences;
use std::path::{Path, PathBuf};
use tabula::io::{losses, open, save};
use tabula::value::Value;
use tabula::workbook::*;

fn data(n: &str) -> PathBuf {
    Path::new(env!("CARGO_MANIFEST_DIR")).join("tests/data").join(n)
}

fn temp(n: &str) -> PathBuf {
    let d = std::env::temp_dir().join(format!("tabula-old-{}", std::process::id()));
    std::fs::create_dir_all(&d).unwrap();
    d.join(n)
}

fn again(wb: &Workbook, name: &str) -> Workbook {
    let p = temp(name);
    save(wb, &p).unwrap();
    open(&p).unwrap()
}

/// Saved as .ods and opened again, nothing at all has changed.
#[test]
fn ods_keeps_everything() {
    for f in ["excel_formats", "all_formats"] {
        let a = open(&data(&format!("{}.xlsx", f))).unwrap();
        let b = again(&a, &format!("{}.ods", f));
        assert_eq!(differences(&a, &b, false), Vec::<String>::new(), "{}", f);
        assert!(b.lost.is_empty());
        // and once more
        assert_eq!(differences(&a, &again(&b, &format!("{}2.ods", f)), false), Vec::<String>::new());
    }
}

/// .xls can't have colour scales, notes or filters written by Tabula, but keeps the rest.
#[test]
fn xls_keeps_the_formatting() {
    for f in ["excel_formats", "all_formats"] {
        let mut a = open(&data(&format!("{}.xlsx", f))).unwrap();
        let mut b = again(&a, &format!("{}.xls", f));
        let said = losses(&a, "xls").join(";");
        assert!(said.contains("conditional formats"), "{}", said);
        assert!(!said.contains("formula"), "{}", said);
        for wb in [&mut a, &mut b] {
            for s in &mut wb.sheets {
                // compared below
                s.cond_formats.clear();
                s.comments.clear();
                s.autofilter = None;
                // rows a filter hid are simply hidden in .xls
                let rows = std::mem::take(&mut s.filtered_rows);
                s.hidden_rows.extend(rows);
            }
        }
        assert_eq!(differences(&a, &b, false), Vec::<String>::new(), "{}", f);
    }
    let a = open(&data("all_formats.xlsx")).unwrap();
    let b = again(&a, "rules.xls");
    let (x, y) = (&a.sheets[3].cond_formats, &b.sheets[3].cond_formats);
    for r in y {
        let o = x.iter().find(|o| o.range == r.range).unwrap();
        assert_eq!(o.format, r.format);
        if matches!(o.rule, CfRule::CellIs { .. } | CfRule::Formula(_) | CfRule::Blanks) {
            assert_eq!(o.rule, r.rule);
        }
    }
    assert_eq!(y.len(), 15);
}

/// The same workbook, converted by LibreOffice, opens looking the way it did.
#[test]
fn files_from_libreoffice() {
    let a = open(&data("all_formats.xlsx")).unwrap();
    for f in ["all_formats_libreoffice.ods", "all_formats_libreoffice.xls"] {
        let mut b = open(&data(f)).unwrap();
        // what LibreOffice itself changes on the way
        let d: Vec<String> = differences(&a, &b, true)
            .into_iter()
            .filter(|l| !["column", "zoom", "colour or view", "frozen", "notes", "h_align", "underline", "G21 formula", "filter", "conditional formats", "F8 style wrap"].iter().any(|w| l.contains(w)))
            .filter(|l| !(f.ends_with("xls") && ["B6", "C6", "D6", "B7", "C7", "D7", "B8", "C8", "D8"].iter().any(|c| l.contains(&format!(" {} style", c)))))
            .collect();
        assert_eq!(d, Vec::<String>::new(), "{}", f);
        // and saving over it changes nothing
        b.path = None;
        let ext = tabula::io::ext(Path::new(f));
        let mut c = again(&b, &format!("lo.{}", ext));
        if ext == "xls" {
            for s in b.sheets.iter_mut().chain(&mut c.sheets) {
                s.comments.clear();
                s.autofilter = None;
            }
        }
        assert_eq!(differences(&b, &c, false), Vec::<String>::new(), "{}", f);
    }
}

/// Formulas survive .xls when it has the functions, and are values when it hasn't.
#[test]
fn xls_formulas() {
    let mut wb = Workbook::new();
    let name = wb.sheets[0].name.clone();
    wb.sheets.push(Sheet::new("Other data"));
    let fs = ["SUM(A1:A3)", "IF(A1>2,\"big\",\"small\")", "SUM('Other data'!A1:B2)*2", "VLOOKUP(2,A1:B3,2,FALSE)", "SUM(A:A)", "SUMPRODUCT((A1:A3>1)*A1:A3)", "A1/0", "(A1+A2)*A3", "AND(A1=1,A2=2)", "COUNTIF($A$1:$A$3,\">1\")"];
    for (i, v) in [1.0, 2.0, 3.0].iter().enumerate() {
        for c in 0..2 {
            wb.sheets[0].cell_mut(i as u32, c).value = Value::Number(*v * (c + 1) as f64);
            wb.sheets[1].cell_mut(i as u32, c).value = Value::Number(*v);
        }
    }
    for (i, f) in fs.iter().enumerate() {
        wb.set_input(0, i as u32, 3, &format!("={}", f));
    }
    wb.set_input(0, 20, 3, "=IFERROR(A1/0,7)");
    wb.recalc();
    assert_eq!(losses(&wb, "xls").len(), 1);
    let b = again(&wb, "formulas.xls");
    assert_eq!(b.sheets[0].name, name);
    for (i, f) in fs.iter().enumerate() {
        let (x, y) = (wb.sheets[0].get(i as u32, 3).unwrap(), b.sheets[0].get(i as u32, 3).unwrap());
        assert_eq!(y.formula.as_deref(), Some(*f));
        assert_eq!(x.value, y.value, "{}", f);
    }
    let c = b.sheets[0].get(20, 3).unwrap();
    assert_eq!((c.formula.clone(), c.value.clone()), (None, Value::Number(7.0)));
}

/// Texts long and many enough to run over from one record to the next.
#[test]
fn xls_long_texts() {
    let mut wb = Workbook::new();
    let t = |i: u32| if i % 7 == 0 { "é€ ".repeat(3000 + i as usize) } else { format!("row {} ", i).repeat(1 + (i as usize * 37) % 900) };
    for r in 0..300 {
        wb.sheets[0].cell_mut(r, 0).value = Value::Text(t(r));
    }
    let b = again(&wb, "long.xls");
    for r in 0..300 {
        assert_eq!(b.sheets[0].value(r, 0), Value::Text(t(r)), "row {}", r);
    }
}

/// Formatting of whole rows and columns, and plain cells in them, in both kinds of file.
#[test]
fn rows_and_columns() {
    let mut wb = Workbook::new();
    let blue = wb.intern_style(Style { fill: Some(0xDDEBF7), num_fmt: "#,##0.00".into(), ..Default::default() });
    let gold = wb.intern_style(Style { fill: Some(0xFFF2CC), bold: true, ..Default::default() });
    let plain = wb.plain_style();
    let s = &mut wb.sheets[0];
    s.col_styles.insert(2, blue);
    s.row_styles.insert(4, gold);
    s.def_row_height = Some(25.0);
    s.cells.insert((1, 2), Cell { value: Value::Number(5.0), ..Default::default() });
    s.cells.insert((2, 2), Cell { value: Value::Number(6.0), style: plain, ..Default::default() });
    s.cells.insert((4, 1), Cell { value: Value::Number(7.0), style: plain, ..Default::default() });
    for ext in ["ods", "xls"] {
        let b = again(&wb, &format!("lines.{}", ext));
        assert_eq!(differences(&wb, &b, false), Vec::<String>::new(), "{}", ext);
        assert_eq!(b.style(b.sheets[0].style_id(900, 2)).fill, Some(0xDDEBF7), "{}", ext);
        assert_eq!(b.style(b.sheets[0].style_id(4, 200)).fill, Some(0xFFF2CC), "{}", ext);
        assert_eq!(b.sheets[0].cells.len(), 3, "{}", ext);
        assert_eq!(b.sheets[0].row_height(700), 25.0, "{}", ext);
    }
}

/// OpenDocument files from Excel keep conditions in the cells' styles, and formulas another way.
#[test]
fn ods_from_excel() {
    let content = r#"<?xml version="1.0"?><office:document-content xmlns:office="o" xmlns:style="s" xmlns:table="t" xmlns:text="x" xmlns:fo="f" xmlns:number="n"><office:automatic-styles><number:number-style style:name="N3"><number:number number:min-integer-digits="1" number:grouping="true"/></number:number-style><style:style style:name="ce1" style:family="table-cell" style:parent-style-name="Default" style:data-style-name="N3"><style:map style:condition="cell-content()&gt;5" style:apply-style-name="cf1" style:base-cell-address="Sheet1.A1"/></style:style></office:automatic-styles><office:body><office:spreadsheet><table:table table:name="Sheet1"><table:table-column table:number-columns-repeated="16384" table:default-cell-style-name="ce9"/><table:table-row><table:table-cell table:style-name="ce1" office:value-type="float" office:value="4000"><text:p>4,000</text:p></table:table-cell><table:table-cell office:value-type="date" office:date-value="2026-12-28"><text:p>28/12/2026</text:p></table:table-cell></table:table-row><table:table-row table:number-rows-repeated="3"><table:table-cell table:style-name="ce1" table:formula="msoxl:=SUM(A1,1)" office:value-type="float" office:value="9"/></table:table-row></table:table></office:spreadsheet></office:body></office:document-content>"#;
    let styles = r##"<office:document-styles xmlns:office="o" xmlns:style="s" xmlns:fo="f"><office:styles><style:style style:name="Default" style:family="table-cell"><style:text-properties fo:font-family="Aptos" fo:font-size="12pt"/></style:style><style:style style:name="cf1" style:family="table-cell"><style:table-cell-properties fo:background-color="#ff0000"/></style:style></office:styles></office:document-styles>"##;
    let p = temp("excel.ods");
    let mut z = zip::ZipWriter::new(std::fs::File::create(&p).unwrap());
    for (n, d) in [("content.xml", content), ("styles.xml", styles)] {
        z.start_file(n, zip::write::SimpleFileOptions::default()).unwrap();
        std::io::Write::write_all(&mut z, d.as_bytes()).unwrap();
    }
    z.finish().unwrap();
    let wb = open(&p).unwrap();
    let s = &wb.sheets[0];
    assert_eq!(wb.display(0, 0, 0).text, "4,000");
    assert_eq!((wb.style(0).font_name.as_str(), wb.style(0).font_size), ("Aptos", 120));
    assert!(tabula::numfmt::is_date_format(&wb.style(s.style_id(0, 1)).num_fmt));
    assert_eq!(s.get(1, 0).unwrap().formula.as_deref(), Some("SUM(A1,1)"));
    assert_eq!(s.get(3, 0).unwrap().formula.as_deref(), Some("SUM(A3,1)"));
    assert_eq!(s.cond_formats.len(), 1);
    let c = &s.cond_formats[0];
    assert_eq!((c.range.r1, c.range.r2, c.format.fill), (0, 3, Some(0xFF0000)));
    assert_eq!(c.rule, CfRule::CellIs { op: ">".into(), v1: "5".into(), v2: String::new() });
}

/// Each kind of line is written as something that reads back as itself.
#[test]
fn border_forms() {
    assert!(tabula::io::ods_read::border_forms_ok());
}

/// Filled-down (shared), array, named and newer formulas, as LibreOffice writes them.
#[test]
fn formulas_from_libreoffice() {
    for ext in ["xls", "ods"] {
        let mut wb = open(&data(&format!("formulas_libreoffice.{}", ext))).unwrap();
        for round in 0..2 {
            let s = &wb.sheets[0];
            for r in 0..40u32 {
                let n = (r + 1) as f64;
                let f = |c: u32| s.get(r, c).unwrap().formula.clone().unwrap();
                assert_eq!(f(2), format!("A{0}*$B$1+B{0}", r + 1), "{}", ext);
                assert_eq!(f(3), format!("IFERROR(A{}/0,\"none\")", r + 1), "{}", ext);
                assert_eq!(f(4), format!("'It''s data'!A{}+1", r + 1), "{}", ext);
                assert_eq!((s.value(r, 2), s.value(r, 3), s.value(r, 4)), (Value::Number(n * 4.0), Value::Text("none".into()), Value::Number(n + 1.0)), "{} row {}", ext, r);
            }
            assert_eq!([0, 1, 2].map(|r| s.value(r, 7)), [2.0, 4.0, 6.0].map(Value::Number), "{} array", ext);
            assert_eq!(s.get(1, 6).unwrap().formula.as_deref(), Some("SUMIFS(B:B,A:A,\">3\")"));
            assert_eq!(s.get(2, 6).unwrap().value, Value::Number(28.0));
            assert_eq!(s.get(3, 6).unwrap().formula.as_deref(), Some("SUM({1,2;3,4})"));
            if ext == "xls" {
                // a named range
                assert_eq!(s.get(0, 6).unwrap().formula.as_deref(), Some("SUM(Rates)"));
            }
            if round == 0 {
                // the same again once everything's been worked out here
                wb.recalc_full();
            }
        }
    }
}
