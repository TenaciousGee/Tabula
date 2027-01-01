//! The fast .xlsx reader gives the same workbook as the umya-based one.

use std::path::Path;
use tabula::value::Value;
use tabula::workbook::Workbook;

fn same(path: &Path) -> Workbook {
    let fast = tabula::io::xlsx::read_fast(path).expect("fast reader");
    let slow = tabula::io::xlsx::read_umya(path).expect("umya reader");
    assert_eq!(fast.sheets.len(), slow.sheets.len(), "{:?}", path);
    for (a, b) in fast.sheets.iter().zip(&slow.sheets) {
        assert_eq!(a.name, b.name);
        assert_eq!(a.hidden, b.hidden);
        assert_eq!(a.cells.len(), b.cells.len(), "{} cells in {}", path.display(), a.name);
        for ((k, x), (k2, y)) in a.cells.iter().zip(b.cells.iter()) {
            assert_eq!(k, k2);
            assert_eq!(x.formula, y.formula, "{}!{:?}", a.name, k);
            // (umya loses the formatting of cells whose named style has its "apply" flags off, and
            // doesn't read indents, so only its own idea of the basics is compared; see formats.rs)
            if !path.ends_with("excel_formats.xlsx") {
                let (p, q) = (fast.style(x.style), slow.style(y.style));
                assert_eq!((&p.num_fmt, &p.font_name, p.font_size, p.bold, p.italic, p.fill, p.font_color, p.left, p.bottom), (&q.num_fmt, &q.font_name, q.font_size, q.bold, q.italic, q.fill, q.font_color, q.left, q.bottom), "{}!{:?}", a.name, k);
            }
            // umya keeps only the last run of rich text written in the cell; the fast reader all
            // and umya leaves Excel's _xHHHH_ character codes undecoded
            let decoded = |q: &str| q.replace("_x000D_", "\r").replace("_x000A_", "\n").replace("_x0009_", "\t");
            if !matches!((&x.value, &y.value), (Value::Text(p), Value::Text(q)) if p.ends_with(q.as_str()) || *p == decoded(q)) {
                assert_eq!(x.value, y.value, "{}!{:?}", a.name, k);
            }
        }
        let mut wa: Vec<_> = a.col_widths.iter().map(|(k, v)| (*k, *v as i32)).collect();
        let mut wbb: Vec<_> = b.col_widths.iter().map(|(k, v)| (*k, *v as i32)).collect();
        // (umya gives a width of its own, 8.43 characters, to some columns the file says nothing of)
        wbb.retain(|w| w.1 != 59 || wa.contains(w));
        wa.sort();
        wbb.sort();
        assert_eq!(wa, wbb);
        assert_eq!(a.hidden_cols, b.hidden_cols);
        // (umya doesn't read what filters are set to, so rows they hide are just hidden)
        let gone = |s: &tabula::workbook::Sheet| s.hidden_rows.union(&s.filtered_rows).copied().collect::<std::collections::BTreeSet<u32>>();
        assert_eq!(gone(a), gone(b));
        assert_eq!(a.merges, b.merges);
        assert_eq!((a.freeze_rows, a.freeze_cols), (b.freeze_rows, b.freeze_cols));
        assert_eq!(a.tab_color, b.tab_color);
    }
    fast
}

#[test]
fn excel_files_read_the_same_both_ways() {
    for e in std::fs::read_dir("tests/data").unwrap() {
        let p = e.unwrap().path();
        // (umya can't open all_formats: it stops at an icon set with a reversed order. Nor does it open
        // protected files, or know the default font of LibreOffice's.
        // Nor any but Calibri 11, which these with slicers have.
        // In pivots_collapsed it darkens colours twice over)
        let other = p.file_stem().is_some_and(|n| n.to_string_lossy().contains("password") || n.to_string_lossy().ends_with("_lo"));
        if !other && p.extension().map(|x| x == "xlsx").unwrap_or(false) && !p.ends_with("all_formats.xlsx") && !p.ends_with("cond_samples.xlsx") && !p.ends_with("cond_new_styles.xlsx") && !p.ends_with("pivots_collapsed.xlsx") && !p.ends_with("slicer_table.xlsx") && !p.ends_with("timeline.xlsx") && !p.ends_with("slicers_sheets.xlsx") && !p.ends_with("cell_styles.xlsx") {
            same(&p);
        }
    }
}

#[test]
fn shared_formulas_and_strings() {
    let wb = same(Path::new("tests/data/shared_formulas.xlsx"));
    let s = &wb.sheets[0];
    assert_eq!(s.get(8, 1).unwrap().formula.as_deref(), Some("A9*2+$A$2"));
    assert_eq!(s.get(0, 1).unwrap().value, Value::Text("Rich text & more".into()));
    assert_eq!(s.get(0, 2).unwrap().value, Value::Text("Line\\rbreak".replace("\\r", "\r")));
    assert_eq!(s.get(0, 3).unwrap().value, Value::Bool(true));
    assert_eq!(s.freeze_rows, 1);
    assert!(s.hidden_rows.contains(&11));
    assert_eq!(s.merges.len(), 1);
}

#[test]
fn tabula_saved_files_read_the_same_both_ways() {
    let mut wb = Workbook::new();
    for r in 0..3000u32 {
        wb.set_input(0, r, 0, &format!("{}", r));
        wb.set_input(0, r, 1, &format!("Item {}", r % 50));
        wb.set_input(0, r, 2, &format!("=A{}*2", r + 1));
    }
    wb.recalc_full();
    let p = std::env::temp_dir().join("tabula_fast_reader_test.xlsx");
    tabula::io::save(&wb, &p).unwrap();
    let back = same(&p);
    assert_eq!(back.sheets[0].get(2999, 2).unwrap().formula.as_deref(), Some("A3000*2"));
    let _ = std::fs::remove_file(p);
}
