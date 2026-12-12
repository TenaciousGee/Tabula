use std::time::Instant;
use tabula::workbook::Workbook;
#[test]
#[ignore]
fn big_recalc() {
    let mut wb = Workbook::new();
    let accts = ["Rent", "Utilities", "Salaries", "Travel", "Software", "Consulting"];
    let n = 50_000u32;
    for r in 0..n {
        wb.set_input(0, r, 0, accts[(r % 6) as usize]);
        wb.set_input(0, r, 1, &format!("{}", (r * 37 % 1000) as f64 + 0.25));
        wb.set_input(0, r, 2, &format!("=ROUND(B{}*0.2,2)", r + 1));
    }
    for i in 0..300u32 {
        wb.set_input(0, i, 5, &format!("=SUMIFS(B:B,A:A,\"{}\")", accts[(i % 6) as usize]));
        wb.set_input(0, i, 6, &format!("=COUNTIFS(A:A,\"{}\",B:B,\">500\")", accts[(i % 6) as usize]));
    }
    let t = Instant::now();
    wb.recalc();
    let full = t.elapsed();
    let t = Instant::now();
    wb.set_input(0, 0, 1, "999");
    wb.recalc();
    let edit = t.elapsed();
    eprintln!("cells={} full recalc={:?} edit+recalc={:?} F1={:?}", wb.sheets[0].cells.len(), full, edit, wb.sheets[0].value(0, 5));
    let t = Instant::now();
    let c = wb.clone();
    eprintln!("undo snapshot clone {:?} ({} cells)", t.elapsed(), c.sheets[0].cells.len());
}
