//! Times a recalculation after one edit for common workbook shapes, sampling the progress the
//! status bar would show (threads in use, percentage) every 100 ms.
//!
//! cargo run --profile fast --example calc_scenarios [name]

use std::sync::atomic::{AtomicBool, Ordering};
use std::sync::Arc;
use std::time::{Duration, Instant};
use tabula::workbook::Workbook;

fn sampled(label: &str, wb: &mut Workbook, edit: (usize, u32, u32, &str)) {
    let stop = Arc::new(AtomicBool::new(false));
    let s2 = stop.clone();
    let t0 = Instant::now();
    let sampler = std::thread::spawn(move || {
        let mut out = Vec::new();
        while !s2.load(Ordering::Relaxed) {
            std::thread::sleep(Duration::from_millis(100));
            let t = t0.elapsed().as_secs_f32();
            match tabula::calcprogress::snapshot() {
                Some((n, f)) => out.push(format!("{:.1}s:{}t/{:.0}%", t, n, f * 100.0)),
                None if tabula::calcprogress::preparing() => out.push(format!("{:.1}s:prep", t)),
                None => out.push(format!("{:.1}s:idle", t)),
            }
        }
        out
    });
    wb.set_input(edit.0, edit.1, edit.2, edit.3);
    wb.recalc();
    let el = t0.elapsed();
    stop.store(true, Ordering::Relaxed);
    let samples = sampler.join().unwrap();
    let shown: Vec<_> = if samples.len() > 14 {
        samples.iter().take(7).chain(samples.iter().skip(samples.len() - 7)).cloned().collect()
    } else {
        samples
    };
    println!("{:<34} {:>8.2?}  {}", label, el, shown.join(" "));
}

fn numbers(wb: &mut Workbook, n: u32) {
    for r in 0..n {
        wb.set_input(0, r, 0, &format!("{}", (r * 7919) % 10007));
    }
}

fn main() {
    let only = std::env::args().nth(1);
    let want = |n: &str| only.as_deref().map(|o| o == n).unwrap_or(true);
    let n = 100_000u32;

    if want("chain") {
        // running balance: B2 = B1 + A2 down 100,000 rows
        let mut wb = Workbook::new();
        numbers(&mut wb, n);
        wb.set_input(0, 0, 1, "=A1");
        for r in 1..n {
            wb.set_input(0, r, 1, &format!("=B{}+A{}", r, r + 1));
        }
        wb.recalc_full();
        sampled("running balance 100k", &mut wb, (0, 0, 0, "5"));
    }
    if want("chainsum") {
        // running balance plus a share of the total on every row
        let mut wb = Workbook::new();
        let n: u32 = std::env::var("N").ok().and_then(|v| v.parse().ok()).unwrap_or(30_000);
        numbers(&mut wb, n);
        wb.set_input(0, 0, 1, "=A1");
        for r in 1..n {
            wb.set_input(0, r, 1, &format!("=B{}+A{}", r, r + 1));
        }
        for r in 0..n {
            wb.set_input(0, r, 2, &format!("=A{}/SUM(A:A)", r + 1));
            wb.set_input(0, r, 3, &format!("=SUMIF(B:B,\"<\"&B{})", r + 1));
        }
        wb.recalc_full();
        sampled("balance + SUM/SUMIF cols 30k", &mut wb, (0, 0, 0, "5"));
    }
    if want("model") {
        // a model: 40 columns, each row builds on the row above
        let mut wb = Workbook::new();
        let rows = 5_000;
        numbers(&mut wb, rows);
        for c in 1..41u32 {
            let col = tabula::address::col_to_letters(c);
            let prev = tabula::address::col_to_letters(c - 1);
            wb.set_input(0, 0, c, &format!("={}1", prev));
            for r in 1..rows {
                wb.set_input(0, r, c, &format!("={}{}+{}{}*0.5", col, r, prev, r + 1));
            }
        }
        wb.recalc_full();
        sampled("model 40 cols x 5k rows", &mut wb, (0, 0, 0, "5"));
    }
    if want("indirect") {
        let mut wb = Workbook::new();
        numbers(&mut wb, n);
        for r in 0..50_000u32 {
            wb.set_input(0, r, 2, &format!("=INDIRECT(\"A\"&ROW())*2"));
            wb.set_input(0, r, 3, &format!("=C{}+1", r + 1));
        }
        wb.recalc_full();
        sampled("INDIRECT 50k + dependants", &mut wb, (0, 0, 0, "5"));
    }
    if want("offset") {
        let mut wb = Workbook::new();
        numbers(&mut wb, 20_000);
        for r in 0..20_000u32 {
            wb.set_input(0, r, 2, &format!("=SUM(OFFSET($A$1,0,0,ROW(),1))"));
        }
        wb.recalc_full();
        sampled("OFFSET running sum 20k", &mut wb, (0, 0, 0, "5"));
    }
    if want("few") {
        // a handful of very slow formulas (fewer than a parallel batch)
        let mut wb = Workbook::new();
        numbers(&mut wb, 20_000);
        for r in 0..20u32 {
            wb.set_input(0, r, 2, &format!("=SUMPRODUCT(($A$1:$A$20000>A{})*$A$1:$A$20000*(MOD($A$1:$A$20000,{})=0))", r + 1, r + 2));
        }
        wb.recalc_full();
        sampled("20 heavy SUMPRODUCTs", &mut wb, (0, 0, 0, "5"));
    }
    if want("wide") {
        // weekly cashflow: opening = last week's closing across 52 weeks, and a monthly sheet of
        // SUMIFS over whole rows of it (=SUMIFS(Weekly!$11:$11,Weekly!$5:$5,D$1))
        let mut wb = Workbook::new();
        wb.sheets.push(tabula::workbook::Sheet::new("Monthly"));
        let lines = 40u32;
        for w in 0..52u32 {
            let c = 3 + w;
            let col = tabula::address::col_to_letters(c);
            wb.set_input(0, 4, c, &format!("{}", w / 4 + 1));
            for l in 0..lines {
                wb.set_input(0, 10 + l, c, &format!("{}", (w * 31 + l * 7) % 97));
            }
            let open = if w == 0 { "=C9".to_string() } else { format!("={}{}", tabula::address::col_to_letters(c - 1), 11 + lines + 1) };
            wb.set_input(0, 8, c, &open);
            wb.set_input(0, 10 + lines, c, &format!("=SUM({}11:{}{})", col, col, 10 + lines));
            wb.set_input(0, 11 + lines, c, &format!("={}9+{}{}", col, col, 11 + lines));
            wb.set_input(0, 12 + lines, c, &format!("=IF({}{}<0,\"Overdrawn\",IF({}{}<1000,\"Low\",\"OK\"))", col, 12 + lines, col, 12 + lines));
        }
        wb.set_input(0, 8, 2, "1000");
        for l in 0..(lines + 3) {
            for m in 0..13u32 {
                let mc = tabula::address::col_to_letters(3 + m);
                wb.set_input(1, 4 + l, 3 + m, &format!("=SUMIFS(Sheet1!${}:${},Sheet1!$5:$5,{}$1)", 9 + l, 9 + l, mc));
            }
        }
        for m in 0..13u32 {
            wb.set_input(1, 0, 3 + m, &format!("{}", m + 1));
        }
        wb.recalc_full();
        sampled("weekly chain + whole-row SUMIFS", &mut wb, (0, 8, 2, "5000"));
    }
    if want("circular") {
        // Excel-style circular SUMIFS over the formula's own column
        let mut wb = Workbook::new();
        let rows = 20_000u32;
        for r in 1..=rows {
            wb.set_input(0, r, 1, &format!("K{}", r % 500));
            wb.set_input(0, r, 2, &format!("{}", 1 + r % 7));
            wb.set_input(0, r, 17, &format!("K{}", r % 500));
            wb.set_input(0, r, 4, &format!("=(SUMIFS(E:E,$R:$R,$B{})*1000)/$C{}", r + 1, r + 1));
        }
        wb.recalc_full();
        sampled("circular SUMIFS 20k", &mut wb, (0, 5, 17, "K7"));
    }
}
