//! Opens a workbook, then times recalculating after each edit, as the app does.
//!
//! cargo run --profile fast --example edit_file -- file.xlsx "Sheet!D13=5" ...
//! Set TABULA_PROFILE=1 for the engine's stage timings.

use std::sync::atomic::{AtomicBool, Ordering};
use std::sync::Arc;
use std::time::{Duration, Instant};

fn main() {
    let _ = rayon::ThreadPoolBuilder::new().stack_size(tabula::calcprogress::STACK).build_global();
    let args: Vec<String> = std::env::args().skip(1).collect();
    let t = Instant::now();
    let mut wb = tabula::io::open(std::path::Path::new(&args[0])).expect("open");
    let formulas: usize = wb.sheets.iter().map(|s| s.cells.iter().filter(|(_, c)| c.formula.is_some()).count()).sum();
    println!("opened in {:.2?}: {} sheets, {} formulas", t.elapsed(), wb.sheets.len(), formulas);
    for e in &args[1..] {
        let (addr, val) = e.split_once('=').expect("Sheet!A1=value");
        let (sheet, cell) = addr.rsplit_once('!').expect("Sheet!A1");
        let si = wb.sheet_index(sheet.trim_matches('\'')).expect("sheet");
        let (cr, _, _) = tabula::address::parse_a1(cell).expect("cell");
        let (r, c) = (cr.row, cr.col);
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
        wb.set_input(si, r, c, val);
        wb.recalc();
        let el = t0.elapsed();
        stop.store(true, Ordering::Relaxed);
        let s = sampler.join().unwrap();
        let shown: Vec<_> = if s.len() > 12 { s.iter().take(6).chain(s.iter().skip(s.len() - 6)).cloned().collect() } else { s };
        println!("{:<28} {:>9.2?}  {}", e, el, shown.join(" "));
    }
}
