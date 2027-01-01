//! Opens an .xlsx with the fast reader and with the umya reader and reports any difference.
//!
//! cargo run --profile fast --example compare_readers -- file.xlsx...

use tabula::workbook::Workbook;

fn load(path: &std::path::Path, umya: bool) -> (Workbook, std::time::Duration) {
    // SAFETY: single-threaded at this point; the variable only picks the reader
    unsafe {
        if umya {
            std::env::set_var("TABULA_UMYA", "1");
            std::env::remove_var("TABULA_FAST");
        } else {
            std::env::remove_var("TABULA_UMYA");
            std::env::set_var("TABULA_FAST", "1");
        }
    }
    let t = std::time::Instant::now();
    let wb = tabula::io::open(path).expect("open");
    (wb, t.elapsed())
}

fn main() {
    let _ = rayon::ThreadPoolBuilder::new().stack_size(tabula::calcprogress::STACK).build_global();
    let mut bad = 0;
    for p in std::env::args().skip(1) {
        let path = std::path::Path::new(&p);
        let (a, ta) = load(path, false);
        let (b, tb) = load(path, true);
        let mut diffs: Vec<String> = Vec::new();
        let mut d = |s: String| {
            if diffs.len() < 25 {
                diffs.push(s);
            }
        };
        if a.sheets.len() != b.sheets.len() {
            d(format!("sheet count {} vs {}", a.sheets.len(), b.sheets.len()));
        }
        let mut cells = 0usize;
        for (x, y) in a.sheets.iter().zip(&b.sheets) {
            let n = &x.name;
            if x.name != y.name || x.hidden != y.hidden {
                d(format!("sheet {:?}/{} vs {:?}/{}", x.name, x.hidden, y.name, y.hidden));
            }
            let keys: std::collections::BTreeSet<(u32, u32)> = x.cells.iter().map(|(k, _)| *k).chain(y.cells.iter().map(|(k, _)| *k)).collect();
            for k in keys {
                cells += 1;
                let (cx, cy) = (x.cells.get(&k), y.cells.get(&k));
                let addr = tabula::address::CellRef::new(k.0, k.1).to_a1();
                match (cx, cy) {
                    (Some(cx), Some(cy)) => {
                        let same_val = cx.value == cy.value || matches!((&cx.value, &cy.value), (tabula::value::Value::Number(p), tabula::value::Value::Number(q)) if (p - q).abs() <= 1e-9 * p.abs().max(1.0));
                        if !same_val {
                            d(format!("{}!{} value {:?} vs {:?}", n, addr, cx.value, cy.value));
                        }
                        if cx.formula != cy.formula {
                            d(format!("{}!{} formula {:?} vs {:?}", n, addr, cx.formula, cy.formula));
                        }
                        let (sx, sy) = (a.style(cx.style), b.style(cy.style));
                        if sx != sy {
                            d(format!("{}!{} style {:?} vs {:?}", n, addr, sx, sy));
                        }
                    }
                    (p, q) => d(format!("{}!{} present {} vs {} ({:?} / {:?})", n, addr, p.is_some(), q.is_some(), p.map(|c| &c.value), q.map(|c| &c.value))),
                }
            }
            let dbg = |s: &tabula::workbook::Sheet| {
                let mut cw: Vec<_> = s.col_widths.iter().map(|(k, v)| (*k, *v as i64)).collect();
                cw.sort();
                let mut rh: Vec<_> = s.row_heights.iter().map(|(k, v)| (*k, *v as i64)).collect();
                rh.sort();
                let mut hr: Vec<_> = s.hidden_rows.iter().copied().collect();
                hr.sort();
                let mut hc: Vec<_> = s.hidden_cols.iter().copied().collect();
                hc.sort();
                let mut ro: Vec<_> = s.row_outline.iter().map(|(k, v)| (*k, *v)).collect();
                ro.sort();
                let mut co: Vec<_> = s.col_outline.iter().map(|(k, v)| (*k, *v)).collect();
                co.sort();
                vec![
                    ("col widths", format!("{:?}", cw)),
                    ("row heights", format!("{:?}", rh)),
                    ("hidden rows", format!("{:?}", hr)),
                    ("hidden cols", format!("{:?}", hc)),
                    ("row outline", format!("{:?}", ro)),
                    ("col outline", format!("{:?}", co)),
                    ("merges", format!("{:?}", s.merges)),
                    ("freeze", format!("{:?}", (s.freeze_rows, s.freeze_cols))),
                    ("autofilter", format!("{:?}", s.autofilter.as_ref().map(|f| f.range))),
                    ("tab colour", format!("{:?}", s.tab_color)),
                    ("cond formats", format!("{:?}", s.cond_formats)),
                    ("validations", format!("{:?}", s.validations)),
                    ("print area", format!("{:?}", s.print_area)),
                    ("page", format!("{:?}", s.page)),
                    ("charts", format!("{}", s.charts.len())),
                    ("comments", format!("{:?}", s.comments)),
                ]
            };
            for ((what, p), (_, q)) in dbg(x).into_iter().zip(dbg(y)) {
                if p != q {
                    let cut = |s: &str| s.chars().take(160).collect::<String>();
                    d(format!("{} {}: {} vs {}", n, what, cut(&p), cut(&q)));
                }
            }
        }
        println!("{}: {} cells, fast {:.2?}, umya {:.2?}, {} differences", p, cells, ta, tb, diffs.len());
        for x in &diffs {
            println!("    {}", x);
        }
        bad += diffs.len();
    }
    std::process::exit(if bad > 0 { 1 } else { 0 });
}
