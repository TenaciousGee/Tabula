use std::time::Instant;
fn main() {
    let p = std::env::args().nth(1).unwrap();
    let t = Instant::now();
    let mut wb = tabula::io::open(std::path::Path::new(&p)).unwrap();
    println!("open+recalc: {:.2?}", t.elapsed());
    let n: usize = wb.sheets.iter().map(|s| s.cells.len()).sum();
    let f: usize = wb.sheets.iter().map(|s| s.cells.values().filter(|c| c.formula.is_some()).count()).sum();
    println!("cells {} formulas {}", n, f);
    let ci = wb.sheet_index("Calc").unwrap();
    for (r, c) in [(40001u32, 4u32), (40001, 5), (40002, 5)] {
        println!("Calc {:?} = {:?}", (r, c), wb.sheets[ci].value_ref(r, c));
    }
    let li = wb.sheet_index("Lookup").unwrap();
    for (r, c) in [(1u32, 1u32), (1, 2), (1, 3), (1, 5), (2, 5), (3, 5)] {
        println!("Lookup {:?} = {:?}", (r, c), wb.sheets[li].value_ref(r, c));
    }
    let t = Instant::now();
    let _c = wb.clone();
    println!("clone (undo snapshot): {:.2?}", t.elapsed());
    let t = Instant::now();
    wb.set_input(0, 5, 4, "123");
    wb.recalc();
    println!("edit + recalc: {:.2?}", t.elapsed());
    let t = Instant::now();
    wb.set_input(ci, 10, 17, "K0001");
    wb.recalc();
    println!("edit a SUMIFS key + recalc: {:.2?}", t.elapsed());
    println!("Calc (40002, 5) = {:?}", wb.sheets[ci].value_ref(40002, 5));
    let t = Instant::now();
    wb.set_input(0, 7, 17, "K0005");
    wb.recalc();
    println!("edit an XLOOKUP key + recalc: {:.2?}", t.elapsed());
    let t = Instant::now();
    wb.recalc_full();
    println!("full recalc: {:.2?}  circular={}", t.elapsed(), wb.circular);
    println!("Calc (40002, 5) = {:?}", wb.sheets[ci].value_ref(40002, 5));
    println!("Lookup B2 = {:?} C2 = {:?}", wb.sheets[li].value_ref(1, 1), wb.sheets[li].value_ref(1, 2));
    let t = Instant::now();
    let _e = tabula::formula::eval::Evaluator::new(&wb);
    println!("Evaluator::new: {:.2?}", t.elapsed());
}
