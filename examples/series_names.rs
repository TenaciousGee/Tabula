//! Prints the series names Tabula resolves for each chart in a workbook.
fn main() {
    for a in std::env::args().skip(1) {
        let wb = tabula::io::open(std::path::Path::new(&a)).unwrap();
        for (si, sh) in wb.sheets.iter().enumerate() {
            for (k, ch) in sh.charts.iter().enumerate() {
                let names: Vec<String> = tabula::chart::resolve(&wb, ch).into_iter().map(|s| s.name).collect();
                let refs: Vec<String> = ch.series.iter().map(|s| format!("{:?}|{}", s.name_ref.as_ref().map(|r| format!("{}!{:?}", r.sheet, r.range)), s.name_text)).collect();
                println!("{} sheet{} chart{}: {:?}  {:?}", a.rsplit('/').next().unwrap(), si, k, names, refs);
            }
        }
    }
}
