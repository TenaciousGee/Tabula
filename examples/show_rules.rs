//! Lists the conditional formats of a spreadsheet.
fn main() {
    let wb = tabula::io::open(std::path::Path::new(&std::env::args().nth(1).unwrap())).unwrap();
    for s in &wb.sheets {
        for c in &s.cond_formats {
            println!("{} {:?} {:?} {}", s.name, c.range, c.rule, c.stop_if_true);
        }
        println!("{} notes {:?} page {:?}", s.name, s.comments, s.page);
    }
}
