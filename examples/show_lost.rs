//! Lists what Tabula couldn't keep of each file: show_lost a.xlsx b.ods …
fn main() {
    for a in std::env::args().skip(1) {
        match tabula::io::open(std::path::Path::new(&a)) {
            Ok(wb) => println!("{}: {:?}", a, wb.lost),
            Err(e) => println!("{}: {}", a, e),
        }
    }
}
