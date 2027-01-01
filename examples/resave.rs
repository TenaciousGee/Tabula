//! Opens a file and saves it again with Tabula's writer: resave in.xlsx out.xlsx
fn main() {
    let a: Vec<String> = std::env::args().skip(1).collect();
    let wb = tabula::io::open(std::path::Path::new(&a[0])).expect("open");
    tabula::io::save(&wb, std::path::Path::new(&a[1])).expect("save");
}
