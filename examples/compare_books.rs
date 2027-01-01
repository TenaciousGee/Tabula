//! Lists what differs between two spreadsheets: compare_books a.xlsx b.ods [loose]
#[path = "../tests/common/mod.rs"]
mod common;
fn main() {
    let a: Vec<String> = std::env::args().skip(1).collect();
    let open = |p: &String| tabula::io::open(std::path::Path::new(p)).unwrap();
    let (x, y) = (open(&a[0]), open(&a[1]));
    let d = common::differences(&x, &y, a.get(2).is_some());
    for l in d.iter().take(60) {
        println!("{}", l);
    }
    println!("{} differences; not loaded: {:?} / {:?}", d.len(), x.lost, y.lost);
}
