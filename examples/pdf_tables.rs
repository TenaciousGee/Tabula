//! Shows what Import Data finds in files: cargo run --example pdf_tables FILE...
fn main() {
    for f in std::env::args().skip(1) {
        match tabula::import::parts(std::path::Path::new(&f), None) {
            Ok(v) => {
                for p in v {
                    println!("== {f}: {} ({} rows)", p.name, p.rows.len());
                    for r in p.rows.iter().take(8) {
                        println!("  {}", r.iter().map(|f| f.text.as_str()).collect::<Vec<_>>().join(" | "));
                    }
                }
            }
            Err(e) => println!("== {f}: {e}"),
        }
    }
}
