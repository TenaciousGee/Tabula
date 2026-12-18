//! Prints how the open and save progress bars move for a file, to check the estimates.
use std::time::Instant;
fn trace<T: Send + 'static>(name: &str, f: impl FnOnce() -> T + Send + 'static) -> T {
    let t = Instant::now();
    let h = std::thread::spawn(f);
    let mut line = String::new();
    while !h.is_finished() {
        std::thread::sleep(std::time::Duration::from_millis(250));
        line.push_str(&format!(" {:.0}", tabula::progress::fraction() * 100.0));
    }
    let r = h.join().unwrap();
    println!("{} {:.2?}:{}", name, t.elapsed(), line);
    tabula::progress::done();
    r
}
fn main() {
    let p = std::path::PathBuf::from(std::env::args().nth(1).unwrap());
    let q = p.clone();
    let wb = trace("open", move || tabula::io::open(&q).unwrap());
    let out = std::env::temp_dir().join("progress_trace.xlsx");
    trace("save", move || tabula::io::save(&wb, &out).unwrap());
}
