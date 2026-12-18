//! Open Excel-made files with charts, save them with Tabula, and compare the chart XML.
use std::io::Read;
fn charts(p: &std::path::Path) -> Vec<(String, String)> {
    let mut z = zip::ZipArchive::new(std::fs::File::open(p).unwrap()).unwrap();
    let mut out = vec![];
    for i in 0..z.len() {
        let mut e = z.by_index(i).unwrap();
        let n = e.name().to_string();
        if n.starts_with("xl/charts/chart") && n.ends_with(".xml") {
            let mut s = String::new();
            e.read_to_string(&mut s).unwrap();
            out.push((n, s));
        }
    }
    out.sort();
    out
}
fn main() {
    let dir = std::env::args().nth(1).unwrap();
    let out = std::path::PathBuf::from("/tmp/rt/out");
    std::fs::create_dir_all(&out).unwrap();
    let (mut same, mut diff, mut fail, mut total) = (0, 0, 0, 0);
    let mut entries: Vec<_> = std::fs::read_dir(&dir).unwrap().filter_map(|e| e.ok()).map(|e| e.path()).filter(|p| p.file_name().unwrap().to_string_lossy().starts_with("chart")).collect();
    entries.sort();
    for p in entries {
        let name = p.file_name().unwrap().to_string_lossy().to_string();
        let wb = match tabula::io::open(&p) {
            Ok(w) => w,
            Err(e) => {
                println!("OPEN FAIL {}: {}", name, e);
                fail += 1;
                continue;
            }
        };
        let o = out.join(&name);
        if let Err(e) = tabula::io::save(&wb, &o) {
            println!("SAVE FAIL {}: {}", name, e);
            fail += 1;
            continue;
        }
        let a = charts(&p);
        let b = charts(&o);
        total += 1;
        // compare chart contents irrespective of part numbering
        let mut av: Vec<&String> = a.iter().map(|x| &x.1).collect();
        let mut bv: Vec<&String> = b.iter().map(|x| &x.1).collect();
        av.sort();
        bv.sort();
        if av == bv {
            same += 1;
        } else {
            diff += 1;
            if std::env::var("SHOW").is_ok() {
                println!("DIFF {} ({} vs {} charts)", name, a.len(), b.len());
            }
        }
    }
    println!("files {} identical charts {} different {} failed {}", total, same, diff, fail);
}
