//! What an .xlsx file has that Tabula can't keep is listed when it's opened, so that it's said
//! before the file is saved over.
use std::path::{Path, PathBuf};
use tabula::io::{open, save};

fn data(n: &str) -> PathBuf {
    Path::new(env!("CARGO_MANIFEST_DIR")).join("tests/data").join(n)
}

fn lost(n: &str) -> Vec<String> {
    open(&data(n)).unwrap().lost
}

#[test]
fn whats_lost_is_listed() {
    let l = lost("cond_samples.xlsx");
    for what in ["pictures or shapes on", "header or footer", "single words"] {
        assert!(l.iter().any(|x| x.contains(what)), "{}: {:?}", what, l);
    }
}

/// Files with nothing of the kind aren't held up, nor are those saved by Tabula.
#[test]
fn nothing_is_made_up() {
    for n in ["all_formats.xlsx", "charts.xlsx", "slicers_two.xlsx", "slicers_sheets.xlsx", "timeline.xlsx", "tables.xlsx", "excel_chart_styled.xlsx", "cond_new_styles.xlsx"] {
        assert!(lost(n).is_empty(), "{}: {:?}", n, lost(n));
        let p = std::env::temp_dir().join(format!("tabula_kept_{}_{}", std::process::id(), n));
        save(&open(&data(n)).unwrap(), &p).unwrap();
        let b = open(&p).unwrap();
        std::fs::remove_file(&p).ok();
        assert!(b.lost.is_empty(), "{}: {:?}", n, b.lost);
    }
}

/// Charts of kinds added in Excel 2016 have no series that Tabula knows; the file still opens.
#[test]
fn newer_charts() {
    let l = lost("charts_newer.xlsx");
    assert!(l.iter().any(|x| x.contains("waterfall")), "{:?}", l);
}
