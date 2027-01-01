//! CSV / TSV import and export (export writes displayed values, as Excel does).

use crate::workbook::{Sheet, Workbook};
use std::path::Path;

fn sniff(sample: &str, ext: &str) -> u8 {
    if ext == "tsv" {
        return b'\t';
    }
    let first: String = sample.lines().take(5).collect::<Vec<_>>().join("\n");
    let count = |c: char| first.matches(c).count();
    let cands = [(b',', count(',')), (b';', count(';')), (b'\t', count('\t')), (b'|', count('|'))];
    cands.iter().max_by_key(|c| c.1).filter(|c| c.1 > 0).map(|c| c.0).unwrap_or(b',')
}

pub fn read(path: &Path) -> Result<Workbook, String> {
    let bytes = std::fs::read(path).map_err(|e| e.to_string())?;
    let text = match String::from_utf8(bytes.clone()) {
        Ok(s) => s,
        Err(_) => bytes.iter().map(|&b| b as char).collect(), // Latin-1 fallback
    };
    let text = text.strip_prefix('\u{feff}').unwrap_or(&text).to_string();
    let delim = sniff(&text, &super::ext(path));
    let mut rdr = csv::ReaderBuilder::new().has_headers(false).flexible(true).delimiter(delim).from_reader(text.as_bytes());
    let mut wb = Workbook::new();
    wb.sheets.clear();
    let name = path.file_stem().map(|s| s.to_string_lossy().chars().take(31).collect()).unwrap_or_else(|| "Sheet1".to_string());
    wb.sheets.push(Sheet::new(&name));
    for (r, rec) in rdr.records().enumerate() {
        let rec = rec.map_err(|e| e.to_string())?;
        if r as u32 >= crate::address::MAX_ROWS {
            break;
        }
        for (c, field) in rec.iter().enumerate() {
            if !field.is_empty() && (c as u32) < crate::address::MAX_COLS {
                wb.set_input(0, r as u32, c as u32, field);
            }
        }
    }
    Ok(wb)
}

pub fn write(wb: &Workbook, path: &Path, delim: u8) -> Result<Vec<String>, String> {
    let sh = wb.sheet();
    let (rows, cols) = sh.used_extent();
    let mut w = csv::WriterBuilder::new().delimiter(delim).from_path(path).map_err(|e| e.to_string())?;
    for r in 0..rows {
        let mut rec = Vec::with_capacity(cols as usize);
        for c in 0..cols {
            let f = wb.display(wb.active, r, c);
            rec.push(f.text.trim().to_string());
        }
        w.write_record(&rec).map_err(|e| e.to_string())?;
    }
    w.flush().map_err(|e| e.to_string())?;
    let mut warn = vec![];
    if wb.sheets.len() > 1 {
        warn.push(format!("Only the active sheet '{}' was saved; CSV does not support multiple sheets.", sh.name));
    }
    Ok(warn)
}
