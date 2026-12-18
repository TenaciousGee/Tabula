//! File import/export.

pub mod csv_io;
pub mod ods;
pub mod xls;
pub mod xlsx;
pub mod xlsx_charts;
pub mod xlsx_extra;

use crate::workbook::Workbook;
use std::path::Path;

pub fn ext(path: &Path) -> String {
    path.extension().map(|e| e.to_string_lossy().to_lowercase()).unwrap_or_default()
}

pub fn open(path: &Path) -> Result<Workbook, String> {
    let e = ext(path);
    if !matches!(e.as_str(), "xlsx" | "xlsm") {
        // calamine reads these in one go
        crate::progress::phase(0.0, 0.9, crate::progress::estimate_secs(path, 0.6));
    }
    let mut wb = match e.as_str() {
        "xlsx" | "xlsm" => xlsx::read(path)?,
        "xls" => xls::read(path)?,
        "ods" => ods::read(path)?,
        "csv" | "txt" | "tsv" => csv_io::read(path)?,
        e => return Err(format!("Unsupported file type: .{}", e)),
    };
    let formulas: usize = wb.sheets.iter().map(|s| s.cells.len()).sum();
    crate::progress::phase(0.9, 1.0, 0.1 + formulas as f32 / 1_000_000.0);
    if wb.sheets.is_empty() {
        wb.sheets.push(crate::workbook::Sheet::new("Sheet1"));
    }
    wb.path = Some(path.to_path_buf());
    wb.active = 0;
    wb.dirty = false;
    wb.recalc_loaded(false);
    Ok(wb)
}

pub const PIVOT_PROP: &str = "TabulaPivots";
pub const FILTER_PROP: &str = "TabulaChartFilters";

/// Chart Filters as text: "sheet,chart,s=1.3,c=0.2;..." (hidden series and category positions).
pub fn chart_filters_meta(wb: &Workbook) -> String {
    let mut out = vec![];
    for (si, sh) in wb.sheets.iter().enumerate() {
        for (ci, ch) in sh.charts.iter().enumerate() {
            let hs: Vec<String> = ch.series.iter().enumerate().filter(|(_, s)| s.fmt.hidden).map(|(i, _)| i.to_string()).collect();
            if hs.is_empty() && ch.hidden_cats.is_empty() {
                continue;
            }
            let hc: Vec<String> = ch.hidden_cats.iter().map(|i| i.to_string()).collect();
            out.push(format!("{},{},s={},c={}", si, ci, hs.join("."), hc.join(".")));
        }
    }
    out.join(";")
}

pub fn apply_chart_filters_meta(wb: &mut Workbook, meta: &str) {
    for item in meta.split(';') {
        let parts: Vec<&str> = item.split(',').collect();
        if parts.len() < 4 {
            continue;
        }
        let (Ok(si), Ok(ci)) = (parts[0].parse::<usize>(), parts[1].parse::<usize>()) else { continue };
        let nums = |p: &str, pre: &str| -> Vec<usize> { p.strip_prefix(pre).unwrap_or("").split('.').filter_map(|x| x.parse().ok()).collect() };
        let Some(ch) = wb.sheets.get_mut(si).and_then(|s| s.charts.get_mut(ci)) else { continue };
        for i in nums(parts[2], "s=") {
            if let Some(s) = ch.series.get_mut(i) {
                s.fmt.hidden = true;
            }
        }
        ch.hidden_cats = nums(parts[3], "c=");
    }
}

/// PivotTable definitions, one per line, for storing in a file's custom properties.
pub fn pivots_meta(wb: &Workbook) -> String {
    wb.sheets.iter().flat_map(|sh| sh.pivots.iter().map(move |p| crate::pivot::to_string(&sh.name, p))).collect::<Vec<_>>().join("\n")
}

/// Restore PivotTable definitions saved by `pivots_meta`.
pub fn apply_pivots_meta(wb: &mut Workbook, s: &str) {
    for line in s.lines() {
        if let Some((sheet, p)) = crate::pivot::from_string(line.trim()) {
            if let Some(si) = wb.sheet_index(&sheet) {
                wb.sheets[si].pivots.push(p);
            }
        }
    }
}

/// Save; returns warnings (e.g. features not representable in the target format).
pub fn save(wb: &Workbook, path: &Path) -> Result<Vec<String>, String> {
    let cells: usize = wb.sheets.iter().map(|s| s.cells.len()).sum();
    crate::progress::phase(0.0, 1.0, 0.2 + cells as f32 / 400_000.0);
    match ext(path).as_str() {
        "xlsx" | "xlsm" => xlsx::write(wb, path),
        "xls" => xls::write(wb, path),
        "ods" => ods::write(wb, path),
        "csv" => csv_io::write(wb, path, b','),
        "tsv" | "txt" => csv_io::write(wb, path, b'\t'),
        e => Err(format!("Unsupported file type: .{}", e)),
    }
}

/// Convert ODF formula syntax ("of:=SUM([.A1:.B2];[$Sheet2.C3])") to Excel syntax.
pub fn odf_to_excel_formula(f: &str) -> String {
    let f = f.strip_prefix("of:").unwrap_or(f);
    let f = f.strip_prefix('=').unwrap_or(f);
    let mut out = String::with_capacity(f.len());
    let ch: Vec<char> = f.chars().collect();
    let mut i = 0;
    while i < ch.len() {
        let c = ch[i];
        if c == '"' {
            out.push(c);
            i += 1;
            while i < ch.len() {
                out.push(ch[i]);
                if ch[i] == '"' {
                    if i + 1 < ch.len() && ch[i + 1] == '"' {
                        out.push('"');
                        i += 2;
                        continue;
                    }
                    break;
                }
                i += 1;
            }
            i += 1;
            continue;
        }
        if c == '[' {
            let mut j = i + 1;
            let mut inner = String::new();
            while j < ch.len() && ch[j] != ']' {
                inner.push(ch[j]);
                j += 1;
            }
            i = j + 1;
            // inner like ".A1:.B2" or "$Sheet2.A1" or "Sheet 2.A1:Sheet 2.B3"
            let parts: Vec<&str> = inner.split(':').collect();
            let mut sheet: Option<String> = None;
            let mut cells = Vec::new();
            for p in parts {
                let p = p.trim();
                let (sh, cell) = match p.rfind('.') {
                    Some(k) => (&p[..k], &p[k + 1..]),
                    None => ("", p),
                };
                let sh = sh.trim_start_matches('$');
                let sh = sh.trim_matches('\'');
                if !sh.is_empty() && sheet.is_none() {
                    sheet = Some(sh.to_string());
                }
                cells.push(cell.to_string());
            }
            if let Some(s) = sheet {
                out.push_str(&crate::formula::parser::quote_sheet(&s));
                out.push('!');
            }
            out.push_str(&cells.join(":"));
            continue;
        }
        if c == ';' {
            out.push(',');
        } else {
            out.push(c);
        }
        i += 1;
    }
    out
}

/// Convert Excel formula to ODF OpenFormula syntax.
pub fn excel_to_odf_formula(f: &str, own_sheet: &str) -> String {
    use crate::formula::parser::{TokKind, tokenize};
    let Ok(toks) = tokenize(f) else { return format!("of:={}", f) };
    let mut out = String::from("of:=");
    let _ = own_sheet;
    for t in toks {
        let src = &f[t.start..t.end];
        match &t.kind {
            TokKind::Ref(r) => {
                let mut r2 = r.clone();
                r2.sheet = None;
                let body = r2.to_text();
                let sheet_prefix = r.sheet.as_ref().map(|s| format!("${}", if s.contains(' ') || s.contains('\'') { format!("'{}'", s.replace('\'', "''")) } else { s.clone() }));
                let parts: Vec<&str> = body.split(':').collect();
                let mapped: Vec<String> = parts
                    .iter()
                    .map(|p| match &sheet_prefix {
                        Some(sp) => format!("{}.{}", sp, p),
                        None => format!(".{}", p),
                    })
                    .collect();
                out.push('[');
                out.push_str(&mapped.join(":"));
                out.push(']');
            }
            TokKind::Comma => out.push(';'),
            TokKind::Func(name) if ODF_MS_FUNCS.contains(&name.as_str()) => {
                out.push_str("COM.MICROSOFT.");
                out.push_str(name);
                out.push('(');
            }
            _ => out.push_str(src),
        }
    }
    out
}

const ODF_MS_FUNCS: &[&str] = &[
    "CONCAT", "TEXTJOIN", "IFS", "SWITCH", "MAXIFS", "MINIFS", "XLOOKUP", "XMATCH", "FILTER", "SORT", "UNIQUE", "SEQUENCE", "TEXTBEFORE", "TEXTAFTER", "TEXTSPLIT",
];

/// Colour helpers
pub fn argb_to_rgb(s: &str) -> Option<u32> {
    let s = s.trim_start_matches('#');
    let s = if s.len() == 8 { &s[2..] } else { s };
    if s.len() != 6 {
        return None;
    }
    u32::from_str_radix(s, 16).ok()
}

#[cfg(test)]
mod tests {
    use super::*;
    #[test]
    fn odf() {
        assert_eq!(odf_to_excel_formula("of:=SUM([.A1:.B2];[$Sheet2.C3])"), "SUM(A1:B2,Sheet2!C3)");
        assert_eq!(excel_to_odf_formula("SUM(A1:B2,Sheet2!C3)", "S"), "of:=SUM([.A1:.B2];[$Sheet2.C3])");
    }
}
