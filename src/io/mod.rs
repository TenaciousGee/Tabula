//! File import/export.

pub mod csv_io;
pub mod odf_format;
pub mod ods;
pub mod ods_charts;
pub mod ods_read;
pub mod rules;
pub mod xls;
pub mod xls_charts;
pub mod xls_filters;
pub mod xls_formula;
pub mod xls_notes;
pub mod xls_read;
pub mod xlsx;
mod xlsx_cond;
pub mod xlsx_charts;
pub mod xlsx_extra;
pub mod xlsx_fast;
pub mod xlsx_filters;
mod xlsx_lost;
pub mod xlsx_styles;
pub mod xlsx_pivots;
pub mod xlsx_slicers;
pub mod xlsx_tables;

use crate::workbook::Workbook;
use std::path::Path;

pub fn ext(path: &Path) -> String {
    path.extension().map(|e| e.to_string_lossy().to_lowercase()).unwrap_or_default()
}

pub fn open(path: &Path) -> Result<Workbook, String> {
    open_with(path, None)
}

/// Opens a file that may be protected with a password. The error is `crypt::NEEDED` if it is and
/// none was given, or `crypt::WRONG`.
pub fn open_with(path: &Path, password: Option<&str>) -> Result<Workbook, String> {
    let mut wb = match crate::crypt::unlock(path, &ext(path), password)? {
        None => read(path)?,
        Some((plain, password)) => {
            let mut wb = crate::crypt::Private::with(&format!("book.{}", ext(path)), |p| {
                std::fs::write(p, &plain).map_err(|e| e.to_string())?;
                read(p)
            })?;
            wb.password = password.map(|p| p.into());
            wb
        }
    };
    wb.path = Some(path.to_path_buf());
    Ok(wb)
}

fn read(path: &Path) -> Result<Workbook, String> {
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
    let left_on = match e.as_str() {
        "xlsx" | "xlsm" => xlsx::active_sheet(path),
        "ods" => ods_read::active_sheet(path),
        // (the reader has set it)
        "xls" => wb.sheets.get(wb.active).map(|s| s.name.clone()),
        _ => None,
    };
    // on the sheet it was left on, unless that's hidden
    let shown = |i: &usize| !wb.sheets[*i].hidden;
    wb.active = left_on.and_then(|n| wb.sheet_index(&n)).filter(shown).or_else(|| (0..wb.sheets.len()).find(shown)).unwrap_or(0);
    wb.dirty = false;
    wb.recalc_loaded(false);
    crate::pivot::find_toggles(&mut wb);
    Ok(wb)
}

pub const PIVOT_PROP: &str = "TabulaPivots";
pub const FILTER_PROP: &str = "TabulaChartFilters";
pub const SLICER_PROP: &str = "TabulaSlicers";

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

/// Slicers and timelines likewise.
pub fn slicers_meta(wb: &Workbook) -> String {
    wb.sheets.iter().flat_map(|sh| sh.slicers.iter().filter(|s| s.kept.is_none()).map(|s| crate::slicer::to_string(wb, &sh.name, s))).collect::<Vec<_>>().join("\n")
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

/// What a file of this type can't hold, as phrases such as "charts on 'Summary'".
pub fn losses(wb: &Workbook, ext: &str) -> Vec<String> {
    let mut out = vec![];
    let on = |what: &str, f: &dyn Fn(&crate::workbook::Sheet) -> bool| {
        let names: Vec<&str> = wb.sheets.iter().filter(|s| f(s)).map(|s| s.name.as_str()).collect();
        match names.as_slice() {
            [] => None,
            [a] => Some(format!("{} on '{}'", what, a)),
            [a, b] => Some(format!("{} on '{}' and '{}'", what, a, b)),
            [a, ..] => Some(format!("{} on '{}' and {} other sheets", what, a, names.len() - 1)),
        }
    };
    if wb.password.is_some() && matches!(ext, "csv" | "tsv" | "txt") {
        out.push("the password: a text file can't have one, so anyone could read it".into());
    }
    if ext == "xls" {
        let sheet = |n: &str| wb.sheet_index(n).and_then(|i| u16::try_from(i).ok());
        let table = xls_formula::name_table(wb);
        let n: usize = wb
            .sheets
            .iter()
            .enumerate()
            .map(|(k, s)| {
                let find = |raw: &str| xls_formula::name_number(wb, k, raw, |f| table.iter().position(|t| (t.sheet, t.at) == f));
                let enc = xls_formula::Encoder { sheet: &sheet, base: None, name: &find };
                s.cells.iter().filter(|((r, c), x)| *r < 65536 && *c < 256 && x.formula.is_some() && crate::tables::plain_ast(wb, k, *r, *c, x).as_ref().is_none_or(|e| enc.encode(e).is_none())).count()
            })
            .sum();
        if n > 0 {
            out.push(format!("{} formula{} that Excel 97-2003 files can't hold, which {} by {} current value{}", n, if n == 1 { "" } else { "s" }, if n == 1 { "is replaced" } else { "are replaced" }, if n == 1 { "its" } else { "their" }, if n == 1 { "" } else { "s" }));
        }
        let listed = |v: &[crate::names::DefinedName]| v.iter().filter(|d| d.listed()).count();
        let names = listed(&wb.names) + wb.sheets.iter().map(|s| listed(&s.names)).sum::<usize>();
        let kept = table.iter().filter(|t| crate::names::list(wb, t.sheet)[t.at].listed()).count();
        if kept < names {
            out.push(format!("{} defined name{}", names - kept, if names - kept == 1 { "" } else { "s" }));
        }
        out.extend(on("cells beyond row 65,536 or column IV", &|s| {
            let (r, c) = s.data_extent();
            r > 65536 || c > 256
        }));
        out.extend(on("some conditional formats", &|s| xls::kept_rules(s).len() < s.cond_formats.len()));
        let kept: Vec<bool> = (0..wb.sheets.len()).map(|k| rules::xls_records(wb, k, &table).1 == 0).collect();
        out.extend(on("some data validation rules", &|s| wb.sheets.iter().position(|x| std::ptr::eq(x, s)).is_some_and(|k| !kept[k])));
        out.extend(on("some links", &|s| s.links.iter().any(|l| crate::weblinks::to_xls(l).is_none())));
        out.extend(on("some notes", &|s| !xls_notes::all_fit(s)));
        let kept: Vec<bool> = (0..wb.sheets.len()).map(|k| xls_filters::fits(wb, k)).collect();
        out.extend(on("filters by colour, or with more than two values ticked (their rows stay hidden)", &|s| wb.sheets.iter().position(|x| std::ptr::eq(x, s)).is_some_and(|k| !kept[k])));
        out.extend(on("tables (kept as plain cells)", &|s| !s.tables.is_empty()));
        out.extend(on("PivotTables (kept as plain values)", &|s| !s.pivots.is_empty() || !s.kept_pivots.is_empty()));
        out.extend(on("slicers and timelines (what they hide stays hidden)", &|s| !s.slicers.is_empty()));
        out.extend(on("text beyond 32,767 characters in a cell", &|s| s.cells.values().any(|c| matches!(&c.value, crate::value::Value::Text(t) if t.len() > 32767))));
    }
    out.extend(crate::protect::losses(wb, ext));
    if ext == "xls" {
        out.extend(on("some charts (their place or their data is beyond the format's rows and columns)", &|s| !xls_charts::all_fit(wb, s)));
        out.extend(on("parts of some charts (trendlines, error bars, combined or special types)", &|s| s.charts.iter().any(ods_charts::more_than_kept)));
        out.extend(on("Chart Filters (every series and category is shown)", &|s| s.charts.iter().any(|c| !c.hidden_cats.is_empty() || c.series.iter().any(|x| x.fmt.hidden))));
    }
    if ext == "ods" {
        out.extend(on("PivotTables that use features only Excel has (kept as plain values)", &|s| !s.kept_pivots.is_empty()));
        out.extend(on("slicers and timelines of those PivotTables", &|s| s.slicers.iter().any(|x| x.kept.is_some())));
        out.extend(on("links on numbers, formulas or blank cells", &|s| !ods::odf_links_fit(s)));
        out.extend(on("parts of some charts (trendlines, error bars, combined or special types)", &|s| s.charts.iter().any(ods_charts::more_than_kept)));
    }
    out
}

/// Save; returns warnings (e.g. features not representable in the target format).
pub fn save(wb: &Workbook, path: &Path) -> Result<Vec<String>, String> {
    let cells: usize = wb.sheets.iter().map(|s| s.cells.len()).sum();
    crate::progress::phase(0.0, 1.0, 0.2 + cells as f32 / 400_000.0);
    let e = ext(path);
    if let Some(p) = &wb.password {
        if let Some(why) = password_trouble(p, &e) {
            return Err(why);
        }
    }
    // written beside the file and then put in its place, so that a save cut short (a full disk, a
    // power cut) leaves the file that was there. A link to a file stays a link.
    let path = &std::fs::canonicalize(path).unwrap_or_else(|_| path.to_path_buf());
    let was = std::fs::metadata(path).ok();
    if was.is_some() {
        if let Err(e) = std::fs::OpenOptions::new().write(true).open(path) {
            return Err(if e.kind() == std::io::ErrorKind::PermissionDenied { "The file is read-only. Save it under another name.".into() } else { e.to_string() });
        }
    }
    let id: String = crate::crypt::random::<4>().iter().map(|b| format!("{:02x}", b)).collect();
    let beside = path.with_file_name(format!(".tabula-{}.{}", id, e));
    let finish = |warnings: Vec<String>| -> Result<Vec<String>, String> {
        let io = |e: std::io::Error| e.to_string();
        if let Some(m) = &was {
            let _ = std::fs::set_permissions(&beside, m.permissions());
        }
        std::fs::File::open(&beside).and_then(|f| f.sync_all()).map_err(io)?;
        std::fs::rename(&beside, path).map_err(io)?;
        Ok(warnings)
    };
    if std::fs::OpenOptions::new().write(true).create_new(true).open(&beside).is_err() {
        // a folder that files can't be added to: the file itself may still be written
        return write_to(wb, path, &e);
    }
    let r = write_to(wb, &beside, &e).and_then(finish);
    if r.is_err() {
        let _ = std::fs::remove_file(&beside);
    }
    r
}

/// Why a password can't be used for a file of this type, if it can't.
pub fn password_trouble(password: &str, ext: &str) -> Option<String> {
    let n = password.encode_utf16().count();
    match ext {
        "xls" if n > crate::crypt::XLS_LONGEST => Some(format!("Passwords of Excel 97-2003 (.xls) files can have up to {} characters. Choose a shorter one, or save as .xlsx.", crate::crypt::XLS_LONGEST)),
        "xlsx" | "xlsm" | "ods" if n > 255 => Some("Passwords can have up to 255 characters.".into()),
        _ => None,
    }
}

/// Writes the file, protected if the workbook has a password (a text file can't be).
fn write_to(wb: &Workbook, path: &Path, e: &str) -> Result<Vec<String>, String> {
    let Some(password) = wb.password.as_ref().filter(|_| matches!(e, "xlsx" | "xlsm" | "ods")) else { return write_plain(wb, path) };
    let (plain, warnings) = crate::crypt::Private::with(&format!("book.{}", e), |p| {
        let w = write_plain(wb, p)?;
        Ok((std::fs::read(p).map_err(|e| e.to_string())?, w))
    })?;
    let locked = if e == "ods" { crate::crypt::lock_ods(plain, password)? } else { crate::crypt::lock_xlsx(&plain, password)? };
    std::fs::write(path, locked).map_err(|e| e.to_string())?;
    Ok(warnings)
}

fn write_plain(wb: &Workbook, path: &Path) -> Result<Vec<String>, String> {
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
    let f = ["of:", "msoxl:", "oooc:"].iter().find_map(|p| f.strip_prefix(p)).unwrap_or(f);
    let f = f.strip_prefix('=').unwrap_or(f);
    let mut out = String::with_capacity(f.len());
    let ch: Vec<char> = f.chars().collect();
    let mut i = 0;
    let mut braces = 0;
    while i < ch.len() {
        let c = ch[i];
        match c {
            '"' | '\'' => {
                // a text, or a name in quotes: as it is
                out.push(c);
                i += 1;
                while i < ch.len() {
                    out.push(ch[i]);
                    if ch[i] == c {
                        if ch.get(i + 1) != Some(&c) {
                            break;
                        }
                        out.push(c);
                        i += 1;
                    }
                    i += 1;
                }
                // 'My sheet'.Rate: a sheet's own name
                if c == '\'' && ch.get(i + 1) == Some(&'.') {
                    out.push('!');
                    i += 1;
                }
            }
            '[' => {
                let mut inner = String::new();
                let mut q = false;
                i += 1;
                while i < ch.len() && (q || ch[i] != ']') {
                    q ^= ch[i] == '\'';
                    inner.push(ch[i]);
                    i += 1;
                }
                out.push_str(&odf_ref(&inner));
            }
            '{' => {
                braces += 1;
                out.push(c);
            }
            '}' => {
                braces -= 1;
                out.push(c);
            }
            // between columns of a constant array, and between its rows
            ';' => out.push(','),
            '|' if braces > 0 => out.push(';'),
            // union and intersection
            '~' => out.push(','),
            '!' => out.push(' '),
            // functions with a maker's name in front
            'A'..='Z' if !ch.get(i.wrapping_sub(1)).is_some_and(|p| i > 0 && (p.is_alphanumeric() || *p == '.' || *p == '_')) => {
                let pre = ["COM.MICROSOFT.", "ORG.LIBREOFFICE.", "ORG.OPENOFFICE.", "LEGACY."].iter().find(|p| p.len() <= ch.len() - i && p.chars().zip(&ch[i..]).all(|(a, b)| a == *b));
                match pre {
                    Some(p) => {
                        i += p.len();
                        continue;
                    }
                    None => out.push(c),
                }
            }
            _ => out.push(c),
        }
        i += 1;
    }
    out
}

/// A reference without its brackets: ".A1:.B2", "$Sheet2.A1", "'It''s'.A1:.B3",
/// "'file:///home/me/Budget.ods'#$Sheet1.A1".
fn odf_ref(inner: &str) -> String {
    let mut parts = vec![String::new()];
    let mut q = false;
    for c in inner.trim().chars() {
        q ^= c == '\'';
        if c == ':' && !q { parts.push(String::new()) } else { parts.last_mut().unwrap().push(c) }
    }
    let mut sheet: Option<String> = None;
    let mut cells = vec![];
    for p in &parts {
        let p = p.trim();
        // the dot before the cell is the last one outside quotes
        let mut dot = None;
        let mut q = false;
        for (k, c) in p.char_indices() {
            q ^= c == '\'';
            if c == '.' && !q {
                dot = Some(k);
            }
        }
        let (sh, cell) = match dot {
            Some(k) => (&p[..k], &p[k + 1..]),
            None => ("", p),
        };
        if !sh.is_empty() && sheet.is_none() {
            sheet = Some(sh.to_string());
        }
        cells.push(cell.to_string());
    }
    let cells = cells.join(":");
    let Some(s) = sheet else { return cells };
    let bare = |s: &str| {
        let s = s.trim_start_matches('$');
        s.strip_prefix('\'').and_then(|x| x.strip_suffix('\'')).map(|x| x.replace("''", "'")).unwrap_or_else(|| s.to_string())
    };
    if let Some((file, sh)) = s.split_once("'#") {
        let file = percent_decode(file.trim_start_matches('\'').trim_start_matches("file://"));
        let (dir, name) = file.rsplit_once('/').map(|(d, n)| (format!("{}/", d), n.to_string())).unwrap_or((String::new(), file.clone()));
        return format!("'{}[{}]{}'!{}", dir.replace('\'', "''"), name.replace('\'', "''"), bare(sh).replace('\'', "''"), cells);
    }
    format!("{}!{}", crate::formula::parser::quote_sheet(&bare(&s)), cells)
}

pub fn percent_decode(s: &str) -> String {
    let b = s.as_bytes();
    let mut out = vec![];
    let mut i = 0;
    while i < b.len() {
        match s.get(i + 1..i + 3).filter(|_| b[i] == b'%').and_then(|h| u8::from_str_radix(h, 16).ok()) {
            Some(v) => {
                out.push(v);
                i += 3;
            }
            None => {
                out.push(b[i]);
                i += 1;
            }
        }
    }
    String::from_utf8_lossy(&out).into_owned()
}

/// Convert Excel formula to ODF OpenFormula syntax.
pub fn excel_to_odf_formula(f: &str) -> String {
    use crate::formula::parser::{TokKind, tokenize};
    let Ok(toks) = tokenize(f) else { return format!("of:={}", f) };
    let mut out = String::from("of:=");
    let mut braces = 0;
    let mut at = 0;
    for (n, t) in toks.iter().enumerate() {
        let is_ref = |t: Option<&crate::formula::parser::Token>| t.is_some_and(|t| matches!(t.kind, TokKind::Ref(_)));
        let gap = f.get(at..t.start).unwrap_or("");
        let src = &f[t.start..t.end];
        at = t.end;
        out.push_str(gap);
        match &t.kind {
            TokKind::Ref(r) => {
                let mut r2 = r.clone();
                r2.sheet = None;
                let body = r2.to_text();
                let sheet = r.sheet.as_ref().map(|s| {
                    if let Some((dir, rest)) = s.split_once('[') {
                        // another workbook
                        let (file, sh) = rest.split_once(']').unwrap_or((rest, ""));
                        let path: String = format!("{}{}", dir, file).chars().map(|c| if matches!(c, ' ' | '%' | '#' | '\'') { format!("%{:02X}", c as u32) } else { c.to_string() }).collect();
                        return format!("'file://{}'#$'{}'", path, sh.replace('\'', "''"));
                    }
                    let plain = !s.is_empty() && s.chars().all(|c| c.is_alphanumeric() || c == '_') && !s.starts_with(|c: char| c.is_ascii_digit());
                    if plain { format!("${}", s) } else { format!("$'{}'", s.replace('\'', "''")) }
                });
                let mapped: Vec<String> = body.split(':').map(|p| format!("{}.{}", sheet.as_deref().unwrap_or(""), p)).collect();
                out.push('[');
                out.push_str(&mapped.join(":"));
                out.push(']');
            }
            TokKind::Comma => out.push(';'),
            TokKind::Space if n > 0 && is_ref(toks.get(n - 1)) && is_ref(toks.get(n + 1)) => out.push('!'),
            TokKind::Name(n) if n.contains('!') => {
                let (sheet, name) = crate::names::split(n);
                out.push_str(&format!("'{}'.{}", sheet.unwrap_or_default().replace('\'', "''"), name));
            }
            TokKind::Func(name) => {
                if ODF_MS_FUNCS.contains(&name.as_str()) {
                    out.push_str("COM.MICROSOFT.");
                }
                // (a LAMBDA's own name keeps its small letters)
                let known = crate::formula::functions::FUNCTION_NAMES.contains(&name.as_str());
                let bare = src.trim_end_matches('(');
                out.push_str(if !known && bare.eq_ignore_ascii_case(name) { bare } else { name });
                out.push('(');
            }
            _ => match src {
                "{" => {
                    braces += 1;
                    out.push('{');
                }
                "}" => {
                    braces -= 1;
                    out.push('}');
                }
                ";" if braces > 0 => out.push('|'),
                _ => out.push_str(src),
            },
        }
    }
    out
}

const ODF_MS_FUNCS: &[&str] = &[
    "CONCAT", "TEXTJOIN", "IFS", "SWITCH", "MAXIFS", "MINIFS", "XLOOKUP", "XMATCH", "FILTER", "SORT", "UNIQUE", "SEQUENCE", "TEXTBEFORE", "TEXTAFTER", "TEXTSPLIT",
    "ARRAYTOTEXT", "GROUPBY", "HSTACK", "LAMBDA", "LET", "PERCENTOF", "VSTACK",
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
        assert_eq!(excel_to_odf_formula("SUM(A1:B2,Sheet2!C3)"), "of:=SUM([.A1:.B2];[$Sheet2.C3])");
    }

    /// There and back again, with everything the two spell differently.
    #[test]
    fn odf_both_ways() {
        for f in ["SUM({1,2;3,4})", "'It''s'!A1+'My Sheet'!$B$2:$C$9", "IF(A1=\"a;b|c~\",1,2)", "XLOOKUP(A1,B:B,C:C)", "SUM(A1:B3,C5)", "'2024.5'!A1", "-A1^2+5%", "SUM(A1:C3 B2:D4)", "'/home/me/My Books/[B.ods]Sheet1'!A1:B2", "SUM(1:3)", "SUM('My data'!Local)*Rate", "TEXT(A1,\"dd/mm/yyyy\")&\" [x]\""] {
            assert_eq!(odf_to_excel_formula(&excel_to_odf_formula(f)), f, "{}", excel_to_odf_formula(f));
        }
        assert_eq!(odf_to_excel_formula("of:=['file:///home/me/My%20Books/B.ods'#$Sheet1.A1:.B2]"), "'/home/me/My Books/[B.ods]Sheet1'!A1:B2");
        assert_eq!(odf_to_excel_formula("of:=LEGACY.NORMSDIST([.A1])"), "NORMSDIST(A1)");
    }
}
