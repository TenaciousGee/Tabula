//! Links to other workbooks ("external references") in formulas, such as
//! `[Budget.xlsx]Sheet1!A1` or `'/home/me/Accounts/[Budget 2024.xlsx]Summary'!$B$2:$B$9`:
//! finding them, updating their values from the source file, changing the source, and breaking them.

use std::collections::BTreeMap;
use std::path::{Path, PathBuf};
use std::sync::LazyLock;

use regex::Regex;

use crate::address::{Range, parse_range};
use crate::value::Value;
use crate::workbook::Workbook;

/// One external reference inside a formula.
#[derive(Clone, Debug, PartialEq)]
pub struct ExtRef {
    /// Folder as written in the formula (may be empty).
    pub dir: String,
    /// Workbook file name, e.g. `Budget.xlsx`.
    pub file: String,
    pub sheet: String,
    /// Reference text after the `!`, e.g. `$B$2:$B$9`.
    pub cells: String,
    /// Byte span of the whole reference in the formula.
    pub span: (usize, usize),
}

impl ExtRef {
    /// The source as Excel shows it in Edit Links: folder plus file.
    pub fn source(&self) -> String {
        source_key(&self.dir, &self.file)
    }
}

pub fn source_key(dir: &str, file: &str) -> String {
    if dir.is_empty() {
        file.to_string()
    } else {
        let sep = if dir.ends_with('/') || dir.ends_with('\\') { "" } else { "/" };
        format!("{}{}{}", dir, sep, file)
    }
}

static RE_EXT: LazyLock<Regex> = LazyLock::new(|| {
    Regex::new(
        r"(?:'((?:[^'\[]|'')*)\[([^\]]+)\]((?:[^']|'')*)'|\[([^\]]+)\]([A-Za-z0-9_.\p{L}]+))!(\$?[A-Za-z]{1,3}\$?\d+(?::\$?[A-Za-z]{1,3}\$?\d+)?|\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}|\$?\d+:\$?\d+)",
    )
    .unwrap()
});

/// The formula with the insides of string literals blanked out (same length), so text such as
/// "[draft]" inside quotes isn't mistaken for a link.
fn mask_strings(f: &str) -> String {
    let mut out = String::with_capacity(f.len());
    let mut in_str = false;
    for ch in f.chars() {
        if ch == '"' {
            in_str = !in_str;
            out.push(ch);
        } else if in_str {
            for _ in 0..ch.len_utf8() {
                out.push(' ');
            }
        } else {
            out.push(ch);
        }
    }
    out
}

/// Quick test for a formula that refers to another workbook.
pub fn has_external(formula: &str) -> bool {
    formula.contains('[') && !find_refs(formula).is_empty()
}

pub fn find_refs(formula: &str) -> Vec<ExtRef> {
    let masked = mask_strings(formula);
    RE_EXT
        .captures_iter(&masked)
        .map(|c| {
            let m = c.get(0).unwrap();
            let (dir, file, sheet) = match c.get(2) {
                Some(f) => (c[1].replace("''", "'"), f.as_str().to_string(), c[3].replace("''", "'")),
                None => (String::new(), c[4].to_string(), c[5].to_string()),
            };
            ExtRef { dir, file, sheet, cells: c[6].to_string(), span: (m.start(), m.end()) }
        })
        .collect()
}

/// A source workbook and the cells that link to it.
#[derive(Clone, Debug, PartialEq)]
pub struct LinkSource {
    pub source: String,
    pub dir: String,
    pub file: String,
    /// (sheet index, row, column) of every cell whose formula uses this source.
    pub cells: Vec<(usize, u32, u32)>,
}

/// Every external source in the workbook, in name order.
pub fn list(wb: &Workbook) -> Vec<LinkSource> {
    let mut map: BTreeMap<String, LinkSource> = BTreeMap::new();
    for (si, sh) in wb.sheets.iter().enumerate() {
        for ((r, c), cell) in sh.cells.iter() {
            let Some(f) = &cell.formula else { continue };
            if !f.contains('[') {
                continue;
            }
            let mut seen = vec![];
            for e in find_refs(f) {
                let key = e.source();
                if seen.contains(&key) {
                    continue;
                }
                seen.push(key.clone());
                map.entry(key.to_lowercase()).or_insert_with(|| LinkSource { source: key.clone(), dir: e.dir.clone(), file: e.file.clone(), cells: vec![] }).cells.push((si, *r, *c));
            }
        }
    }
    map.into_values().collect()
}

/// Where a source file should be, relative to the workbook's own folder when the link has no folder.
pub fn resolve_path(wb: &Workbook, src: &LinkSource) -> PathBuf {
    let p = PathBuf::from(source_key(&src.dir, &src.file).replace('\\', "/"));
    if p.is_absolute() {
        return p;
    }
    match wb.path.as_ref().and_then(|w| w.parent()) {
        Some(base) => base.join(p),
        None => p,
    }
}

/// "OK" when the source file exists, otherwise "Source not found".
pub fn status(wb: &Workbook, src: &LinkSource) -> &'static str {
    if resolve_path(wb, src).exists() { "OK" } else { "Source not found" }
}

fn literal(v: &Value) -> String {
    match v {
        Value::Empty => "0".into(),
        Value::Number(n) => crate::value::number_to_string(*n),
        Value::Bool(b) => (if *b { "TRUE" } else { "FALSE" }).into(),
        Value::Text(t) => format!("\"{}\"", t.replace('"', "\"\"")),
        Value::Error(e) => e.as_str().to_string(),
    }
}

/// The formula with each reference to `src` replaced by the values it points at (single values,
/// or array constants for ranges).
fn substitute(formula: &str, src: &LinkSource, book: &Workbook) -> String {
    let mut out = formula.to_string();
    let mut refs = find_refs(formula);
    refs.sort_by_key(|r| std::cmp::Reverse(r.span.0));
    for e in refs {
        if !e.source().eq_ignore_ascii_case(&src.source) {
            continue;
        }
        let Some(si) = book.sheet_index(&e.sheet) else {
            out.replace_range(e.span.0..e.span.1, "#REF!");
            continue;
        };
        let cells = e.cells.replace('$', "");
        let Some(r) = parse_range(&cells) else {
            out.replace_range(e.span.0..e.span.1, "#REF!");
            continue;
        };
        let sh = &book.sheets[si];
        let text = if r.rows() == 1 && r.cols() == 1 {
            literal(&sh.value(r.r1, r.c1))
        } else {
            // whole columns/rows are limited to the used area
            let r = Range::new(r.r1, r.c1, r.r2.min(r.r1 + 100_000), r.c2.min(r.c1 + 1000));
            let rows: Vec<String> = (r.r1..=r.r2).map(|rr| (r.c1..=r.c2).map(|cc| literal(&sh.value(rr, cc))).collect::<Vec<_>>().join(",")).collect();
            format!("{{{}}}", rows.join(";"))
        };
        out.replace_range(e.span.0..e.span.1, &text);
    }
    out
}

/// Read the source workbook and refresh the values of every cell linking to it.
/// Returns the number of cells updated.
pub fn update_values(wb: &mut Workbook, src: &LinkSource) -> Result<usize, String> {
    let path = resolve_path(wb, src);
    if !path.exists() {
        return Err(format!("Tabula can't find {}. Use Change Source to point the link at the file.", path.display()));
    }
    let book = crate::io::open(&path).map_err(|e| format!("Couldn't open {}: {}", path.display(), e))?;
    let mut n = 0;
    for (si, r, c) in &src.cells {
        let Some(f) = wb.sheets[*si].get(*r, *c).and_then(|x| x.formula.clone()) else { continue };
        let sub = substitute(&f, src, &book);
        // other links in the same formula keep their stored values
        let v = if has_external(&sub) { continue } else { crate::formula::eval::eval_formula_at(wb, *si, *r, *c, &sub) };
        if let Some(cell) = wb.sheets[*si].cells.get_mut(&(*r, *c)) {
            cell.value = v;
            n += 1;
        }
    }
    Ok(n)
}

/// Point every reference to `src` at another workbook file.
pub fn change_source(wb: &mut Workbook, src: &LinkSource, new_path: &Path) {
    let (dir, file) = match (new_path.parent(), new_path.file_name()) {
        (Some(p), Some(f)) => (p.to_string_lossy().to_string(), f.to_string_lossy().to_string()),
        _ => (String::new(), new_path.to_string_lossy().to_string()),
    };
    for (si, r, c) in &src.cells {
        let Some(f) = wb.sheets[*si].get(*r, *c).and_then(|x| x.formula.clone()) else { continue };
        let mut out = f.clone();
        let mut refs = find_refs(&f);
        refs.sort_by_key(|r| std::cmp::Reverse(r.span.0));
        for e in refs {
            if !e.source().eq_ignore_ascii_case(&src.source) {
                continue;
            }
            let text = format!("'{}[{}]{}'!{}", source_key(&dir, "").replace('\'', "''"), file.replace('\'', "''"), e.sheet.replace('\'', "''"), e.cells);
            out.replace_range(e.span.0..e.span.1, &text);
        }
        let cell = wb.sheets[*si].cell_mut(*r, *c);
        cell.formula = Some(out.clone());
        cell.ast = crate::formula::parse(out.strip_prefix('=').unwrap_or(&out)).ok().map(std::sync::Arc::new);
    }
}

/// Break the links to `src`: formulas that use it become their current values (as in Excel).
pub fn break_link(wb: &mut Workbook, src: &LinkSource) -> usize {
    let mut n = 0;
    for (si, r, c) in &src.cells {
        if let Some(cell) = wb.sheets[*si].cells.get_mut(&(*r, *c)) {
            if cell.formula.is_some() {
                cell.formula = None;
                cell.ast = None;
                n += 1;
            }
        }
    }
    n
}

/// XLSX stores links as `[1]Sheet1!A1` with the file named elsewhere; rewrite them to the
/// readable form using the workbook's list of linked files (index 1 = first).
pub fn expand_indexed(formula: &str, books: &[String]) -> String {
    static RE_IDX: LazyLock<Regex> = LazyLock::new(|| Regex::new(r"(?:'\[(\d+)\]((?:[^']|'')*)'|\[(\d+)\]([A-Za-z0-9_.\p{L}]+))!").unwrap());
    if !formula.contains('[') {
        return formula.to_string();
    }
    let masked = mask_strings(formula);
    let mut out = formula.to_string();
    let caps: Vec<_> = RE_IDX.captures_iter(&masked).map(|c| (c.get(0).unwrap().range(), c.get(1).or(c.get(3)).unwrap().as_str().to_string(), c.get(2).or(c.get(4)).unwrap().as_str().replace("''", "'"))).collect();
    for (span, idx, sheet) in caps.into_iter().rev() {
        let Some(book) = idx.parse::<usize>().ok().and_then(|i| books.get(i.wrapping_sub(1))) else { continue };
        let p = Path::new(book);
        let file = p.file_name().map(|f| f.to_string_lossy().to_string()).unwrap_or(book.clone());
        let dir = p.parent().map(|d| d.to_string_lossy().to_string()).unwrap_or_default();
        let text = format!("'{}[{}]{}'!", source_key(&dir, "").replace('\'', "''"), file.replace('\'', "''"), sheet.replace('\'', "''"));
        out.replace_range(span, &text);
    }
    out
}

/// The reverse of `expand_indexed` for saving XLSX: returns the formula with each link as
/// `[n]Sheet!A1` and adds new books to `books` (as paths).
pub fn index_refs(formula: &str, books: &mut Vec<(String, Vec<String>)>) -> String {
    let mut out = formula.to_string();
    let refs = find_refs(formula);
    for e in &refs {
        let key = e.source();
        let i = match books.iter().position(|b| b.0.eq_ignore_ascii_case(&key)) {
            Some(i) => i,
            None => {
                books.push((key.clone(), vec![]));
                books.len() - 1
            }
        };
        if !books[i].1.iter().any(|s| s.eq_ignore_ascii_case(&e.sheet)) {
            books[i].1.push(e.sheet.clone());
        }
    }
    for e in refs.into_iter().rev() {
        let key = e.source();
        let i = match books.iter().position(|b| b.0.eq_ignore_ascii_case(&key)) {
            Some(i) => i,
            None => {
                books.push((key.clone(), vec![]));
                books.len() - 1
            }
        };
        if !books[i].1.iter().any(|s| s.eq_ignore_ascii_case(&e.sheet)) {
            books[i].1.push(e.sheet.clone());
        }
        let plain = e.sheet.chars().all(|c| c.is_alphanumeric() || c == '_' || c == '.');
        let text = if plain { format!("[{}]{}!{}", i + 1, e.sheet, e.cells) } else { format!("'[{}]{}'!{}", i + 1, e.sheet.replace('\'', "''"), e.cells) };
        out.replace_range(e.span.0..e.span.1, &text);
    }
    out
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn finds_all_forms() {
        let f = "=SUM([Budget.xlsx]Sheet1!A1:A3)+'/home/me/[Old Year.xlsx]My ''Sheet'''!$B$2&\"[not.xlsx]X!A1\"";
        let r = find_refs(f);
        assert_eq!(r.len(), 2);
        assert_eq!((r[0].file.as_str(), r[0].sheet.as_str(), r[0].cells.as_str()), ("Budget.xlsx", "Sheet1", "A1:A3"));
        assert_eq!((r[1].dir.as_str(), r[1].file.as_str(), r[1].sheet.as_str()), ("/home/me/", "Old Year.xlsx", "My 'Sheet'"));
        assert_eq!(r[1].source(), "/home/me/Old Year.xlsx");
        assert!(!has_external("=\"[a]b!A1\""));
    }

    #[test]
    fn indexed_round_trip() {
        let books = vec!["/data/Budget.xlsx".to_string()];
        let f = expand_indexed("=[1]Sheet1!A1*2+'[1]Two Words'!B2", &books);
        assert_eq!(f, "='/data/[Budget.xlsx]Sheet1'!A1*2+'/data/[Budget.xlsx]Two Words'!B2");
        let mut b = vec![];
        let back = index_refs(&f, &mut b);
        assert_eq!(back, "=[1]Sheet1!A1*2+'[1]Two Words'!B2");
        assert_eq!(b[0].0, "/data/Budget.xlsx");
        assert_eq!(b[0].1, vec!["Sheet1", "Two Words"]);
    }
}
