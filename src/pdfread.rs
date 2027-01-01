//! Tables out of PDF files. A PDF only says where each letter goes, so rows and columns are
//! worked out from the gaps between them.

use pdf_extract::{Document, MediaBox, OutputDev, OutputError, Transform};
use std::path::Path;

#[derive(Clone, Debug)]
struct Glyph {
    x: f64,
    /// Down the page.
    y: f64,
    w: f64,
    size: f64,
    text: String,
}

/// A run of text on one line with no wide gap in it.
#[derive(Clone, Debug, PartialEq)]
struct Bit {
    x1: f64,
    x2: f64,
    text: String,
    /// Its words, each with where it starts and ends.
    words: Vec<(f64, f64, String)>,
}

struct Line {
    y: f64,
    size: f64,
    bits: Vec<Bit>,
}

pub struct Found {
    /// The page it's on, from 1.
    pub page: u32,
    /// None for all of the page's text.
    pub table: Option<usize>,
    pub rows: Vec<Vec<String>>,
}

#[derive(Default)]
struct Sheet {
    glyphs: Vec<Glyph>,
}

impl OutputDev for Sheet {
    fn begin_page(&mut self, _: u32, _: &MediaBox, _: Option<(f64, f64, f64, f64)>) -> Result<(), OutputError> {
        Ok(())
    }
    fn end_page(&mut self) -> Result<(), OutputError> {
        Ok(())
    }
    fn output_character(&mut self, t: &Transform, width: f64, _: f64, size: f64, c: &str) -> Result<(), OutputError> {
        // along the line of writing (a page on its side has its text going up or down)
        let (dx, dy) = (t.m11, t.m12);
        let scale = dx.hypot(dy);
        let (x, y) = if dx.abs() >= dy.abs() { if dx >= 0.0 { (t.m31, -t.m32) } else { (-t.m31, t.m32) } } else if dy > 0.0 { (t.m32, t.m31) } else { (-t.m32, -t.m31) };
        if scale > 0.0 && x.is_finite() && y.is_finite() {
            self.glyphs.push(Glyph { x, y, w: width.max(0.0) * size * scale, size: (size * t.m21.hypot(t.m22)).abs().max(1.0), text: c.replace('\u{0}', "") });
        }
        Ok(())
    }
    fn begin_word(&mut self) -> Result<(), OutputError> {
        Ok(())
    }
    fn end_word(&mut self) -> Result<(), OutputError> {
        Ok(())
    }
    fn end_line(&mut self) -> Result<(), OutputError> {
        Ok(())
    }
}

/// How wide a gap has to be to start another cell, against the size of the letters.
const GAP: f64 = 0.9;

fn lines(mut g: Vec<Glyph>) -> Vec<Line> {
    g.retain(|g| !g.text.is_empty());
    g.sort_by(|a, b| a.y.total_cmp(&b.y).then(a.x.total_cmp(&b.x)));
    let mut out: Vec<(f64, Vec<Glyph>)> = vec![];
    for g in g {
        match out.last_mut() {
            Some((y, v)) if (g.y - *y).abs() < 0.45 * g.size.min(v[0].size).max(2.0) => v.push(g),
            _ => out.push((g.y, vec![g])),
        }
    }
    out.into_iter()
        .filter_map(|(y, mut v)| {
            v.sort_by(|a, b| a.x.total_cmp(&b.x));
            let size = v.iter().map(|g| g.size).fold(0.0, f64::max);
            let mut bits: Vec<Bit> = vec![];
            let mut last: Option<&Glyph> = None;
            for g in &v {
                let blank = g.text.trim().is_empty();
                // the same letter drawn twice, to look bold
                if last.is_some_and(|l| l.text == g.text && (g.x - l.x).abs() < 0.1 * g.size) {
                    continue;
                }
                if blank {
                    continue;
                }
                match bits.last_mut() {
                    Some(b) if g.x - b.x2 < GAP * g.size => {
                        if g.x - b.x2 > 0.15 * g.size {
                            b.text.push(' ');
                            b.words.push((g.x, g.x, String::new()));
                        }
                        b.text.push_str(&g.text);
                        if let Some(w) = b.words.last_mut() {
                            w.1 = w.1.max(g.x + g.w);
                            w.2.push_str(&g.text);
                        }
                        b.x2 = b.x2.max(g.x + g.w);
                    }
                    _ => bits.push(Bit { x1: g.x, x2: g.x + g.w, text: g.text.clone(), words: vec![(g.x, g.x + g.w, g.text.clone())] }),
                }
                last = Some(g);
            }
            (!bits.is_empty()).then_some(Line { y, size, bits })
        })
        .collect()
}

/// Where the columns of some lines are: the stretches across the page that hardly any line has a
/// gap in.
fn columns(ls: &[&Line]) -> Vec<(f64, f64)> {
    let mut ends: Vec<f64> = ls.iter().flat_map(|l| l.bits.iter().flat_map(|b| [b.x1, b.x2])).collect();
    ends.sort_by(f64::total_cmp);
    ends.dedup_by(|a, b| (*a - *b).abs() < 0.01);
    // a heading over two columns shouldn't join them
    let few = ls.len() / 8;
    let mut out: Vec<(f64, f64)> = vec![];
    let mut open = false;
    for w in ends.windows(2) {
        let mid = (w[0] + w[1]) / 2.0;
        let n = ls.iter().filter(|l| l.bits.iter().any(|b| b.x1 <= mid && b.x2 >= mid)).count();
        if n > few {
            match out.last_mut() {
                Some(c) if open => c.1 = w[1],
                _ => out.push((w[0], w[1])),
            }
        }
        open = n > few;
    }
    // (where a long entry and a heading only just overlap isn't one)
    out.retain(|c| ls.iter().any(|l| l.bits.iter().any(|b| b.x2.min(c.1) - b.x1.max(c.0) >= (b.x2 - b.x1) / 2.0)));
    out
}

fn into_rows(ls: &[&Line], cols: &[(f64, f64)]) -> Vec<Vec<String>> {
    ls.iter()
        .map(|l| {
            let mut row = vec![String::new(); cols.len()];
            // the column something shares most of its width with, or the nearest
            let shared = |x1: f64, x2: f64, c: &(f64, f64)| x2.min(c.1) - x1.max(c.0);
            let col = |x1: f64, x2: f64| (0..cols.len()).max_by(|i, j| shared(x1, x2, &cols[*i]).total_cmp(&shared(x1, x2, &cols[*j])).then(j.cmp(i))).unwrap_or(0);
            let mut put = |i: usize, t: &str| {
                if !row[i].is_empty() {
                    row[i].push(' ');
                }
                row[i].push_str(t);
            };
            let mut home: Vec<usize> = l.bits.iter().map(|b| col(b.x1, b.x2)).collect();
            // a second one in a column, that starts after the column has ended, is the next one's
            // (a heading to the left of its figures)
            for k in 1..home.len() {
                let c = home[k];
                if c == home[k - 1] && l.bits[k].x1 >= cols[c].1 && c + 1 < cols.len() && !home.contains(&(c + 1)) {
                    home[k] = c + 1;
                }
            }
            for (k, b) in l.bits.iter().enumerate() {
                // entries of two columns so close that they looked like one: the words are nearest
                // to different columns, which have nothing else on this line (not a title over
                // several columns, which is on a line with few others)
                let mut near: Vec<usize> = vec![];
                for w in &b.words {
                    let c = col(w.0, w.1);
                    // one that starts after its column has ended is the next one's
                    let past = near.last() == Some(&c) && w.0 >= cols[c].1 && c + 1 < cols.len() && !home.contains(&(c + 1));
                    near.push(if past { c + 1 } else { c.max(near.last().copied().unwrap_or(0)) });
                }
                let apart = near.iter().any(|c| *c != near[0]) && near.iter().all(|c| home.iter().enumerate().all(|(j, h)| j == k || h != c));
                if apart && l.bits.len() * 3 >= cols.len() * 2 {
                    for (w, c) in b.words.iter().zip(near) {
                        put(c, &w.2);
                    }
                } else {
                    put(home[k], &b.text);
                }
            }
            row
        })
        .collect()
}

/// The runs of lines that make a table: two or more, one under another, with at least two cells
/// each (a line with one cell may come between, as the end of a long entry).
fn tables(ls: &[Line]) -> Vec<Vec<&Line>> {
    let mut out: Vec<Vec<&Line>> = vec![];
    let mut now: Vec<&Line> = vec![];
    fn close<'l>(now: &mut Vec<&'l Line>, out: &mut Vec<Vec<&'l Line>>) {
        let many = |v: &[&Line]| v.iter().filter(|l| l.bits.len() > 1).count();
        while now.last().is_some_and(|l: &&Line| l.bits.len() < 2) {
            now.pop();
        }
        let v = std::mem::take(now);
        if many(&v) > 1 && many(&v) * 2 > v.len() {
            out.push(v);
        }
    }
    for l in ls {
        let far = now.last().is_some_and(|p| l.y - p.y > 3.2 * l.size.max(p.size));
        let singles = now.iter().rev().take_while(|l| l.bits.len() < 2).count();
        if far || singles > 1 && l.bits.len() < 2 {
            close(&mut now, &mut out);
        }
        if l.bits.len() > 1 || !now.is_empty() {
            now.push(l);
        }
    }
    close(&mut now, &mut out);
    out
}

fn page_tables(page: u32, g: Vec<Glyph>) -> Vec<Found> {
    let ls = lines(g);
    let mut out = vec![];
    for (i, t) in tables(&ls).into_iter().enumerate() {
        let wide: Vec<&Line> = t.iter().copied().filter(|l| l.bits.len() > 1).collect();
        let cols = columns(&wide);
        if cols.len() < 2 {
            continue;
        }
        let mut rows: Vec<Vec<String>> = vec![];
        for (l, row) in t.iter().zip(into_rows(&t, &cols)) {
            // the rest of a long entry, on a line of its own, belongs to the row above
            let one = row.iter().filter(|c| !c.is_empty()).count() == 1 && l.bits.len() == 1;
            match (one, rows.last_mut(), row.iter().position(|c| !c.is_empty())) {
                (true, Some(above), Some(k)) if k > 0 && !above[k].is_empty() => {
                    above[k].push(' ');
                    above[k].push_str(&row[k]);
                }
                _ => rows.push(row),
            }
        }
        // a heading that isn't over its figures made a column of its own
        let mut c = 0;
        while c + 1 < rows[0].len() {
            let used = |k: usize| rows.iter().filter(|r| !r[k].is_empty()).count();
            if used(c).min(used(c + 1)) == 1 && used(c).max(used(c + 1)) > 1 && rows.iter().all(|r| r[c].is_empty() || r[c + 1].is_empty()) {
                for r in &mut rows {
                    let t = r.remove(c + 1);
                    if r[c].is_empty() {
                        r[c] = t;
                    }
                }
            } else {
                c += 1;
            }
        }
        out.push(Found { page, table: Some(i + 1), rows });
    }
    if !ls.is_empty() {
        let rows = ls.iter().map(|l| l.bits.iter().map(|b| b.text.clone()).collect()).collect();
        out.push(Found { page, table: None, rows });
    }
    out
}

/// The tables on each page, and each page's text. `crypt::NEEDED` when it needs a password.
pub fn read(path: &Path, password: Option<&str>) -> Result<Vec<Found>, String> {
    let bad = "This file can't be read as a PDF.";
    // (the library stops with a panic at some damaged files)
    let guarded = |f: &mut dyn FnMut() -> Result<(), String>| std::panic::catch_unwind(std::panic::AssertUnwindSafe(f)).unwrap_or_else(|_| Err(bad.into()));
    let mut doc: Option<Document> = None;
    guarded(&mut || {
        let mut d = Document::load(path).map_err(|_| bad.to_string())?;
        if d.is_encrypted() && d.decrypt(password.unwrap_or("")).is_err() {
            return Err(if password.is_some() { crate::crypt::WRONG } else { crate::crypt::NEEDED }.to_string());
        }
        doc = Some(d);
        Ok(())
    })?;
    let doc = doc.ok_or(bad)?;
    let pages: Vec<u32> = doc.get_pages().keys().copied().collect();
    let mut out = vec![];
    let mut failed = 0;
    for (i, p) in pages.iter().enumerate() {
        crate::progress::set(i as f32 / pages.len() as f32);
        let mut sheet = Sheet::default();
        if guarded(&mut || pdf_extract::output_doc_page(&doc, &mut sheet, *p).map_err(|e| e.to_string())).is_err() {
            failed += 1;
        }
        out.extend(page_tables(*p, sheet.glyphs));
    }
    if out.is_empty() {
        return Err(if failed > 0 { bad.into() } else { "There's no text in this PDF. Its pages may be pictures (a scan), which Tabula can't read.".to_string() });
    }
    Ok(out)
}

#[cfg(test)]
mod tests {
    use super::*;

    fn put(g: &mut Vec<Glyph>, x: f64, y: f64, t: &str) {
        for (i, c) in t.chars().enumerate() {
            g.push(Glyph { x: x + i as f64 * 5.0, y, w: 5.0, size: 10.0, text: c.to_string() });
        }
    }

    #[test]
    fn finds_rows_and_columns() {
        let mut g = vec![];
        put(&mut g, 50.0, 10.0, "Sales report for the year");
        for (i, (a, b, c)) in [("Region", "Item name", "Total"), ("North", "Tea", "1,200.50"), ("South", "Oat milk", "7"), ("", "", "1,207.50")].iter().enumerate() {
            let y = 60.0 + i as f64 * 14.0;
            put(&mut g, 50.0, y, a);
            put(&mut g, 120.0, y, b);
            // figures end at the same place
            put(&mut g, 260.0 - c.len() as f64 * 5.0, y, c);
        }
        let f = page_tables(1, g);
        assert_eq!(f.len(), 2);
        assert_eq!(f[0].rows[..3], [["Region", "Item name", "Total"], ["North", "Tea", "1,200.50"], ["South", "Oat milk", "7"]]);
        assert_eq!(f[1].rows[0], ["Sales report for the year"]);
    }

    #[test]
    fn headings_close_together() {
        let mut g = vec![];
        put(&mut g, 50.0, 10.0, "Item");
        put(&mut g, 120.0, 10.0, "Amount");
        put(&mut g, 156.0, 10.0, "VAT");
        for i in 1..12 {
            let y = 10.0 + i as f64 * 14.0;
            put(&mut g, 50.0, y, "Tea");
            put(&mut g, 135.0, y, "396");
            put(&mut g, 180.0, y, "79.2");
        }
        // a long entry that comes near the next column stays whole
        put(&mut g, 50.0, 178.0, "Some very lo ng");
        put(&mut g, 135.0, 178.0, "12");
        put(&mut g, 180.0, 178.0, "1.2");
        // as they are in a sheet printed by LibreOffice
        let mut h = vec![];
        for (i, r) in [("Item", 150.0, "Amount", 192.0, "VAT"), ("Tea", 180.0, "66", 226.0, "13.2"), ("Milk", 175.0, "204", 226.0, "40.8")].iter().enumerate() {
            let y = 10.0 + i as f64 * 14.0;
            put(&mut h, 50.0, y, r.0);
            put(&mut h, r.1, y, r.2);
            put(&mut h, r.3, y, r.4);
        }
        assert_eq!(page_tables(1, h)[0].rows[0], ["Item", "Amount", "VAT"]);
        let mut h = vec![];
        for (i, r) in [("Rate", 100.0, "Value"), ("VAT", 140.0, "0.2"), ("Growth", 135.0, "0.05")].iter().enumerate() {
            put(&mut h, 50.0, 10.0 + i as f64 * 14.0, r.0);
            put(&mut h, r.1, 10.0 + i as f64 * 14.0, r.2);
        }
        assert_eq!(page_tables(1, h)[0].rows, [["Rate", "Value"], ["VAT", "0.2"], ["Growth", "0.05"]]);
        let f = page_tables(1, g);
        assert_eq!(f[0].rows[0], ["Item", "Amount", "VAT"]);
        assert_eq!(f[0].rows[1], ["Tea", "396", "79.2"]);
        assert_eq!(f[0].rows[12], ["Some very lo ng", "12", "1.2"]);
    }
}
