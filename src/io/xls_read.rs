//! The formatting of Excel 97-2003 (.xls) files, which is added to the values and formulas that
//! calamine reads: styles, colours, sizes, merged cells, conditional formats, notes, page setup.

use super::xls_formula::{Lookup, decode};
use super::xlsx_styles::{Palette, apply_tint, builtin, mix};
use crate::address::Range;
use crate::formula::parser::quote_sheet;
use crate::workbook::*;
use std::collections::HashMap;
use std::io::Read;
use std::path::Path;

/// A record's bytes, read safely: past the end everything is zero.
#[derive(Clone, Copy)]
pub(super) struct Rec<'a>(pub(super) &'a [u8]);

impl<'a> Rec<'a> {
    pub(super) fn u8(&self, i: usize) -> u8 {
        self.0.get(i).copied().unwrap_or(0)
    }
    pub(super) fn u16(&self, i: usize) -> u16 {
        u16::from_le_bytes([self.u8(i), self.u8(i + 1)])
    }
    pub(super) fn u32(&self, i: usize) -> u32 {
        self.u16(i) as u32 | (self.u16(i + 2) as u32) << 16
    }
    pub(super) fn f64(&self, i: usize) -> f64 {
        f64::from_bits(self.u32(i) as u64 | (self.u32(i + 4) as u64) << 32)
    }
    pub(super) fn from(&self, i: usize) -> &'a [u8] {
        self.0.get(i..).unwrap_or(&[])
    }
    /// `n` characters after a flag byte, as BIFF8 keeps text; and where the text ends.
    pub(super) fn text(&self, i: usize, n: usize) -> (String, usize) {
        let f = self.u8(i);
        let mut p = i + 1;
        if f & 8 != 0 {
            p += 2;
        }
        if f & 4 != 0 {
            p += 4;
        }
        let wide = f & 1 != 0;
        let u: Vec<u16> = (0..n).map(|k| if wide { self.u16(p + k * 2) } else { self.u8(p + k) as u16 }).collect();
        (String::from_utf16_lossy(&u), p + if wide { n * 2 } else { n })
    }
    pub(super) fn range(&self, i: usize) -> Range {
        Range { r1: self.u16(i) as u32, r2: self.u16(i + 2) as u32, c1: self.u16(i + 4) as u32, c2: self.u16(i + 6).min(255) as u32 }
    }
}

/// The records from `at` on.
pub(super) struct Records<'a>(pub(super) &'a [u8], pub(super) usize);

impl<'a> Iterator for Records<'a> {
    type Item = (u16, Rec<'a>);
    fn next(&mut self) -> Option<Self::Item> {
        let h = self.0.get(self.1..self.1 + 4)?;
        let (id, n) = (u16::from_le_bytes([h[0], h[1]]), u16::from_le_bytes([h[2], h[3]]) as usize);
        let end = (self.1 + 4 + n).min(self.0.len());
        let d = &self.0[self.1 + 4..end];
        self.1 = end;
        Some((id, Rec(d)))
    }
}

pub(super) struct Globals {
    pub(super) palette: Palette,
    styles: Vec<u32>,
    pub(super) formats: HashMap<u16, String>,
    /// each font's size, and whether it's bold
    fonts: Vec<(f32, bool)>,
    /// position and name of each sheet
    sheets: Vec<(usize, String)>,
    /// for each number in a reference: which book it's in, and its first and last sheet
    ext: Vec<(u16, u16, u16)>,
    /// for each book, whether it's this one, and the functions named in it
    books: Vec<(bool, Vec<String>)>,
    /// defined names: what they stand for, or failing that what they're called
    names: Vec<String>,
}

impl Globals {
    /// A font's size in points, and whether it's bold.
    pub(super) fn font(&self, i: u16) -> Option<(f32, bool)> {
        // (font 4 doesn't exist: the numbers after it are one too high)
        self.fonts.get(if i > 4 { i as usize - 1 } else { i as usize }).copied()
    }
}

impl Lookup for Globals {
    fn sheet(&self, i: u16) -> Option<String> {
        let (book, a, b) = *self.ext.get(i as usize)?;
        (a == b && self.books.get(book as usize)?.0).then(|| self.sheets.get(a as usize).map(|s| s.1.clone()))?
    }
    fn name(&self, i: u16) -> Option<String> {
        self.names.get((i as usize).checked_sub(1)?).cloned()
    }
    fn add_in(&self, x: u16, i: u16) -> Option<String> {
        let book = self.books.get(self.ext.get(x as usize)?.0 as usize)?;
        // (or a name that belongs to another sheet)
        if book.0 {
            return self.name(i);
        }
        book.1.get((i as usize).checked_sub(1)?).cloned()
    }
}

/// One of the 64 colours, or None for automatic.
pub(super) fn indexed(p: &Palette, i: u16) -> Option<u32> {
    p.indexed.get(i as usize).copied()
}

fn border_style(k: u32) -> BorderStyle {
    use BorderStyle::*;
    [None, Thin, Medium, Dashed, Dotted, Thick, Double, Hair, MediumDashed, DashDot, MediumDashDot, DashDotDot, MediumDashDotDot, SlantDashDot].get(k as usize).copied().unwrap_or(None)
}

fn border(p: &Palette, kind: u32, color: u32) -> Border {
    match border_style(kind & 15) {
        BorderStyle::None => Border::default(),
        style => Border { style, color: indexed(p, (color & 0x7F) as u16).unwrap_or(0) },
    }
}

/// A fill as one colour, patterns as their average shade.
fn fill(p: &Palette, pattern: u32, fore: u16, back: u16) -> Option<u32> {
    let share = match pattern {
        0 => return None,
        1 => return Some(indexed(p, fore).unwrap_or(0)),
        3 | 10 => 0.75,
        2 | 5..=9 => 0.5,
        15 | 16 => 0.4375,
        17 => 0.125,
        18 => 0.0625,
        _ => 0.25,
    };
    Some(mix(indexed(p, fore).unwrap_or(0), indexed(p, back).unwrap_or(0xFFFFFF), share))
}

fn underline(k: u8) -> Underline {
    match k {
        0 => Underline::None,
        2 => Underline::Double,
        0x21 => Underline::SingleAccounting,
        0x22 => Underline::DoubleAccounting,
        _ => Underline::Single,
    }
}

pub(super) fn number_format(formats: &HashMap<u16, String>, id: u16) -> (String, bool) {
    let known = builtin(id as u32);
    match formats.get(&id) {
        // dates and times that follow the computer's region, whatever the file says
        Some(_) if matches!(id, 14 | 22) => (known.unwrap_or_default(), false),
        Some(f) => (f.clone(), f == super::xlsx::short_date()),
        None => (known.unwrap_or_else(|| "General".into()), false),
    }
}

/// A colour as Excel 2007 and later note it beside the old palette.
fn full_colour(p: &Palette, d: Rec) -> Option<u32> {
    let base = match d.u16(0) {
        1 => indexed(p, d.u32(4) as u16)?,
        2 => {
            let v = d.u32(4);
            (v & 0xFF) << 16 | (v & 0xFF00) | (v >> 16 & 0xFF)
        }
        3 => *p.theme.get(d.u32(4) as usize)?,
        _ => return None,
    };
    let t = d.u16(2) as i16 as f64;
    Some(apply_tint(base, if t < 0.0 { t / 32768.0 } else { t / 32767.0 }))
}

fn globals(s: &[u8], wb: &mut Workbook) -> Option<Globals> {
    let (mut fonts, mut xfs, mut ext_props) = (vec![], vec![], vec![]);
    let mut g = Globals { palette: Palette::new(None, None), styles: vec![], formats: HashMap::new(), fonts: vec![], sheets: vec![], ext: vec![], books: vec![], names: vec![] };
    let mut theme: Vec<u8> = vec![];
    let mut locks = crate::protect::XlsLocks::default();
    let mut names = vec![];
    for (i, (id, d)) in Records(s, 0).enumerate() {
        match id {
            0x809 if i == 0 && d.u16(0) != 0x600 => return None,
            0x2F => return None,
            0x31 => fonts.push(d),
            0x41E => {
                g.formats.insert(d.u16(0), d.text(4, d.u16(2) as usize).0);
            }
            0xE0 => xfs.push(d),
            0x92 => {
                for k in 0..(d.u16(0) as usize).min(56) {
                    let p = 2 + k * 4;
                    g.palette.indexed[8 + k] = (d.u8(p) as u32) << 16 | (d.u8(p + 1) as u32) << 8 | d.u8(p + 2) as u32;
                }
            }
            0x85 => g.sheets.push((d.u32(0) as usize, d.text(7, d.u8(6) as usize).0)),
            0x17 => g.ext = (0..d.u16(0) as usize).map(|k| (d.u16(2 + k * 6), d.u16(4 + k * 6), d.u16(6 + k * 6))).collect(),
            0x1AE => g.books.push((d.u16(2) == 0x0401, vec![])),
            0x23 => {
                if let Some(b) = g.books.last_mut() {
                    b.1.push(d.text(7, d.u8(6) as usize).0);
                }
            }
            0x12 | 0x13 | 0x19 => {
                locks.take(id, d.0);
            }
            0x18 => names.push(d),
            0x87D => ext_props.push(d),
            0x896 if d.u32(12) == 0 => theme.extend(d.from(16)),
            // (a theme goes on in records of its own)
            0x87F if !theme.is_empty() => theme.extend(d.from(12)),
            0x0A => break,
            _ => {}
        }
    }
    wb.protection = locks.book();
    if let Some(x) = theme_xml(&theme) {
        g.palette.theme = Palette::new(Some(&x), None).theme;
    }
    g.fonts = fonts.iter().map(|f| (f.u16(0) as f32 / 20.0, f.u16(6) >= 600)).collect();
    let p = &g.palette;
    let mut styles: Vec<Style> = xfs
        .iter()
        .map(|x| {
            let mut st = Style::default();
            // font 4 doesn't exist: the numbers after it are one too high
            let f = x.u16(0) as usize;
            if let Some(f) = fonts.get(if f > 4 { f - 1 } else { f }) {
                st.font_size = (f.u16(0) / 2).clamp(10, 4090);
                st.italic = f.u16(2) & 2 != 0;
                st.strike = f.u16(2) & 8 != 0;
                st.font_color = indexed(p, f.u16(4)).filter(|c| *c != 0);
                st.bold = f.u16(6) >= 600;
                st.script = f.u16(8).min(2) as u8;
                st.underline = underline(f.u8(10));
                st.font_name = f.text(15, f.u8(14) as usize).0;
            }
            (st.num_fmt, st.fixed_date) = number_format(&g.formats, x.u16(2));
            st.locked = x.u16(4) & 1 != 0;
            st.hidden = x.u16(4) & 2 != 0;
            st.h_align = match x.u8(6) & 7 {
                1 => HAlign::Left,
                2 => HAlign::Center,
                3 => HAlign::Right,
                4 => HAlign::Fill,
                5 | 7 => HAlign::Justify,
                6 => HAlign::CenterAcross,
                _ => HAlign::General,
            };
            st.v_align = match x.u8(6) >> 4 & 7 {
                0 => VAlign::Top,
                2 => VAlign::Bottom,
                _ => VAlign::Center,
            };
            st.wrap = x.u8(6) & 8 != 0;
            st.rotation = match x.u8(7) as i16 {
                255 => 270,
                r @ 91..=180 => 90 - r,
                r => r.min(90),
            };
            st.indent = x.u8(8) & 15;
            st.shrink = x.u8(8) & 16 != 0;
            let (a, b, c) = (x.u32(10), x.u32(14), x.u16(18));
            st.left = border(p, a, a >> 16);
            st.right = border(p, a >> 4, a >> 23);
            st.top = border(p, a >> 8, b);
            st.bottom = border(p, a >> 12, b >> 7);
            st.fill = fill(p, b >> 26, c & 0x7F, c >> 7 & 0x7F);
            st
        })
        .collect();
    for d in ext_props {
        let (i, mut at) = (d.u16(14) as usize, 20);
        let Some(st) = styles.get_mut(i) else { continue };
        let solid = xfs[i].u32(14) >> 26 == 1;
        for _ in 0..d.u16(18) {
            let (kind, n) = (d.u16(at), d.u16(at + 2) as usize);
            let v = Rec(d.0.get(at + 4..(at + n).max(at + 4)).unwrap_or(&[]));
            at += n.max(4);
            let c = full_colour(p, v);
            match (kind, c) {
                (4, Some(c)) if solid => st.fill = Some(c),
                (7, Some(c)) if st.top.style != BorderStyle::None => st.top.color = c,
                (8, Some(c)) if st.bottom.style != BorderStyle::None => st.bottom.color = c,
                (9, Some(c)) if st.left.style != BorderStyle::None => st.left.color = c,
                (10, Some(c)) if st.right.style != BorderStyle::None => st.right.color = c,
                (13, Some(c)) => st.font_color = Some(c).filter(|c| *c != 0),
                (15, _) if n >= 6 => st.indent = v.u16(0).min(250) as u8,
                _ => {}
            }
        }
    }
    // cells without a format of their own use the sixteenth
    if let Some(s) = styles.get(15) {
        wb.set_default_style(s.clone());
    }
    g.styles = styles.into_iter().map(|s| wb.intern_style(s)).collect();
    // names, among them print areas and filters. Definitions can use one another, so what they're
    // all called comes first
    let list: Vec<(Rec, String, usize, Option<usize>)> = names
        .iter()
        .map(|d| {
            let (name, at) = d.text(14, d.u8(3) as usize);
            let on = (d.u16(8) as usize).checked_sub(1).and_then(|i| g.sheets.get(i)).and_then(|s| wb.sheet_index(&s.1));
            (*d, name, at, on)
        })
        .collect();
    g.names = list.iter().map(|(_, n, _, on)| on.map(|i| format!("{}!{}", quote_sheet(&wb.sheets[i].name), n)).unwrap_or_else(|| n.clone())).collect();
    for (d, name, at, on) in list {
        let (flags, cce) = (d.u16(0), d.u16(4) as usize);
        let f = Rec(d.0.get(at..at + cce).unwrap_or(&[]));
        if flags & 0x20 != 0 {
            let area = (f.u8(0) & 0x1F | 0x20 == 0x3B && cce == 11).then(|| Range { r1: f.u16(3) as u32, r2: f.u16(5) as u32, c1: (f.u16(7) & 0xFF) as u32, c2: (f.u16(9) & 0xFF) as u32 });
            match (name.chars().next(), area, on) {
                (Some('\u{6}'), Some(a), Some(i)) => wb.sheets[i].print_area = Some(a),
                (Some('\u{7}'), _, Some(i)) => {
                    if let Some(t) = decode(f.0, d.from(at + cce), (0, 0), &g) {
                        wb.sheets[i].names.push(crate::names::DefinedName::new("_xlnm.Print_Titles", t.trim_start_matches('(').trim_end_matches(')')));
                    }
                }
                (Some('\u{D}'), Some(a), Some(i)) => wb.sheets[i].autofilter = Some(AutoFilter { range: a, filters: HashMap::new() }),
                _ => {}
            }
            continue;
        }
        // (macros, and names newer versions keep for functions this format hasn't got)
        if flags & 0x08 != 0 || name.starts_with("_xlfn") || name.starts_with("_xlnm") {
            continue;
        }
        let Some(refers) = decode(f.0, d.from(at + cce), (0, 0), &g) else {
            lose(wb, "some defined names");
            continue;
        };
        // references that move are kept as so many cells away, round the edge of a smaller sheet
        let refers = crate::formula::parser::rewrite_refs(&refers, |r| {
            let mut r = r.clone();
            let far = |v: &mut u32, abs: bool, small: u32, big: u32| {
                if !abs && *v >= small / 2 {
                    *v += big - small;
                }
            };
            let [c1, r1, c2, r2] = r.abs;
            if r.kind != crate::formula::parser::RefKind::Cols {
                far(&mut r.r1, r1, 65536, crate::address::MAX_ROWS);
                far(&mut r.r2, r2, 65536, crate::address::MAX_ROWS);
            }
            if r.kind != crate::formula::parser::RefKind::Rows {
                far(&mut r.c1, c1, 256, crate::address::MAX_COLS);
                far(&mut r.c2, c2, 256, crate::address::MAX_COLS);
            }
            r
        });
        let mut n = crate::names::DefinedName::new(&name, &refers);
        n.hidden = flags & 1 != 0;
        match on {
            Some(i) => wb.sheets[i].names.push(n),
            None => wb.names.push(n),
        }
    }
    crate::names::refresh(wb);
    Some(g)
}

fn theme_xml(z: &[u8]) -> Option<Vec<u8>> {
    let mut z = zip::ZipArchive::new(std::io::Cursor::new(z)).ok()?;
    let n = z.file_names().find(|n| n.ends_with("theme1.xml"))?.to_string();
    let mut v = vec![];
    z.by_name(&n).ok()?.read_to_end(&mut v).ok()?;
    Some(v)
}

fn lose(wb: &mut Workbook, what: &str) {
    if !wb.lost.iter().any(|l| l == what) {
        wb.lost.push(what.into());
    }
}

/// Adds a file's formatting to a workbook that has its values already.
pub fn formatting(path: &Path, wb: &mut Workbook) -> Option<()> {
    let mut comp = cfb::open(path).ok()?;
    if comp.exists("/_VBA_PROJECT_CUR") {
        lose(wb, "macros");
    }
    let mut s = vec![];
    comp.open_stream("/Workbook").ok()?.read_to_end(&mut s).ok()?;
    let g = globals(&s, wb)?;
    let mut doubtful = vec![];
    for (at, name) in &g.sheets {
        if let Some(i) = wb.sheet_index(name) {
            doubtful.extend(sheet(&s, *at, &g, wb, i).unwrap_or_default());
        }
    }
    for (at, name) in &g.sheets {
        let Some(i) = wb.sheet_index(name) else { continue };
        let found = super::xls_charts::find(&s, *at);
        if found.first().is_some_and(|f| f.anchor.is_none()) && Records(&s, *at).next().is_some_and(|r| r.1.u16(2) == 0x20) {
            wb.sheets[i].chartsheet = true;
        }
        for f in found {
            match super::xls_charts::read(wb, &g, i, f) {
                Some((c, more)) => {
                    if more {
                        lose(wb, "parts of some charts");
                    }
                    wb.sheets[i].charts.push(c);
                }
                None => lose(wb, "some charts"),
            }
        }
    }
    // the sheet it was left on
    if let Some(i) = Records(&s, 0).take_while(|r| r.0 != 0x0A).find(|r| r.0 == 0x3D && r.1.0.len() >= 12).map(|r| r.1.u16(10) as usize) {
        wb.active = g.sheets.get(i).and_then(|(_, n)| wb.sheet_index(n)).unwrap_or(0);
    }
    for (i, k) in doubtful {
        wb.calc_cell(i, k.0, k.1);
        let c = wb.sheets[i].cell_mut(k.0, k.1);
        if !matches!(c.value, crate::value::Value::Text(_)) {
            c.value = crate::value::Value::Number(0.0);
        }
    }
    Some(())
}

/// Returns the cells whose saved results may be wrong.
fn sheet(s: &[u8], at: usize, g: &Globals, wb: &mut Workbook, si: usize) -> Option<Vec<(usize, (u32, u32))>> {
    let sty = |x: u16| g.styles.get((x & 0xFFF) as usize).copied().unwrap_or(0);
    // (what's put in the sheet at the end, as the workbook makes styles meanwhile)
    let mut sh = std::mem::take(&mut wb.sheets[si]);
    // formats guessed for dates by the reader of values make way for the real ones
    let mut formats: Vec<((u32, u32), u32)> = vec![];
    let mut set = |r: u16, c: u16, x: u16| formats.push(((r as u32, c as u32), sty(x)));
    let mut depth = 0;
    let (mut frozen, mut std_width, mut fit, mut filtering) = (false, None, false, false);
    let mut lost: Vec<&str> = vec![];
    let mut filters: Vec<String> = vec![];
    let mut locks = crate::protect::XlsLocks::default();
    let (mut note_obj, mut texts, mut notes) = (0u16, HashMap::<u16, String>::new(), vec![]);
    let mut txo = 0usize;
    let mut cf_ranges: Vec<Range> = vec![];
    // formulas: cells with one, those that share another's, and arrays
    let mut formulas: HashMap<(u32, u32), Option<String>> = HashMap::new();
    let mut shares: Vec<((u32, u32), (u32, u32))> = vec![];
    let mut shared: HashMap<(u32, u32), Rec> = HashMap::new();
    let mut arrays: Vec<Range> = vec![];
    let mut last = (0, 0);
    for (id, d) in Records(s, at) {
        match id {
            0x809 => depth += 1,
            0x0A => {
                depth -= 1;
                if depth <= 0 {
                    break;
                }
            }
            // a chart drawn on the sheet has records of its own
            _ if depth > 1 => {}
            0x201 | 0x203 | 0x27E | 0xFD | 0x204 | 0xD6 | 0x205 | 0x06 => {
                set(d.u16(0), d.u16(2), d.u16(4));
                if id == 0x06 {
                    last = (d.u16(0) as u32, d.u16(2) as u32);
                    let n = d.u16(20) as usize;
                    let t = Rec(d.0.get(22..22 + n).unwrap_or(&[]));
                    if t.u8(0) == 1 {
                        shares.push((last, (t.u16(1) as u32, t.u16(3) as u32)));
                    } else {
                        formulas.insert(last, decode(t.0, d.from(22 + n), last, g));
                    }
                }
            }
            0x4BC => {
                shared.insert((d.u16(0) as u32, d.u8(4) as u32), Rec(d.from(8)));
                shared.insert(last, Rec(d.from(8)));
            }
            0x221 => {
                let a = Range { r1: d.u16(0) as u32, r2: d.u16(2) as u32, c1: d.u8(4) as u32, c2: d.u8(5) as u32 };
                let n = d.u16(12) as usize;
                formulas.insert((a.r1, a.c1), d.0.get(14..14 + n).and_then(|t| decode(t, d.from(14 + n), (a.r1, a.c1), g)));
                arrays.push(a);
            }
            0xBE => {
                for k in 0..(d.0.len().saturating_sub(6)) / 2 {
                    set(d.u16(0), d.u16(2) + k as u16, d.u16(4 + k * 2));
                }
            }
            0xBD => {
                for k in 0..(d.0.len().saturating_sub(6)) / 6 {
                    set(d.u16(0), d.u16(2) + k as u16, d.u16(4 + k * 6));
                }
            }
            0x7D => {
                let (w, x, f) = ((d.u16(4) as f32 * 7.0 / 256.0).round(), sty(d.u16(6)), d.u16(8));
                for c in d.u16(0) as u32..=(d.u16(2) as u32).min(255) {
                    sh.col_widths.insert(c, w);
                    if x != 0 {
                        sh.col_styles.insert(c, x);
                    }
                    if f & 1 != 0 {
                        sh.hidden_cols.insert(c);
                    }
                    if f >> 8 & 7 > 0 {
                        sh.col_outline.insert(c, (f >> 8 & 7) as u8);
                    }
                    if f & 0x1000 != 0 {
                        sh.collapsed_cols.insert(c);
                    }
                }
            }
            0x55 => {
                std_width = std_width.or(Some(((d.u16(0) as f32 * 7.0 + 5.0) / 8.0).ceil() * 8.0));
            }
            0x99 => std_width = Some((d.u16(0) as f32 * 7.0 / 256.0).round()),
            0x225 => {
                let h = (d.u16(2) as f32 / 15.0).round();
                if h > 0.0 && h != DEFAULT_ROW_HEIGHT {
                    sh.def_row_height = Some(h);
                }
            }
            0x208 => {
                let (r, h, f) = (d.u16(0) as u32, d.u16(6), d.u16(12));
                if h & 0x8000 == 0 {
                    sh.row_heights.insert(r, (h as f32 / 15.0).round());
                }
                if f & 0x20 != 0 {
                    sh.hidden_rows.insert(r);
                }
                if f & 7 > 0 {
                    sh.row_outline.insert(r, (f & 7) as u8);
                }
                if f & 0x10 != 0 {
                    sh.collapsed_rows.insert(r);
                }
                if f & 0x80 != 0 {
                    let x = sty(d.u16(14));
                    if x != 0 {
                        sh.row_styles.insert(r, x);
                    }
                }
            }
            0xE5 => sh.merges.extend((0..d.u16(0) as usize).map(|k| d.range(2 + k * 8)).filter(|r| r.r2 >= r.r1 && r.c2 >= r.c1)),
            0x23E => {
                let f = d.u16(0);
                sh.show_gridlines = f & 2 != 0;
                frozen = f & 8 != 0;
            }
            0x41 if frozen => {
                sh.freeze_cols = d.u16(0) as u32;
                sh.freeze_rows = d.u16(2) as u32;
            }
            0xA0 if d.u16(2) > 0 => sh.zoom = (d.u16(0) as f32 / d.u16(2) as f32).clamp(0.1, 4.0),
            0x1D if d.u8(0) == 3 || !frozen => {
                let a = (d.u16(1) as u32, (d.u16(3) & 0xFF) as u32);
                (sh.cursor, sh.sel_anchor, sh.sel_end) = (a, a, a);
            }
            0x862 => {
                let c = (d.u32(16) & 0x7F) as u16;
                sh.tab_color = indexed(&g.palette, c).filter(|_| c >= 8);
                if d.u32(12) >= 0x28 {
                    let v = d.u32(28);
                    let base = match d.u32(24) {
                        2 => Some((v & 0xFF) << 16 | (v & 0xFF00) | (v >> 16 & 0xFF)),
                        3 => g.palette.theme.get(v as usize).copied(),
                        _ => None,
                    };
                    sh.tab_color = base.map(|b| apply_tint(b, d.f64(32))).or(sh.tab_color);
                }
            }
            0x1B0 => {
                cf_ranges = (0..d.u16(12) as usize).map(|k| d.range(14 + k * 8)).collect();
            }
            0x1B1 => match cond_format(d, g, &cf_ranges) {
                Some(v) => sh.cond_formats.extend(v),
                None => lost.push("some conditional formats"),
            },
            0x87A => lost.push("some conditional formats"),
            // notes: the box, its text, then whose it is
            0x5D => {
                note_obj = d.u16(6);
                match d.u16(4) {
                    0x19 | 0x14 | 0x05 => {}
                    _ => lost.push("pictures or shapes"),
                }
            }
            0x1B6 => txo = d.u16(10) as usize,
            0x3C if txo > 0 => {
                // (long texts go on over several records)
                let n = txo.min(d.0.len().saturating_sub(1) / if d.u8(0) & 1 != 0 { 2 } else { 1 });
                texts.entry(note_obj).or_default().push_str(&d.text(0, n).0);
                txo = if n == 0 { 0 } else { txo - n };
            }
            0x1C => notes.push((d.u16(0) as u32, d.u16(2) as u32, d.u16(4) & 2 != 0, d.u16(6), d.text(10, d.u16(8) as usize).0.trim().to_string())),
            0x12 | 0x13 | 0x63 | 0xDD | 0x867 => {
                locks.take(id, d.0);
            }
            0x9D => filtering = true,
            0x9E => filters.extend(super::xls_filters::to_xml(d.0)),
            // (a newer filter: which values it lets through shows from the rows)
            0x87E => filters.push(format!("<filterColumn colId=\"{}\"><filters></filters></filterColumn>", d.u16(12))),
            0x1BE => {
                let mut at = 4;
                let texts = [0; 4].map(|_| {
                    let (t, end) = d.text(at + 2, d.u16(at) as usize);
                    at = end;
                    t
                });
                let tokens = [0; 2].map(|_| {
                    let n = d.u16(at) as usize;
                    at += 4 + n;
                    d.0.get(at - n..at).unwrap_or(&[])
                });
                let ranges: Vec<Range> = (0..d.u16(at) as usize).map(|k| Range { r1: d.u16(at + 2 + k * 8) as u32, r2: d.u16(at + 4 + k * 8) as u32, c1: d.u16(at + 6 + k * 8) as u32, c2: d.u16(at + 8 + k * 8) as u32 }).collect();
                let base = ranges.first().map(|g| (g.r1, g.c1)).unwrap_or((0, 0));
                match super::rules::from_xls(d.u32(0), texts, tokens, ranges, &sh.name, &|t| decode(t, &[], base, g)) {
                    Some(v) => sh.validations.push(v),
                    None => lost.push("some data validation"),
                }
            }
            0x1B8 => match crate::weblinks::from_xls(d.0) {
                Some(l) => sh.links.push(l),
                None => lost.push("some web links"),
            },
            0x800 => {
                if let Some((g, tip)) = crate::weblinks::tip_from_xls(d.0) {
                    sh.links.iter_mut().filter(|l| l.range == g).for_each(|l| l.tip = tip.clone());
                }
            }
            0xB0 => lost.push("PivotTables"),
            0x81 => fit = d.u16(0) & 0x100 != 0,
            0x2A => sh.page.headings = d.u16(0) != 0,
            0x2B => sh.page.gridlines = d.u16(0) != 0,
            0x83 => sh.page.center_h = d.u16(0) != 0,
            0x26 => sh.page.margins[2] = d.f64(0) as f32,
            0x27 => sh.page.margins[3] = d.f64(0) as f32,
            0x28 => sh.page.margins[0] = d.f64(0) as f32,
            0x29 => sh.page.margins[1] = d.f64(0) as f32,
            0x15 => sh.page.page_numbers = d.0.len() > 3 && d.text(2, d.u16(0) as usize).0.contains("&P"),
            0x1B => sh.page.row_breaks = (0..d.u16(0) as usize).map(|k| d.u16(2 + k * 6) as u32).collect(),
            0x1A => sh.page.col_breaks = (0..d.u16(0) as usize).map(|k| d.u16(2 + k * 6) as u32).collect(),
            0xA1 => {
                let f = d.u16(10);
                if f & 4 == 0 {
                    sh.page.paper = Paper::from_excel(d.u16(0) as u32);
                    sh.page.landscape = f & 2 == 0;
                    sh.page.scale = (d.u16(2) as u32).clamp(10, 400);
                }
                if fit {
                    sh.page.fit = match (d.u16(6), d.u16(8)) {
                        (0, 0) => FitMode::None,
                        (_, 0) => FitMode::AllColumns,
                        (0, _) => FitMode::AllRows,
                        _ => FitMode::OnePage,
                    };
                }
            }
            _ => {}
        }
    }
    if let Some(w) = std_width.filter(|w| *w != DEFAULT_COL_WIDTH) {
        sh.def_col_width = Some(w);
    }
    let dw = sh.def_col_width.unwrap_or(DEFAULT_COL_WIDTH);
    sh.col_widths.retain(|_, w| *w != dw);
    let dh = sh.def_row_height.unwrap_or(DEFAULT_ROW_HEIGHT);
    sh.row_heights.retain(|_, h| *h != dh);
    sh.protection = locks.sheet();
    if !filtering {
        sh.autofilter = None;
    }
    for (r, c, visible, obj, author) in notes {
        sh.comments.insert((r, c), Comment { author, text: texts.get(&obj).cloned().unwrap_or_default(), visible });
    }

    let mut cells: Vec<((u32, u32), Cell)> = sh.cells.iter().map(|(k, c)| (*k, c.clone())).collect();
    let copies: Vec<(u32, u32)> = shares.iter().map(|s| s.0).collect();
    for (at, from) in shares {
        if arrays.iter().any(|a| a.contains(at.0, at.1)) {
            continue;
        }
        let f = shared.get(&from).and_then(|t| {
            let n = t.u16(0) as usize;
            decode(t.0.get(2..2 + n)?, t.from(2 + n), at, g)
        });
        formulas.insert(at, f);
    }
    for a in arrays.iter().filter(|a| a.r1 != a.r2 || a.c1 != a.c2) {
        sh.spill_src.insert((a.r1, a.c1), (a.r2 - a.r1 + 1, a.c2 - a.c1 + 1));
    }
    // the rest of an array's cells show what its first one works out
    cells.retain(|c| {
        let rest = arrays.iter().any(|a| a.contains(c.0.0, c.0.1) && (a.r1, a.c1) != c.0);
        if rest {
            sh.spill.insert(c.0, c.1.value.clone());
        }
        !rest
    });
    for (k, c) in &mut cells {
        c.style = 0;
        c.ast = None;
        c.formula = match formulas.remove(k) {
            Some(None) => {
                lost.push("some formulas (their values are here)");
                None
            }
            // (a sheet's own names don't need its name in front there)
            f => f.flatten().map(|f| {
                crate::formula::parser::rewrite_names(&f, |n| {
                    let (s, name) = crate::names::split(n);
                    s.filter(|s| s.eq_ignore_ascii_case(&sh.name)).map(|_| name.to_string())
                })
            }),
        };
        c.ast = c.formula.as_deref().and_then(|f| crate::formula::parse(f).ok()).map(std::sync::Arc::new);
    }
    // formulas whose result is an empty text
    for (k, f) in formulas {
        if let Some(f) = f {
            let ast = crate::formula::parse(&f).ok().map(std::sync::Arc::new);
            cells.push((k, Cell { formula: Some(f), ast, value: crate::value::Value::Text(String::new()), style: 0 }));
        }
    }
    cells.sort_by_key(|c| c.0);
    let mut extra = vec![];
    let mut plain = None;
    for (k, id) in formats {
        let inherit = sh.row_styles.get(&k.0).or(sh.col_styles.get(&k.1)).copied().unwrap_or(0);
        let id = if id == 0 && inherit != 0 { *plain.get_or_insert_with(|| wb.plain_style()) } else { id };
        match cells.binary_search_by_key(&k, |c| c.0) {
            Ok(i) => cells[i].1.style = id,
            Err(_) if id != inherit => extra.push((k, Cell { style: id, ..Default::default() })),
            _ => {}
        }
    }
    cells.extend(extra);
    sh.cells = crate::cellstore::CellStore::from_cells(cells);
    wb.sheets[si] = sh;
    if filtering && !filters.is_empty() {
        super::xls_filters::apply(wb, si, &filters);
    }
    for l in lost {
        lose(wb, l);
    }
    // LibreOffice saves 0 for a filled-down formula whose result is a text
    let zero = |c: &Cell| c.value == crate::value::Value::Number(0.0) && c.ast.is_some();
    Some(copies.into_iter().filter(|k| wb.sheets[si].cells.get(k).is_some_and(zero)).map(|k| (si, k)).collect())
}

fn cond_format(d: Rec, g: &Globals, ranges: &[Range]) -> Option<Vec<CondFormat>> {
    let first = ranges.first()?;
    let base = ranges.iter().fold((first.r1, first.c1), |a, r| (a.0.min(r.r1), a.1.min(r.c1)));
    let (kind, op, n1, n2) = (d.u8(0), d.u8(1), d.u16(2) as usize, d.u16(4) as usize);
    let flags = d.u32(6);
    let user_format = d.u16(10) & 1 != 0;
    let mut at = 12;
    let mut f = CfFormat::default();
    let p = &g.palette;
    if flags & 1 << 25 != 0 {
        if user_format {
            let n = d.u16(at) as usize;
            f.num_fmt = Some(d.text(at + 4, d.u16(at + 2) as usize).0);
            at += n;
        } else {
            f.num_fmt = Some(number_format(&g.formats, d.u8(at + 1) as u16).0);
            at += 2;
        }
    }
    if flags & 1 << 26 != 0 {
        let (style, unset) = (d.u32(at + 68), d.u32(at + 88));
        if unset & 2 == 0 {
            f.italic = style & 2 != 0;
            f.bold = d.u16(at + 72) >= 600 && d.u32(at + 100) == 0;
        }
        f.strike = unset & 0x80 == 0 && style & 0x80 != 0;
        if d.u32(at + 96) == 0 {
            f.underline = underline(d.u8(at + 76));
        }
        f.font_color = indexed(p, d.u32(at + 80).min(0xFFFF) as u16);
        at += 118;
    }
    if flags & 1 << 27 != 0 {
        at += 8;
    }
    if flags & 1 << 28 != 0 {
        let (a, b) = (d.u32(at), d.u32(at + 4));
        // (a set bit means that edge is left as it is)
        let on = |bit: u32, x: Border| if flags >> bit & 1 == 0 { x } else { Border::default() };
        f.borders = [on(10, border(p, a, a >> 16)), on(11, border(p, a >> 4, a >> 23)), on(12, border(p, a >> 8, b)), on(13, border(p, a >> 12, b >> 7))];
        at += 8;
    }
    if flags & 1 << 29 != 0 {
        let (pattern, c) = ((d.u16(at) >> 10) as u32, d.u16(at + 2));
        let (fore, back) = (c & 0x7F, c >> 7 & 0x7F);
        let has_back = flags & 1 << 18 == 0;
        f.fill = if pattern <= 1 { indexed(p, if has_back { back } else { fore }) } else { fill(p, pattern, fore, back) };
        at += 4;
    }
    if flags & 1 << 30 != 0 {
        at += 2;
    }
    let mut out = vec![];
    for r in ranges {
        // formulas are kept as seen from the first cell
        let from = (base.0 + (r.r1 - base.0), base.1 + (r.c1 - base.1));
        let text = |i: usize, n: usize| decode(d.0.get(i..i + n)?, &[], from, g);
        let (v1, v2) = (text(at, n1)?, if n2 > 0 { text(at + n1, n2)? } else { String::new() });
        let rule = if kind == 2 {
            let u = v1.replace(' ', "").to_uppercase();
            if u.starts_with("LEN(TRIM(") && u.ends_with("))=0") {
                CfRule::Blanks
            } else if u.starts_with("LEN(TRIM(") && u.ends_with("))>0") {
                CfRule::NoBlanks
            } else {
                CfRule::Formula(format!("={}", v1))
            }
        } else {
            let op = ["", "between", "not between", "=", "<>", ">", "<", ">=", "<="].get(op as usize).filter(|o| !o.is_empty())?;
            CfRule::CellIs { op: op.to_string(), v1: super::xlsx_styles::operand(&v1), v2: if v2.is_empty() { v2 } else { super::xlsx_styles::operand(&v2) } }
        };
        out.push(CondFormat { range: *r, rule, format: f.clone(), stop_if_true: true, ..Default::default() });
    }
    Some(out)
}
