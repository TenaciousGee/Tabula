//! Laying out sheets on printed pages: print area, scaling and fit-to-page, page breaks
//! (down, then over), cell fills, borders, text with alignment and wrapping, gridlines,
//! row and column headings, charts and page numbers. The result feeds both the print
//! preview and the PDF writer.

use crate::address::{Range, col_to_letters};
use crate::chart;
use crate::fonts::{self, FontId};
use crate::value::Value;
use crate::workbook::*;

/// Something drawn on a page. Coordinates are points from the top-left of the page.
#[derive(Clone, Debug, PartialEq)]
pub enum Prim {
    Fill { x: f32, y: f32, w: f32, h: f32, color: u32 },
    Line { x1: f32, y1: f32, x2: f32, y2: f32, width: f32, color: u32 },
    /// SVG-style path (M/L/Z) in page points.
    Path { d: String, fill: Option<u32>, stroke: Option<u32>, width: f32 },
    /// Text drawn from its baseline start; `rotate` is degrees counter-clockwise.
    Text { x: f32, y: f32, text: String, font: FontId, size: f32, color: u32, underline: bool, strike: bool, clip: Option<(f32, f32, f32, f32)>, rotate: f32 },
}

#[derive(Clone, Debug, Default)]
pub struct Page {
    pub w: f32,
    pub h: f32,
    pub sheet: String,
    pub prims: Vec<Prim>,
}

/// What to print.
#[derive(Clone, Debug)]
pub enum What {
    Sheet(usize),
    Workbook,
    Selection(usize, Vec<Range>),
}

const PX: f32 = 0.75; // points per screen pixel at 100%
const HEAD_W: f32 = 30.0;
const HEAD_H: f32 = 20.0;

/// The cells a sheet prints: its print area, or everything used (including charts).
pub fn sheet_area(wb: &Workbook, si: usize, ignore_print_area: bool) -> Option<Range> {
    let sh = &wb.sheets[si];
    if let (Some(pa), false) = (sh.print_area, ignore_print_area) {
        return Some(pa);
    }
    let (rows, cols) = sh.used_extent();
    let (mut r2, mut c2) = (rows as i64 - 1, cols as i64 - 1);
    let places = sh.charts.iter().map(|c| (c.col, c.row, c.dx + c.w, c.dy + c.h)).chain(sh.slicers.iter().map(|s| (s.col, s.row, s.dx + s.w, s.dy + s.h)));
    for (col, row, right, bottom) in places {
        // the cell holding the chart's bottom-right corner
        let mut x = right;
        let mut c = col;
        while x > sh.col_width(c) && c < 16383 {
            x -= sh.col_width(c).max(1.0);
            c += 1;
        }
        let mut y = bottom;
        let mut r = row;
        while y > sh.row_height(r) && r < 1_048_575 {
            y -= sh.row_height(r).max(1.0);
            r += 1;
        }
        r2 = r2.max(r as i64);
        c2 = c2.max(c as i64);
    }
    if r2 < 0 || c2 < 0 {
        return None;
    }
    Some(Range::new(0, 0, r2 as u32, c2 as u32))
}

pub fn layout(wb: &Workbook, what: &What, ignore_print_area: bool) -> Vec<Page> {
    let mut pages = vec![];
    match what {
        What::Sheet(si) => {
            if let Some(a) = sheet_area(wb, *si, ignore_print_area) {
                layout_area(wb, *si, a, &mut pages);
            }
        }
        What::Workbook => {
            for si in 0..wb.sheets.len() {
                if wb.sheets[si].hidden {
                    continue;
                }
                if let Some(a) = sheet_area(wb, si, ignore_print_area) {
                    layout_area(wb, si, a, &mut pages);
                }
            }
        }
        What::Selection(si, areas) => {
            for a in areas {
                let (rows, cols) = wb.sheets[*si].used_extent();
                // whole columns/rows are limited to the used part of the sheet
                let a = Range::new(a.r1, a.c1, a.r2.min(rows.max(1) - 1).max(a.r1), a.c2.min(cols.max(1) - 1).max(a.c1));
                layout_area(wb, *si, a, &mut pages);
            }
        }
    }
    // page numbers: "Page n of N"
    let n = pages.len();
    for (i, p) in pages.iter_mut().enumerate() {
        for prim in p.prims.iter_mut() {
            if let Prim::Text { text, .. } = prim {
                if text.contains("\u{1}PAGE") {
                    *text = text.replace("\u{1}PAGES", &n.to_string()).replace("\u{1}PAGE", &(i + 1).to_string());
                }
            }
        }
    }
    pages
}

fn border_width(b: BorderStyle) -> f32 {
    match b {
        BorderStyle::None => 0.0,
        BorderStyle::Hair => 0.25,
        BorderStyle::Medium | BorderStyle::MediumDashed | BorderStyle::MediumDashDot | BorderStyle::MediumDashDotDot | BorderStyle::SlantDashDot => 1.0,
        BorderStyle::Thick => 1.5,
        _ => 0.5,
    }
}

/// Split text into lines no wider than `w`.
pub fn wrap_lines(text: &str, font: &fonts::Font, size: f32, w: f32) -> Vec<String> {
    let mut out = vec![];
    for para in text.split('\n') {
        let mut line = String::new();
        for word in para.split(' ') {
            let cand = if line.is_empty() { word.to_string() } else { format!("{} {}", line, word) };
            if font.width(&cand, size) <= w || line.is_empty() {
                line = cand;
            } else {
                out.push(std::mem::take(&mut line));
                line = word.to_string();
            }
        }
        out.push(line);
    }
    out
}

/// How a sheet's print area divides into pages: the scale, and the columns and rows on each
/// page (down, then over). Manual page breaks start a new page unless the sheet is fitted to
/// a number of pages, where Excel ignores them too.
pub struct Pagination {
    pub scale: f32,
    pub col_blocks: Vec<Vec<u32>>,
    pub row_blocks: Vec<Vec<u32>>,
}

pub fn paginate(wb: &Workbook, si: usize, area: Range) -> Option<Pagination> {
    let sh = &wb.sheets[si];
    let ps = &sh.page;
    let (mut pw, mut ph) = ps.paper.size_pt();
    if ps.landscape {
        std::mem::swap(&mut pw, &mut ph);
    }
    let [mt, mb, ml, mr] = ps.margins.map(|m| m * 72.0);
    let avail_w = (pw - ml - mr).max(72.0);
    let avail_h = (ph - mt - mb).max(72.0);
    let cols: Vec<u32> = (area.c1..=area.c2).filter(|c| !sh.col_hidden(*c)).collect();
    let rows: Vec<u32> = (area.r1..=area.r2).filter(|r| !sh.row_hidden(*r)).collect();
    if cols.is_empty() || rows.is_empty() {
        return None;
    }
    let cw = |c: u32| sh.col_width(c) * PX;
    let rh = |r: u32| sh.row_height(r) * PX;
    let (hw, hh) = if ps.headings { (HEAD_W * PX, HEAD_H * PX) } else { (0.0, 0.0) };
    let total_w: f32 = cols.iter().map(|c| cw(*c)).sum::<f32>() + hw;
    let total_h: f32 = rows.iter().map(|r| rh(*r)).sum::<f32>() + hh;
    let s = match ps.fit {
        FitMode::None => ps.scale.clamp(10, 400) as f32 / 100.0,
        FitMode::OnePage => (avail_w / total_w).min(avail_h / total_h).min(1.0),
        FitMode::AllColumns => (avail_w / total_w).min(1.0),
        FitMode::AllRows => (avail_h / total_h).min(1.0),
    }
    .max(0.1);
    let manual = ps.fit == FitMode::None;
    let blocks = |items: &[u32], size: &dyn Fn(u32) -> f32, avail: f32, head: f32, brk: &[u32]| -> Vec<Vec<u32>> {
        let mut out: Vec<Vec<u32>> = vec![vec![]];
        let mut acc = head * s;
        let mut prev: Option<u32> = None;
        for i in items {
            let w = size(*i) * s;
            // a manual break at this row, or at a hidden row just before it
            let forced = manual && prev.is_some_and(|p| brk.iter().any(|b| *b > p && *b <= *i));
            if (forced || acc + w > avail + 0.01) && !out.last().unwrap().is_empty() {
                out.push(vec![]);
                acc = head * s;
            }
            out.last_mut().unwrap().push(*i);
            acc += w;
            prev = Some(*i);
        }
        out
    };
    Some(Pagination { scale: s, col_blocks: blocks(&cols, &cw, avail_w, hw, &ps.col_breaks), row_blocks: blocks(&rows, &rh, avail_h, hh, &ps.row_breaks) })
}

fn layout_area(wb: &Workbook, si: usize, area: Range, pages: &mut Vec<Page>) {
    let sh = &wb.sheets[si];
    let ps = &sh.page;
    let (mut pw, mut ph) = ps.paper.size_pt();
    if ps.landscape {
        std::mem::swap(&mut pw, &mut ph);
    }
    let [mt, mb, ml, mr] = ps.margins.map(|m| m * 72.0);
    let avail_w = (pw - ml - mr).max(72.0);
    let cw = |c: u32| sh.col_width(c) * PX;
    let rh = |r: u32| sh.row_height(r) * PX;
    let (hw, hh) = if ps.headings { (HEAD_W * PX, HEAD_H * PX) } else { (0.0, 0.0) };
    let Some(Pagination { scale: s, col_blocks, row_blocks }) = paginate(wb, si, area) else { return };
    for cb in &col_blocks {
        for rb in &row_blocks {
            let mut p = Page { w: pw, h: ph, sheet: sh.name.clone(), prims: vec![] };
            let block_w: f32 = cb.iter().map(|c| cw(*c) * s).sum::<f32>() + hw * s;
            let x0 = ml + if ps.center_h { ((avail_w - block_w) / 2.0).max(0.0) } else { 0.0 } + hw * s;
            let y0 = mt + hh * s;
            // positions of the columns and rows on this page
            let mut xs = vec![x0];
            for c in cb {
                let last = *xs.last().unwrap();
                xs.push(last + cw(*c) * s);
            }
            let mut ys = vec![y0];
            for r in rb {
                let last = *ys.last().unwrap();
                ys.push(last + rh(*r) * s);
            }
            let col_at = |c: u32| cb.iter().position(|x| *x == c);
            let row_at = |r: u32| rb.iter().position(|x| *x == r);
            draw_cells(wb, si, cb, rb, &xs, &ys, s, &col_at, &row_at, &mut p);
            draw_charts(wb, si, cb, rb, &xs, &ys, s, &mut p);
            if ps.headings {
                let font = fonts::font_for("Calibri", false, false);
                let f = fonts::get(font);
                let size = 9.0 * s;
                p.prims.push(Prim::Fill { x: x0 - hw * s, y: y0 - hh * s, w: *xs.last().unwrap() - x0 + hw * s, h: hh * s, color: 0xF2F2F2 });
                p.prims.push(Prim::Fill { x: x0 - hw * s, y: y0, w: hw * s, h: *ys.last().unwrap() - y0, color: 0xF2F2F2 });
                for (i, c) in cb.iter().enumerate() {
                    let t = col_to_letters(*c);
                    let tx = (xs[i] + xs[i + 1]) / 2.0 - f.width(&t, size) / 2.0;
                    p.prims.push(Prim::Text { x: tx, y: y0 - hh * s / 2.0 + size * 0.35, text: t, font, size, color: 0x404040, underline: false, strike: false, clip: None, rotate: 0.0 });
                    p.prims.push(Prim::Line { x1: xs[i + 1], y1: y0 - hh * s, x2: xs[i + 1], y2: y0, width: 0.25, color: 0xA0A0A0 });
                }
                for (i, r) in rb.iter().enumerate() {
                    let t = (r + 1).to_string();
                    let tx = x0 - hw * s / 2.0 - f.width(&t, size) / 2.0;
                    p.prims.push(Prim::Text { x: tx, y: (ys[i] + ys[i + 1]) / 2.0 + size * 0.35, text: t, font, size, color: 0x404040, underline: false, strike: false, clip: None, rotate: 0.0 });
                    p.prims.push(Prim::Line { x1: x0 - hw * s, y1: ys[i + 1], x2: x0, y2: ys[i + 1], width: 0.25, color: 0xA0A0A0 });
                }
            }
            if ps.page_numbers {
                let font = fonts::font_for("Calibri", false, false);
                let size = 10.0;
                let t = "Page \u{1}PAGE of \u{1}PAGES".to_string();
                let tw = fonts::get(font).width("Page 00 of 00", size);
                p.prims.push(Prim::Text { x: pw / 2.0 - tw / 2.0, y: ph - mb / 2.0 + size * 0.35, text: t, font, size, color: 0x000000, underline: false, strike: false, clip: None, rotate: 0.0 });
            }
            pages.push(p);
        }
    }
}

#[allow(clippy::too_many_arguments)]
fn draw_cells(wb: &Workbook, si: usize, cb: &[u32], rb: &[u32], xs: &[f32], ys: &[f32], s: f32, col_at: &dyn Fn(u32) -> Option<usize>, row_at: &dyn Fn(u32) -> Option<usize>, p: &mut Page) {
    let sh = &wb.sheets[si];
    let ps = &sh.page;
    let (left, right) = (xs[0], *xs.last().unwrap());
    let (top, bottom) = (ys[0], *ys.last().unwrap());
    // the rectangle a cell covers on the page (merged cells cover several)
    let rect = |r: u32, c: u32| -> Option<(f32, f32, f32, f32, bool)> {
        let (ci, ri) = (col_at(c)?, row_at(r)?);
        if let Some(m) = sh.merges.iter().find(|m| m.contains(r, c)) {
            if (m.r1, m.c1) != (r, c) {
                return None;
            }
            let c2 = (m.c1..=m.c2).rev().find_map(col_at).unwrap_or(ci);
            let r2 = (m.r1..=m.r2).rev().find_map(row_at).unwrap_or(ri);
            return Some((xs[ci], ys[ri], xs[c2 + 1] - xs[ci], ys[r2 + 1] - ys[ri], true));
        }
        Some((xs[ci], ys[ri], xs[ci + 1] - xs[ci], ys[ri + 1] - ys[ri], false))
    };
    // fills (tables' styles under the cells' own)
    let looks = crate::tables::Looks::new(wb, si);
    // conditional formatting prints as it's shown
    let cond = match (rb.first(), rb.last(), cb.first(), cb.last()) {
        (Some(r1), Some(r2), Some(c1), Some(c2)) if !sh.cond_formats.is_empty() => crate::condfmt::evaluate(wb, si, Range::new(*r1, *c1, *r2, *c2)),
        _ => Default::default(),
    };
    for r in rb {
        for c in cb {
            let st = looks.style(*r, *c, wb.style(sh.style_id(*r, *c)));
            if let (Some(fill), Some((x, y, w, h, _))) = (cond.get(&(*r, *c)).and_then(|c| c.fill).or(st.fill), rect(*r, *c)) {
                p.prims.push(Prim::Fill { x, y, w, h, color: fill });
            }
        }
    }
    for ((r, c), k) in &cond {
        let Some((x, y, w, h, _)) = rect(*r, *c) else { continue };
        if let Some(b) = &k.bar {
            let (x, w, y, h) = (x + 1.5 * s, w - 3.0 * s, y + 1.5 * s, h - 3.0 * s);
            let (from, len) = (x + w * b.from, w * (b.to - b.from));
            // the fading is in strips
            let n = if b.gradient { 24 } else { 1 };
            for i in 0..n {
                let k = if b.left { n - 1 - i } else { i } as f64 / n as f64;
                let color = if b.gradient { crate::condfmt::lerp(b.color, 0xFFFFFF, k * 0.92) } else { b.color };
                p.prims.push(Prim::Fill { x: from + len * i as f32 / n as f32, y, w: len / n as f32 + if n > 1 { 0.15 } else { 0.0 }, h, color });
            }
            if let Some(c) = b.border.filter(|_| len > 0.0) {
                let d = format!("M {:.2} {:.2} L {:.2} {:.2} L {:.2} {:.2} L {:.2} {:.2} Z", from, y, from + len, y, from + len, y + h, from, y + h);
                p.prims.push(Prim::Path { d, fill: None, stroke: Some(c), width: 0.5 * s });
            }
            if let Some((at, c)) = b.axis {
                p.prims.push(Prim::Line { x1: x + w * at, y1: y - 1.5 * s, x2: x + w * at, y2: y + h + 1.5 * s, width: 0.4 * s, color: c });
            }
        }
        if let Some(i) = k.icon {
            let st = wb.style(sh.style_id(*r, *c));
            let size = (st.font_size as f32 / 10.0 * s).min(h - 1.0);
            let (ix, iy) = (x + 2.0 * s, match st.v_align {
                VAlign::Top => y + 1.5 * s,
                VAlign::Center => y + (h - size) / 2.0,
                _ => y + h - size - 1.5 * s,
            });
            for (d, c) in [(&i.under, i.under_color), (&i.over, i.over_color)] {
                if !d.is_empty() {
                    p.prims.push(Prim::Path { d: map_path(d, &|a, b| (ix + a / 16.0 * size, iy + b / 16.0 * size)), fill: Some(c), stroke: None, width: 0.0 });
                }
            }
        }
    }
    if ps.gridlines {
        for x in xs {
            p.prims.push(Prim::Line { x1: *x, y1: top, x2: *x, y2: bottom, width: 0.25, color: 0xC8C8C8 });
        }
        for y in ys {
            p.prims.push(Prim::Line { x1: left, y1: *y, x2: right, y2: *y, width: 0.25, color: 0xC8C8C8 });
        }
    }
    // text
    for (ri, r) in rb.iter().enumerate() {
        for (ci, c) in cb.iter().enumerate() {
            let Some(v) = sh.value_ref(*r, *c) else { continue };
            if v.is_empty() {
                continue;
            }
            let Some((x, y, w, h, merged)) = rect(*r, *c) else { continue };
            let st = looks.style(*r, *c, wb.style(sh.style_id(*r, *c)));
            let cf = cond.get(&(*r, *c));
            let mut st = std::borrow::Cow::Borrowed(&*st);
            let mut fm = wb.display(si, *r, *c);
            if let Some(k) = cf {
                let st = st.to_mut();
                st.bold |= k.bold;
                st.italic |= k.italic;
                st.strike |= k.strike;
                if k.underline != Underline::None {
                    st.underline = k.underline;
                }
                if let Some(n) = &k.num_fmt {
                    fm = crate::numfmt::format_value(v, n);
                }
                if k.hide_value {
                    continue;
                }
            }
            if fm.text.is_empty() {
                continue;
            }
            let font = fonts::font_for(&st.font_name, st.bold, st.italic);
            let f = fonts::get(font);
            let size = (st.font_size as f32 / 10.0).max(1.0) * s;
            let color = cf.and_then(|k| k.font_color).or(fm.color).or(st.font_color).unwrap_or(0x000000);
            let pad = 2.0 * s;
            let indent = st.indent as f32 * 9.0 * PX * s;
            let numeric = matches!(v, Value::Number(_));
            let align = match st.h_align {
                HAlign::General => {
                    if numeric {
                        HAlign::Right
                    } else if matches!(v, Value::Bool(_) | Value::Error(_)) {
                        HAlign::Center
                    } else {
                        HAlign::Left
                    }
                }
                HAlign::CenterAcross | HAlign::Justify => HAlign::Center,
                a => a,
            };
            let asc = f.ascent(size);
            let desc = f.descent(size);
            let lines: Vec<String> = if st.wrap && !numeric { wrap_lines(&fm.text, f, size, (w - 2.0 * pad - indent).max(1.0)) } else { vec![fm.text.replace('\n', " ")] };
            let line_h = (asc + desc) * 1.15;
            let block_h = line_h * lines.len() as f32;
            let first_base = match st.v_align {
                VAlign::Top => y + pad * 0.5 + asc,
                VAlign::Center => y + (h - block_h) / 2.0 + asc,
                _ => y + h - pad * 0.6 - desc - (lines.len() as f32 - 1.0) * line_h,
            };
            // text may run over empty neighbours (left-aligned to the right, right-aligned to the left)
            let mut clip = (x, y, w, h);
            let tw0 = f.width(&lines[0], size);
            if !st.wrap && !merged && !numeric && tw0 + 2.0 * pad + indent > w {
                if align == HAlign::Left {
                    let mut k = ci + 1;
                    while k < cb.len() && sh.value_ref(*r, cb[k]).map(|v| v.is_empty()).unwrap_or(true) {
                        k += 1;
                    }
                    clip.2 = xs[k] - x;
                } else if align == HAlign::Right && ci > 0 {
                    let mut k = ci;
                    while k > 0 && sh.value_ref(*r, cb[k - 1]).map(|v| v.is_empty()).unwrap_or(true) {
                        k -= 1;
                    }
                    clip.0 = xs[k];
                    clip.2 = x + w - xs[k];
                }
            }
            let _ = ri;
            for (li, line) in lines.iter().enumerate() {
                let mut text = line.clone();
                let mut tw = f.width(&text, size);
                // numbers that don't fit show ####, as on screen
                if numeric && tw + 2.0 * pad > w {
                    let hash = f.width("#", size).max(0.1);
                    let n = (((w - 2.0 * pad) / hash).floor() as usize).max(1);
                    text = "#".repeat(n);
                    tw = hash * n as f32;
                }
                let base = first_base + li as f32 * line_h;
                // accounting formats: currency symbol on the left, amount on the right
                if let (Some(at), false) = (fm.fill_at, st.wrap) {
                    if at <= text.len() && !text.starts_with('#') {
                        let (l, rr) = text.split_at(at);
                        let rr = rr.trim_start_matches('*').to_string();
                        let rr = rr.chars().skip(if rr.starts_with(' ') { 0 } else { 0 }).collect::<String>();
                        p.prims.push(Prim::Text { x: x + pad, y: base, text: l.to_string(), font, size, color, underline: false, strike: false, clip: Some(clip), rotate: 0.0 });
                        let rw = f.width(&rr, size);
                        p.prims.push(Prim::Text { x: x + w - pad - rw, y: base, text: rr, font, size, color, underline: st.underline != Underline::None, strike: st.strike, clip: Some(clip), rotate: 0.0 });
                        continue;
                    }
                }
                let tx = match align {
                    HAlign::Right => x + w - pad - indent - tw,
                    HAlign::Center => x + (w - tw) / 2.0,
                    HAlign::Fill => x + pad,
                    _ => x + pad + indent,
                };
                let fill_text = if st.h_align == HAlign::Fill && tw > 0.0 { text.repeat(((w - 2.0 * pad) / tw).floor().max(1.0) as usize) } else { text };
                p.prims.push(Prim::Text { x: tx, y: base, text: fill_text, font, size, color, underline: st.underline != Underline::None, strike: st.strike, clip: Some(clip), rotate: 0.0 });
            }
        }
    }
    // borders
    for r in rb {
        for c in cb {
            let st = looks.style(*r, *c, wb.style(sh.style_id(*r, *c)));
            let mut st = std::borrow::Cow::Borrowed(&*st);
            if let Some(k) = cond.get(&(*r, *c)).filter(|k| k.borders != <[Border; 4]>::default()) {
                let st = st.to_mut();
                for (a, b) in [&mut st.left, &mut st.right, &mut st.top, &mut st.bottom].into_iter().zip(k.borders) {
                    if b.style != BorderStyle::None {
                        *a = b;
                    }
                }
            }
            if st.left.style == BorderStyle::None && st.right.style == BorderStyle::None && st.top.style == BorderStyle::None && st.bottom.style == BorderStyle::None {
                continue;
            }
            let Some((x, y, w, h, _)) = rect(*r, *c) else { continue };
            let mut edge = |b: Border, x1: f32, y1: f32, x2: f32, y2: f32| {
                if b.style == BorderStyle::None {
                    return;
                }
                let width = border_width(b.style) * s.max(0.5);
                if b.style == BorderStyle::Double {
                    let (dx, dy) = if x1 == x2 { (0.75 * s, 0.0) } else { (0.0, 0.75 * s) };
                    p.prims.push(Prim::Line { x1: x1 - dx, y1: y1 - dy, x2: x2 - dx, y2: y2 - dy, width: 0.4, color: b.color });
                    p.prims.push(Prim::Line { x1: x1 + dx, y1: y1 + dy, x2: x2 + dx, y2: y2 + dy, width: 0.4, color: b.color });
                } else {
                    p.prims.push(Prim::Line { x1, y1, x2, y2, width, color: b.color });
                }
            };
            edge(st.top, x, y, x + w, y);
            edge(st.bottom, x, y + h, x + w, y + h);
            edge(st.left, x, y, x, y + h);
            edge(st.right, x + w, y, x + w, y + h);
        }
    }
}

/// Map every coordinate pair in an SVG-style path.
fn map_path(d: &str, f: &dyn Fn(f32, f32) -> (f32, f32)) -> String {
    let toks: Vec<&str> = d.split_whitespace().collect();
    let mut out = String::new();
    let mut i = 0;
    while i < toks.len() {
        match toks[i] {
            "M" | "L" | "C" | "Z" | "z" => {
                out.push_str(toks[i]);
                out.push(' ');
                i += 1;
            }
            _ => {
                if i + 1 < toks.len() {
                    if let (Ok(x), Ok(y)) = (toks[i].parse::<f32>(), toks[i + 1].parse::<f32>()) {
                        let (a, b) = f(x, y);
                        out.push_str(&format!("{:.2} {:.2} ", a, b));
                        i += 2;
                        continue;
                    }
                }
                i += 1;
            }
        }
    }
    out
}

#[allow(clippy::too_many_arguments)]
fn draw_charts(wb: &Workbook, si: usize, cb: &[u32], rb: &[u32], xs: &[f32], ys: &[f32], s: f32, p: &mut Page) {
    let sh = &wb.sheets[si];
    let here = |col: u32, row: u32| Some((cb.iter().position(|c| *c == col)?, rb.iter().position(|r| *r == row)?));
    // charts and slicers belong to the page that holds their top-left corner
    let mut drawn: Vec<(usize, usize, f32, f32, chart::Drawing)> = sh.charts.iter().filter_map(|ch| here(ch.col, ch.row).map(|(c, r)| (c, r, ch.dx, ch.dy, chart::render(wb, ch, ch.w, ch.h, 1.0)))).collect();
    let mut read = Default::default();
    drawn.extend(sh.slicers.iter().filter_map(|x| here(x.col, x.row).map(|(c, r)| (c, r, x.dx, x.dy, crate::slicer::draw(wb, x, &crate::slicer::view(wb, x, &mut read), 1.0, false).0))));
    for (ci, ri, dx, dy, d) in drawn {
        let ox = xs[ci] + dx * PX * s;
        let oy = ys[ri] + dy * PX * s;
        let k = PX * s;
        let tf = |x: f32, y: f32| (ox + x * k, oy + y * k);
        for path in &d.paths {
            p.prims.push(Prim::Path { d: map_path(&path.d, &tf), fill: path.fill, stroke: path.stroke, width: (path.width * k).max(0.25) });
        }
        let font = fonts::font_for("Calibri", false, false);
        let bold = fonts::font_for("Calibri", true, false);
        for t in &d.texts {
            if t.text.is_empty() {
                continue;
            }
            let fid = if t.bold { bold } else { font };
            let f = fonts::get(fid);
            let size = t.size * k;
            let (bx, by, bw, bh) = (ox + t.x * k, oy + t.y * k, t.w * k, t.h * k);
            let lines = if t.wrap { wrap_lines(&t.text, f, size, bw) } else { vec![t.text.clone()] };
            let lh = (f.ascent(size) + f.descent(size)) * 1.1;
            for (li, line) in lines.iter().enumerate() {
                let tw = f.width(line, size);
                if t.rotate != 0.0 {
                    // rotated about the box centre
                    let (cx, cy) = (bx + bw / 2.0, by + bh / 2.0);
                    let a = t.rotate.to_radians();
                    let start = match t.align {
                        2 => (bw / 2.0 - tw).max(-bw / 2.0),
                        1 => -tw / 2.0,
                        _ => -bw / 2.0,
                    };
                    let off = (f.ascent(size) - f.descent(size)) / 2.0;
                    let (sx, sy) = (cx + start * a.cos() - off * a.sin() * -1.0, cy + start * a.sin() + off * a.cos());
                    p.prims.push(Prim::Text { x: sx, y: sy, text: line.clone(), font: fid, size, color: t.color, underline: false, strike: false, clip: None, rotate: -t.rotate });
                    continue;
                }
                let tx = match t.align {
                    2 => bx + bw - tw,
                    1 => bx + (bw - tw) / 2.0,
                    _ => bx,
                };
                let base = if t.wrap { by + f.ascent(size) + li as f32 * lh } else { by + bh / 2.0 + (f.ascent(size) - f.descent(size)) / 2.0 };
                p.prims.push(Prim::Text { x: tx, y: base, text: line.clone(), font: fid, size, color: t.color, underline: false, strike: false, clip: None, rotate: 0.0 });
            }
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn breaks_and_fit() {
        let mut wb = Workbook::new();
        for r in 0..120 {
            for c in 0..12 {
                wb.set_input(0, r, c, &format!("{}", r * 100 + c));
            }
        }
        // 12 columns of 64px = 576pt wide: more than A4 portrait's printable width
        let pages = layout(&wb, &What::Sheet(0), false);
        assert!(pages.len() >= 6, "{}", pages.len());
        wb.sheets[0].page.fit = FitMode::AllColumns;
        let pages = layout(&wb, &What::Sheet(0), false);
        assert_eq!(pages.len(), 3);
        wb.sheets[0].page.fit = FitMode::OnePage;
        assert_eq!(layout(&wb, &What::Sheet(0), false).len(), 1);
        wb.sheets[0].print_area = Some(Range::new(0, 0, 9, 2));
        wb.sheets[0].page.fit = FitMode::None;
        let pages = layout(&wb, &What::Sheet(0), false);
        assert_eq!(pages.len(), 1);
        let texts: Vec<String> = pages[0].prims.iter().filter_map(|p| if let Prim::Text { text, .. } = p { Some(text.clone()) } else { None }).collect();
        assert!(texts.contains(&"902".to_string()));
        assert!(!texts.contains(&"903".to_string()));
        assert!(texts.contains(&"Page 1 of 1".to_string()));
        let pdf = crate::pdf::write(&pages, "Test");
        assert!(pdf.starts_with(b"%PDF-1.7"));
        assert!(pdf.ends_with(b"%%EOF\n"));
    }
}
