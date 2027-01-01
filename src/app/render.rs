//! Viewport layout and conversion of the visible part of the sheet into UI models.

use super::{App, Drag, Layout, rgb};
use crate::{BorderVM, CellVM, HeaderVM, LineVM, OutlineVM, PaneVM, RectVM, RefBoxVM, State};
use slint::{ComponentHandle, Model, ModelRc, VecModel};
use tabula::address::{MAX_COLS, MAX_ROWS, Range, col_to_letters};
use tabula::value::Value;
use tabula::workbook::*;

/// Map Office fonts to the metric-compatible free fonts embedded in Tabula.
pub fn font_family(name: &str) -> String {
    match name.to_ascii_lowercase().as_str() {
        "calibri" | "aptos" | "aptos narrow" | "calibri light" => "Carlito".into(),
        "cambria" => "Caladea".into(),
        "arial" | "helvetica" => "Liberation Sans".into(),
        "times new roman" => "Liberation Serif".into(),
        "courier new" => "Liberation Mono".into(),
        "arial narrow" => "Liberation Sans".into(),
        "candara" | "corbel" => "Carlito".into(),
        "georgia" | "book antiqua" | "garamond" | "palatino linotype" => "Caladea".into(),
        "verdana" | "tahoma" | "segoe ui" | "trebuchet ms" => "DejaVu Sans".into(),
        "consolas" | "lucida console" => "Liberation Mono".into(),
        _ => name.to_string(),
    }
}

/// Width of text in pixels, measured with the font Tabula draws it in.
pub fn measure(s: &str, font: &str, size_px: f32, bold: bool, italic: bool) -> f32 {
    tabula::fonts::get(tabula::fonts::font_for(font, bold, italic)).width(s, size_px)
}

/// Lines a paragraph takes when word-wrapped into `width` pixels (as the grid draws it).
pub fn wrap_line_count(s: &str, font: &str, size_px: f32, bold: bool, italic: bool, width: f32) -> usize {
    let m = |t: &str| measure(t, font, size_px, bold, italic);
    let mut lines = 1;
    let mut cur = 0.0f32;
    let space = m(" ");
    for word in s.split(' ') {
        let w = m(word);
        if cur > 0.0 && cur + space + w > width {
            lines += 1;
            cur = 0.0;
        }
        if w > width {
            // a word longer than the line is broken across lines
            lines += (w / width).ceil() as usize - 1;
            cur = w % width;
        } else {
            cur += if cur > 0.0 { space + w } else { w };
        }
    }
    lines
}

/// Rough text width estimate (px) for overflow, #### and auto-fit decisions.
pub fn text_width(s: &str, size_px: f32, bold: bool) -> f32 {
    let mut w = 0.0;
    for ch in s.chars() {
        w += match ch {
            '0'..='9' => 0.48,
            'i' | 'j' | 'l' | '\'' | '|' | '!' | '.' | ',' | ':' | ';' => 0.24,
            'f' | 't' | 'r' | 'I' | ' ' | '(' | ')' | '[' | ']' | '-' => 0.32,
            'm' | 'w' | 'M' | 'W' | '@' | '%' => 0.8,
            'A'..='Z' => 0.6,
            c if c.is_ascii() => 0.48,
            _ => 0.7,
        };
    }
    w * size_px * if bold { 1.07 } else { 1.0 }
}

/// Columns or rows of one axis: frozen part and scrolling part, in pane-local coordinates.
pub struct AxisLayout {
    pub frozen: Vec<(u32, f32, f32)>,
    pub scroll: Vec<(u32, f32, f32)>,
    pub fsize: f32,
    pub off: f32,
    pub freeze: u32,
    pub start: u32,
}

#[derive(Clone, Copy, Default)]
pub struct PaneGeom {
    pub x: f32,
    pub y: f32,
    pub w: f32,
    pub h: f32,
    pub ox: f32,
    pub oy: f32,
    pub col_scroll: bool,
    pub row_scroll: bool,
}

pub const SCROLL_ROWS_MIN: u32 = 1000;
pub const SCROLL_COLS_MIN: u32 = 100;

fn rv(show: bool, x: f32, y: f32, w: f32, h: f32) -> RectVM {
    RectVM { show: show && w > 0.0 && h > 0.0, x, y, w, h }
}

/// Excel's dash patterns as small images to repeat along a border, by border number.
pub fn dash_images(vertical: bool) -> ModelRc<slint::Image> {
    // pixels on and off in turn
    let pattern = |style: i32| -> (&'static [u32], u32) {
        match style {
            4 => (&[3, 1], 1),                  // dashed
            5 => (&[2, 2], 1),                  // dotted
            7 => (&[1, 1], 1),                  // hair
            8 => (&[9, 3], 2),                  // medium dashed
            9 => (&[9, 3, 3, 3], 1),            // dash dot
            10 => (&[9, 3, 3, 3], 2),           // medium dash dot
            11 => (&[9, 3, 3, 3, 3, 3], 1),     // dash dot dot
            12 => (&[9, 3, 3, 3, 3, 3], 2),     // medium dash dot dot
            13 => (&[11, 1, 5, 1], 2),          // slanted dash dot
            _ => (&[1], 1),
        }
    };
    let imgs: Vec<slint::Image> = (0..14)
        .map(|st| {
            let (p, t) = pattern(st);
            let len: u32 = p.iter().sum();
            let (w, h) = if vertical { (t, len) } else { (len, t) };
            let mut buf = slint::SharedPixelBuffer::<slint::Rgba8Pixel>::new(w, h);
            let mut on = vec![];
            for (i, n) in p.iter().enumerate() {
                on.extend(std::iter::repeat_n(i % 2 == 0, *n as usize));
            }
            for (i, px) in buf.make_mut_slice().iter_mut().enumerate() {
                let (x, y) = (i as u32 % w, i as u32 / w);
                let (along, across) = if vertical { (y, x) } else { (x, y) };
                // the slanted dashes' second line is a pixel behind the first
                let k = if st == 13 && across == 1 { (along + 1) % len } else { along };
                *px = if on[k as usize] { slint::Rgba8Pixel { r: 0, g: 0, b: 0, a: 255 } } else { slint::Rgba8Pixel { r: 0, g: 0, b: 0, a: 0 } };
            }
            slint::Image::from_rgba8(buf)
        })
        .collect();
    ModelRc::new(VecModel::from(imgs))
}

impl App {
    fn size_of(&self, cols: bool, i: u32) -> f32 {
        let sh = self.wb.sheet();
        (if cols { sh.col_width(i) } else { sh.row_height(i) }) * sh.zoom
    }

    pub fn axis(&self, cols: bool) -> AxisLayout {
        let sh = self.wb.sheet();
        let (freeze, start, off, view, max) = if cols {
            (sh.freeze_cols.min(MAX_COLS), sh.left_col.max(sh.freeze_cols), sh.off_x, self.view_w, MAX_COLS)
        } else {
            (sh.freeze_rows.min(MAX_ROWS), sh.top_row.max(sh.freeze_rows), sh.off_y, self.view_h, MAX_ROWS)
        };
        let mut a = AxisLayout { frozen: vec![], scroll: vec![], fsize: 0.0, off: 0.0, freeze, start, };
        let mut x = 0.0;
        for i in 0..freeze {
            let w = self.size_of(cols, i);
            if w > 0.0 {
                a.frozen.push((i, x, w));
            }
            x += w;
        }
        a.fsize = x;
        a.off = off.clamp(0.0, self.size_of(cols, start).max(0.0));
        let limit = view - a.fsize + a.off + 2.0;
        let mut x = 0.0;
        let mut i = start;
        while i < max && x < limit {
            let w = self.size_of(cols, i);
            if w > 0.0 {
                a.scroll.push((i, x, w));
            }
            x += w;
            i += 1;
        }
        a
    }

    pub fn compute_layout(&self) -> Layout {
        let ca = self.axis(true);
        let ra = self.axis(false);
        let mut l = Layout { frozen_w: ca.fsize, frozen_h: ra.fsize, freeze_cols: ca.freeze, freeze_rows: ra.freeze, ..Default::default() };
        l.cols.extend(ca.frozen.iter().copied());
        l.cols.extend(ca.scroll.iter().map(|(c, x, w)| (*c, ca.fsize + x - ca.off, *w)));
        l.rows.extend(ra.frozen.iter().copied());
        l.rows.extend(ra.scroll.iter().map(|(r, y, h)| (*r, ra.fsize + y - ra.off, *h)));
        l
    }

    /// Pane-local start position of index `i` on an axis (scroll panes: before the content offset).
    fn lpos(&self, cols: bool, scroll: bool, i: u32, limit: f32) -> f32 {
        let sh = self.wb.sheet();
        let freeze = if cols { sh.freeze_cols } else { sh.freeze_rows };
        let max = if cols { MAX_COLS } else { MAX_ROWS };
        if !scroll {
            let mut x = 0.0;
            for k in 0..i.min(freeze) {
                x += self.size_of(cols, k);
            }
            if i > freeze { x + limit } else { x }
        } else {
            let start = if cols { sh.left_col } else { sh.top_row }.max(freeze);
            if i >= start {
                let mut x = 0.0;
                let mut k = start;
                while k < i.min(max) {
                    x += self.size_of(cols, k);
                    if x > limit {
                        return limit + 10.0;
                    }
                    k += 1;
                }
                x
            } else {
                let mut x = 0.0;
                let mut k = start;
                while k > i.max(freeze) {
                    k -= 1;
                    x -= self.size_of(cols, k);
                    if x < -limit {
                        return -limit - 10.0;
                    }
                }
                x
            }
        }
    }

    /// Total size of rows or columns a..b, stopping once it passes `limit`.
    fn run_size(&self, cols: bool, a: u32, b: u32, limit: f32) -> f32 {
        let mut x = 0.0;
        for k in a..b {
            x += self.size_of(cols, k);
            if x > limit {
                break;
            }
        }
        x
    }

    /// The furthest an axis can scroll: the last row or column sits at the edge of the view.
    /// Returns None while the view is still full of rows or columns (the usual case).
    fn scroll_end(&self, cols: bool) -> Option<(u32, f32)> {
        let sh = self.wb.sheet();
        let (freeze, start, off, view, max) = if cols {
            (sh.freeze_cols.min(MAX_COLS), sh.left_col.max(sh.freeze_cols), sh.off_x, self.view_w, MAX_COLS)
        } else {
            (sh.freeze_rows.min(MAX_ROWS), sh.top_row.max(sh.freeze_rows), sh.off_y, self.view_h, MAX_ROWS)
        };
        let room = view - self.run_size(cols, 0, freeze, view);
        if room <= 0.0 || self.run_size(cols, start, max, room + off) >= room + off {
            return None;
        }
        // walk back from the end until the view is full
        let mut acc = 0.0;
        let mut i = max;
        while i > freeze && acc < room {
            i -= 1;
            acc += self.size_of(cols, i);
        }
        Some((i, (acc - room).max(0.0)))
    }

    /// Keeps the view from scrolling past the last row or column. Called before every redraw, so
    /// it also covers zooming out and enlarging the window at the end of the sheet.
    fn clamp_scroll(&mut self) {
        if let Some((i, off)) = self.scroll_end(true) {
            let sh = self.wb.sheet_mut();
            sh.left_col = i;
            sh.off_x = off;
        }
        if let Some((i, off)) = self.scroll_end(false) {
            let sh = self.wb.sheet_mut();
            sh.top_row = i;
            sh.off_y = off;
        }
    }

    /// Local span [a, b] (inclusive indices) on one axis of a pane; None if it doesn't touch the
    /// pane. A range crossing the frozen line keeps its whole size in both panes, each of which
    /// clips it to its own part: a merged cell's text is then drawn once across the two, and a
    /// selection has no edge along the frozen line.
    fn lspan(&self, cols: bool, scroll: bool, a: u32, b: u32, limit: f32) -> Option<(f32, f32)> {
        let sh = self.wb.sheet();
        let freeze = if cols { sh.freeze_cols } else { sh.freeze_rows };
        let max = if cols { MAX_COLS } else { MAX_ROWS };
        let (x1, x2) = if scroll {
            if b < freeze {
                return None;
            }
            let x1 = if a >= freeze { self.lpos(cols, true, a, limit) } else { self.lpos(cols, true, freeze, limit) - self.run_size(cols, a, freeze, limit) };
            (x1, self.end_pos(cols, b, limit).unwrap_or_else(|| self.lpos(cols, true, (b + 1).min(max), limit)))
        } else {
            if a >= freeze {
                return None;
            }
            let x2 = if b < freeze { self.lpos(cols, false, b + 1, limit) } else { self.lpos(cols, false, freeze, limit) + self.run_size(cols, freeze, (b + 1).min(max), limit) };
            (self.lpos(cols, false, a, limit), x2)
        };
        Some((x1.max(-limit - 10.0), x2.min(limit + 10.0)))
    }

    /// For a range reaching the last row or column while the view is nowhere near it: a position
    /// beyond the view, without adding up everything in between.
    fn end_pos(&self, cols: bool, b: u32, limit: f32) -> Option<f32> {
        let sh = self.wb.sheet();
        let (start, max) = if cols { (sh.left_col, MAX_COLS) } else { (sh.top_row, MAX_ROWS) };
        (b + 1 >= max && max - start.min(max) > 5_000).then_some(limit + 10.0)
    }

    pub fn pane_rect(&self, g: &PaneGeom, r: Range) -> RectVM {
        let lim = self.view_w.max(self.view_h) + 400.0;
        match (self.lspan(true, g.col_scroll, r.c1, r.c2, lim), self.lspan(false, g.row_scroll, r.r1, r.r2, lim)) {
            (Some((x1, x2)), Some((y1, y2))) => rv(true, x1, y1, x2 - x1, y2 - y1),
            _ => rv(false, 0.0, 0.0, 0.0, 0.0),
        }
    }

    /// Global (cells-area) position of a cell's top-left corner.
    pub fn gpos(&self, cols: bool, i: u32) -> f32 {
        let sh = self.wb.sheet();
        let lim = self.view_w.max(self.view_h) + 400.0;
        let (freeze, off) = if cols { (sh.freeze_cols, sh.off_x) } else { (sh.freeze_rows, sh.off_y) };
        if i < freeze {
            self.lpos(cols, false, i, lim)
        } else {
            let fs = self.lpos(cols, false, freeze, lim);
            fs + self.lpos(cols, true, i, lim) - off
        }
    }

    pub fn range_rect(&self, _l: &Layout, r: Range) -> (f32, f32, f32, f32) {
        let x1 = self.gpos(true, r.c1);
        let y1 = self.gpos(false, r.r1);
        let x2 = if self.end_pos(true, r.c2, 0.0).is_some() { self.view_w + 4.0 } else { self.gpos(true, (r.c2 + 1).min(MAX_COLS)) };
        let y2 = if self.end_pos(false, r.r2, 0.0).is_some() { self.view_h + 4.0 } else { self.gpos(false, (r.r2 + 1).min(MAX_ROWS)) };
        (x1, y1, (x2 - x1).max(0.0), (y2 - y1).max(0.0))
    }

    pub fn panes(&self, ca: &AxisLayout, ra: &AxisLayout) -> [PaneGeom; 4] {
        let (fw, fh) = (ca.fsize, ra.fsize);
        let (vw, vh) = (self.view_w, self.view_h);
        [
            PaneGeom { x: 0.0, y: 0.0, w: fw, h: fh, ox: 0.0, oy: 0.0, col_scroll: false, row_scroll: false },
            PaneGeom { x: fw, y: 0.0, w: (vw - fw).max(0.0), h: fh, ox: -ca.off, oy: 0.0, col_scroll: true, row_scroll: false },
            PaneGeom { x: 0.0, y: fh, w: fw, h: (vh - fh).max(0.0), ox: 0.0, oy: -ra.off, col_scroll: false, row_scroll: true },
            PaneGeom { x: fw, y: fh, w: (vw - fw).max(0.0), h: (vh - fh).max(0.0), ox: -ca.off, oy: -ra.off, col_scroll: true, row_scroll: true },
        ]
    }

    /// Columns to the left of those a scrolling pane shows, nearest last, in its coordinates.
    fn columns_before(&self, g: &PaneGeom, cols: &[(u32, f32, f32)]) -> Vec<(u32, f32, f32)> {
        let Some(first) = cols.first().filter(|_| g.col_scroll) else { return vec![] };
        let (mut x, mut c, mut out) = (first.1, first.0, vec![]);
        // (as far as any text could reasonably reach)
        while c > 0 && x > -2500.0 && out.len() < 60 {
            c -= 1;
            let w = self.size_of(true, c);
            if w > 0.0 {
                x -= w;
                out.push((c, x, w));
            }
        }
        out.reverse();
        out
    }

    /// Columns to the right of the frozen ones, or of the last one in sight.
    fn columns_after(&self, g: &PaneGeom, cols: &[(u32, f32, f32)]) -> Vec<(u32, f32, f32)> {
        let Some(last) = cols.last() else { return vec![] };
        // (scrolled away, they aren't beside the frozen ones)
        let start = last.0 + 1;
        if !g.col_scroll && self.wb.sheet().left_col > self.wb.sheet().freeze_cols {
            return vec![];
        }
        let (mut x, mut c, mut out) = (last.1 + last.2, start, vec![]);
        while c < MAX_COLS && x < last.1 + last.2 + 1200.0 && out.len() < 30 {
            let w = self.size_of(true, c);
            if w > 0.0 {
                out.push((c, x, w));
                x += w;
            }
            c += 1;
        }
        out
    }

    #[allow(clippy::too_many_arguments)]
    fn build_cells(
        &self,
        rows: &[(u32, f32, f32)],
        cols: &[(u32, f32, f32)],
        g: &PaneGeom,
        cf: &std::collections::HashMap<(u32, u32), tabula::condfmt::CfResult>,
        looks: &tabula::tables::Looks,
    ) -> Vec<CellVM> {
        let si = self.wb.active;
        let sh = self.wb.sheet();
        let has_pivots = !sh.pivots.is_empty();
        let z = sh.zoom;
        let mut out: Vec<CellVM> = Vec::with_capacity(256);
        let mut rendered_merges: Vec<Range> = Vec::new();
        // columns beside this pane, out of its sight: text in them can run on into it, across the
        // line where panes are frozen or from under the edge
        let (own, left) = (cols.len(), self.columns_before(g, cols));
        let shown = left.len()..left.len() + own;
        let cols: Vec<(u32, f32, f32)> = left.into_iter().chain(cols.iter().copied()).chain(self.columns_after(g, cols)).collect();
        for (r, y, h) in rows {
            let r = *r;
            let wide = |i: usize| !sh.is_blank_at(r, cols[i].0) || sh.merge_at(r, cols[i].0).is_some();
            // only the nearest one with something in it can reach
            let from_left = if own > 0 && !wide(shown.start) { (0..shown.start).rev().find(|i| wide(*i)) } else { None };
            let from_right = if own > 0 && !wide(shown.end - 1) { (shown.end..cols.len()).find(|i| wide(*i)) } else { None };
            let row_has_style = sh.row_styles.contains_key(&r);
            for (ci, (c, x, w)) in cols.iter().enumerate() {
                let c = *c;
                let away = !shown.contains(&ci);
                if away && (Some(ci) != from_left && Some(ci) != from_right || sh.merge_at(r, c).is_some()) {
                    continue;
                }
                let mut x = *x;
                let mut y = *y;
                let mut w = *w;
                let mut h = *h;
                let mut rr = r;
                let mut cc = c;
                if let Some(m) = sh.merge_at(r, c) {
                    if rendered_merges.contains(&m) {
                        continue;
                    }
                    rendered_merges.push(m);
                    let mr = self.pane_rect(g, m);
                    x = mr.x;
                    y = mr.y;
                    w = mr.w;
                    h = mr.h;
                    rr = m.r1;
                    cc = m.c1;
                }
                let cell = sh.get(rr, cc);
                // offered by Flash Fill
                let offer = self.flash_at(rr, cc);
                let spill = sh.is_spill_target(rr, cc);
                let cfr = cf.get(&(rr, cc));
                let af = sh.filter_button(rr, cc);
                let arrow = if has_pivots { self.pivot_arrow(rr, cc) } else { None };
                let filter_btn = af.is_some() || arrow.is_some();
                let in_table = looks.covers(rr, cc);
                if cell.is_none() && offer.is_none() && !spill && cfr.is_none() && !row_has_style && !sh.col_styles.contains_key(&cc) && !filter_btn && !in_table {
                    continue;
                }
                let sid = sh.style_id(rr, cc);
                let style = looks.style(rr, cc, self.wb.style(sid));
                let style = &*style;
                let value = sh.value(rr, cc);
                if value.is_empty() && offer.is_none() && sid == 0 && cfr.is_none() && !filter_btn && !in_table {
                    continue;
                }
                let mut f = if self.show_formulas && cell.and_then(|c| c.formula.as_ref()).is_some() && !(sh.protected() && style.hidden) {
                    tabula::numfmt::Formatted { text: format!("={}", cell.unwrap().formula.as_ref().unwrap()), ..Default::default() }
                } else {
                    match cfr.and_then(|c| c.num_fmt.as_ref()) {
                        Some(n) => tabula::numfmt::format_value(&value, n),
                        None => self.wb.display(si, rr, cc),
                    }
                };
                if cfr.map(|c| c.hide_value).unwrap_or(false) {
                    f.text.clear();
                    f.fill_at = None;
                }
                if let Some(t) = offer {
                    f.text = t.to_string();
                }
                let size_px = style.font_size as f32 / 10.0 * 96.0 / 72.0 * z;
                let bold = style.bold || cfr.map(|c| c.bold).unwrap_or(false);
                let is_num = matches!(value, Value::Number(_));
                // alignment
                let align = if f.fill_at.is_some() { 0 } else { match style.h_align {
                    HAlign::Left => 0,
                    HAlign::Center | HAlign::CenterAcross => 1,
                    HAlign::Right => 2,
                    _ => match value {
                        Value::Number(_) if !self.show_formulas || cell.and_then(|c| c.formula.as_ref()).is_none() => 2,
                        Value::Bool(_) | Value::Error(_) => 1,
                        _ => 0,
                    },
                } };
                let valign = match style.v_align {
                    VAlign::Top => 0,
                    VAlign::Center => 1,
                    VAlign::Bottom => 2,
                };
                // #### for numbers too wide
                let (mut text, mut text2) = (f.text.clone(), String::new());
                if let Some(pos) = f.fill_at.take() {
                    text2 = text[pos..].to_string();
                    text = text[..pos].to_string();
                }
                let avail = w - 3.0 - style.indent as f32 * 9.0 * z;
                let general = style.num_fmt.eq_ignore_ascii_case("general");
                let num_width = |t: &str| measure(t, &style.font_name, size_px, bold, style.italic);
                if is_num && !style.wrap && style.rotation == 0 && f.fill_at.is_none() && !self.show_formulas && {
                    // (measured only when it's near: most numbers fit easily)
                    let all = format!("{}{}", text, text2);
                    text_width(&all, size_px, bold) * 1.3 > avail && num_width(&all) > avail + if general { 0.0 } else { 2.0 }
                } {
                    // General format shrinks precision first
                    if general {
                        if let Value::Number(n) = value {
                            let mut dec = 10i32;
                            let mut t = text.clone();
                            while dec >= 0 && num_width(&t) > avail {
                                t = trim_float(n, dec as usize);
                                dec -= 1;
                            }
                            // then a large (or tiny) one goes to powers of ten, as in Excel
                            if num_width(&t) > avail && n != 0.0 {
                                t = (0..=5).rev().map(|k| powers(n, k)).find(|s| num_width(s) <= avail).unwrap_or(t);
                            }
                            if num_width(&t) > avail {
                                t = "#".repeat(((avail / (0.48 * size_px)).floor() as usize).max(1));
                            }
                            text = t;
                        }
                    } else {
                        text = "#".repeat(((avail / (0.48 * size_px)).floor() as usize).max(1));
                        text2.clear();
                    }
                }
                // overflow of text into empty neighbours
                let mut tx = 0.0;
                let mut tw = w;
                if !style.wrap && !is_num && style.rotation == 0 && sh.merge_at(rr, cc).is_none() && !text.is_empty() {
                    let need = text_width(&text, size_px, bold) + 8.0;
                    if need > w {
                        if align == 0 || align == 1 {
                            let mut j = ci + 1;
                            while tw < need && j < cols.len() {
                                let nc = cols[j].0;
                                if !sh.is_blank_at(rr, nc) || sh.merge_at(rr, nc).is_some() {
                                    break;
                                }
                                tw += cols[j].2;
                                j += 1;
                            }
                        }
                        if align == 2 || align == 1 {
                            let mut j = ci as i64 - 1;
                            while tw < need && j >= 0 {
                                let pc = cols[j as usize].0;
                                if !sh.is_blank_at(rr, pc) {
                                    break;
                                }
                                tx -= cols[j as usize].2;
                                tw += cols[j as usize].2;
                                j -= 1;
                            }
                        }
                    }
                }
                // centred across the blank cells after it that are set to that too
                if style.h_align == HAlign::CenterAcross && !style.wrap && !is_num && style.rotation == 0 && !text.is_empty() {
                    let mut wide = w;
                    for (nc, _, nw) in &cols[ci + 1..] {
                        if !sh.is_blank_at(rr, *nc) || self.wb.style(sh.style_id(rr, *nc)).h_align != HAlign::CenterAcross {
                            break;
                        }
                        wide += nw;
                    }
                    if wide > w {
                        (tx, tw) = (0.0, wide);
                    }
                }
                // from out of sight, only what runs on into view
                if away && !(tx < 0.0 || tw > w) {
                    continue;
                }
                // indent
                let ind = style.indent as f32 * 9.0 * z;
                if ind > 0.0 {
                    if align == 0 {
                        tx += ind;
                        tw -= ind;
                    } else if align == 2 {
                        tw -= ind;
                    }
                }
                let fill = cfr.and_then(|c| c.fill).or(style.fill);
                // automatic text follows the theme; on a dark sheet black text (often set
                // explicitly) shows light, and text on a fill contrasts with it
                let sc = self.sheet_colours;
                let font_color = match cfr.and_then(|c| c.font_color).or(f.color).or(style.font_color) {
                    Some(c) if !sc.dark || (c != 0 && fill.is_some()) => c,
                    // dark blue headings and the like would be lost on a dark sheet
                    Some(c) if c != 0 => super::settings::lift(c),
                    _ => match fill {
                        Some(fl) if sc.dark => super::settings::contrast_text(fl),
                        _ => sc.text,
                    },
                };
                let font_color = if offer.is_some() { if sc.dark { 0x9A9AA6 } else { 0x808080 } } else { font_color };
                let filter_active = af.is_some_and(|a| a.filters.contains_key(&cc)) || arrow.is_some_and(|a| a.1);
                let uw = text_width(&text, size_px, bold).min(tw - 6.0).max(0.0);
                // turned text: its box, centred where the turned box has to go
                let turned = if style.rotation == 0 || text.is_empty() {
                    (0.0, 0.0, 0.0, 0.0, 0.0)
                } else {
                    let line = size_px * 1.22;
                    if style.rotation == 270 {
                        text = text.chars().map(|c| c.to_string()).collect::<Vec<_>>().join("\n");
                    }
                    let n = text.split('\n').count() as f32;
                    let ang = if style.rotation == 270 { 0.0 } else { -(style.rotation as f32) };
                    let long = text.split('\n').map(|l| measure(l, &style.font_name, size_px, bold, style.italic)).fold(0.0, f32::max) + 4.0;
                    let (mut rw, mut rh) = (long, n * line);
                    if style.wrap && ang.abs() == 90.0 && rw > h - 4.0 && h > 20.0 {
                        rw = h - 4.0;
                        rh = text.split('\n').map(|l| wrap_line_count(l, &style.font_name, size_px, bold, style.italic, rw) as f32).sum::<f32>() * line;
                    }
                    let (sin, cos) = (ang.to_radians().sin().abs(), ang.to_radians().cos().abs());
                    let (bw, bh) = (rw * cos + rh * sin, rw * sin + rh * cos);
                    let cx = match style.h_align {
                        HAlign::Center | HAlign::CenterAcross => w / 2.0,
                        HAlign::Right => w - 3.0 - bw / 2.0,
                        HAlign::General if is_num => w - 3.0 - bw / 2.0,
                        _ => 3.0 + bw / 2.0,
                    };
                    let cy = match valign {
                        0 => 1.0 + bh / 2.0,
                        1 => h / 2.0,
                        _ => h - 2.0 - bh / 2.0,
                    };
                    // (a stacked text isn't turned, but still drawn by the turned text element)
                    (if ang == 0.0 { 360.0 } else { ang }, cx - rw / 2.0, cy - rh / 2.0, rw, rh)
                };
                // the button that expands or collapses a PivotTable's group
                let expand = if has_pivots { self.pivot_toggle(rr, cc).filter(|(i, _)| self.wb.sheet().pivots[*i].buttons).map_or(0, |(_, t)| if t.collapsed { 2 } else { 1 }) } else { 0 };
                let expand_at = tx + 1.0 * z;
                let room = if has_pivots && align == 0 { self.pivot_button_room(rr, cc) * z } else { 0.0 };
                if room > 0.0 {
                    tx += room;
                    tw = (tw - room).max(0.0);
                }
                let icon = cfr.and_then(|c| c.icon).filter(|_| !away);
                let bar = cfr.and_then(|c| c.bar.as_ref()).filter(|_| !away);
                out.push(CellVM {
                    expand,
                    expand_at,
                    x,
                    y,
                    w,
                    h,
                    tx,
                    tw,
                    text: text.into(),
                    text2: text2.into(),
                    align,
                    valign,
                    color: rgb(font_color),
                    bg: rgb(fill.unwrap_or(sc.bg)),
                    has_bg: fill.is_some() && !away,
                    bold,
                    italic: style.italic || cfr.map(|c| c.italic).unwrap_or(false),
                    underline: match cfr.map(|c| c.underline).filter(|u| *u != Underline::None).unwrap_or(style.underline) {
                        Underline::None => 0,
                        Underline::Single | Underline::SingleAccounting => 1,
                        _ => 2,
                    },
                    strike: style.strike || cfr.map(|c| c.strike).unwrap_or(false),
                    size: size_px,
                    family: font_family(&style.font_name).into(),
                    wrap: style.wrap,
                    icon: icon.map(|i| i.under.as_str()).unwrap_or_default().into(),
                    icon_color: rgb(icon.map_or(0, |i| i.under_color)),
                    icon2: icon.map(|i| i.over.as_str()).unwrap_or_default().into(),
                    icon2_color: rgb(icon.map_or(0, |i| i.over_color)),
                    rot: turned.0,
                    rx: turned.1,
                    ry: turned.2,
                    rw: turned.3,
                    rh: turned.4,
                    bar: bar.map_or(0.0, |b| b.to - b.from),
                    bar_x: bar.map_or(0.0, |b| b.from),
                    bar_color: rgb(bar.map_or(0, |b| b.color)),
                    bar_solid: bar.is_some_and(|b| !b.gradient),
                    bar_left: bar.is_some_and(|b| b.left),
                    bar_border: bar.and_then(|b| b.border).map_or(slint::Color::from_argb_u8(0, 0, 0, 0), rgb),
                    axis: bar.and_then(|b| b.axis).map_or(-1.0, |a| a.0),
                    axis_color: rgb(bar.and_then(|b| b.axis).map_or(0, |a| if sc.dark && a.1 == 0 { 0xB0B0B0 } else { a.1 })),
                    filter_btn: filter_btn && !away,
                    filter_active,
                    uw,
                    row: rr as i32,
                    col: cc as i32,
                });
            }
        }
        // text that runs on over its neighbours goes on top of them: they may have a fill
        out.sort_by_key(|c| c.tx < 0.0 || c.tx + c.tw > c.w + 0.5);
        out
    }

    /// The borders of a pane's cells. Two cells share the edge between them, so it's drawn once,
    /// in the heavier of their two borders, where Excel draws it: a thin line on the gridline
    /// itself, a medium one on it and the pixel before, a thick or double one across all three.
    fn build_borders(&self, rows: &[(u32, f32, f32)], cols: &[(u32, f32, f32)], cf: &std::collections::HashMap<(u32, u32), tabula::condfmt::CfResult>, looks: &tabula::tables::Looks) -> Vec<BorderVM> {
        let sh = self.wb.sheet();
        let (Some(last_r), Some(last_c)) = (rows.last(), cols.last()) else { return vec![] };
        // the row and column after the last ones (skipping hidden ones), whose borders may share
        // the last edge
        let after = |i: u32, max: u32, hidden: &dyn Fn(u32) -> bool| (i + 1..max.min(i + 2000)).find(|k| !hidden(*k));
        let rs: Vec<u32> = rows.iter().map(|r| r.0).chain(after(last_r.0, MAX_ROWS, &|k| sh.row_height(k) <= 0.0)).collect();
        let cs: Vec<u32> = cols.iter().map(|c| c.0).chain(after(last_c.0, MAX_COLS, &|k| sh.col_width(k) <= 0.0)).collect();
        // each cell's borders (left, right, top, bottom) and the merged cell it's in
        let none = [Border::default(); 4];
        let mut any = false;
        let mut info: Vec<([Border; 4], Option<Range>)> = Vec::with_capacity(rs.len() * cs.len());
        for r in &rs {
            for c in &cs {
                let mut b = none;
                let sid = sh.style_id(*r, *c);
                if sid != 0 || looks.covers(*r, *c) {
                    let st = looks.style(*r, *c, self.wb.style(sid));
                    b = [st.left, st.right, st.top, st.bottom];
                }
                if let Some(x) = cf.get(&(*r, *c)) {
                    for (a, n) in b.iter_mut().zip(x.borders) {
                        if n.style != BorderStyle::None {
                            *a = n;
                        }
                    }
                }
                let has = b != none;
                any |= has;
                info.push((b, None));
            }
        }
        if !any {
            return vec![];
        }
        if !sh.merges.is_empty() {
            for (i, r) in rs.iter().enumerate() {
                for (j, c) in cs.iter().enumerate() {
                    info[i * cs.len() + j].1 = sh.merge_at(*r, *c);
                }
            }
        }
        let at = |i: usize, j: usize| info.get(i * cs.len() + j).filter(|_| j < cs.len());
        let edge = |a: Option<&([Border; 4], Option<Range>)>, b: Option<&([Border; 4], Option<Range>)>, first: usize, second: usize| -> Border {
            if let (Some(a), Some(b)) = (a, b) {
                if a.1.is_some() && a.1 == b.1 {
                    return Border::default(); // inside a merged cell
                }
            }
            let (x, y) = (a.map(|a| a.0[first]).unwrap_or_default(), b.map(|b| b.0[second]).unwrap_or_default());
            if y.style.weight() > x.style.weight() { y } else { x }
        };
        let dark = self.sheet_colours.dark;
        let mut out: Vec<BorderVM> = vec![];
        // one line along `pos` for each run of cells with the same border
        let mut run = |vertical: bool, pos: f32, edges: &mut dyn Iterator<Item = (Border, f32, f32)>| {
            let mut push = |b: Border, from: f32, to: f32| {
                let t = b.style.width();
                let lead = if t > 1.0 { 2.0 } else { 1.0 };
                let tail = if t > 2.0 { 1.0 } else { 0.0 };
                let p = (pos - if t > 1.0 { 2.0 } else { 1.0 }).max(0.0);
                let (a, z) = ((from - lead).max(0.0), to + tail);
                let color = rgb(if dark && b.color == 0 { 0xC8C8CC } else { b.color });
                let style = super::dialogs::border_idx(&b);
                out.push(if vertical { BorderVM { x: p, y: a, w: t, h: z - a, style, vertical, color } } else { BorderVM { x: a, y: p, w: z - a, h: t, style, vertical, color } });
            };
            let mut cur: Option<(Border, f32, f32)> = None;
            for (b, from, to) in edges {
                match &mut cur {
                    Some(c) if c.0 == b && (c.2 - from).abs() < 0.6 => c.2 = to,
                    _ => {
                        if let Some(c) = cur.take().filter(|c| c.0.style != BorderStyle::None) {
                            push(c.0, c.1, c.2);
                        }
                        cur = Some((b, from, to));
                    }
                }
            }
            if let Some(c) = cur.filter(|c| c.0.style != BorderStyle::None) {
                push(c.0, c.1, c.2);
            }
        };
        const LEFT: usize = 0;
        const RIGHT: usize = 1;
        const TOP: usize = 2;
        const BOTTOM: usize = 3;
        if rs[0] == 0 {
            run(false, 0.0, &mut cols.iter().enumerate().map(|(j, c)| (edge(None, at(0, j), BOTTOM, TOP), c.1, c.1 + c.2)));
        }
        for (i, r) in rows.iter().enumerate() {
            run(false, (r.1 + r.2).round(), &mut cols.iter().enumerate().map(|(j, c)| (edge(at(i, j), at(i + 1, j), BOTTOM, TOP), c.1.round(), (c.1 + c.2).round())));
        }
        if cs[0] == 0 {
            run(true, 0.0, &mut rows.iter().enumerate().map(|(i, r)| (edge(None, at(i, 0), RIGHT, LEFT), r.1, r.1 + r.2)));
        }
        for (j, c) in cols.iter().enumerate() {
            run(true, (c.1 + c.2).round(), &mut rows.iter().enumerate().map(|(i, r)| (edge(at(i, j), at(i, j + 1), RIGHT, LEFT), r.1.round(), (r.1 + r.2).round())));
        }
        out
    }

    pub fn render_grid(&mut self) {
        self.clamp_scroll();
        self.update_formula_highlight();
        self.compute_ref_boxes();
        let l = self.compute_layout();
        self.render_validation_hints(&l);
        self.render_error_help(&l);
        let ui = self.ui();
        let st = ui.global::<State>();
        let si = self.wb.active;
        let ca = self.axis(true);
        let ra = self.axis(false);
        let sh = self.wb.sheet();
        let sel = self.sel();
        let geoms = self.panes(&ca, &ra);

        // headers (frozen part + scrolling part)
        let filter_rng: Vec<Range> = sh.filters().filter(|a| !a.filters.is_empty()).map(|a| a.range).collect();
        let areas = self.sel_areas();
        let colh = |v: &[(u32, f32, f32)]| -> Vec<HeaderVM> {
            v.iter().map(|(c, x, w)| HeaderVM { pos: *x, size: *w, label: col_to_letters(*c).into(), selected: areas.iter().any(|a| *c >= a.c1 && *c <= a.c2), index: *c as i32, filtered: false }).collect()
        };
        let rowh = |v: &[(u32, f32, f32)]| -> Vec<HeaderVM> {
            v.iter()
                .map(|(r, y, h)| HeaderVM {
                    pos: *y,
                    size: *h,
                    label: (r + 1).to_string().into(),
                    selected: areas.iter().any(|a| *r >= a.r1 && *r <= a.r2),
                    index: *r as i32,
                    filtered: filter_rng.iter().any(|f| *r > f.r1 && *r <= f.r2),
                })
                .collect()
        };
        let max_row_label = l.rows.iter().map(|r| r.0 + 1).max().unwrap_or(1);
        let digits = max_row_label.to_string().len().max(3) as f32;
        st.set_row_header_w(digits * 8.0 + 14.0);
        st.set_col_header_h(22.0);
        sync(&self.models.colh_f, colh(&ca.frozen));
        sync(&self.models.colh_s, colh(&ca.scroll));
        sync(&self.models.rowh_f, rowh(&ra.frozen));
        sync(&self.models.rowh_s, rowh(&ra.scroll));
        st.set_frozen_w(ca.fsize);
        st.set_frozen_h(ra.fsize);
        st.set_hdr_off_x(-ca.off);
        st.set_hdr_off_y(-ra.off);

        // conditional formatting for the visible area
        let vis = match (l.rows.first(), l.rows.last(), l.cols.first(), l.cols.last()) {
            (Some(r1), Some(r2), Some(c1), Some(c2)) => Range::new(r1.0.min(r2.0), c1.0.min(c2.0), r1.0.max(r2.0), c1.0.max(c2.0)),
            _ => Range::cell(0, 0),
        };
        let cf = tabula::condfmt::evaluate(&self.wb, si, vis);
        let looks = tabula::tables::Looks::new(&self.wb, si);

        let (cr, cc) = sh.cursor;
        let act = sh.merge_at(cr, cc).unwrap_or(Range::cell(cr, cc));
        let multi = sel.rows() > 1 || sel.cols() > 1;
        let merged_single = sh.merge_at(sel.r1, sel.c1).map(|m| m == sel).unwrap_or(false);
        let show_sel = multi && !merged_single;
        let handle_range = if show_sel { sel } else { act };
        let full = sel.is_full_cols() || sel.is_full_rows();
        let mut sel_box: Option<(f32, f32, f32, f32)> = None;
        let mut handle_at: Option<(f32, f32)> = None;
        let focus = self.focus_shows();
        st.set_focus_on(self.settings.focus_cell);
        st.set_focus_tint(self.focus_tint());
        for (i, g) in geoms.iter().enumerate() {
            let rows: &[(u32, f32, f32)] = if g.row_scroll { &ra.scroll } else { &ra.frozen };
            let cols: &[(u32, f32, f32)] = if g.col_scroll { &ca.scroll } else { &ca.frozen };
            let show = g.w > 0.0 && g.h > 0.0;
            let cells = if show { self.build_cells(rows, cols, g, &cf, &looks) } else { vec![] };
            sync(&self.models.cells[i], cells);
            sync(&self.models.borders[i], if show { self.build_borders(rows, cols, &cf, &looks) } else { vec![] });
            let cw = cols.last().map(|c| c.1 + c.2).unwrap_or(0.0);
            let chh = rows.last().map(|r| r.1 + r.2).unwrap_or(0.0);
            sync(&self.models.vl[i], cols.iter().map(|(_, x, w)| LineVM { pos: x + w - 1.0, len: chh, thick: false }).collect());
            sync(&self.models.hl[i], rows.iter().map(|(_, y, h)| LineVM { pos: y + h - 1.0, len: cw, thick: false }).collect());
            let selr = if show_sel { self.pane_rect(g, sel) } else { rv(false, 0.0, 0.0, 0.0, 0.0) };
            let extra: Vec<RectVM> = if show { sh.sel_more.iter().map(|a| self.pane_rect(g, *a)).filter(|r| r.show).collect() } else { vec![] };
            let marks: Vec<RectVM> = if show {
                sh.comments
                    .keys()
                    .map(|(r, c)| {
                        let rg = sh.merges.iter().find(|m| m.r1 == *r && m.c1 == *c).copied().unwrap_or(Range::cell(*r, *c));
                        self.pane_rect(g, rg)
                    })
                    .filter(|r| r.show)
                    .map(|mut r| {
                        r.x += r.w;
                        r
                    })
                    .collect()
            } else {
                vec![]
            };
            let refs: Vec<RefBoxVM> = if show {
                self.ref_boxes
                    .iter()
                    .filter_map(|b| {
                        let rr = self.pane_rect(g, b.range);
                        rr.show.then(|| RefBoxVM { x: rr.x, y: rr.y, w: rr.w, h: rr.h, color: super::rgb(b.colour.unwrap_or(match b.which { 0 => 0x16A34A, 1 => 0x7030A0, _ => 0x2F64D8 })), handle: b.colour.is_none(), tint: b.tint })
                    })
                    .collect()
            } else {
                vec![]
            };
            let actr = if !show_sel { self.pane_rect(g, act) } else { rv(false, 0.0, 0.0, 0.0, 0.0) };
            let mqr = match (&self.clip, self.marquee) {
                (Some(clip), true) if clip.src_sheet == si => self.pane_rect(g, clip.range),
                _ => rv(false, 0.0, 0.0, 0.0, 0.0),
            };
            let ghost = match self.ghost {
                Some(gr) => self.pane_rect(g, gr),
                None => rv(false, 0.0, 0.0, 0.0, 0.0),
            };
            // fill handle in the pane holding the bottom-right corner
            let in_pane = (handle_range.r2 >= ra.freeze) == g.row_scroll && (handle_range.c2 >= ca.freeze) == g.col_scroll;
            let hr = self.pane_rect(g, handle_range);
            let handle = if in_pane && hr.show && !full && self.edit.is_none() && sh.sel_more.is_empty() { rv(true, hr.x + hr.w - 4.0, hr.y + hr.h - 4.0, 7.0, 7.0) } else { rv(false, 0.0, 0.0, 0.0, 0.0) };
            if handle.show {
                handle_at = Some((g.x + g.ox + hr.x + hr.w, g.y + g.oy + hr.y + hr.h));
            }
            let bx = if show_sel { selr.clone() } else { actr.clone() };
            if bx.show && show {
                let (gx1, gy1) = ((g.x + g.ox + bx.x).max(g.x), (g.y + g.oy + bx.y).max(g.y));
                let (gx2, gy2) = ((g.x + g.ox + bx.x + bx.w).min(g.x + g.w), (g.y + g.oy + bx.y + bx.h).min(g.y + g.h));
                if gx2 > gx1 && gy2 > gy1 {
                    sel_box = Some(match sel_box {
                        None => (gx1, gy1, gx2, gy2),
                        Some((a, b, c, d)) => (a.min(gx1), b.min(gy1), c.max(gx2), d.max(gy2)),
                    });
                }
            }
            // Focus Cell: along the row and the column, leaving out the cell itself
            let bands: Vec<RectVM> = if show && focus {
                let mut v = vec![];
                if act.c1 > 0 {
                    v.push(Range::new(act.r1, 0, act.r2, act.c1 - 1));
                }
                if act.c2 + 1 < MAX_COLS {
                    v.push(Range::new(act.r1, act.c2 + 1, act.r2, MAX_COLS - 1));
                }
                if act.r1 > 0 {
                    v.push(Range::new(0, act.c1, act.r1 - 1, act.c2));
                }
                if act.r2 + 1 < MAX_ROWS {
                    v.push(Range::new(act.r2 + 1, act.c1, MAX_ROWS - 1, act.c2));
                }
                v.into_iter().map(|a| self.pane_rect(g, a)).filter(|r| r.show).collect()
            } else {
                vec![]
            };
            let pvm = PaneVM {
                bands: ModelRc::new(VecModel::from(bands)),
                show,
                x: g.x,
                y: g.y,
                w: g.w,
                h: g.h,
                ox: g.ox,
                oy: g.oy,
                cw: cw.max(g.w + 400.0),
                ch: chh.max(g.h + 400.0),
                sel: selr,
                act: actr,
                mq: mqr,
                ghost,
                handle,
                extra: ModelRc::new(VecModel::from(extra)),
                marks: ModelRc::new(VecModel::from(marks)),
                refs: ModelRc::new(VecModel::from(refs)),
                vlines: ModelRc::from(self.models.vl[i].clone()),
                hlines: ModelRc::from(self.models.hl[i].clone()),
                borders: ModelRc::from(self.models.borders[i].clone()),
            };
            match i {
                0 => st.set_pane0(pvm),
                1 => st.set_pane1(pvm),
                2 => st.set_pane2(pvm),
                _ => st.set_pane3(pvm),
            }
        }
        self.sel_box = if full { None } else { sel_box };
        self.handle_at = handle_at;
        st.set_freeze_show_x(sh.freeze_cols > 0);
        st.set_freeze_show_y(sh.freeze_rows > 0);
        st.set_drag_tip(self.drag_tip().into());
        st.set_drag_kind(match self.drag {
            Drag::Move { .. } => 2,
            Drag::Fill { .. } => 3,
            _ => 0,
        });

        // editor position (global)
        if let Some(e) = &self.edit {
            if !e.in_bar {
                let er = sh.merge_at(e.r, e.c).unwrap_or(Range::cell(e.r, e.c));
                let (ex, ey, ew, eh) = self.range_rect(&l, er);
                st.set_edit_x(ex);
                st.set_edit_y(ey);
                st.set_edit_w(ew.max(40.0));
                st.set_edit_h(eh.max(18.0));
                let style = self.wb.style(sh.style_id(e.r, e.c));
                st.set_edit_family(font_family(&style.font_name).into());
                st.set_edit_size(style.font_size as f32 / 10.0 * 96.0 / 72.0 * sh.zoom);
                st.set_edit_bold(style.bold);
                st.set_edit_italic(style.italic);
            }
        }
        self.update_scrollbars(&ca, &ra);
        self.render_outline(&l, &st);
        self.layout = l;
        self.render_page_breaks();
        self.render_charts();
        self.render_slicers();
        self.render_notes();
    }

    /// Scrollbars cover a standard working area (1000 rows x 100 columns) or the data, whichever
    /// is larger, so the thumb can always be dragged to the end.
    pub fn update_scrollbars(&self, ca: &AxisLayout, ra: &AxisLayout) {
        let ui = self.ui();
        let st = ui.global::<State>();
        let sh = self.wb.sheet();
        let (ur, uc) = sh.used_extent();
        let vis_rows = ra.scroll.iter().filter(|r| r.1 + r.2 <= self.view_h - ra.fsize + ra.off).count().max(1) as f32;
        let vis_cols = ca.scroll.iter().filter(|c| c.1 + c.2 <= self.view_w - ca.fsize + ca.off).count().max(1) as f32;
        let top = sh.top_row.max(sh.freeze_rows) as f32 + if sh.row_height(ra.start) > 0.0 { ra.off / (sh.row_height(ra.start) * sh.zoom) } else { 0.0 };
        let left = sh.left_col.max(sh.freeze_cols) as f32 + if sh.col_width(ca.start) > 0.0 { ca.off / (sh.col_width(ca.start) * sh.zoom) } else { 0.0 };
        let rows_extent = SCROLL_ROWS_MIN.max(ur + 20).min(MAX_ROWS) as f32;
        let cols_extent = SCROLL_COLS_MIN.max(uc + 5).min(MAX_COLS) as f32;
        st.set_vs_page(vis_rows);
        st.set_vs_value(top);
        st.set_vs_max((rows_extent - vis_rows).max(top).max(1.0));
        st.set_hs_page(vis_cols);
        st.set_hs_value(left);
        st.set_hs_max((cols_extent - vis_cols).max(left).max(1.0));
    }

    /// Cheap update used while scrolling within the current top row/left column.
    pub fn refresh_offsets(&mut self) {
        let was = (self.wb.sheet().top_row, self.wb.sheet().left_col);
        self.clamp_scroll();
        if was != (self.wb.sheet().top_row, self.wb.sheet().left_col) {
            // stopping at the end of the sheet brought other rows or columns into view
            self.refresh();
            return;
        }
        let ca = self.axis(true);
        let ra = self.axis(false);
        let geoms = self.panes(&ca, &ra);
        let ui = self.ui();
        let st = ui.global::<State>();
        let ps = [st.get_pane0(), st.get_pane1(), st.get_pane2(), st.get_pane3()];
        for (i, (mut p, g)) in ps.into_iter().zip(geoms.iter()).enumerate() {
            p.ox = g.ox;
            p.oy = g.oy;
            match i {
                0 => st.set_pane0(p),
                1 => st.set_pane1(p),
                2 => st.set_pane2(p),
                _ => st.set_pane3(p),
            }
        }
        st.set_hdr_off_x(-ca.off);
        st.set_hdr_off_y(-ra.off);
        let l = self.compute_layout();
        self.update_scrollbars(&ca, &ra);
        self.render_outline(&l, &st);
        if self.edit.as_ref().map(|e| !e.in_bar).unwrap_or(false) {
            let e = self.edit.clone().unwrap();
            let er = self.wb.sheet().merge_at(e.r, e.c).unwrap_or(Range::cell(e.r, e.c));
            let (ex, ey, _, _) = self.range_rect(&l, er);
            st.set_edit_x(ex);
            st.set_edit_y(ey);
        }
        self.layout = l;
        // selection box for hover tests moves with the content
        self.render_grid_boxes_only();
        self.render_page_breaks();
        self.render_charts();
        self.render_slicers();
        self.render_notes();
    }

    fn render_grid_boxes_only(&mut self) {
        // recompute sel_box/handle_at cheaply via a full pass of rect math (no cell rebuild)
        let ca = self.axis(true);
        let ra = self.axis(false);
        let geoms = self.panes(&ca, &ra);
        let sh = self.wb.sheet();
        let sel = self.sel();
        let (cr, cc) = sh.cursor;
        let act = sh.merge_at(cr, cc).unwrap_or(Range::cell(cr, cc));
        let show_sel = (sel.rows() > 1 || sel.cols() > 1) && sh.merge_at(sel.r1, sel.c1).map(|m| m != sel).unwrap_or(true);
        let hrng = if show_sel { sel } else { act };
        let mut sel_box: Option<(f32, f32, f32, f32)> = None;
        let mut handle_at = None;
        for g in geoms.iter() {
            if g.w <= 0.0 || g.h <= 0.0 {
                continue;
            }
            let bx = self.pane_rect(g, hrng);
            if !bx.show {
                continue;
            }
            if (hrng.r2 >= ra.freeze) == g.row_scroll && (hrng.c2 >= ca.freeze) == g.col_scroll {
                handle_at = Some((g.x + g.ox + bx.x + bx.w, g.y + g.oy + bx.y + bx.h));
            }
            let (gx1, gy1) = ((g.x + g.ox + bx.x).max(g.x), (g.y + g.oy + bx.y).max(g.y));
            let (gx2, gy2) = ((g.x + g.ox + bx.x + bx.w).min(g.x + g.w), (g.y + g.oy + bx.y + bx.h).min(g.y + g.h));
            if gx2 > gx1 && gy2 > gy1 {
                sel_box = Some(match sel_box {
                    None => (gx1, gy1, gx2, gy2),
                    Some((a, b, c, d)) => (a.min(gx1), b.min(gy1), c.max(gx2), d.max(gy2)),
                });
            }
        }
        let full = sel.is_full_cols() || sel.is_full_rows();
        self.sel_box = if full { None } else { sel_box };
        self.handle_at = if full { None } else { handle_at };
    }

    fn render_outline(&self, l: &Layout, st: &State) {
        let sh = self.wb.sheet();
        let row_levels = sh.row_outline.values().copied().max().unwrap_or(0) as i32;
        let col_levels = sh.col_outline.values().copied().max().unwrap_or(0) as i32;
        let show = self.show_outline;
        st.set_row_levels(if show { row_levels } else { 0 });
        st.set_col_levels(if show { col_levels } else { 0 });
        st.set_row_outline_w(if show && row_levels > 0 { 8.0 + 14.0 * (row_levels as f32 + 1.0) } else { 0.0 });
        st.set_col_outline_h(if show && col_levels > 0 { 4.0 + 15.0 * (col_levels as f32 + 1.0) } else { 0.0 });
        let _ = l;
        let mut rows = Vec::new();
        if show && row_levels > 0 {
            for (lvl, s, e) in tabula::ops::outline_groups(&sh.row_outline) {
                let x = 4.0 + 14.0 * (lvl as f32 - 1.0);
                let ys = self.gpos(false, s);
                let ye = self.gpos(false, e + 1);
                let collapsed = (s..=e).all(|r| sh.hidden_rows.contains(&r));
                if !collapsed && ye > ys {
                    rows.push(OutlineVM { x: x + 6.0, y: ys.max(0.0), w: 1.5, h: (ye - ys.max(0.0) - 2.0).max(0.0), kind: 0, plus: false, level: lvl as i32, start: s as i32, end: e as i32 });
                    rows.push(OutlineVM { x: x + 6.0, y: ye - 2.0, w: 5.0, h: 1.5, kind: 0, plus: false, level: lvl as i32, start: s as i32, end: e as i32 });
                }
                let by = self.gpos(false, e + 1);
                if by >= -12.0 && by < self.view_h {
                    rows.push(OutlineVM { x: x + 1.0, y: by + 2.0, w: 12.0, h: 12.0, kind: 1, plus: collapsed, level: lvl as i32, start: s as i32, end: e as i32 });
                }
            }
        }
        let mut cols = Vec::new();
        if show && col_levels > 0 {
            for (lvl, s, e) in tabula::ops::outline_groups(&sh.col_outline) {
                let y = 3.0 + 15.0 * (lvl as f32 - 1.0);
                let xs = self.gpos(true, s);
                let xe = self.gpos(true, e + 1);
                let collapsed = (s..=e).all(|c| sh.hidden_cols.contains(&c));
                if !collapsed && xe > xs {
                    cols.push(OutlineVM { x: xs.max(0.0), y: y + 6.0, w: (xe - xs.max(0.0) - 2.0).max(0.0), h: 1.5, kind: 0, plus: false, level: lvl as i32, start: s as i32, end: e as i32 });
                    cols.push(OutlineVM { x: xe - 2.0, y: y + 6.0, w: 1.5, h: 5.0, kind: 0, plus: false, level: lvl as i32, start: s as i32, end: e as i32 });
                }
                let bx = self.gpos(true, e + 1);
                if bx >= -12.0 && bx < self.view_w {
                    cols.push(OutlineVM { x: bx + 2.0, y: y + 1.0, w: 12.0, h: 12.0, kind: 1, plus: collapsed, level: lvl as i32, start: s as i32, end: e as i32 });
                }
            }
        }
        st.set_row_outline(ModelRc::new(VecModel::from(rows)));
        st.set_col_outline(ModelRc::new(VecModel::from(cols)));
    }
}

/// Update a persistent model in place (only changed rows notify the UI).
pub fn sync<T: Clone + PartialEq + 'static>(m: &std::rc::Rc<VecModel<T>>, v: Vec<T>) {
    let n_old = m.row_count();
    for (i, c) in v.iter().enumerate() {
        if i < n_old {
            if m.row_data(i).as_ref() != Some(c) {
                m.set_row_data(i, c.clone());
            }
        } else {
            m.push(c.clone());
        }
    }
    for _ in v.len()..n_old {
        m.remove(m.row_count() - 1);
    }
}

/// 441234567890 as 4.41E+11, with so many decimals.
fn powers(n: f64, dec: usize) -> String {
    let s = format!("{:.*e}", dec, n);
    let (m, e) = s.split_once('e').unwrap_or((&s, "0"));
    let m = if m.contains('.') { m.trim_end_matches('0').trim_end_matches('.') } else { m };
    let e: i32 = e.parse().unwrap_or(0);
    format!("{}E{}{:02}", m, if e < 0 { '-' } else { '+' }, e.abs())
}

fn trim_float(n: f64, dec: usize) -> String {
    let s = format!("{:.*}", dec, n);
    if s.contains('.') { s.trim_end_matches('0').trim_end_matches('.').to_string() } else { s }
}

