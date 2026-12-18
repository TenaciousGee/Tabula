//! Page Break Preview (View > Page Break Preview): the printed pages drawn over the sheet,
//! with "Page N" in each, grey outside the print area, dashed blue lines for automatic
//! breaks and solid ones for manual breaks and the print area's edge. Any of the lines can
//! be dragged: an automatic break becomes a manual one, a break dragged off the print area
//! is removed, and dragging the outer edge changes the print area. Page Layout > Breaks
//! inserts, removes and resets manual breaks.

use super::commands::mi;
use super::{App, Drag};
use crate::{MenuEntryVM, PbpVM, State};
use slint::{ComponentHandle, ModelRc, VecModel};
use tabula::address::{MAX_COLS, MAX_ROWS, Range};
use tabula::print;

/// What a line on the preview is.
#[derive(Clone, Copy, Debug, PartialEq)]
pub enum PbpLine {
    /// the print area's edge: 0 left, 1 right, 2 top, 3 bottom
    Edge(u8),
    /// a manual break (its row or column)
    Manual(u32),
    /// an automatic break (the first row or column of the page after it)
    Auto(u32),
}

/// A line on screen that can be dragged.
#[derive(Clone, Copy, Debug, PartialEq)]
pub struct PbpHit {
    pub vertical: bool,
    pub pos: f32,
    pub lo: f32,
    pub hi: f32,
    pub line: PbpLine,
}

fn vm(kind: i32, x: f32, y: f32, w: f32, h: f32, text: &str) -> PbpVM {
    PbpVM { kind, x, y, w, h, text: text.into(), size: 0.0 }
}

impl App {
    pub fn pbp_on(&self) -> bool {
        self.wb.sheet().page_break_preview
    }

    /// The print area as Page Break Preview treats it.
    fn pbp_area(&self) -> Option<Range> {
        print::sheet_area(&self.wb, self.wb.active, false)
    }

    /// Screen x (or y) of the start of a column (or row); clamped well outside the view.
    fn pbp_pos(&self, cols: bool, i: u32) -> f32 {
        let max = if cols { MAX_COLS } else { MAX_ROWS };
        let view = if cols { self.view_w } else { self.view_h };
        if i >= max {
            return view + 50.0;
        }
        self.gpos(cols, i).clamp(-50.0, view + 50.0)
    }

    pub fn render_page_breaks(&mut self) {
        let ui = self.ui();
        let st = ui.global::<State>();
        let on = self.pbp_on();
        st.set_pbp(on);
        self.pbp_hits.clear();
        if !on {
            st.set_pbp_items(ModelRc::new(VecModel::from(Vec::<PbpVM>::new())));
            return;
        }
        let (vw, vh) = (self.view_w, self.view_h);
        let mut items = vec![];
        let Some(area) = self.pbp_area() else {
            items.push(vm(0, 0.0, 0.0, vw, vh, ""));
            st.set_pbp_items(ModelRc::new(VecModel::from(items)));
            return;
        };
        let si = self.wb.active;
        let x1 = self.pbp_pos(true, area.c1);
        let x2 = self.pbp_pos(true, area.c2 + 1);
        let y1 = self.pbp_pos(false, area.r1);
        let y2 = self.pbp_pos(false, area.r2 + 1);
        // grey outside the print area
        let shade = |items: &mut Vec<PbpVM>, x: f32, y: f32, w: f32, h: f32| {
            let (ax, ay) = (x.max(0.0), y.max(0.0));
            let (bx, by) = ((x + w).min(vw), (y + h).min(vh));
            if bx > ax && by > ay {
                items.push(vm(0, ax, ay, bx - ax, by - ay, ""));
            }
        };
        shade(&mut items, 0.0, 0.0, vw, y1);
        shade(&mut items, 0.0, y2, vw, vh - y2);
        shade(&mut items, 0.0, y1, x1, y2 - y1);
        shade(&mut items, x2, y1, vw - x2, y2 - y1);
        let Some(pag) = print::paginate(&self.wb, si, area) else {
            st.set_pbp_items(ModelRc::new(VecModel::from(items)));
            return;
        };
        let page = &self.wb.sheet().page;
        let manual_ok = page.fit == tabula::workbook::FitMode::None;
        // where each page starts on screen, and whether a manual break put it there
        let starts = |cols: bool, blocks: &Vec<Vec<u32>>, brk: &Vec<u32>| -> Vec<(f32, PbpLine)> {
            let mut v = vec![];
            for k in 1..blocks.len() {
                let first = blocks[k][0];
                let prev_last = *blocks[k - 1].last().unwrap();
                let man = brk.iter().copied().find(|b| *b > prev_last && *b <= first).filter(|_| manual_ok);
                let line = match man {
                    Some(b) => PbpLine::Manual(b),
                    None => PbpLine::Auto(first),
                };
                v.push((self.pbp_pos(cols, first), line));
            }
            v
        };
        let vbreaks = starts(true, &pag.col_blocks, &page.col_breaks);
        let hbreaks = starts(false, &pag.row_blocks, &page.row_breaks);
        // "Page N" in the middle of each page that can be seen (pages run down, then over)
        let col_edges: Vec<f32> = std::iter::once(x1).chain(vbreaks.iter().map(|b| b.0)).chain(std::iter::once(x2)).collect();
        let row_edges: Vec<f32> = std::iter::once(y1).chain(hbreaks.iter().map(|b| b.0)).chain(std::iter::once(y2)).collect();
        let nrows = row_edges.len() - 1;
        for ci in 0..col_edges.len() - 1 {
            let (px1, px2) = (col_edges[ci], col_edges[ci + 1]);
            if px2 < 0.0 || px1 > vw {
                continue;
            }
            for ri in 0..nrows {
                let (py1, py2) = (row_edges[ri], row_edges[ri + 1]);
                if py2 < 0.0 || py1 > vh {
                    continue;
                }
                let mut l = vm(3, px1, py1, px2 - px1, py2 - py1, &format!("Page {}", ci * nrows + ri + 1));
                l.size = ((px2 - px1) / 4.5).min((py2 - py1) / 3.0).clamp(10.0, 72.0);
                items.push(l);
            }
        }
        // lines: dashed for automatic breaks, solid for manual ones and the edge
        let line = |items: &mut Vec<PbpVM>, hits: &mut Vec<PbpHit>, vertical: bool, pos: f32, lo: f32, hi: f32, l: PbpLine| {
            let (lo_c, hi_c) = (lo.max(-4.0), hi.min(if vertical { vh } else { vw } + 4.0));
            if hi_c <= lo_c || pos < -4.0 || pos > if vertical { vw } else { vh } + 4.0 {
                return;
            }
            hits.push(PbpHit { vertical, pos, lo: lo_c, hi: hi_c, line: l });
            let solid = !matches!(l, PbpLine::Auto(_));
            let mut seg = |a: f32, b: f32| {
                if vertical {
                    items.push(vm(if solid { 1 } else { 2 }, pos - 1.5, a, 3.0, b - a, ""));
                } else {
                    items.push(vm(if solid { 1 } else { 2 }, a, pos - 1.5, b - a, 3.0, ""));
                }
            };
            if solid {
                seg(lo_c, hi_c);
            } else {
                let mut a = lo_c;
                while a < hi_c {
                    seg(a, (a + 8.0).min(hi_c));
                    a += 13.0;
                }
            }
        };
        let mut hits = vec![];
        for (p, l) in &vbreaks {
            line(&mut items, &mut hits, true, *p, y1, y2, *l);
        }
        for (p, l) in &hbreaks {
            line(&mut items, &mut hits, false, *p, x1, x2, *l);
        }
        line(&mut items, &mut hits, true, x1, y1, y2, PbpLine::Edge(0));
        line(&mut items, &mut hits, true, x2, y1, y2, PbpLine::Edge(1));
        line(&mut items, &mut hits, false, y1, x1, x2, PbpLine::Edge(2));
        line(&mut items, &mut hits, false, y2, x1, x2, PbpLine::Edge(3));
        self.pbp_hits = hits;
        st.set_pbp_items(ModelRc::new(VecModel::from(items)));
    }

    /// The draggable line under the pointer, if any.
    pub fn pbp_hit(&self, x: f32, y: f32) -> Option<PbpHit> {
        if !self.pbp_on() || self.edit.is_some() {
            return None;
        }
        // breaks before edges so a break next to the edge can still be caught
        let mut best: Option<(f32, PbpHit)> = None;
        for h in &self.pbp_hits {
            let (d, along) = if h.vertical { ((x - h.pos).abs(), y) } else { ((y - h.pos).abs(), x) };
            if d <= 4.0 && along >= h.lo - 2.0 && along <= h.hi + 2.0 && best.map(|b| d < b.0).unwrap_or(true) {
                best = Some((d, *h));
            }
        }
        best.map(|b| b.1)
    }

    /// The row or column boundary nearest a screen position (the index of the row or column after it).
    fn boundary_at(&self, vertical: bool, p: f32) -> u32 {
        if vertical {
            match self.layout.col_at(p) {
                Some(c) => {
                    let (cx, w) = self.layout.col_pos(c).unwrap_or((p, 0.0));
                    if p > cx + w / 2.0 { c + 1 } else { c }
                }
                None => 0,
            }
        } else {
            match self.layout.row_at(p) {
                Some(r) => {
                    let (ry, h) = self.layout.row_pos(r).unwrap_or((p, 0.0));
                    if p > ry + h / 2.0 { r + 1 } else { r }
                }
                None => 0,
            }
        }
    }

    fn guide_pos(&self, vertical: bool, b: u32) -> f32 {
        self.pbp_pos(vertical, b)
    }

    /// Pointer events while dragging a page break or the print area's edge. Returns true if handled.
    pub fn pbp_pointer(&mut self, kind: &str, x: f32, y: f32) -> bool {
        if kind == "down" {
            let Some(h) = self.pbp_hit(x, y) else { return false };
            self.drag = Drag::PageBreak(h);
            let ui = self.ui();
            let st = ui.global::<State>();
            st.set_resize_guide(true);
            st.set_resize_label("".into());
            st.set_resize_vertical(h.vertical);
            st.set_resize_pos(h.pos);
            return true;
        }
        let Drag::PageBreak(h) = self.drag else { return false };
        let b = self.boundary_at(h.vertical, if h.vertical { x } else { y });
        match kind {
            "move" => {
                let p = self.guide_pos(h.vertical, b);
                let ui = self.ui();
                ui.global::<State>().set_resize_pos(p);
            }
            "up" => {
                self.drag = Drag::None;
                self.ui().global::<State>().set_resize_guide(false);
                self.move_break(h, b);
                self.refresh();
            }
            _ => {}
        }
        true
    }

    fn move_break(&mut self, h: PbpHit, b: u32) {
        let Some(area) = self.pbp_area() else { return };
        let unchanged = match h.line {
            PbpLine::Edge(0) => b == area.c1,
            PbpLine::Edge(1) => b == area.c2 + 1,
            PbpLine::Edge(2) => b == area.r1,
            PbpLine::Edge(3) => b == area.r2 + 1,
            PbpLine::Manual(v) | PbpLine::Auto(v) => b == v,
            _ => true,
        };
        if unchanged {
            return;
        }
        self.checkpoint();
        let si = self.wb.active;
        let sh = &mut self.wb.sheets[si];
        match h.line {
            PbpLine::Edge(side) => {
                let mut a = area;
                match side {
                    0 => a.c1 = b.min(a.c2),
                    1 => a.c2 = b.saturating_sub(1).max(a.c1),
                    2 => a.r1 = b.min(a.r2),
                    _ => a.r2 = b.saturating_sub(1).max(a.r1),
                }
                sh.print_area = Some(a);
            }
            PbpLine::Manual(v) | PbpLine::Auto(v) => {
                let (lo, hi) = if h.vertical { (area.c1, area.c2) } else { (area.r1, area.r2) };
                let brk = if h.vertical { &mut sh.page.col_breaks } else { &mut sh.page.row_breaks };
                if matches!(h.line, PbpLine::Manual(_)) {
                    brk.retain(|x| *x != v);
                }
                // a break dragged to (or past) the edge of the print area is removed
                if b > lo && b <= hi {
                    brk.push(b);
                    brk.sort_unstable();
                    brk.dedup();
                }
                // Excel's breaks only work when printing at a set scale
                if sh.page.fit != tabula::workbook::FitMode::None {
                    sh.page.fit = tabula::workbook::FitMode::None;
                }
            }
        }
        self.after_change();
    }

    pub fn breaks_menu(&self, kind: &str) -> Option<Vec<MenuEntryVM>> {
        match kind {
            "breaks" => Some(vec![mi("Insert Page Break", "break-insert"), mi("Remove Page Break", "break-remove"), mi("Reset All Page Breaks", "breaks-reset")]),
            _ => None,
        }
    }

    pub fn breaks_command(&mut self, cmd: &str) -> bool {
        let si = self.wb.active;
        match cmd {
            "page-break-preview" => {
                let on = !self.pbp_on();
                self.wb.sheets[si].page_break_preview = on;
                self.status = if on { "Page Break Preview: drag the blue lines to move the page breaks or the edge of the print area".into() } else { String::new() };
                self.refresh();
            }
            "view-normal" => {
                self.wb.sheets[si].page_break_preview = false;
                self.refresh();
            }
            "break-insert" => {
                let (r, c) = self.cursor();
                let sel = self.sel();
                let (row, col) = if sel.is_full_rows() {
                    (true, false)
                } else if sel.is_full_cols() {
                    (false, true)
                } else {
                    (r > 0, c > 0)
                };
                if !row && !col || (row && r == 0 && !col) || (col && c == 0 && !row) {
                    self.status = "A page break can't go before the first row or column.".into();
                    self.refresh();
                    return true;
                }
                self.checkpoint();
                let pg = &mut self.wb.sheets[si].page;
                if row && r > 0 && !pg.row_breaks.contains(&r) {
                    pg.row_breaks.push(r);
                    pg.row_breaks.sort_unstable();
                }
                if col && c > 0 && !pg.col_breaks.contains(&c) {
                    pg.col_breaks.push(c);
                    pg.col_breaks.sort_unstable();
                }
                pg.fit = tabula::workbook::FitMode::None;
                self.after_change();
                self.refresh();
            }
            "break-remove" => {
                let (r, c) = self.cursor();
                let pg = &self.wb.sheets[si].page;
                if !pg.row_breaks.contains(&r) && !pg.col_breaks.contains(&c) {
                    self.status = "There's no manual page break next to the active cell.".into();
                    self.refresh();
                    return true;
                }
                self.checkpoint();
                let pg = &mut self.wb.sheets[si].page;
                pg.row_breaks.retain(|x| *x != r);
                pg.col_breaks.retain(|x| *x != c);
                self.after_change();
                self.refresh();
            }
            "breaks-reset" => {
                self.checkpoint();
                let pg = &mut self.wb.sheets[si].page;
                pg.row_breaks.clear();
                pg.col_breaks.clear();
                self.after_change();
                self.refresh();
            }
            _ => return false,
        }
        true
    }
}
