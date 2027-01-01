//! Charts in .xls files: each is a list of records of its own, inside its sheet's (or a sheet by
//! itself). Records between a BEGIN and an END belong to the one before them.
//!
//! The format has 56 colours for everything and four widths of line, so a chart's are matched to
//! the nearest. Trend lines, error bars, second axes and 3-D aren't things Tabula draws, and are left out.

use super::xls::{Buf, Palette, bof, u16b, xl_string16};
use super::xls_formula::{Lookup, decode};
use super::xls_read::{Globals, Rec, Records, indexed, number_format};
use crate::chart::*;
use crate::workbook::*;

/// What Tabula draws with when nothing else is chosen (as in chart.rs).
const TEXT: u32 = 0x595959;
const LINE: u32 = 0xD9D9D9;
const AXIS: u32 = 0xBFBFBF;
const TITLE_SIZE: f32 = 14.0;
const TEXT_SIZE: f32 = 9.0;
const LABEL_SIZE: f32 = 8.0;
/// The most points a series can have.
const MOST: usize = 3999;

// the records
const UNITS: u16 = 0x1001;
const CHART: u16 = 0x1002;
const SERIES: u16 = 0x1003;
const DATA_FORMAT: u16 = 0x1006;
const LINE_FORMAT: u16 = 0x1007;
const MARKER_FORMAT: u16 = 0x1009;
const AREA_FORMAT: u16 = 0x100A;
const PIE_FORMAT: u16 = 0x100B;
const ATTACHED_LABEL: u16 = 0x100C;
const SERIES_TEXT: u16 = 0x100D;
const CHART_FORMAT: u16 = 0x1014;
const LEGEND: u16 = 0x1015;
const BAR: u16 = 0x1017;
const LINES: u16 = 0x1018;
const PIE: u16 = 0x1019;
const AREA: u16 = 0x101A;
const SCATTER: u16 = 0x101B;
const CHART_LINE: u16 = 0x101C;
const AXIS_REC: u16 = 0x101D;
const TICK: u16 = 0x101E;
const VALUE_RANGE: u16 = 0x101F;
const CAT_RANGE: u16 = 0x1020;
const AXIS_LINE: u16 = 0x1021;
const CRT_LINK: u16 = 0x1022;
const TEXT_REC: u16 = 0x1025;
const FONT_X: u16 = 0x1026;
const OBJECT_LINK: u16 = 0x1027;
const FRAME: u16 = 0x1032;
const BEGIN: u16 = 0x1033;
const END: u16 = 0x1034;
const PLOT_AREA: u16 = 0x1035;
const THREE_D: u16 = 0x103A;
const DROP_BAR: u16 = 0x103D;
const AXIS_PARENT: u16 = 0x1041;
const SHEET_PROPS: u16 = 0x1044;
const SERIES_TO_CRT: u16 = 0x1045;
const AXES_USED: u16 = 0x1046;
const SERIES_PARENT: u16 = 0x104A;
const NUM_FORMAT: u16 = 0x104E;
const POS: u16 = 0x104F;
const DATA_LINK: u16 = 0x1051;
const SERIES_FORMAT: u16 = 0x105D;
const BAR_SHAPE: u16 = 0x105F;
const PLOT_GROWTH: u16 = 0x1064;
const FIGURES: u16 = 0x1065;
const FILL_PROPS: u16 = 0x1066;

// ---------------------------------------------------------------------------
// Writing
// ---------------------------------------------------------------------------

/// A font as the workbook numbers them: name, size, bold, italic, underline, strike, raised, colour.
pub(super) type FontKey = (String, u16, bool, bool, Underline, bool, u8, Option<u32>);

/// What charts share with the cells: colours, fonts and number formats, which are added to.
pub(super) struct Shared<'a> {
    pub colours: &'a mut Palette,
    pub fonts: &'a mut Vec<FontKey>,
    /// A number format's number.
    pub format: &'a mut dyn FnMut(&str) -> u16,
}

fn ref_fits(wb: &Workbook, r: &DataRef) -> bool {
    r.range.r1 < 65536 && r.range.c2 < 256 && (r.range.r2 < 65536 || r.range.is_full_cols()) && wb.sheet_index(&r.sheet).is_some()
}

/// Whether a chart can be held: its place and its data are where the format has cells.
fn fits(wb: &Workbook, ch: &Chart) -> bool {
    ch.row < 65536 && ch.col < 256 && ch.series.len() < 256 && ch.series.iter().flat_map(|s| [&s.cats, &s.vals, &s.name_ref]).flatten().all(|r| ref_fits(wb, r))
}

pub fn kept<'a>(wb: &'a Workbook, sh: &'a Sheet) -> impl Iterator<Item = &'a Chart> {
    sh.charts.iter().filter(move |c| fits(wb, c))
}

pub fn all_fit(wb: &Workbook, sh: &Sheet) -> bool {
    sh.charts.iter().all(|c| fits(wb, c))
}

/// A sheet that's nothing but a chart, as the format has them.
pub fn is_chart_sheet(wb: &Workbook, sh: &Sheet) -> bool {
    sh.chartsheet && sh.cells.is_empty() && sh.charts.len() == 1 && all_fit(wb, sh)
}

fn shorts(v: &[u16]) -> Vec<u8> {
    v.iter().flat_map(|x| x.to_le_bytes()).collect()
}

fn longs(v: &[i32]) -> Vec<u8> {
    v.iter().flat_map(|x| x.to_le_bytes()).collect()
}

struct Writer<'a, 'b> {
    out: Buf,
    look: &'a mut Shared<'b>,
    wb: &'a Workbook,
    /// The chart's font: the workbook's own.
    font: String,
}

/// A colour as red, green, blue and nothing.
fn rgb0(c: u32) -> [u8; 4] {
    [(c >> 16) as u8, (c >> 8) as u8, c as u8, 0]
}

impl Writer<'_, '_> {
    fn rec(&mut self, id: u16, d: &[u8]) {
        self.out.rec(id, d);
    }

    /// Puts what `f` writes inside the record just written.
    fn inside(&mut self, f: impl FnOnce(&mut Self)) {
        self.rec(BEGIN, &[]);
        f(self);
        self.rec(END, &[]);
    }

    fn line(&mut self, c: Option<u32>, width: f32, axis: bool) {
        let thick: i16 = if width < 0.5 { -1 } else if width < 1.1 { 0 } else if width < 1.9 { 1 } else { 2 };
        let col = c.unwrap_or(0);
        let icv = c.map_or(0x4D, |c| self.look.colours.idx(c));
        let d = [&rgb0(col)[..], &u16b(if c.is_some() { 0 } else { 5 }), &thick.to_le_bytes(), &u16b((axis as u16) << 2), &u16b(icv)].concat();
        self.rec(LINE_FORMAT, &d);
    }

    fn area(&mut self, c: Option<u32>) {
        let icv = c.map_or(0x4E, |c| self.look.colours.idx(c));
        let d = [&rgb0(c.unwrap_or(0xFFFFFF))[..], &[0; 4], &u16b(c.is_some() as u16), &u16b(0), &u16b(icv), &u16b(0x4D)].concat();
        self.rec(AREA_FORMAT, &d);
    }

    fn font(&mut self, f: &TextFmt, size: f32, bold: bool) {
        let key: FontKey = (self.font.clone(), (f.size.unwrap_or(size) * 10.0).round() as u16, f.bold.unwrap_or(bold), false, Underline::None, false, 0, Some(f.color.unwrap_or(TEXT)));
        let i = self.look.fonts.iter().position(|k| *k == key).unwrap_or_else(|| {
            self.look.fonts.push(key);
            self.look.fonts.len() - 1
        });
        // (after the five standard ones, and there's no number 4)
        self.rec(FONT_X, &u16b(i as u16 + 6));
    }

    /// Where a series' part comes from: 0 its name, 1 its values, 2 its categories, 3 bubbles.
    fn link(&mut self, part: u8, r: Option<&DataRef>, typed: bool) {
        let mut t = vec![];
        if let Some((r, i)) = r.and_then(|r| Some((r.range, self.wb.sheet_index(&r.sheet)?))) {
            let one = (r.r1, r.c1) == (r.r2, r.c2);
            t.push(if one { 0x3A } else { 0x3B });
            t.extend(u16b(i as u16));
            t.extend(if one { shorts(&[r.r1 as u16, r.c1 as u16]) } else { shorts(&[r.r1 as u16, r.r2.min(65535) as u16, r.c1 as u16, r.c2 as u16]) });
        }
        let kind = if !t.is_empty() { 2 } else { typed as u8 };
        let d = [&[part, kind][..], &u16b(0), &u16b(0), &u16b(t.len() as u16), &t].concat();
        self.rec(DATA_LINK, &d);
    }

    fn words(&mut self, t: &str) {
        let u: Vec<u16> = t.replace('\r', "").encode_utf16().take(255).collect();
        let mut d = vec![0, 0, u.len() as u8, 1];
        d.extend(u.iter().flat_map(|c| c.to_le_bytes()));
        self.rec(SERIES_TEXT, &d);
    }

    /// Some text: what it says (or automatic), what it belongs to, and whether it's sideways.
    fn text(&mut self, f: &TextFmt, size: f32, bold: bool, says: Option<&str>, to: Option<[u16; 3]>, flags: u16, sideways: bool) {
        let c = f.color.unwrap_or(TEXT);
        let icv = self.look.colours.idx(c);
        let mut d = vec![2, 2];
        d.extend(u16b(1));
        d.extend(rgb0(c));
        d.extend([0; 16]);
        d.extend(shorts(&[flags | 0x80, icv, 0, if sideways { 90 } else { 0 }]));
        self.rec(TEXT_REC, &d);
        self.inside(|w| {
            // (moved by nothing from where it would be)
            w.rec(POS, &shorts(&[2, 2, 0, 0, 0, 0, 0, 0, 0, 0]));
            w.font(f, size, bold);
            w.link(0, None, true);
            if let Some(t) = says {
                w.words(t);
            }
            if let Some(t) = to {
                w.rec(OBJECT_LINK, &shorts(&t));
            }
        });
    }

    fn frame(&mut self, line: Option<u32>, fill: Option<u32>, itself: u16) {
        self.rec(FRAME, &shorts(&[0, itself]));
        self.inside(|w| {
            w.line(line, 0.75, false);
            w.area(fill);
        });
    }

    fn axis(&mut self, which: u16, f: &AxisFmt, numeric: bool, ch: &Chart, grid: bool) {
        let mut d = u16b(which).to_vec();
        d.extend([0; 16]);
        self.rec(AXIS_REC, &d);
        self.inside(|w| {
            if numeric {
                let mut d = vec![];
                for v in [f.min, f.max, f.major, None, None] {
                    d.extend(v.unwrap_or(0.0).to_le_bytes());
                }
                d.extend(u16b(0x0118 | f.min.is_none() as u16 | (f.max.is_none() as u16) << 1 | (f.major.is_none() as u16) << 2));
                w.rec(VALUE_RANGE, &d);
            } else {
                // columns stand between the marks; areas start on them
                w.rec(CAT_RANGE, &shorts(&[1, 1, 1, (ch.kind != ChartKind::Area) as u16]));
                w.rec(0x1062, &shorts(&[0, 0, 1, 0, 1, 0, 0, 0, 0xEF])); // AXCEXT
            }
            if !f.num_fmt.is_empty() {
                let n = (w.look.format)(&f.num_fmt);
                w.rec(NUM_FORMAT, &u16b(n));
            }
            let c = f.text.color.unwrap_or(TEXT);
            let icv = w.look.colours.idx(c);
            // (labels beside the axis, or below it when values go below zero)
            let labels = if f.hidden { 0 } else if numeric { 3 } else { 1 };
            let mut d = vec![0, 0, labels, 1];
            d.extend(rgb0(c));
            d.extend([0; 16]);
            d.extend(shorts(&[0x22, icv, 0]));
            w.rec(TICK, &d);
            w.font(&f.text, TEXT_SIZE, false);
            w.rec(AXIS_LINE, &u16b(0));
            w.line(Some(AXIS).filter(|_| !f.hidden), 0.75, !f.hidden);
            if grid {
                w.rec(AXIS_LINE, &u16b(1));
                w.line(Some(LINE), 0.75, false);
            }
        });
    }

    fn series(&mut self, ch: &Chart, i: usize, data: &SeriesData) {
        let s = &ch.series[i];
        let (round, scatter) = (ch.kind.is_round(), ch.kind == ChartKind::Scatter);
        let n = data.vals.len().min(MOST) as u16;
        let words = !scatter && data.xs.iter().take(data.vals.len()).any(|x| x.is_none());
        self.rec(SERIES, &shorts(&[if words { 3 } else { 1 }, 1, n, n, 1, 0]));
        self.inside(|w| {
            w.link(0, s.name_ref.as_ref(), true);
            if s.name_ref.is_none() && !s.name_text.is_empty() {
                w.words(&s.name_text);
            }
            w.link(1, s.vals.as_ref(), false);
            w.link(2, s.cats.as_ref(), false);
            w.link(3, None, true);
            w.data_format(ch, i, None);
            for j in 0..data.vals.len().min(MOST) {
                if round || (!matches!(ch.kind, ChartKind::Line | ChartKind::Scatter | ChartKind::Area) && s.fmt.point(j).is_some()) {
                    w.data_format(ch, i, Some(j));
                }
            }
            w.rec(SERIES_TO_CRT, &u16b(0));
        });
    }

    /// How a series looks, or one of its points.
    fn data_format(&mut self, ch: &Chart, i: usize, point: Option<usize>) {
        let f = &ch.series[i].fmt;
        let (round, scatter) = (ch.kind.is_round(), ch.kind == ChartKind::Scatter);
        let lines = matches!(ch.kind, ChartKind::Line | ChartKind::Scatter);
        self.rec(DATA_FORMAT, &shorts(&[point.map_or(0xFFFF, |j| j as u16), i as u16, i as u16, 0]));
        self.inside(|w| {
            w.rec(BAR_SHAPE, &[0, 0]);
            if lines {
                w.line(Some(line_of(ch, i)).filter(|_| !scatter || f.joined), f.width.unwrap_or(2.25), false);
            } else {
                w.line(f.line.or(round.then_some(0xFFFFFF)), f.width.unwrap_or(0.75), false);
            }
            w.area(Some(match point {
                Some(j) => point_color(ch, i, j),
                None => fill_of(ch, i),
            }));
            w.rec(PIE_FORMAT, &u16b(0));
            if lines {
                if f.smooth == Some(true) {
                    w.rec(SERIES_FORMAT, &u16b(1));
                }
                let marked = (scatter && !f.joined) || f.markers.unwrap_or(ch.markers);
                let (edge, middle) = (line_of(ch, i), fill_of(ch, i));
                let (a, b) = (w.look.colours.idx(edge), w.look.colours.idx(middle));
                let d = [&rgb0(edge)[..], &rgb0(middle), &shorts(&[if marked { 8 } else { 0 }, 0, a, b]), &100u32.to_le_bytes()].concat();
                w.rec(MARKER_FORMAT, &d);
            }
            if f.labels.unwrap_or(ch.data_labels) {
                w.rec(ATTACHED_LABEL, &u16b(if round { 2 } else { 1 }));
            }
        });
    }
}

/// A chart's records, from its BOF to its EOF. `alone`: it's a sheet of its own.
pub(super) fn stream(wb: &Workbook, ch: &Chart, look: &mut Shared, font: &str, alone: Option<&Sheet>) -> Vec<u8> {
    let data = resolve(wb, ch);
    let (round, scatter, bar) = (ch.kind.is_round(), ch.kind == ChartKind::Scatter, ch.kind == ChartKind::Bar);
    let mut w = Writer { out: Buf(vec![]), look, wb, font: font.to_string() };
    w.rec(0x0809, &bof(0x0020));
    if let Some(c) = alone.and_then(|s| s.tab_color) {
        let mut d = vec![0u8; 12];
        d[0..2].copy_from_slice(&u16b(0x0862));
        d.extend(20u32.to_le_bytes());
        d.extend((w.look.colours.idx(c) as u32).to_le_bytes());
        w.rec(0x0862, &d); // SHEETEXT
    }
    for (id, d) in [(0x14, vec![]), (0x15, vec![]), (0x83, vec![0, 0]), (0x84, vec![0, 0])] {
        w.rec(id, &d); // HEADER, FOOTER, HCENTER, VCENTER
    }
    // SETUP: a sheet of its own prints across the page
    let mut d = shorts(&[9, 100, 1, 1, 1, if alone.is_some() { 0 } else { 4 }, 600, 600]);
    d.extend(0.3f64.to_le_bytes());
    d.extend(0.3f64.to_le_bytes());
    d.extend(u16b(1));
    w.rec(0xA1, &d);
    w.rec(0x33, &u16b(3)); // PRINTSIZE
    match alone.and_then(|s| s.protection.is_some().then(|| crate::protect::sheet_to_xls(s).0)) {
        Some(p) => p.iter().for_each(|(id, v)| w.rec(*id, &u16b(*v))),
        None => w.rec(0x12, &u16b(0)),
    }
    w.rec(UNITS, &u16b(0));
    let fixed = |px: f32| (px * 0.75 * 65536.0) as i32;
    w.rec(CHART, &longs(&[0, 0, fixed(ch.w), fixed(ch.h)]));
    w.inside(|w| {
        w.rec(PLOT_GROWTH, &longs(&[0x10000, 0x10000]));
        w.frame(Some(ch.area_border.unwrap_or(LINE)).filter(|_| !ch.no_border), Some(ch.area_fill.unwrap_or(0xFFFFFF)), 2);
        for (i, d) in data.iter().enumerate().take(ch.series.len()) {
            w.series(ch, i, d);
        }
        let blank = match ch.blanks {
            Blanks::Gap => 0,
            Blanks::Zero => 1,
            Blanks::Span => 2,
        };
        w.rec(SHEET_PROPS, &shorts(&[(!ch.show_hidden as u16) << 1, blank]));
        w.rec(AXES_USED, &u16b(1));
        // roughly where the plot goes; programs work it out for themselves
        let title = if ch.show_title { title_text(ch, &data) } else { String::new() };
        let mut plot = [150, if title.is_empty() { 150 } else { 500 }, 3700, 0];
        plot[3] = 3850 - plot[1];
        match ch.legend {
            LegendPos::Right => plot[2] -= 600,
            LegendPos::Left => (plot[0], plot[2]) = (750, plot[2] - 600),
            LegendPos::Top => (plot[1], plot[3]) = (plot[1] + 350, plot[3] - 350),
            LegendPos::Bottom => plot[3] -= 350,
            LegendPos::None => {}
        }
        w.rec(AXIS_PARENT, &[&u16b(0)[..], &longs(&plot)].concat());
        w.inside(|w| {
            w.rec(POS, &[shorts(&[2, 2]), longs(&plot)].concat());
            if !round {
                w.axis(0, &ch.cat_axis, scatter, ch, false);
                w.axis(1, &ch.val_axis, true, ch, ch.gridlines);
                // a bar chart's are named by what they show, not by where they are
                let (cat, val) = if bar { (&ch.y_title, &ch.x_title) } else { (&ch.x_title, &ch.y_title) };
                for (t, to, up) in [(val, 2, !bar), (cat, 3, bar)] {
                    if !t.is_empty() {
                        w.text(&TextFmt::default(), TEXT_SIZE, true, Some(t), Some([to, 0, 0]), 0, up);
                    }
                }
                w.rec(PLOT_AREA, &[]);
                w.frame(None, ch.plot_fill, 3);
            }
            let mut d = vec![0; 16];
            d.extend(shorts(&[round as u16, 0]));
            w.rec(CHART_FORMAT, &d);
            w.inside(|w| {
                let stack = match ch.grouping {
                    _ if !ch.kind.supports_grouping() => 0,
                    Grouping::Clustered => 0,
                    Grouping::Stacked => 1,
                    Grouping::Percent => 3,
                };
                match ch.kind {
                    ChartKind::Column | ChartKind::Bar => w.rec(BAR, &shorts(&[if stack > 0 { -100i16 as u16 } else { 0 }, 100, bar as u16 | stack << 1])),
                    ChartKind::Line => w.rec(LINES, &u16b(stack)),
                    ChartKind::Area => w.rec(AREA, &u16b(stack)),
                    ChartKind::Pie => w.rec(PIE, &shorts(&[0, 0, 2])),
                    ChartKind::Doughnut => w.rec(PIE, &shorts(&[0, 50, 2])),
                    ChartKind::Scatter => w.rec(SCATTER, &shorts(&[100, 1, 0])),
                }
                w.rec(CRT_LINK, &[0; 10]);
                let (place, at, tall) = match ch.legend {
                    LegendPos::None => return,
                    LegendPos::Bottom => (0, [1000, 3650, 2000, 250], 0),
                    LegendPos::Top => (2, [1000, if title.is_empty() { 100 } else { 450 }, 2000, 250], 0),
                    LegendPos::Right => (3, [3350, 1500, 600, 1000], 0x10),
                    LegendPos::Left => (4, [50, 1500, 600, 1000], 0x10),
                };
                w.rec(LEGEND, &[longs(&at), vec![place, 1], shorts(&[0x0F | tall])].concat());
                w.inside(|w| {
                    w.rec(POS, &[shorts(&[5, 2]), longs(&[at[0], at[1], 0, 0])].concat());
                    w.text(&ch.legend_fmt, TEXT_SIZE, false, None, None, 0x30, false);
                    w.frame(None, None, 2);
                });
            });
        });
        if !title.is_empty() {
            let own = Some(title.as_str()).filter(|_| !ch.auto_title);
            w.text(&ch.title_fmt, TITLE_SIZE, false, own, Some([1, 0, 0]), if ch.auto_title { 0x10 } else { 0 }, false);
        } else if ch.series.len() == 1 {
            // (or one series' name would be put there)
            w.text(&ch.title_fmt, TITLE_SIZE, false, None, Some([1, 0, 0]), 0x50, false);
        }
        for (i, s) in ch.series.iter().enumerate() {
            if s.fmt.labels.unwrap_or(ch.data_labels) {
                w.text(&ch.labels_fmt, LABEL_SIZE, false, None, Some([4, i as u16, 0xFFFF]), 0x10 | if round { 0x1000 } else { 4 }, false);
            }
        }
    });
    // the figures as they are now
    let n = data.iter().map(|d| d.vals.len()).max().unwrap_or(0).min(MOST);
    let mut d = [0u32, n as u32].iter().flat_map(|v| v.to_le_bytes()).collect::<Vec<u8>>();
    d.extend(shorts(&[0, data.len() as u16, 0]));
    w.rec(0x0200, &d); // DIMENSIONS
    for part in [2u16, 1, 3] {
        w.rec(FIGURES, &u16b(part));
        for (i, s) in data.iter().enumerate() {
            for j in 0..n {
                let at = shorts(&[j as u16, i as u16, 0]);
                let x = match part {
                    1 => s.vals.get(j).copied().flatten(),
                    2 => s.xs.get(j).copied().flatten(),
                    _ => None,
                };
                if let Some(v) = x {
                    w.rec(0x0203, &[&at[..], &v.to_le_bytes()].concat());
                } else if let Some(t) = s.cats.get(j).filter(|t| part == 2 && !scatter && !t.is_empty()) {
                    w.rec(0x0204, &[at, xl_string16(t, 255)].concat());
                }
            }
        }
    }
    if let Some(s) = alone {
        let on = wb.sheet_index(&s.name) == Some(wb.active);
        w.rec(0x023E, &shorts(&[if on { 0x06B6 } else { 0x00B6 }, 0, 0, 0, 0])); // WINDOW2
        w.rec(0x00A0, &shorts(&[(s.zoom * 100.0).round() as u16, 100])); // SCL
    }
    w.rec(0x0A, &[]);
    w.out.0
}

/// Where a chart is, as its drawing says it: from one cell, and so far across it, to another.
pub(super) fn anchor(sh: &Sheet, ch: &Chart) -> [u16; 9] {
    let side = |mut i: u32, mut at: f32, last: u32, size: &dyn Fn(u32) -> f32, parts: f32| -> (u16, u16) {
        while at >= size(i) && i < last {
            at -= size(i);
            i += 1;
        }
        let s = size(i);
        (i as u16, if s > 0.0 { (at / s * parts).round().clamp(0.0, parts - 1.0) as u16 } else { 0 })
    };
    let (col, row) = (|c: u32| sh.col_width(c), |r: u32| sh.row_height(r));
    let (dx, dy) = (ch.dx.max(0.0), ch.dy.max(0.0));
    let (c1, x1) = side(ch.col, dx, 255, &col, 1024.0);
    let (r1, y1) = side(ch.row, dy, 65535, &row, 256.0);
    let (c2, x2) = side(ch.col, dx + ch.w, 255, &col, 1024.0);
    let (r2, y2) = side(ch.row, dy + ch.h, 65535, &row, 256.0);
    [0, c1, x1, r1, y1, c2, x2, r2, y2]
}

// ---------------------------------------------------------------------------
// Reading
// ---------------------------------------------------------------------------

/// A record and those that belong to it.
struct Node<'a> {
    id: u16,
    d: Rec<'a>,
    kids: Vec<Node<'a>>,
}

impl<'a> Node<'a> {
    fn kid(&self, id: u16) -> Option<&Node<'a>> {
        self.kids.iter().find(|k| k.id == id)
    }
    fn all(&self, id: u16) -> impl Iterator<Item = &Node<'a>> {
        self.kids.iter().filter(move |k| k.id == id)
    }
}

/// The records from one place up to the END that matches, or the end of the chart.
fn tree<'a>(r: &mut Records<'a>, depth: u32) -> Vec<Node<'a>> {
    let mut v: Vec<Node> = vec![];
    while let Some((id, d)) = r.next() {
        match id {
            BEGIN if depth < 40 => {
                let kids = tree(r, depth + 1);
                if let Some(last) = v.last_mut() {
                    last.kids = kids;
                }
            }
            END | 0x0A => break,
            _ => v.push(Node { id, d, kids: vec![] }),
        }
    }
    v
}

/// A colour: one of the 56, or as it's written out.
fn colour(g: &Globals, rgb: u32, i: u16) -> u32 {
    let plain = (rgb & 0xFF) << 16 | (rgb & 0xFF00) | (rgb >> 16 & 0xFF);
    if (8..64).contains(&i) { indexed(&g.palette, i).unwrap_or(plain) } else { plain }
}

/// A line: automatic, none, or its colour and width.
enum Stroke {
    Auto,
    Off,
    On(u32, f32),
}

fn stroke(g: &Globals, n: Option<&Node>) -> Stroke {
    let Some(d) = n.map(|n| n.d) else { return Stroke::Auto };
    if d.u16(4) == 5 {
        Stroke::Off
    } else if d.u16(8) & 1 != 0 {
        Stroke::Auto
    } else {
        Stroke::On(colour(g, d.u32(0), d.u16(10)), [0.25, 0.75, 1.5, 2.25][(d.u16(6) as i16 + 1).clamp(0, 3) as usize])
    }
}

/// A fill: automatic (None), none, or a colour.
fn filling(g: &Globals, n: &Node) -> Option<Option<u32>> {
    let d = n.kid(AREA_FORMAT)?.d;
    if d.u16(10) & 1 != 0 {
        return None;
    }
    if d.u16(8) == 0 {
        return Some(None);
    }
    // Excel 2007 and later write the colour out in full beside the old one
    if let Some(p) = n.kid(FILL_PROPS).map(|p| p.d) {
        let count = (p.u16(0) >> 4) as usize;
        let prop = |k: u16| (0..count).map(|i| 8 + i * 6).find(|i| p.u16(*i) & 0x3FFF == k).map(|i| p.u32(i + 2));
        if prop(0x180).unwrap_or(0) == 0 {
            if let Some(c) = prop(0x181).filter(|c| matches!(c >> 24, 0 | 2)) {
                return Some(Some(colour(g, c, 0)));
            }
        }
    }
    Some(Some(colour(g, d.u32(0), d.u16(12))))
}

/// A chart as it's found in a file, before the workbook around it is whole.
pub(super) struct Found<'a> {
    /// Its place on the sheet, if it's drawn on one.
    pub anchor: Option<[u16; 9]>,
    at: Records<'a>,
}

/// The charts of the sheet whose records start at `at`.
pub(super) fn find(s: &[u8], at: usize) -> Vec<Found<'_>> {
    let mut out = vec![];
    let mut depth = 0;
    let (mut place, mut is_chart) = (None, false);
    let mut r = Records(s, at);
    while let Some((id, d)) = r.next() {
        match id {
            0x809 => {
                depth += 1;
                if d.u16(2) == 0x20 && depth <= 2 {
                    out.push(Found { anchor: if depth > 1 { place.filter(|_| is_chart) } else { None }, at: Records(s, r.1) });
                }
            }
            0x0A => {
                depth -= 1;
                if depth <= 0 {
                    break;
                }
            }
            _ if depth > 1 => {}
            0xEC => {
                // through the drawing's pieces to the last place given
                let mut i = 0;
                while i + 8 <= d.0.len() {
                    let (v, kind, n) = (d.u16(i), d.u16(i + 2), d.u32(i + 4) as usize);
                    if kind == 0xF010 && n >= 18 {
                        place = Some(std::array::from_fn(|k| d.u16(i + 8 + k * 2)));
                    }
                    i += 8 + if v & 15 == 15 { 0 } else { n };
                }
            }
            0x5D => is_chart = d.u16(4) == 5,
            _ => {}
        }
    }
    out
}

fn text_fmt(g: &Globals, n: &Node, size: f32, bold: bool) -> TextFmt {
    let mut f = TextFmt::default();
    if let Some((s, b)) = n.kid(FONT_X).and_then(|x| g.font(x.d.u16(0))) {
        f.size = Some(s).filter(|s| (s - size).abs() > 0.01);
        f.bold = Some(b).filter(|b| *b != bold);
    }
    let auto = n.id == TEXT_REC && n.d.u16(24) & 1 != 0;
    let c = colour(g, n.d.u32(4), n.d.u16(26));
    f.color = Some(c).filter(|c| !auto && *c != TEXT);
    f
}

fn words(n: &Node) -> Option<String> {
    let d = n.kid(SERIES_TEXT)?.d;
    Some(d.text(3, d.u8(2) as usize).0)
}

fn axis_fmt(g: &Globals, n: &Node) -> AxisFmt {
    let mut f = AxisFmt::default();
    if let Some(d) = n.kid(VALUE_RANGE).map(|v| v.d) {
        let auto = d.u16(40);
        let v = |i: usize| Some(d.f64(i * 8)).filter(|v| auto >> i & 1 == 0 && v.is_finite());
        (f.min, f.max, f.major) = (v(0), v(1), v(2));
    }
    if let Some(x) = n.kid(NUM_FORMAT) {
        f.num_fmt = Some(number_format(&g.formats, x.d.u16(0)).0).filter(|c| !c.eq_ignore_ascii_case("general")).unwrap_or_default();
    }
    if let Some((s, b)) = n.kid(FONT_X).and_then(|x| g.font(x.d.u16(0))) {
        f.text.size = Some(s).filter(|s| (s - TEXT_SIZE).abs() > 0.01);
        f.text.bold = Some(b).filter(|b| *b);
    }
    let mut labels = true;
    if let Some(d) = n.kid(TICK).map(|t| t.d) {
        labels = d.u8(2) != 0;
        f.text.color = Some(colour(g, d.u32(4), d.u16(26))).filter(|c| d.u16(24) & 1 == 0 && *c != TEXT);
    }
    // the line after the axis' own AXISLINE
    let own = n.kids.windows(2).find(|w| w[0].id == AXIS_LINE && w[0].d.u16(0) == 0 && w[1].id == LINE_FORMAT);
    f.hidden = !labels && own.is_none_or(|w| w[1].d.u16(8) & 4 == 0 || w[1].d.u16(4) == 5);
    f
}

/// A chart, and whether it has something Tabula leaves out.
pub(super) fn read(wb: &Workbook, g: &Globals, si: usize, found: Found) -> Option<(Chart, bool)> {
    let mut r = found.at;
    let all = tree(&mut r, 0);
    let c = all.iter().find(|n| n.id == CHART)?;
    let mut more = false;
    let parents: Vec<&Node> = c.all(AXIS_PARENT).collect();
    let main = parents.iter().find(|p| p.kid(CHART_FORMAT).is_some())?;
    let groups: Vec<&Node> = parents.iter().flat_map(|p| p.all(CHART_FORMAT)).collect();
    let group = *groups.first()?;
    more |= groups.len() > 1 || group.kids.iter().any(|k| matches!(k.id, THREE_D | DROP_BAR | CHART_LINE));
    let kind_of = |n: &Node| {
        n.kids.iter().find_map(|k| {
            Some(match k.id {
                BAR if k.d.u16(4) & 1 != 0 => (ChartKind::Bar, false),
                BAR => (ChartKind::Column, false),
                LINES => (ChartKind::Line, false),
                PIE if k.d.u16(2) > 0 => (ChartKind::Doughnut, false),
                PIE => (ChartKind::Pie, false),
                AREA => (ChartKind::Area, false),
                SCATTER => (ChartKind::Scatter, k.d.u16(4) & 1 != 0),
                // radar and its filled kind, surfaces, a pie with some of it drawn again beside it
                0x103E => (ChartKind::Line, true),
                0x1040 | 0x103F => (ChartKind::Area, true),
                0x1061 => (ChartKind::Pie, true),
                _ => return None,
            })
        })
    };
    let (kind, other) = kind_of(group)?;
    more |= other;
    let round = kind.is_round();
    let lines = matches!(kind, ChartKind::Line | ChartKind::Scatter);
    let mut ch = Chart { kind, show_title: false, gridlines: false, ..Default::default() };
    let stack = match kind {
        ChartKind::Column | ChartKind::Bar => group.kid(BAR).map_or(0, |b| b.d.u16(4) >> 1 & 3),
        ChartKind::Line => group.kid(LINES).map_or(0, |b| b.d.u16(0) & 3),
        ChartKind::Area => group.kid(AREA).map_or(0, |b| b.d.u16(0) & 3),
        _ => 0,
    };
    ch.grouping = if stack & 2 != 0 { Grouping::Percent } else if stack & 1 != 0 { Grouping::Stacked } else { Grouping::Clustered };
    if let Some(p) = c.kid(SHEET_PROPS).map(|p| p.d) {
        ch.show_hidden = p.u16(0) & 2 == 0;
        ch.blanks = [Blanks::Gap, Blanks::Zero, Blanks::Span][(p.u8(2) as usize).min(2)];
    }
    match c.kid(FRAME) {
        Some(f) => {
            match stroke(g, f.kid(LINE_FORMAT)) {
                Stroke::On(c, _) => ch.area_border = Some(c).filter(|c| *c != LINE),
                Stroke::Off => ch.no_border = true,
                Stroke::Auto => {}
            }
            ch.area_fill = filling(g, f).flatten().filter(|c| *c != 0xFFFFFF);
        }
        None => ch.no_border = true,
    }
    // (automatic is the grey of Excel 2003, or white)
    ch.plot_fill = main.kids.windows(2).find(|w| w[0].id == PLOT_AREA && w[1].id == FRAME).and_then(|w| filling(g, &w[1]).flatten());
    ch.legend = match group.kid(LEGEND) {
        None => LegendPos::None,
        Some(l) => {
            if let Some(t) = l.kid(TEXT_REC) {
                ch.legend_fmt = text_fmt(g, t, TEXT_SIZE, false);
            }
            match l.d.u8(16) {
                0 => LegendPos::Bottom,
                2 => LegendPos::Top,
                4 => LegendPos::Left,
                _ => LegendPos::Right,
            }
        }
    };
    let link = |n: &Node| n.kid(OBJECT_LINK).map_or(0, |o| o.d.u16(0));
    for a in main.all(AXIS_REC) {
        match a.d.u16(0) {
            0 => ch.cat_axis = axis_fmt(g, a),
            1 => {
                ch.val_axis = axis_fmt(g, a);
                ch.gridlines = a.all(AXIS_LINE).any(|l| l.d.u16(0) == 1);
            }
            _ => more = true,
        }
    }
    if !round {
        ch.cat_axis.hidden |= !main.all(AXIS_REC).any(|a| a.d.u16(0) == 0);
        ch.val_axis.hidden |= !main.all(AXIS_REC).any(|a| a.d.u16(0) == 1);
    }
    for t in main.all(TEXT_REC).chain(c.all(TEXT_REC)) {
        let says = words(t).unwrap_or_default();
        let across = (link(t) == 3) != (kind == ChartKind::Bar);
        if matches!(link(t), 2 | 3) && !says.is_empty() {
            *(if across { &mut ch.x_title } else { &mut ch.y_title }) = says;
        }
    }

    // a reference, or a name, whose cells the chart follows
    let mut named = vec![];
    let mut link_of = |n: &Node, part: u8| -> Option<DataRef> {
        let d = n.all(DATA_LINK).find(|k| k.d.u8(0) == part && k.d.u8(1) == 2)?.d;
        let n = d.u16(6) as usize;
        let f = decode(d.0.get(8..8 + n)?, d.from(8 + n), (0, 0), g as &dyn Lookup)?;
        if let Some(r) = DataRef::parse(&f) {
            return Some(r);
        }
        let (name, r) = super::xlsx_charts::name_in(wb, si, &f)?;
        named.push((name, r.clone()));
        Some(r)
    };
    let mut shown = 0;
    for s in c.all(SERIES) {
        // trend lines and error bars are kept as series that belong to another
        if s.kid(SERIES_PARENT).is_some() {
            more = true;
            continue;
        }
        let i = shown;
        shown += 1;
        let Some(vals) = link_of(s, 1) else {
            more = true;
            continue;
        };
        let (name_ref, cats) = (link_of(s, 0), link_of(s, 2));
        let name_text = if name_ref.is_none() { words(s).unwrap_or_default() } else { String::new() };
        let whole = |n: &&Node| n.d.u16(0) == 0xFFFF;
        let own = s.all(DATA_FORMAT).find(whole);
        // what it doesn't say is as for the whole group
        let part = |id: u16| own.and_then(|o| o.kid(id)).or_else(|| group.all(DATA_FORMAT).find_map(|o| o.kid(id)));
        let mut f = SeriesFmt::default();
        let auto = |from: usize, i: usize| indexed(&g.palette, (from + i % 8) as u16);
        let line = stroke(g, part(LINE_FORMAT));
        if lines {
            f.joined = kind == ChartKind::Scatter && !matches!(line, Stroke::Off);
            f.line = match line {
                Stroke::On(c, _) => Some(c),
                Stroke::Auto => auto(32, i),
                Stroke::Off => None,
            };
            f.width = Some(match line {
                Stroke::On(_, w) => w,
                _ => 0.75,
            })
            .filter(|w| !matches!(line, Stroke::Off) && *w != 2.25);
            if let Some(m) = part(MARKER_FORMAT).map(|m| m.d) {
                if m.u16(8) == 0 {
                    f.markers = Some(false);
                } else if m.u16(10) & 1 == 0 {
                    let middle = colour(g, m.u32(4), m.u16(14));
                    // (the line round the markers, when there's none between them)
                    let edge = f.line.unwrap_or(colour(g, m.u32(0), m.u16(12)));
                    f.line = Some(edge);
                    f.fill = Some(middle).filter(|c| *c != edge && m.u16(10) & 0x10 == 0);
                } else if f.line.is_none() {
                    f.line = auto(32, i);
                }
            }
            f.smooth = Some(part(SERIES_FORMAT).is_some_and(|x| x.d.u16(0) & 1 != 0));
        } else {
            let base = own.or_else(|| group.kid(DATA_FORMAT));
            f.fill = match base.and_then(|o| filling(g, o)) {
                Some(c) => c,
                None => auto(24, i).filter(|_| !round),
            };
            if let Stroke::On(c, w) = line {
                if !(round && c == 0xFFFFFF) {
                    (f.line, f.width) = (Some(c), Some(w).filter(|w| *w != 0.75));
                }
            }
        }
        f.labels = Some(part(ATTACHED_LABEL).is_some_and(|l| l.d.u16(0) & 0x57 != 0));
        for p in s.all(DATA_FORMAT).filter(|n| !whole(n)) {
            if let Some(Some(col)) = filling(g, p).filter(|c| round || *c != Some(f.fill.unwrap_or(0xFFFF_FFFF))) {
                f.points.push((p.d.u16(0) as usize, col));
            }
        }
        if round && f.points.is_empty() && own.and_then(|o| filling(g, o)).is_none() {
            // (automatic: each slice the next of the standard colours)
            f.points = (0..vals.cells().len().min(8)).filter_map(|j| Some((j, auto(24, j)?))).collect();
        }
        if round {
            f.fill = None;
        }
        ch.series.push(Series { name_ref, name_text, cats, vals: Some(vals), fmt: f });
    }
    if ch.series.is_empty() {
        return None;
    }
    ch.named = named;
    for t in c.all(TEXT_REC) {
        let says = words(t).unwrap_or_default();
        match link(t) {
            1 if t.d.u16(24) & 0x40 != 0 => {}
            1 if !says.is_empty() => (ch.title, ch.show_title, ch.title_fmt) = (says, true, text_fmt(g, t, TITLE_SIZE, false)),
            1 if ch.series.len() == 1 || round => {
                (ch.auto_title, ch.show_title, ch.title_fmt) = (true, true, text_fmt(g, t, TITLE_SIZE, false));
                ch.title = resolve(wb, &ch).first().map(|d| d.name.clone()).unwrap_or_default();
            }
            4 if ch.series.iter().any(|s| s.fmt.labels == Some(true)) => ch.labels_fmt = text_fmt(g, t, LABEL_SIZE, false),
            _ => {}
        }
    }
    // no series has markers: the chart's own setting
    if kind == ChartKind::Line && ch.series.iter().all(|s| s.fmt.markers == Some(false)) {
        ch.markers = false;
        ch.series.iter_mut().for_each(|s| s.fmt.markers = None);
    }
    // the one of Tabula's own colour schemes that most of its colours are from
    let own = |st: u8| {
        if round {
            ch.series.iter().flat_map(|s| &s.fmt.points).filter(|(j, c)| *c == series_color(st, *j)).count()
        } else {
            ch.series.iter().enumerate().filter(|(i, s)| (if lines { s.fmt.line } else { s.fmt.fill }) == Some(series_color(st, *i))).count()
        }
    };
    ch.style = (0..PALETTES.len() as u8).rev().max_by_key(|s| own(*s)).unwrap_or(0);
    if let Some(v) = ch.series[0].vals.as_ref().map(|v| v.range) {
        ch.by_rows = v.r1 == v.r2 && v.c1 != v.c2;
    }
    super::xlsx_charts::settle(&mut ch);
    ch.source = super::xlsx_charts::infer_source(&ch);
    // its size, and its place
    let pt = |i: usize| c.d.u32(i) as i32 as f32 / 65536.0 / 0.75;
    (ch.w, ch.h) = (pt(8).max(60.0), pt(12).max(40.0));
    if let Some([_, c1, x1, r1, y1, c2, x2, r2, y2]) = found.anchor {
        let sh = &wb.sheets[si];
        let (c1, r1, c2, r2) = (c1 as u32, r1 as u32, (c2 as u32).min(255), r2 as u32);
        (ch.col, ch.row) = (c1, r1);
        (ch.dx, ch.dy) = (sh.col_width(c1) * x1 as f32 / 1024.0, sh.row_height(r1) * y1 as f32 / 256.0);
        let w = (c1..c2).map(|c| sh.col_width(c)).sum::<f32>() + sh.col_width(c2) * x2 as f32 / 1024.0 - ch.dx;
        let h = (r1..r2.min(r1 + 5000)).map(|r| sh.row_height(r)).sum::<f32>() + sh.row_height(r2) * y2 as f32 / 256.0 - ch.dy;
        if w > 1.0 && h > 1.0 {
            (ch.w, ch.h) = (w, h);
        }
    }
    Some((ch, more))
}

/// Puts aside, in a workbook's records, those of charts: a reader that looks only for cells would
/// take the figures a chart keeps for cells of the sheet it's on. True if there were any.
pub(super) fn hide(s: &mut [u8]) -> bool {
    let (mut at, mut depth, mut alone, mut any) = (0, 0, false, false);
    while at + 4 <= s.len() {
        let (id, n) = (u16::from_le_bytes([s[at], s[at + 1]]), u16::from_le_bytes([s[at + 2], s[at + 3]]) as usize);
        let mut mask = depth > 1;
        match id {
            0x809 => {
                depth += 1;
                mask = depth > 1;
                if depth == 1 {
                    alone = s.get(at + 6..at + 8) == Some(&[0x20, 0]);
                }
            }
            0x0A => {
                mask = depth > 1;
                depth -= 1;
            }
            0 if n == 0 => break,
            _ => mask |= alone && depth == 1,
        }
        if mask {
            s[at..at + 2].copy_from_slice(&0x00EFu16.to_le_bytes());
            any = true;
        }
        at += 4 + n;
    }
    any
}

