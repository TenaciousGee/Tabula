//! Charts: model, series detection from a cell range (Excel's rules), and a renderer that turns
//! a chart into simple drawing primitives (SVG path strings and positioned text) for the UI.

use crate::address::{Range, col_to_letters};
use crate::numfmt;
use crate::value::Value;
use crate::workbook::Workbook;

#[derive(Clone, Copy, Debug, PartialEq, Eq, Default)]
pub enum ChartKind {
    #[default]
    Column,
    Bar,
    Line,
    Pie,
    Doughnut,
    Area,
    Scatter,
}

impl ChartKind {
    pub fn name(&self) -> &'static str {
        match self {
            ChartKind::Column => "Column",
            ChartKind::Bar => "Bar",
            ChartKind::Line => "Line",
            ChartKind::Pie => "Pie",
            ChartKind::Doughnut => "Doughnut",
            ChartKind::Area => "Area",
            ChartKind::Scatter => "Scatter",
        }
    }
    pub fn is_round(&self) -> bool {
        matches!(self, ChartKind::Pie | ChartKind::Doughnut)
    }
    pub fn supports_grouping(&self) -> bool {
        matches!(self, ChartKind::Column | ChartKind::Bar | ChartKind::Line | ChartKind::Area)
    }
}

#[derive(Clone, Copy, Debug, PartialEq, Eq, Default)]
pub enum Grouping {
    #[default]
    Clustered,
    Stacked,
    Percent,
}

#[derive(Clone, Copy, Debug, PartialEq, Eq, Default)]
pub enum LegendPos {
    None,
    #[default]
    Right,
    Top,
    Bottom,
    Left,
}

/// A reference to a block of cells on a named sheet.
#[derive(Clone, Debug, PartialEq, Default)]
pub struct DataRef {
    pub sheet: String,
    pub range: Range,
}

impl DataRef {
    pub fn new(sheet: &str, range: Range) -> Self {
        DataRef { sheet: sheet.to_string(), range }
    }
    /// `'My Sheet'!$A$1:$B$5` (absolute, as Excel writes chart references).
    pub fn to_formula(&self) -> String {
        let r = &self.range;
        let a = format!("${}${}", col_to_letters(r.c1), r.r1 + 1);
        let b = format!("${}${}", col_to_letters(r.c2), r.r2 + 1);
        let cells = if r.r1 == r.r2 && r.c1 == r.c2 { a } else { format!("{}:{}", a, b) };
        format!("{}!{}", quote_sheet(&self.sheet), cells)
    }
    pub fn parse(s: &str) -> Option<DataRef> {
        let s = s.trim().trim_start_matches('=');
        let s = s.trim_start_matches('(').trim_end_matches(')');
        let bang = s.rfind('!')?;
        let (sh, rest) = (&s[..bang], &s[bang + 1..]);
        let sh = if sh.starts_with('\'') && sh.ends_with('\'') && sh.len() >= 2 { sh[1..sh.len() - 1].replace("''", "'") } else { sh.to_string() };
        let rest = rest.replace('$', "");
        let range = crate::address::parse_range(&rest)?;
        Some(DataRef { sheet: sh, range })
    }
    pub fn cells(&self) -> Vec<(u32, u32)> {
        let mut v = Vec::new();
        for r in self.range.r1..=self.range.r2 {
            for c in self.range.c1..=self.range.c2 {
                v.push((r, c));
            }
        }
        v
    }
}

pub fn quote_sheet(name: &str) -> String {
    let plain = name.chars().all(|c| c.is_alphanumeric() || c == '_' || c == '.') && !name.chars().next().map(|c| c.is_ascii_digit()).unwrap_or(true);
    if plain { name.to_string() } else { format!("'{}'", name.replace('\'', "''")) }
}

#[derive(Clone, Debug, PartialEq, Default)]
pub struct Series {
    /// Cell holding the series name, or None to use `name_text`.
    pub name_ref: Option<DataRef>,
    pub name_text: String,
    /// Category labels (or X values for scatter charts).
    pub cats: Option<DataRef>,
    pub vals: Option<DataRef>,
    pub fmt: SeriesFmt,
}

/// Formatting of one series (None = automatic).
/// How empty cells show in a chart.
#[derive(Clone, Copy, Debug, PartialEq, Eq, Default)]
pub enum Blanks {
    /// a gap in the line (Excel's default)
    #[default]
    Gap,
    /// as zero
    Zero,
    /// the line joins the points either side
    Span,
}

#[derive(Clone, Debug, PartialEq, Default)]
pub struct SeriesFmt {
    /// Bar / slice / area fill, or marker fill for lines.
    pub fill: Option<u32>,
    /// Line colour (lines, scatter) or border colour (bars, slices).
    pub line: Option<u32>,
    /// Line or border width in points.
    pub width: Option<f32>,
    pub markers: Option<bool>,
    pub labels: Option<bool>,
    /// Colours of single data points (a bar or a pie slice), by point index.
    pub points: Vec<(usize, u32)>,
    /// Left out of the chart by Chart Filters (the data stays in the sheet).
    pub hidden: bool,
    /// Smoothed line (lines and scatter). None: straight.
    pub smooth: Option<bool>,
    /// A scatter chart's points are joined by a line.
    pub joined: bool,
}

impl SeriesFmt {
    pub fn point(&self, j: usize) -> Option<u32> {
        self.points.iter().find(|p| p.0 == j).map(|p| p.1)
    }
}

/// Text formatting: size in points, bold, colour (None = automatic).
#[derive(Clone, Debug, PartialEq, Default)]
pub struct TextFmt {
    pub size: Option<f32>,
    pub bold: Option<bool>,
    pub color: Option<u32>,
}

#[derive(Clone, Debug, PartialEq, Default)]
pub struct AxisFmt {
    pub min: Option<f64>,
    pub max: Option<f64>,
    pub major: Option<f64>,
    /// Number format for the labels; empty = linked to the source cells.
    pub num_fmt: String,
    pub text: TextFmt,
    pub hidden: bool,
}

/// The parts of a chart that can be selected and formatted.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum Element {
    Area,
    Plot,
    Title,
    Legend,
    CatAxis,
    ValAxis,
    Series(usize),
    Labels,
}

#[derive(Clone, Debug, PartialEq)]
pub struct Chart {
    pub kind: ChartKind,
    pub grouping: Grouping,
    pub title: String,
    pub show_title: bool,
    pub legend: LegendPos,
    pub data_labels: bool,
    pub gridlines: bool,
    pub markers: bool,
    pub x_title: String,
    pub y_title: String,
    /// Colour scheme index (see `PALETTES`).
    pub style: u8,
    pub series: Vec<Series>,
    /// The range the chart was built from (for Switch Row/Column and Select Data).
    pub source: Option<DataRef>,
    pub by_rows: bool,
    /// Anchor cell and offset/size in pixels at 100% zoom.
    pub col: u32,
    pub row: u32,
    pub dx: f32,
    pub dy: f32,
    pub w: f32,
    pub h: f32,
    /// Name of the PivotTable this chart follows (a PivotChart), or empty.
    pub pivot: String,
    /// The PivotTable's figures as of its last refresh (PivotCharts only).
    pub pivot_data: Option<PivotSeries>,
    pub title_fmt: TextFmt,
    pub legend_fmt: TextFmt,
    pub labels_fmt: TextFmt,
    pub cat_axis: AxisFmt,
    pub val_axis: AxisFmt,
    pub area_fill: Option<u32>,
    pub area_border: Option<u32>,
    pub no_border: bool,
    pub plot_fill: Option<u32>,
    /// The title follows the series name (Excel's automatic title) until it's edited.
    pub auto_title: bool,
    /// Categories (by position) left out of the chart by Chart Filters.
    pub hidden_cats: Vec<usize>,
    /// Plot data in hidden rows and columns too (Excel's "Show data in hidden rows and columns").
    pub show_hidden: bool,
    /// How empty cells are plotted (Excel's "Show empty cells as").
    pub blanks: Blanks,
    /// The chart exactly as it was in the .xlsx file it came from, kept so that a chart that
    /// hasn't been changed in Tabula is saved back unaltered (only its data references and the
    /// values cached with them are brought up to date).
    pub origin: Origin,
    /// Data given by defined names (such as Sales, or Budget!Sales for a sheet's own), and the
    /// cells they stood for when last worked out. Series follow them as they grow.
    pub named: Vec<(String, DataRef)>,
}

/// Original chart XML and the parts it links to (styles, colours, shapes, images).
pub struct ChartOrigin {
    pub xml: String,
    pub rels: Vec<OrigRel>,
    pub parts: Vec<OrigPart>,
    /// The chart as Tabula read it, without position or data references.
    pub snapshot: Box<Chart>,
}

pub struct OrigPart {
    pub name: String,
    pub data: Vec<u8>,
    pub content_type: String,
    pub rels: Vec<OrigRel>,
}

#[derive(Clone, Debug)]
pub struct OrigRel {
    pub id: String,
    pub ty: String,
    /// Full part name for internal targets, or the target as written for external ones.
    pub target: String,
    pub external: bool,
}

/// Compares equal always, so that it never affects whether two charts are the same.
#[derive(Clone, Default)]
pub struct Origin(pub Option<std::sync::Arc<ChartOrigin>>);

impl PartialEq for Origin {
    fn eq(&self, _: &Self) -> bool {
        true
    }
}

impl std::fmt::Debug for Origin {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        write!(f, "Origin({})", if self.0.is_some() { "xlsx" } else { "none" })
    }
}

impl Chart {
    /// The chart without what can change without the chart itself being edited: where it
    /// sits, its data references (they move with inserted rows, renamed sheets…), cached
    /// names, and Chart Filters (kept separately).
    pub fn normalized(&self) -> Chart {
        let mut c = self.clone();
        c.origin = Origin(None);
        (c.col, c.row, c.dx, c.dy, c.w, c.h) = (0, 0, 0.0, 0.0, 0.0, 0.0);
        c.source = None;
        c.named.clear();
        c.hidden_cats.clear();
        if c.auto_title {
            c.title.clear();
        }
        for s in c.series.iter_mut() {
            // a name read from a cell is just a copy of that cell
            if s.name_ref.is_some() {
                s.name_text.clear();
            }
            s.name_ref = None;
            s.cats = None;
            s.vals = None;
            s.fmt.hidden = false;
        }
        c
    }

    /// Imported from .xlsx and not changed since (apart from position and data references).
    pub fn unchanged_since_import(&self) -> bool {
        match &self.origin.0 {
            Some(o) => *o.snapshot == self.normalized(),
            None => false,
        }
    }
}

#[derive(Clone, Debug, PartialEq, Default)]
pub struct PivotSeries {
    pub cats: Vec<String>,
    pub series: Vec<(String, Vec<Option<f64>>)>,
    pub fmt: String,
}

impl Default for Chart {
    fn default() -> Self {
        Chart {
            kind: ChartKind::Column,
            grouping: Grouping::Clustered,
            title: "Chart Title".into(),
            show_title: true,
            legend: LegendPos::Bottom,
            data_labels: false,
            gridlines: true,
            markers: true,
            x_title: String::new(),
            y_title: String::new(),
            style: 0,
            series: vec![],
            source: None,
            by_rows: false,
            col: 0,
            row: 0,
            dx: 0.0,
            dy: 0.0,
            w: 480.0,
            h: 288.0,
            pivot: String::new(),
            pivot_data: None,
            title_fmt: TextFmt::default(),
            legend_fmt: TextFmt::default(),
            labels_fmt: TextFmt::default(),
            cat_axis: AxisFmt::default(),
            val_axis: AxisFmt::default(),
            area_fill: None,
            area_border: None,
            no_border: false,
            plot_fill: None,
            auto_title: false,
            hidden_cats: vec![],
            show_hidden: false,
            blanks: Blanks::Gap,
            origin: Origin(None),
            named: vec![],
        }
    }
}

pub const PALETTES: [[u32; 6]; 5] = [
    [0x4472C4, 0xED7D31, 0xA5A5A5, 0xFFC000, 0x5B9BD5, 0x70AD47],
    [0x2F5597, 0x4472C4, 0x8FAADC, 0x203864, 0x6E8FCC, 0xB4C7E7],
    [0x548235, 0x70AD47, 0xA9D18E, 0x375623, 0x8FBF6A, 0xC5E0B4],
    [0xC55A11, 0xED7D31, 0xF4B183, 0x843C0C, 0xF19A5B, 0xF8CBAD],
    [0x156082, 0xE97132, 0x196B24, 0x0F9ED5, 0xA02B93, 0x4EA72E],
];
/// The colours of Excel's theme since 2023: what a new chart in a new workbook has.
pub const OFFICE: u8 = 4;
pub const PALETTE_NAMES: [&str; 5] = ["Colourful (2013 to 2022)", "Monochrome Blue", "Monochrome Green", "Monochrome Orange", "Colourful"];

pub fn series_color(style: u8, i: usize) -> u32 {
    let p = &PALETTES[(style as usize) % PALETTES.len()];
    let base = p[i % p.len()];
    if i < p.len() { base } else { shade(base, if (i / p.len()) % 2 == 1 { 0.6 } else { 1.3 }) }
}

fn shade(c: u32, f: f32) -> u32 {
    let ch = |s: u32| -> u32 {
        let v = ((c >> s) & 0xff) as f32;
        let n = if f < 1.0 { v * f } else { v + (255.0 - v) * (f - 1.0) };
        (n.round().clamp(0.0, 255.0) as u32) << s
    };
    ch(16) | ch(8) | ch(0)
}

// ---------------------------------------------------------------------------
// Building series from a range
// ---------------------------------------------------------------------------

fn is_texty(wb: &Workbook, si: usize, r: u32, c: u32) -> bool {
    let sh = &wb.sheets[si];
    matches!(sh.value_ref(r, c), Some(Value::Text(_)))
}

fn is_blank(wb: &Workbook, si: usize, r: u32, c: u32) -> bool {
    let sh = &wb.sheets[si];
    sh.value_ref(r, c).map(|v| v.is_empty() || matches!(v, Value::Text(t) if t.is_empty())).unwrap_or(true)
}

fn is_date_cell(wb: &Workbook, si: usize, r: u32, c: u32) -> bool {
    let sh = &wb.sheets[si];
    matches!(sh.value_ref(r, c), Some(Value::Number(_))) && numfmt::is_date_format(&wb.style(sh.style_id(r, c)).num_fmt)
}

/// Build series the way Excel does when you insert a chart from a selected range.
/// `by_rows`: None lets Tabula decide (series in columns when there are at least as many rows as
/// columns). Returns the series and whether they run along rows.
pub fn build_series(wb: &Workbook, sheet: &str, range: Range, kind: ChartKind, by_rows: Option<bool>) -> (Vec<Series>, bool) {
    let Some(si) = wb.sheet_index(sheet) else { return (vec![], false) };
    let r = range;
    // header row: top row (excluding the first column) is all text or blank, and there is more than one row
    let top_left_blank = is_blank(wb, si, r.r1, r.c1);
    let head_row = r.rows() > 1 && (r.c1..=r.c2).all(|c| is_texty(wb, si, r.r1, c) || is_blank(wb, si, r.r1, c)) && (r.c1..=r.c2).any(|c| is_texty(wb, si, r.r1, c));
    // label column: first column is text/dates in the data rows (or the top-left cell is blank)
    let data_r1 = if head_row { r.r1 + 1 } else { r.r1 };
    let first_col_labels = r.cols() > 1
        && kind != ChartKind::Scatter
        && ((top_left_blank && head_row) || (data_r1..=r.r2).any(|rr| is_texty(wb, si, rr, r.c1)) || (data_r1..=r.r2).all(|rr| is_date_cell(wb, si, rr, r.c1) || is_blank(wb, si, rr, r.c1)));
    let scatter_x = kind == ChartKind::Scatter && r.cols() > 1;
    let has_lab_col = first_col_labels || scatter_x;
    let data_c1 = if has_lab_col { r.c1 + 1 } else { r.c1 };
    let n_rows = r.r2 + 1 - data_r1;
    let n_cols = r.c2 + 1 - data_c1;
    let rows_mode = match by_rows {
        Some(b) => b,
        None => kind != ChartKind::Scatter && n_cols > n_rows,
    };
    let mut out = vec![];
    let has_num = |r1: u32, c1: u32, r2: u32, c2: u32| -> bool {
        let sh = &wb.sheets[si];
        (r1..=r2).any(|rr| (c1..=c2).any(|cc| matches!(sh.value_ref(rr, cc), Some(Value::Number(_)))))
    };
    if !rows_mode {
        let cats = if has_lab_col { Some(DataRef::new(sheet, Range::new(data_r1, r.c1, r.r2, r.c1))) } else { None };
        for c in data_c1..=r.c2 {
            // text-only columns (descriptions, codes) aren't plotted
            if !has_num(data_r1, c, r.r2, c) {
                continue;
            }
            let name_ref = if head_row { Some(DataRef::new(sheet, Range::cell(r.r1, c))) } else { None };
            out.push(Series {
                name_ref,
                name_text: format!("Series{}", out.len() + 1),
                cats: cats.clone(),
                vals: Some(DataRef::new(sheet, Range::new(data_r1, c, r.r2, c))),
                fmt: SeriesFmt::default(),
            });
        }
    } else {
        let cats = if head_row { Some(DataRef::new(sheet, Range::new(r.r1, data_c1, r.r1, r.c2))) } else { None };
        for rr in data_r1..=r.r2 {
            if !has_num(rr, data_c1, rr, r.c2) {
                continue;
            }
            let name_ref = if has_lab_col { Some(DataRef::new(sheet, Range::cell(rr, r.c1))) } else { None };
            out.push(Series {
                name_ref,
                name_text: format!("Series{}", out.len() + 1),
                cats: cats.clone(),
                vals: Some(DataRef::new(sheet, Range::new(rr, data_c1, rr, r.c2))),
                fmt: SeriesFmt::default(),
            });
        }
    }
    (out, rows_mode)
}

/// Resolved series data ready for drawing.
#[derive(Clone, Debug, Default)]
pub struct SeriesData {
    pub name: String,
    pub cats: Vec<String>,
    pub xs: Vec<Option<f64>>,
    pub vals: Vec<Option<f64>>,
    pub fmt: String,
}

pub fn ref_values(wb: &Workbook, r: &DataRef) -> Vec<(Value, String)> {
    ref_values_ex(wb, r, false)
}

/// The values in a chart range. Cells in hidden rows and columns are left out, as Excel
/// plots only visible cells, unless `include_hidden` is set: for a series name (which Excel
/// always shows) or a chart set to show data in hidden rows and columns.
pub fn ref_values_ex(wb: &Workbook, r: &DataRef, include_hidden: bool) -> Vec<(Value, String)> {
    let Some(si) = wb.sheet_index(&r.sheet) else { return vec![] };
    let sh = &wb.sheets[si];
    let mut out = vec![];
    let tall = r.range.rows() >= r.range.cols();
    let (outer, inner) = if tall { (r.range.r1..=r.range.r2, r.range.c1..=r.range.c2) } else { (r.range.c1..=r.range.c2, r.range.r1..=r.range.r2) };
    for a in outer {
        // a multi-row/col label range (e.g. two category columns) joins the parts with a space
        let mut parts = vec![];
        let mut first_v = Value::Empty;
        for b in inner.clone() {
            let (rr, cc) = if tall { (a, b) } else { (b, a) };
            if !include_hidden && (sh.row_hidden(rr) || sh.col_hidden(cc)) {
                continue;
            }
            let v = sh.value(rr, cc);
            let t = wb.display(si, rr, cc).text;
            if first_v.is_empty() {
                first_v = v;
            }
            if !t.trim().is_empty() {
                parts.push(t.trim().to_string());
            }
        }
        // rows hidden by filters are skipped entirely (Excel's default "plot visible cells only")
        let hidden = if tall { sh.row_hidden(a) } else { sh.col_hidden(a) };
        if hidden && !include_hidden {
            continue;
        }
        out.push((first_v, parts.join(" ")));
    }
    out
}

pub fn resolve(wb: &Workbook, ch: &Chart) -> Vec<SeriesData> {
    if let (false, Some(pd)) = (ch.pivot.is_empty(), &ch.pivot_data) {
        return pd.series.iter().map(|(name, vals)| SeriesData { name: name.clone(), cats: pd.cats.clone(), xs: vec![], vals: vals.clone(), fmt: pd.fmt.clone() }).collect();
    }
    let mut out = vec![];
    for (i, s) in ch.series.iter().enumerate() {
        let name = match &s.name_ref {
            Some(r) => ref_values_ex(wb, r, true).into_iter().map(|(_, t)| t).filter(|t| !t.is_empty()).collect::<Vec<_>>().join(" "),
            None => String::new(),
        };
        let name = if name.is_empty() { if s.name_text.is_empty() { format!("Series{}", i + 1) } else { s.name_text.clone() } } else { name };
        let vals_raw = s.vals.as_ref().map(|r| ref_values_ex(wb, r, ch.show_hidden)).unwrap_or_default();
        let fmt = s
            .vals
            .as_ref()
            .and_then(|r| {
                let si = wb.sheet_index(&r.sheet)?;
                let sh = &wb.sheets[si];
                r.cells().into_iter().find(|(rr, cc)| matches!(sh.value_ref(*rr, *cc), Some(Value::Number(_)))).map(|(rr, cc)| wb.style(sh.style_id(rr, cc)).num_fmt.clone())
            })
            .unwrap_or_default();
        let vals: Vec<Option<f64>> = vals_raw
            .iter()
            .map(|(v, _)| match v {
                Value::Number(n) => Some(*n),
                Value::Empty if ch.blanks == Blanks::Zero => Some(0.0),
                _ => None,
            })
            .collect();
        let cats_raw = s.cats.as_ref().map(|r| ref_values_ex(wb, r, ch.show_hidden)).unwrap_or_default();
        let mut cats: Vec<String> = cats_raw.iter().map(|(_, t)| t.clone()).collect();
        let xs: Vec<Option<f64>> = cats_raw.iter().map(|(v, _)| if let Value::Number(n) = v { Some(*n) } else { None }).collect();
        while cats.len() < vals.len() {
            cats.push((cats.len() + 1).to_string());
        }
        out.push(SeriesData { name, cats, xs, vals, fmt });
    }
    out
}

// ---------------------------------------------------------------------------
// Rendering to primitives
// ---------------------------------------------------------------------------

#[derive(Clone, Debug, PartialEq)]
pub struct PathPrim {
    pub d: String,
    pub fill: Option<u32>,
    pub stroke: Option<u32>,
    pub width: f32,
}

#[derive(Clone, Debug, PartialEq)]
pub struct TextPrim {
    pub x: f32,
    pub y: f32,
    pub w: f32,
    pub h: f32,
    pub text: String,
    pub size: f32,
    pub color: u32,
    pub bold: bool,
    /// 0 left, 1 centre, 2 right
    pub align: u8,
    pub rotate: f32,
    pub wrap: bool,
}

/// Where an element sits, for clicking on it.
#[derive(Clone, Debug, PartialEq)]
pub enum Shape {
    Rect(f32, f32, f32, f32),
    /// Pie or doughnut slice; angles clockwise from 12 o'clock, in radians.
    Wedge { cx: f32, cy: f32, r0: f32, r1: f32, a0: f32, a1: f32 },
    Seg(f32, f32, f32, f32),
}

#[derive(Clone, Debug, PartialEq)]
pub struct Hit {
    pub el: Element,
    pub point: Option<usize>,
    pub shape: Shape,
}

#[derive(Clone, Debug, Default)]
pub struct Drawing {
    pub paths: Vec<PathPrim>,
    pub texts: Vec<TextPrim>,
    pub hits: Vec<Hit>,
    /// each line series' path as drawn (smoothed or not), for its selection halo
    pub lines: Vec<(Element, String)>,
}

impl Shape {
    fn bbox(&self) -> (f32, f32, f32, f32) {
        match *self {
            Shape::Rect(x, y, w, h) => (x, y, w, h),
            Shape::Wedge { cx, cy, r1, .. } => (cx - r1, cy - r1, 2.0 * r1, 2.0 * r1),
            Shape::Seg(x1, y1, x2, y2) => (x1.min(x2), y1.min(y2), (x2 - x1).abs(), (y2 - y1).abs()),
        }
    }
    fn contains(&self, px: f32, py: f32) -> bool {
        match *self {
            Shape::Rect(x, y, w, h) => px >= x && px <= x + w && py >= y && py <= y + h,
            Shape::Wedge { cx, cy, r0, r1, a0, a1 } => {
                let (dx, dy) = (px - cx, py - cy);
                let r = (dx * dx + dy * dy).sqrt();
                let mut a = dx.atan2(-dy);
                if a < 0.0 {
                    a += std::f32::consts::TAU;
                }
                r >= r0 && r <= r1 && a >= a0 && a < a1
            }
            Shape::Seg(x1, y1, x2, y2) => {
                let (vx, vy) = (x2 - x1, y2 - y1);
                let l2 = vx * vx + vy * vy;
                let t = if l2 <= 0.0 { 0.0 } else { (((px - x1) * vx + (py - y1) * vy) / l2).clamp(0.0, 1.0) };
                let (qx, qy) = (x1 + t * vx, y1 + t * vy);
                ((px - qx).powi(2) + (py - qy).powi(2)).sqrt() <= 5.0
            }
        }
    }
}

impl Drawing {
    fn hit_rect(&mut self, el: Element, point: Option<usize>, x: f32, y: f32, w: f32, h: f32) {
        self.hits.push(Hit { el, point, shape: Shape::Rect(x, y, w.max(1.0), h.max(1.0)) });
    }
    /// The element (and data point) under a position; the topmost wins.
    pub fn hit(&self, x: f32, y: f32) -> Option<(Element, Option<usize>)> {
        self.hits.iter().rev().find(|h| h.shape.contains(x, y)).map(|h| (h.el, h.point))
    }
    /// Bounding box of an element (or one of its points), for the selection outline.
    pub fn bounds(&self, el: Element, point: Option<usize>) -> Option<(f32, f32, f32, f32)> {
        let mut bb: Option<(f32, f32, f32, f32)> = None;
        for h in self.hits.iter().filter(|h| h.el == el && (point.is_none() || h.point == point)) {
            let (x, y, w, hh) = h.shape.bbox();
            bb = Some(match bb {
                None => (x, y, x + w, y + hh),
                Some((a, b, c, d)) => (a.min(x), b.min(y), c.max(x + w), d.max(y + hh)),
            });
        }
        bb.map(|(a, b, c, d)| (a, b, c - a, d - b))
    }

    /// An outline that follows the selected element's own shape, as Excel draws it: a halo
    /// along a line with a handle at each point, an outline round each bar, slice or label.
    /// Returns (halo path, outline path, handle centres).
    pub fn selection(&self, el: Element, point: Option<usize>) -> (String, String, Vec<(f32, f32)>) {
        let hits: Vec<&Hit> = self.hits.iter().filter(|h| h.el == el && (point.is_none() || h.point == point)).collect();
        // a line (or the top of an area): its segments belong to the whole series
        let segs: Vec<&Hit> = self.hits.iter().filter(|h| h.el == el && matches!(h.shape, Shape::Seg(..))).collect();
        let is_line = !segs.is_empty();
        let (mut halo, mut outline, mut handles) = (String::new(), String::new(), vec![]);
        if let Some((_, d)) = self.lines.iter().find(|(e, _)| *e == el).filter(|_| point.is_none()) {
            halo = d.clone();
        } else if is_line && point.is_none() {
            for h in &segs {
                if let Shape::Seg(x1, y1, x2, y2) = h.shape {
                    halo.push_str(&format!("M {:.1} {:.1} L {:.1} {:.1} ", x1, y1, x2, y2));
                }
            }
        }
        for h in hits {
            match h.shape {
                // on a line the point boxes become handles
                Shape::Rect(x, y, w, hh) if is_line => {
                    if h.point.is_some() {
                        handles.push((x + w / 2.0, y + hh / 2.0));
                    }
                }
                Shape::Rect(x, y, w, hh) => {
                    outline.push_str(&rect_d(x - 1.5, y - 1.5, w + 3.0, hh + 3.0));
                    outline.push(' ');
                }
                Shape::Wedge { cx, cy, r0, r1, a0, a1 } => {
                    let mut pts = circle_pts(cx, cy, r1 + 1.5, a0, a1);
                    if r0 > 0.0 {
                        pts.extend(circle_pts(cx, cy, (r0 - 1.5).max(0.0), a1, a0));
                    } else {
                        pts.push((cx, cy));
                    }
                    outline.push_str(&poly_d(&pts, true));
                    outline.push(' ');
                }
                Shape::Seg(..) => {}
            }
        }
        // a few hundred handles would only hide the line
        if handles.len() > 200 {
            handles.clear();
        }
        (halo, outline, handles)
    }
}

const TEXT: u32 = 0x595959;
const GRID: u32 = 0xD9D9D9;
const AXIS: u32 = 0xBFBFBF;

/// Approximate width of text in pixels (proportional sans at `size` px).
pub fn text_w(s: &str, size: f32) -> f32 {
    s.chars()
        .map(|c| match c {
            'i' | 'j' | 'l' | '\'' | '|' | '!' | '.' | ',' | ':' | ';' | 'I' => 0.27,
            'f' | 't' | 'r' | ' ' | '(' | ')' | '-' => 0.35,
            'm' | 'w' | 'M' | 'W' => 0.88,
            c if c.is_ascii_uppercase() => 0.68,
            c if c.is_ascii_digit() => 0.62,
            '£' | '$' | '€' | '%' => 0.66,
            _ => 0.56,
        })
        .sum::<f32>()
        * size
}

pub(crate) fn fit_text(s: &str, size: f32, max_w: f32) -> String {
    if text_w(s, size) <= max_w {
        return s.to_string();
    }
    let mut out = String::new();
    for ch in s.chars() {
        if text_w(&(out.clone() + &ch.to_string() + "…"), size) > max_w {
            break;
        }
        out.push(ch);
    }
    if out.is_empty() { String::new() } else { out + "…" }
}

pub(crate) fn rect_d(x: f32, y: f32, w: f32, h: f32) -> String {
    format!("M {:.1} {:.1} L {:.1} {:.1} L {:.1} {:.1} L {:.1} {:.1} Z", x, y, x + w, y, x + w, y + h, x, y + h)
}

fn poly_d(pts: &[(f32, f32)], close: bool) -> String {
    let mut s = String::new();
    for (i, (x, y)) in pts.iter().enumerate() {
        s.push_str(if i == 0 { "M " } else { " L " });
        s.push_str(&format!("{:.1} {:.1}", x, y));
    }
    if close {
        s.push_str(" Z");
    }
    s
}

/// A smoothed line through the points (Catmull-Rom curves, close to Excel's smoothed lines).
fn smooth_d(pts: &[(f32, f32)]) -> String {
    if pts.len() < 3 {
        return poly_d(pts, false);
    }
    let mut s = format!("M {:.1} {:.1}", pts[0].0, pts[0].1);
    for i in 0..pts.len() - 1 {
        let p0 = pts[i.saturating_sub(1)];
        let (p1, p2) = (pts[i], pts[i + 1]);
        let p3 = pts[(i + 2).min(pts.len() - 1)];
        let k = 1.0 / 6.0;
        let c1 = (p1.0 + (p2.0 - p0.0) * k, p1.1 + (p2.1 - p0.1) * k);
        let c2 = (p2.0 - (p3.0 - p1.0) * k, p2.1 - (p3.1 - p1.1) * k);
        s.push_str(&format!(" C {:.1} {:.1} {:.1} {:.1} {:.1} {:.1}", c1.0, c1.1, c2.0, c2.1, p2.0, p2.1));
    }
    s
}

fn circle_pts(cx: f32, cy: f32, r: f32, a0: f32, a1: f32) -> Vec<(f32, f32)> {
    let n = (((a1 - a0).abs() / std::f32::consts::TAU) * 96.0).ceil().max(2.0) as usize;
    (0..=n).map(|i| a0 + (a1 - a0) * i as f32 / n as f32).map(|a| (cx + r * a.sin(), cy - r * a.cos())).collect()
}

/// "Nice" axis scale: (min, max, step).
pub fn nice_scale(lo: f64, hi: f64, max_ticks: usize) -> (f64, f64, f64) {
    let (mut lo, mut hi) = (lo, hi);
    if (hi - lo).abs() < 1e-12 {
        if hi == 0.0 {
            hi = 1.0;
        } else if hi > 0.0 {
            lo = 0.0;
        } else {
            hi = 0.0;
        }
    }
    let span = hi - lo;
    let raw = span / max_ticks.max(2) as f64;
    let mag = 10f64.powf(raw.log10().floor());
    let norm = raw / mag;
    let step = if norm <= 1.0 { 1.0 } else if norm <= 2.0 { 2.0 } else if norm <= 2.5 { 2.5 } else if norm <= 5.0 { 5.0 } else { 10.0 } * mag;
    let nlo = (lo / step).floor() * step;
    let mut nhi = (hi / step).ceil() * step;
    if nhi <= nlo {
        nhi = nlo + step;
    }
    (nlo, nhi, step)
}

/// Apply an axis's fixed bounds and major unit on top of the automatic scale.
fn fixed_scale(auto: (f64, f64, f64), ax: &AxisFmt, max_ticks: usize) -> (f64, f64, f64) {
    let (mut lo, mut hi, mut step) = auto;
    if ax.min.is_some() || ax.max.is_some() {
        lo = ax.min.unwrap_or(lo);
        hi = ax.max.unwrap_or(hi);
        if hi <= lo {
            hi = lo + step.max(1e-9);
        }
        if ax.major.is_none() {
            step = nice_scale(lo, hi, max_ticks).2;
        }
    }
    if let Some(m) = ax.major.filter(|m| *m > 0.0) {
        step = if (hi - lo) / m > 200.0 { (hi - lo) / 200.0 } else { m };
    }
    (lo, hi, step)
}

/// A number format without its text section (accounting formats end with one).
fn numeric_sections(fmt: &str) -> String {
    let mut parts = vec![];
    let mut cur = String::new();
    let mut q = false;
    for ch in fmt.chars() {
        if ch == '"' {
            q = !q;
        }
        if ch == ';' && !q {
            parts.push(std::mem::take(&mut cur));
        } else {
            cur.push(ch);
        }
    }
    parts.push(cur);
    parts.retain(|p| !p.contains('@'));
    parts.truncate(2);
    parts.join(";")
}

fn fmt_axis(v: f64, fmt: &str, step: f64) -> String {
    let v = if v.abs() < step * 1e-9 { 0.0 } else { v };
    let fmt = numeric_sections(fmt);
    let fmt = fmt.as_str();
    if !fmt.is_empty() && fmt != "General" {
        let t = numfmt::format_number(v, fmt).text;
        let t = t.trim().to_string();
        let t: String = t.split_whitespace().collect::<Vec<_>>().join(" ");
        return if t == "-" || t == "£ -" { "0".into() } else { t };
    }
    // as many decimals as the step needs: a step of 2.5 shows 7.5, not 8
    let dec = (0..=10usize).find(|d| {
        let m = step * 10f64.powi(*d as i32);
        (m - m.round()).abs() < 1e-6 * m.abs().max(1.0)
    }).unwrap_or(2);
    let s = format!("{:.*}", dec, v);
    if v.abs() >= 10000.0 && dec == 0 { numfmt::format_number(v, "#,##0").text } else { s }
}

fn fmt_label(v: f64, fmt: &str) -> String {
    let fmt = numeric_sections(fmt);
    let fmt = fmt.as_str();
    if fmt.is_empty() || fmt == "General" {
        crate::value::number_to_string((v * 100.0).round() / 100.0)
    } else {
        let t = numfmt::format_number(v, fmt).text;
        t.split_whitespace().collect::<Vec<_>>().join(" ")
    }
}

struct Area {
    x: f32,
    y: f32,
    w: f32,
    h: f32,
}

/// Points to pixels at the chart's zoom.
fn pt(size: f32, z: f32) -> f32 {
    size * 4.0 / 3.0 * z
}

/// Fill colour of a series (bars, slices, areas; marker fill for lines).
pub fn fill_of(ch: &Chart, i: usize) -> u32 {
    ch.series.get(i).and_then(|s| s.fmt.fill.or(if matches!(ch.kind, ChartKind::Line | ChartKind::Scatter) { s.fmt.line } else { None })).unwrap_or_else(|| series_color(ch.style, i))
}

/// Line colour of a line or scatter series.
pub fn line_of(ch: &Chart, i: usize) -> u32 {
    ch.series.get(i).and_then(|s| s.fmt.line.or(s.fmt.fill)).unwrap_or_else(|| series_color(ch.style, i))
}

/// Colour of one pie slice / data point.
pub fn point_color(ch: &Chart, si: usize, j: usize) -> u32 {
    let f = ch.series.get(si).map(|s| s.fmt.clone()).unwrap_or_default();
    if let Some(c) = f.point(j) {
        return c;
    }
    if ch.kind.is_round() {
        return f.fill.unwrap_or_else(|| series_color(ch.style, j));
    }
    fill_of(ch, si)
}

fn labels_on(ch: &Chart, si: usize) -> bool {
    ch.series.get(si).and_then(|s| s.fmt.labels).unwrap_or(ch.data_labels)
}

fn label_style(ch: &Chart, z: f32) -> (f32, u32, bool) {
    (pt(ch.labels_fmt.size.unwrap_or(8.0), z), ch.labels_fmt.color.unwrap_or(TEXT), ch.labels_fmt.bold.unwrap_or(false))
}

fn axis_style(ax: &AxisFmt, z: f32) -> (f32, u32, bool) {
    (pt(ax.text.size.unwrap_or(9.0), z), ax.text.color.unwrap_or(TEXT), ax.text.bold.unwrap_or(false))
}

/// The chart's elements with their names, as listed in the Format pane.
pub fn elements(ch: &Chart, data: &[SeriesData]) -> Vec<(Element, String)> {
    let mut v = vec![(Element::Area, "Chart Area".to_string())];
    if !ch.kind.is_round() {
        v.push((Element::Plot, "Plot Area".into()));
    }
    v.push((Element::Title, "Chart Title".into()));
    v.push((Element::Legend, "Legend".into()));
    if !ch.kind.is_round() {
        let (c, a) = match ch.kind {
            ChartKind::Bar => ("Vertical (Category) Axis", "Horizontal (Value) Axis"),
            ChartKind::Scatter => ("Horizontal (Value) Axis", "Vertical (Value) Axis"),
            _ => ("Horizontal (Category) Axis", "Vertical (Value) Axis"),
        };
        v.push((Element::CatAxis, c.into()));
        v.push((Element::ValAxis, a.into()));
    }
    let n = if ch.pivot_data.is_some() && !ch.pivot.is_empty() { data.len() } else { ch.series.len() };
    for i in 0..n {
        let name = data.get(i).map(|d| d.name.clone()).unwrap_or_else(|| format!("Series{}", i + 1));
        v.push((Element::Series(i), format!("Series \"{}\"", name)));
    }
    v.push((Element::Labels, "Data Labels".into()));
    v
}

/// The title as shown: an automatic title follows the (first) series name.
pub fn title_text(ch: &Chart, data: &[SeriesData]) -> String {
    if ch.auto_title {
        if let Some(d) = data.first() {
            if data.len() == 1 || ch.kind.is_round() {
                return d.name.clone();
            }
        }
    }
    ch.title.clone()
}

/// Render a chart into primitives inside a `w` × `h` box.
/// Draw a chart, leaving out the series and categories hidden by Chart Filters. Colours stay
/// as they were, and hit regions refer to the original series and point numbers.
pub fn render(wb: &Workbook, ch: &Chart, w: f32, h: f32, zoom: f32) -> Drawing {
    let all = resolve(wb, ch);
    let filtered = ch.series.iter().any(|s| s.fmt.hidden) || !ch.hidden_cats.is_empty();
    if !filtered {
        return render_inner(ch, all, w, h, zoom);
    }
    let line_kind = matches!(ch.kind, ChartKind::Line | ChartKind::Scatter);
    let keep: Vec<usize> = (0..all.len()).filter(|i| !ch.series.get(*i).map(|s| s.fmt.hidden).unwrap_or(false)).collect();
    let ncat = all.iter().map(|s| s.vals.len().max(s.cats.len())).max().unwrap_or(0);
    let kc: Vec<usize> = (0..ncat).filter(|j| !ch.hidden_cats.contains(j)).collect();
    let mut f = ch.clone();
    f.series = keep
        .iter()
        .map(|&i| {
            let mut s = ch.series.get(i).cloned().unwrap_or_default();
            if s.fmt.fill.is_none() && (!line_kind || s.fmt.line.is_none()) {
                s.fmt.fill = Some(series_color(ch.style, i));
            }
            if ch.kind.is_round() {
                s.fmt.points = kc.iter().enumerate().map(|(nj, &j)| (nj, point_color(ch, i, j))).collect();
                s.fmt.fill = None;
            } else {
                s.fmt.points = kc.iter().enumerate().filter_map(|(nj, &j)| s.fmt.point(j).map(|c| (nj, c))).collect();
            }
            s
        })
        .collect();
    let pick = |v: &Vec<Option<f64>>| kc.iter().filter_map(|&j| v.get(j).cloned()).collect::<Vec<_>>();
    let data: Vec<SeriesData> = keep
        .iter()
        .map(|&i| {
            let s = &all[i];
            SeriesData { name: s.name.clone(), cats: kc.iter().filter_map(|&j| s.cats.get(j).cloned()).collect(), xs: pick(&s.xs), vals: pick(&s.vals), fmt: s.fmt.clone() }
        })
        .collect();
    let mut d = render_inner(&f, data, w, h, zoom);
    for hit in d.hits.iter_mut() {
        if let Element::Series(k) = hit.el {
            hit.el = Element::Series(keep.get(k).copied().unwrap_or(k));
        }
        if let Some(p) = hit.point {
            hit.point = Some(kc.get(p).copied().unwrap_or(p));
        }
    }
    d
}

/// Category labels of a chart (for the Chart Filters list).
pub fn category_labels(wb: &Workbook, ch: &Chart) -> Vec<String> {
    let all = resolve(wb, ch);
    all.iter().max_by_key(|s| s.cats.len()).map(|s| s.cats.clone()).unwrap_or_default()
}

fn render_inner(ch: &Chart, data: Vec<SeriesData>, w: f32, h: f32, zoom: f32) -> Drawing {
    let mut d = Drawing::default();
    let z = zoom.max(0.25);
    let fs = 12.0 * z; // default axis/legend text
    let pad = 10.0 * z;
    let border = if ch.no_border { None } else { Some(ch.area_border.unwrap_or(GRID)) };
    d.paths.push(PathPrim { d: rect_d(0.5, 0.5, w - 1.0, h - 1.0), fill: Some(ch.area_fill.unwrap_or(0xFFFFFF)), stroke: border, width: 1.0 });
    d.hit_rect(Element::Area, None, 0.0, 0.0, w, h);
    let mut top = pad;
    let title = title_text(ch, &data);
    if ch.show_title && !title.is_empty() {
        let ts = pt(ch.title_fmt.size.unwrap_or(14.0), z);
        let tw = text_w(&title, ts).min(w - 2.0 * pad);
        d.texts.push(TextPrim { x: pad, y: top, w: w - 2.0 * pad, h: ts * 1.4, text: fit_text(&title, ts, w - 2.0 * pad), size: ts, color: ch.title_fmt.color.unwrap_or(TEXT), bold: ch.title_fmt.bold.unwrap_or(false), align: 1, rotate: 0.0, wrap: false });
        d.hit_rect(Element::Title, None, (w - tw) / 2.0 - 4.0, top, tw + 8.0, ts * 1.4);
        top += ts * 1.4 + 4.0 * z;
    }
    let mut area = Area { x: pad, y: top, w: w - 2.0 * pad, h: h - top - pad };
    if data.is_empty() || data.iter().all(|s| s.vals.iter().all(|v| v.is_none())) {
        d.texts.push(TextPrim { x: 0.0, y: h / 2.0 - fs, w, h: fs * 2.0, text: if data.is_empty() { "Select Data to add a series".into() } else { "No numeric data to plot".into() }, size: fs, color: 0x8C8C8C, bold: false, align: 1, rotate: 0.0, wrap: false });
        return d;
    }
    let line_kind = matches!(ch.kind, ChartKind::Line | ChartKind::Scatter);
    let legend_items: Vec<(String, u32)> = if ch.kind.is_round() {
        let s = data.iter().max_by_key(|s| s.cats.len()).unwrap_or(&data[0]);
        s.cats.iter().enumerate().map(|(i, c)| (c.clone(), point_color(ch, 0, i))).collect()
    } else {
        data.iter().enumerate().map(|(i, s)| (s.name.clone(), if line_kind { line_of(ch, i) } else { fill_of(ch, i) })).collect()
    };
    layout_legend(&mut d, ch, &legend_items, &mut area, z, line_kind);
    match ch.kind {
        ChartKind::Pie | ChartKind::Doughnut => draw_round(&mut d, ch, &data, &area, z),
        ChartKind::Scatter => draw_scatter(&mut d, ch, &data, &area, fs, z),
        _ => draw_cartesian(&mut d, ch, &data, &area, fs, z),
    }
    d
}

fn layout_legend(d: &mut Drawing, ch: &Chart, items: &[(String, u32)], area: &mut Area, z: f32, line_key: bool) {
    let pos = ch.legend;
    if pos == LegendPos::None || items.is_empty() {
        return;
    }
    let fs = pt(ch.legend_fmt.size.unwrap_or(9.0), z);
    let tc = ch.legend_fmt.color.unwrap_or(TEXT);
    let bold = ch.legend_fmt.bold.unwrap_or(false);
    let key = 9.0 * z;
    let row_h = fs * 1.5;
    let gap = 6.0 * z;
    let put_key = |d: &mut Drawing, x: f32, y: f32, c: u32| {
        if line_key {
            d.paths.push(PathPrim { d: format!("M {:.1} {:.1} L {:.1} {:.1}", x - 3.0 * z, y + key / 2.0, x + key + 3.0 * z, y + key / 2.0), fill: None, stroke: Some(c), width: 2.25 * z });
        } else {
            d.paths.push(PathPrim { d: rect_d(x, y, key, key), fill: Some(c), stroke: None, width: 0.0 });
        }
    };
    match pos {
        LegendPos::Right | LegendPos::Left => {
            let max_w = items.iter().map(|(t, _)| text_w(t, fs)).fold(0.0, f32::max).min(area.w * 0.35);
            let lw = key + gap + max_w + 8.0 * z;
            let total_h = row_h * items.len() as f32;
            let y0 = area.y + ((area.h - total_h) / 2.0).max(0.0);
            let x0 = if pos == LegendPos::Right { area.x + area.w - lw } else { area.x };
            let mut shown = 0;
            for (i, (t, c)) in items.iter().enumerate() {
                let y = y0 + i as f32 * row_h;
                if y + row_h > area.y + area.h + 1.0 {
                    break;
                }
                put_key(d, x0, y + (row_h - key) / 2.0, *c);
                d.texts.push(TextPrim { x: x0 + key + gap, y, w: max_w + 4.0, h: row_h, text: fit_text(t, fs, max_w), size: fs, color: tc, bold, align: 0, rotate: 0.0, wrap: false });
                shown += 1;
            }
            d.hit_rect(Element::Legend, None, x0 - 4.0, y0, lw, row_h * shown as f32);
            if pos == LegendPos::Right {
                area.w -= lw + 6.0 * z;
            } else {
                area.x += lw + 6.0 * z;
                area.w -= lw + 6.0 * z;
            }
        }
        LegendPos::Top | LegendPos::Bottom => {
            let mut rows: Vec<Vec<(String, u32, f32)>> = vec![vec![]];
            let mut cur = 0.0;
            for (t, c) in items {
                let iw = key + gap + text_w(t, fs).min(area.w * 0.6) + 14.0 * z;
                if cur + iw > area.w && !rows.last().unwrap().is_empty() {
                    rows.push(vec![]);
                    cur = 0.0;
                }
                rows.last_mut().unwrap().push((t.clone(), *c, iw));
                cur += iw;
            }
            rows.truncate(3);
            let lh = rows.len() as f32 * row_h;
            let y0 = if pos == LegendPos::Top { area.y } else { area.y + area.h - lh };
            let mut minx = f32::MAX;
            let mut maxx = f32::MIN;
            for (ri, row) in rows.iter().enumerate() {
                let tw: f32 = row.iter().map(|r| r.2).sum();
                let mut x = area.x + ((area.w - tw) / 2.0).max(0.0);
                minx = minx.min(x);
                maxx = maxx.max(x + tw);
                let y = y0 + ri as f32 * row_h;
                for (t, c, iw) in row {
                    put_key(d, x, y + (row_h - key) / 2.0, *c);
                    d.texts.push(TextPrim { x: x + key + gap, y, w: iw - key - gap, h: row_h, text: fit_text(t, fs, iw - key - gap - 10.0 * z), size: fs, color: tc, bold, align: 0, rotate: 0.0, wrap: false });
                    x += iw;
                }
            }
            d.hit_rect(Element::Legend, None, minx - 4.0, y0, maxx - minx + 4.0, lh);
            if pos == LegendPos::Top {
                area.y += lh + 4.0 * z;
            }
            area.h -= lh + 4.0 * z;
        }
        LegendPos::None => {}
    }
}

/// A pie of the first series, or a doughnut with a ring for each, the first innermost.
fn draw_round(d: &mut Drawing, ch: &Chart, data: &[SeriesData], a: &Area, z: f32) {
    let r = (a.w.min(a.h) / 2.0 - 4.0).max(10.0);
    if ch.kind != ChartKind::Doughnut {
        return draw_ring(d, ch, 0, &data[0], a, (0.0, r), z);
    }
    let hole = r * 0.5;
    let wide = (r - hole) / data.len() as f32;
    for (si, s) in data.iter().enumerate() {
        draw_ring(d, ch, si, s, a, (hole + wide * si as f32, hole + wide * (si + 1) as f32), z);
    }
}

fn draw_ring(d: &mut Drawing, ch: &Chart, si: usize, s: &SeriesData, a: &Area, (inner, r): (f32, f32), z: f32) {
    let vals: Vec<f64> = s.vals.iter().map(|v| v.unwrap_or(0.0).abs()).collect();
    let total: f64 = vals.iter().sum();
    if total <= 0.0 {
        return;
    }
    let (cx, cy) = (a.x + a.w / 2.0, a.y + a.h / 2.0);
    let f = ch.series.get(si).map(|s| s.fmt.clone()).unwrap_or_default();
    let edge = f.line.unwrap_or(0xFFFFFF);
    let ew = f.width.map(|w| pt(w, z)).unwrap_or(1.0);
    let (lfs, lcol, lbold) = label_style(ch, z);
    let mut ang = 0.0f32;
    for (i, v) in vals.iter().enumerate() {
        if *v <= 0.0 {
            continue;
        }
        let sweep = (*v / total) as f32 * std::f32::consts::TAU;
        let mut pts = circle_pts(cx, cy, r, ang, ang + sweep);
        if inner > 0.0 {
            let mut inn = circle_pts(cx, cy, inner, ang, ang + sweep);
            inn.reverse();
            pts.extend(inn);
        } else {
            pts.insert(0, (cx, cy));
        }
        d.paths.push(PathPrim { d: poly_d(&pts, true), fill: Some(point_color(ch, si, i)), stroke: Some(edge), width: ew });
        d.hits.push(Hit { el: Element::Series(si), point: Some(i), shape: Shape::Wedge { cx, cy, r0: inner, r1: r, a0: ang, a1: ang + sweep } });
        if labels_on(ch, si) {
            let mid = ang + sweep / 2.0;
            let lr = if inner > 0.0 { (r + inner) / 2.0 } else { r * 0.65 };
            let (lx, ly) = (cx + lr * mid.sin(), cy - lr * mid.cos());
            let t = format!("{:.0}%", v / total * 100.0);
            let col = if ch.labels_fmt.color.is_some() { lcol } else { 0xFFFFFF };
            d.texts.push(TextPrim { x: lx - 30.0, y: ly - lfs * 0.75, w: 60.0, h: lfs * 1.5, text: t, size: lfs, color: col, bold: ch.labels_fmt.bold.unwrap_or(true) || lbold, align: 1, rotate: 0.0, wrap: false });
            d.hit_rect(Element::Labels, None, lx - 14.0, ly - lfs * 0.75, 28.0, lfs * 1.5);
        }
        ang += sweep;
    }
}

fn draw_scatter(d: &mut Drawing, ch: &Chart, data: &[SeriesData], a: &Area, _fs: f32, z: f32) {
    let pts: Vec<Vec<(f64, f64)>> = data
        .iter()
        .map(|s| {
            s.vals
                .iter()
                .enumerate()
                .filter_map(|(i, v)| {
                    let x = if s.xs.iter().any(|x| x.is_some()) { s.xs.get(i).copied().flatten()? } else { (i + 1) as f64 };
                    Some((x, (*v)?))
                })
                .collect()
        })
        .collect();
    let all: Vec<&(f64, f64)> = pts.iter().flatten().collect();
    if all.is_empty() {
        return;
    }
    let (xlo, xhi) = all.iter().fold((f64::MAX, f64::MIN), |(a, b), p| (a.min(p.0), b.max(p.0)));
    let (ylo, yhi) = all.iter().fold((f64::MAX, f64::MIN), |(a, b), p| (a.min(p.1), b.max(p.1)));
    let (xlo, xhi, xstep) = fixed_scale(nice_scale(xlo.min(0.0), xhi, 6), &ch.cat_axis, 6);
    let (ylo, yhi, ystep) = fixed_scale(nice_scale(ylo.min(0.0), yhi, 6), &ch.val_axis, 6);
    let yfmt = if ch.val_axis.num_fmt.is_empty() { data[0].fmt.clone() } else { ch.val_axis.num_fmt.clone() };
    let (yfs, ycol, ybold) = axis_style(&ch.val_axis, z);
    let (xfs, xcol, xbold) = axis_style(&ch.cat_axis, z);
    let ylabels: Vec<String> = ticks(ylo, yhi, ystep).iter().map(|v| fmt_axis(*v, &yfmt, ystep)).collect();
    let lab_w = if ch.val_axis.hidden { 0.0 } else { ylabels.iter().map(|t| text_w(t, yfs)).fold(0.0, f32::max) + 6.0 * z };
    let ytitle_w = if ch.y_title.is_empty() { 0.0 } else { yfs * 1.6 };
    let xtitle_h = if ch.x_title.is_empty() { 0.0 } else { xfs * 1.6 };
    let xlab_h = if ch.cat_axis.hidden { 2.0 } else { xfs * 1.8 };
    let p = Area { x: a.x + lab_w + ytitle_w, y: a.y + yfs * 0.6, w: (a.w - lab_w - ytitle_w - 8.0 * z).max(10.0), h: (a.h - xlab_h - xtitle_h - yfs * 0.6).max(10.0) };
    if let Some(pf) = ch.plot_fill {
        d.paths.push(PathPrim { d: rect_d(p.x, p.y, p.w, p.h), fill: Some(pf), stroke: None, width: 0.0 });
    }
    d.hit_rect(Element::Plot, None, p.x, p.y, p.w, p.h);
    let mx = |x: f64| p.x + ((x - xlo) / (xhi - xlo)) as f32 * p.w;
    let my = |y: f64| p.y + p.h - ((y - ylo) / (yhi - ylo)) as f32 * p.h;
    let mut grid = String::new();
    for (i, v) in ticks(ylo, yhi, ystep).iter().enumerate() {
        let y = my(*v);
        if ch.gridlines {
            grid.push_str(&format!("M {:.1} {:.1} L {:.1} {:.1} ", p.x, y, p.x + p.w, y));
        }
        if !ch.val_axis.hidden {
            d.texts.push(TextPrim { x: a.x + ytitle_w, y: y - yfs * 0.75, w: lab_w - 6.0 * z, h: yfs * 1.5, text: ylabels[i].clone(), size: yfs, color: ycol, bold: ybold, align: 2, rotate: 0.0, wrap: false });
        }
    }
    if !ch.val_axis.hidden {
        d.hit_rect(Element::ValAxis, None, a.x + ytitle_w, p.y - yfs, lab_w, p.h + 2.0 * yfs);
    }
    for v in ticks(xlo, xhi, xstep) {
        let x = mx(v);
        if ch.gridlines {
            grid.push_str(&format!("M {:.1} {:.1} L {:.1} {:.1} ", x, p.y, x, p.y + p.h));
        }
        if !ch.cat_axis.hidden {
            d.texts.push(TextPrim { x: x - 40.0, y: p.y + p.h + 3.0 * z, w: 80.0, h: xfs * 1.5, text: fmt_axis(v, &ch.cat_axis.num_fmt, xstep), size: xfs, color: xcol, bold: xbold, align: 1, rotate: 0.0, wrap: false });
        }
    }
    if !ch.cat_axis.hidden {
        d.hit_rect(Element::CatAxis, None, p.x - 10.0, p.y + p.h + 2.0, p.w + 20.0, xfs * 1.6);
    }
    if !grid.is_empty() {
        d.paths.push(PathPrim { d: grid, fill: None, stroke: Some(GRID), width: 1.0 });
    }
    axis_titles(d, ch, a, &p, z);
    let (lfs, lcol, lbold) = label_style(ch, z);
    for (si, s) in pts.iter().enumerate() {
        let mut m = String::new();
        let fill = fill_of(ch, si);
        let line = line_of(ch, si);
        let f = ch.series.get(si).map(|s| s.fmt.clone()).unwrap_or_default();
        if f.joined && s.len() > 1 {
            let at: Vec<(f32, f32)> = s.iter().map(|(x, y)| (mx(*x), my(*y))).collect();
            let dd = if f.smooth == Some(true) { smooth_d(&at) } else { poly_d(&at, false) };
            for w in at.windows(2) {
                d.hits.push(Hit { el: Element::Series(si), point: None, shape: Shape::Seg(w[0].0, w[0].1, w[1].0, w[1].1) });
            }
            d.lines.push((Element::Series(si), dd.clone()));
            d.paths.push(PathPrim { d: dd, fill: None, stroke: Some(line), width: f.width.map(|w| pt(w, z)).unwrap_or(2.25 * z) });
        }
        let bare = f.joined && f.markers == Some(false);
        for (x, y) in s.iter().filter(|_| !bare) {
            m.push_str(&marker_d(mx(*x), my(*y), 3.5 * z));
            d.hit_rect(Element::Series(si), None, mx(*x) - 5.0, my(*y) - 5.0, 10.0, 10.0);
        }
        d.paths.push(PathPrim { d: m, fill: Some(fill), stroke: Some(line), width: 1.0 });
        if labels_on(ch, si) {
            for (x, y) in s {
                d.texts.push(TextPrim { x: mx(*x) - 40.0, y: my(*y) - lfs * 2.1, w: 80.0, h: lfs * 1.5, text: fmt_label(*y, &data[si].fmt), size: lfs, color: lcol, bold: lbold, align: 1, rotate: 0.0, wrap: false });
            }
        }
    }
}

fn marker_d(x: f32, y: f32, r: f32) -> String {
    let pts = circle_pts(x, y, r, 0.0, std::f32::consts::TAU);
    poly_d(&pts[..pts.len() - 1], true) + " "
}

fn ticks(lo: f64, hi: f64, step: f64) -> Vec<f64> {
    let n = ((hi - lo) / step + 1e-9).floor() as i64;
    (0..=n.clamp(0, 200)).map(|i| lo + step * i as f64).collect()
}

fn axis_titles(d: &mut Drawing, ch: &Chart, a: &Area, p: &Area, z: f32) {
    // the horizontal title belongs to the category axis, except on bar charts
    let (hx, vx) = if ch.kind == ChartKind::Bar { (&ch.val_axis, &ch.cat_axis) } else { (&ch.cat_axis, &ch.val_axis) };
    let (h_el, v_el) = if ch.kind == ChartKind::Bar { (Element::ValAxis, Element::CatAxis) } else { (Element::CatAxis, Element::ValAxis) };
    if !ch.x_title.is_empty() {
        let (fs, col, _) = axis_style(hx, z);
        d.texts.push(TextPrim { x: p.x, y: a.y + a.h - fs * 1.5, w: p.w, h: fs * 1.5, text: fit_text(&ch.x_title, fs, p.w), size: fs, color: col, bold: true, align: 1, rotate: 0.0, wrap: false });
        d.hit_rect(h_el, None, p.x + p.w / 2.0 - text_w(&ch.x_title, fs) / 2.0, a.y + a.h - fs * 1.5, text_w(&ch.x_title, fs), fs * 1.5);
    }
    if !ch.y_title.is_empty() {
        let (fs, col, _) = axis_style(vx, z);
        let len = p.h;
        let cx = a.x + fs * 0.75;
        let cy = p.y + p.h / 2.0;
        d.texts.push(TextPrim { x: cx - len / 2.0, y: cy - fs * 0.75, w: len, h: fs * 1.5, text: fit_text(&ch.y_title, fs, len), size: fs, color: col, bold: true, align: 1, rotate: -90.0, wrap: false });
        let tl = text_w(&ch.y_title, fs).min(len);
        d.hit_rect(v_el, None, a.x, cy - tl / 2.0, fs * 1.5, tl);
    }
}

fn draw_cartesian(d: &mut Drawing, ch: &Chart, data: &[SeriesData], a: &Area, _fs: f32, z: f32) {
    let horiz = ch.kind == ChartKind::Bar;
    let ncat = data.iter().map(|s| s.vals.len()).max().unwrap_or(0).max(1);
    let cats: Vec<String> = (0..ncat)
        .map(|i| {
            let s = &data[0];
            match (ch.cat_axis.num_fmt.is_empty(), s.xs.get(i).copied().flatten()) {
                (false, Some(x)) => fmt_label(x, &ch.cat_axis.num_fmt),
                _ => s.cats.get(i).cloned().unwrap_or_else(|| (i + 1).to_string()),
            }
        })
        .collect();
    let stacked = ch.grouping != Grouping::Clustered;
    let pct = ch.grouping == Grouping::Percent;
    let pos_tot: Vec<f64> = (0..ncat).map(|i| data.iter().map(|s| s.vals.get(i).copied().flatten().unwrap_or(0.0).max(0.0)).sum()).collect();
    let neg_tot: Vec<f64> = (0..ncat).map(|i| data.iter().map(|s| s.vals.get(i).copied().flatten().unwrap_or(0.0).min(0.0)).sum()).collect();
    let abs_tot: Vec<f64> = (0..ncat).map(|i| pos_tot[i] - neg_tot[i]).collect();
    let val = |si: usize, i: usize| -> Option<f64> {
        let v = data[si].vals.get(i).copied().flatten()?;
        Some(if pct { if abs_tot[i] > 0.0 { v / abs_tot[i] } else { 0.0 } } else { v })
    };
    let (mut lo, mut hi) = (0.0f64, 0.0f64);
    if stacked {
        for i in 0..ncat {
            let (p, n) = if pct { (if abs_tot[i] > 0.0 { pos_tot[i] / abs_tot[i] } else { 0.0 }, if abs_tot[i] > 0.0 { neg_tot[i] / abs_tot[i] } else { 0.0 }) } else { (pos_tot[i], neg_tot[i]) };
            hi = hi.max(p);
            lo = lo.min(n);
        }
    } else {
        for si in 0..data.len() {
            for i in 0..ncat {
                if let Some(v) = val(si, i) {
                    hi = hi.max(v);
                    lo = lo.min(v);
                }
            }
        }
        if matches!(ch.kind, ChartKind::Line) {
            let all: Vec<f64> = (0..data.len()).flat_map(|si| (0..ncat).filter_map(move |i| val(si, i))).collect();
            let mn = all.iter().cloned().fold(f64::MAX, f64::min);
            let mx = all.iter().cloned().fold(f64::MIN, f64::max);
            if mn > 0.0 && (mx - mn) < mn * 0.2 {
                lo = mn;
            }
        }
    }
    let auto = if pct { (lo.min(0.0).floor().max(-1.0), if hi > 0.0 { 1.0 } else { 0.0 }, 0.1) } else { nice_scale(lo, hi, if horiz { 6 } else { 7 }) };
    let (vlo, vhi, step) = fixed_scale(auto, &ch.val_axis, if horiz { 6 } else { 7 });
    let vfmt = if !ch.val_axis.num_fmt.is_empty() { ch.val_axis.num_fmt.clone() } else if pct { "0%".to_string() } else { data[0].fmt.clone() };
    let tv = ticks(vlo, vhi, step);
    let vlabels: Vec<String> = tv.iter().map(|v| fmt_axis(*v, &vfmt, step)).collect();
    let (vfs, vcol, vbold) = axis_style(&ch.val_axis, z);
    let (cfs, ccol, cbold) = axis_style(&ch.cat_axis, z);
    let vhid = ch.val_axis.hidden;
    let chid = ch.cat_axis.hidden;
    let ytitle_w = if ch.y_title.is_empty() { 0.0 } else { vfs.max(cfs) * 1.6 };
    let xtitle_h = if ch.x_title.is_empty() { 0.0 } else { vfs.max(cfs) * 1.6 };
    let vrow = vfs * 1.5;
    let crow = cfs * 1.5;
    let band_of = |pw: f32| pw / ncat as f32;
    let max_cat = cats.iter().map(|c| text_w(c, cfs)).fold(0.0, f32::max);
    // plot area
    let (p, wrap, rotate) = if !horiz {
        let lab_w = if vhid { 0.0 } else { vlabels.iter().map(|t| text_w(t, vfs)).fold(0.0, f32::max) + 6.0 * z };
        let pw = (a.w - lab_w - ytitle_w - 4.0 * z).max(10.0);
        let band = band_of(pw);
        let too_long = max_cat > band - 4.0;
        let wrap = too_long && band >= 44.0 * z && max_cat <= (band - 4.0) * 2.0;
        let rotate = too_long && !wrap;
        let cat_h = if chid { 2.0 } else if rotate { (max_cat.min(90.0 * z) * 0.71 + cfs).max(crow) } else if wrap { crow * 2.0 } else { crow };
        (Area { x: a.x + ytitle_w + lab_w, y: a.y + vfs * 0.6, w: pw, h: (a.h - cat_h - xtitle_h - vfs * 0.6 - 2.0 * z).max(10.0) }, wrap, rotate)
    } else {
        let lab_w = if chid { 0.0 } else { max_cat.min(a.w * 0.35) + 8.0 * z };
        let last_half = if vhid { 0.0 } else { vlabels.last().map(|t| text_w(t, vfs) / 2.0).unwrap_or(0.0) };
        let vh = if vhid { 2.0 } else { vrow };
        (Area { x: a.x + ytitle_w + lab_w, y: a.y + vfs * 0.4, w: (a.w - lab_w - ytitle_w - last_half.max(14.0 * z) - 2.0).max(10.0), h: (a.h - vh - xtitle_h - vfs * 0.4).max(10.0) }, false, false)
    };
    if let Some(pf) = ch.plot_fill {
        d.paths.push(PathPrim { d: rect_d(p.x, p.y, p.w, p.h), fill: Some(pf), stroke: None, width: 0.0 });
    }
    d.hit_rect(Element::Plot, None, p.x, p.y, p.w, p.h);
    let span = (vhi - vlo).max(1e-12);
    let vpos = |v: f64| -> f32 { if horiz { p.x + ((v - vlo) / span) as f32 * p.w } else { p.y + p.h - ((v - vlo) / span) as f32 * p.h } };
    let band = if horiz { p.h / ncat as f32 } else { p.w / ncat as f32 };
    let bstart = |i: usize| -> f32 { if horiz { p.y + p.h - (i + 1) as f32 * band } else { p.x + i as f32 * band } };
    // gridlines + value labels
    let mut grid = String::new();
    for (k, v) in tv.iter().enumerate() {
        let q = vpos(*v);
        if ch.gridlines {
            if horiz {
                grid.push_str(&format!("M {:.1} {:.1} L {:.1} {:.1} ", q, p.y, q, p.y + p.h));
            } else {
                grid.push_str(&format!("M {:.1} {:.1} L {:.1} {:.1} ", p.x, q, p.x + p.w, q));
            }
        }
        if vhid {
            continue;
        }
        if horiz {
            d.texts.push(TextPrim { x: q - 45.0 * z, y: p.y + p.h + 3.0 * z, w: 90.0 * z, h: vrow, text: vlabels[k].clone(), size: vfs, color: vcol, bold: vbold, align: 1, rotate: 0.0, wrap: false });
        } else {
            d.texts.push(TextPrim { x: a.x + ytitle_w, y: q - vrow / 2.0, w: p.x - a.x - ytitle_w - 6.0 * z, h: vrow, text: vlabels[k].clone(), size: vfs, color: vcol, bold: vbold, align: 2, rotate: 0.0, wrap: false });
        }
    }
    if !vhid {
        if horiz {
            d.hit_rect(Element::ValAxis, None, p.x - 10.0, p.y + p.h + 2.0, p.w + 20.0, vrow);
        } else {
            d.hit_rect(Element::ValAxis, None, a.x + ytitle_w, p.y - vrow / 2.0, p.x - a.x - ytitle_w, p.h + vrow);
        }
    }
    if !grid.is_empty() {
        d.paths.push(PathPrim { d: grid, fill: None, stroke: Some(GRID), width: 1.0 });
    }
    let zero = vpos(0.0f64.clamp(vlo, vhi));
    let axis_d = if horiz { format!("M {:.1} {:.1} L {:.1} {:.1}", zero, p.y, zero, p.y + p.h) } else { format!("M {:.1} {:.1} L {:.1} {:.1}", p.x, zero, p.x + p.w, zero) };
    // category labels (thinned out when crowded)
    if !chid {
        if !horiz {
            let every = if rotate { ((cfs * 1.7) / band).ceil().max(1.0) as usize } else { 1 };
            let mut bottom = p.y + p.h + crow;
            for (i, c) in cats.iter().enumerate() {
                if i % every != 0 {
                    continue;
                }
                let cx = bstart(i) + band / 2.0;
                if rotate {
                    let len = text_w(c, cfs).min(90.0 * z) + 4.0;
                    let t = fit_text(c, cfs, 90.0 * z);
                    let r = len / 2.0 * 0.7071;
                    d.texts.push(TextPrim { x: cx - r - len / 2.0, y: p.y + p.h + 4.0 * z + r - crow / 2.0, w: len, h: crow, text: t, size: cfs, color: ccol, bold: cbold, align: 2, rotate: -45.0, wrap: false });
                    bottom = bottom.max(p.y + p.h + 4.0 * z + 2.0 * r);
                } else if wrap {
                    d.texts.push(TextPrim { x: bstart(i) + 1.0, y: p.y + p.h + 3.0 * z, w: band - 2.0, h: crow * 2.0, text: c.clone(), size: cfs, color: ccol, bold: cbold, align: 1, rotate: 0.0, wrap: true });
                    bottom = bottom.max(p.y + p.h + crow * 2.0);
                } else {
                    d.texts.push(TextPrim { x: bstart(i), y: p.y + p.h + 3.0 * z, w: band, h: crow, text: fit_text(c, cfs, band), size: cfs, color: ccol, bold: cbold, align: 1, rotate: 0.0, wrap: false });
                }
            }
            d.hit_rect(Element::CatAxis, None, p.x, p.y + p.h + 2.0, p.w, bottom - p.y - p.h);
        } else {
            let every = ((crow * 0.9) / band).ceil().max(1.0) as usize;
            for (i, c) in cats.iter().enumerate() {
                if i % every != 0 {
                    continue;
                }
                d.texts.push(TextPrim { x: a.x + ytitle_w, y: bstart(i) + (band - crow) / 2.0, w: p.x - a.x - ytitle_w - 6.0 * z, h: crow, text: fit_text(c, cfs, p.x - a.x - ytitle_w - 8.0 * z), size: cfs, color: ccol, bold: cbold, align: 2, rotate: 0.0, wrap: false });
            }
            d.hit_rect(Element::CatAxis, None, a.x + ytitle_w, p.y, p.x - a.x - ytitle_w, p.h);
        }
    }
    axis_titles(d, ch, a, &p, z);
    let (lfs, lcol, lbold) = label_style(ch, z);
    let ns = data.len();
    match ch.kind {
        ChartKind::Column | ChartKind::Bar => {
            let (bw, offset_of): (f32, Box<dyn Fn(usize) -> f32>) = if stacked {
                let bw = band / 2.5;
                (bw, Box::new(move |_| (band - bw) / 2.0))
            } else {
                let bw = band / (ns as f32 + 2.19);
                let lead = bw * 2.19 / 2.0;
                (bw, Box::new(move |si| lead + si as f32 * bw))
            };
            let mut pos_acc = vec![0.0f64; ncat];
            let mut neg_acc = vec![0.0f64; ncat];
            for si in 0..ns {
                let col = fill_of(ch, si);
                let f = ch.series.get(si).map(|s| s.fmt.clone()).unwrap_or_default();
                let mut dd = String::new();
                let mut singles: Vec<(String, u32)> = vec![];
                let mut labels = vec![];
                for i in 0..ncat {
                    let Some(v) = val(si, i) else { continue };
                    let (b0, b1) = if stacked {
                        if v >= 0.0 {
                            let b = pos_acc[i];
                            pos_acc[i] += v;
                            (b, b + v)
                        } else {
                            let b = neg_acc[i];
                            neg_acc[i] += v;
                            (b, b + v)
                        }
                    } else {
                        (0.0, v)
                    };
                    let (q0, q1) = (vpos(b0.clamp(vlo, vhi)), vpos(b1.clamp(vlo, vhi)));
                    let o = bstart(i) + offset_of(si);
                    let label = fmt_label(data[si].vals[i].unwrap_or(0.0), &data[si].fmt);
                    let lab_col = if ch.labels_fmt.color.is_some() { lcol } else if stacked { 0xFFFFFF } else { TEXT };
                    let rect = if horiz {
                        let (x0, x1) = (q0.min(q1), q0.max(q1));
                        if labels_on(ch, si) {
                            labels.push(TextPrim { x: if stacked { (x0 + x1) / 2.0 - 40.0 } else { x1 + 3.0 * z }, y: o + bw / 2.0 - lfs * 0.7, w: 80.0, h: lfs * 1.4, text: label, size: lfs, color: lab_col, bold: lbold, align: if stacked { 1 } else { 0 }, rotate: 0.0, wrap: false });
                        }
                        (x0, o, (x1 - x0).max(0.5), bw)
                    } else {
                        let (y0, y1) = (q0.min(q1), q0.max(q1));
                        if labels_on(ch, si) {
                            let ly = if stacked { (y0 + y1) / 2.0 - lfs * 0.7 } else if v >= 0.0 { y0 - lfs * 1.5 } else { y1 + 1.0 };
                            labels.push(TextPrim { x: o + bw / 2.0 - 50.0, y: ly, w: 100.0, h: lfs * 1.4, text: label, size: lfs, color: lab_col, bold: lbold, align: 1, rotate: 0.0, wrap: false });
                        }
                        (o, y0, bw, (y1 - y0).max(0.5))
                    };
                    match f.point(i) {
                        Some(pc) => singles.push((rect_d(rect.0, rect.1, rect.2, rect.3), pc)),
                        None => {
                            dd.push_str(&rect_d(rect.0, rect.1, rect.2, rect.3));
                            dd.push(' ');
                        }
                    }
                    d.hit_rect(Element::Series(si), Some(i), rect.0, rect.1, rect.2, rect.3);
                }
                let stroke = f.line;
                let sw = f.width.map(|w| pt(w, z)).unwrap_or(1.0);
                d.paths.push(PathPrim { d: dd, fill: Some(col), stroke, width: sw });
                for (pd, pc) in singles {
                    d.paths.push(PathPrim { d: pd, fill: Some(pc), stroke, width: sw });
                }
                for l in &labels {
                    d.hit_rect(Element::Labels, None, l.x + l.w / 2.0 - text_w(&l.text, lfs) / 2.0, l.y, text_w(&l.text, lfs), l.h);
                }
                d.texts.extend(labels);
            }
        }
        ChartKind::Line | ChartKind::Area => {
            let mut acc = vec![0.0f64; ncat];
            let mut prev_top: Vec<(f32, f32)> = (0..ncat).map(|i| (bstart(i) + band / 2.0, vpos(0.0f64.clamp(vlo, vhi)))).collect();
            for si in 0..ns {
                let f = ch.series.get(si).map(|s| s.fmt.clone()).unwrap_or_default();
                let mut pts: Vec<Option<(f32, f32)>> = vec![];
                for i in 0..ncat {
                    let x = bstart(i) + band / 2.0;
                    match val(si, i) {
                        Some(v) => {
                            let t = if stacked { acc[i] + v } else { v };
                            if stacked {
                                acc[i] = t;
                            }
                            pts.push(Some((x, vpos(t.clamp(vlo, vhi)))));
                        }
                        None => pts.push(if stacked { Some((x, vpos(acc[i].clamp(vlo, vhi)))) } else { None }),
                    }
                }
                if ch.kind == ChartKind::Area {
                    let top: Vec<(f32, f32)> = pts.iter().enumerate().map(|(i, p)| p.unwrap_or(prev_top[i])).collect();
                    let mut poly = top.clone();
                    let base: Vec<(f32, f32)> = if stacked { prev_top.iter().rev().cloned().collect() } else { vec![(top.last().unwrap().0, zero), (top[0].0, zero)] };
                    poly.extend(base);
                    d.paths.push(PathPrim { d: poly_d(&poly, true), fill: Some(fill_of(ch, si)), stroke: f.line, width: f.width.map(|w| pt(w, z)).unwrap_or(1.0) });
                    for w in top.windows(2) {
                        d.hits.push(Hit { el: Element::Series(si), point: None, shape: Shape::Seg(w[0].0, w[0].1, w[1].0, w[1].1) });
                    }
                    for (i, (x, y)) in top.iter().enumerate() {
                        let yb = if stacked { prev_top[i].1 } else { zero };
                        d.hit_rect(Element::Series(si), Some(i), x - band / 2.0, y.min(yb), band, (yb - y).abs());
                    }
                    prev_top = top;
                } else {
                    let lc = line_of(ch, si);
                    // the line in runs of points: an empty cell breaks it unless set to connect
                    let mut runs: Vec<Vec<(f32, f32)>> = vec![vec![]];
                    for p in &pts {
                        match p {
                            Some(q) => runs.last_mut().unwrap().push(*q),
                            None if ch.blanks == Blanks::Span => {}
                            None => runs.push(vec![]),
                        }
                    }
                    let smooth = f.smooth.unwrap_or(false);
                    let mut dd = String::new();
                    for run in runs.iter().filter(|r| !r.is_empty()) {
                        dd.push_str(&if smooth { smooth_d(run) } else { poly_d(run, false) });
                        dd.push(' ');
                        for w in run.windows(2) {
                            d.hits.push(Hit { el: Element::Series(si), point: None, shape: Shape::Seg(w[0].0, w[0].1, w[1].0, w[1].1) });
                        }
                    }
                    d.lines.push((Element::Series(si), dd.clone()));
                    d.paths.push(PathPrim { d: dd, fill: None, stroke: Some(lc), width: f.width.map(|w| pt(w, z)).unwrap_or(2.25 * z) });
                    if f.markers.unwrap_or(ch.markers) && ncat <= 60 {
                        let mf = fill_of(ch, si);
                        let mut m = String::new();
                        for (j, p) in pts.iter().enumerate() {
                            if let Some((x, y)) = p {
                                match f.point(j) {
                                    Some(pc) => d.paths.push(PathPrim { d: marker_d(*x, *y, 3.0 * z), fill: Some(pc), stroke: Some(pc), width: 1.0 }),
                                    None => m.push_str(&marker_d(*x, *y, 3.0 * z)),
                                }
                            }
                        }
                        d.paths.push(PathPrim { d: m, fill: Some(mf), stroke: Some(lc), width: 1.0 });
                    }
                    for (j, p) in pts.iter().enumerate() {
                        if let Some((x, y)) = p {
                            d.hit_rect(Element::Series(si), Some(j), x - 5.0, y - 5.0, 10.0, 10.0);
                        }
                    }
                }
                if labels_on(ch, si) {
                    for (i, p) in pts.iter().enumerate() {
                        if let (Some((x, y)), Some(v)) = (p, data[si].vals.get(i).copied().flatten()) {
                            let t = fmt_label(v, &data[si].fmt);
                            d.hit_rect(Element::Labels, None, x - text_w(&t, lfs) / 2.0, y - lfs * 1.8, text_w(&t, lfs), lfs * 1.4);
                            d.texts.push(TextPrim { x: x - 50.0, y: y - lfs * 1.8, w: 100.0, h: lfs * 1.4, text: t, size: lfs, color: lcol, bold: lbold, align: 1, rotate: 0.0, wrap: false });
                        }
                    }
                }
            }
        }
        _ => {}
    }
    d.paths.push(PathPrim { d: axis_d, fill: None, stroke: Some(AXIS), width: 1.0 });
}

// ---------------------------------------------------------------------------
// Editing chart elements (the Format pane)
// ---------------------------------------------------------------------------

fn parse_hex(v: &str) -> Option<u32> {
    let t = v.trim().trim_start_matches('#');
    if t.len() == 6 { u32::from_str_radix(t, 16).ok() } else { None }
}

fn parse_colour(v: &str) -> Result<Option<u32>, String> {
    match v.trim() {
        "" | "auto" => Ok(None),
        t => parse_hex(t).map(Some).ok_or_else(|| format!("'{}' isn't a colour", t)),
    }
}

fn parse_opt_num(v: &str) -> Result<Option<f64>, String> {
    let t = v.trim();
    if t.is_empty() || t.eq_ignore_ascii_case("auto") {
        return Ok(None);
    }
    let clean: String = t.chars().filter(|c| !matches!(c, ',' | '£' | '$' | '€' | ' ')).collect();
    let (num, pct) = match clean.strip_suffix('%') {
        Some(n) => (n.to_string(), true),
        None => (clean, false),
    };
    num.parse::<f64>().map(|n| Some(if pct { n / 100.0 } else { n })).map_err(|_| format!("'{}' isn't a number. Leave it blank for Auto.", t))
}

fn parse_size(v: &str) -> Result<Option<f32>, String> {
    match parse_opt_num(v)? {
        None => Ok(None),
        Some(n) if (1.0..=200.0).contains(&n) => Ok(Some(n as f32)),
        Some(_) => Err("Font sizes are between 1 and 200 points.".into()),
    }
}

fn parse_bool(v: &str) -> bool {
    matches!(v.trim(), "1" | "true" | "yes" | "on")
}

/// Parse a reference typed in the Format pane, e.g. `=Sheet1!$B$1`, `'My Sheet'!A2:A9` or `B2:B9`
/// (which means the chart's own sheet).
pub fn parse_ref_text(text: &str, default_sheet: &str) -> Option<DataRef> {
    let t = text.trim().trim_start_matches('=');
    if t.contains('!') {
        DataRef::parse(t)
    } else {
        crate::address::parse_range(&t.replace('$', "")).map(|r| DataRef::new(default_sheet, r))
    }
}

/// Change one property of a chart element. Keys are prefixed by the element they belong to
/// (s- series, p-fill:N point, t- title, l- legend, x-/y- category/value axis, a- chart area,
/// pl- plot area, d- data labels). Returns an error message for invalid input.
pub fn apply_prop(ch: &mut Chart, el: Element, key: &str, value: &str, default_sheet: &str) -> Result<(), String> {
    let text = |f: &mut TextFmt, k: &str, v: &str| -> Result<bool, String> {
        match k {
            "size" => f.size = parse_size(v)?,
            "bold" => f.bold = Some(parse_bool(v)),
            "color" => f.color = parse_colour(v)?,
            _ => return Ok(false),
        }
        Ok(true)
    };
    match el {
        Element::Series(i) => {
            let Some(s) = ch.series.get_mut(i) else { return Err("That series no longer exists.".into()) };
            match key {
                "s-name" => {
                    let t = value.trim();
                    if t.starts_with('=') {
                        let r = parse_ref_text(t, default_sheet).ok_or("That reference isn't valid. Enter a cell such as =Sheet1!$B$1, or type the name itself.")?;
                        s.name_ref = Some(r);
                    } else {
                        s.name_ref = None;
                        s.name_text = t.to_string();
                    }
                }
                "s-vals" => {
                    let r = parse_ref_text(value, default_sheet).ok_or("That reference isn't valid. Enter a range such as =Sheet1!$B$2:$B$13.")?;
                    s.vals = Some(r);
                }
                "s-cats" => {
                    s.cats = if value.trim().is_empty() { None } else { Some(parse_ref_text(value, default_sheet).ok_or("That reference isn't valid. Enter a range such as =Sheet1!$A$2:$A$13, or leave it blank.")?) };
                }
                "s-fill" => s.fmt.fill = parse_colour(value)?,
                "s-line" => s.fmt.line = parse_colour(value)?,
                "s-width" => s.fmt.width = parse_opt_num(value)?.map(|n| (n as f32).clamp(0.25, 20.0)),
                "s-markers" => s.fmt.markers = Some(parse_bool(value)),
                "s-joined" => s.fmt.joined = parse_bool(value),
                "s-smooth" => s.fmt.smooth = Some(parse_bool(value)),
                "s-labels" => s.fmt.labels = Some(parse_bool(value)),
                "s-shown" => s.fmt.hidden = !parse_bool(value),
                k if k.starts_with("p-fill:") => {
                    let j: usize = k[7..].parse().map_err(|_| "bad point")?;
                    s.fmt.points.retain(|p| p.0 != j);
                    if let Some(c) = parse_colour(value)? {
                        s.fmt.points.push((j, c));
                        s.fmt.points.sort();
                    }
                }
                _ => return Err(format!("Unknown series property {}", key)),
            }
            // a series given its own references no longer follows Switch Row/Column
            if matches!(key, "s-vals" | "s-cats") {
                ch.source = None;
            }
        }
        Element::Title => match key {
            "t-show" => ch.show_title = parse_bool(value),
            "t-text" => {
                ch.title = value.to_string();
                ch.auto_title = false;
                ch.show_title = true;
            }
            k if k.starts_with("t-") => {
                if !text(&mut ch.title_fmt, &k[2..], value)? {
                    return Err(format!("Unknown title property {}", k));
                }
            }
            _ => return Err(format!("Unknown title property {}", key)),
        },
        Element::Legend => match key {
            "l-pos" => {
                ch.legend = match value {
                    "none" => LegendPos::None,
                    "top" => LegendPos::Top,
                    "left" => LegendPos::Left,
                    "right" => LegendPos::Right,
                    _ => LegendPos::Bottom,
                }
            }
            k if k.starts_with("l-") => {
                if !text(&mut ch.legend_fmt, &k[2..], value)? {
                    return Err(format!("Unknown legend property {}", k));
                }
            }
            _ => return Err(format!("Unknown legend property {}", key)),
        },
        Element::CatAxis | Element::ValAxis => {
            let is_val = el == Element::ValAxis;
            let k = key.get(2..).unwrap_or("");
            // which of the stored titles this axis shows
            let horizontal = (ch.kind == ChartKind::Bar) == is_val;
            match k {
                "title" => {
                    if horizontal {
                        ch.x_title = value.trim().to_string();
                    } else {
                        ch.y_title = value.trim().to_string();
                    }
                }
                "grid" => ch.gridlines = parse_bool(value),
                _ => {
                    let ax = if is_val { &mut ch.val_axis } else { &mut ch.cat_axis };
                    match k {
                        "min" => ax.min = parse_opt_num(value)?,
                        "max" => ax.max = parse_opt_num(value)?,
                        "major" => {
                            let m = parse_opt_num(value)?;
                            if m.map(|m| m <= 0.0).unwrap_or(false) {
                                return Err("The major unit must be greater than zero.".into());
                            }
                            ax.major = m;
                        }
                        "fmt" => ax.num_fmt = value.trim().to_string(),
                        "hide" => ax.hidden = parse_bool(value),
                        other => {
                            if !text(&mut ax.text, other, value)? {
                                return Err(format!("Unknown axis property {}", key));
                            }
                        }
                    }
                    if let (Some(a), Some(b)) = (ax.min, ax.max) {
                        if b <= a {
                            return Err("The maximum must be greater than the minimum.".into());
                        }
                    }
                }
            }
        }
        Element::Area => match key {
            "a-fill" => ch.area_fill = parse_colour(value)?,
            "a-border" => {
                if value == "none" {
                    ch.no_border = true;
                } else {
                    ch.no_border = false;
                    ch.area_border = parse_colour(value)?;
                }
            }
            "a-style" => ch.style = value.parse::<u8>().unwrap_or(0) % PALETTES.len() as u8,
            _ => return Err(format!("Unknown chart area property {}", key)),
        },
        Element::Plot => match key {
            "pl-fill" => ch.plot_fill = parse_colour(value)?,
            _ => return Err(format!("Unknown plot area property {}", key)),
        },
        Element::Labels => match key {
            "d-show" => {
                ch.data_labels = parse_bool(value);
                for s in ch.series.iter_mut() {
                    s.fmt.labels = None;
                }
            }
            k if k.starts_with("d-") => {
                if !text(&mut ch.labels_fmt, &k[2..], value)? {
                    return Err(format!("Unknown data label property {}", k));
                }
            }
            _ => return Err(format!("Unknown data label property {}", key)),
        },
    }
    Ok(())
}

/// Series built from a multiple selection: areas covering the same rows (such as A1:A13 and
/// E1:E13) are read as columns; areas covering the same columns are read as rows.
pub fn build_series_areas(wb: &Workbook, sheet: &str, areas: &[Range], kind: ChartKind) -> Option<(Vec<Series>, bool)> {
    let si = wb.sheet_index(sheet)?;
    if areas.is_empty() {
        return None;
    }
    let same_rows = areas.iter().all(|a| a.r1 == areas[0].r1 && a.r2 == areas[0].r2);
    let same_cols = areas.iter().all(|a| a.c1 == areas[0].c1 && a.c2 == areas[0].c2);
    if !same_rows && !same_cols {
        return None;
    }
    let rows_mode = !same_rows;
    // the lines (columns, or rows) of the selection, in order
    let mut lines: Vec<u32> = areas.iter().flat_map(|a| if rows_mode { a.r1..=a.r2 } else { a.c1..=a.c2 }).collect();
    lines.sort();
    lines.dedup();
    let (lo, hi) = if rows_mode { (areas[0].c1, areas[0].c2) } else { (areas[0].r1, areas[0].r2) };
    let at = |line: u32, k: u32| -> (u32, u32) { if rows_mode { (line, k) } else { (k, line) } };
    let sh = &wb.sheets[si];
    let texty = |line: u32, k: u32| { let (r, c) = at(line, k); is_texty(wb, si, r, c) };
    let blank = |line: u32, k: u32| { let (r, c) = at(line, k); is_blank(wb, si, r, c) };
    let num = |line: u32, k: u32| { let (r, c) = at(line, k); matches!(sh.value_ref(r, c), Some(Value::Number(_))) };
    let head = hi > lo && lines.iter().all(|l| texty(*l, lo) || blank(*l, lo)) && lines.iter().any(|l| texty(*l, lo));
    let d1 = if head { lo + 1 } else { lo };
    let first = lines[0];
    let label_line = lines.len() > 1 && kind != ChartKind::Scatter && ((d1..=hi).any(|k| texty(first, k)) || (d1..=hi).all(|k| { let (r, c) = at(first, k); is_date_cell(wb, si, r, c) || is_blank(wb, si, r, c) }));
    let label_line = label_line || (kind == ChartKind::Scatter && lines.len() > 1);
    let rng = |line: u32, a: u32, b: u32| -> Range { if rows_mode { Range::new(line, a, line, b) } else { Range::new(a, line, b, line) } };
    let cats = if label_line { Some(DataRef::new(sheet, rng(first, d1, hi))) } else { None };
    let mut out = vec![];
    for l in lines.iter().skip(if label_line { 1 } else { 0 }) {
        if !(d1..=hi).any(|k| num(*l, k)) {
            continue;
        }
        out.push(Series {
            name_ref: if head { Some(DataRef::new(sheet, rng(*l, lo, lo))) } else { None },
            name_text: format!("Series{}", out.len() + 1),
            cats: cats.clone(),
            vals: Some(DataRef::new(sheet, rng(*l, d1, hi))),
            fmt: SeriesFmt::default(),
        });
    }
    Some((out, rows_mode))
}

#[cfg(test)]
mod tests {
    use super::*;

    fn wb() -> Workbook {
        let mut wb = Workbook::new();
        let rows = [["", "Net", "VAT"], ["Rent", "100", "20"], ["Travel", "50", "10"], ["Software", "80", "16"]];
        for (r, row) in rows.iter().enumerate() {
            for (c, v) in row.iter().enumerate() {
                if !v.is_empty() {
                    wb.set_input(0, r as u32, c as u32, v);
                }
            }
        }
        wb
    }

    #[test]
    fn detects_headers_and_categories() {
        let wb = wb();
        let (s, rows) = build_series(&wb, "Sheet1", Range::new(0, 0, 3, 2), ChartKind::Column, None);
        assert!(!rows);
        assert_eq!(s.len(), 2);
        let d = resolve(&wb, &Chart { series: s, ..Default::default() });
        assert_eq!(d[0].name, "Net");
        assert_eq!(d[0].cats, vec!["Rent", "Travel", "Software"]);
        assert_eq!(d[1].vals, vec![Some(20.0), Some(10.0), Some(16.0)]);
    }

    #[test]
    fn switch_row_column() {
        let wb = wb();
        let (s, rows) = build_series(&wb, "Sheet1", Range::new(0, 0, 3, 2), ChartKind::Column, Some(true));
        assert!(rows);
        assert_eq!(s.len(), 3);
        let d = resolve(&wb, &Chart { series: s, ..Default::default() });
        assert_eq!(d[0].name, "Rent");
        assert_eq!(d[0].cats, vec!["Net", "VAT"]);
        assert_eq!(d[0].vals, vec![Some(100.0), Some(20.0)]);
    }

    #[test]
    fn nice_scales() {
        assert_eq!(nice_scale(0.0, 97.0, 7), (0.0, 100.0, 20.0));
        assert_eq!(nice_scale(-12.0, 37.0, 6), (-20.0, 40.0, 10.0));
    }

    #[test]
    fn refs_round_trip() {
        let r = DataRef::new("My Sheet", Range::new(1, 0, 9, 0));
        assert_eq!(r.to_formula(), "'My Sheet'!$A$2:$A$10");
        assert_eq!(DataRef::parse(&r.to_formula()), Some(r));
        assert_eq!(DataRef::parse("Sheet1!$B$1").unwrap().range, Range::cell(0, 1));
    }

    #[test]
    fn edit_series_and_axes() {
        let wb = wb();
        let (series, _) = build_series(&wb, "Sheet1", Range::new(0, 0, 3, 2), ChartKind::Column, None);
        let mut ch = Chart { series, ..Default::default() };
        apply_prop(&mut ch, Element::Series(0), "s-name", "=Sheet1!$C$1", "Sheet1").unwrap();
        assert_eq!(resolve(&wb, &ch)[0].name, "VAT");
        apply_prop(&mut ch, Element::Series(0), "s-name", "My costs", "Sheet1").unwrap();
        assert_eq!(resolve(&wb, &ch)[0].name, "My costs");
        apply_prop(&mut ch, Element::Series(1), "s-vals", "B2:B3", "Sheet1").unwrap();
        assert_eq!(resolve(&wb, &ch)[1].vals, vec![Some(100.0), Some(50.0)]);
        assert!(apply_prop(&mut ch, Element::Series(1), "s-vals", "=nonsense!!", "Sheet1").is_err());
        apply_prop(&mut ch, Element::Series(0), "s-fill", "#FF0000", "Sheet1").unwrap();
        apply_prop(&mut ch, Element::Series(0), "p-fill:2", "#00FF00", "Sheet1").unwrap();
        assert_eq!(point_color(&ch, 0, 1), 0xFF0000);
        assert_eq!(point_color(&ch, 0, 2), 0x00FF00);
        apply_prop(&mut ch, Element::Series(0), "s-fill", "auto", "Sheet1").unwrap();
        assert_eq!(fill_of(&ch, 0), series_color(0, 0));
        apply_prop(&mut ch, Element::ValAxis, "y-min", "10", "Sheet1").unwrap();
        assert!(apply_prop(&mut ch, Element::ValAxis, "y-max", "5", "Sheet1").is_err());
        apply_prop(&mut ch, Element::ValAxis, "y-max", "£1,000", "Sheet1").unwrap();
        assert_eq!((ch.val_axis.min, ch.val_axis.max), (Some(10.0), Some(1000.0)));
        apply_prop(&mut ch, Element::ValAxis, "y-title", "Amount", "Sheet1").unwrap();
        assert_eq!(ch.y_title, "Amount");
        apply_prop(&mut ch, Element::Title, "t-size", "20", "Sheet1").unwrap();
        assert!(apply_prop(&mut ch, Element::Title, "t-size", "999", "Sheet1").is_err());
        apply_prop(&mut ch, Element::Legend, "l-pos", "top", "Sheet1").unwrap();
        assert_eq!(ch.legend, LegendPos::Top);
        apply_prop(&mut ch, Element::Area, "a-border", "none", "Sheet1").unwrap();
        assert!(ch.no_border);
    }

    #[test]
    fn clicking_finds_elements() {
        let wb = wb();
        let (series, _) = build_series(&wb, "Sheet1", Range::new(0, 0, 3, 2), ChartKind::Column, None);
        let ch = Chart { series, title: "Costs".into(), ..Default::default() };
        let d = render(&wb, &ch, 480.0, 288.0, 1.0);
        // the tallest bar (Rent, Net = 100): find its box and click its middle
        let (x, y, w, h) = d.bounds(Element::Series(0), Some(0)).unwrap();
        assert_eq!(d.hit(x + w / 2.0, y + h / 2.0), Some((Element::Series(0), Some(0))));
        let (tx, ty, tw, th) = d.bounds(Element::Title, None).unwrap();
        assert_eq!(d.hit(tx + tw / 2.0, ty + th / 2.0).map(|h| h.0), Some(Element::Title));
        assert_eq!(d.hit(2.0, 2.0).map(|h| h.0), Some(Element::Area));
        // a pie slice
        let ch = Chart { kind: ChartKind::Pie, series: build_series(&wb, "Sheet1", Range::new(0, 0, 3, 1), ChartKind::Pie, None).0, ..Default::default() };
        let d = render(&wb, &ch, 480.0, 288.0, 1.0);
        assert!(d.hits.iter().any(|h| matches!(h.shape, Shape::Wedge { .. })));
    }

    #[test]
    fn multiple_selection_series() {
        let wb = wb();
        // labels in A and VAT in C, skipping B
        let (s, rows) = build_series_areas(&wb, "Sheet1", &[Range::new(0, 0, 3, 0), Range::new(0, 2, 3, 2)], ChartKind::Column).unwrap();
        assert!(!rows);
        assert_eq!(s.len(), 1);
        let d = resolve(&wb, &Chart { series: s, ..Default::default() });
        assert_eq!(d[0].name, "VAT");
        assert_eq!(d[0].cats, vec!["Rent", "Travel", "Software"]);
        assert_eq!(d[0].vals, vec![Some(20.0), Some(10.0), Some(16.0)]);
        // areas that don't line up
        assert!(build_series_areas(&wb, "Sheet1", &[Range::new(0, 0, 3, 0), Range::new(1, 2, 2, 2)], ChartKind::Column).is_none());
    }

    #[test]
    fn renders_every_kind() {
        let wb = wb();
        for kind in [ChartKind::Column, ChartKind::Bar, ChartKind::Line, ChartKind::Pie, ChartKind::Doughnut, ChartKind::Area, ChartKind::Scatter] {
            for g in [Grouping::Clustered, Grouping::Stacked, Grouping::Percent] {
                let (s, _) = build_series(&wb, "Sheet1", Range::new(0, 0, 3, 2), kind, None);
                let ch = Chart { kind, grouping: g, series: s, data_labels: true, x_title: "X".into(), y_title: "Y".into(), ..Default::default() };
                let d = render(&wb, &ch, 480.0, 288.0, 1.0);
                assert!(d.paths.len() > 2, "{:?} {:?}", kind, g);
            }
        }
    }

    /// A doughnut has a ring for each series, from the inside out.
    #[test]
    fn doughnut_rings() {
        let mut wb = Workbook::new();
        for (r, row) in [["a", "1", "3"], ["b", "3", "1"]].iter().enumerate() {
            for (c, t) in row.iter().enumerate() {
                wb.set_input(0, r as u32, c as u32, t);
            }
        }
        let s = |c| Series { cats: DataRef::parse("Sheet1!$A$1:$A$2"), vals: Some(DataRef::new("Sheet1", Range::new(0, c, 1, c))), ..Default::default() };
        let ch = Chart { kind: ChartKind::Doughnut, series: vec![s(1), s(2)], legend: LegendPos::None, show_title: false, ..Default::default() };
        let d = render(&wb, &ch, 300.0, 300.0, 1.0);
        let rings: Vec<(Element, Option<usize>, f32, f32, f32)> = d.hits.iter().filter_map(|h| if let Shape::Wedge { r0, r1, a0, a1, .. } = h.shape { Some((h.el, h.point, r0, r1, a1 - a0)) } else { None }).collect();
        assert_eq!(rings.iter().map(|r| (r.0, r.1)).collect::<Vec<_>>(), [(Element::Series(0), Some(0)), (Element::Series(0), Some(1)), (Element::Series(1), Some(0)), (Element::Series(1), Some(1))]);
        assert!(rings[0].3 == rings[2].2 && rings[2].3 > rings[2].2);
        assert!((rings[0].4 - rings[3].4).abs() < 1e-4 && rings[1].4 > rings[0].4);
        // a pie shows the first series only
        let d = render(&wb, &Chart { kind: ChartKind::Pie, ..ch }, 300.0, 300.0, 1.0);
        assert!(d.hits.iter().all(|h| h.el != Element::Series(1)));
    }
}
