//! Workbook / sheet / cell / style model.

use crate::address::{MAX_COLS, MAX_ROWS, Range};
use crate::formula::Expr;
use crate::value::Value;
use std::collections::{BTreeMap, HashMap, HashSet};
use std::sync::Arc;

#[derive(Clone, Copy, Debug, PartialEq, Eq, Hash, Default)]
pub enum HAlign {
    #[default]
    General,
    Left,
    Center,
    Right,
    Fill,
    Justify,
    CenterAcross,
}

#[derive(Clone, Copy, Debug, PartialEq, Eq, Hash, Default)]
pub enum VAlign {
    Top,
    Center,
    #[default]
    Bottom,
}

#[derive(Clone, Copy, Debug, PartialEq, Eq, Hash, Default)]
pub enum BorderStyle {
    #[default]
    None,
    Thin,
    Medium,
    Thick,
    Dashed,
    Dotted,
    Double,
    Hair,
}

impl BorderStyle {
    pub fn width(&self) -> f32 {
        match self {
            BorderStyle::None => 0.0,
            BorderStyle::Hair | BorderStyle::Thin | BorderStyle::Dashed | BorderStyle::Dotted => 1.0,
            BorderStyle::Medium => 2.0,
            BorderStyle::Thick | BorderStyle::Double => 3.0,
        }
    }
    pub const ALL: [BorderStyle; 8] = [
        BorderStyle::None,
        BorderStyle::Thin,
        BorderStyle::Medium,
        BorderStyle::Thick,
        BorderStyle::Dashed,
        BorderStyle::Dotted,
        BorderStyle::Double,
        BorderStyle::Hair,
    ];
}

#[derive(Clone, Copy, Debug, PartialEq, Eq, Hash, Default)]
pub struct Border {
    pub style: BorderStyle,
    pub color: u32,
}

#[derive(Clone, Copy, Debug, PartialEq, Eq, Hash, Default)]
pub enum Underline {
    #[default]
    None,
    Single,
    Double,
    SingleAccounting,
    DoubleAccounting,
}

#[derive(Clone, Debug, PartialEq, Eq, Hash)]
pub struct Style {
    pub num_fmt: String,
    pub font_name: String,
    /// font size in tenths of a point
    pub font_size: u16,
    pub bold: bool,
    pub italic: bool,
    pub underline: Underline,
    pub strike: bool,
    /// 0 = normal, 1 = superscript, 2 = subscript
    pub script: u8,
    pub font_color: Option<u32>,
    pub fill: Option<u32>,
    pub h_align: HAlign,
    pub v_align: VAlign,
    pub wrap: bool,
    pub shrink: bool,
    pub indent: u8,
    pub rotation: i16,
    pub left: Border,
    pub right: Border,
    pub top: Border,
    pub bottom: Border,
    pub locked: bool,
    pub hidden: bool,
}

pub const DEFAULT_FONT: &str = "Calibri";

impl Default for Style {
    fn default() -> Self {
        Style {
            num_fmt: "General".into(),
            font_name: DEFAULT_FONT.into(),
            font_size: 110,
            bold: false,
            italic: false,
            underline: Underline::None,
            strike: false,
            script: 0,
            font_color: None,
            fill: None,
            h_align: HAlign::General,
            v_align: VAlign::Bottom,
            wrap: false,
            shrink: false,
            indent: 0,
            rotation: 0,
            left: Border::default(),
            right: Border::default(),
            top: Border::default(),
            bottom: Border::default(),
            locked: true,
            hidden: false,
        }
    }
}

#[derive(Clone, Debug, Default)]
pub struct Cell {
    pub value: Value,
    /// Formula text without the leading '='.
    pub formula: Option<String>,
    pub ast: Option<Arc<Expr>>,
    pub style: u32,
}

impl Cell {
    pub fn is_blank(&self) -> bool {
        self.formula.is_none() && self.value.is_empty()
    }
}

#[derive(Clone, Debug, PartialEq)]
pub enum ColFilter {
    /// Show only rows whose displayed text is in this set (lower-case); "" means blanks.
    Values(HashSet<String>),
    Custom { op: String, value: String },
}

#[derive(Clone, Debug, PartialEq)]
pub struct AutoFilter {
    pub range: Range,
    pub filters: HashMap<u32, ColFilter>,
}

#[derive(Clone, Debug, PartialEq)]
pub enum CfRule {
    CellIs { op: String, v1: String, v2: String },
    TextContains(String),
    BeginsWith(String),
    EndsWith(String),
    Duplicate,
    Unique,
    Top { n: u32, percent: bool, bottom: bool },
    Average { above: bool },
    Blanks,
    NoBlanks,
    Errors,
    Formula(String),
    ColorScale2 { min: u32, max: u32 },
    ColorScale3 { min: u32, mid: u32, max: u32 },
    DataBar { color: u32 },
}

#[derive(Clone, Debug, PartialEq)]
pub struct CfFormat {
    pub fill: Option<u32>,
    pub font_color: Option<u32>,
    pub bold: bool,
    pub italic: bool,
}

#[derive(Clone, Debug, PartialEq)]
pub struct CondFormat {
    pub range: Range,
    pub rule: CfRule,
    pub format: CfFormat,
    pub stop_if_true: bool,
}

#[derive(Clone, Debug, Default)]
pub struct Sheet {
    pub name: String,
    pub cells: crate::cellstore::CellStore,
    pub col_widths: HashMap<u32, f32>,
    pub row_heights: HashMap<u32, f32>,
    pub hidden_rows: HashSet<u32>,
    pub hidden_cols: HashSet<u32>,
    pub filtered_rows: HashSet<u32>,
    pub row_outline: HashMap<u32, u8>,
    pub col_outline: HashMap<u32, u8>,
    pub collapsed_rows: HashSet<u32>,
    pub collapsed_cols: HashSet<u32>,
    pub row_styles: HashMap<u32, u32>,
    pub col_styles: HashMap<u32, u32>,
    pub freeze_rows: u32,
    pub freeze_cols: u32,
    pub merges: Vec<Range>,
    pub autofilter: Option<AutoFilter>,
    pub cond_formats: Vec<CondFormat>,
    pub spill: HashMap<(u32, u32), Value>,
    /// Spilling formulas: anchor cell -> (rows, columns) of the array.
    pub spill_src: HashMap<(u32, u32), (u32, u32)>,
    pub tab_color: Option<u32>,
    /// A chart sheet (a sheet that is just one chart), as Excel has.
    pub chartsheet: bool,
    // view state
    pub top_row: u32,
    pub left_col: u32,
    pub sel_anchor: (u32, u32),
    pub sel_end: (u32, u32),
    pub cursor: (u32, u32),
    /// Earlier areas of a multiple (Ctrl) selection; the current area is sel_anchor..sel_end.
    pub sel_more: Vec<Range>,
    pub zoom: f32,
    pub show_gridlines: bool,
    /// Page Break Preview view (Excel's sheetView view="pageBreakPreview").
    pub page_break_preview: bool,
    pub hidden: bool,
    pub charts: Vec<crate::chart::Chart>,
    pub pivots: Vec<crate::pivot::Pivot>,
    /// Cell notes/comments.
    pub comments: BTreeMap<(u32, u32), Comment>,
    pub print_area: Option<Range>,
    /// Data validation rules.
    pub validations: Vec<crate::validation::Validation>,
    pub page: PageSetup,
    /// sub-row / sub-column pixel scroll offsets (smooth scrolling)
    pub off_x: f32,
    pub off_y: f32,
}

/// A note attached to a cell.
#[derive(Clone, Debug, Default, PartialEq)]
pub struct Comment {
    pub author: String,
    pub text: String,
    /// Shown permanently rather than only on hover.
    pub visible: bool,
}

#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
pub enum Paper {
    #[default]
    A4,
    Letter,
    Legal,
    A3,
    A5,
}

impl Paper {
    pub const ALL: [Paper; 5] = [Paper::A4, Paper::Letter, Paper::Legal, Paper::A3, Paper::A5];
    pub fn name(&self) -> &'static str {
        match self {
            Paper::A4 => "A4 (210 x 297 mm)",
            Paper::Letter => "Letter (8.5 x 11 in)",
            Paper::Legal => "Legal (8.5 x 14 in)",
            Paper::A3 => "A3 (297 x 420 mm)",
            Paper::A5 => "A5 (148 x 210 mm)",
        }
    }
    /// Portrait size in points.
    pub fn size_pt(&self) -> (f32, f32) {
        match self {
            Paper::A4 => (595.28, 841.89),
            Paper::Letter => (612.0, 792.0),
            Paper::Legal => (612.0, 1008.0),
            Paper::A3 => (841.89, 1190.55),
            Paper::A5 => (419.53, 595.28),
        }
    }
    /// Excel's paper size code.
    pub fn excel_code(&self) -> u8 {
        match self {
            Paper::Letter => 1,
            Paper::Legal => 5,
            Paper::A3 => 8,
            Paper::A4 => 9,
            Paper::A5 => 11,
        }
    }
    pub fn from_excel(code: u32) -> Paper {
        match code {
            1 => Paper::Letter,
            5 => Paper::Legal,
            8 => Paper::A3,
            11 => Paper::A5,
            _ => Paper::A4,
        }
    }
}

#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
pub enum FitMode {
    /// Print at `scale` percent.
    #[default]
    None,
    /// Fit the sheet on one page.
    OnePage,
    /// Fit all columns on one page width.
    AllColumns,
    /// Fit all rows on one page height.
    AllRows,
}

/// Page setup for printing.
#[derive(Clone, Debug, PartialEq)]
pub struct PageSetup {
    pub paper: Paper,
    pub landscape: bool,
    pub fit: FitMode,
    /// Percent, used when `fit` is None.
    pub scale: u32,
    /// Margins in inches: top, bottom, left, right.
    pub margins: [f32; 4],
    pub gridlines: bool,
    pub headings: bool,
    pub center_h: bool,
    pub page_numbers: bool,
    /// Manual page breaks: the first row (or column) of each new page, sorted. Excel's `brk id`.
    pub row_breaks: Vec<u32>,
    pub col_breaks: Vec<u32>,
}

impl Default for PageSetup {
    fn default() -> Self {
        // Excel's "Normal" margins
        PageSetup { paper: Paper::A4, landscape: false, fit: FitMode::None, scale: 100, margins: [0.75, 0.75, 0.7, 0.7], gridlines: false, headings: false, center_h: false, page_numbers: true, row_breaks: vec![], col_breaks: vec![] }
    }
}

pub const DEFAULT_COL_WIDTH: f32 = 64.0;
pub const DEFAULT_ROW_HEIGHT: f32 = 20.0;

impl Sheet {
    pub fn new(name: &str) -> Self {
        Sheet { name: name.to_string(), zoom: 1.0, show_gridlines: true, ..Default::default() }
    }

    pub fn get(&self, r: u32, c: u32) -> Option<&Cell> {
        self.cells.get(&(r, c))
    }

    pub fn value(&self, r: u32, c: u32) -> Value {
        match self.cells.get(&(r, c)) {
            Some(cell) if !cell.is_blank() => cell.value.clone(),
            _ => self.spill.get(&(r, c)).cloned().unwrap_or(Value::Empty),
        }
    }

    pub fn value_ref(&self, r: u32, c: u32) -> Option<&Value> {
        match self.cells.get(&(r, c)) {
            Some(cell) if !cell.is_blank() => Some(&cell.value),
            _ => self.spill.get(&(r, c)),
        }
    }

    pub fn is_spill_target(&self, r: u32, c: u32) -> bool {
        self.spill.contains_key(&(r, c)) && self.cells.get(&(r, c)).map(|c| c.is_blank()).unwrap_or(true)
    }

    pub fn cell_mut(&mut self, r: u32, c: u32) -> &mut Cell {
        self.cells.entry_or_default((r, c))
    }

    pub fn col_width(&self, c: u32) -> f32 {
        if self.col_hidden(c) {
            return 0.0;
        }
        *self.col_widths.get(&c).unwrap_or(&DEFAULT_COL_WIDTH)
    }
    pub fn row_height(&self, r: u32) -> f32 {
        if self.row_hidden(r) {
            return 0.0;
        }
        *self.row_heights.get(&r).unwrap_or(&DEFAULT_ROW_HEIGHT)
    }
    pub fn row_hidden(&self, r: u32) -> bool {
        self.hidden_rows.contains(&r) || self.filtered_rows.contains(&r)
    }
    pub fn col_hidden(&self, c: u32) -> bool {
        self.hidden_cols.contains(&c)
    }

    /// Effective style id: cell style, else row style, else column style.
    pub fn style_id(&self, r: u32, c: u32) -> u32 {
        if let Some(cell) = self.cells.get(&(r, c)) {
            if cell.style != 0 {
                return cell.style;
            }
        }
        if let Some(s) = self.row_styles.get(&r) {
            return *s;
        }
        *self.col_styles.get(&c).unwrap_or(&0)
    }

    /// Largest used row/column (+1), i.e. the dimensions of the used area.
    pub fn used_extent(&self) -> (u32, u32) {
        let (mut mr, mut mc) = self.cells.used_extent();
        for (r, c) in self.spill.keys() {
            mr = mr.max(r + 1);
            mc = mc.max(c + 1);
        }
        (mr, mc)
    }

    pub fn data_extent(&self) -> (u32, u32) {
        let (mut mr, mut mc) = self.cells.data_extent();
        for (r, c) in self.spill.keys() {
            mr = mr.max(r + 1);
            mc = mc.max(c + 1);
        }
        (mr, mc)
    }

    pub fn is_blank_at(&self, r: u32, c: u32) -> bool {
        self.value_ref(r, c).map(|v| v.is_empty()).unwrap_or(true)
            && self.cells.get(&(r, c)).map(|c| c.formula.is_none()).unwrap_or(true)
    }

    pub fn merge_at(&self, r: u32, c: u32) -> Option<Range> {
        self.merges.iter().find(|m| m.contains(r, c)).copied()
    }

    /// Current region around a cell (like Ctrl+A / Ctrl+Shift+* in Excel).
    pub fn current_region(&self, r: u32, c: u32) -> Range {
        let mut reg = Range::cell(r, c);
        loop {
            let mut grown = reg;
            let r1 = reg.r1.saturating_sub(1);
            let c1 = reg.c1.saturating_sub(1);
            let r2 = (reg.r2 + 1).min(MAX_ROWS - 1);
            let c2 = (reg.c2 + 1).min(MAX_COLS - 1);
            for cc in c1..=c2 {
                if reg.r1 > 0 && !self.is_blank_at(r1, cc) {
                    grown.r1 = r1;
                }
                if !self.is_blank_at(r2, cc) {
                    grown.r2 = r2;
                }
            }
            for rr in r1..=r2 {
                if reg.c1 > 0 && !self.is_blank_at(rr, c1) {
                    grown.c1 = c1;
                }
                if !self.is_blank_at(rr, c2) {
                    grown.c2 = c2;
                }
            }
            if grown == reg {
                break;
            }
            reg = grown;
        }
        reg
    }

    pub fn row_cells(&self, r: u32, c1: u32, c2: u32) -> impl Iterator<Item = (&(u32, u32), &Cell)> {
        self.cells.range((r, c1)..=(r, c2))
    }
}

#[derive(Clone, Debug)]
pub struct Workbook {
    pub sheets: Vec<Sheet>,
    pub styles: Vec<Style>,
    style_map: HashMap<Style, u32>,
    pub active: usize,
    pub path: Option<std::path::PathBuf>,
    pub dirty: bool,
    pub circular: bool,
    /// Calculation option: false = Automatic, true = Manual (F9 recalculates).
    pub manual_calc: bool,
    /// Manual mode only: changes are waiting for a recalculation.
    pub calc_pending: bool,
    /// Iterative calculation for circular references (Excel's File > Options > Formulas).
    pub iterate: bool,
    pub iterate_count: u32,
    pub iterate_delta: f64,
    /// Some cells in circular references (for the status bar).
    pub circular_cells: Vec<(usize, u32, u32)>,
    /// Which formulas read which cells (rebuilt when needed; not copied with the workbook).
    pub deps: crate::formula::engine::DepCache,
}

impl Default for Workbook {
    fn default() -> Self {
        Self::new()
    }
}

impl Workbook {
    pub fn new() -> Self {
        let mut wb = Workbook { sheets: vec![Sheet::new("Sheet1")], styles: vec![], style_map: HashMap::new(), active: 0, path: None, dirty: false, circular: false, manual_calc: false, calc_pending: false, iterate: false, iterate_count: 100, iterate_delta: 0.001, circular_cells: vec![], deps: Default::default() };
        wb.intern_style(Style::default());
        wb
    }

    pub fn empty() -> Self {
        let mut wb = Self::new();
        wb.sheets.clear();
        wb
    }

    pub fn intern_style(&mut self, s: Style) -> u32 {
        if let Some(id) = self.style_map.get(&s) {
            return *id;
        }
        let id = self.styles.len() as u32;
        self.style_map.insert(s.clone(), id);
        self.styles.push(s);
        id
    }

    pub fn style(&self, id: u32) -> &Style {
        self.styles.get(id as usize).unwrap_or(&self.styles[0])
    }

    pub fn sheet(&self) -> &Sheet {
        &self.sheets[self.active]
    }
    pub fn sheet_mut(&mut self) -> &mut Sheet {
        &mut self.sheets[self.active]
    }

    pub fn sheet_index(&self, name: &str) -> Option<usize> {
        self.sheets.iter().position(|s| s.name.eq_ignore_ascii_case(name))
    }

    pub fn unique_sheet_name(&self, base: &str) -> String {
        if self.sheet_index(base).is_none() {
            return base.to_string();
        }
        let stem = base.trim_end_matches(|c: char| c.is_ascii_digit());
        let stem = if stem.is_empty() { "Sheet" } else { stem };
        let mut i = 1;
        loop {
            let n = format!("{}{}", stem, i);
            if self.sheet_index(&n).is_none() {
                return n;
            }
            i += 1;
        }
    }

    /// Set a cell from user input text (handles formulas, numbers, dates, %, currency).
    pub fn set_input(&mut self, sheet: usize, r: u32, c: u32, input: &str) {
        use crate::value::{InputFormat, parse_number_text};
        let cur_style = self.sheets[sheet].style_id(r, c);
        let cur_fmt = self.style(cur_style).num_fmt.clone();
        let mut new_fmt: Option<String> = None;
        let cell_val;
        let mut formula = None;
        if input.is_empty() {
            let sh = &mut self.sheets[sheet];
            if let Some(cell) = sh.cells.get_mut(&(r, c)) {
                cell.value = Value::Empty;
                cell.formula = None;
                cell.ast = None;
                if cell.style == 0 {
                    sh.cells.remove(&(r, c));
                }
            }
            return;
        }
        if cur_fmt == "@" {
            cell_val = Value::Text(input.to_string());
        } else if let Some(f) = input.strip_prefix('=').filter(|f| !f.is_empty()) {
            formula = Some(f.to_string());
            cell_val = Value::Empty;
        } else if input.starts_with('+') && input.len() > 1 && crate::formula::parse(&input[1..]).is_ok() && parse_number_text(input).is_none() {
            formula = Some(input[1..].to_string());
            cell_val = Value::Empty;
        } else if let Some(t) = input.strip_prefix('\'') {
            cell_val = Value::Text(t.to_string());
        } else if input.eq_ignore_ascii_case("TRUE") {
            cell_val = Value::Bool(true);
        } else if input.eq_ignore_ascii_case("FALSE") {
            cell_val = Value::Bool(false);
        } else if let Some(e) = crate::value::XlError::parse(input) {
            cell_val = Value::Error(e);
        } else if let Some((n, fmt)) = parse_number_text(input) {
            cell_val = Value::Number(n);
            let general = cur_fmt.eq_ignore_ascii_case("general");
            match fmt {
                InputFormat::None => {}
                InputFormat::Percent(d) if general => new_fmt = Some(if d == 0 { "0%".into() } else { format!("0.{}%", "0".repeat(d)) }),
                InputFormat::Currency(sym, d) if general => {
                    new_fmt = Some(if d == 0 { format!("{}#,##0", sym) } else { format!("{}#,##0.00", sym) })
                }
                InputFormat::Thousands(d) if general => new_fmt = Some(if d == 0 { "#,##0".into() } else { "#,##0.00".into() }),
                InputFormat::Date(f) | InputFormat::Time(f) if general || !crate::numfmt::is_date_format(&cur_fmt) => new_fmt = Some(f),
                InputFormat::Scientific if general => new_fmt = Some("0.00E+00".into()),
                _ => {}
            }
        } else {
            cell_val = Value::Text(input.to_string());
        }
        let style_id = if let Some(f) = new_fmt {
            let mut st = self.style(cur_style).clone();
            st.num_fmt = f;
            self.intern_style(st)
        } else {
            cur_style
        };
        let ast = formula.as_ref().and_then(|f| crate::formula::parse(f).ok().map(Arc::new));
        let cell = self.sheets[sheet].cell_mut(r, c);
        cell.value = cell_val;
        cell.formula = formula;
        cell.ast = ast;
        cell.style = style_id;
    }

    /// Text shown in the formula bar / used when editing.
    pub fn input_text(&self, sheet: usize, r: u32, c: u32) -> String {
        let sh = &self.sheets[sheet];
        match sh.get(r, c) {
            Some(cell) => {
                if let Some(f) = &cell.formula {
                    return format!("={}", f);
                }
                let fmt = &self.style(cell.style).num_fmt;
                match &cell.value {
                    Value::Number(n) if crate::numfmt::is_date_format(fmt) => {
                        let has_time = n.fract() != 0.0;
                        let f = if *n < 1.0 && has_time {
                            "hh:mm:ss"
                        } else if has_time {
                            "dd/mm/yyyy hh:mm:ss"
                        } else {
                            "dd/mm/yyyy"
                        };
                        crate::numfmt::format_number(*n, f).text
                    }
                    Value::Number(n) if fmt.contains('%') => format!("{}%", crate::value::number_to_string(n * 100.0)),
                    Value::Text(t) => {
                        if crate::value::parse_number_text(t).is_some() || t.starts_with('=') {
                            format!("'{}", t)
                        } else {
                            t.clone()
                        }
                    }
                    v => v.display_raw(),
                }
            }
            None => String::new(),
        }
    }

    /// Display text and colour for a cell.
    pub fn display(&self, sheet: usize, r: u32, c: u32) -> crate::numfmt::Formatted {
        let sh = &self.sheets[sheet];
        let Some(v) = sh.value_ref(r, c) else { return Default::default() };
        let st = self.style(sh.style_id(r, c));
        crate::numfmt::format_value(v, &st.num_fmt)
    }

    pub fn set_cell_formula(&mut self, sheet: usize, r: u32, c: u32, formula: Option<String>, value: Value) {
        let ast = formula.as_ref().and_then(|f| crate::formula::parse(f).ok().map(Arc::new));
        let cell = self.sheets[sheet].cell_mut(r, c);
        cell.formula = formula;
        cell.ast = ast;
        cell.value = value;
    }

    /// Visit every chart/PivotTable cell reference in the workbook.
    pub fn for_each_ref_mut(&mut self, mut f: impl FnMut(&mut crate::chart::DataRef) -> bool) {
        for sh in self.sheets.iter_mut() {
            for ch in sh.charts.iter_mut() {
                for s in ch.series.iter_mut() {
                    for slot in [&mut s.name_ref, &mut s.cats, &mut s.vals] {
                        if let Some(r) = slot.as_mut() {
                            if !f(r) {
                                *slot = None;
                            }
                        }
                    }
                }
                if let Some(r) = ch.source.as_mut() {
                    if !f(r) {
                        ch.source = None;
                    }
                }
            }
            for p in sh.pivots.iter_mut() {
                f(&mut p.source);
            }
        }
    }

    /// Recalculate what changed, unless calculation is set to Manual (then the change is noted).
    pub fn recalc(&mut self) {
        if self.manual_calc {
            if self.sheets.iter().any(|s| s.cells.has_touched()) {
                self.calc_pending = true;
            }
            return;
        }
        crate::formula::engine::recalc(self, crate::formula::engine::Mode::Changes);
    }

    /// Recalculate now, whatever the calculation option (F9).
    pub fn recalc_now(&mut self) {
        crate::formula::engine::recalc(self, crate::formula::engine::Mode::Changes);
        self.calc_pending = false;
    }

    /// Recalculate every formula (Ctrl+Alt+F9).
    pub fn recalc_full(&mut self) {
        crate::formula::engine::recalc(self, crate::formula::engine::Mode::Full);
        self.calc_pending = false;
    }

    /// After loading a file: keep the saved results (as Excel does) and calculate only formulas
    /// without one, volatile functions, and anything depending on them. `full` recalculates all.
    pub fn recalc_loaded(&mut self, full: bool) {
        for s in self.sheets.iter_mut() {
            s.cells.clear_touched();
        }
        self.deps = Default::default();
        let mode = if full { crate::formula::engine::Mode::Full } else { crate::formula::engine::Mode::Loaded };
        crate::formula::engine::recalc(self, mode);
        self.calc_pending = false;
    }

    /// Calculate just one cell (used for a formula entered in Manual mode, as Excel does).
    pub fn calc_cell(&mut self, si: usize, r: u32, c: u32) {
        let v = {
            let ev = crate::formula::eval::Evaluator::new(self);
            ev.cell_value(si, r, c)
        };
        if let Some(cell) = self.sheets[si].cells.get_mut(&(r, c)) {
            if cell.formula.is_some() {
                cell.value = v;
            }
        }
    }
}
