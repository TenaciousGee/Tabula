//! Application controller: owns the workbook, view state, undo stack and drives the Slint UI.

pub mod commands;
pub mod cond_ui;
pub mod datatools;
pub mod dialogs;
pub mod flash_ui;
pub mod formula_help;
pub mod sheets_ui;
pub mod tracker;
pub mod filedlg;
pub mod keys;
pub mod objects;
mod pivot_ui;
pub mod chartfmt;
pub mod notes;
pub mod printing;
pub mod links_ui;
pub mod formula_hl;
pub mod validation_ui;
pub mod settings;
mod names_ui;
mod weblinks_ui;
pub mod protect_ui;
mod slicers_ui;
mod tables_ui;
pub mod styles_ui;
pub mod menu_tools;
pub mod qat;
pub mod jobs;
pub mod calc;
pub mod selectdata;
pub mod breaks;
pub mod render;

use crate::{AppWindow, Dlg, State};
use slint::{ComponentHandle, ModelRc, SharedString, VecModel};
use std::rc::Rc;
use tabula::address::{MAX_COLS, MAX_ROWS, Range};
use tabula::ops::Clip;
use tabula::workbook::Workbook;

#[derive(Clone, Copy, Debug, PartialEq)]
pub enum EditMode {
    Enter,
    Edit,
}

#[derive(Clone, Debug)]
pub struct Edit {
    pub sheet: usize,
    pub r: u32,
    pub c: u32,
    pub mode: EditMode,
    pub in_bar: bool,
    /// Formula point-mode: byte span of the reference being pointed and its cell anchor/end.
    pub point: Option<(usize, usize, (u32, u32), (u32, u32))>,
}

#[derive(Clone, Debug, PartialEq)]
pub enum Drag {
    None,
    Cells,
    Point,
    /// dragging the selection border: grabbed cell, original selection
    Move { grab: (u32, u32), src: Range },
    /// dragging the fill handle
    Fill { src: Range },
    ColSel(u32),
    RowSel(u32),
    ColResize { col: u32, start: f32, orig: f32 },
    RowResize { row: u32, start: f32, orig: f32 },
    /// resizing a chart data range by its handle: series, which range (0 name, 1 categories, 2 values), fixed corner
    RefResize { series: usize, which: u8, r1: u32, c1: u32 },
    /// dragging a page break or the print area's edge in Page Break Preview
    PageBreak(breaks::PbpHit),
}

/// A chart data range drawn on the sheet while its chart is selected.
#[derive(Clone, Debug)]
pub struct RefBox {
    pub range: Range,
    pub series: usize,
    pub which: u8,
    /// Colour of a formula reference (None: chart range colours by `which`).
    pub colour: Option<u32>,
    /// shade the cells as well as outlining them (the data behind a clicked series)
    pub tint: bool,
}

#[derive(Clone, Debug, PartialEq)]
pub enum Pending {
    Close,
    Exit,
    Open(Option<std::path::PathBuf>),
}

#[derive(Default, Clone)]
pub struct Layout {
    /// (col, x, w) for visible columns, in cells-area coordinates
    pub cols: Vec<(u32, f32, f32)>,
    pub rows: Vec<(u32, f32, f32)>,
    pub frozen_w: f32,
    pub frozen_h: f32,
    pub freeze_cols: u32,
    pub freeze_rows: u32,
}

impl Layout {
    pub fn col_at(&self, x: f32) -> Option<u32> {
        let frozen = x < self.frozen_w;
        self.cols
            .iter()
            .find(|(c, cx, w)| (*c < self.freeze_cols) == frozen && x >= *cx && x < cx + w)
            .map(|c| c.0)
            .or_else(|| if x < 0.0 { self.cols.first().map(|c| c.0) } else { self.cols.last().map(|c| c.0) })
    }
    pub fn row_at(&self, y: f32) -> Option<u32> {
        let frozen = y < self.frozen_h;
        self.rows
            .iter()
            .find(|(r, ry, h)| (*r < self.freeze_rows) == frozen && y >= *ry && y < ry + h)
            .map(|r| r.0)
            .or_else(|| if y < 0.0 { self.rows.first().map(|r| r.0) } else { self.rows.last().map(|r| r.0) })
    }
    pub fn col_pos(&self, c: u32) -> Option<(f32, f32)> {
        self.cols.iter().find(|x| x.0 == c).map(|x| (x.1, x.2))
    }
    pub fn row_pos(&self, r: u32) -> Option<(f32, f32)> {
        self.rows.iter().find(|x| x.0 == r).map(|x| (x.1, x.2))
    }
}

pub struct App {
    pub wb: Workbook,
    pub ui: slint::Weak<AppWindow>,
    pub undo: Vec<Workbook>,
    pub redo: Vec<Workbook>,
    pub clip: Option<Clip>,
    pub marquee: bool,
    pub sys_clip: Option<arboard::Clipboard>,
    pub edit: Option<Edit>,
    pub view_w: f32,
    pub view_h: f32,
    pub layout: Layout,
    pub drag: Drag,
    pub status: String,
    pub keytip: Option<String>,
    pub alt_down_clean: bool,
    pub show_formulas: bool,
    pub painter: Option<Clip>,
    pub last_border: String,
    /// The cell style open in the Style window, with the name it had (none for a new one).
    pub style_edit: Option<(Option<String>, tabula::cell_styles::CellStyle)>,
    /// Format Cells is open for that style, not for cells.
    pub fc_for_style: bool,
    /// Or for a conditional formatting rule.
    pub fc_for_rule: bool,
    /// What the conditional formatting windows are working on.
    pub cf_edit: cond_ui::CfEdit,
    pub cf_work: cond_ui::CfWork,
    pub cf_quick: String,
    /// The list and prompt under a formula being typed.
    pub hints: formula_help::Hints,
    /// What Flash Fill offers for the entry being typed, and the text it was turned down for.
    pub flash: Option<tabula::flash::Found>,
    pub flash_no: Option<(usize, u32, u32)>,
    pub tracker: Option<tracker::Tracker>,
    /// The explanation of the selected cell's error, and the cell and change it was made for.
    #[allow(clippy::type_complexity)]
    pub err_help: Option<((u64, (usize, u32, u32)), Option<tabula::errhelp::Help>)>,
    /// The cell whose explanation has been closed.
    pub err_closed: Option<(usize, u32, u32)>,
    /// The sheet tabs selected (Ctrl or Shift+click), and how many sheets there were then.
    pub tabs_sel: std::collections::BTreeSet<usize>,
    pub tabs_count: usize,
    /// The sheets Save As is making a file of.
    pub fd_export: Option<Vec<usize>>,
    /// The other windows in Move or Copy's list, by process.
    pub move_to: Vec<sheets_ui::Other>,
    pub published: String,
    /// The Open window is choosing a file to take cell styles from.
    pub fd_merge: bool,
    /// The file dialog is choosing a file to import: one kind, or any.
    pub fd_import: Option<Option<usize>>,
    pub importing: Option<datatools::Importing>,
    /// Find Unused Data: what was found, and which are ticked.
    pub unused: Vec<(tabula::bloat::Finding, bool)>,
    pub fixing: datatools::Fixing,
    pub last_fill: Option<u32>,
    pub last_font_color: u32,
    pub last_action: Option<String>,
    pub pending: Option<Pending>,
    pub recent: Vec<String>,
    pub tab_first: usize,
    pub show_outline: bool,
    // dialog scratch state
    pub filter_col: u32,
    pub filter_items: Vec<(String, String, bool)>,
    /// The heading row of the filter whose list is open.
    pub filter_row: u32,
    /// The style picked for a table being made.
    pub table_style: Option<String>,
    /// The name being edited (None: a new one), and whether to go back to the Name Manager.
    pub name_edit: (Option<(Option<usize>, usize)>, bool),
    /// The ticks as they were when the filter's list opened.
    pub filter_was: Vec<bool>,
    pub sort_region: Range,
    pub sort_levels: Vec<(u32, bool)>,
    pub dd_region: Range,
    pub dd_checked: Vec<bool>,
    pub input_purpose: String,
    pub tab_menu_index: usize,
    pub ghost: Option<Range>,
    pub sel_box: Option<(f32, f32, f32, f32)>,
    pub handle_at: Option<(f32, f32)>,
    pub confirm: Option<String>,
    /// The file that may be saved over, though its type can't hold everything in the workbook.
    pub lossy_ok: Option<std::path::PathBuf>,
    pub pending_move: Option<(Range, Range, bool)>,
    pub tc_pending: Option<(Range, tabula::ops::TcOptions, (u32, u32))>,
    // models (kept to update in place)
    pub models: Models,
    // text to columns wizard state
    pub tc: TcState,
    pub sheet_list: Vec<usize>,
    pub last_active: Option<usize>,
    pub fd_dir: std::path::PathBuf,
    pub fd_entries: Vec<std::path::PathBuf>,
    pub fd_places: Vec<std::path::PathBuf>,
    pub fd_then_pending: bool,
    pub fd_pending_path: Option<std::path::PathBuf>,
    // charts and PivotTables
    pub sel_chart: Option<usize>,
    pub slicer_ui: slicers_ui::SlicerUi,
    /// True while Ctrl+clicking adds another area to the selection.
    pub adding_area: bool,
    /// Selected element of the selected chart (and data point).
    pub chart_el: Option<(tabula::chart::Element, Option<usize>)>,
    pub fmt_pane: bool,
    pub fmt_key: String,
    pub fmt_error: String,
    // notes
    pub note_edit: Option<(usize, u32, u32)>,
    pub note_hover: Option<(u32, u32)>,
    /// A change has been made since protection was last checked.
    pub guard_due: bool,
    pub asking: protect_ui::Asking,
    /// The password chosen in Save As, until the save starts (None inside: no password).
    pub fd_new_password: Option<Option<std::sync::Arc<str>>>,
    /// When the changes not yet saved began.
    pub unsaved_since: Option<std::time::Instant>,
    /// It's been said why this workbook can't be auto-saved.
    pub autosave_told: bool,
    /// The save in progress is an auto save.
    pub autosaving: bool,
    /// When the workbook's file was changed, as of opening or saving it.
    pub file_time: Option<std::time::SystemTime>,
    /// The linked cell the mouse went down on, and when.
    pub link_press: Option<(u32, u32, std::time::Instant)>,
    pub show_all_notes: bool,
    // chart data ranges on the sheet, and picking a range for a Format pane field
    pub ref_boxes: Vec<RefBox>,
    pub ref_pick: Option<String>,
    pub print_pages: Vec<tabula::print::Page>,
    pub print_page: usize,
    pub print_printers: Vec<String>,
    pub links_list: Vec<tabula::links::LinkSource>,
    pub links_sel: usize,
    pub formula_refs: Vec<formula_hl::RefSpan>,
    pub dv_pending: Option<validation_ui::PendingEntry>,
    pub dv_circles: Vec<(usize, u32, u32)>,
    pub dv_items: Vec<tabula::value::Value>,
    pub settings: settings::Settings,
    pub settings_before: Option<settings::Settings>,
    pub qat_edit: Vec<String>,
    /// The right-click menu's lines while they're being chosen.
    pub menu_edit: menu_tools::Lines,
    pub pbp_hits: Vec<breaks::PbpHit>,
    /// a file being opened or saved in the background
    pub job: Option<jobs::Job>,
    /// A long recalculation running in the background.
    pub calc: Option<calc::CalcJob>,
    /// what to do once the save in progress has finished (close, exit, open)
    pub after_save: Option<Pending>,
    pub saving_was_dirty: bool,
    /// the Select Data Source dialog, while it's open
    pub select_data: Option<selectdata::SelectData>,
    /// the Quick Format popup beside a clicked chart element
    pub quick_fmt: bool,
    pub desktop: settings::Desktop,
    pub sheet_colours: settings::SheetColours,
    /// Bumped on every change to the workbook (drives chart redraws).
    pub rev: u64,
    pub sel_chart_sheet: usize,
    pub chart_cache: Vec<Option<objects::ChartCache>>,
    pub chart_clip: Option<tabula::chart::Chart>,
    pub pivot_fieldlist: bool,
    pub pivot_ui: objects::PivotUi,
}

#[derive(Default, Clone)]
pub struct TcState {
    pub breaks: Vec<usize>,
    pub formats: Vec<tabula::ops::ColFmt>,
    pub sel_col: usize,
    pub dragging: Option<usize>,
}

pub struct Models {
    pub cells: [Rc<VecModel<crate::CellVM>>; 4],
    pub vl: [Rc<VecModel<crate::LineVM>>; 4],
    pub hl: [Rc<VecModel<crate::LineVM>>; 4],
    pub borders: [Rc<VecModel<crate::BorderVM>>; 4],
    pub colh_f: Rc<VecModel<crate::HeaderVM>>,
    pub colh_s: Rc<VecModel<crate::HeaderVM>>,
    pub rowh_f: Rc<VecModel<crate::HeaderVM>>,
    pub rowh_s: Rc<VecModel<crate::HeaderVM>>,
    pub charts_s: Rc<VecModel<crate::ChartVM>>,
    pub charts_f: Rc<VecModel<crate::ChartVM>>,
    pub slicers_s: Rc<VecModel<crate::SlicerVM>>,
    pub slicers_f: Rc<VecModel<crate::SlicerVM>>,
    pub pf_fields: Rc<VecModel<crate::PivotFieldVM>>,
    pub tabs: Rc<VecModel<crate::TabVM>>,
    pub unused: Rc<VecModel<crate::BloatVM>>,
    pub fixes: Rc<VecModel<crate::FixVM>>,
}


impl App {
    pub fn new(ui: &AppWindow, wb: Workbook) -> Self {
        let models = Models {
            cells: std::array::from_fn(|_| Rc::new(VecModel::default())),
            vl: std::array::from_fn(|_| Rc::new(VecModel::default())),
            hl: std::array::from_fn(|_| Rc::new(VecModel::default())),
            borders: std::array::from_fn(|_| Rc::new(VecModel::default())),
            colh_f: Rc::new(VecModel::default()),
            colh_s: Rc::new(VecModel::default()),
            rowh_f: Rc::new(VecModel::default()),
            rowh_s: Rc::new(VecModel::default()),
            charts_s: Rc::new(VecModel::default()),
            tabs: Rc::new(VecModel::default()),
            unused: Rc::new(VecModel::default()),
            fixes: Rc::new(VecModel::default()),
            charts_f: Rc::new(VecModel::default()),
            slicers_s: Rc::new(VecModel::default()),
            slicers_f: Rc::new(VecModel::default()),
            pf_fields: Rc::new(VecModel::default()),
        };
        {
            let st = ui.global::<State>();
            st.set_cells0(ModelRc::from(models.cells[0].clone()));
            st.set_cells1(ModelRc::from(models.cells[1].clone()));
            st.set_cells2(ModelRc::from(models.cells[2].clone()));
            st.set_cells3(ModelRc::from(models.cells[3].clone()));
            st.set_col_headers_f(ModelRc::from(models.colh_f.clone()));
            st.set_col_headers(ModelRc::from(models.colh_s.clone()));
            st.set_row_headers_f(ModelRc::from(models.rowh_f.clone()));
            st.set_row_headers(ModelRc::from(models.rowh_s.clone()));
            st.set_charts_s(ModelRc::from(models.charts_s.clone()));
            st.set_tabs(ModelRc::from(models.tabs.clone()));
            st.set_charts_f(ModelRc::from(models.charts_f.clone()));
            st.set_slicers_s(ModelRc::from(models.slicers_s.clone()));
            st.set_slicers_f(ModelRc::from(models.slicers_f.clone()));
            st.set_pf_fields(ModelRc::from(models.pf_fields.clone()));
        }
        App {
            wb,
            ui: ui.as_weak(),
            undo: vec![],
            redo: vec![],
            clip: None,
            marquee: false,
            sys_clip: arboard::Clipboard::new().ok(),
            edit: None,
            view_w: 800.0,
            view_h: 600.0,
            layout: Layout::default(),
            drag: Drag::None,
            status: String::new(),
            keytip: None,
            alt_down_clean: false,
            show_formulas: false,
            painter: None,
            last_border: "bottom".into(),
            style_edit: None,
            fc_for_style: false,
            fc_for_rule: false,
            cf_edit: Default::default(),
            cf_work: Default::default(),
            cf_quick: String::new(),
            hints: Default::default(),
            flash: None,
            flash_no: None,
            tracker: None,
            err_help: None,
            err_closed: None,
            tabs_sel: Default::default(),
            tabs_count: 0,
            fd_export: None,
            move_to: vec![],
            published: String::new(),
            fd_merge: false,
            fd_import: None,
            importing: None,
            unused: vec![],
            fixing: Default::default(),
            last_fill: Some(0xFFFF00),
            last_font_color: 0xFF0000,
            last_action: None,
            pending: None,
            recent: load_recent(),
            tab_first: 0,
            show_outline: true,
            filter_col: 0,
            filter_items: vec![],
            filter_row: 0,
            table_style: None,
            name_edit: (None, false),
            filter_was: vec![],
            sort_region: Range::cell(0, 0),
            sort_levels: vec![],
            dd_region: Range::cell(0, 0),
            dd_checked: vec![],
            input_purpose: String::new(),
            tab_menu_index: 0,
            ghost: None,
            sel_box: None,
            handle_at: None,
            confirm: None,
            lossy_ok: None,
            pending_move: None,
            tc_pending: None,
            models,
            tc: TcState::default(),
            sheet_list: vec![],
            last_active: None,
            fd_dir: std::path::PathBuf::from("/"),
            fd_entries: vec![],
            fd_places: vec![],
            fd_then_pending: false,
            fd_pending_path: None,
            sel_chart: None,
            slicer_ui: Default::default(),
            adding_area: false,
            chart_el: None,
            fmt_pane: false,
            fmt_key: String::new(),
            fmt_error: String::new(),
            note_edit: None,
            note_hover: None,
            guard_due: false,
            asking: Default::default(),
            fd_new_password: None,
            unsaved_since: None,
            autosave_told: false,
            autosaving: false,
            file_time: None,
            link_press: None,
            show_all_notes: false,
            ref_boxes: vec![],
            ref_pick: None,
            print_pages: vec![],
            print_page: 0,
            print_printers: vec![],
            links_list: vec![],
            links_sel: 0,
            formula_refs: vec![],
            dv_pending: None,
            dv_circles: vec![],
            dv_items: vec![],
            settings: settings::Settings::load(),
            settings_before: None,
            qat_edit: Vec::new(),
            menu_edit: Default::default(),
            pbp_hits: Vec::new(),
            job: None,
            calc: None,
            after_save: None,
            saving_was_dirty: false,
            select_data: None,
            quick_fmt: false,
            desktop: Default::default(),
            sheet_colours: Default::default(),
            rev: 0,
            sel_chart_sheet: 0,
            chart_cache: vec![],
            chart_clip: None,
            pivot_fieldlist: true,
            pivot_ui: objects::PivotUi::default(),
        }
    }

    pub fn ui(&self) -> AppWindow {
        self.ui.upgrade().expect("window")
    }

    pub fn sel(&self) -> Range {
        let sh = self.wb.sheet();
        Range::new(sh.sel_anchor.0, sh.sel_anchor.1, sh.sel_end.0, sh.sel_end.1)
    }

    /// Every area of the selection, earlier Ctrl-selected areas first, the current one last.
    pub fn sel_areas(&self) -> Vec<Range> {
        let mut v = self.wb.sheet().sel_more.clone();
        v.push(self.sel());
        v
    }

    pub fn multi_area(&self) -> bool {
        !self.wb.sheet().sel_more.is_empty()
    }

    /// Start a new selection area with Ctrl held, keeping the existing ones.
    pub fn begin_area(&mut self) {
        let prev = self.sel_areas();
        self.adding_area = true;
        self.wb.sheet_mut().sel_more = prev;
    }

    pub fn cursor(&self) -> (u32, u32) {
        self.wb.sheet().cursor
    }

    /// Record an undo point before a mutation.
    pub fn checkpoint(&mut self) {
        self.rev += 1;
        let snap = self.wb.clone();
        self.undo.push(snap);
        let cells: usize = self.wb.sheets.iter().map(|s| s.cells.len()).sum();
        let limit = if cells > 500_000 { 5 } else if cells > 100_000 { 20 } else { 100 };
        while self.undo.len() > limit {
            self.undo.remove(0);
        }
        self.redo.clear();
        self.wb.dirty = true;
        self.guard_due = true;
    }

    pub fn undo(&mut self) {
        self.rev += 1;
        if let Some(prev) = self.undo.pop() {
            let mut cur = std::mem::replace(&mut self.wb, prev);
            carry_calc(&mut cur, &mut self.wb);
            tabula::trace::Tracked::carry(&cur, &mut self.wb);
            let (path, active) = (cur.path.clone(), cur.active);
            // (the file's password isn't part of what's undone)
            self.wb.password = cur.password.clone();
            self.guard_due = false;
            self.redo.push(cur);
            self.wb.path = path;
            self.wb.active = active.min(self.wb.sheets.len() - 1);
            self.wb.dirty = true;
            self.status = "Undo".into();
        }
    }

    pub fn redo(&mut self) {
        self.rev += 1;
        if let Some(next) = self.redo.pop() {
            let mut cur = std::mem::replace(&mut self.wb, next);
            carry_calc(&mut cur, &mut self.wb);
            tabula::trace::Tracked::carry(&cur, &mut self.wb);
            let path = cur.path.clone();
            self.wb.password = cur.password.clone();
            self.guard_due = false;
            self.undo.push(cur);
            self.wb.path = path;
            self.wb.active = self.wb.active.min(self.wb.sheets.len() - 1);
            self.wb.dirty = true;
            self.status = "Redo".into();
        }
    }

    pub fn set_selection(&mut self, anchor: (u32, u32), end: (u32, u32), cursor: (u32, u32)) {
        let adding = self.adding_area;
        let sh = self.wb.sheet_mut();
        if !adding {
            sh.sel_more.clear();
        }
        sh.sel_anchor = anchor;
        sh.sel_end = end;
        sh.cursor = cursor;
    }

    pub fn select_cell(&mut self, r: u32, c: u32) {
        let (r, c) = (r.min(MAX_ROWS - 1), c.min(MAX_COLS - 1));
        if !tabula::protect::selectable(&self.wb, self.wb.active, r, c) {
            return;
        }
        // expand to merge
        if let Some(m) = self.wb.sheet().merge_at(r, c) {
            self.set_selection((m.r1, m.c1), (m.r2, m.c2), (m.r1, m.c1));
        } else {
            self.set_selection((r, c), (r, c), (r, c));
        }
        self.ensure_visible(r, c);
    }

    /// Scroll so (r,c) is visible.
    pub fn ensure_visible(&mut self, r: u32, c: u32) {
        let (vw, vh) = (self.view_w, self.view_h);
        let zoom = self.wb.sheet().zoom;
        let sh = self.wb.sheet_mut();
        if r >= sh.freeze_rows {
            if r <= sh.top_row.max(sh.freeze_rows) {
                sh.top_row = r.max(sh.freeze_rows);
                sh.off_y = 0.0;
            } else {
                // compute bottom-most visible row
                let mut y: f32 = (0..sh.freeze_rows).map(|x| sh.row_height(x) * zoom).sum::<f32>() - sh.off_y;
                let mut rr = sh.top_row.max(sh.freeze_rows);
                let mut last_full = rr;
                while rr < MAX_ROWS && y < vh {
                    let h = sh.row_height(rr) * zoom;
                    if y + h <= vh {
                        last_full = rr;
                    }
                    y += h;
                    rr += 1;
                }
                if r > last_full {
                    // scroll down so r is the last fully visible row
                    let mut acc: f32 = (0..sh.freeze_rows).map(|x| sh.row_height(x) * zoom).sum();
                    let mut top = r;
                    acc += sh.row_height(r) * zoom;
                    while top > sh.freeze_rows {
                        let h = sh.row_height(top - 1) * zoom;
                        if acc + h > vh {
                            break;
                        }
                        acc += h;
                        top -= 1;
                    }
                    sh.top_row = top;
                    sh.off_y = 0.0;
                }
            }
        }
        if c >= sh.freeze_cols {
            if c <= sh.left_col.max(sh.freeze_cols) {
                sh.left_col = c.max(sh.freeze_cols);
                sh.off_x = 0.0;
            } else {
                let mut x: f32 = (0..sh.freeze_cols).map(|x| sh.col_width(x) * zoom).sum::<f32>() - sh.off_x;
                let mut cc = sh.left_col.max(sh.freeze_cols);
                let mut last_full = cc;
                while cc < MAX_COLS && x < vw {
                    let w = sh.col_width(cc) * zoom;
                    if x + w <= vw {
                        last_full = cc;
                    }
                    x += w;
                    cc += 1;
                }
                if c > last_full {
                    let mut acc: f32 = (0..sh.freeze_cols).map(|x| sh.col_width(x) * zoom).sum();
                    let mut left = c;
                    acc += sh.col_width(c) * zoom;
                    while left > sh.freeze_cols {
                        let w = sh.col_width(left - 1) * zoom;
                        if acc + w > vw {
                            break;
                        }
                        acc += w;
                        left -= 1;
                    }
                    sh.left_col = left;
                    sh.off_x = 0.0;
                }
            }
        }
    }

    pub fn file_title(&self) -> String {
        let name = self.wb.path.as_ref().and_then(|p| p.file_name()).map(|n| n.to_string_lossy().to_string()).unwrap_or_else(|| "Book1".into());
        if self.wb.dirty { format!("{} •", name) } else { name }
    }

    /// Push everything to the UI.
    pub fn refresh(&mut self) {
        if self.guard_due && self.drag == Drag::None {
            self.guard();
            self.guard_due = false;
        }
        let t = std::time::Instant::now();
        self.settle_tracker();
        self.render_grid();
        let tg = t.elapsed();
        self.render_chrome();
        if tabula::profiling() {
            eprintln!("refresh: grid {:.2?}, chrome {:.2?}", tg, t.elapsed() - tg);
        }
    }

    /// Scroll the sheet-tab strip so the active sheet's tab is visible.
    pub fn ensure_tab_visible(&mut self) {
        let vis = self.visible_sheets();
        let Some(p) = vis.iter().position(|i| *i == self.wb.active) else { return };
        let tw = self.ui().global::<State>().get_tabs_w();
        let strip = if tw < 0.0 { (self.view_w + 60.0) * 0.6 - 74.0 } else { tw };
        let cap = ((strip - 30.0) / 84.0).floor().max(1.0) as usize;
        if p < self.tab_first {
            self.tab_first = p;
        } else if p >= self.tab_first + cap {
            self.tab_first = p + 1 - cap;
        }
    }

    pub fn render_chrome(&mut self) {
        if self.last_active != Some(self.wb.active) {
            self.last_active = Some(self.wb.active);
            self.ensure_tab_visible();
        }
        self.render_objects_chrome();
        self.show_tracker();
        let ui = self.ui();
        let st = ui.global::<State>();
        let si = self.wb.active;
        let sh = self.wb.sheet();
        // tabs
        let tabs: Vec<crate::TabVM> = self
            .visible_sheets()
            .into_iter()
            .skip(self.tab_first)
            .map(|i| {
                let s = &self.wb.sheets[i];
                crate::TabVM { name: s.name.clone().into(), active: i == si, selected: self.tab_selected(i), color: rgb(s.tab_color.unwrap_or(0)), has_color: s.tab_color.is_some(), index: i as i32, text_color: rgb(s.tab_color.map(settings::contrast_text).unwrap_or(0)) }
            })
            .collect();
        // updated in place, so a tab isn't rebuilt between the two clicks of a double-click
        render::sync(&self.models.tabs, tabs);
        st.set_title(self.file_title().into());
        st.set_can_undo(!self.undo.is_empty());
        st.set_manual_calc(self.wb.manual_calc);
        st.set_calc_pending((self.wb.manual_calc || self.wb.calc_interrupted) && self.wb.calc_pending);
        st.set_show_all_notes(self.show_all_notes);
        st.set_sheet_protected(sh.protected());
        st.set_book_protected(self.wb.protection.is_some());
        st.set_has_password(self.wb.password.is_some());
        st.set_autosave_on(self.settings.autosave != 0);
        st.set_autosave_minutes(if self.settings.autosave_last == 2 { self.settings.autosave_own } else { self.settings.autosave_every } as i32);
        st.set_has_note(sh.comments.contains_key(&sh.cursor));
        st.set_pl_gridlines(sh.page.gridlines);
        st.set_pl_headings(sh.page.headings);
        st.set_can_redo(!self.redo.is_empty());
        // name box & formula bar
        let (cr, cc) = sh.cursor;
        let sel = self.sel();
        let name = if self.drag == Drag::Cells && (sel.rows() > 1 || sel.cols() > 1) {
            format!("{}R x {}C", sel.rows(), sel.cols())
        } else {
            tabula::names::name_of(&self.wb, si, sel).map(|n| n.to_string()).unwrap_or_else(|| tabula::address::CellRef::new(cr, cc).to_a1())
        };
        st.set_name_box(name.into());
        if self.edit.is_none() {
            let mut input = self.wb.input_text(si, cr, cc);
            if input.is_empty() && sh.is_spill_target(cr, cc) {
                input = self.spill_anchor_formula(cr, cc).unwrap_or_default();
            }
            if tabula::protect::formula_hidden(&self.wb, si, cr, cc) {
                input.clear();
            }
            // (a report's labels aren't typed, so need no apostrophe to stay text)
            if input.starts_with('\'') && self.active_pivot().is_some() {
                input.remove(0);
            }
            st.set_edit_text(input.clone().into());
            st.set_formula_text(input.into());
            st.set_editing(false);
        }
        // ribbon state from active cell style
        let style = self.wb.style(sh.style_id(cr, cc)).clone();
        st.set_font_name(style.font_name.clone().into());
        st.set_font_size(fmt_pt(style.font_size).into());
        st.set_is_bold(style.bold);
        st.set_is_italic(style.italic);
        st.set_is_underline(style.underline != tabula::workbook::Underline::None);
        st.set_is_strike(style.strike);
        use tabula::workbook::{HAlign, VAlign};
        st.set_h_align(match style.h_align {
            HAlign::Left => 1,
            HAlign::Center | HAlign::CenterAcross => 2,
            HAlign::Right => 3,
            _ => 0,
        });
        st.set_v_align(match style.v_align {
            VAlign::Top => 0,
            VAlign::Center => 1,
            VAlign::Bottom => 2,
        });
        st.set_is_wrap(style.wrap);
        st.set_is_merged(sh.merge_at(cr, cc).is_some());
        st.set_numfmt_name(numfmt_name(&style.num_fmt).into());
        st.set_filter_on(sh.table_at(cr, cc).map(|t| t.filter.is_some()).unwrap_or(sh.autofilter.is_some()));
        st.set_show_formulas(self.show_formulas);
        st.set_show_gridlines(sh.show_gridlines);
        st.set_painter_on(self.painter.is_some());
        st.set_last_fill(rgb(self.last_fill.unwrap_or(0xFFFFFF)));
        st.set_last_font_color(rgb(self.last_font_color));
        st.set_zoom((sh.zoom * 100.0).round() as i32);
        // status
        let mode = match &self.edit {
            Some(e) if e.point.is_some() => "Point",
            Some(e) if e.mode == EditMode::Edit => "Edit",
            Some(_) => "Enter",
            None => "Ready",
        };
        st.set_mode(mode.into());
        let mut status = self.status.clone();
        if self.wb.circular && status.is_empty() {
            // as Excel: name a cell in the loop, with its sheet if it's on another one
            status = match self.wb.circular_cells.first() {
                Some(&(s, r, c)) if s < self.wb.sheets.len() => {
                    let a = format!("{}{}", tabula::address::col_to_letters(c), r + 1);
                    if s == self.wb.active { format!("Circular References: {}", a) } else { format!("Circular References: {}!{}", self.wb.sheets[s].name, a) }
                }
                _ => "Circular References".into(),
            };
            if self.wb.iterate {
                status.push_str("  (iterative calculation is on)");
            }
        }
        if let Some(k) = self.kept_pivot().filter(|_| status.is_empty()) {
            status = format!("'{}' is shown as Excel saved it (Alt+F5 says why)", k.name);
        }
        if self.marquee && status.is_empty() {
            status = "Select destination and press ENTER or choose Paste".into();
        }
        st.set_status(status.into());
        st.set_stats(self.selection_stats().into());
        st.set_keytips(self.keytip.as_ref().map(|k| format!("Key Tips: {}", if k.is_empty() { "F File · H Home · M Formulas · A Data · W View · E Edit (legacy)".to_string() } else { format!("Alt, {}", k.split("").filter(|x| !x.is_empty()).collect::<Vec<_>>().join(", ")) })).unwrap_or_default().into());
        let recent: Vec<SharedString> = self.recent.iter().map(|s| s.as_str().into()).collect();
        st.set_recent(ModelRc::new(VecModel::from(recent)));
    }

    pub fn spill_anchor_formula(&self, r: u32, c: u32) -> Option<String> {
        let sh = self.wb.sheet();
        // search up/left for the anchor whose spill covers (r,c)
        for ((ar, ac), cell) in sh.cells.range(..=(r, c)).rev().take(5000) {
            if *ar > r || *ac > c {
                continue;
            }
            if let Some(f) = &cell.formula {
                let _ = f;
                // anchor if every cell between is spill
                let covers = (*ar..=r).all(|rr| (*ac..=c).all(|cc| (rr == *ar && cc == *ac) || sh.spill.contains_key(&(rr, cc))));
                if covers {
                    return Some(format!("={}", cell.formula.as_ref().unwrap()));
                }
            }
        }
        None
    }

    fn selection_stats(&self) -> String {
        let areas = self.sel_areas();
        if areas.len() == 1 && areas[0].rows() == 1 && areas[0].cols() == 1 {
            return String::new();
        }
        let sh = self.wb.sheet();
        let mut sum = 0.0;
        let mut n_num = 0;
        let mut count = 0;
        // overlapping areas count each cell once
        let mut seen: std::collections::HashSet<(u32, u32)> = std::collections::HashSet::new();
        for sel in &areas {
            let mut keys = tabula::ops::cells_in(sh, *sel);
            keys.extend(sh.spill.keys().filter(|(r, c)| sel.contains(*r, *c) && sh.get(*r, *c).is_none()).copied());
            for (r, c) in keys {
                if sh.row_hidden(r) || !seen.insert((r, c)) {
                    continue;
                }
                if let Some(v) = sh.value_ref(r, c) {
                    if !v.is_empty() {
                        count += 1;
                    }
                    if let tabula::value::Value::Number(n) = v {
                        sum += n;
                        n_num += 1;
                    }
                }
            }
        }
        if count == 0 {
            return String::new();
        }
        let fmt = &self.wb.style(sh.style_id(sh.cursor.0, sh.cursor.1)).num_fmt;
        let f = |x: f64| {
            let s = tabula::numfmt::format_number(x, if fmt.eq_ignore_ascii_case("general") { "General" } else { fmt }).text;
            s.trim().to_string()
        };
        if n_num > 0 {
            format!("Average: {}    Count: {}    Sum: {}", f(sum / n_num as f64), count, f(sum))
        } else {
            format!("Count: {}", count)
        }
    }

    pub fn set_dialog(&self, name: &str) {
        if name == "message" {
            // tall enough for the text, at about 62 letters to a line
            let ui = self.ui();
            let d = ui.global::<Dlg>();
            let lines: usize = d.get_msg_text().split('\n').map(|l| l.chars().count().div_ceil(62).max(1)).sum();
            d.set_msg_height((110.0 + lines as f32 * 17.0).clamp(200.0, 560.0));
        }
        let other = self.ui().global::<State>().get_dialog() != name;
        self.ui().global::<State>().set_dialog(name.into());
        // keys go to the grid again, which also has those of a message, and of the windows that
        // open from another one without putting the cursor in a box of their own
        if name.is_empty() || name == "message" || (other && matches!(name, "format-cells" | "cond-format" | "cond-manage")) {
            self.focus_grid();
        }
    }

    pub fn message(&mut self, title: &str, text: &str) {
        let ui = self.ui();
        let d = ui.global::<Dlg>();
        d.set_msg_title(title.into());
        d.set_msg_text(text.into());
        d.set_msg_buttons(1);
        self.set_dialog("message");
    }

    pub fn add_recent(&mut self, p: &std::path::Path) {
        let s = p.to_string_lossy().to_string();
        self.recent.retain(|x| *x != s);
        self.recent.insert(0, s);
        self.recent.truncate(12);
        save_recent(&self.recent);
    }

    pub fn visible_sheets(&self) -> Vec<usize> {
        (0..self.wb.sheets.len()).filter(|i| !self.wb.sheets[*i].hidden).collect()
    }

    /// Make sure the active sheet is visible (e.g. after hiding it or opening a file).
    pub fn fix_active_visible(&mut self) {
        if self.wb.sheets[self.wb.active].hidden {
            if let Some(i) = self.visible_sheets().into_iter().find(|i| *i >= self.wb.active).or_else(|| self.visible_sheets().last().copied()) {
                self.wb.active = i;
            } else {
                self.wb.sheets[self.wb.active].hidden = false;
            }
        }
        let vis = self.visible_sheets();
        self.tab_first = self.tab_first.min(vis.len().saturating_sub(1));
    }

    pub fn focus_grid(&self) {
        let __ui = self.ui();
        let st = __ui.global::<State>();
        if st.get_dialog() == "password" {
            // its box is where typing goes
            return;
        }
        st.set_grid_focus_serial(st.get_grid_focus_serial() + 1);
    }


}

pub fn rgb(c: u32) -> slint::Color {
    slint::Color::from_rgb_u8((c >> 16) as u8, (c >> 8) as u8, c as u8)
}

pub fn from_color(c: slint::Color) -> u32 {
    ((c.red() as u32) << 16) | ((c.green() as u32) << 8) | c.blue() as u32
}

pub fn fmt_pt(tenths: u16) -> String {
    if tenths % 10 == 0 { format!("{}", tenths / 10) } else { format!("{:.1}", tenths as f32 / 10.0) }
}

pub fn numfmt_name(f: &str) -> String {
    if f.eq_ignore_ascii_case("general") {
        return "General".into();
    }
    if f == "@" {
        return "Text".into();
    }
    if f.contains("* ") || f.starts_with("_-") || f.starts_with("_(") {
        return "Accounting".into();
    }
    if tabula::numfmt::is_date_format(f) {
        let l = f.to_lowercase();
        if l.contains('h') || l.contains('s') {
            if l.contains('d') || l.contains('y') { return "Date & Time".into(); }
            return "Time".into();
        }
        if l.contains("dddd") || l.contains("mmmm") {
            return "Long Date".into();
        }
        return "Short Date".into();
    }
    if f.contains('%') {
        return "Percentage".into();
    }
    if f.contains('/') {
        return "Fraction".into();
    }
    if f.to_uppercase().contains("E+") {
        return "Scientific".into();
    }
    if f.contains('£') || f.contains('$') || f.contains('€') {
        return "Currency".into();
    }
    if f.contains('0') || f.contains('#') {
        return "Number".into();
    }
    "Custom".into()
}

pub(crate) fn config_dir() -> std::path::PathBuf {
    let base = std::env::var("XDG_CONFIG_HOME").map(std::path::PathBuf::from).unwrap_or_else(|_| std::path::PathBuf::from(std::env::var("HOME").unwrap_or_else(|_| ".".into())).join(".config"));
    base.join("tabula")
}

fn load_recent() -> Vec<String> {
    std::fs::read_to_string(config_dir().join("recent")).map(|s| s.lines().filter(|l| !l.is_empty()).map(|l| l.to_string()).collect()).unwrap_or_default()
}

fn save_recent(v: &[String]) {
    let d = config_dir();
    let _ = std::fs::create_dir_all(&d);
    let _ = std::fs::write(d.join("recent"), v.join("\n"));
}

/// Hands the dependency graph from the workbook being left (on undo or redo) to the one taking
/// its place, logging the cells that differ as changed. The next recalculation then only syncs
/// those, instead of rebuilding the graph for the whole workbook (seconds on a large model).
fn carry_calc(from: &mut Workbook, to: &mut Workbook) {
    if from.deps.0.is_none() || from.sheets.len() != to.sheets.len() || from.sheets.iter().zip(&to.sheets).any(|(a, b)| a.name != b.name) {
        return;
    }
    let mut diffs = Vec::with_capacity(to.sheets.len());
    for (a, b) in from.sheets.iter().zip(&to.sheets) {
        match b.cells.differences(&a.cells, 200_000) {
            Some(d) => diffs.push(d),
            None => return,
        }
    }
    for (s, d) in to.sheets.iter_mut().zip(diffs) {
        for k in d {
            s.cells.mark_changed(k);
        }
    }
    to.deps = std::mem::take(&mut from.deps);
    to.calc_interrupted |= from.calc_interrupted;
}
