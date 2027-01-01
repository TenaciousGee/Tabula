//! Data > Import Data and Fix Misspellings, Review > Find Unused Data, and View > Focus Cell.

use super::App;
use super::commands::{chk, mi, sep};
use super::jobs::{Job, JobKind, JobResult};
use crate::{BloatVM, Dtl, FixVM, ImColVM, MenuEntryVM, State};
use slint::{ComponentHandle, ModelRc, SharedString, VecModel};
use std::path::{Path, PathBuf};
use tabula::address::Range;
use tabula::import::{self, Encoding, Part, Rows, Split, TextOptions};
use tabula::ops::ColFmt;
use tabula::value::Value;
use tabula::workbook::Sheet;
use tabula::{bloat, fuzzy};

/// Colours for Focus Cell, green first as in Excel.
pub const FOCUS: [(&str, u32); 10] = [
    ("Green", 0x21A366),
    ("Blue", 0x2F7FD8),
    ("Light blue", 0x35B6E6),
    ("Purple", 0x8456D6),
    ("Pink", 0xE0569A),
    ("Red", 0xE04B41),
    ("Orange", 0xF08A24),
    ("Yellow", 0xEBC21C),
    ("Teal", 0x14A3A0),
    ("Grey", 0x808890),
];

pub struct Importing {
    path: PathBuf,
    /// A text file as it is on disk.
    bytes: Option<Vec<u8>>,
    parts: Vec<Part>,
    /// The part that's showing.
    sel: usize,
    formats: Vec<ColFmt>,
    split: Split,
    /// Told that there's data where it would go.
    warned: Option<String>,
}

const COLUMN_KINDS: [&str; 6] = ["General", "Text", "Date (D/M/Y)", "Date (M/D/Y)", "Date (Y/M/D)", "Leave out"];

fn column_kind(f: &ColFmt) -> usize {
    match f {
        ColFmt::General => 0,
        ColFmt::Text => 1,
        ColFmt::Date(o) => match o.as_str() {
            "MDY" => 3,
            "YMD" => 4,
            _ => 2,
        },
        ColFmt::Skip => 5,
    }
}

/// Rows shown in the preview.
const PREVIEW: usize = 60;
const PREVIEW_COLS: usize = 60;

fn thousands(n: usize) -> String {
    tabula::numfmt::format_number(n as f64, "#,##0").text
}

fn counted(n: usize, one: &str, many: &str) -> String {
    format!("{} {}", thousands(n), if n == 1 { one } else { many })
}

fn model<T: Clone + 'static>(v: Vec<T>) -> ModelRc<T> {
    ModelRc::new(VecModel::from(v))
}

/// Whether a new sheet can have this name, and if not why.
fn new_sheet_name(wb: &tabula::workbook::Workbook, n: &str) -> Result<(), &'static str> {
    if n.is_empty() || n.chars().count() > 31 || n.contains(['\\', '/', '?', '*', '[', ']', ':']) || n.starts_with('\'') || n.ends_with('\'') {
        return Err("That sheet name isn't valid. It can have up to 31 characters, but not \\ / ? * [ ] or :");
    }
    if wb.sheet_index(n).is_some() { Err("There's already a sheet with that name. Type a different one.") } else { Ok(()) }
}

/// Fix Misspellings: what was found, and which are ticked.
#[derive(Default)]
pub struct Fixing {
    sheet: usize,
    range: Option<Range>,
    fixes: Vec<(fuzzy::Fix, bool)>,
}

impl App {
    pub fn focus_menu(&self) -> Vec<MenuEntryVM> {
        let s = &self.settings;
        let mut v = vec![chk("Highlight the Row and Column", "focus-cell", s.focus_cell), chk("Show with Find and Replace", "focus-find", s.focus_find), sep()];
        v.extend(FOCUS.iter().enumerate().map(|(i, c)| chk(c.0, &format!("focus-colour:{}", i), s.focus_colour == i)));
        v
    }

    /// Whether the selected cell's row and column are highlighted now.
    pub fn focus_shows(&self) -> bool {
        self.settings.focus_cell || self.settings.focus_find && self.ui().global::<State>().get_dialog() == "find"
    }

    pub fn import_menu(&self) -> Vec<MenuEntryVM> {
        let mut v = vec![mi("From Any File…", "import"), sep()];
        v.extend(import::KINDS.iter().enumerate().map(|(i, k)| mi(&format!("From {}…", k.0), &format!("import:{}", i))));
        v
    }

    pub fn import_col_menu(&self, i: usize) -> Vec<MenuEntryVM> {
        let now = self.importing.as_ref().and_then(|s| s.formats.get(i)).map_or(0, column_kind);
        let mut v: Vec<MenuEntryVM> = COLUMN_KINDS.iter().enumerate().map(|(k, n)| chk(n, &format!("import-type:{}:{}", i, k), now == k)).collect();
        v.push(sep());
        v.push(mi("Every Column as Text", "import-type:all:1"));
        v.push(mi("Every Column as General", "import-type:all:0"));
        v
    }

    pub fn datatools_command(&mut self, cmd: &str) -> bool {
        let ui = self.ui();
        let d = ui.global::<Dtl>();
        let after = |p: &str| cmd.strip_prefix(p).and_then(|n| n.parse::<usize>().ok());
        match cmd {
            // ---- Focus Cell ----
            "focus-cell" => {
                self.settings.focus_cell = !self.settings.focus_cell;
                self.settings.save();
            }
            "focus-find" => {
                self.settings.focus_find = !self.settings.focus_find;
                self.settings.save();
            }
            _ if after("focus-colour:").is_some() => {
                self.settings.focus_colour = after("focus-colour:").unwrap_or(0).min(FOCUS.len() - 1);
                self.settings.focus_cell = true;
                self.settings.save();
            }
            // ---- importing ----
            "import" => self.choose_import(None),
            _ if after("import:").is_some() => self.choose_import(after("import:")),
            "import-part" => {
                let k = d.get_im_part().max(0) as usize;
                if let Some(s) = &mut self.importing {
                    s.sel = k.min(s.parts.len().saturating_sub(1));
                    s.formats.clear();
                }
                self.show_import(true);
            }
            "import-read" => self.read_text(),
            "import-ok" => self.finish_import(),
            "import-cancel" => {
                self.importing = None;
                self.set_dialog("");
            }
            _ if cmd.starts_with("import-type:") => {
                let mut p = cmd[12..].split(':');
                let (which, kind) = (p.next().unwrap_or(""), p.next().and_then(|k| k.parse().ok()).unwrap_or(0));
                let f = match kind {
                    1 => ColFmt::Text,
                    2 => ColFmt::Date("DMY".into()),
                    3 => ColFmt::Date("MDY".into()),
                    4 => ColFmt::Date("YMD".into()),
                    5 => ColFmt::Skip,
                    _ => ColFmt::General,
                };
                if let Some(s) = &mut self.importing {
                    match which.parse::<usize>() {
                        Ok(i) if i < s.formats.len() => s.formats[i] = f,
                        _ => s.formats.iter_mut().for_each(|x| *x = f.clone()),
                    }
                }
                self.show_import(false);
            }
            // ---- unused data ----
            "bloat" => {
                if self.busy() {
                    self.status = "Please wait until the current file has finished.".into();
                    return true;
                }
                self.show_busy("Looking for what isn't used…");
                let wb = self.wb.clone();
                let handle = std::thread::Builder::new().stack_size(tabula::calcprogress::STACK).spawn(move || JobResult::Reviewed(bloat::review(&wb))).expect("thread");
                self.job = Some(Job { kind: JobKind::Review(self.rev as u64), handle });
            }
            "bloat-all" | "bloat-none" | "bloat-empty" => {
                for (f, on) in &mut self.unused {
                    *on = cmd == "bloat-all" || cmd == "bloat-empty" && f.empty;
                }
                self.show_unused();
            }
            "bloat-delete" => self.delete_unused(),
            _ if after("bloat-tick:").is_some() => {
                if let Some(f) = self.unused.get_mut(after("bloat-tick:").unwrap_or(0)) {
                    f.1 = !f.1;
                }
                self.show_unused();
            }
            _ if after("bloat-go:").is_some() => {
                if let Some(s) = self.unused.get(after("bloat-go:").unwrap_or(0)).and_then(|f| self.wb.sheet_index(&f.0.sheet)) {
                    self.see(s, Range::cell(0, 0));
                }
            }
            // ---- misspellings ----
            "spelling" => {
                let sel = self.sel();
                let sh = self.wb.sheet();
                // one cell: the column it's in, as far as its data goes, without its heading
                let g = if sel.rows() == 1 && sel.cols() == 1 {
                    let r = tabula::ops::data_region(sh, sel);
                    let head = r.rows() > 1 && tabula::ops::guess_header(&self.wb, self.wb.active, r);
                    Range::new(r.r1 + head as u32, sel.c1, r.r2, sel.c1)
                } else {
                    sel
                };
                self.fixing.sheet = self.wb.active;
                d.set_fs_range(g.to_a1().into());
                d.set_fs_list(false);
                self.find_misspelt();
                self.set_dialog("spelling");
            }
            "spelling-scan" => self.find_misspelt(),
            "spelling-all" | "spelling-none" => {
                self.fixing.fixes.iter_mut().for_each(|f| f.1 = cmd == "spelling-all");
                self.show_misspelt();
            }
            "spelling-ok" => self.rename_misspelt(),
            _ if after("spelling-tick:").is_some() => {
                if let Some(f) = self.fixing.fixes.get_mut(after("spelling-tick:").unwrap_or(0)) {
                    f.1 = !f.1;
                }
                self.show_misspelt();
            }
            _ if after("spelling-go:").is_some() => {
                let f = &self.fixing;
                let Some(from) = f.fixes.get(after("spelling-go:").unwrap_or(0)).map(|x| x.0.from.clone()) else { return true };
                let (s, g) = (f.sheet, f.range);
                if let (Some(sh), Some(g)) = (self.wb.sheets.get(s), g) {
                    let at = sh.cells.range((g.r1, 0)..=(g.r2, u32::MAX)).find(|(k, c)| k.1 >= g.c1 && k.1 <= g.c2 && matches!(&c.value, Value::Text(t) if *t == from)).map(|(k, _)| *k);
                    if let Some((r, c)) = at {
                        self.see(s, Range::cell(r, c));
                    }
                }
            }
            _ => return false,
        }
        true
    }

    /// Goes to some cells with a window still open.
    fn see(&mut self, s: usize, g: Range) {
        if s >= self.wb.sheets.len() {
            return;
        }
        if self.wb.sheets[s].hidden {
            self.message("Tabula", &format!("{} is hidden. Unhide it first (Home > Format > Unhide Sheet) to see it.", self.wb.sheets[s].name));
            return;
        }
        self.wb.active = s;
        self.set_selection((g.r1, g.c1), (g.r2, g.c2), (g.r1, g.c1));
        self.ensure_visible(g.r1, g.c1);
        self.ensure_tab_visible();
    }

    // -----------------------------------------------------------------------
    // Importing
    // -----------------------------------------------------------------------

    fn choose_import(&mut self, kind: Option<usize>) {
        if self.busy() {
            self.status = "Please wait until the current file has finished.".into();
            return;
        }
        if !super::filedlg::native_dialogs_available() {
            self.fd_import(kind);
            return;
        }
        let mut f = rfd::FileDialog::new().set_title("Import Data");
        match kind.and_then(|k| import::KINDS.get(k)) {
            Some((n, e)) => f = f.add_filter(*n, e),
            None => {
                let all: Vec<&str> = import::KINDS.iter().flat_map(|k| k.1.iter().copied()).collect();
                f = f.add_filter("All data files", &all);
                for (n, e) in import::KINDS {
                    f = f.add_filter(n, e);
                }
            }
        }
        if let Some(dir) = self.wb.path.as_ref().and_then(|p| p.parent()).filter(|p| p.is_dir()) {
            f = f.set_directory(dir);
        }
        if let Some(p) = f.pick_file() {
            self.start_import(&p, None);
        }
    }

    pub fn start_import(&mut self, p: &Path, password: Option<String>) {
        if self.busy() {
            self.status = "Please wait until the current file has finished.".into();
            return;
        }
        // (a file with an extension of its own is taken for text)
        let text = import::kind_of(p).is_none_or(|k| k == 0);
        let path = p.to_path_buf();
        self.show_busy(&format!("Reading {}…", p.file_name().map(|n| n.to_string_lossy().to_string()).unwrap_or_default()));
        let handle = std::thread::Builder::new()
            .stack_size(tabula::calcprogress::STACK)
            .spawn(move || {
                JobResult::Read(if text {
                    match std::fs::metadata(&path).map(|m| m.len()) {
                        Ok(n) if n > 1 << 30 => Err("The file is larger than 1 GB, which is more than Tabula can import.".into()),
                        _ => std::fs::read(&path).map(|b| (Some(b), vec![])).map_err(|e| e.to_string()),
                    }
                } else {
                    import::parts(&path, password.as_deref()).map(|v| (None, v))
                })
            })
            .expect("thread");
        self.job = Some(Job { kind: JobKind::Import(p.to_path_buf()), handle });
    }

    #[allow(clippy::type_complexity)]
    pub fn finish_reading(&mut self, p: &Path, r: Result<(Option<Vec<u8>>, Vec<Part>), String>) {
        let (bytes, parts) = match r {
            Ok(x) => x,
            Err(e) if e == tabula::crypt::NEEDED || e == tabula::crypt::WRONG => {
                self.ask_to_import(p, if e == tabula::crypt::WRONG { &e } else { "" });
                return;
            }
            Err(e) => {
                self.message("Tabula", &format!("Couldn't import {}.\n\n{}", p.display(), e));
                return;
            }
        };
        let ui = self.ui();
        let d = ui.global::<Dtl>();
        let is_text = bytes.is_some();
        d.set_im_title(p.file_name().map(|n| n.to_string_lossy().to_string()).unwrap_or_default().into());
        d.set_im_text(is_text);
        d.set_im_split(0);
        d.set_im_enc(0);
        d.set_im_quote(0);
        d.set_im_merge(false);
        d.set_im_skip(0);
        d.set_im_other("".into());
        d.set_im_table(false);
        d.set_im_part(0);
        d.set_im_parts(model(parts.iter().map(|p| SharedString::from(format!("{}  ({}, {})", p.name, counted(p.rows.len(), "row", "rows"), counted(p.rows.iter().map(|r| r.len()).max().unwrap_or(0), "column", "columns")))).collect()));
        let (r, c) = self.cursor();
        d.set_im_cell(import::cell_name((r, c)).into());
        // an empty sheet is as good as a new one
        d.set_im_here(self.wb.sheet().cells.is_empty() && !self.wb.sheet().protected());
        d.set_im_name(import::sheet_name(&self.wb, p, None).into());
        self.importing = Some(Importing { path: p.to_path_buf(), bytes, parts, sel: 0, formats: vec![], split: Split::Auto, warned: None });
        if is_text { self.read_text() } else { self.show_import(true) }
        self.set_dialog("import");
    }

    /// Splits a text file as the window says.
    fn read_text(&mut self) {
        let ui = self.ui();
        let d = ui.global::<Dtl>();
        let Some(s) = &mut self.importing else { return };
        let Some(b) = &s.bytes else { return };
        let o = TextOptions {
            encoding: [Encoding::Auto, Encoding::Utf8, Encoding::Utf16, Encoding::Windows1252][d.get_im_enc().clamp(0, 3) as usize],
            split: match d.get_im_split() {
                1 => Split::By(vec![',']),
                2 => Split::By(vec!['\t']),
                3 => Split::By(vec![';']),
                4 => Split::By(vec!['|']),
                5 => Split::By(vec![' ']),
                6 => Split::By(d.get_im_other().chars().collect()),
                7 => Split::Fixed(vec![]),
                8 => Split::By(vec![]),
                _ => Split::Auto,
            },
            quote: [Some('"'), Some('\''), None][d.get_im_quote().clamp(0, 2) as usize],
            merge: d.get_im_merge(),
            skip: d.get_im_skip().max(0) as usize,
        };
        let (rows, split) = import::text_rows(&import::decode(b, o.encoding), &tabula::io::ext(&s.path), &o);
        let before = s.parts.first().and_then(|p| p.rows.iter().map(|r| r.len()).max());
        let wide = rows.iter().map(|r| r.len()).max();
        s.parts = vec![Part { name: String::new(), rows }];
        s.sel = 0;
        s.split = split;
        if before != wide {
            s.formats.clear();
        }
        let first = before.is_none();
        self.show_import(first || before != wide);
    }

    /// Shows the start of what will be imported. `new` when it's something else than before.
    fn show_import(&mut self, new: bool) {
        let ui = self.ui();
        let d = ui.global::<Dtl>();
        let Some(s) = &mut self.importing else { return };
        s.warned = None;
        let empty: Rows = vec![];
        let rows = s.parts.get(s.sel).map_or(&empty, |p| &p.rows);
        let wide = rows.iter().map(|r| r.len()).max().unwrap_or(0);
        s.formats.resize(wide, ColFmt::General);
        if new {
            d.set_im_head(import::has_headings(rows));
            if s.bytes.is_none() && s.parts.len() > 1 {
                let name = s.parts[s.sel].name.split(" (").next().unwrap_or("").to_string();
                // (a number or a place in the file says less than the file's own name)
                let plain = ["Table ", "Page ", "All tables", "Everything"].iter().any(|p| name.starts_with(p)) || name == "Data" || name == "Text";
                d.set_im_name(import::sheet_name(&self.wb, &s.path, (!plain).then_some(&name)).into());
            }
        }
        let cols: Vec<ImColVM> = (0..wide.min(PREVIEW_COLS))
            .map(|c| {
                let cells: Vec<SharedString> = rows.iter().take(PREVIEW).map(|r| r.get(c).map(|f| f.text.chars().take(80).map(|c| if c == '\n' || c == '\r' { ' ' } else { c }).collect::<String>()).unwrap_or_default().into()).collect();
                let k = column_kind(&s.formats[c]);
                ImColVM { head: "".into(), kind: COLUMN_KINDS[k].into(), chars: cells.iter().map(|t| t.chars().count()).max().unwrap_or(0) as i32, skip: k == 5, cells: model(cells) }
            })
            .collect();
        d.set_im_cols(model(cols));
        let mut note = format!("{} and {}", counted(rows.len(), "row", "rows"), counted(wide, "column", "columns"));
        if s.bytes.is_some() {
            note.push_str(&match &s.split {
                Split::Fixed(_) => ", split into columns of fixed width".to_string(),
                Split::By(v) => match v.first() {
                    None => ", not split".into(),
                    Some(c) => format!(", split by {}", match c { ',' => "commas".into(), '\t' => "tabs".into(), ';' => "semicolons".into(), '|' => "vertical bars".into(), ' ' => "spaces".into(), c => format!("\"{}\"", c) }),
                },
                Split::Auto => String::new(),
            });
        }
        if rows.len() > PREVIEW || wide > PREVIEW_COLS {
            note.push_str(&format!(". The first {} are shown", if rows.len() > PREVIEW { format!("{} rows", PREVIEW) } else { format!("{} columns", PREVIEW_COLS) }));
        }
        if rows.len() > tabula::address::MAX_ROWS as usize {
            note.push_str(". There are more rows than a sheet has room for, so the last ones will be left out");
        }
        d.set_im_note(note.into());
        d.set_im_error("".into());
        d.set_im_ok("Import".into());
    }

    fn finish_import(&mut self) {
        let ui = self.ui();
        let d = ui.global::<Dtl>();
        let Some(s) = &self.importing else { return };
        let Some(rows) = s.parts.get(s.sel).map(|p| &p.rows) else { return };
        let (here, head) = (d.get_im_here(), d.get_im_head());
        let name = d.get_im_name().trim().to_string();
        let mut at = (0, 0);
        if here {
            let Some((c, ..)) = tabula::address::parse_a1(&d.get_im_cell().trim().replace('$', "").to_uppercase()) else {
                d.set_im_error("Type the cell to start from, such as A1.".into());
                return;
            };
            at = (c.row, c.col);
            if self.wb.sheet().protected() {
                d.set_im_error("This sheet is protected. Choose a new sheet, or unprotect this one first.".into());
                return;
            }
            let wide = s.formats.iter().filter(|f| **f != ColFmt::Skip).count().max(1) as u32;
            let g = Range::new(at.0, at.1, at.0.saturating_add(rows.len().max(1) as u32 - 1), at.1.saturating_add(wide - 1));
            let full = self.wb.sheet().cells.range((g.r1, 0)..=(g.r2, u32::MAX)).any(|(k, c)| k.1 >= g.c1 && k.1 <= g.c2 && !c.is_blank());
            let told = g.to_a1();
            if full && s.warned.as_deref() != Some(&told) {
                d.set_im_error(format!("There's already data in {}. Choose Replace to write over it.", told).into());
                d.set_im_ok("Replace".into());
                if let Some(s) = &mut self.importing {
                    s.warned = Some(told);
                }
                return;
            }
        } else {
            if let Err(e) = new_sheet_name(&self.wb, &name) {
                d.set_im_error(e.into());
                return;
            }
            if self.wb.protection.is_some() {
                d.set_im_error("The workbook's structure is protected, so it can't have a new sheet.".into());
                return;
            }
        }
        let Some(s) = self.importing.take() else { return };
        self.set_dialog("");
        self.checkpoint();
        if !here {
            let i = self.wb.active + 1;
            self.wb.sheets.insert(i, Sheet::new(&name));
            self.wb.active = i;
        }
        let si = self.wb.active;
        let rows = &s.parts[s.sel].rows;
        let Some(g) = import::put(&mut self.wb, si, at, rows, &s.formats, head) else {
            self.status = "There was nothing to import".into();
            self.after_change();
            return;
        };
        let mut note = String::new();
        if d.get_im_table() {
            if let Err(e) = tabula::tables::create(&mut self.wb, si, g, head, None) {
                note = format!(" It couldn't be made a table: {}", e);
            }
        } else if head {
            tabula::ops::modify_style(&mut self.wb, si, Range::new(g.r1, g.c1, g.r1, g.c2), |s| s.bold = true);
        }
        for c in g.c1..=g.c2.min(g.c1 + 200) {
            self.autofit_col(c);
            // room for a table heading's filter button
            if self.wb.sheets[si].filter_button(g.r1, c).is_some() {
                let st = self.wb.style(self.wb.sheets[si].style_id(g.r1, c)).clone();
                let need = super::render::measure(&self.wb.display(si, g.r1, c).text, &st.font_name, st.font_size as f32 / 10.0 * 96.0 / 72.0, true, st.italic) + 30.0;
                let now = self.wb.sheets[si].col_width(c);
                if need > now {
                    self.wb.sheets[si].col_widths.insert(c, need.ceil());
                }
            }
        }
        self.set_selection((g.r1, g.c1), (g.r1, g.c1), (g.r1, g.c1));
        self.ensure_visible(g.r1, g.c1);
        self.after_change();
        self.ensure_tab_visible();
        self.status = format!("Imported {} from {}.{}", counted(g.rows() as usize, "row", "rows"), s.path.file_name().map(|n| n.to_string_lossy().to_string()).unwrap_or_default(), note);
    }

    // -----------------------------------------------------------------------
    // Unused data
    // -----------------------------------------------------------------------

    pub fn finish_review(&mut self, rev: u64, r: bloat::Report) {
        if rev != self.rev as u64 {
            // the workbook was changed meanwhile
            self.datatools_command("bloat");
            return;
        }
        let ui = self.ui();
        let d = ui.global::<Dtl>();
        d.set_bl_note(
            if r.findings.is_empty() {
                "Every sheet in this workbook is used by another, or takes data from elsewhere.".to_string()
            } else {
                format!(
                    "{} the rest of the workbook doesn't use, with no data taken from elsewhere. Sheets that are partly used aren't listed. One that people only read can be here, so look before you tick.",
                    counted(r.findings.len(), "sheet", "sheets")
                )
            }
            .into(),
        );
        d.set_bl_warn(if r.indirect > 0 { format!("{} INDIRECT or OFFSET, which can reach cells that can't be told from the formula. What they reach now counts as used.", if r.indirect == 1 { "1 formula uses".into() } else { format!("{} formulas use", thousands(r.indirect)) }) } else { String::new() }.into());
        self.unused = r.findings.into_iter().map(|f| { let on = f.empty; (f, on) }).collect();
        self.show_unused();
        self.set_dialog("bloat");
    }

    fn show_unused(&mut self) {
        let ui = self.ui();
        let d = ui.global::<Dtl>();
        let rows: Vec<BloatVM> = self
            .unused
            .iter()
            .map(|(f, on)| BloatVM {
                title: f.sheet.as_str().into(),
                detail: f.detail.as_str().into(),
                on: *on,
                empty: f.empty,
            })
            .collect();
        super::render::sync(&self.models.unused, rows);
        d.set_bl_rows(ModelRc::from(self.models.unused.clone()));
        d.set_bl_count(self.unused.iter().filter(|f| f.1).count() as i32);
    }

    fn delete_unused(&mut self) {
        let which: Vec<String> = self.unused.iter().filter(|f| f.1).map(|f| f.0.sheet.clone()).collect();
        if which.is_empty() {
            return;
        }
        if self.wb.protection.is_some() {
            self.message("Tabula", "The workbook's structure is protected, so its sheets can't be deleted. Unprotect it first (Review > Protect Workbook).");
            return;
        }
        self.checkpoint();
        let left = bloat::delete(&mut self.wb, &which);
        self.unused.clear();
        self.fix_active_visible();
        self.select_tabs([]);
        self.after_change();
        let n = which.len() - left.len();
        let mut t = format!("Deleted {}. Undo (Ctrl+Z) brings {} back.", counted(n, "sheet", "sheets"), if n == 1 { "it" } else { "them all" });
        if !left.is_empty() {
            t.push_str(&format!("\n\nNot deleted:\n{}", left.join("\n")));
        }
        self.message("Find Unused Data", &t);
    }

    // -----------------------------------------------------------------------
    // Misspellings
    // -----------------------------------------------------------------------

    fn find_misspelt(&mut self) {
        let ui = self.ui();
        let d = ui.global::<Dtl>();
        self.fixing.fixes.clear();
        self.fixing.range = None;
        let si = self.fixing.sheet.min(self.wb.sheets.len() - 1);
        let range = |t: &str| tabula::weblinks::place(&self.wb, si, t.trim().trim_start_matches('=')).map(|(s, g)| (s, g.intersect(&Range::new(0, 0, self.wb.sheets[s].used_extent().0.max(1) - 1, self.wb.sheets[s].used_extent().1.max(1) - 1)).unwrap_or(g)));
        let Some((s, g)) = range(&d.get_fs_range()) else {
            d.set_fs_note("Type the cells to look in, such as B2:B500 or Sales!C:C.".into());
            self.show_misspelt();
            return;
        };
        self.fixing.sheet = s;
        self.fixing.range = Some(g);
        let sh = &self.wb.sheets[s];
        let mut at: std::collections::HashMap<&str, usize> = Default::default();
        let mut entries: Vec<(String, usize)> = vec![];
        let (mut cells, mut formulas) = (0, 0);
        for (k, c) in sh.cells.range((g.r1, 0)..=(g.r2, u32::MAX)) {
            if k.1 < g.c1 || k.1 > g.c2 {
                continue;
            }
            let Value::Text(t) = &c.value else { continue };
            if c.formula.is_some() {
                formulas += 1;
                continue;
            }
            cells += 1;
            match at.get(t.as_str()) {
                Some(i) => entries[*i].1 += 1,
                None => {
                    at.insert(t, entries.len());
                    entries.push((t.clone(), 1));
                }
            }
        }
        let known: Option<Vec<String>> = if d.get_fs_list() {
            match range(&d.get_fs_known()) {
                Some((ks, kg)) => {
                    let k = &self.wb.sheets[ks];
                    Some(k.cells.range((kg.r1, 0)..=(kg.r2, u32::MAX)).filter(|(p, _)| p.1 >= kg.c1 && p.1 <= kg.c2).filter_map(|(_, c)| if let Value::Text(t) = &c.value { Some(t.clone()) } else { None }).collect())
                }
                None => {
                    d.set_fs_note("Type the cells that have the right spellings, such as Lists!A2:A50.".into());
                    self.show_misspelt();
                    return;
                }
            }
        } else {
            None
        };
        let least = d.get_fs_least().clamp(1, 100) as f64 / 100.0;
        let found = fuzzy::misspelt(&entries, known.as_deref(), least);
        let mut note = format!("{} with text, {} looked at", counted(cells, "cell", "cells"), counted(entries.len(), "different entry", "different entries"));
        if entries.len() > fuzzy::MOST {
            note.push_str(&format!(" (only the {} used most)", thousands(fuzzy::MOST)));
        }
        if formulas > 0 {
            note.push_str(&format!(". {} left alone, as their text comes from formulas", counted(formulas, "cell was", "cells were")));
        }
        if found.iter().any(|f| !f.sure) {
            note.push_str(". Those not ticked are used as often as what they're like, so either could be right");
        }
        d.set_fs_note(format!("{}.", note).into());
        self.fixing.fixes = found.into_iter().map(|f| { let on = f.sure; (f, on) }).collect();
        self.show_misspelt();
    }

    fn show_misspelt(&mut self) {
        let ui = self.ui();
        let d = ui.global::<Dtl>();
        let rows: Vec<FixVM> = self
            .fixing
            .fixes
            .iter()
            .map(|(f, on)| FixVM { from: f.from.as_str().into(), to: f.to.as_str().into(), count: thousands(f.count).into(), score: format!("{:.0}%", f.score * 100.0).into(), on: *on })
            .collect();
        super::render::sync(&self.models.fixes, rows);
        d.set_fs_rows(ModelRc::from(self.models.fixes.clone()));
        d.set_fs_count(self.fixing.fixes.iter().filter(|f| f.1).count() as i32);
    }

    /// What's typed under Change To. (The list isn't made again, which would take the cursor away.)
    pub fn fix_edited(&mut self, i: usize, t: &str) {
        if let Some(f) = self.fixing.fixes.get_mut(i) {
            f.0.to = t.to_string();
        }
    }

    fn rename_misspelt(&mut self) {
        let to: std::collections::HashMap<String, String> = self.fixing.fixes.iter().filter(|f| f.1 && !f.0.to.trim().is_empty() && f.0.from != f.0.to).map(|f| (f.0.from.clone(), f.0.to.clone())).collect();
        let (s, Some(g)) = (self.fixing.sheet, self.fixing.range) else { return };
        if s >= self.wb.sheets.len() || to.is_empty() {
            return;
        }
        if self.wb.sheets[s].protected() {
            self.message("Tabula", "This sheet is protected, so its entries can't be renamed. Unprotect it first (Review > Unprotect Sheet).");
            return;
        }
        let keys: Vec<(u32, u32, String)> = self.wb.sheets[s]
            .cells
            .range((g.r1, 0)..=(g.r2, u32::MAX))
            .filter(|(k, c)| k.1 >= g.c1 && k.1 <= g.c2 && c.formula.is_none())
            .filter_map(|(k, c)| if let Value::Text(t) = &c.value { to.get(t).map(|n| (k.0, k.1, n.clone())) } else { None })
            .collect();
        self.checkpoint();
        for (r, c, t) in &keys {
            self.wb.sheets[s].cell_mut(*r, *c).value = Value::Text(t.clone());
        }
        self.after_change();
        self.find_misspelt();
        let ui = self.ui();
        ui.global::<Dtl>().set_fs_note(format!("Renamed {}. Undo (Ctrl+Z) brings them back.", counted(keys.len(), "cell", "cells")).into());
        self.status = format!("Renamed {}", counted(keys.len(), "cell", "cells"));
        // (the row with the cursor in it may have gone, and Esc with it)
        self.focus_grid();
    }
}
