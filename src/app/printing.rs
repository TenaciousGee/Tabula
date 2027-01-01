//! Printing: the Print dialog (settings, preview, printers), Page Layout commands and print areas.

use super::App;
use super::commands::{chk, mi, sep};
use crate::{Dlg, MenuEntryVM, PagePrimVM, State};
use slint::{ComponentHandle, ModelRc, SharedString, VecModel};
use std::process::Command;
use tabula::print::{self, Prim, What};
use tabula::workbook::{FitMode, Paper};

const MARGINS: [(&str, [f32; 4]); 3] = [("Normal", [0.75, 0.75, 0.7, 0.7]), ("Wide", [1.0, 1.0, 1.0, 1.0]), ("Narrow", [0.75, 0.75, 0.25, 0.25])];
const FITS: [&str; 4] = ["No Scaling", "Fit Sheet on One Page", "Fit All Columns on One Page", "Fit All Rows on One Page"];

fn fit_index(f: FitMode) -> i32 {
    match f {
        FitMode::None => 0,
        FitMode::OnePage => 1,
        FitMode::AllColumns => 2,
        FitMode::AllRows => 3,
    }
}

fn fit_from(i: i32) -> FitMode {
    match i {
        1 => FitMode::OnePage,
        2 => FitMode::AllColumns,
        3 => FitMode::AllRows,
        _ => FitMode::None,
    }
}

fn strs(v: Vec<String>) -> ModelRc<SharedString> {
    ModelRc::new(VecModel::from(v.into_iter().map(SharedString::from).collect::<Vec<_>>()))
}

/// Printers known to CUPS, default first.
pub fn printers() -> Vec<String> {
    let mut out = vec![];
    if let Ok(o) = Command::new("lpstat").arg("-e").output() {
        out = String::from_utf8_lossy(&o.stdout).lines().map(|l| l.trim().to_string()).filter(|l| !l.is_empty()).collect();
    }
    if out.is_empty() {
        if let Ok(o) = Command::new("lpstat").arg("-a").output() {
            out = String::from_utf8_lossy(&o.stdout).lines().filter_map(|l| l.split_whitespace().next().map(|s| s.to_string())).collect();
        }
    }
    if let Ok(o) = Command::new("lpstat").arg("-d").output() {
        let s = String::from_utf8_lossy(&o.stdout);
        if let Some(d) = s.split(':').nth(1).map(|x| x.trim().to_string()) {
            if let Some(i) = out.iter().position(|p| *p == d) {
                let p = out.remove(i);
                out.insert(0, p);
            }
        }
    }
    out
}

impl App {
    fn print_what(&self) -> What {
        let __ui = self.ui();
        match __ui.global::<Dlg>().get_pr_what() {
            1 => What::Workbook,
            2 => What::Selection(self.wb.active, self.sel_areas()),
            _ => What::Sheet(self.wb.active),
        }
    }

    pub fn open_print_dialog(&mut self) {
        if self.edit.is_some() {
            self.commit_edit(0, 0, false);
        }
        self.ui().global::<State>().set_backstage(false);
        let __ui = self.ui();
        let d = __ui.global::<Dlg>();
        let mut list = vec!["Save as PDF".to_string()];
        self.print_printers = printers();
        list.extend(self.print_printers.clone());
        let has_printer = !self.print_printers.is_empty();
        d.set_pr_printers(strs(list));
        d.set_pr_printer(if has_printer { 1 } else { 0 });
        d.set_pr_copies("1".into());
        d.set_pr_what(0);
        d.set_pr_ignore_area(false);
        let pdf = match &self.wb.path {
            Some(p) => p.with_extension("pdf"),
            None => dirs_documents().join("Book1.pdf"),
        };
        d.set_pr_pdf_path(pdf.to_string_lossy().to_string().into());
        d.set_pr_papers(strs(Paper::ALL.iter().map(|p| p.name().to_string()).collect()));
        d.set_pr_fits(strs(FITS.iter().map(|s| s.to_string()).collect()));
        d.set_pr_margin_list(strs(MARGINS.iter().map(|m| m.0.to_string()).chain(std::iter::once("Custom".to_string())).collect()));
        self.push_page_setup();
        self.print_page = 0;
        self.update_preview();
        self.set_dialog("print");
    }

    /// Show the active sheet's page setup in the dialog.
    fn push_page_setup(&self) {
        let __ui = self.ui();
        let d = __ui.global::<Dlg>();
        let ps = self.wb.sheet().page.clone();
        d.set_pr_paper(Paper::ALL.iter().position(|p| *p == ps.paper).unwrap_or(0) as i32);
        d.set_pr_landscape(ps.landscape);
        d.set_pr_fit(fit_index(ps.fit));
        d.set_pr_scale(ps.scale.to_string().into());
        d.set_pr_margins(MARGINS.iter().position(|m| m.1 == ps.margins).unwrap_or(3) as i32);
        d.set_pr_gridlines(ps.gridlines);
        d.set_pr_headings(ps.headings);
        d.set_pr_pagenums(ps.page_numbers);
        d.set_pr_center(ps.center_h);
    }

    /// Settings changed in the dialog: they become the sheet's page setup (as in Excel).
    fn pull_page_setup(&mut self) {
        let __ui = self.ui();
        let d = __ui.global::<Dlg>();
        let mut ps = self.wb.sheet().page.clone();
        ps.paper = Paper::ALL[d.get_pr_paper().clamp(0, Paper::ALL.len() as i32 - 1) as usize];
        ps.landscape = d.get_pr_landscape();
        ps.fit = fit_from(d.get_pr_fit());
        ps.scale = d.get_pr_scale().trim().trim_end_matches('%').parse::<u32>().unwrap_or(100).clamp(10, 400);
        if let Some(m) = MARGINS.get(d.get_pr_margins().max(0) as usize) {
            ps.margins = m.1;
        }
        ps.gridlines = d.get_pr_gridlines();
        ps.headings = d.get_pr_headings();
        ps.page_numbers = d.get_pr_pagenums();
        ps.center_h = d.get_pr_center();
        if ps != self.wb.sheet().page {
            self.wb.sheet_mut().page = ps;
            self.wb.dirty = true;
        }
    }

    /// Lay out the pages and draw the current one in the preview.
    pub fn update_preview(&mut self) {
        let what = self.print_what();
        let ignore = self.ui().global::<Dlg>().get_pr_ignore_area();
        let pages = print::layout(&self.wb, &what, ignore);
        let __ui = self.ui();
        let d = __ui.global::<Dlg>();
        d.set_pr_pages(pages.len() as i32);
        if pages.is_empty() {
            d.set_pr_prims(ModelRc::new(VecModel::from(Vec::<PagePrimVM>::new())));
            d.set_pr_status("There's nothing to print on this sheet.".into());
            self.print_pages = pages;
            return;
        }
        self.print_page = self.print_page.min(pages.len() - 1);
        d.set_pr_page(self.print_page as i32);
        let p = &pages[self.print_page];
        // fit the page into the preview area
        let (bw, bh) = (430.0f32, 560.0f32);
        let k = (bw / p.w).min(bh / p.h);
        d.set_pr_pw(p.w * k);
        d.set_pr_ph(p.h * k);
        d.set_pr_status(format!("Page {} of {}  ·  {}", self.print_page + 1, pages.len(), p.sheet).into());
        let none = slint::Color::from_argb_u8(0, 0, 0, 0);
        let mut v: Vec<PagePrimVM> = vec![];
        // lines are grouped into one path per colour and width
        let mut lines: std::collections::BTreeMap<(u32, u32), String> = Default::default();
        for prim in &p.prims {
            match prim {
                Prim::Fill { x, y, w, h, color } => v.push(PagePrimVM { kind: 0, x: x * k, y: y * k, w: w * k, h: h * k, fill: super::rgb(*color), stroke: none, sw: 0.0, text: "".into(), size: 0.0, bold: false, italic: false, family: "".into(), d: "".into(), rot: 0.0, cw: 0.0 }),
                Prim::Line { x1, y1, x2, y2, width, color } => {
                    let e = lines.entry((*color, (width * 100.0) as u32)).or_default();
                    e.push_str(&format!("M {:.1} {:.1} L {:.1} {:.1} ", x1, y1, x2, y2));
                }
                Prim::Path { d: pd, fill, stroke, width } => v.push(PagePrimVM { kind: 1, x: 0.0, y: 0.0, w: p.w, h: p.h, fill: fill.map(super::rgb).unwrap_or(none), stroke: stroke.map(super::rgb).unwrap_or(none), sw: (width * k).max(0.5), text: "".into(), size: 0.0, bold: false, italic: false, family: "".into(), d: pd.clone().into(), rot: 0.0, cw: 0.0 }),
                Prim::Text { x, y, text, font, size, color, clip, rotate, .. } => {
                    let f = tabula::fonts::get(*font);
                    let fam = match font.family {
                        1 => "Caladea",
                        2 => "Liberation Sans",
                        3 => "Liberation Serif",
                        4 => "Liberation Mono",
                        5 => "DejaVu Sans",
                        6 => "Inter",
                        7 => "IBM Plex Sans",
                        _ => "Carlito",
                    };
                    let top = y - f.ascent(*size);
                    let cw = clip.map(|(cx, _, cw, _)| (cx + cw - x).max(0.0)).unwrap_or(f.width(text, *size) + 2.0);
                    v.push(PagePrimVM {
                        kind: 2,
                        x: x * k,
                        y: top * k,
                        w: (f.width(text, *size) + 1.0) * k,
                        h: (f.ascent(*size) + f.descent(*size)) * k,
                        fill: super::rgb(*color),
                        stroke: none,
                        sw: 0.0,
                        text: text.clone().into(),
                        size: size * k,
                        bold: font.style & 1 != 0,
                        italic: font.style & 2 != 0,
                        family: fam.into(),
                        d: "".into(),
                        rot: -*rotate,
                        cw: cw * k,
                    });
                }
            }
        }
        for ((color, w), path) in lines {
            v.push(PagePrimVM { kind: 1, x: 0.0, y: 0.0, w: p.w, h: p.h, fill: none, stroke: super::rgb(color), sw: (w as f32 / 100.0 * k).max(0.5), text: "".into(), size: 0.0, bold: false, italic: false, family: "".into(), d: path.into(), rot: 0.0, cw: 0.0 });
        }
        // fills first, then lines and paths, then text
        v.sort_by_key(|p| p.kind);
        d.set_pr_prims(ModelRc::new(VecModel::from(v)));
        self.print_pages = pages;
    }

    fn do_print(&mut self) -> bool {
        self.pull_page_setup();
        self.update_preview();
        if self.print_pages.is_empty() {
            self.message("Tabula", "We didn't find anything to print.");
            return false;
        }
        let __ui = self.ui();
        let d = __ui.global::<Dlg>();
        let title = self.wb.path.as_ref().and_then(|p| p.file_stem()).map(|s| s.to_string_lossy().to_string()).unwrap_or("Book1".into());
        let pdf = tabula::pdf::write(&self.print_pages, &title);
        let which = d.get_pr_printer().max(0) as usize;
        if which == 0 {
            let path = std::path::PathBuf::from(d.get_pr_pdf_path().trim().to_string());
            if path.as_os_str().is_empty() {
                self.message("Tabula", "Enter a file name for the PDF.");
                return false;
            }
            let path = if path.extension().is_none() { path.with_extension("pdf") } else { path };
            if let Some(dir) = path.parent() {
                let _ = std::fs::create_dir_all(dir);
            }
            return match std::fs::write(&path, pdf) {
                Ok(()) => {
                    self.status = format!("Saved {} page{} to {}", self.print_pages.len(), if self.print_pages.len() == 1 { "" } else { "s" }, path.display());
                    true
                }
                Err(e) => {
                    self.message("Tabula", &format!("Couldn't save the PDF: {}", e));
                    false
                }
            };
        }
        let Some(printer) = self.print_printers.get(which - 1).cloned() else { return false };
        let tmp = std::env::temp_dir().join(format!("tabula-print-{}.pdf", std::process::id()));
        if let Err(e) = std::fs::write(&tmp, pdf) {
            self.message("Tabula", &format!("Couldn't prepare the print job: {}", e));
            return false;
        }
        let copies = d.get_pr_copies().trim().parse::<u32>().unwrap_or(1).clamp(1, 999);
        let media = match self.wb.sheet().page.paper {
            Paper::A4 => "A4",
            Paper::Letter => "Letter",
            Paper::Legal => "Legal",
            Paper::A3 => "A3",
            Paper::A5 => "A5",
        };
        let out = Command::new("lp").arg("-d").arg(&printer).arg("-n").arg(copies.to_string()).arg("-o").arg(format!("media={}", media)).arg("-t").arg(&title).arg(&tmp).output();
        match out {
            Ok(o) if o.status.success() => {
                self.status = format!("Sent {} page{} to {}", self.print_pages.len(), if self.print_pages.len() == 1 { "" } else { "s" }, printer);
                true
            }
            Ok(o) => {
                self.message("Tabula", &format!("The printer reported a problem: {}", String::from_utf8_lossy(&o.stderr).trim()));
                false
            }
            Err(_) => {
                self.message("Tabula", "Printing needs CUPS (the lp command), which isn't installed. Choose Save as PDF instead.");
                false
            }
        }
    }

    pub fn print_command(&mut self, cmd: &str) -> bool {
        match cmd {
            "print" | "print-dialog" | "print-preview" => self.open_print_dialog(),
            "pr-update" => {
                self.pull_page_setup();
                self.update_preview();
            }
            "pr-prev" => {
                self.print_page = self.print_page.saturating_sub(1);
                self.update_preview();
            }
            "pr-next" => {
                self.print_page += 1;
                self.update_preview();
            }
            "pr-print" => {
                if self.do_print() {
                    let __ui = self.ui();
                    __ui.global::<State>().set_dialog("".into());
                self.focus_grid();
                }
            }
            "print-area-set" => {
                let sel = self.sel();
                self.checkpoint();
                self.wb.sheet_mut().print_area = Some(sel);
                self.wb.dirty = true;
                self.status = format!("Print area set to {}", sel.to_a1());
            }
            "print-area-clear" => {
                if self.wb.sheet().print_area.is_some() {
                    self.checkpoint();
                    self.wb.sheet_mut().print_area = None;
                    self.wb.dirty = true;
                }
                self.status = "Print area cleared".into();
            }
            c if c.starts_with("pl-") => {
                let mut ps = self.wb.sheet().page.clone();
                match c {
                    "pl-gridlines" => ps.gridlines = !ps.gridlines,
                    "pl-headings" => ps.headings = !ps.headings,
                    "pl-center" => ps.center_h = !ps.center_h,
                    "pl-pagenums" => ps.page_numbers = !ps.page_numbers,
                    "pl-orient:p" => ps.landscape = false,
                    "pl-orient:l" => ps.landscape = true,
                    c if c.starts_with("pl-margins:") => {
                        if let Some(m) = MARGINS.iter().find(|m| m.0.eq_ignore_ascii_case(&c[11..])) {
                            ps.margins = m.1;
                        }
                    }
                    c if c.starts_with("pl-size:") => {
                        if let Some(p) = c[8..].parse::<usize>().ok().and_then(|i| Paper::ALL.get(i)) {
                            ps.paper = *p;
                        }
                    }
                    c if c.starts_with("pl-fit:") => ps.fit = fit_from(c[7..].parse().unwrap_or(0)),
                    _ => return false,
                }
                if ps != self.wb.sheet().page {
                    self.checkpoint();
                    self.wb.sheet_mut().page = ps;
                    self.wb.dirty = true;
                }
            }
            _ => return false,
        }
        true
    }

    pub fn print_menu(&self, kind: &str) -> Option<Vec<MenuEntryVM>> {
        let ps = &self.wb.sheet().page;
        Some(match kind {
            "pl-margins" => MARGINS.iter().map(|m| chk(&format!("{}  (top {}\", left {}\")", m.0, m.1[0], m.1[2]), &format!("pl-margins:{}", m.0.to_lowercase()), ps.margins == m.1)).collect(),
            "pl-orient" => vec![chk("Portrait", "pl-orient:p", !ps.landscape), chk("Landscape", "pl-orient:l", ps.landscape)],
            "pl-size" => Paper::ALL.iter().enumerate().map(|(i, p)| chk(p.name(), &format!("pl-size:{}", i), ps.paper == *p)).collect(),
            "pl-fit" => FITS.iter().enumerate().map(|(i, f)| chk(f, &format!("pl-fit:{}", i), fit_index(ps.fit) == i as i32)).collect(),
            "pl-area" => vec![mi("Set Print Area", "print-area-set"), mi("Clear Print Area", "print-area-clear"), sep(), mi("Print Preview…", "print-preview")],
            _ => return None,
        })
    }
}

fn dirs_documents() -> std::path::PathBuf {
    let home = std::env::var("HOME").map(std::path::PathBuf::from).unwrap_or_else(|_| std::path::PathBuf::from("."));
    let docs = home.join("Documents");
    if docs.is_dir() { docs } else { home }
}
