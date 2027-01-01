//! The Edit Links dialog: sources of links to other workbooks, where they're used, and
//! Update Values / Change Source / Break Link.

use super::App;
use crate::{Dlg, LinkRowVM, State};
use slint::{ComponentHandle, ModelRc, SharedString, VecModel};
use tabula::address::col_to_letters;
use tabula::links;

impl App {
    pub fn open_links_dialog(&mut self) {
        self.links_sel = 0;
        self.sync_links();
        self.set_dialog("links");
    }

    fn sync_links(&mut self) {
        let list = links::list(&self.wb);
        let __ui = self.ui();
        let d = __ui.global::<Dlg>();
        let rows: Vec<LinkRowVM> = list
            .iter()
            .map(|l| LinkRowVM { source: l.file.clone().into(), folder: if l.dir.is_empty() { "(same folder as this workbook)".into() } else { l.dir.clone().into() }, status: links::status(&self.wb, l).into(), count: l.cells.len() as i32 })
            .collect();
        d.set_lk_rows(ModelRc::new(VecModel::from(rows)));
        if self.links_sel >= list.len() {
            self.links_sel = 0;
        }
        d.set_lk_sel(if list.is_empty() { -1 } else { self.links_sel as i32 });
        let cells: Vec<SharedString> = list
            .get(self.links_sel)
            .map(|l| {
                l.cells
                    .iter()
                    .map(|(si, r, c)| {
                        let f = self.wb.sheets[*si].get(*r, *c).and_then(|x| x.formula.clone()).unwrap_or_default();
                        format!("{}!{}{}    ={}", self.wb.sheets[*si].name, col_to_letters(*c), r + 1, f).into()
                    })
                    .collect()
            })
            .unwrap_or_default();
        d.set_lk_cells(ModelRc::new(VecModel::from(cells)));
        self.links_list = list;
    }

    pub fn links_command(&mut self, cmd: &str) -> bool {
        match cmd {
            "edit-links" => self.open_links_dialog(),
            c if c.starts_with("lk-select:") => {
                self.links_sel = c[10..].parse().unwrap_or(0);
                self.sync_links();
            }
            c if c.starts_with("lk-goto:") => {
                let j: usize = c[8..].parse().unwrap_or(0);
                if let Some(&(si, r, cc)) = self.links_list.get(self.links_sel).and_then(|l| l.cells.get(j)) {
                    self.wb.active = si;
                    self.select_cell(r, cc);
                    self.ensure_visible(r, cc);
                }
            }
            "lk-update" | "lk-update-all" => {
                let list: Vec<_> = if cmd == "lk-update" { self.links_list.get(self.links_sel).cloned().into_iter().collect() } else { self.links_list.clone() };
                if list.is_empty() {
                    return true;
                }
                self.checkpoint();
                let mut done = 0;
                let mut errors = vec![];
                for l in &list {
                    match links::update_values(&mut self.wb, l) {
                        Ok(n) => done += n,
                        Err(e) => errors.push(e),
                    }
                }
                self.run_calc(super::calc::CalcKind::Auto);
                self.wb.dirty = true;
                self.sync_links();
                if errors.is_empty() {
                    self.status = format!("Updated {} linked cell{}", done, if done == 1 { "" } else { "s" });
                } else {
                    let __ui = self.ui();
                    __ui.global::<Dlg>().set_lk_message(errors.join("\n").into());
                }
            }
            "lk-change" => {
                let Some(l) = self.links_list.get(self.links_sel).cloned() else { return true };
                let __ui = self.ui();
                let d = __ui.global::<Dlg>();
                let cur = links::resolve_path(&self.wb, &l).to_string_lossy().to_string();
                d.set_lk_new_path(cur.into());
                d.set_lk_changing(true);
            }
            "lk-change-ok" => {
                let Some(l) = self.links_list.get(self.links_sel).cloned() else { return true };
                let __ui = self.ui();
                let d = __ui.global::<Dlg>();
                let p = std::path::PathBuf::from(d.get_lk_new_path().trim().to_string());
                d.set_lk_changing(false);
                if p.as_os_str().is_empty() {
                    return true;
                }
                self.checkpoint();
                links::change_source(&mut self.wb, &l, &p);
                // read the new source straight away when it's there
                let now = links::list(&self.wb);
                if let Some(nl) = now.iter().find(|x| links::resolve_path(&self.wb, x) == p || x.file == p.file_name().map(|f| f.to_string_lossy().to_string()).unwrap_or_default()) {
                    if let Err(e) = links::update_values(&mut self.wb, nl) {
                        d.set_lk_message(e.into());
                    }
                }
                self.run_calc(super::calc::CalcKind::Auto);
                self.wb.dirty = true;
                self.sync_links();
            }
            "lk-break" | "lk-break-all" => {
                let list: Vec<_> = if cmd == "lk-break" { self.links_list.get(self.links_sel).cloned().into_iter().collect() } else { self.links_list.clone() };
                if list.is_empty() {
                    return true;
                }
                self.checkpoint();
                let n: usize = list.iter().map(|l| links::break_link(&mut self.wb, l)).sum();
                self.run_calc(super::calc::CalcKind::Auto);
                self.wb.dirty = true;
                self.status = format!("Broke links in {} cell{}: they now hold their values", n, if n == 1 { "" } else { "s" });
                self.sync_links();
            }
            "lk-close" => {
                let __ui = self.ui();
                __ui.global::<State>().set_dialog("".into());
                self.focus_grid();
            }
            _ => return false,
        }
        true
    }
}
