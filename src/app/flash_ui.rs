//! Flash Fill: Data > Flash Fill (Ctrl+E), and what's offered in grey while typing.

use super::App;
use crate::State;
use slint::ComponentHandle;
use tabula::address::Range;
use tabula::flash;

fn cells(n: usize) -> String {
    if n == 1 { "1 cell".into() } else { format!("{} cells", n) }
}

impl App {
    /// Data > Flash Fill: fills the blank cells of the column from those filled in.
    pub fn flash_fill(&mut self) {
        let si = self.wb.active;
        let (sel, (r, c)) = (self.sel(), self.cursor());
        if self.sel_areas().len() > 1 || sel.cols() > 1 {
            self.message("Flash Fill", "Flash Fill works on one column at a time. Select a cell in the column to fill, then try again.");
            return;
        }
        // several cells selected: only those are filled
        let within = (sel.rows() > 1).then_some((sel.r1, sel.r2));
        match flash::suggest(&self.wb, si, r, c, None, within) {
            Some(f) => self.flash_put(f),
            None => self.message("Flash Fill", "No pattern was found for the blank cells in this column.\n\nType what you want in the first row, beside the data it comes from, and make sure there are blank cells below it. A second example helps when one could mean several things."),
        }
    }

    fn flash_put(&mut self, f: flash::Found) {
        let si = self.wb.active;
        self.checkpoint();
        let n = flash::put(&mut self.wb, si, &f);
        if let (Some(a), Some(b)) = (f.cells.first(), f.cells.last()) {
            // (a table takes in what's put beside it)
            tabula::tables::after_entry(&mut self.wb, si, Range::cell(a.0, f.col));
            self.widen_for_numbers(a.0, b.0, f.col, f.col);
        }
        self.after_change();
        self.status = format!("Flash Fill changed {}", cells(n));
    }

    /// The entry being typed has changed: does it follow a pattern the cells below could too?
    pub fn update_flash(&mut self) {
        let old = self.flash.take();
        let Some(e) = self.edit.clone().filter(|_| self.settings.flash_fill) else {
            self.flash_changed(old);
            return;
        };
        let text = self.edit_text();
        let at = (e.sheet, e.r, e.c);
        // (for text only: a pattern in numbers is too often chance)
        let sh = &self.wb.sheets[e.sheet];
        let fits = self.flash_no != Some(at)
            && e.sheet == self.wb.active
            && !text.trim().is_empty()
            && !text.starts_with(['=', '+', '-', '@', '\''])
            && !text.contains('\n')
            && tabula::value::parse_number_text(&text).is_none()
            && sh.is_blank_at(e.r, e.c)
            && !sh.protected()
            // the cell above has an example, or the one above that
            && e.r > 0 && (!sh.is_blank_at(e.r - 1, e.c) || (e.r > 1 && !sh.is_blank_at(e.r - 2, e.c)))
            // (working out a very long column on every key would hold up the typing)
            && sh.cells.len() < 100_000;
        if fits {
            self.flash = flash::suggest(&self.wb, e.sheet, e.r, e.c, Some(&text), None).filter(|f| f.sure && f.cells.len() > 1 && f.cells[1].0 > e.r);
        }
        self.flash_changed(old);
    }

    fn flash_changed(&mut self, old: Option<flash::Found>) {
        if old == self.flash {
            return;
        }
        let ui = self.ui();
        let st = ui.global::<State>();
        self.status = match &self.flash {
            Some(f) => format!("Flash Fill: press Enter for \"{}\" and to fill {} below, or Esc to turn it down", f.cells[0].1, cells(f.cells.len() - 1)),
            None => String::new(),
        };
        st.set_status(self.status.as_str().into());
        self.render_grid();
    }

    /// Enter takes the offer. Returns whether there was one.
    pub fn flash_accept(&mut self) -> bool {
        let Some(f) = self.flash.take() else { return false };
        let r = f.cells[0].0;
        self.edit = None;
        let ui = self.ui();
        let st = ui.global::<State>();
        st.set_editing(false);
        st.set_edit_in_bar(false);
        self.flash_put(f.clone());
        let said = std::mem::take(&mut self.status);
        self.wb.sheet_mut().cursor = (r, f.col);
        self.cycle_in_selection(1, 0);
        self.focus_grid();
        self.status = said;
        self.refresh();
        true
    }

    /// Esc turns it down, for this cell, and the typing goes on.
    pub fn flash_refuse(&mut self) -> bool {
        let Some(old) = self.flash.take() else { return false };
        self.flash_no = self.edit.as_ref().map(|e| (e.sheet, e.r, e.c));
        self.flash_changed(Some(old));
        true
    }

    /// The grey text for a cell.
    pub fn flash_at(&self, r: u32, c: u32) -> Option<&str> {
        let f = self.flash.as_ref().filter(|f| f.col == c)?;
        f.cells.binary_search_by_key(&r, |x| x.0).ok().map(|i| f.cells[i].1.as_str())
    }
}
