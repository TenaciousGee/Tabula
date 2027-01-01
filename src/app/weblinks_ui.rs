//! Links on cells in the window: the Insert Link dialog, following links, and links made as
//! addresses are typed.

use super::App;
use crate::{Dlg, State};
use slint::ComponentHandle;
use std::path::{Path, PathBuf};
use tabula::address::Range;
use tabula::formula::parser::quote_sheet;
use tabula::ops;
use tabula::weblinks::{self, WebLink};
use tabula::workbook::Underline;

/// Whether something typed is a web or email address by itself, which becomes a link.
fn typed_address(t: &str) -> bool {
    let l = t.trim().to_lowercase();
    if l.is_empty() || tabula::convert::is_stopped("links") || l.contains(char::is_whitespace) || l.starts_with(['=', '\'']) {
        return false;
    }
    let after = ["http://", "https://", "mailto:", "www."].iter().find_map(|p| l.strip_prefix(p));
    if let Some(rest) = after {
        return rest.len() > 2;
    }
    match l.split_once('@') {
        Some((a, b)) => !a.is_empty() && !b.contains('@') && b.split('.').count() > 1 && b.split('.').all(|p| !p.is_empty() && p.chars().all(|c| c.is_alphanumeric() || c == '-')) && a.chars().all(|c| c.is_alphanumeric() || "._%+-".contains(c)),
        None => false,
    }
}

impl App {
    /// The cell a link belongs to: the top left one of a merged block.
    fn link_cell(&self, r: u32, c: u32) -> (u32, u32) {
        self.wb.sheet().merge_at(r, c).map(|m| (m.r1, m.c1)).unwrap_or((r, c))
    }

    /// The link under a point of the grid.
    pub fn link_under(&self, x: f32, y: f32) -> Option<(u32, u32, WebLink)> {
        let (r, c) = self.link_cell(self.layout.row_at(y)?, self.layout.col_at(x)?);
        weblinks::follow(&self.wb, self.wb.active, r, c).map(|l| (r, c, l))
    }

    /// Shows where a link goes while the pointer is over it.
    pub fn link_hover(&self, x: f32, y: f32) {
        let ui = self.ui();
        let st = ui.global::<State>();
        let hit = if self.edit.is_none() { self.link_under(x, y) } else { None };
        let text = match &hit {
            Some((_, _, l)) if !l.tip.is_empty() => l.tip.clone(),
            Some((_, _, l)) if l.target.is_empty() => format!("{}\nClick once to follow. Click and hold to select this cell.", l.place),
            Some((_, _, l)) => format!("{}\nClick once to follow. Click and hold to select this cell.", l.address()),
            None => String::new(),
        };
        if st.get_link_tip().as_str() != text {
            if let Some((r, c, _)) = hit {
                let b = self.link_cell(r, c);
                st.set_link_tip_x(self.layout.col_pos(b.1).map(|p| p.0).unwrap_or(x).max(0.0));
                st.set_link_tip_y(y + 22.0);
            }
            st.set_link_tip(text.into());
        }
    }

    /// Goes where a link goes. Anything but a web page or an email is opened only once agreed to.
    pub fn follow_link(&mut self, l: &WebLink) {
        self.ui().global::<State>().set_link_tip("".into());
        if l.target.is_empty() {
            match weblinks::place(&self.wb, self.wb.active, &l.place) {
                Some((s, _)) if self.wb.sheets[s].hidden => self.message("Tabula", &format!("The link goes to the sheet \"{}\", which is hidden.", self.wb.sheets[s].name)),
                Some((s, g)) => {
                    self.wb.active = s;
                    self.set_selection((g.r1, g.c1), (g.r2, g.c2), (g.r1, g.c1));
                    self.ensure_visible(g.r1, g.c1);
                }
                None => self.message("Tabula", "Reference isn't valid."),
            }
            return;
        }
        let address = l.address();
        if weblinks::is_web(&l.target) {
            self.open_outside(&address);
            return;
        }
        let ui = self.ui();
        let d = ui.global::<Dlg>();
        d.set_msg_title("Open this link?".into());
        d.set_msg_text(format!("{}\n\nFiles can contain harmful content. Only open it if you trust where this workbook came from.", address).into());
        d.set_msg_buttons(2);
        self.confirm = Some(format!("open-link:{}", l.target));
        self.set_dialog("message");
    }

    /// Opens an address or file agreed to in the program the desktop uses for it.
    pub fn open_link_target(&mut self, target: &str) {
        if target.contains("://") && !target.to_lowercase().starts_with("file:") {
            self.open_outside(target);
            return;
        }
        let t = target.strip_prefix("file://").unwrap_or(target);
        let t = tabula::io::percent_decode(t).replace('\\', "/");
        let mut p = PathBuf::from(&t);
        if p.is_relative() {
            p = self.wb.path.as_ref().and_then(|w| w.parent()).unwrap_or(Path::new("/")).join(p);
        }
        if !p.exists() {
            self.message("Tabula", &format!("Can't find {}.", p.display()));
            return;
        }
        self.open_outside(&p.to_string_lossy());
    }

    fn open_outside(&mut self, what: &str) {
        match std::process::Command::new("xdg-open").arg(what).stdin(std::process::Stdio::null()).stdout(std::process::Stdio::null()).stderr(std::process::Stdio::null()).spawn() {
            Ok(mut c) => {
                // (waited for, so it doesn't linger when it ends)
                std::thread::spawn(move || {
                    let _ = c.wait();
                });
                self.status = format!("Opening {}", what);
            }
            Err(_) => self.message("Tabula", "Links are opened with xdg-open, which isn't installed. Install the xdg-utils package to use them."),
        }
    }

    /// An address typed into a cell becomes a link. It's a change of its own, so that Undo takes
    /// away only the link, as in Excel.
    pub fn link_typed(&mut self, si: usize, r: u32, c: u32, text: &str) {
        if !self.wb.sheets[si].may(tabula::protect::Allow::InsertLinks) || !typed_address(text) || self.wb.sheets[si].link_at(r, c).is_some() || self.wb.style(self.wb.sheets[si].style_id(r, c)).num_fmt == "@" {
            return;
        }
        self.checkpoint();
        self.set_link(si, WebLink::new(Range::cell(r, c), text.trim()));
    }

    fn set_link(&mut self, si: usize, l: WebLink) {
        let g = l.range;
        self.wb.sheets[si].clear_links(g);
        self.wb.sheets[si].links.push(l);
        // the colour links have in the workbook's theme
        let ink = if self.wb.theme.is_some() { self.wb.theme_colours()[10] } else { weblinks::BLUE };
        ops::modify_style(&mut self.wb, si, g, |s| {
            s.font_color = Some(ink);
            s.underline = Underline::Single;
        });
        self.wb.dirty = true;
    }

    /// The range links are set on or taken off: the selection, kept to where there are cells when
    /// it's whole rows or columns.
    fn link_range(&self) -> Range {
        let s = self.sel();
        if !s.is_full_rows() && !s.is_full_cols() {
            return s;
        }
        let (r, c) = self.cursor();
        Range::cell(r, c)
    }

    /// Commands for links; false if it isn't one of them.
    pub fn link_command(&mut self, cmd: &str) -> bool {
        let ui = self.ui();
        let d = ui.global::<Dlg>();
        let si = self.wb.active;
        let (r, c) = self.cursor();
        match cmd {
            "link" => {
                if !self.may(tabula::protect::Allow::InsertLinks) {
                    return true;
                }
                let l = self.wb.sheet().link_at(r, c).cloned();
                let text = self.wb.display(si, r, c).text;
                let g = self.link_range();
                let formula = self.wb.sheet().get(r, c).is_some_and(|x| x.formula.is_some());
                let one = g.rows() == 1 && g.cols() == 1 || self.wb.sheet().merge_at(r, c) == Some(g);
                d.set_lk_editing(l.is_some());
                d.set_lk_text_on(one && !formula);
                d.set_lk_text(if one { text.into() } else { "(several cells)".into() });
                let inside = l.as_ref().is_some_and(|l| l.target.is_empty());
                d.set_lk_kind(inside as i32);
                d.set_lk_address(l.as_ref().filter(|_| !inside).map(|l| l.address()).unwrap_or_default().into());
                d.set_lk_place(l.as_ref().filter(|_| inside).map(|l| l.place.clone()).unwrap_or_else(|| format!("{}!A1", quote_sheet(&self.wb.sheet().name))).into());
                d.set_lk_tip(l.map(|l| l.tip).unwrap_or_default().into());
                d.set_lk_error("".into());
                self.set_dialog("link");
            }
            "link-ok" => {
                let g = self.link_range();
                let inside = d.get_lk_kind() == 1;
                let typed = if inside { d.get_lk_place() } else { d.get_lk_address() }.trim().to_string();
                if typed.is_empty() {
                    d.set_lk_error(if inside { "Type the cell or name to go to." } else { "Type an address." }.into());
                    return true;
                }
                // (a place in this workbook, typed as an address)
                let inside = inside || typed.contains('!') && !typed.contains(['/', ':', '#']) && weblinks::place(&self.wb, si, &typed).is_some();
                let mut l = if inside {
                    let p = typed.trim_start_matches(['=', '#']).to_string();
                    if weblinks::place(&self.wb, si, &p).is_none() {
                        d.set_lk_error("There's no such place in this workbook. Type a cell such as Sheet2!A1, or a name.".into());
                        return true;
                    }
                    WebLink { range: g, place: p, ..Default::default() }
                } else {
                    WebLink::new(g, &typed)
                };
                l.tip = d.get_lk_tip().trim().chars().take(255).collect();
                self.checkpoint();
                let text = d.get_lk_text().to_string();
                let shown = self.wb.display(si, r, c).text;
                if d.get_lk_text_on() && (text != shown || shown.is_empty()) {
                    let t = if text.trim().is_empty() { typed } else { text };
                    self.wb.set_input(si, r, c, &t);
                }
                self.set_link(si, l);
                ui.global::<State>().set_dialog("".into());
                self.after_change();
                self.focus_grid();
            }
            "link-remove" => {
                ui.global::<State>().set_dialog("".into());
                let areas = self.sel_areas();
                let linked: Vec<Range> = areas.iter().flat_map(|a| self.wb.sheet().links.iter().filter_map(|l| l.range.intersect(a))).collect();
                if linked.is_empty() {
                    self.status = "There are no links in the selected cells".into();
                    return true;
                }
                self.checkpoint();
                for a in areas {
                    self.wb.sheet_mut().clear_links(a);
                }
                for g in linked {
                    ops::modify_style(&mut self.wb, si, g, |s| {
                        s.font_color = None;
                        s.underline = Underline::None;
                    });
                }
                self.focus_grid();
            }
            "link-open" => match weblinks::follow(&self.wb, si, r, c) {
                Some(l) => self.follow_link(&l),
                None => self.status = "This cell has no link".into(),
            },
            _ => return false,
        }
        true
    }
}

#[cfg(test)]
mod tests {
    #[test]
    fn addresses_typed() {
        for t in ["https://a.co", "www.example.com", "someone@example.co.uk", "mailto:a@b.c"] {
            assert!(super::typed_address(t), "{}", t);
        }
        for t in ["", "@home", "a@b", "see www.example.com", "=A1", "www.", "x@@y.z", "3@4.5!"] {
            assert!(!super::typed_address(t), "{}", t);
        }
    }
}
