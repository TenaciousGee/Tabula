//! Tables in the window: Insert > Table, the Table Design tab and the gallery of styles.

use super::{App, rgb};
use crate::{Dlg, State, SwatchVM};
use slint::{ComponentHandle, ModelRc, VecModel};
use tabula::address::{Range, parse_range};
use tabula::tables::{self, Looks};
use tabula::workbook::*;

impl App {
    /// The table the selected cell is in, by its place in the sheet's list.
    pub fn active_table(&self) -> Option<usize> {
        let (r, c) = self.cursor();
        self.wb.sheet().tables.iter().position(|t| t.range.contains(r, c))
    }

    /// The Table Design tab follows the selected cell.
    pub fn render_table_tab(&self) {
        let ui = self.ui();
        let st = ui.global::<State>();
        let k = self.active_table();
        st.set_table_active(k.is_some());
        let Some(t) = k.map(|k| &self.wb.sheet().tables[k]) else {
            if st.get_ribbon_tab() == 10 {
                st.set_ribbon_tab(1);
            }
            return;
        };
        st.set_table_name(t.name.clone().into());
        st.set_table_header(t.header);
        st.set_table_totals(t.totals);
        st.set_table_rows(t.row_stripes);
        st.set_table_cols(t.col_stripes);
        st.set_table_first(t.first_col);
        st.set_table_last(t.last_col);
        st.set_table_filter(t.filter.is_some());
    }

    fn start_table_dialog(&mut self, style: Option<String>) {
        if self.active_table().is_some() {
            self.message("Tabula", "This cell is already in a table. Use the Table Design tab to change it.");
            return;
        }
        let sel = self.sel();
        let sh = self.wb.sheet();
        let rg = if sel.rows() * sel.cols() > 1 && !sel.is_full_cols() && !sel.is_full_rows() { sel } else { tabula::ops::data_region(sh, sel) };
        let first_text = (rg.c1..=rg.c2).all(|c| matches!(sh.value_ref(rg.r1, c), Some(tabula::value::Value::Text(_))));
        let header = rg.rows() > 1 && (first_text || tabula::ops::guess_header(&self.wb, self.wb.active, rg));
        self.table_style = style;
        let ui = self.ui();
        let d = ui.global::<Dlg>();
        d.set_tbl_range(rg.to_a1().into());
        d.set_tbl_header(header);
        self.set_dialog("table-create");
    }

    fn open_table_styles(&mut self) {
        let names: Vec<String> = self.wb.table_styles.iter().map(|s| s.name.clone()).chain(tables::builtin_names()).collect();
        let now = self.active_table().and_then(|k| self.wb.sheet().tables[k].style.clone());
        // each swatch is a small table drawn with the style
        let mut wb = Workbook::empty();
        wb.theme = self.wb.theme.clone();
        wb.table_styles = self.wb.table_styles.clone();
        let mut sh = Sheet::new("x");
        let range = Range::new(0, 0, 4, 3);
        sh.tables.push(tables::Table {
            name: "x".into(),
            range,
            header: true,
            totals: false,
            columns: vec![Default::default(); 4],
            style: None,
            first_col: false,
            last_col: false,
            row_stripes: true,
            col_stripes: false,
            filter: None,
        });
        wb.sheets.push(sh);
        let plain = Style::default();
        let mut out: Vec<SwatchVM> = vec![];
        let mut last = String::new();
        for n in names {
            wb.sheets[0].tables[0].style = Some(n.clone());
            let looks = Looks::new(&wb, 0);
            let mut row = |r: u32| {
                let s = looks.style(r, 1, &plain);
                let line = if s.bottom.style != BorderStyle::None { s.bottom.color } else { s.fill.unwrap_or(0xFFFFFF) };
                (rgb(s.fill.unwrap_or(0xFFFFFF)), rgb(s.font_color.unwrap_or(0)), rgb(line))
            };
            let rows: Vec<_> = (0..5).map(&mut row).collect();
            let family = n.trim_start_matches("TableStyle").trim_end_matches(|c: char| c.is_ascii_digit()).to_string();
            let custom = !n.starts_with("TableStyle");
            let group = if custom { "Custom".to_string() } else { family.clone() };
            let label = if custom { n.clone() } else { format!("{} {}", family, n.trim_start_matches("TableStyle").trim_start_matches(|c: char| !c.is_ascii_digit())) };
            out.push(SwatchVM {
                title: if group != last { group.clone().into() } else { "".into() },
                selected: now.as_deref() == Some(n.as_str()),
                name: n.into(),
                label: label.into(),
                fills: ModelRc::new(VecModel::from(rows.iter().map(|r| r.0).collect::<Vec<_>>())),
                texts: ModelRc::new(VecModel::from(rows.iter().map(|r| r.1).collect::<Vec<_>>())),
                lines: ModelRc::new(VecModel::from(rows.iter().map(|r| r.2).collect::<Vec<_>>())),
            });
            last = group;
        }
        // rows of seven, each group starting a new one
        let mut lines: Vec<(String, Vec<SwatchVM>)> = vec![];
        for s in out {
            if !s.title.is_empty() || lines.last().is_none_or(|l| l.1.len() == 7) {
                lines.push((s.title.to_string(), vec![]));
            }
            lines.last_mut().unwrap().1.push(s);
        }
        let ui = self.ui();
        ui.global::<Dlg>().set_tbl_styles(ModelRc::new(VecModel::from(lines.into_iter().map(|(t, v)| crate::SwatchRowVM { title: t.into(), items: ModelRc::new(VecModel::from(v)) }).collect::<Vec<_>>())));
        self.set_dialog("table-styles");
    }

    /// Changes the active table, with undo.
    fn change_table(&mut self, f: impl FnOnce(&mut Workbook, usize, usize)) {
        let Some(k) = self.active_table() else {
            self.status = "Select a cell in a table first".into();
            return;
        };
        self.checkpoint();
        let si = self.wb.active;
        f(&mut self.wb, si, k);
        self.after_change();
    }

    pub fn table_input(&mut self, purpose: &str, text: &str) -> bool {
        let si = self.wb.active;
        let Some(k) = self.active_table() else { return false };
        let done = match purpose {
            "table-name" => {
                self.checkpoint();
                tables::rename(&mut self.wb, si, k, text.trim())
            }
            "table-resize" => {
                let Some(r) = parse_range(&text.trim().trim_start_matches('=').rsplit('!').next().unwrap_or("").replace('$', "")) else {
                    self.message("Tabula", "That range isn't valid. Enter one such as A1:F20.");
                    return true;
                };
                self.checkpoint();
                tables::resize(&mut self.wb, si, k, r)
            }
            _ => return false,
        };
        match done {
            Ok(()) => self.after_change(),
            Err(e) => {
                self.undo.pop();
                self.message("Tabula", &e);
            }
        }
        true
    }

    pub fn table_command(&mut self, cmd: &str) -> bool {
        let si = self.wb.active;
        match cmd {
            "table-insert" => self.start_table_dialog(None),
            "table-styles" => self.open_table_styles(),
            "table-ok" => {
                let ui = self.ui();
                let d = ui.global::<Dlg>();
                let Some(rg) = parse_range(&d.get_tbl_range().trim().trim_start_matches('=').rsplit('!').next().unwrap_or("").replace('$', "")) else {
                    self.message("Tabula", "That range isn't valid. Enter one such as A1:F20.");
                    return true;
                };
                ui.global::<State>().set_dialog("".into());
                self.checkpoint();
                let style = self.table_style.take();
                match tables::create(&mut self.wb, si, rg, d.get_tbl_header(), style) {
                    Ok(_) => {
                        let t = self.wb.sheet().tables.last().map(|t| t.range).unwrap_or(rg);
                        self.set_selection((t.r1, t.c1), (t.r2, t.c2), (t.r1, t.c1));
                        self.after_change();
                        ui.global::<State>().set_ribbon_tab(10);
                    }
                    Err(e) => {
                        self.undo.pop();
                        self.message("Tabula", &e);
                    }
                }
                self.focus_grid();
            }
            c if c.starts_with("table-style:") => {
                let n = c[12..].to_string();
                self.ui().global::<State>().set_dialog("".into());
                if self.active_table().is_some() {
                    self.change_table(|wb, si, k| wb.sheets[si].tables[k].style = (!n.is_empty()).then_some(n));
                } else {
                    self.start_table_dialog(Some(n));
                }
            }
            "table-header" => self.change_table(|wb, si, k| tables::set_header(wb, si, k, !wb.sheets[si].tables[k].header)),
            "table-totals" => self.change_table(|wb, si, k| tables::set_totals(wb, si, k, !wb.sheets[si].tables[k].totals)),
            "table-rows" => self.change_table(|wb, si, k| wb.sheets[si].tables[k].row_stripes ^= true),
            "table-cols" => self.change_table(|wb, si, k| wb.sheets[si].tables[k].col_stripes ^= true),
            "table-first" => self.change_table(|wb, si, k| wb.sheets[si].tables[k].first_col ^= true),
            "table-last" => self.change_table(|wb, si, k| wb.sheets[si].tables[k].last_col ^= true),
            "table-to-range" => {
                self.change_table(tables::to_range);
                self.status = "The table is now ordinary cells".into();
            }
            "table-rename" => {
                if let Some(k) = self.active_table() {
                    let n = self.wb.sheet().tables[k].name.clone();
                    self.prompt("table-name", "Table Name", "Name:", &n);
                }
            }
            "table-resize" => {
                if let Some(k) = self.active_table() {
                    let r = self.wb.sheet().tables[k].range.to_a1();
                    self.prompt("table-resize", "Resize Table", "New range (the headings stay in the same row):", &r);
                }
            }
            "table-select" => {
                if let Some(k) = self.active_table() {
                    let d = self.wb.sheet().tables[k].data();
                    self.set_selection((d.r1, d.c1), (d.r2, d.c2), (d.r1, d.c1));
                }
            }
            _ => return false,
        }
        true
    }

    /// Tab in a table's last cell adds a row. Returns whether it did.
    pub fn table_tab(&mut self) -> bool {
        let sel = self.sel();
        let (r, c) = self.cursor();
        let Some(k) = self.active_table().filter(|_| sel.rows() * sel.cols() == 1) else { return false };
        let t = &self.wb.sheet().tables[k];
        if r != t.data().r2 || c != t.range.c2 {
            return false;
        }
        let first = t.range.c1;
        self.checkpoint();
        let si = self.wb.active;
        let row = tables::add_row(&mut self.wb, si, k);
        self.select_cell(row, first);
        self.after_change();
        self.refresh();
        true
    }
}
