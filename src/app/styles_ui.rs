//! Home > Cell Styles, and the colour palette with its extended colours.

use super::{App, fmt_pt, rgb};
use crate::{CsRowVM, CsVM, Dlg, Pal, PalVM, State};
use slint::{ComponentHandle, ModelRc, VecModel};
use tabula::cell_styles::{self, CellStyle, Includes};
use tabula::workbook::*;

/// "#1A2B3C", "1A2B3C" or "26, 43, 60".
pub fn parse_colour(s: &str) -> Option<u32> {
    let t = s.trim();
    let parts: Vec<&str> = t.split(|c: char| c == ',' || c == ';' || c.is_whitespace()).filter(|p| !p.is_empty()).collect();
    if parts.len() == 3 {
        let v: Vec<u32> = parts.iter().filter_map(|p| p.parse::<u8>().ok()).map(|v| v as u32).collect();
        return (v.len() == 3).then(|| v[0] << 16 | v[1] << 8 | v[2]);
    }
    let h = t.trim_start_matches('#');
    match h.len() {
        6 => u32::from_str_radix(h, 16).ok(),
        // the short form: each figure twice
        3 => u32::from_str_radix(h, 16).ok().map(|v| [8, 4, 0].iter().fold(0, |a, s| a << 8 | (v >> s & 15) * 17)),
        _ => None,
    }
}

fn rows(v: Vec<Vec<PalVM>>) -> ModelRc<ModelRc<PalVM>> {
    ModelRc::new(VecModel::from(v.into_iter().map(|r| ModelRc::new(VecModel::from(r))).collect::<Vec<_>>()))
}

fn side_text(b: &Border) -> bool {
    b.style != BorderStyle::None
}

impl App {
    /// The palette follows the workbook's theme, and marks the colours used on this sheet.
    pub fn refresh_palette(&self) {
        let ui = self.ui();
        let p = ui.global::<Pal>();
        let used = cell_styles::colours_in_use(&self.wb, self.wb.active);
        let any = std::cell::Cell::new(false);
        let vm = |c: u32, tip: &str| {
            let u = used.contains(&c);
            any.set(any.get() | u);
            PalVM { c: rgb(c), used: u, tip: if u { format!("{} (used on this sheet)", tip) } else { tip.to_string() }.into() }
        };
        let cols = cell_styles::theme_palette(&self.wb);
        p.set_theme(rows((0..6).map(|r| cols.iter().map(|c| vm(c[r].0, &c[r].1)).collect()).collect()));
        p.set_standard(ModelRc::new(VecModel::from(cell_styles::STANDARD.iter().map(|c| vm(c.0, c.1)).collect::<Vec<_>>())));
        let own = |c: u32| vm(c, &format!("#{:06X}", c));
        p.set_recent(ModelRc::new(VecModel::from(self.wb.recent_colours.iter().map(|c| own(*c)).collect::<Vec<_>>())));
        p.set_extended(rows(cell_styles::EXTENDED.iter().map(|r| r.iter().map(|c| own(*c)).collect()).collect()));
        p.set_greys(ModelRc::new(VecModel::from(cell_styles::GREYS.iter().map(|c| own(*c)).collect::<Vec<_>>())));
        p.set_any_used(any.get());
        p.set_always_more(self.settings.more_colours);
    }

    /// A colour that isn't in the palette joins the recent ones once it's been used.
    pub fn note_colour(&mut self, c: u32) {
        let known = cell_styles::STANDARD.iter().any(|s| s.0 == c) || cell_styles::theme_palette(&self.wb).iter().flatten().any(|t| t.0 == c);
        if !known {
            cell_styles::remember_colour(&mut self.wb, c);
        }
    }

    pub fn open_cell_styles(&mut self, x: f32, y: f32) {
        let ui = self.ui();
        let d = ui.global::<Dlg>();
        let now = self.wb.style(self.wb.sheet().style_id(self.cursor().0, self.cursor().1)).cell_style.clone();
        let now = now.as_deref().unwrap_or(cell_styles::NORMAL);
        let mut out: Vec<CsRowVM> = vec![];
        for (title, list) in cell_styles::gallery(&self.wb) {
            let cells: Vec<CsVM> = list
                .iter()
                .map(|s| {
                    let l = s.look(&self.wb);
                    let ink = l.font_color.unwrap_or(0);
                    let line = |b: &Border| if side_text(b) { rgb(b.color) } else { slint::Color::from_argb_u8(0, 0, 0, 0) };
                    let width = |b: &Border| match b.style {
                        BorderStyle::None => 0,
                        BorderStyle::Thick | BorderStyle::Double => 3,
                        BorderStyle::Medium => 2,
                        _ => 1,
                    };
                    CsVM {
                        name: s.name.to_string().into(),
                        fill: rgb(l.fill.unwrap_or(0xFFFFFF)),
                        ink: rgb(ink),
                        bold: l.bold,
                        italic: l.italic,
                        underline: l.underline != Underline::None,
                        size: (l.font_size as f32 / 10.0).clamp(8.0, 15.0),
                        selected: s.name.eq_ignore_ascii_case(now),
                        top: line(&l.top),
                        top_w: width(&l.top),
                        bottom: line(&l.bottom),
                        bottom_w: width(&l.bottom),
                        double: l.bottom.style == BorderStyle::Double,
                        boxed: side_text(&l.left),
                    }
                })
                .collect();
            for (i, r) in cells.chunks(6).enumerate() {
                out.push(CsRowVM { title: if i == 0 { title.into() } else { "".into() }, items: ModelRc::new(VecModel::from(r.to_vec())) });
            }
        }
        d.set_cs_rows(ModelRc::new(VecModel::from(out)));
        d.set_cs_x(x);
        d.set_cs_y(y);
        self.set_dialog("cell-styles");
    }

    fn open_style_edit(&mut self, old: Option<String>, st: CellStyle) {
        let ui = self.ui();
        let d = ui.global::<Dlg>();
        d.set_cse_name(st.name.to_string().into());
        d.set_cse_new(old.is_none());
        d.set_cse_builtin(st.builtin.is_some());
        d.set_cse_error("".into());
        let i = st.includes;
        d.set_cse_number(i.number);
        d.set_cse_alignment(i.alignment);
        d.set_cse_font(i.font);
        d.set_cse_border(i.border);
        d.set_cse_fill(i.fill);
        d.set_cse_protection(i.protection);
        self.style_edit = Some((old, st));
        self.show_style_edit();
    }

    /// The Style window, saying what the style has.
    pub fn show_style_edit(&mut self) {
        let Some((_, st)) = &self.style_edit else { return };
        let ui = self.ui();
        let d = ui.global::<Dlg>();
        let s = &st.style;
        d.set_cse_number_text(s.num_fmt.clone().into());
        let h = match s.h_align {
            HAlign::General => "General",
            HAlign::Left => "Left",
            HAlign::Center => "Centre",
            HAlign::Right => "Right",
            HAlign::Fill => "Fill",
            HAlign::Justify => "Justify",
            HAlign::CenterAcross => "Centre Across Selection",
        };
        let v = ["Top", "Middle", "Bottom"][match s.v_align {
            VAlign::Top => 0,
            VAlign::Center => 1,
            VAlign::Bottom => 2,
        }];
        d.set_cse_alignment_text(format!("Horizontal {}, {} Aligned{}", h, v, if s.wrap { ", Wrap Text" } else { "" }).into());
        let mut f = format!("{} {}", s.font_name, fmt_pt(s.font_size));
        for (on, t) in [(s.bold, "Bold"), (s.italic, "Italic"), (s.underline != Underline::None, "Underline"), (s.strike, "Strikethrough")] {
            if on {
                f += &format!(", {}", t);
            }
        }
        if let Some(c) = s.font_color {
            f += &format!(", #{:06X}", c);
        }
        d.set_cse_font_text(f.into());
        let sides: Vec<&str> = [("Left", &s.left), ("Right", &s.right), ("Top", &s.top), ("Bottom", &s.bottom)].iter().filter(|b| side_text(b.1)).map(|b| b.0).collect();
        d.set_cse_border_text(if sides.is_empty() { "No Borders".into() } else { format!("{} Borders", sides.join(", ")).into() });
        d.set_cse_fill_text(s.fill.map(|c| format!("Shaded #{:06X}", c)).unwrap_or_else(|| "No Shading".into()).into());
        d.set_cse_protection_text(format!("{}{}", if s.locked { "Locked" } else { "Not Locked" }, if s.hidden { ", Hidden" } else { "" }).into());
        self.set_dialog("cell-style");
    }

    pub fn styles_command(&mut self, cmd: &str) -> bool {
        let ui = self.ui();
        let d = ui.global::<Dlg>();
        if let Some(n) = cmd.strip_prefix("cell-style:") {
            ui.global::<State>().set_dialog("".into());
            if let Some(s) = cell_styles::find(&self.wb, n) {
                self.style_cmd(|c| s.apply(c));
                self.after_change();
            }
            self.focus_grid();
            return true;
        }
        let picked = d.get_cs_sel().to_string();
        match cmd {
            "cell-styles" => self.open_cell_styles(420.0, 140.0),
            "cs-apply" => {
                self.styles_command(&format!("cell-style:{}", picked));
            }
            "cs-new" => {
                // starts as the selected cell looks, as in Excel
                let (r, c) = self.cursor();
                let mut style = self.wb.style(self.wb.sheet().style_id(r, c)).clone();
                let n = (1..).find(|i| cell_styles::find(&self.wb, &format!("Style {}", i)).is_none()).unwrap_or(1);
                let name: std::sync::Arc<str> = format!("Style {}", n).as_str().into();
                style.cell_style = Some(name.clone());
                self.open_style_edit(None, CellStyle { name, builtin: None, includes: Includes::ALL, style });
            }
            "cs-modify" | "cs-duplicate" => {
                if let Some(mut s) = cell_styles::find(&self.wb, &picked) {
                    let old = if cmd == "cs-modify" { Some(s.name.to_string()) } else { None };
                    if old.is_none() {
                        let n = (2..).find(|i| cell_styles::find(&self.wb, &format!("{} {}", s.name, i)).is_none()).unwrap_or(2);
                        s.name = format!("{} {}", s.name, n).as_str().into();
                        s.builtin = None;
                        s.style.cell_style = Some(s.name.clone());
                    }
                    self.open_style_edit(old, s);
                }
            }
            "cs-delete" => {
                ui.global::<State>().set_dialog("".into());
                if picked.eq_ignore_ascii_case(cell_styles::NORMAL) {
                    self.message("Cell Styles", "The Normal style can't be deleted. You can change it with Modify.");
                } else {
                    self.checkpoint();
                    cell_styles::remove(&mut self.wb, &picked);
                    self.after_change();
                    self.focus_grid();
                }
            }
            "cs-merge" => {
                self.fd_open(false, "");
                self.fd_merge = true;
                d.set_fd_system(false);
            }
            "cs-format" => {
                self.fc_for_style = true;
                self.open_format_cells(None);
            }
            "cs-cancel" => {
                self.style_edit = None;
                ui.global::<State>().set_dialog("".into());
                self.focus_grid();
            }
            "cs-ok" => {
                let Some((old, mut s)) = self.style_edit.clone() else { return true };
                let name = d.get_cse_name().trim().to_string();
                let taken = old.as_deref().is_none_or(|o| !o.eq_ignore_ascii_case(&name)) && cell_styles::find(&self.wb, &name).is_some();
                if name.is_empty() || taken {
                    d.set_cse_error(if taken { "There's a style with that name already.".into() } else { "Type a name for the style.".into() });
                    return true;
                }
                s.includes = Includes { number: d.get_cse_number(), alignment: d.get_cse_alignment(), font: d.get_cse_font(), border: d.get_cse_border(), fill: d.get_cse_fill(), protection: d.get_cse_protection() };
                if s.builtin.is_none() {
                    s.name = name.as_str().into();
                }
                s.style.cell_style = (s.builtin != Some(0)).then(|| s.name.clone());
                self.checkpoint();
                cell_styles::store(&mut self.wb, old.as_deref(), s.clone());
                if old.is_none() {
                    // a new style is given to the cells it was made from
                    self.style_cmd_quiet(|c| s.apply(c));
                }
                self.style_edit = None;
                ui.global::<State>().set_dialog("".into());
                self.after_change();
                self.focus_grid();
            }
            _ => return false,
        }
        true
    }

    /// Merge Styles: takes the styles of another file.
    pub fn merge_styles_from(&mut self, path: &std::path::Path) {
        match tabula::io::open(path) {
            Ok(other) => {
                self.checkpoint();
                let n = cell_styles::merge(&mut self.wb, &other, true);
                self.after_change();
                self.status = format!("{} cell style{} merged", n, if n == 1 { "" } else { "s" });
            }
            Err(e) => self.message("Merge Styles", &e),
        }
    }
}

#[cfg(test)]
mod tests {
    #[test]
    fn typed_colours() {
        for (t, v) in [("#0F9ED5", Some(0x0F9ED5)), ("0f9ed5", Some(0x0F9ED5)), (" 15, 158, 213 ", Some(0x0F9ED5)), ("#abc", Some(0xAABBCC)), ("300,1,1", None), ("blue", None), ("", None)] {
            assert_eq!(super::parse_colour(t), v, "{}", t);
        }
    }
}
