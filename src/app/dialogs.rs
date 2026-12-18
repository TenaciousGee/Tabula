//! Dialog population and OK/Cancel handling.

use super::{App, Pending, from_color, rgb};
use crate::{CheckItemVM, Dlg, RuleVM, SortLevelVM, State, TcColVM};

const DATE_ORDERS: [&str; 6] = ["DMY", "MDY", "YMD", "MYD", "DYM", "YDM"];
use slint::{ComponentHandle, ModelRc, SharedString, VecModel};
use tabula::address::{CellRef, MAX_COLS, MAX_ROWS, Range, col_to_letters, parse_range};
use tabula::ops::{self, PasteOpts, PasteOp, PasteWhat, SplitMode};
use tabula::workbook::*;

const DATE_TYPES: &[&str] = &["dd/mm/yyyy", "d/m/yy", "dd-mmm-yy", "d-mmm", "mmm-yy", "dd mmmm yyyy", "dddd, d mmmm yyyy", "yyyy-mm-dd", "dd/mm/yyyy hh:mm", "mmmm yyyy", "mmm-yy"];
const TIME_TYPES: &[&str] = &["hh:mm", "hh:mm:ss", "h:mm AM/PM", "h:mm:ss AM/PM", "[h]:mm:ss", "mm:ss.0", "dd/mm/yyyy hh:mm"];
const FRACTION_TYPES: &[&str] = &["# ?/?", "# ??/??", "# ???/???", "# ?/2", "# ?/4", "# ?/8", "# ??/16", "# ?/10", "# ??/100"];
const CUSTOM_TYPES: &[&str] = &[
    "General", "0", "0.00", "#,##0", "#,##0.00", "#,##0;-#,##0", "#,##0;[Red]-#,##0", "#,##0.00;[Red]-#,##0.00", "#,##0_);(#,##0)", "#,##0.00_);[Red](#,##0.00)",
    "£#,##0;-£#,##0", "£#,##0.00;[Red]-£#,##0.00", "0%", "0.00%", "0.00E+00", "# ?/?", "dd/mm/yyyy", "d-mmm-yy", "mmm-yy", "h:mm AM/PM", "hh:mm:ss", "[h]:mm:ss", "@",
    "_-£* #,##0.00_-;-£* #,##0.00_-;_-£* \"-\"??_-;_-@_-", "_-* #,##0_-;-* #,##0_-;_-* \"-\"_-;_-@_-", "#,##0,\"k\"", "#,##0.0,,\"m\"",
];

fn sv(v: &[&str]) -> ModelRc<SharedString> {
    ModelRc::new(VecModel::from(v.iter().map(|s| SharedString::from(*s)).collect::<Vec<_>>()))
}

fn border_idx(b: &Border) -> i32 {
    match b.style {
        BorderStyle::None => 0,
        BorderStyle::Thin => 1,
        BorderStyle::Medium => 2,
        BorderStyle::Thick => 3,
        BorderStyle::Dashed => 4,
        BorderStyle::Dotted => 5,
        BorderStyle::Double => 6,
        BorderStyle::Hair => 7,
    }
}
fn idx_border(i: i32, color: u32) -> Border {
    let style = match i {
        1 => BorderStyle::Thin,
        2 => BorderStyle::Medium,
        3 => BorderStyle::Thick,
        4 => BorderStyle::Dashed,
        5 => BorderStyle::Dotted,
        6 => BorderStyle::Double,
        7 => BorderStyle::Hair,
        _ => BorderStyle::None,
    };
    Border { style, color }
}

impl App {
    pub fn open_dialog(&mut self, name: &str) {
        let ui = self.ui();
        let d = ui.global::<Dlg>();
        let si = self.wb.active;
        let sel = self.sel();
        match name {
            "paste-special" => {
                d.set_ps_what(0);
                d.set_ps_op(0);
                d.set_ps_skip(false);
                d.set_ps_transpose(false);
            }
            "goto" => d.set_goto_text("".into()),
            "find" => d.set_find_status("".into()),
            "insert-cells" | "delete-cells" => d.set_ins_mode(if sel.cols() > sel.rows() { 1 } else { 0 }),
            "function" => {
                d.set_fn_search("".into());
                d.set_fn_sel(0);
                d.set_fn_list(sv(&self.fn_all.iter().map(|s| s.as_str()).collect::<Vec<_>>()));
            }
            "sort" => {
                let region = if let Some(af) = self.wb.sheet().autofilter.clone().filter(|a| a.range.contains(sel.r1, sel.c1)) { af.range } else { ops::data_region(self.wb.sheet(), sel) };
                self.sort_region = region;
                let header = ops::guess_header(&self.wb, si, region) || self.wb.sheet().autofilter.is_some();
                d.set_sort_header(header);
                self.sort_levels = vec![(self.cursor().1.clamp(region.c1, region.c2) - region.c1, true)];
                self.refresh_sort_dialog();
            }
            "dedupe" => {
                let region = ops::data_region(self.wb.sheet(), sel);
                self.dd_region = region;
                d.set_dd_header(ops::guess_header(&self.wb, si, region));
                self.dd_checked = vec![true; region.cols() as usize];
                self.refresh_dd_dialog();
            }
            "text-to-columns" => {
                if sel.cols() > 1 {
                    self.message("Convert Text to Columns", "Tabula can only convert one column at a time. The range can be many rows tall but no more than one column wide.");
                    return;
                }
                d.set_tc_dest(CellRef::new(sel.r1, sel.c1).to_a1().into());
                self.start_tc_wizard();
            }
            "cond-manage" => {
                d.set_cf_sel(-1);
                self.refresh_cf_rules();
            }
            _ => {}
        }
        self.set_dialog(name);
    }

    fn refresh_cf_rules(&self) {
        let __ui = self.ui();
        let d = __ui.global::<Dlg>();
        let rules: Vec<RuleVM> = self
            .wb
            .sheet()
            .cond_formats
            .iter()
            .map(|cf| RuleVM {
                text: match &cf.rule {
                    CfRule::CellIs { op, v1, v2 } => {
                        if op.contains("between") { format!("Cell value {} {} and {}", op, v1, v2) } else { format!("Cell value {} {}", op, v1) }
                    }
                    CfRule::TextContains(t) => format!("Text contains \"{}\"", t),
                    CfRule::BeginsWith(t) => format!("Text begins with \"{}\"", t),
                    CfRule::EndsWith(t) => format!("Text ends with \"{}\"", t),
                    CfRule::Duplicate => "Duplicate values".into(),
                    CfRule::Unique => "Unique values".into(),
                    CfRule::Top { n, percent, bottom } => format!("{} {}{}", if *bottom { "Bottom" } else { "Top" }, n, if *percent { "%" } else { "" }),
                    CfRule::Average { above } => if *above { "Above average".into() } else { "Below average".into() },
                    CfRule::Blanks => "Blank cells".into(),
                    CfRule::NoBlanks => "No blanks".into(),
                    CfRule::Errors => "Errors".into(),
                    CfRule::Formula(f) => format!("Formula: {}", f),
                    CfRule::ColorScale2 { .. } => "2-colour scale".into(),
                    CfRule::ColorScale3 { .. } => "3-colour scale".into(),
                    CfRule::DataBar { .. } => "Data bar".into(),
                }
                .into(),
                range: cf.range.to_a1().into(),
            })
            .collect();
        d.set_cf_rules(ModelRc::new(VecModel::from(rules)));
    }

    pub fn open_cf_dialog(&mut self, t: i32, op: i32) {
        let __ui = self.ui();
        let d = __ui.global::<Dlg>();
        d.set_cf_type(t);
        d.set_cf_op(op);
        d.set_cf_v1(if (6..=9).contains(&t) { "10".into() } else { "".into() });
        d.set_cf_v2("".into());
        d.set_cf_preset(0);
        d.set_cf_stop(false);
        let sel = self.sel();
        let r = ops::data_region(self.wb.sheet(), sel);
        let r = if sel.rows() * sel.cols() > 1 { sel } else { r };
        d.set_cf_range(abs_a1(r).into());
        self.set_dialog("cond-format");
    }

    pub fn open_format_cells(&mut self, tab: Option<i32>) {
        let ui = self.ui();
        let d = ui.global::<Dlg>();
        let sh = self.wb.sheet();
        let (r, c) = sh.cursor;
        let st = self.wb.style(sh.style_id(r, c)).clone();
        let sel = self.sel();
        d.set_fc_multi(sel.rows() > 1 || sel.cols() > 1);
        // number
        let f = st.num_fmt.clone();
        let (cat, dec) = classify_format(&f);
        d.set_fc_category(cat);
        d.set_fc_decimals(dec);
        d.set_fc_thousands(f.contains(','));
        d.set_fc_symbol(if f.contains('$') { 1 } else if f.contains('€') { 2 } else if cat == 2 || cat == 3 { if f.contains('£') { 0 } else { 3 } } else { 0 });
        d.set_fc_negative(if f.contains("[Red](") { 3 } else if f.contains('(') && f.contains(')') { 2 } else if f.contains("[Red]") { 1 } else { 0 });
        d.set_fc_code(f.clone().into());
        self.set_type_list(cat, &f);
        // alignment
        d.set_fc_halign(match st.h_align {
            HAlign::General => 0,
            HAlign::Left => 1,
            HAlign::Center => 2,
            HAlign::Right => 3,
            HAlign::Fill => 4,
            HAlign::Justify => 5,
            HAlign::CenterAcross => 6,
        });
        d.set_fc_valign(match st.v_align {
            VAlign::Top => 0,
            VAlign::Center => 1,
            VAlign::Bottom => 2,
        });
        d.set_fc_indent(st.indent as i32);
        d.set_fc_wrap(st.wrap);
        d.set_fc_shrink(st.shrink);
        d.set_fc_merge(sh.merge_at(r, c).is_some());
        d.set_fc_rotation(st.rotation as i32);
        // font
        let mut fonts: Vec<&str> = vec![
            "Calibri", "Aptos Narrow", "Arial", "Cambria", "Candara", "Consolas", "Courier New", "Georgia", "Segoe UI", "Tahoma", "Times New Roman", "Trebuchet MS", "Verdana", "Carlito",
            "Liberation Sans", "Liberation Serif", "DejaVu Sans", "Noto Sans",
        ];
        if !fonts.contains(&st.font_name.as_str()) {
            fonts.insert(0, &st.font_name);
        }
        d.set_fonts(sv(&fonts));
        d.set_fc_font(st.font_name.clone().into());
        d.set_fc_font_style(match (st.bold, st.italic) {
            (false, false) => 0,
            (false, true) => 1,
            (true, false) => 2,
            (true, true) => 3,
        });
        d.set_fc_size(super::fmt_pt(st.font_size).into());
        d.set_fc_underline(match st.underline {
            Underline::None => 0,
            Underline::Single => 1,
            Underline::Double => 2,
            Underline::SingleAccounting => 3,
            Underline::DoubleAccounting => 4,
        });
        d.set_fc_color_auto(st.font_color.is_none());
        d.set_fc_color(rgb(st.font_color.unwrap_or(0)));
        d.set_fc_strike(st.strike);
        d.set_fc_super(st.script == 1);
        d.set_fc_sub(st.script == 2);
        // border
        d.set_fc_b_left(border_idx(&st.left));
        d.set_fc_b_right(border_idx(&st.right));
        d.set_fc_b_top(border_idx(&st.top));
        d.set_fc_b_bottom(border_idx(&st.bottom));
        d.set_fc_b_inh(0);
        d.set_fc_b_inv(0);
        d.set_fc_b_style(1);
        d.set_fc_b_color(rgb([st.left, st.right, st.top, st.bottom].iter().find(|b| b.style != BorderStyle::None).map(|b| b.color).unwrap_or(0)));
        // fill / protection
        d.set_fc_fill_none(st.fill.is_none());
        d.set_fc_fill(rgb(st.fill.unwrap_or(0xFFFFFF)));
        d.set_fc_locked(st.locked);
        d.set_fc_hidden(st.hidden);
        if let Some(t) = tab {
            d.set_fc_tab(t);
        }
        self.update_fc_preview();
        self.set_dialog("format-cells");
    }

    fn set_type_list(&self, cat: i32, current: &str) {
        let __ui = self.ui();
        let d = __ui.global::<Dlg>();
        let list: &[&str] = match cat {
            4 => DATE_TYPES,
            5 => TIME_TYPES,
            7 => FRACTION_TYPES,
            10 => CUSTOM_TYPES,
            _ => &[],
        };
        d.set_fc_type_list(sv(list));
        d.set_fc_type_index(list.iter().position(|x| *x == current).map(|i| i as i32).unwrap_or(-1));
    }

    /// Build a number format from the Number-tab controls.
    fn fc_build_code(&self) -> String {
        let __ui = self.ui();
        let d = __ui.global::<Dlg>();
        let dec = d.get_fc_decimals().clamp(0, 30) as usize;
        let decs = if dec > 0 { format!(".{}", "0".repeat(dec)) } else { String::new() };
        let sym = match d.get_fc_symbol() {
            0 => "£",
            1 => "$",
            2 => "€",
            _ => "",
        };
        let neg = |pos: &str| -> String {
            match d.get_fc_negative() {
                1 => format!("{};[Red]{}", pos, pos),
                2 => format!("{}_);({})", pos, pos),
                3 => format!("{}_);[Red]({})", pos, pos),
                _ => pos.to_string(),
            }
        };
        match d.get_fc_category() {
            0 => "General".into(),
            1 => neg(&format!("{}0{}", if d.get_fc_thousands() { "#,##" } else { "" }, decs)),
            2 => neg(&format!("{}#,##0{}", sym, decs)),
            3 => {
                if sym.is_empty() {
                    format!("_-* #,##0{d}_-;-* #,##0{d}_-;_-* \"-\"{q}_-;_-@_-", d = decs, q = "?".repeat(dec))
                } else {
                    format!("_-{s}* #,##0{d}_-;-{s}* #,##0{d}_-;_-{s}* \"-\"{q}_-;_-@_-", s = sym, d = decs, q = "?".repeat(dec))
                }
            }
            4 | 5 | 7 | 10 => {
                let i = d.get_fc_type_index();
                let list: &[&str] = match d.get_fc_category() {
                    4 => DATE_TYPES,
                    5 => TIME_TYPES,
                    7 => FRACTION_TYPES,
                    _ => CUSTOM_TYPES,
                };
                if d.get_fc_category() == 10 {
                    d.get_fc_code().to_string()
                } else {
                    list.get(i.max(0) as usize).copied().unwrap_or(list[0]).to_string()
                }
            }
            6 => format!("0{}%", decs),
            8 => format!("0{}E+00", decs),
            9 => "@".into(),
            _ => "General".into(),
        }
    }

    fn update_fc_preview(&self) {
        let __ui = self.ui();
        let d = __ui.global::<Dlg>();
        let code = if d.get_fc_category() == 10 { d.get_fc_code().to_string() } else { self.fc_build_code() };
        let sh = self.wb.sheet();
        let v = sh.value(sh.cursor.0, sh.cursor.1);
        let v = if v.is_empty() { tabula::value::Value::Number(-1234.5) } else { v };
        let f = tabula::numfmt::format_value(&v, &code);
        d.set_fc_preview(f.text.into());
    }

    fn apply_format_cells(&mut self) {
        let ui = self.ui();
        let d = ui.global::<Dlg>();
        let code = if d.get_fc_category() == 10 { d.get_fc_code().to_string() } else { self.fc_build_code() };
        let h = match d.get_fc_halign() {
            1 => HAlign::Left,
            2 => HAlign::Center,
            3 => HAlign::Right,
            4 => HAlign::Fill,
            5 => HAlign::Justify,
            6 => HAlign::CenterAcross,
            _ => HAlign::General,
        };
        let v = match d.get_fc_valign() {
            0 => VAlign::Top,
            1 => VAlign::Center,
            _ => VAlign::Bottom,
        };
        let indent = d.get_fc_indent().clamp(0, 15) as u8;
        let wrap = d.get_fc_wrap();
        let shrink = d.get_fc_shrink();
        let rot = d.get_fc_rotation().clamp(-90, 90) as i16;
        let font = d.get_fc_font().to_string();
        let fs = d.get_fc_font_style();
        let size = d.get_fc_size().to_string().parse::<f32>().unwrap_or(11.0);
        let ul = match d.get_fc_underline() {
            1 => Underline::Single,
            2 => Underline::Double,
            3 => Underline::SingleAccounting,
            4 => Underline::DoubleAccounting,
            _ => Underline::None,
        };
        let fcol = if d.get_fc_color_auto() { None } else { Some(from_color(d.get_fc_color())) };
        let strike = d.get_fc_strike();
        let script = if d.get_fc_super() { 1 } else if d.get_fc_sub() { 2 } else { 0 };
        let bcol = from_color(d.get_fc_b_color());
        let (bl, br, bt, bb, bih, biv) = (d.get_fc_b_left(), d.get_fc_b_right(), d.get_fc_b_top(), d.get_fc_b_bottom(), d.get_fc_b_inh(), d.get_fc_b_inv());
        let fill = if d.get_fc_fill_none() { None } else { Some(from_color(d.get_fc_fill())) };
        let locked = d.get_fc_locked();
        let hidden = d.get_fc_hidden();
        let merge = d.get_fc_merge();
        self.checkpoint();
        let si = self.wb.active;
        let areas = self.sel_areas();
        let multi = areas.len() > 1;
        for sel in areas {
        ops::modify_style(&mut self.wb, si, sel, |s| {
            s.num_fmt = code.clone();
            s.h_align = h;
            s.v_align = v;
            s.indent = indent;
            s.wrap = wrap;
            s.shrink = shrink;
            s.rotation = rot;
            s.font_name = font.clone();
            s.bold = fs >= 2;
            s.italic = fs == 1 || fs == 3;
            s.font_size = (size * 10.0).round().clamp(10.0, 4090.0) as u16;
            s.underline = ul;
            s.font_color = fcol;
            s.strike = strike;
            s.script = script;
            s.fill = fill;
            s.locked = locked;
            s.hidden = hidden;
        });
        // borders: outline sides apply to range edges, inside to internal edges
        let small = Range::new(sel.r1, sel.c1, sel.r2.min(sel.r1 + 100_000), sel.c2.min(sel.c1 + 1000));
        for r in small.r1..=small.r2 {
            for c in small.c1..=small.c2 {
                let (top, bottom, left, right) = (r == small.r1, r == small.r2, c == small.c1, c == small.c2);
                ops::modify_style(&mut self.wb, si, Range::cell(r, c), |s| {
                    s.top = idx_border(if top { bt } else { bih }, bcol);
                    s.bottom = idx_border(if bottom { bb } else { bih }, bcol);
                    s.left = idx_border(if left { bl } else { biv }, bcol);
                    s.right = idx_border(if right { br } else { biv }, bcol);
                });
            }
        }
        let sh = self.wb.sheet_mut();
        let had = sh.merges.iter().any(|m| m.intersect(&sel).is_some());
        if multi && merge && !had {
            // Excel merges each area of a multiple selection separately
            if sel.rows() * sel.cols() > 1 && !sel.is_full_cols() && !sel.is_full_rows() {
                sh.merges.push(sel);
            }
        } else if merge && !had && sel.rows() * sel.cols() > 1 && !sel.is_full_cols() && !sel.is_full_rows() {
            sh.merges.push(sel);
        } else if !merge && had {
            sh.merges.retain(|m| m.intersect(&sel).is_none());
        }
        }
        self.after_change();
    }

    fn refresh_sort_dialog(&self) {
        let __ui = self.ui();
        let d = __ui.global::<Dlg>();
        let r = self.sort_region;
        let header = d.get_sort_header();
        let sh = self.wb.sheet();
        let cols: Vec<SharedString> = (r.c1..=r.c2)
            .map(|c| {
                let h = self.wb.display(self.wb.active, r.r1, c).text;
                if header && !h.is_empty() { h.into() } else { format!("Column {}", col_to_letters(c)).into() }
            })
            .collect();
        let _ = sh;
        d.set_sort_columns(ModelRc::new(VecModel::from(cols)));
        let lv: Vec<SortLevelVM> = self.sort_levels.iter().map(|(c, a)| SortLevelVM { col: *c as i32, ascending: *a }).collect();
        d.set_sort_levels(ModelRc::new(VecModel::from(lv)));
    }

    fn refresh_dd_dialog(&self) {
        let __ui = self.ui();
        let d = __ui.global::<Dlg>();
        let r = self.dd_region;
        let header = d.get_dd_header();
        let items: Vec<CheckItemVM> = (r.c1..=r.c2)
            .enumerate()
            .map(|(i, c)| {
                let h = self.wb.display(self.wb.active, r.r1, c).text;
                CheckItemVM { label: if header && !h.is_empty() { h.into() } else { format!("Column {}", col_to_letters(c)).into() }, key: "".into(), checked: self.dd_checked[i] }
            })
            .collect();
        d.set_dd_items(ModelRc::new(VecModel::from(items)));
    }

    fn tc_mode(&self) -> SplitMode {
        let __ui = self.ui();
        let d = __ui.global::<Dlg>();
        if d.get_tc_fixed() {
            SplitMode::Fixed { breaks: self.tc.breaks.clone() }
        } else {
            let mut delims = vec![];
            if d.get_tc_tab() {
                delims.push('\t');
            }
            if d.get_tc_semicolon() {
                delims.push(';');
            }
            if d.get_tc_comma() {
                delims.push(',');
            }
            if d.get_tc_space() {
                delims.push(' ');
            }
            if d.get_tc_other() {
                if let Some(ch) = d.get_tc_other_char().chars().next() {
                    delims.push(ch);
                }
            }
            let qualifier = match d.get_tc_qualifier() {
                0 => Some('"'),
                1 => Some('\''),
                _ => None,
            };
            SplitMode::Delimited { delims, consecutive: d.get_tc_consecutive(), qualifier }
        }
    }

    fn tc_source_lines(&self, limit: usize) -> Vec<String> {
        let sel = self.sel();
        let sh = self.wb.sheet();
        let (ur, _) = sh.used_extent();
        let mut out = vec![];
        for r in sel.r1..=sel.r2.min(ur.saturating_sub(1)).max(sel.r1) {
            out.push(sh.value(r, sel.c1).display_raw());
            if out.len() >= limit {
                break;
            }
        }
        out
    }

    fn start_tc_wizard(&mut self) {
        let __ui = self.ui();
        let d = __ui.global::<Dlg>();
        let lines = self.tc_source_lines(200);
        let delimited = lines.iter().any(|l| l.contains(['\t', ',', ';', '|']));
        // suggest breaks where every line starts a field after a space (Excel's fixed-width guess)
        let maxlen = lines.iter().map(|l| l.chars().count()).max().unwrap_or(0);
        let mut breaks = vec![];
        for p in 1..maxlen {
            let ok = lines.iter().filter(|l| !l.trim().is_empty()).all(|l| {
                let ch: Vec<char> = l.chars().collect();
                p >= ch.len() || (ch[p - 1] == ' ' && ch[p] != ' ')
            });
            if ok && lines.iter().any(|l| l.chars().count() > p) {
                breaks.push(p);
            }
        }
        self.tc = super::TcState { step: 1, breaks, formats: vec![], sel_col: 0, dragging: None };
        d.set_tc_fixed(!delimited && !self.tc.breaks.is_empty());
        d.set_tc_guess(
            format!(
                "The Text Wizard has determined that your data is {}. If this is correct, choose Next, or choose the data type that best describes your data.",
                if d.get_tc_fixed() { "Fixed Width" } else { "Delimited" }
            )
            .into(),
        );
        d.set_tc_step(1);
        d.set_tc_adv(false);
        d.set_tc_col_fmt(0);
        self.update_tc_preview();
    }

    fn update_tc_preview(&mut self) {
        let __ui = self.ui();
        let d = __ui.global::<Dlg>();
        let lines = self.tc_source_lines(15);
        d.set_tc_lines(ModelRc::new(VecModel::from(lines.iter().map(|l| SharedString::from(l.replace('\t', "→").as_str())).collect::<Vec<_>>())));
        d.set_tc_breaks(ModelRc::new(VecModel::from(self.tc.breaks.iter().map(|b| *b as i32).collect::<Vec<_>>())));
        let mode = self.tc_mode();
        let rows: Vec<Vec<String>> = lines.iter().map(|l| if l.is_empty() { vec![] } else { ops::split_line(l, &mode) }).collect();
        let ncols = rows.iter().map(|r| r.len()).max().unwrap_or(1).max(1);
        if self.tc.formats.len() < ncols {
            self.tc.formats.resize(ncols, ops::ColFmt::General);
        }
        self.tc.sel_col = self.tc.sel_col.min(ncols - 1);
        let step3 = d.get_tc_step() == 3;
        let cols: Vec<TcColVM> = (0..ncols)
            .map(|j| {
                let cells: Vec<SharedString> = rows.iter().map(|r| SharedString::from(r.get(j).map(|x| x.as_str()).unwrap_or(""))).collect();
                let chars = rows.iter().map(|r| r.get(j).map(|x| x.chars().count()).unwrap_or(0)).max().unwrap_or(0).min(40) as i32;
                let header = match &self.tc.formats[j] {
                    ops::ColFmt::General => "General".to_string(),
                    ops::ColFmt::Text => "Text".to_string(),
                    ops::ColFmt::Date(o) => o.clone(),
                    ops::ColFmt::Skip => "Skip column".to_string(),
                };
                TcColVM { header: header.into(), selected: step3 && j == self.tc.sel_col, cells: ModelRc::new(VecModel::from(cells)), chars }
            })
            .collect();
        d.set_tc_cols(ModelRc::new(VecModel::from(cols)));
    }

    pub fn tc_col_click(&mut self, i: usize) {
        self.tc.sel_col = i;
        let __ui = self.ui();
        let d = __ui.global::<Dlg>();
        match self.tc.formats.get(i) {
            Some(ops::ColFmt::Text) => d.set_tc_col_fmt(1),
            Some(ops::ColFmt::Date(o)) => {
                d.set_tc_col_fmt(2);
                d.set_tc_date_order(DATE_ORDERS.iter().position(|x| x == o).unwrap_or(0) as i32);
            }
            Some(ops::ColFmt::Skip) => d.set_tc_col_fmt(3),
            _ => d.set_tc_col_fmt(0),
        }
        self.update_tc_preview();
    }

    /// Fixed-width break editing: click to add, drag to move, double-click to delete.
    pub fn tc_ruler(&mut self, pos: usize, kind: &str) {
        let maxlen = self.tc_source_lines(200).iter().map(|l| l.chars().count()).max().unwrap_or(0);
        let near = |b: &Vec<usize>| b.iter().position(|x| (*x as i64 - pos as i64).abs() <= 1);
        match kind {
            "press" => self.tc.dragging = near(&self.tc.breaks),
            "drag" => {
                if let Some(i) = self.tc.dragging {
                    if pos >= 1 && pos < maxlen.max(2) && !self.tc.breaks.iter().enumerate().any(|(j, b)| j != i && *b == pos) {
                        self.tc.breaks[i] = pos;
                    }
                }
            }
            "release" => {
                if self.tc.dragging.is_none() && pos >= 1 && pos < maxlen && !self.tc.breaks.contains(&pos) {
                    self.tc.breaks.push(pos);
                }
                self.tc.dragging = None;
                self.tc.breaks.sort();
                self.tc.breaks.dedup();
            }
            "double" => {
                if let Some(i) = near(&self.tc.breaks) {
                    self.tc.breaks.remove(i);
                }
                self.tc.dragging = None;
            }
            _ => {}
        }
        self.update_tc_preview();
    }

    fn tc_options(&self) -> ops::TcOptions {
        let __ui = self.ui();
        let d = __ui.global::<Dlg>();
        let dec = d.get_tc_dec().chars().next().unwrap_or('.');
        let thou = d.get_tc_thou().chars().next().unwrap_or(',');
        ops::TcOptions { mode: self.tc_mode(), formats: self.tc.formats.clone(), decimal_sep: dec, thousands_sep: thou, trailing_minus: d.get_tc_trailing() }
    }

    pub fn finish_tc(&mut self) {
        let Some((sel, o, dest)) = self.tc_pending.take() else { return };
        self.checkpoint();
        let si = self.wb.active;
        let n = ops::text_to_columns_ex(&mut self.wb, si, sel, &o, dest);
        self.after_change();
        self.widen_for_numbers(dest.0, dest.0 + sel.rows().min(100_000), dest.1, dest.1 + n.max(1) - 1);
        self.focus_grid();
        self.refresh();
    }

    pub fn open_filter_popup(&mut self, _r: u32, c: u32, x: f32, y: f32) {
        let si = self.wb.active;
        self.filter_col = c;
        let vals = ops::filter_values(&self.wb, si, c);
        let current = self.wb.sheet().autofilter.as_ref().and_then(|a| a.filters.get(&c).cloned());
        let __ui = self.ui();
        let d = __ui.global::<Dlg>();
        d.set_flt_op(0);
        d.set_flt_value("".into());
        if let Some(ColFilter::Custom { op, value }) = &current {
            let ops_list = ["(Custom filter)", "equals", "does not equal", "contains", "does not contain", "begins with", "ends with", "greater than", "greater than or equal to", "less than", "less than or equal to"];
            d.set_flt_op(ops_list.iter().position(|o| o == op).unwrap_or(0) as i32);
            d.set_flt_value(value.clone().into());
        }
        self.filter_items = vals
            .into_iter()
            .map(|(k, label)| {
                let checked = match &current {
                    Some(ColFilter::Values(set)) => set.contains(&k),
                    _ => true,
                };
                (k, label, checked)
            })
            .collect();
        d.set_flt_search("".into());
        let af = self.wb.sheet().autofilter.as_ref().map(|a| a.range.r1).unwrap_or(0);
        d.set_flt_title(self.wb.display(si, af, c).text.into());
        d.set_flt_x(x - 240.0);
        d.set_flt_y(y);
        self.refresh_filter_items("");
        self.set_dialog("filter");
        self.refresh();
    }

    pub fn refresh_filter_items(&self, search: &str) {
        let __ui = self.ui();
        let d = __ui.global::<Dlg>();
        let s = search.to_lowercase();
        let mut items = vec![CheckItemVM { label: "(Select All)".into(), key: "__all__".into(), checked: self.filter_items.iter().all(|i| i.2) }];
        for (k, label, checked) in &self.filter_items {
            if s.is_empty() || label.to_lowercase().contains(&s) {
                items.push(CheckItemVM { label: label.clone().into(), key: k.clone().into(), checked: *checked });
            }
        }
        d.set_flt_items(ModelRc::new(VecModel::from(items)));
    }

    pub fn filter_toggle(&mut self, i: usize) {
        let __ui = self.ui();
        let d = __ui.global::<Dlg>();
        let search = d.get_flt_search().to_string().to_lowercase();
        if i == 0 {
            let all = !self.filter_items.iter().filter(|it| search.is_empty() || it.1.to_lowercase().contains(&search)).all(|it| it.2);
            for it in self.filter_items.iter_mut() {
                if search.is_empty() || it.1.to_lowercase().contains(&search) {
                    it.2 = all;
                }
            }
        } else {
            let visible: Vec<usize> = self.filter_items.iter().enumerate().filter(|(_, it)| search.is_empty() || it.1.to_lowercase().contains(&search)).map(|(j, _)| j).collect();
            if let Some(&j) = visible.get(i - 1) {
                self.filter_items[j].2 = !self.filter_items[j].2;
            }
        }
        self.refresh_filter_items(&search);
    }

    pub fn sort_set(&mut self, i: usize, col: i32, asc: bool) {
        if let Some(l) = self.sort_levels.get_mut(i) {
            *l = (col.max(0) as u32, asc);
        }
        self.refresh_sort_dialog();
    }

    pub fn dd_toggle(&mut self, i: usize) {
        if let Some(v) = self.dd_checked.get_mut(i) {
            *v = !*v;
        }
        self.refresh_dd_dialog();
    }

    pub fn fn_search(&mut self, t: &str) {
        let __ui = self.ui();
        let d = __ui.global::<Dlg>();
        let u = t.to_uppercase();
        let list: Vec<&str> = self.fn_all.iter().filter(|f| f.contains(&u)).map(|s| s.as_str()).collect();
        d.set_fn_list(sv(&list));
        d.set_fn_sel(0);
    }

    /// Dialog OK/cancel and dialog-specific commands. Returns false if unknown.
    pub fn dialog_command(&mut self, cmd: &str) -> bool {
        if cmd.starts_with("fd-") {
            return self.fd_command(cmd);
        }
        let ui = self.ui();
        let d = ui.global::<Dlg>();
        let st = ui.global::<State>();
        let si = self.wb.active;
        match cmd {
            "dialog-cancel" => {
                if st.get_dialog() == "file" {
                    self.fd_cancelled();
                }
                st.set_dialog("".into());
                self.focus_grid();
            }
            "fc-category" => {
                let cat = d.get_fc_category();
                self.set_type_list(cat, "");
                if cat == 10 {
                    let code = d.get_fc_code();
                    let _ = code;
                } else if matches!(cat, 4 | 5 | 7) {
                    d.set_fc_type_index(0);
                }
                self.update_fc_preview();
            }
            "fc-type" => {
                if d.get_fc_category() == 10 {
                    let i = d.get_fc_type_index().max(0) as usize;
                    if let Some(c) = CUSTOM_TYPES.get(i) {
                        d.set_fc_code((*c).into());
                    }
                }
                self.update_fc_preview();
            }
            "fc-update" | "fc-preview" => self.update_fc_preview(),
            "fc-ok" => {
                st.set_dialog("".into());
                self.apply_format_cells();
                self.focus_grid();
            }
            "ps-ok" => {
                st.set_dialog("".into());
                let what = match d.get_ps_what() {
                    1 => PasteWhat::Formulas,
                    2 => PasteWhat::Values,
                    3 => PasteWhat::Formats,
                    4 => PasteWhat::ValuesAndNumberFormats,
                    5 => PasteWhat::AllExceptBorders,
                    6 => PasteWhat::ColumnWidths,
                    7 => PasteWhat::Negative,
                    _ => PasteWhat::All,
                };
                let op = match d.get_ps_op() {
                    1 => PasteOp::Add,
                    2 => PasteOp::Subtract,
                    3 => PasteOp::Multiply,
                    4 => PasteOp::Divide,
                    _ => PasteOp::None,
                };
                self.do_paste(PasteOpts { what, op, skip_blanks: d.get_ps_skip(), transpose: d.get_ps_transpose() });
                self.focus_grid();
            }
            "goto-ok" => {
                let t = d.get_goto_text().to_string();
                st.set_dialog("".into());
                self.goto_ref(&t);
                self.focus_grid();
            }
            "insert-ok" | "delete-ok" => {
                st.set_dialog("".into());
                let insert = cmd == "insert-ok";
                match d.get_ins_mode() {
                    0 => self.shift_cells(insert, false),
                    1 => self.shift_cells(insert, true),
                    2 => {
                        let sel = self.sel();
                        self.set_selection((sel.r1, 0), (sel.r2, MAX_COLS - 1), self.cursor());
                        self.command(if insert { "insert-rows" } else { "delete-rows" });
                    }
                    _ => {
                        let sel = self.sel();
                        self.set_selection((0, sel.c1), (MAX_ROWS - 1, sel.c2), self.cursor());
                        self.command(if insert { "insert-cols" } else { "delete-cols" });
                    }
                }
                self.focus_grid();
            }
            "sort-add-level" => {
                let n = self.sort_region.cols();
                let next = self.sort_levels.last().map(|l| (l.0 + 1).min(n - 1)).unwrap_or(0);
                self.sort_levels.push((next, true));
                self.refresh_sort_dialog();
            }
            "sort-del-level" => {
                if self.sort_levels.len() > 1 {
                    self.sort_levels.pop();
                }
                self.refresh_sort_dialog();
            }
            "sort-header-toggled" => self.refresh_sort_dialog(),
            "sort-ok" => {
                st.set_dialog("".into());
                let keys: Vec<ops::SortKey> = self.sort_levels.iter().map(|(c, a)| ops::SortKey { col: self.sort_region.c1 + c, ascending: *a }).collect();
                self.checkpoint();
                ops::sort_range(&mut self.wb, si, self.sort_region, &keys, d.get_sort_header());
                self.after_change();
                ops::apply_filters(&mut self.wb, si);
                self.focus_grid();
            }
            "dd-all" | "dd-none" => {
                let v = cmd == "dd-all";
                self.dd_checked.iter_mut().for_each(|x| *x = v);
                self.refresh_dd_dialog();
            }
            "dd-header" => self.refresh_dd_dialog(),
            "dd-ok" => {
                st.set_dialog("".into());
                let cols: Vec<u32> = self.dd_checked.iter().enumerate().filter(|(_, c)| **c).map(|(i, _)| self.dd_region.c1 + i as u32).collect();
                if cols.is_empty() {
                    return true;
                }
                self.checkpoint();
                let (removed, kept) = ops::remove_duplicates(&mut self.wb, si, self.dd_region, &cols, d.get_dd_header());
                self.after_change();
                self.message("Remove Duplicates", &format!("{} duplicate values found and removed; {} unique values remain.", removed, kept));
            }
            "tc-update" => self.update_tc_preview(),
            "tc-next" | "tc-back" => {
                let step = (d.get_tc_step() + if cmd == "tc-next" { 1 } else { -1 }).clamp(1, 3);
                d.set_tc_step(step);
                self.update_tc_preview();
            }
            "tc-colfmt" => {
                let f = match d.get_tc_col_fmt() {
                    1 => ops::ColFmt::Text,
                    2 => ops::ColFmt::Date(DATE_ORDERS[d.get_tc_date_order().clamp(0, 5) as usize].to_string()),
                    3 => ops::ColFmt::Skip,
                    _ => ops::ColFmt::General,
                };
                let i = self.tc.sel_col;
                if self.tc.formats.len() <= i {
                    self.tc.formats.resize(i + 1, ops::ColFmt::General);
                }
                self.tc.formats[i] = f;
                self.update_tc_preview();
            }
            "tc-ok" => {
                let sel = self.sel();
                let Some(dest) = tabula::address::parse_a1(d.get_tc_dest().trim().trim_start_matches('=').replace('$', "").as_str()).map(|(c, _, _)| (c.row, c.col)) else {
                    self.message("Convert Text to Columns", "The destination reference isn't valid.");
                    return true;
                };
                let o = self.tc_options();
                st.set_dialog("".into());
                self.tc_pending = Some((sel, o.clone(), dest));
                if ops::tc_conflicts(&self.wb, si, sel, &o, dest) {
                    d.set_msg_title("Tabula".into());
                    d.set_msg_text("There's already data here. Do you want to replace it?".into());
                    d.set_msg_buttons(2);
                    self.confirm = Some("tc".into());
                    self.set_dialog("message");
                } else {
                    self.finish_tc();
                }
            }
            "sheets-ok" => {
                st.set_dialog("".into());
                let i = d.get_sheets_sel().max(0) as usize;
                if let Some(&idx) = self.sheet_list.get(i) {
                    if d.get_sheets_title() == "Unhide" {
                        self.checkpoint();
                        self.wb.sheets[idx].hidden = false;
                    }
                    self.wb.active = idx;
                    let vis = self.visible_sheets();
                    if let Some(p) = vis.iter().position(|x| *x == idx) {
                        if p < self.tab_first || p > self.tab_first + 6 {
                            self.tab_first = p.saturating_sub(2);
                        }
                    }
                }
                self.focus_grid();
            }
            "cf-new" => {
                self.open_cf_dialog(0, 4);
            }
            "cf-delete" => {
                let i = d.get_cf_sel();
                if i >= 0 && (i as usize) < self.wb.sheet().cond_formats.len() {
                    self.checkpoint();
                    self.wb.sheet_mut().cond_formats.remove(i as usize);
                    d.set_cf_sel(-1);
                    self.refresh_cf_rules();
                }
            }
            "cf-ok" => {
                let range = d.get_cf_range().to_string();
                let Some(rg) = parse_range(range.trim().trim_start_matches('=')) else {
                    self.message("Conditional Formatting", "The 'Applies to' range isn't valid.");
                    return true;
                };
                let t = d.get_cf_type();
                let v1 = d.get_cf_v1().to_string();
                let v2 = d.get_cf_v2().to_string();
                let n: u32 = v1.trim().parse().unwrap_or(10);
                let ops_list = ["between", "not between", "=", "<>", ">", "<", ">=", "<="];
                let rule = match t {
                    0 => CfRule::CellIs { op: ops_list[d.get_cf_op().clamp(0, 7) as usize].into(), v1, v2 },
                    1 => CfRule::TextContains(v1),
                    2 => CfRule::BeginsWith(v1),
                    3 => CfRule::EndsWith(v1),
                    4 => CfRule::Duplicate,
                    5 => CfRule::Unique,
                    6 => CfRule::Top { n, percent: false, bottom: false },
                    7 => CfRule::Top { n, percent: false, bottom: true },
                    8 => CfRule::Top { n, percent: true, bottom: false },
                    9 => CfRule::Top { n, percent: true, bottom: true },
                    10 => CfRule::Average { above: true },
                    11 => CfRule::Average { above: false },
                    12 => CfRule::Blanks,
                    13 => CfRule::NoBlanks,
                    14 => CfRule::Errors,
                    15 => CfRule::Formula(if v1.starts_with('=') { v1 } else { format!("={}", v1) }),
                    16 => CfRule::ColorScale2 { min: from_color(d.get_cf_c1()), max: from_color(d.get_cf_c3()) },
                    17 => CfRule::ColorScale3 { min: from_color(d.get_cf_c1()), mid: from_color(d.get_cf_c2()), max: from_color(d.get_cf_c3()) },
                    _ => CfRule::DataBar { color: from_color(d.get_cf_c1()) },
                };
                let format = match d.get_cf_preset() {
                    0 => CfFormat { fill: Some(0xFFC7CE), font_color: Some(0x9C0006), bold: false, italic: false },
                    1 => CfFormat { fill: Some(0xFFEB9C), font_color: Some(0x9C5700), bold: false, italic: false },
                    2 => CfFormat { fill: Some(0xC6EFCE), font_color: Some(0x006100), bold: false, italic: false },
                    3 => CfFormat { fill: Some(0xFFC7CE), font_color: None, bold: false, italic: false },
                    4 => CfFormat { fill: None, font_color: Some(0xC00000), bold: false, italic: false },
                    5 => CfFormat { fill: None, font_color: None, bold: true, italic: false },
                    _ => CfFormat { fill: Some(from_color(d.get_cf_custom())), font_color: None, bold: false, italic: false },
                };
                if let CfRule::Formula(f) = &rule {
                    if tabula::formula::parse(f.trim_start_matches('=')).is_err() {
                        self.message("Conditional Formatting", "There's a problem with this formula.");
                        return true;
                    }
                }
                st.set_dialog("".into());
                self.checkpoint();
                self.wb.sheet_mut().cond_formats.push(CondFormat { range: rg, rule, format, stop_if_true: d.get_cf_stop() });
                self.focus_grid();
            }
            "find-next" => {
                let what = d.get_find_text().to_string();
                if what.is_empty() {
                    return true;
                }
                match ops::find_next(&self.wb, si, self.cursor(), &what, d.get_find_case(), d.get_find_whole(), d.get_find_formulas()) {
                    Some((r, c)) => {
                        self.select_cell(r, c);
                        d.set_find_status(format!("Found in {}", CellRef::new(r, c).to_a1()).into());
                    }
                    None => d.set_find_status("We couldn't find what you were looking for.".into()),
                }
            }
            "replace-one" => {
                let what = d.get_find_text().to_string();
                let with = d.get_replace_text().to_string();
                let (r, c) = self.cursor();
                let input = self.wb.input_text(si, r, c);
                let hit = if d.get_find_case() { input.contains(&what) } else { input.to_lowercase().contains(&what.to_lowercase()) };
                if hit && !what.is_empty() {
                    self.checkpoint();
                    let re = regex::RegexBuilder::new(&regex::escape(&what)).case_insensitive(!d.get_find_case()).build().unwrap();
                    let new = re.replace_all(&input, regex::NoExpand(&with)).to_string();
                    self.wb.set_input(si, r, c, &new);
                    self.after_change();
                }
                return self.dialog_command("find-next");
            }
            "replace-all" => {
                let what = d.get_find_text().to_string();
                if what.is_empty() {
                    return true;
                }
                self.checkpoint();
                let n = ops::replace_all(&mut self.wb, si, &what, &d.get_replace_text(), d.get_find_case());
                self.after_change();
                d.set_find_status(format!("All done. We made {} replacements.", n).into());
            }
            "fn-ok" => {
                let list = d.get_fn_list();
                let i = d.get_fn_sel().max(0) as usize;
                use slint::Model;
                if let Some(f) = list.row_data(i) {
                    st.set_dialog("".into());
                    self.insert_function_text(&f);
                }
            }
            "input-ok" => {
                let purpose = self.input_purpose.clone();
                let text = d.get_input_text().to_string();
                st.set_dialog("".into());
                match purpose.as_str() {
                    "row-height" => {
                        if let Ok(pt) = text.trim().parse::<f32>() {
                            self.checkpoint();
                            let sel = self.sel();
                            let (ur, _) = self.wb.sheet().used_extent();
                            let r2 = if sel.is_full_cols() { ur.max(1) - 1 } else { sel.r2 };
                            let sh = self.wb.sheet_mut();
                            for r in sel.r1..=r2.min(sel.r1 + 100_000) {
                                if pt <= 0.0 {
                                    sh.hidden_rows.insert(r);
                                } else {
                                    sh.row_heights.insert(r, (pt * 4.0 / 3.0).round());
                                }
                            }
                        }
                    }
                    "col-width" | "default-width" => {
                        if let Ok(ch) = text.trim().parse::<f32>() {
                            self.checkpoint();
                            let px = if ch <= 0.0 { 0.0 } else { (ch * 7.0 + 5.0).round() };
                            let sel = self.sel();
                            let sh = self.wb.sheet_mut();
                            let cols: Vec<u32> = if purpose == "default-width" { (0..(sh.used_extent().1 + 50).min(MAX_COLS)).filter(|c| !sh.col_widths.contains_key(c)).collect() } else { (sel.c1..=sel.c2.min(sel.c1 + 16_383)).collect() };
                            for c in cols {
                                if px <= 0.0 {
                                    sh.hidden_cols.insert(c);
                                } else {
                                    sh.col_widths.insert(c, px);
                                }
                            }
                        }
                    }
                    "group" | "ungroup" => {
                        let rows = d.get_input_choice() == 0;
                        let sel = self.sel();
                        self.checkpoint();
                        let (lo, hi) = if rows { (sel.r1, sel.r2) } else { (sel.c1, sel.c2) };
                        ops::group(self.wb.sheet_mut(), rows, lo, hi, purpose == "ungroup");
                    }
                    p if p.starts_with("rename:") => {
                        let i: usize = p[7..].parse().unwrap_or(0);
                        self.rename_sheet(i, &text);
                    }
                    p => {
                        self.object_input(p, &text);
                    }
                }
                self.focus_grid();
            }
            "msg-ok" => {
                st.set_dialog("".into());
                match self.confirm.take().as_deref() {
                    Some("move") => self.finish_move(),
                    Some("tc") => self.finish_tc(),
                    Some(c) if c.starts_with("pivot-replace:") => self.confirm_pivot_replace(c),
                    Some("fd-overwrite") => {
                        if let Some(p) = self.fd_pending_path.take() {
                            self.fd_finish_save(p);
                        }
                    }
                    _ => {}
                }
                self.focus_grid();
            }
            "msg-save" => {
                st.set_dialog("".into());
                if self.save(false) {
                    if let Some(p) = self.pending.take() {
                        self.after_saving(p);
                    }
                } else if st.get_dialog() == "file" {
                    // built-in Save As is open: continue the pending close/exit after it saves
                    self.fd_then_pending = true;
                }
            }
            "msg-nosave" => {
                st.set_dialog("".into());
                if let Some(p) = self.pending.take() {
                    self.wb.dirty = false;
                    self.run_pending(p);
                }
            }
            "msg-cancel" => {
                st.set_dialog("".into());
                if self.confirm.as_deref() == Some("fd-overwrite") {
                    self.fd_pending_path = None;
                    self.fd_cancelled();
                }
                self.pending = None;
                self.confirm = None;
                self.pending_move = None;
                self.tc_pending = None;
            }
            "flt-ok" => {
                st.set_dialog("".into());
                let col = self.filter_col;
                let op_i = d.get_flt_op();
                let val = d.get_flt_value().to_string();
                let ops_list = ["(Custom filter)", "equals", "does not equal", "contains", "does not contain", "begins with", "ends with", "greater than", "greater than or equal to", "less than", "less than or equal to"];
                self.checkpoint();
                let all = self.filter_items.iter().all(|i| i.2);
                let set: std::collections::HashSet<String> = self.filter_items.iter().filter(|i| i.2).map(|i| i.0.clone()).collect();
                if let Some(af) = self.wb.sheet_mut().autofilter.as_mut() {
                    if op_i > 0 && !val.is_empty() {
                        af.filters.insert(col, ColFilter::Custom { op: ops_list[op_i as usize].into(), value: val });
                    } else if all {
                        af.filters.remove(&col);
                    } else {
                        af.filters.insert(col, ColFilter::Values(set));
                    }
                }
                ops::apply_filters(&mut self.wb, si);
                self.focus_grid();
            }
            "flt-clear" => {
                st.set_dialog("".into());
                let col = self.filter_col;
                self.checkpoint();
                if let Some(af) = self.wb.sheet_mut().autofilter.as_mut() {
                    af.filters.remove(&col);
                }
                ops::apply_filters(&mut self.wb, si);
            }
            "flt-sort-az" | "flt-sort-za" => {
                st.set_dialog("".into());
                if let Some(af) = self.wb.sheet().autofilter.clone() {
                    self.checkpoint();
                    let mut rg = af.range;
                    let (ur, _) = self.wb.sheet().used_extent();
                    rg.r2 = rg.r2.max(ur.saturating_sub(1));
                    ops::sort_range(&mut self.wb, si, rg, &[ops::SortKey { col: self.filter_col, ascending: cmd == "flt-sort-az" }], true);
                    self.after_change();
                    ops::apply_filters(&mut self.wb, si);
                }
            }
            _ => return false,
        }
        let _ = Pending::Close;
        true
    }

    pub fn rename_sheet(&mut self, i: usize, new: &str) {
        let new = new.trim();
        let invalid = new.is_empty() || new.len() > 31 || new.contains(['\\', '/', '?', '*', '[', ']', ':']) || new.starts_with('\'') || new.ends_with('\'');
        if invalid {
            self.message("Tabula", "That sheet name isn't valid. Names can't be blank, exceed 31 characters, or contain \\ / ? * [ ] :");
            return;
        }
        if i >= self.wb.sheets.len() {
            return;
        }
        let old = self.wb.sheets[i].name.clone();
        if old == new {
            return;
        }
        if self.wb.sheet_index(new).map(|j| j != i).unwrap_or(false) {
            self.message("Tabula", "That name is already taken. Try a different one.");
            return;
        }
        self.checkpoint();
        self.wb.sheets[i].name = new.to_string();
        self.wb.for_each_ref_mut(|r| {
            if r.sheet.eq_ignore_ascii_case(&old) {
                r.sheet = new.to_string();
            }
            true
        });
        for s in self.wb.sheets.iter_mut() {
            s.cells.for_each_mut(|_, cell| {
                if let Some(f) = &cell.formula {
                    let nf = tabula::formula::refs::rename_sheet(f, &old, new);
                    if nf != *f {
                        cell.ast = tabula::formula::parse(&nf).ok().map(std::sync::Arc::new);
                        cell.formula = Some(nf);
                    }
                }
            });
        }
        self.refresh();
    }

    pub fn goto_ref(&mut self, t: &str) {
        let t = t.trim().trim_start_matches('=');
        let (sheet, rest) = match t.rsplit_once('!') {
            Some((s, r)) => (Some(s.trim_matches('\'').replace("''", "'")), r),
            None => (None, t),
        };
        if let Some(s) = sheet {
            match self.wb.sheet_index(&s) {
                Some(i) => self.wb.active = i,
                None => {
                    self.message("Go To", "Reference isn't valid.");
                    return;
                }
            }
        }
        match parse_range(rest) {
            Some(r) => {
                self.set_selection((r.r1, r.c1), (r.r2, r.c2), (r.r1, r.c1));
                self.ensure_visible(r.r1, r.c1);
            }
            None => self.message("Go To", "Reference isn't valid."),
        }
        self.refresh();
    }
}

fn abs_a1(r: Range) -> String {
    if r.is_full_cols() {
        return format!("${}:${}", col_to_letters(r.c1), col_to_letters(r.c2));
    }
    if r.is_full_rows() {
        return format!("${}:${}", r.r1 + 1, r.r2 + 1);
    }
    let a = format!("${}${}", col_to_letters(r.c1), r.r1 + 1);
    if r.rows() == 1 && r.cols() == 1 {
        return a;
    }
    format!("{}:${}${}", a, col_to_letters(r.c2), r.r2 + 1)
}

/// Map a format code to the Format Cells category and decimal count.
fn classify_format(f: &str) -> (i32, i32) {
    let dec = f.split(';').next().unwrap_or("").split_once('.').map(|(_, d)| d.chars().take_while(|c| *c == '0').count() as i32).unwrap_or(0);
    if f.eq_ignore_ascii_case("general") {
        return (0, 2);
    }
    if f == "@" {
        return (9, 0);
    }
    if tabula::numfmt::is_date_format(f) {
        let l = f.to_lowercase();
        if DATE_TYPES.contains(&f) || l.contains('d') || l.contains('y') {
            return (4, 0);
        }
        return (5, 0);
    }
    if CUSTOM_TYPES.contains(&f) && (f.contains('"') || f.contains("k") || f.contains(",,")) && !f.contains("* ") {
        return (10, dec);
    }
    if f.contains("* ") {
        return (3, dec);
    }
    if f.contains('%') {
        return (6, dec);
    }
    if f.to_uppercase().contains("E+") {
        return (8, dec);
    }
    if f.contains('/') {
        return (7, 0);
    }
    if f.contains('£') || f.contains('$') || f.contains('€') {
        return (2, dec);
    }
    if f.chars().all(|c| "0#,.;_()[]Red- ".contains(c)) {
        return (1, dec);
    }
    (10, dec)
}
