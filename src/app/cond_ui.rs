//! Home > Conditional Formatting: its menu and galleries, the quick rule windows, the rule editor
//! and the rules manager.

use super::dialogs::abs_a1;
use super::{App, from_color, rgb};
use crate::{CePreview, CfgRowVM, CfgVM, CmRowVM, Dlg, IconRowVM, IconVM, State};
use slint::{ComponentHandle, Model, ModelRc, SharedString, VecModel};
use tabula::address::{Range, parse_range};
use tabula::cf_icons;
use tabula::condfmt::{self, CfItem, PERIODS};
use tabula::workbook::*;

/// Excel's data bar colours.
const BARS: [(u32, &str); 6] = [(0x638EC6, "Blue"), (0x63C384, "Green"), (0xFF555A, "Red"), (0xFFB628, "Orange"), (0x008AEF, "Light Blue"), (0xD6007B, "Purple")];

/// Excel's colour scales, from the highest value to the lowest.
const SCALES: [(&str, &[u32]); 12] = [
    ("Green - Yellow - Red Colour Scale", &[0x63BE7B, 0xFFEB84, 0xF8696B]),
    ("Red - Yellow - Green Colour Scale", &[0xF8696B, 0xFFEB84, 0x63BE7B]),
    ("Green - White - Red Colour Scale", &[0x63BE7B, 0xFCFCFF, 0xF8696B]),
    ("Red - White - Green Colour Scale", &[0xF8696B, 0xFCFCFF, 0x63BE7B]),
    ("Blue - White - Red Colour Scale", &[0x5A8AC6, 0xFCFCFF, 0xF8696B]),
    ("Red - White - Blue Colour Scale", &[0xF8696B, 0xFCFCFF, 0x5A8AC6]),
    ("White - Red Colour Scale", &[0xFCFCFF, 0xF8696B]),
    ("Red - White Colour Scale", &[0xF8696B, 0xFCFCFF]),
    ("Green - White Colour Scale", &[0x63BE7B, 0xFCFCFF]),
    ("White - Green Colour Scale", &[0xFCFCFF, 0x63BE7B]),
    ("Green - Yellow Colour Scale", &[0x63BE7B, 0xFFEF9C]),
    ("Yellow - Green Colour Scale", &[0xFFEF9C, 0x63BE7B]),
];

const ICON_SECTIONS: [(&str, &[&str]); 4] = [
    ("Directional", &["3Arrows", "3ArrowsGray", "3Triangles", "4ArrowsGray", "4Arrows", "5ArrowsGray", "5Arrows"]),
    ("Shapes", &["3TrafficLights1", "3TrafficLights2", "3Signs", "4TrafficLights", "4RedToBlack"]),
    ("Indicators", &["3Symbols", "3Symbols2", "3Flags"]),
    ("Ratings", &["3Stars", "4Rating", "5Quarters", "5Rating", "5Boxes"]),
];

const OPS: [&str; 8] = ["between", "not between", "=", "<>", ">", "<", ">=", "<="];

/// The formats offered in the quick windows; the one after them is the person's own.
fn preset(i: i32) -> Option<CfFormat> {
    let f = |fill, ink| CfFormat { fill, font_color: ink, ..Default::default() };
    Some(match i {
        0 => f(Some(0xFFC7CE), Some(0x9C0006)),
        1 => f(Some(0xFFEB9C), Some(0x9C5700)),
        2 => f(Some(0xC6EFCE), Some(0x006100)),
        3 => f(Some(0xFFC7CE), None),
        4 => f(None, Some(0x9C0006)),
        5 => CfFormat { borders: [Border { style: BorderStyle::Thin, color: 0x9C0006 }; 4], ..Default::default() },
        _ => return None,
    })
}

/// What a rule window is for.
#[derive(Clone, Debug, Default)]
pub struct CfEdit {
    /// The rule being changed, in the manager's list.
    pub index: Option<usize>,
    pub from_manager: bool,
    pub format: CfFormat,
    /// The window Format Cells goes back to.
    pub back: &'static str,
}

/// The rules manager's lists, one for each sheet, until OK.
#[derive(Clone, Debug, Default)]
pub struct CfWork {
    pub sheets: Vec<Vec<CfItem>>,
    pub sheet: usize,
    /// The rules of the selection only.
    pub selection: bool,
    /// Which rules are in the window's list.
    pub shown: Vec<usize>,
}

fn list<T: Clone + 'static>(v: Vec<T>) -> ModelRc<T> {
    ModelRc::new(VecModel::from(v))
}

fn icon_vm(set: &str, i: usize) -> IconVM {
    let x = cf_icons::get(set, i);
    IconVM { d: x.under.as_str().into(), c: rgb(x.under_color), d2: x.over.as_str().into(), c2: rgb(x.over_color), set: set.into(), k: i as i32 }
}

/// A set's icons, the highest first, as they're listed.
fn set_vm(set: &str) -> Vec<IconVM> {
    (0..cf_icons::count(set)).rev().map(|i| icon_vm(set, i)).collect()
}

fn format_vm(f: &CfFormat) -> CePreview {
    let edge = f.borders.iter().find(|b| b.style != BorderStyle::None);
    CePreview {
        any: *f != CfFormat::default(),
        fill: f.fill.map_or(slint::Color::from_argb_u8(0, 0, 0, 0), rgb),
        ink: rgb(f.font_color.unwrap_or(0)),
        has_ink: f.font_color.is_some(),
        bold: f.bold,
        italic: f.italic,
        underline: f.underline != Underline::None,
        strike: f.strike,
        edge: edge.map_or(slint::Color::from_argb_u8(0, 0, 0, 0), |b| rgb(b.color)),
        kind: 0,
        ..Default::default()
    }
}

fn item_vm(i: &CfItem) -> CePreview {
    let mut p = format_vm(&i.format);
    match &i.rule {
        CfRule::ColorScale { .. } | CfRule::ColorScale2 { .. } | CfRule::ColorScale3 { .. } => {
            let s = condfmt::scale_stops(&i.rule);
            p.kind = 1;
            p.c1 = rgb(s[0].color);
            p.c2 = rgb(if s.len() > 2 { s[1].color } else { super::settings::mix(s[0].color, s[1].color, 0.5) });
            p.c3 = rgb(s[s.len() - 1].color);
        }
        CfRule::DataBar(b) => {
            p.kind = 2;
            p.c1 = rgb(b.color);
            p.solid = !b.gradient;
        }
        CfRule::IconSet { set, icons, reverse, .. } => {
            p.kind = 3;
            p.icons = match icons {
                Some(v) => list(v.iter().rev().flatten().map(|(s, k)| icon_vm(s, *k as usize)).collect()),
                None => {
                    let mut v = set_vm(set);
                    if *reverse {
                        v.reverse();
                    }
                    list(v)
                }
            };
        }
        _ => {}
    }
    p
}

/// A rule in words.
pub fn describe(r: &CfRule) -> String {
    let sd = |n: u8| format!("{} std dev", n);
    match r {
        CfRule::CellIs { op, v1, v2 } => match op.as_str() {
            "between" => format!("Cell Value between {} and {}", v1, v2),
            "not between" => format!("Cell Value not between {} and {}", v1, v2),
            _ => format!("Cell Value {} {}", op, v1),
        },
        CfRule::TextContains(t) => format!("Cell Value contains '{}'", t),
        CfRule::TextNotContains(t) => format!("Cell Value does not contain '{}'", t),
        CfRule::BeginsWith(t) => format!("Cell Value begins with '{}'", t),
        CfRule::EndsWith(t) => format!("Cell Value ends with '{}'", t),
        CfRule::Date(p) => PERIODS.iter().find(|x| x.0 == p).map_or("Date".into(), |x| format!("Date: {}", x.1)),
        CfRule::Duplicate => "Duplicate Values".into(),
        CfRule::Unique => "Unique Values".into(),
        CfRule::Top { n, percent, bottom } => format!("{} {}{}", if *bottom { "Bottom" } else { "Top" }, n, if *percent { "%" } else { "" }),
        CfRule::Average { above, equal, std } => {
            let side = if *above { "Above" } else { "Below" };
            if *std > 0 { format!("{} {} Average", sd(*std), side) } else if *equal { format!("Equal or {} Average", side) } else { format!("{} Average", side) }
        }
        CfRule::Blanks => "Cell contains a blank value".into(),
        CfRule::NoBlanks => "Cell does not contain a blank value".into(),
        CfRule::Errors => "Cell contains an error".into(),
        CfRule::NoErrors => "Cell does not contain an error".into(),
        CfRule::Formula(f) => format!("Formula: {}", f),
        CfRule::DataBar(_) => "Data Bar".into(),
        CfRule::IconSet { .. } => "Icon Set".into(),
        _ => "Graded Colour Scale".into(),
    }
}

fn ranges_text(v: &[Range]) -> String {
    format!("={}", v.iter().map(|r| abs_a1(*r).trim_start_matches('=').to_string()).collect::<Vec<_>>().join(","))
}

fn read_ranges(s: &str) -> Option<Vec<Range>> {
    let v: Option<Vec<Range>> = s.trim().trim_start_matches('=').split([',', ';', ' ']).filter(|t| !t.trim().is_empty()).map(|t| parse_range(t.rsplit('!').next().unwrap_or(t).trim())).collect();
    v.filter(|v| !v.is_empty())
}

/// The kinds a point can be, in the order each list has them.
const LOW: [CfKind; 5] = [CfKind::Min, CfKind::Number, CfKind::Percent, CfKind::Formula, CfKind::Percentile];
const MID: [CfKind; 4] = [CfKind::Number, CfKind::Percent, CfKind::Formula, CfKind::Percentile];
const HIGH: [CfKind; 5] = [CfKind::Max, CfKind::Number, CfKind::Percent, CfKind::Formula, CfKind::Percentile];
const BAR_LOW: [CfKind; 6] = [CfKind::Auto, CfKind::Min, CfKind::Number, CfKind::Percent, CfKind::Formula, CfKind::Percentile];
const BAR_HIGH: [CfKind; 6] = [CfKind::Auto, CfKind::Max, CfKind::Number, CfKind::Percent, CfKind::Formula, CfKind::Percentile];

fn at(list: &[CfKind], k: CfKind) -> i32 {
    list.iter().position(|x| *x == k).unwrap_or(0) as i32
}

fn shown_value(s: &CfStop) -> SharedString {
    if s.kind == CfKind::Formula { format!("={}", s.value.trim_start_matches('=')).into() } else { s.value.clone().into() }
}

/// A point from the window, or what's wrong with it.
fn point(kinds: &[CfKind], i: i32, v: &str, color: u32) -> Result<CfStop, String> {
    let mut kind = kinds.get(i.max(0) as usize).copied().unwrap_or(CfKind::Number);
    let v = v.trim();
    let value = match kind {
        CfKind::Min | CfKind::Max | CfKind::Auto => String::new(),
        _ if v.is_empty() => return Err("Type a value for each point of the rule.".into()),
        _ if kind == CfKind::Formula || v.starts_with('=') => {
            let f = v.trim_start_matches('=');
            if tabula::formula::parse(f).is_err() {
                return Err(format!("There's a problem with this formula: {}", v));
            }
            if kind == CfKind::Number {
                kind = CfKind::Formula;
            }
            f.to_string()
        }
        _ => match v.trim_end_matches('%').trim().parse::<f64>() {
            Ok(n) if kind == CfKind::Number || (0.0..=100.0).contains(&n) => v.trim_end_matches('%').trim().to_string(),
            Ok(_) => return Err("Percentages and percentiles go from 0 to 100.".into()),
            Err(_) => return Err(format!("\"{}\" isn't a number. To use a cell or a formula, start with =.", v)),
        },
    };
    Ok(CfStop { kind, value, color, at_least: true })
}

/// The points an icon set starts with: even shares, as in Excel.
fn even_stops(n: usize) -> Vec<CfStop> {
    (0..n).map(|i| CfStop { kind: CfKind::Percent, value: ((i as f64 * 100.0 / n as f64).round() as i64).to_string(), color: 0, at_least: true }).collect()
}

impl App {
    /// The menu's galleries, which open beside it.
    pub fn cond_gallery(&self, kind: &str) -> Option<Vec<CfgRowVM>> {
        let row = |title: &str, items: Vec<CfgVM>| CfgRowVM { title: title.into(), items: list(items) };
        Some(match kind {
            "cf-bars" => ["Gradient Fill", "Solid Fill"]
                .iter()
                .enumerate()
                .flat_map(|(s, title)| {
                    let v: Vec<CfgVM> = BARS.iter().map(|(c, n)| CfgVM { cmd: format!("cf-bar:{:06X}:{}", c, s).into(), tip: format!("{} Data Bar", n).into(), kind: 0, c1: rgb(*c), solid: s == 1, ..Default::default() }).collect();
                    vec![row(title, v[..3].to_vec()), row("", v[3..].to_vec())]
                })
                .collect(),
            "cf-scales" => SCALES
                .chunks(4)
                .map(|k| {
                    row(
                        "",
                        k.iter()
                            .map(|(n, c)| {
                                let mid = if c.len() == 3 { c[1] } else { super::settings::mix(c[0], c[1], 0.5) };
                                CfgVM { cmd: format!("cf-scale:{}", c.iter().rev().map(|c| format!("{:06X}", c)).collect::<Vec<_>>().join(":")).into(), tip: (*n).into(), kind: 1, c1: rgb(c[0]), c2: rgb(mid), c3: rgb(c[c.len() - 1]), ..Default::default() }
                            })
                            .collect(),
                    )
                })
                .collect(),
            "cf-icons" => ICON_SECTIONS
                .iter()
                .flat_map(|(t, sets)| {
                    sets.chunks(2).enumerate().map(|(i, two)| {
                        row(if i == 0 { t } else { "" }, two.iter().map(|s| CfgVM { cmd: format!("cf-icons:{}", s).into(), tip: cf_icons::SETS.iter().find(|x| x.0 == *s).map_or("", |x| x.1).into(), kind: 2, icons: list(set_vm(s)), ..Default::default() }).collect())
                    })
                })
                .collect(),
            _ => return None,
        })
    }

    /// The cells a new rule is for: the selection, whatever it is.
    fn cond_ranges(&self) -> Vec<Range> {
        let mut v = self.sel_areas();
        v.dedup();
        v
    }

    /// Puts a rule on the sheet, ahead of those there already.
    fn add_rule(&mut self, item: CfItem) {
        self.checkpoint();
        let sh = self.wb.sheet_mut();
        let new = condfmt::from_items(&[item]);
        sh.cond_formats.splice(0..0, new);
    }

    fn quick(&mut self, title: &str, text: &str, mode: i32, v1: &str) {
        let ui = self.ui();
        let d = ui.global::<Dlg>();
        d.set_cq_title(title.into());
        d.set_cq_text(text.into());
        d.set_cq_mode(mode);
        d.set_cq_v1(v1.into());
        d.set_cq_v2("".into());
        d.set_cq_pick(if mode == 2 { 0 } else { d.get_cq_pick().clamp(0, 1) });
        d.set_cq_preset(0);
        d.set_cq_error("".into());
        self.cf_edit = CfEdit { back: "cond-quick", ..Default::default() };
        self.show_cond_format();
        self.set_dialog("cond-quick");
    }

    /// The format's sample in whichever window is open.
    fn show_cond_format(&self) {
        let ui = self.ui();
        let d = ui.global::<Dlg>();
        let f = if self.cf_edit.back == "cond-quick" { preset(d.get_cq_preset()).unwrap_or_else(|| self.cf_edit.format.clone()) } else { self.cf_edit.format.clone() };
        d.set_ce_format(format_vm(&f));
    }

    /// The rule window, for a new rule or to change one.
    fn open_rule(&mut self, item: CfItem, index: Option<usize>, from_manager: bool) {
        let ui = self.ui();
        let d = ui.global::<Dlg>();
        self.cf_edit = CfEdit { index, from_manager, format: item.format.clone(), back: "cond-format" };
        d.set_ce_new(index.is_none());
        d.set_ce_error("".into());
        d.set_ce_range(ranges_text(&item.ranges).into());
        d.set_ce_stop(item.stop_if_true);
        d.set_ce_pick_row(-1);
        // every part starts as Excel's does
        d.set_ce_what(0);
        d.set_ce_op(0);
        d.set_ce_textop(0);
        d.set_ce_period(0);
        d.set_ce_v1("".into());
        d.set_ce_v2("".into());
        d.set_ce_bottom(0);
        d.set_ce_n("10".into());
        d.set_ce_percent(false);
        d.set_ce_avg(0);
        d.set_ce_unique(0);
        d.set_ce_formula("".into());
        self.set_scale(&condfmt::scale_stops(&CfRule::ColorScale3 { min: 0xF8696B, mid: 0xFFEB84, max: 0x63BE7B }));
        self.set_bar(&DataBar::solid(0x638EC6));
        self.set_icons("3TrafficLights1", &even_stops(3), &None);
        d.set_ce_icon_only(false);
        d.set_ce_style(0);
        let kind = match &item.rule {
            CfRule::ColorScale { .. } | CfRule::ColorScale2 { .. } | CfRule::ColorScale3 { .. } => {
                let s = condfmt::scale_stops(&item.rule);
                self.set_scale(&s);
                d.set_ce_style(if s.len() > 2 { 1 } else { 0 });
                0
            }
            CfRule::DataBar(b) => {
                self.set_bar(b);
                d.set_ce_style(2);
                0
            }
            CfRule::IconSet { set, stops, reverse, show_value, icons } => {
                let own = || (0..stops.len()).map(|i| Some((set.clone(), i as u8))).collect();
                let icons = if *reverse { Some(icons.clone().unwrap_or_else(own).into_iter().rev().collect()) } else { icons.clone() };
                self.set_icons(set, stops, &icons);
                d.set_ce_icon_only(!show_value);
                d.set_ce_style(3);
                0
            }
            CfRule::CellIs { op, v1, v2 } => {
                d.set_ce_op(OPS.iter().position(|o| o == op).unwrap_or(0) as i32);
                d.set_ce_v1(v1.into());
                d.set_ce_v2(v2.into());
                1
            }
            CfRule::TextContains(t) | CfRule::TextNotContains(t) | CfRule::BeginsWith(t) | CfRule::EndsWith(t) => {
                d.set_ce_what(1);
                d.set_ce_v1(t.into());
                d.set_ce_textop(match &item.rule {
                    CfRule::TextContains(_) => 0,
                    CfRule::TextNotContains(_) => 1,
                    CfRule::BeginsWith(_) => 2,
                    _ => 3,
                });
                1
            }
            CfRule::Date(p) => {
                d.set_ce_what(2);
                d.set_ce_period(PERIODS.iter().position(|x| x.0 == p).unwrap_or(0) as i32);
                1
            }
            CfRule::Blanks | CfRule::NoBlanks | CfRule::Errors | CfRule::NoErrors => {
                d.set_ce_what(match item.rule {
                    CfRule::Blanks => 3,
                    CfRule::NoBlanks => 4,
                    CfRule::Errors => 5,
                    _ => 6,
                });
                1
            }
            CfRule::Top { n, percent, bottom } => {
                d.set_ce_bottom(*bottom as i32);
                d.set_ce_n(n.to_string().into());
                d.set_ce_percent(*percent);
                2
            }
            CfRule::Average { above, equal, std } => {
                d.set_ce_avg(if *std > 0 { 2 + *std as i32 * 2 } else { *equal as i32 * 2 } + !*above as i32);
                3
            }
            CfRule::Duplicate | CfRule::Unique => {
                d.set_ce_unique((item.rule == CfRule::Unique) as i32);
                4
            }
            CfRule::Formula(f) => {
                d.set_ce_formula(if f.starts_with('=') { f.into() } else { format!("={}", f).into() });
                5
            }
        };
        d.set_ce_kind(kind);
        d.set_ce_periods(list(PERIODS.iter().map(|p| SharedString::from(p.1)).collect()));
        d.set_ce_sets(list(cf_icons::SETS.iter().map(|s| SharedString::from(s.1)).collect()));
        d.set_ce_all_icons(list(cf_icons::SETS.iter().map(|s| list((0..cf_icons::count(s.0)).rev().map(|i| icon_vm(s.0, i)).collect::<Vec<_>>())).collect()));
        self.show_cond_format();
        self.set_dialog("cond-format");
    }

    fn set_scale(&self, s: &[CfStop]) {
        let ui = self.ui();
        let d = ui.global::<Dlg>();
        let (a, z) = (&s[0], &s[s.len() - 1]);
        d.set_ce_min_type(at(&LOW, a.kind));
        d.set_ce_min_val(shown_value(a));
        d.set_ce_c1(rgb(a.color));
        d.set_ce_max_type(at(&HIGH, z.kind));
        d.set_ce_max_val(shown_value(z));
        d.set_ce_c3(rgb(z.color));
        if s.len() > 2 {
            d.set_ce_mid_type(at(&MID, s[1].kind));
            d.set_ce_mid_val(shown_value(&s[1]));
            d.set_ce_c2(rgb(s[1].color));
        } else {
            d.set_ce_mid_type(3);
            d.set_ce_mid_val("50".into());
            d.set_ce_c2(rgb(0xFFEB84));
        }
    }

    fn set_bar(&self, b: &DataBar) {
        let ui = self.ui();
        let d = ui.global::<Dlg>();
        d.set_cb_min_type(at(&BAR_LOW, b.min.kind));
        d.set_cb_min_val(shown_value(&b.min));
        d.set_cb_max_type(at(&BAR_HIGH, b.max.kind));
        d.set_cb_max_val(shown_value(&b.max));
        d.set_cb_only(!b.show_value);
        d.set_cb_fill(b.gradient as i32);
        d.set_cb_color(rgb(b.color));
        d.set_cb_border(b.border.is_some() as i32);
        d.set_cb_border_color(rgb(b.border.unwrap_or(b.color)));
        d.set_cb_neg_same(b.neg_color.is_none());
        d.set_cb_neg_color(rgb(b.neg_color.unwrap_or(0xFF0000)));
        d.set_cb_neg_border_same(b.border.is_some() && b.neg_border.is_none());
        d.set_cb_neg_border_color(rgb(b.neg_border.unwrap_or(0xFF0000)));
        d.set_cb_axis(b.axis as i32);
        d.set_cb_axis_color(rgb(b.axis_color));
        d.set_cb_direction(b.direction as i32);
    }

    /// The icons' rows, the highest first.
    fn set_icons(&self, set: &str, stops: &[CfStop], icons: &Option<Vec<Option<(String, u8)>>>) {
        let ui = self.ui();
        let d = ui.global::<Dlg>();
        d.set_ce_set(cf_icons::SETS.iter().position(|s| s.0 == set).unwrap_or(0) as i32);
        let n = stops.len();
        let rows: Vec<IconRowVM> = (0..n)
            .rev()
            .map(|i| {
                let own = icons.as_ref().and_then(|v| v.get(i).cloned());
                let (icon, none) = match own {
                    Some(None) => (IconVM::default(), true),
                    Some(Some((s, k))) => (icon_vm(&s, k as usize), false),
                    None => (icon_vm(set, i), false),
                };
                IconRowVM { icon, none, op: !stops[i].at_least as i32, value: shown_value(&stops[i]), kind: at(&MID, stops[i].kind), last: i == 0 }
            })
            .collect();
        d.set_ce_icons(list(rows));
    }

    /// The rule the window describes, or what's wrong with it.
    fn read_rule(&self) -> Result<CfRule, String> {
        let ui = self.ui();
        let d = ui.global::<Dlg>();
        let (v1, v2) = (d.get_ce_v1().trim().to_string(), d.get_ce_v2().trim().to_string());
        let good = |v: &str| if v.starts_with('=') && tabula::formula::parse(&v[1..]).is_err() { Err(format!("There's a problem with this formula: {}", v)) } else { Ok(()) };
        Ok(match d.get_ce_kind() {
            0 => match d.get_ce_style() {
                s @ (0 | 1) => {
                    let mut v = vec![point(&LOW, d.get_ce_min_type(), &d.get_ce_min_val(), from_color(d.get_ce_c1()))?];
                    if s == 1 {
                        v.push(point(&MID, d.get_ce_mid_type(), &d.get_ce_mid_val(), from_color(d.get_ce_c2()))?);
                    }
                    v.push(point(&HIGH, d.get_ce_max_type(), &d.get_ce_max_val(), from_color(d.get_ce_c3()))?);
                    condfmt::scale_rule(v).ok_or("The rule needs two or three points.")?
                }
                2 => {
                    let color = from_color(d.get_cb_color());
                    let border = (d.get_cb_border() == 1).then(|| from_color(d.get_cb_border_color()));
                    CfRule::DataBar(Box::new(DataBar {
                        color,
                        gradient: d.get_cb_fill() == 1,
                        border,
                        neg_color: (!d.get_cb_neg_same()).then(|| from_color(d.get_cb_neg_color())),
                        neg_border: (border.is_some() && !d.get_cb_neg_border_same()).then(|| from_color(d.get_cb_neg_border_color())),
                        show_value: !d.get_cb_only(),
                        min: point(&BAR_LOW, d.get_cb_min_type(), &d.get_cb_min_val(), 0)?,
                        max: point(&BAR_HIGH, d.get_cb_max_type(), &d.get_cb_max_val(), 0)?,
                        direction: d.get_cb_direction().clamp(0, 2) as u8,
                        axis: d.get_cb_axis().clamp(0, 2) as u8,
                        axis_color: from_color(d.get_cb_axis_color()),
                    }))
                }
                _ => {
                    let rows: Vec<IconRowVM> = d.get_ce_icons().iter().collect();
                    let set = cf_icons::SETS[d.get_ce_set().clamp(0, 19) as usize].0;
                    let (mut stops, mut icons) = (vec![], vec![]);
                    for r in rows.iter().rev() {
                        stops.push(if r.last { CfStop { kind: CfKind::Percent, value: "0".into(), color: 0, at_least: true } } else { CfStop { at_least: r.op == 0, ..point(&MID, r.kind, &r.value, 0)? } });
                        icons.push((!r.none).then(|| (r.icon.set.to_string(), r.icon.k as u8)));
                    }
                    let n = icons.len();
                    let is = |at: &dyn Fn(usize) -> usize| icons.iter().enumerate().all(|(i, x)| x.as_ref().is_some_and(|(s, k)| s == set && *k as usize == at(i)));
                    let reverse = is(&|i| n - 1 - i);
                    let plain = reverse || is(&|i| i);
                    CfRule::IconSet { set: set.into(), stops, reverse, show_value: !d.get_ce_icon_only(), icons: (!plain).then_some(icons) }
                }
            },
            1 => match d.get_ce_what() {
                0 => {
                    let op = OPS[d.get_ce_op().clamp(0, 7) as usize];
                    if v1.is_empty() || (op.contains("between") && v2.is_empty()) {
                        return Err("Type a value to compare the cells with.".into());
                    }
                    good(&v1)?;
                    good(&v2)?;
                    CfRule::CellIs { op: op.into(), v1, v2: if op.contains("between") { v2 } else { String::new() } }
                }
                1 => {
                    if v1.is_empty() {
                        return Err("Type the text to look for.".into());
                    }
                    good(&v1)?;
                    [CfRule::TextContains, CfRule::TextNotContains, CfRule::BeginsWith, CfRule::EndsWith][d.get_ce_textop().clamp(0, 3) as usize](v1)
                }
                2 => CfRule::Date(PERIODS[d.get_ce_period().clamp(0, 9) as usize].0.into()),
                3 => CfRule::Blanks,
                4 => CfRule::NoBlanks,
                5 => CfRule::Errors,
                _ => CfRule::NoErrors,
            },
            2 => {
                let n: u32 = d.get_ce_n().trim().parse().ok().filter(|n| (1..=1000).contains(n)).ok_or("Type a whole number from 1 to 1000.")?;
                if d.get_ce_percent() && n > 100 {
                    return Err("A percentage can't be more than 100.".into());
                }
                CfRule::Top { n, percent: d.get_ce_percent(), bottom: d.get_ce_bottom() == 1 }
            }
            3 => {
                let i = d.get_ce_avg().clamp(0, 9);
                CfRule::Average { above: i % 2 == 0, equal: i == 2 || i == 3, std: if i >= 4 { (i / 2 - 1) as u8 } else { 0 } }
            }
            4 => if d.get_ce_unique() == 0 { CfRule::Duplicate } else { CfRule::Unique },
            _ => {
                let f = d.get_ce_formula().trim().trim_start_matches('=').to_string();
                if f.is_empty() {
                    return Err("Type a formula that's true for the cells to format.".into());
                }
                good(&format!("={}", f))?;
                CfRule::Formula(format!("={}", f))
            }
        })
    }

    pub fn show_manager(&mut self) {
        let sel = self.sel_areas();
        let ui = self.ui();
        let d = ui.global::<Dlg>();
        let w = &mut self.cf_work;
        let (si, only) = (w.sheet, w.selection);
        w.shown = w.sheets[si].iter().enumerate().filter(|(_, i)| !only || i.ranges.iter().any(|r| sel.iter().any(|s| s.intersect(r).is_some()))).map(|x| x.0).collect();
        let rows: Vec<CmRowVM> = w.shown.iter().map(|i| &w.sheets[si][*i]).map(|i| CmRowVM { text: describe(&i.rule).into(), range: ranges_text(&i.ranges).into(), stop: i.stop_if_true, can_stop: item_vm(i).kind == 0, look: item_vm(i) }).collect();
        d.set_cm_sel(d.get_cm_sel().max(0).min(rows.len() as i32 - 1));
        d.set_cm_rows(list(rows));
        self.set_dialog("cond-manage");
    }

    fn apply_work(&mut self) {
        let changed: Vec<usize> = (0..self.wb.sheets.len().min(self.cf_work.sheets.len())).filter(|i| condfmt::items(&self.wb.sheets[*i].cond_formats) != self.cf_work.sheets[*i]).collect();
        if !changed.is_empty() {
            self.checkpoint();
            for i in changed {
                self.wb.sheets[i].cond_formats = condfmt::from_items(&self.cf_work.sheets[i]);
            }
        }
    }

    /// The manager's row whose range has been typed.
    pub fn cond_range(&mut self, i: i32, text: &str) {
        let w = &mut self.cf_work;
        if let (Some(k), Some(r)) = (w.shown.get(i.max(0) as usize).copied(), read_ranges(text)) {
            w.sheets[w.sheet][k].ranges = r;
        }
    }

    pub fn cond_stop(&mut self, i: i32, on: bool) {
        let w = &mut self.cf_work;
        if let Some(k) = w.shown.get(i.max(0) as usize).copied() {
            w.sheets[w.sheet][k].stop_if_true = on;
        }
    }

    /// Format Cells opened for a rule's format: what it starts from.
    pub fn cond_style(&self) -> Style {
        let f = &self.cf_edit.format;
        let mut s = self.wb.style(0).clone();
        (s.fill, s.font_color, s.bold, s.italic, s.strike, s.underline) = (f.fill, f.font_color, f.bold, f.italic, f.strike, f.underline);
        if let Some(n) = &f.num_fmt {
            s.num_fmt = n.clone();
        }
        [s.left, s.right, s.top, s.bottom] = f.borders;
        s
    }

    /// And what it leaves behind.
    pub fn cond_styled(&mut self, s: &Style) {
        self.cf_edit.format = CfFormat { fill: s.fill, font_color: s.font_color, bold: s.bold, italic: s.italic, strike: s.strike, underline: s.underline, num_fmt: Some(s.num_fmt.clone()).filter(|n| n != "General"), borders: [s.left, s.right, s.top, s.bottom] };
    }

    pub fn back_to_rule(&mut self) {
        self.show_cond_format();
        self.set_dialog(self.cf_edit.back);
    }

    pub fn cond_command(&mut self, cmd: &str) -> bool {
        let ui = self.ui();
        let d = ui.global::<Dlg>();
        let st = ui.global::<State>();
        let hex = |s: &str| u32::from_str_radix(s, 16).unwrap_or(0);
        let plain = |ranges, rule| CfItem { ranges, rule, format: CfFormat::default(), stop_if_true: false };
        if let Some(x) = cmd.strip_prefix("cf-bar:") {
            let (c, solid) = x.split_once(':').unwrap_or((x, "0"));
            let b = if solid == "1" { DataBar::solid(hex(c)) } else { DataBar::new(hex(c)) };
            self.add_rule(plain(self.cond_ranges(), CfRule::DataBar(Box::new(b))));
            return true;
        }
        if let Some(x) = cmd.strip_prefix("cf-scale:") {
            let c: Vec<u32> = x.split(':').map(hex).collect();
            let rule = if c.len() == 3 { CfRule::ColorScale3 { min: c[0], mid: c[1], max: c[2] } } else { CfRule::ColorScale2 { min: c[0], max: c[c.len() - 1] } };
            self.add_rule(plain(self.cond_ranges(), rule));
            return true;
        }
        if let Some(s) = cmd.strip_prefix("cf-icons:") {
            self.add_rule(plain(self.cond_ranges(), CfRule::IconSet { set: s.into(), stops: even_stops(cf_icons::count(s)), reverse: false, show_value: true, icons: None }));
            return true;
        }
        if let Some(x) = cmd.strip_prefix("ce-icon:") {
            let i = d.get_ce_pick_row();
            let m = d.get_ce_icons();
            if let Some(mut r) = m.row_data(i.max(0) as usize) {
                match x.split_once(':') {
                    Some((s, k)) => (r.icon, r.none) = (icon_vm(s, k.parse().unwrap_or(0)), false),
                    None => r.none = true,
                }
                m.set_row_data(i as usize, r);
            }
            d.set_ce_pick_row(-1);
            return true;
        }
        if let Some(x) = cmd.strip_prefix("cfq:") {
            // half way between the lowest and highest, as Excel offers
            let sh = self.wb.sheet();
            let used = sh.used_extent();
            let nums: Vec<f64> = self.cond_ranges().iter().flat_map(|r| (r.r1..=r.r2.min(used.0)).flat_map(move |a| (r.c1..=r.c2.min(used.1)).map(move |b| (a, b)))).take(200_000).filter_map(|(a, b)| sh.value_ref(a, b).and_then(|v| v.as_number_opt())).collect();
            let (lo, hi) = nums.iter().fold((f64::INFINITY, f64::NEG_INFINITY), |a, n| (a.0.min(*n), a.1.max(*n)));
            let mid = if nums.is_empty() { String::new() } else { tabula::value::Value::Number(((lo + hi) / 2.0 * 100.0).round() / 100.0).to_text().unwrap_or_default() };
            self.cf_quick = x.to_string();
            match x {
                ">" => self.quick("Greater Than", "Format cells that are GREATER THAN:", 0, &mid),
                "<" => self.quick("Less Than", "Format cells that are LESS THAN:", 0, &mid),
                "=" => self.quick("Equal To", "Format cells that are EQUAL TO:", 0, &mid),
                "between" => self.quick("Between", "Format cells that are BETWEEN:", 1, ""),
                "text" => self.quick("Text That Contains", "Format cells that contain the text:", 0, ""),
                "date" => self.quick("A Date Occurring", "Format cells that contain a date occurring:", 2, ""),
                "dup" => self.quick("Duplicate Values", "Format cells that contain:", 3, ""),
                "top" => self.quick("Top 10 Items", "Format cells that rank in the TOP:", 4, "10"),
                "top%" => self.quick("Top 10%", "Format cells that rank in the TOP:", 5, "10"),
                "bottom" => self.quick("Bottom 10 Items", "Format cells that rank in the BOTTOM:", 4, "10"),
                "bottom%" => self.quick("Bottom 10%", "Format cells that rank in the BOTTOM:", 5, "10"),
                "above" => self.quick("Above Average", "Format cells that are ABOVE AVERAGE", 6, ""),
                _ => self.quick("Below Average", "Format cells that are BELOW AVERAGE", 6, ""),
            }
            return true;
        }
        match cmd {
            "cq-preset" => self.show_cond_format(),
            "cq-format" | "ce-format" => {
                if cmd == "cq-format" {
                    if let Some(f) = preset(d.get_cq_preset()) {
                        self.cf_edit.format = f;
                    }
                    d.set_cq_preset(6);
                }
                self.fc_for_rule = true;
                self.open_format_cells(Some(if self.cf_edit.back == "cond-quick" { 4 } else { 2 }));
            }
            "cq-ok" => {
                let (v1, v2) = (d.get_cq_v1().trim().to_string(), d.get_cq_v2().trim().to_string());
                let bad = |v: &str| v.is_empty() || (v.starts_with('=') && tabula::formula::parse(&v[1..]).is_err());
                let mode = d.get_cq_mode();
                if (mode <= 1 && bad(&v1)) || (mode == 1 && bad(&v2)) {
                    d.set_cq_error("Type a value, or a formula that starts with =.".into());
                    return true;
                }
                let n = v1.parse::<u32>().ok().filter(|n| *n >= 1 && *n <= if mode == 5 { 100 } else { 1000 });
                if (mode == 4 || mode == 5) && n.is_none() {
                    d.set_cq_error(if mode == 5 { "Type a whole number from 1 to 100." } else { "Type a whole number from 1 to 1000." }.into());
                    return true;
                }
                let n = n.unwrap_or(10);
                let what = self.cf_quick.clone();
                let rule = match what.as_str() {
                    op @ (">" | "<" | "=" | "between") => CfRule::CellIs { op: op.into(), v1, v2 },
                    "text" => CfRule::TextContains(v1),
                    "date" => CfRule::Date(PERIODS[d.get_cq_pick().clamp(0, 9) as usize].0.into()),
                    "dup" => if d.get_cq_pick() == 0 { CfRule::Duplicate } else { CfRule::Unique },
                    "above" | "below" => CfRule::Average { above: what == "above", equal: false, std: 0 },
                    t => CfRule::Top { n, percent: t.ends_with('%'), bottom: t.starts_with("bottom") },
                };
                let format = preset(d.get_cq_preset()).unwrap_or_else(|| self.cf_edit.format.clone());
                st.set_dialog("".into());
                self.add_rule(CfItem { ranges: self.cond_ranges(), rule, format, stop_if_true: false });
                self.focus_grid();
            }
            "cf-new" => {
                let i = plain(self.cond_ranges(), CfRule::ColorScale2 { min: 0xF8696B, max: 0xFFEF9C });
                self.open_rule(i, None, false);
            }
            "cf-contain-more" => {
                let i = plain(self.cond_ranges(), CfRule::CellIs { op: "between".into(), v1: String::new(), v2: String::new() });
                self.open_rule(i, None, false);
            }
            "cf-top-more" => {
                let i = plain(self.cond_ranges(), CfRule::Top { n: 10, percent: false, bottom: false });
                self.open_rule(i, None, false);
            }
            "cf-scale-more" => {
                let i = plain(self.cond_ranges(), CfRule::ColorScale3 { min: 0xF8696B, mid: 0xFFEB84, max: 0x63BE7B });
                self.open_rule(i, None, false);
            }
            "cf-bar-more" => {
                let i = plain(self.cond_ranges(), CfRule::DataBar(Box::new(DataBar::solid(0x638EC6))));
                self.open_rule(i, None, false);
            }
            "cf-icon-more" => {
                let i = plain(self.cond_ranges(), CfRule::IconSet { set: "3TrafficLights1".into(), stops: even_stops(3), reverse: false, show_value: true, icons: None });
                self.open_rule(i, None, false);
            }
            "ce-set" => {
                let s = cf_icons::SETS[d.get_ce_set().clamp(0, 19) as usize].0;
                self.set_icons(s, &even_stops(cf_icons::count(s)), &None);
            }
            "ce-reverse" => {
                // the icons change places, the values stay
                let m = d.get_ce_icons();
                let mut v: Vec<IconRowVM> = m.iter().collect();
                let icons: Vec<(IconVM, bool)> = v.iter().rev().map(|r| (r.icon.clone(), r.none)).collect();
                for (r, i) in v.iter_mut().zip(icons) {
                    (r.icon, r.none) = i;
                }
                d.set_ce_icons(list(v));
            }
            "ce-cancel" => {
                st.set_dialog("".into());
                if self.cf_edit.from_manager { self.show_manager() } else { self.focus_grid() }
            }
            "ce-ok" => {
                let rule = match self.read_rule() {
                    Ok(r) => r,
                    Err(e) => {
                        d.set_ce_error(e.into());
                        return true;
                    }
                };
                let Some(ranges) = read_ranges(&d.get_ce_range()) else {
                    d.set_ce_error("The 'Applies to' range isn't valid.".into());
                    return true;
                };
                let format = if d.get_ce_kind() == 0 { CfFormat::default() } else { self.cf_edit.format.clone() };
                let item = CfItem { ranges, rule, format, stop_if_true: d.get_ce_stop() && d.get_ce_kind() != 0 };
                st.set_dialog("".into());
                if self.cf_edit.from_manager {
                    let w = &mut self.cf_work;
                    match self.cf_edit.index {
                        Some(i) => w.sheets[w.sheet][i] = item,
                        None => {
                            w.sheets[w.sheet].insert(0, item);
                            d.set_cm_sel(0);
                        }
                    }
                    self.show_manager();
                } else {
                    self.add_rule(item);
                    self.focus_grid();
                }
            }
            "cf-manage" => {
                self.cf_work = CfWork { sheets: self.wb.sheets.iter().map(|s| condfmt::items(&s.cond_formats)).collect(), sheet: self.wb.active, selection: true, shown: vec![] };
                let mut names = vec![SharedString::from("Current Selection"), "This Worksheet".into()];
                names.extend(self.wb.sheets.iter().enumerate().filter(|(i, _)| *i != self.wb.active).map(|(_, s)| SharedString::from(format!("Sheet: {}", s.name))));
                d.set_cm_scopes(list(names));
                d.set_cm_sel(0);
                // nothing in the selection: what the sheet has
                self.show_manager();
                let only = !self.cf_work.shown.is_empty();
                self.cf_work.selection = only;
                d.set_cm_scope(!only as i32);
                self.show_manager();
            }
            "cm-scope" => {
                let i = d.get_cm_scope();
                let others: Vec<usize> = (0..self.wb.sheets.len()).filter(|k| *k != self.wb.active).collect();
                self.cf_work.selection = i == 0;
                self.cf_work.sheet = if i <= 1 { self.wb.active } else { others.get(i as usize - 2).copied().unwrap_or(self.wb.active) };
                d.set_cm_sel(0);
                self.show_manager();
            }
            "cm-new" => {
                let i = plain(self.cond_ranges(), CfRule::ColorScale2 { min: 0xF8696B, max: 0xFFEF9C });
                self.open_rule(i, None, true);
            }
            "cm-edit" | "cm-duplicate" | "cm-delete" | "cm-up" | "cm-down" => {
                let s = d.get_cm_sel().max(0) as usize;
                let w = &mut self.cf_work;
                let Some(k) = w.shown.get(s).copied() else { return true };
                let l = &mut w.sheets[w.sheet];
                match cmd {
                    "cm-edit" => {
                        let i = l[k].clone();
                        self.open_rule(i, Some(k), true);
                        return true;
                    }
                    "cm-duplicate" => {
                        let c = l[k].clone();
                        l.insert(k + 1, c);
                    }
                    "cm-delete" => {
                        l.remove(k);
                    }
                    "cm-up" if s > 0 => {
                        l.swap(w.shown[s - 1], k);
                        d.set_cm_sel(s as i32 - 1);
                    }
                    "cm-down" if s + 1 < w.shown.len() => {
                        l.swap(k, w.shown[s + 1]);
                        d.set_cm_sel(s as i32 + 1);
                    }
                    _ => {}
                }
                self.show_manager();
            }
            "cm-apply" => {
                self.apply_work();
            }
            "cm-ok" => {
                self.apply_work();
                st.set_dialog("".into());
                self.focus_grid();
            }
            "cf-clear-sel" => {
                self.checkpoint();
                for r in self.sel_areas() {
                    tabula::carry::drop_conds(self.wb.sheet_mut(), r);
                }
            }
            "cf-clear-sheet" => {
                self.checkpoint();
                self.wb.sheet_mut().cond_formats.clear();
            }
            "cf-clear-table" => {
                let (r, c) = self.cursor();
                if let Some(t) = self.wb.sheet().table_at(r, c).map(|t| t.range) {
                    self.checkpoint();
                    tabula::carry::drop_conds(self.wb.sheet_mut(), t);
                }
            }
            _ => return false,
        }
        true
    }
}
