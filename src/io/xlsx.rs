//! XLSX: read with umya-spreadsheet (keeps styles), write with rust_xlsxwriter.

use super::argb_to_rgb;
use crate::address::{Range, parse_range};
use crate::value::{Value, XlError};
use crate::workbook::*;
use std::collections::HashMap;
use std::path::Path;
use umya_spreadsheet as umya;

fn apply_tint(rgb: u32, tint: f64) -> u32 {
    if tint == 0.0 {
        return rgb;
    }
    let f = |c: u32| -> u32 {
        let c = c as f64;
        let v = if tint < 0.0 { c * (1.0 + tint) } else { c + (255.0 - c) * tint };
        v.round().clamp(0.0, 255.0) as u32
    };
    (f((rgb >> 16) & 255) << 16) | (f((rgb >> 8) & 255) << 8) | f(rgb & 255)
}

fn conv_color(c: &umya::Color, theme: &umya::structs::drawing::Theme) -> Option<u32> {
    let s = c.get_argb_with_theme(theme);
    if s.is_empty() {
        return None;
    }
    argb_to_rgb(&s).map(|v| apply_tint(v, *c.get_tint()))
}

fn conv_border(b: &umya::Border, theme: &umya::structs::drawing::Theme) -> Border {
    use umya::BorderStyleValues as B;
    let style = match b.get_style() {
        B::None => BorderStyle::None,
        B::Thin => BorderStyle::Thin,
        B::Medium => BorderStyle::Medium,
        B::MediumDashed => BorderStyle::MediumDashed,
        B::MediumDashDot => BorderStyle::MediumDashDot,
        B::MediumDashDotDot => BorderStyle::MediumDashDotDot,
        B::Thick => BorderStyle::Thick,
        B::Dashed => BorderStyle::Dashed,
        B::DashDot => BorderStyle::DashDot,
        B::DashDotDot => BorderStyle::DashDotDot,
        B::SlantDashDot => BorderStyle::SlantDashDot,
        B::Dotted => BorderStyle::Dotted,
        B::Double => BorderStyle::Double,
        B::Hair => BorderStyle::Hair,
    };
    Border { style, color: conv_color(b.get_color(), theme).unwrap_or(0) }
}

fn region() -> String {
    let loc = ["LC_ALL", "LC_TIME", "LANG"].iter().filter_map(|k| std::env::var(k).ok()).find(|v| !v.is_empty()).unwrap_or_default();
    loc.split(['.', '@']).next().unwrap_or("").split('_').nth(1).unwrap_or("").to_uppercase()
}

/// The short date format of the computer's region (from LC_ALL, LC_TIME or LANG), used for
/// Excel's built-in short date.
pub fn short_date() -> &'static str {
    static D: std::sync::OnceLock<&'static str> = std::sync::OnceLock::new();
    D.get_or_init(|| {
        match region().as_str() {
            "US" | "PH" | "FM" | "PW" | "MH" => "m/d/yyyy",
            "CN" | "JP" | "KR" | "TW" | "HU" | "LT" | "SE" => "yyyy-mm-dd",
            _ => "dd/mm/yyyy",
        }
    })
}

/// The currency symbol of the computer's region.
pub fn currency() -> &'static str {
    static C: std::sync::OnceLock<&'static str> = std::sync::OnceLock::new();
    C.get_or_init(|| match region().as_str() {
        "GB" | "UK" | "GG" | "JE" | "IM" => "£",
        "AT" | "BE" | "CY" | "DE" | "EE" | "ES" | "FI" | "FR" | "GR" | "HR" | "IE" | "IT" | "LT" | "LU" | "LV" | "MT" | "NL" | "PT" | "SI" | "SK" => "€",
        "JP" | "CN" => "¥",
        "IN" => "₹",
        _ => "$",
    })
}

fn conv_style(s: &umya::Style, theme: &umya::structs::drawing::Theme) -> Style {
    let mut st = Style::default();
    if let Some(nf) = s.get_number_format() {
        let code = nf.get_format_code();
        // Excel's built-in short date (14) and date-time (22) follow the computer's region,
        // so a UK user sees 06/12/2026 where umya's table says m/d/yyyy
        match *nf.get_number_format_id() {
            14 => st.num_fmt = short_date().to_string(),
            22 => st.num_fmt = format!("{} hh:mm", short_date()),
            _ if !code.is_empty() => st.num_fmt = code.to_string(),
            _ => {}
        }
    }
    if let Some(f) = s.get_font() {
        if !f.get_name().is_empty() {
            st.font_name = f.get_name().to_string();
        }
        st.font_size = (*f.get_size() * 10.0).round() as u16;
        if st.font_size == 0 {
            st.font_size = 110;
        }
        st.bold = *f.get_bold();
        st.italic = *f.get_italic();
        st.strike = *f.get_strikethrough();
        st.underline = match format!("{:?}", f.get_font_underline().get_val()).as_str() {
            "Single" => Underline::Single,
            "Double" => Underline::Double,
            "SingleAccounting" => Underline::SingleAccounting,
            "DoubleAccounting" => Underline::DoubleAccounting,
            _ => Underline::None,
        };
        st.font_color = conv_color(f.get_color(), theme).filter(|c| *c != 0);
    }
    if let Some(fill) = s.get_fill() {
        if let Some(pf) = fill.get_pattern_fill() {
            if *pf.get_pattern_type() != umya::PatternValues::None {
                if let Some(c) = pf.get_foreground_color() {
                    st.fill = conv_color(c, theme);
                }
            }
        }
    }
    if let Some(a) = s.get_alignment() {
        use umya::HorizontalAlignmentValues as H;
        use umya::VerticalAlignmentValues as V;
        st.h_align = match a.get_horizontal() {
            H::Left => HAlign::Left,
            H::Center => HAlign::Center,
            H::Right => HAlign::Right,
            H::Fill => HAlign::Fill,
            H::Justify | H::Distributed => HAlign::Justify,
            H::CenterContinuous => HAlign::CenterAcross,
            H::General => HAlign::General,
        };
        st.v_align = match a.get_vertical() {
            V::Top => VAlign::Top,
            V::Center | V::Justify | V::Distributed => VAlign::Center,
            V::Bottom => VAlign::Bottom,
        };
        st.wrap = *a.get_wrap_text();
        st.rotation = *a.get_text_rotation() as i16;
    }
    if let Some(b) = s.get_borders() {
        st.left = conv_border(b.get_left_border(), theme);
        st.right = conv_border(b.get_right_border(), theme);
        st.top = conv_border(b.get_top_border(), theme);
        st.bottom = conv_border(b.get_bottom_border(), theme);
    }
    if let Some(p) = s.get_protection() {
        st.locked = *p.get_locked();
    }
    st
}

/// Whether a formula has one of the functions whose results can fill several cells. Excel has to
/// be told, or it takes only one value from them.
fn array_function(f: &str) -> bool {
    ["FILTER(", "SORT(", "UNIQUE(", "SEQUENCE(", "XLOOKUP(", "TEXTSPLIT(", "GROUPBY(", "HSTACK(", "VSTACK(", "LAMBDA(", "LET("].iter().any(|n| f.contains(n))
}

/// The sheet a workbook was last left on, by name.
pub fn active_sheet(path: &Path) -> Option<String> {
    let mut z = zip::ZipArchive::new(std::fs::File::open(path).ok()?).ok()?;
    let x = super::xlsx_charts::read_part(&mut z, "xl/workbook.xml")?;
    let doc = super::xlsx_styles::parse_xml(x.as_bytes())?;
    let root = doc.kid("workbook")?;
    let i = root.kid("bookViews")?.kid("workbookView")?.num::<usize>("activeTab")?;
    let name = root.kid("sheets")?.all("sheet").nth(i)?.get("name")?.to_string();
    Some(name)
}

/// Names of hidden sheets, read straight from xl/workbook.xml.
fn hidden_sheet_names(path: &Path) -> Vec<String> {
    let Ok(f) = std::fs::File::open(path) else { return vec![] };
    let Ok(mut z) = zip::ZipArchive::new(f) else { return vec![] };
    let Ok(mut entry) = z.by_name("xl/workbook.xml") else { return vec![] };
    let mut xml = String::new();
    if std::io::Read::read_to_string(&mut entry, &mut xml).is_err() {
        return vec![];
    }
    let tag = regex::Regex::new(r"<(?:\w+:)?sheet\s[^>]*>").unwrap();
    let attr = |t: &str, a: &str| -> Option<String> {
        let re = regex::Regex::new(&format!(r#"\s{}="([^"]*)""#, a)).unwrap();
        re.captures(t).map(|c| c[1].replace("&amp;", "&").replace("&lt;", "<").replace("&gt;", ">").replace("&quot;", "\"").replace("&apos;", "'"))
    };
    tag.find_iter(&xml)
        .filter_map(|m| {
            let t = m.as_str();
            match attr(t, "state").as_deref() {
                Some("hidden") | Some("veryHidden") => attr(t, "name"),
                _ => None,
            }
        })
        .collect()
}

/// Roughly how long umya takes to parse each megabyte of a compressed .xlsx.
const SECS_PER_MB: f32 = 0.22;

pub fn read(path: &Path) -> Result<Workbook, String> {
    let ext_books = super::xlsx_extra::external_books(path);
    let t0 = std::time::Instant::now();
    // the fast reader first (TABULA_UMYA=1 forces the umya one, for comparison)
    if std::env::var_os("TABULA_UMYA").is_none() {
        crate::progress::phase(0.0, 0.85, crate::progress::estimate_secs(path, SECS_PER_MB / 6.0));
        if let Some((wb, outside)) = super::xlsx_fast::read(path, &ext_books) {
            return Ok(finish_read(path, wb, Some(&outside), t0));
        }
        if crate::profiling() {
            eprintln!("fast read failed: using umya");
        }
    }
    read_umya(path)
}

/// Reads an .xlsx through umya-spreadsheet's object model (the fallback reader, and the
/// reference the fast reader is tested against).
pub fn read_umya(path: &Path) -> Result<Workbook, String> {
    let ext_books = super::xlsx_extra::external_books(path);
    let t0 = std::time::Instant::now();
    let hidden = hidden_sheet_names(path);
    crate::progress::phase(0.0, 0.6, crate::progress::estimate_secs(path, SECS_PER_MB));
    let book = umya::reader::xlsx::read(path).map_err(|e| format!("Could not read XLSX: {:?}", e))?;
    let total_cells: usize = book.get_sheet_collection().iter().map(|ws| ws.get_cell_collection().len()).sum::<usize>().max(1);
    let mut done_cells = 0usize;
    crate::progress::phase(0.6, 0.85, 1.0);
    if crate::profiling() {
        eprintln!("umya read: {:.2?}", t0.elapsed());
    }
    let theme = book.get_theme();
    let mut wb = Workbook::empty();
    for ws in book.get_sheet_collection() {
        let mut sh = Sheet::new(ws.get_name());
        sh.hidden = hidden.iter().any(|h| h == ws.get_name()) || matches!(ws.get_sheet_state(), "hidden" | "veryHidden");
        // recently seen styles (cells next to each other usually share one)
        let mut recent: Vec<(umya::Style, u32)> = Vec::new();
        for cell in ws.get_cell_collection() {
            done_cells += 1;
            if done_cells % 4096 == 0 {
                crate::progress::set(done_cells as f32 / total_cells as f32);
            }
            let co = cell.get_coordinate();
            let (r, c) = (*co.get_row_num() - 1, *co.get_col_num() - 1);
            let value = match cell.get_raw_value() {
                umya::CellRawValue::Numeric(n) => Value::Number(*n),
                umya::CellRawValue::Bool(b) => Value::Bool(*b),
                umya::CellRawValue::String(s) | umya::CellRawValue::Lazy(s) => Value::Text(s.to_string()),
                umya::CellRawValue::RichText(rt) => {
                    if rt.get_rich_text_elements().len() > 1 && wb.lost.is_empty() {
                        wb.lost.push(super::xlsx_fast::MIXED.into());
                    }
                    Value::Text(rt.get_text().to_string())
                }
                umya::CellRawValue::Error(e) => Value::Error(XlError::parse(&e.to_string()).unwrap_or(XlError::Value)),
                umya::CellRawValue::Empty => Value::Empty,
            };
            let formula = if cell.is_formula() {
                let f = cell.get_formula();
                let f = f.strip_prefix('=').unwrap_or(f);
                if f.is_empty() { None } else { Some(crate::links::expand_indexed(&super::xlsx_tables::strip_prefixes(f), &ext_books)) }
            } else {
                None
            };
            let us = cell.get_style();
            let sid = match recent.iter().position(|(s, _)| s == us) {
                Some(i) => {
                    let sid = recent[i].1;
                    if i > 0 {
                        let e = recent.remove(i);
                        recent.insert(0, e);
                    }
                    sid
                }
                None => {
                    let sid = wb.intern_style(conv_style(us, theme));
                    recent.insert(0, (us.clone(), sid));
                    recent.truncate(12);
                    sid
                }
            };
            let ast = formula.as_ref().and_then(|f| crate::formula::parse(f).ok().map(std::sync::Arc::new));
            if value.is_empty() && formula.is_none() && sid == 0 {
                continue;
            }
            sh.cells.insert((r, c), Cell { value, formula, ast, style: sid });
        }
        for col in ws.get_column_dimensions() {
            let c = *col.get_col_num() - 1;
            let w = *col.get_width();
            if w > 0.0 {
                sh.col_widths.insert(c, (w * 7.0).round() as f32);
            }
            if *col.get_hidden() {
                sh.hidden_cols.insert(c);
            }
        }
        for row in ws.get_row_dimensions() {
            let r = *row.get_row_num() - 1;
            if *row.get_custom_height() && *row.get_height() > 0.0 {
                sh.row_heights.insert(r, (*row.get_height() * 4.0 / 3.0).round() as f32);
            }
            if *row.get_hidden() {
                sh.hidden_rows.insert(r);
            }
        }
        for m in ws.get_merge_cells() {
            if let Some(rg) = parse_range(&m.get_range()) {
                sh.merges.push(rg);
            }
        }
        for view in ws.get_sheets_views().get_sheet_view_list() {
            if let Some(p) = view.get_pane() {
                if matches!(p.get_state(), umya::PaneStateValues::Frozen | umya::PaneStateValues::FrozenSplit) {
                    sh.freeze_cols = *p.get_horizontal_split() as u32;
                    sh.freeze_rows = *p.get_vertical_split() as u32;
                }
            }
        }
        if let Some(af) = ws.get_auto_filter() {
            if let Some(rg) = parse_range(&af.get_range().get_range()) {
                sh.autofilter = Some(AutoFilter { range: rg, filters: HashMap::new() });
            }
        }
        if let Some(tc) = ws.get_tab_color() {
            sh.tab_color = conv_color(tc, theme);
        }
        wb.sheets.push(sh);
    }
    if crate::profiling() {
        eprintln!("cells converted: {:.2?}", t0.elapsed());
    }
    // freeing a large parsed file takes seconds: do it in the background
    std::thread::spawn(move || drop(book));
    Ok(finish_read(path, wb, None, t0))
}

/// Reads an .xlsx with the fast reader only (None if it can't), for tests.
pub fn read_fast(path: &Path) -> Option<Workbook> {
    let ext_books = super::xlsx_extra::external_books(path);
    let (wb, outside) = super::xlsx_fast::read(path, &ext_books)?;
    Some(finish_read(path, wb, Some(&outside), std::time::Instant::now()))
}

/// Charts, page setup, validations, calculation options and Tabula's own extras, read after
/// the cells. `outside` is each sheet's XML around its cell data, when already unpacked.
fn finish_read(path: &Path, mut wb: Workbook, outside: Option<&[String]>, t0: std::time::Instant) -> Workbook {
    crate::progress::phase(0.85, 0.9, 0.2 + crate::progress::estimate_secs(path, 0.02));
    super::xlsx_extra::read_names(path, &mut wb);
    super::xlsx_charts::read_charts(path, &mut wb);
    if crate::profiling() { eprintln!("read_charts {:.2?}", t0.elapsed()); }
    super::xlsx_extra::read_sheet_extras_with(path, &mut wb, outside);
    if crate::profiling() { eprintln!("read_sheet_extras {:.2?}", t0.elapsed()); }
    super::xlsx_tables::read(path, &mut wb);
    super::xlsx_extra::read_calc_settings(path, &mut wb);
    if crate::profiling() { eprintln!("read_calc_settings {:.2?}", t0.elapsed()); }
    super::xlsx_pivots::read(path, &mut wb, super::xlsx_charts::read_custom_property(path, super::PIVOT_PROP));
    super::xlsx_slicers::read(path, &mut wb);
    super::xlsx_lost::find(path, &mut wb, outside);
    crate::slicer::restore(&mut wb, &super::xlsx_charts::read_custom_property(path, super::SLICER_PROP).unwrap_or_default());
    if let Some(meta) = super::xlsx_charts::read_custom_property(path, super::FILTER_PROP) {
        super::apply_chart_filters_meta(&mut wb, &meta);
    }
    wb
}

// ---------------------------------------------------------------------------
// Writing
// ---------------------------------------------------------------------------

/// A Tabula validation rule as rust_xlsxwriter's DataValidation.
fn validation_to_xlsx(v: &crate::validation::Validation) -> Option<rust_xlsxwriter::DataValidation> {
    use crate::validation::{DvAlert, DvKind, DvOp};
    use rust_xlsxwriter::{DataValidation, DataValidationErrorStyle, DataValidationRule as R, Formula};
    let f = |t: &str| -> Formula {
        let t = t.trim();
        if let Some(x) = t.strip_prefix('=') {
            return Formula::new(x);
        }
        match crate::value::parse_number_text(t) {
            Some((n, _)) => Formula::new(crate::value::number_to_string(n)),
            None => Formula::new(format!("\"{}\"", t.replace('"', "\"\""))),
        }
    };
    let rule = || -> R<Formula> {
        let (a, b) = (f(&v.f1), f(&v.f2));
        match v.op {
            DvOp::Between => R::Between(a, b),
            DvOp::NotBetween => R::NotBetween(a, b),
            DvOp::Equal => R::EqualTo(a),
            DvOp::NotEqual => R::NotEqualTo(a),
            DvOp::Greater => R::GreaterThan(a),
            DvOp::Less => R::LessThan(a),
            DvOp::GreaterEq => R::GreaterThanOrEqualTo(a),
            DvOp::LessEq => R::LessThanOrEqualTo(a),
        }
    };
    let dv = DataValidation::new();
    let mut dv = match v.kind {
        DvKind::Any => dv.allow_any_value(),
        DvKind::Whole => dv.allow_whole_number_formula(rule()),
        DvKind::Decimal => dv.allow_decimal_number_formula(rule()),
        DvKind::Date => dv.allow_date_formula(rule()),
        DvKind::Time => dv.allow_time_formula(rule()),
        DvKind::TextLength => dv.allow_text_length_formula(rule()),
        DvKind::Custom => dv.allow_custom(f(&v.f1)),
        DvKind::List => {
            if let Some(x) = v.f1.trim().strip_prefix('=') {
                dv.allow_list_formula(Formula::new(x))
            } else {
                let items: Vec<&str> = v.f1.split(',').map(|s| s.trim()).filter(|s| !s.is_empty()).collect();
                dv.allow_list_strings(&items).ok()?
            }
        }
    };
    dv = dv.ignore_blank(v.ignore_blank).show_input_message(v.show_input).show_error_message(v.show_error);
    if v.kind == DvKind::List {
        dv = dv.show_dropdown(v.dropdown);
    }
    if !v.input_title.is_empty() {
        dv = dv.clone().set_input_title(v.input_title.as_str()).unwrap_or(dv);
    }
    if !v.input_msg.is_empty() {
        dv = dv.clone().set_input_message(v.input_msg.as_str()).unwrap_or(dv);
    }
    if !v.error_title.is_empty() {
        dv = dv.clone().set_error_title(v.error_title.as_str()).unwrap_or(dv);
    }
    if !v.error_msg.is_empty() {
        dv = dv.clone().set_error_message(v.error_msg.as_str()).unwrap_or(dv);
    }
    dv = dv.set_error_style(match v.alert {
        DvAlert::Stop => DataValidationErrorStyle::Stop,
        DvAlert::Warning => DataValidationErrorStyle::Warning,
        DvAlert::Information => DataValidationErrorStyle::Information,
    });
    if v.ranges.len() > 1 {
        let all: Vec<String> = v.ranges.iter().map(|g| g.to_a1()).collect();
        dv = dv.set_multi_range(all.join(" "));
    }
    Some(dv)
}

use rust_xlsxwriter as xw;

fn xw_border(b: &Border) -> xw::FormatBorder {
    match b.style {
        BorderStyle::None => xw::FormatBorder::None,
        BorderStyle::Thin => xw::FormatBorder::Thin,
        BorderStyle::Medium => xw::FormatBorder::Medium,
        BorderStyle::Thick => xw::FormatBorder::Thick,
        BorderStyle::Dashed => xw::FormatBorder::Dashed,
        BorderStyle::Dotted => xw::FormatBorder::Dotted,
        BorderStyle::Double => xw::FormatBorder::Double,
        BorderStyle::Hair => xw::FormatBorder::Hair,
        BorderStyle::MediumDashed => xw::FormatBorder::MediumDashed,
        BorderStyle::DashDot => xw::FormatBorder::DashDot,
        BorderStyle::MediumDashDot => xw::FormatBorder::MediumDashDot,
        BorderStyle::DashDotDot => xw::FormatBorder::DashDotDot,
        BorderStyle::MediumDashDotDot => xw::FormatBorder::MediumDashDotDot,
        BorderStyle::SlantDashDot => xw::FormatBorder::SlantDashDot,
    }
}

pub fn to_format(st: &Style) -> xw::Format {
    let mut f = xw::Format::new();
    if st.num_fmt == short_date() && !st.fixed_date {
        // back to Excel's own short date, so it shows in each reader's regional style
        f = f.set_num_format_index(14);
    } else if st.num_fmt != "General" {
        f = f.set_num_format(&st.num_fmt);
    }
    if st.font_name != DEFAULT_FONT {
        f = f.set_font_name(&st.font_name);
    }
    if st.font_size != 110 {
        f = f.set_font_size(st.font_size as f64 / 10.0);
    }
    if st.bold {
        f = f.set_bold();
    }
    if st.italic {
        f = f.set_italic();
    }
    if st.strike {
        f = f.set_font_strikethrough();
    }
    f = match st.underline {
        Underline::None => f,
        Underline::Single => f.set_underline(xw::FormatUnderline::Single),
        Underline::Double => f.set_underline(xw::FormatUnderline::Double),
        Underline::SingleAccounting => f.set_underline(xw::FormatUnderline::SingleAccounting),
        Underline::DoubleAccounting => f.set_underline(xw::FormatUnderline::DoubleAccounting),
    };
    f = match st.script {
        1 => f.set_font_script(xw::FormatScript::Superscript),
        2 => f.set_font_script(xw::FormatScript::Subscript),
        _ => f,
    };
    if let Some(c) = st.font_color {
        f = f.set_font_color(xw::Color::RGB(c));
    }
    if let Some(c) = st.fill {
        f = f.set_background_color(xw::Color::RGB(c)).set_pattern(xw::FormatPattern::Solid);
    }
    f = match st.h_align {
        HAlign::General => f,
        HAlign::Left => f.set_align(xw::FormatAlign::Left),
        HAlign::Center => f.set_align(xw::FormatAlign::Center),
        HAlign::Right => f.set_align(xw::FormatAlign::Right),
        HAlign::Fill => f.set_align(xw::FormatAlign::Fill),
        HAlign::Justify => f.set_align(xw::FormatAlign::Justify),
        HAlign::CenterAcross => f.set_align(xw::FormatAlign::CenterAcross),
    };
    f = match st.v_align {
        VAlign::Top => f.set_align(xw::FormatAlign::Top),
        VAlign::Center => f.set_align(xw::FormatAlign::VerticalCenter),
        VAlign::Bottom => f,
    };
    if st.wrap {
        f = f.set_text_wrap();
    }
    if st.shrink {
        f = f.set_shrink();
    }
    if st.indent > 0 {
        f = f.set_indent(st.indent);
    }
    if st.rotation != 0 {
        f = f.set_rotation(st.rotation);
    }
    f = set_borders(f, &[st.left, st.right, st.top, st.bottom]);
    if !st.locked {
        f = f.set_unlocked();
    }
    if st.hidden {
        f = f.set_hidden();
    }
    f
}

fn cf_format(cf: &CfFormat) -> xw::Format {
    let mut f = xw::Format::new();
    if let Some(c) = cf.fill {
        f = f.set_background_color(xw::Color::RGB(c));
    }
    if let Some(c) = cf.font_color {
        f = f.set_font_color(xw::Color::RGB(c));
    }
    if cf.bold {
        f = f.set_bold();
    }
    if cf.italic {
        f = f.set_italic();
    }
    if cf.strike {
        f = f.set_font_strikethrough();
    }
    match cf.underline {
        Underline::None => {}
        Underline::Double | Underline::DoubleAccounting => f = f.set_underline(xw::FormatUnderline::Double),
        _ => f = f.set_underline(xw::FormatUnderline::Single),
    }
    if let Some(n) = &cf.num_fmt {
        f = f.set_num_format(n);
    }
    set_borders(f, &cf.borders)
}

fn set_borders(mut f: xw::Format, borders: &[Border; 4]) -> xw::Format {
    for (which, b) in borders.iter().enumerate() {
        if b.style != BorderStyle::None {
            let bs = xw_border(b);
            let col = xw::Color::RGB(b.color);
            f = match which {
                0 => f.set_border_left(bs).set_border_left_color(col),
                1 => f.set_border_right(bs).set_border_right_color(col),
                2 => f.set_border_top(bs).set_border_top_color(col),
                _ => f.set_border_bottom(bs).set_border_bottom_color(col),
            };
        }
    }
    f
}

fn runs(levels: &HashMap<u32, u8>, level: u8) -> Vec<(u32, u32)> {
    let mut idx: Vec<u32> = levels.iter().filter(|(_, l)| **l >= level).map(|(i, _)| *i).collect();
    idx.sort();
    let mut out = Vec::new();
    for i in idx {
        match out.last_mut() {
            Some((_, e)) if *e + 1 == i => *e = i,
            _ => out.push((i, i)),
        }
    }
    out
}

pub fn write(wb: &Workbook, path: &Path) -> Result<Vec<String>, String> {
    let mut ext_books: Vec<(String, Vec<String>)> = vec![];
    let e = |e: xw::XlsxError| format!("Could not write XLSX: {}", e);
    let mut book = xw::Workbook::new();
    // a style that looks standard but isn't the default one must stay distinct from it, both for
    // plain cells in formatted columns and when the workbook has a default style of its own
    let plain = Style::default();
    let own_default = wb.styles[0] != plain;
    let named = crate::cell_styles::in_file(wb);
    let formats: Vec<xw::Format> = wb
        .styles
        .iter()
        .enumerate()
        .map(|(i, s)| {
            let f = if *s == plain && i > 0 { to_format(s).set_align(xw::FormatAlign::Bottom) } else { to_format(s) };
            // which cell style it has: put right once the file is written (see named_styles)
            match s.cell_style.as_ref().and_then(|n| named.iter().position(|x| x.name == *n)) {
                Some(k) => f.set_font_scheme(super::xlsx_extra::style_mark(k)),
                None => f,
            }
        })
        .collect();
    let mut warnings = Vec::new();
    let mut chart_plan = super::xlsx_charts::ChartPlan::default();
    let total_cells: usize = wb.sheets.iter().map(|s| s.cells.len()).sum::<usize>().max(1);
    let mut cells_done = 0usize;
    crate::progress::phase(0.0, 0.45, 1.0);
    for (si, sh) in wb.sheets.iter().enumerate() {
        crate::progress::set(cells_done as f32 / total_cells as f32);
        if sh.chartsheet {
            let cs = book.add_chartsheet();
            cs.set_name(&sh.name).map_err(e)?;
            if sh.hidden && si != wb.active {
                cs.set_hidden(true);
            }
            if si == wb.active && si != 0 {
                cs.set_active(true);
            }
            if let Some(tc) = sh.tab_color {
                cs.set_tab_color(xw::Color::RGB(tc));
            }
            warnings.extend(super::xlsx_charts::write_charts(cs, sh, wb, si, &mut chart_plan));
            continue;
        }
        let ws = book.add_worksheet();
        ws.set_name(&sh.name).map_err(e)?;
        if sh.hidden && si != wb.active {
            ws.set_hidden(true);
        }
        if si == wb.active && si != 0 {
            ws.set_active(true);
        }
        if let Some(tc) = sh.tab_color {
            ws.set_tab_color(xw::Color::RGB(tc));
        }
        if !sh.show_gridlines {
            ws.set_screen_gridlines(false);
        }
        if sh.zoom != 1.0 {
            ws.set_zoom((sh.zoom * 100.0).round().clamp(10.0, 400.0) as u16);
        }
        if let Some(w) = sh.def_col_width {
            ws.set_column_range_width_pixels(0, (crate::address::MAX_COLS - 1) as u16, w.round() as u16).map_err(e)?;
        }
        if let Some(h) = sh.def_row_height {
            ws.set_default_row_height_pixels(h.round() as u16);
        }
        for (c, w) in sh.col_widths.iter() {
            ws.set_column_width_pixels(*c as u16, *w as u16).map_err(e)?;
        }
        for (r, h) in sh.row_heights.iter() {
            ws.set_row_height_pixels(*r, *h as u16).map_err(e)?;
        }
        for (c, s) in sh.col_styles.iter() {
            ws.set_column_format(*c as u16, &formats[*s as usize]).map_err(e)?;
        }
        for (r, s) in sh.row_styles.iter() {
            ws.set_row_format(*r, &formats[*s as usize]).map_err(e)?;
        }
        for m in &sh.merges {
            if m.rows() * m.cols() > 1 {
                let st = sh.style_id(m.r1, m.c1);
                ws.merge_range(m.r1, m.c1 as u16, m.r2, m.c2 as u16, "", &formats[st as usize]).map_err(e)?;
            }
        }
        let mut spilt = vec![];
        for ((r, c), cell) in sh.cells.iter() {
            cells_done += 1;
            if cells_done % 8192 == 0 {
                crate::progress::set(cells_done as f32 / total_cells as f32);
            }
            let (r, c16) = (*r, *c as u16);
            // a cell with no style of its own takes its row's or column's
            let sid = if cell.style != 0 { cell.style } else { sh.style_id(r, *c) };
            let fmt = &formats[sid as usize];
            if let Some(f) = &cell.formula {
                let f = &*crate::tables::to_file(wb, si, r, *c, f);
                let f = if crate::links::has_external(f) { crate::links::index_refs(f, &mut ext_books) } else { f.to_string() };
                let f = if cell.ast.is_some() { super::xlsx_tables::add_prefixes(&f) } else { f };
                let res = cell.value.display_raw();
                let fo = xw::Formula::new(format!("={}", f)).set_result(res);
                match sh.spill_src.get(&(r, *c)).filter(|s| s.0 as u64 * s.1 as u64 > 1) {
                    // (one that has no room fills only its own cell)
                    Some((h, w)) => {
                        let (r2, c2) = if cell.value == Value::Error(XlError::Spill) { (r, *c) } else { ((r + h - 1).min(crate::address::MAX_ROWS - 1), (*c + w - 1).min(crate::address::MAX_COLS - 1)) };
                        spilt.push((r, *c, r2, c2, fo, sid));
                    }
                    None if array_function(&f) => {
                        ws.write_dynamic_formula_with_format(r, c16, fo, fmt).map_err(e)?;
                    }
                    None => {
                        ws.write_formula_with_format(r, c16, fo, fmt).map_err(e)?;
                    }
                }
                continue;
            }
            // a table's headings have to be text
            if let Some(t) = sh.table_at(r, *c).filter(|t| t.header && t.range.r1 == r) {
                ws.write_string_with_format(r, c16, &t.columns[(*c - t.range.c1) as usize].name, fmt).map_err(e)?;
                continue;
            }
            match &cell.value {
                Value::Number(n) => {
                    ws.write_number_with_format(r, c16, *n, fmt).map_err(e)?;
                }
                Value::Text(t) => {
                    ws.write_string_with_format(r, c16, t, fmt).map_err(e)?;
                }
                Value::Bool(b) => {
                    ws.write_boolean_with_format(r, c16, *b, fmt).map_err(e)?;
                }
                Value::Error(er) => {
                    let f = if *er == XlError::NA { "=NA()".to_string() } else { format!("={}", er.as_str()) };
                    ws.write_formula_with_format(r, c16, xw::Formula::new(f).set_result(er.as_str()), fmt).map_err(e)?;
                }
                Value::Empty => {
                    if cell.style != 0 {
                        ws.write_blank(r, c16, fmt).map_err(e)?;
                    }
                }
            }
        }
        // formulas that fill other cells too, then what's in those
        for (r, c, r2, c2, fo, sid) in spilt {
            ws.write_dynamic_array_formula_with_format(r, c as u16, r2, c2 as u16, fo, &formats[sid as usize]).map_err(e)?;
            for (rr, cc) in (r..=r2).flat_map(|rr| (c..=c2).map(move |cc| (rr, cc))).filter(|k| *k != (r, c)) {
                let fmt = &formats[sh.style_id(rr, cc) as usize];
                let c16 = cc as u16;
                match sh.spill.get(&(rr, cc)) {
                    Some(Value::Number(n)) => ws.write_number_with_format(rr, c16, *n, fmt),
                    Some(Value::Text(t)) => ws.write_string_with_format(rr, c16, t, fmt),
                    Some(Value::Bool(b)) => ws.write_boolean_with_format(rr, c16, *b, fmt),
                    // (there's no way to write an error that no formula of its own gives)
                    Some(Value::Error(x)) => ws.write_string_with_format(rr, c16, x.as_str(), fmt),
                    _ => ws.write_blank(rr, c16, fmt),
                }
                .map_err(e)?;
            }
        }
        // outline groups (nested levels)
        let max_r = sh.row_outline.values().copied().max().unwrap_or(0).min(7);
        for lvl in 1..=max_r {
            for (a, b) in runs(&sh.row_outline, lvl) {
                ws.group_rows(a, b).map_err(e)?;
            }
        }
        let max_c = sh.col_outline.values().copied().max().unwrap_or(0).min(7);
        for lvl in 1..=max_c {
            for (a, b) in runs(&sh.col_outline, lvl) {
                ws.group_columns(a as u16, b as u16).map_err(e)?;
            }
        }
        for r in sh.hidden_rows.iter().chain(sh.filtered_rows.iter()) {
            ws.set_row_hidden(*r).map_err(e)?;
        }
        for c in sh.hidden_cols.iter() {
            ws.set_column_hidden(*c as u16).map_err(e)?;
        }
        if sh.freeze_rows > 0 || sh.freeze_cols > 0 {
            ws.set_freeze_panes(sh.freeze_rows, sh.freeze_cols as u16).map_err(e)?;
        }
        if let Some(af) = &sh.autofilter {
            let r: Range = af.range;
            ws.autofilter(r.r1, r.c1 as u16, r.r2, r.c2 as u16).map_err(e)?;
            if !af.filters.is_empty() {
                // the settings themselves are put in afterwards (see xlsx_filters)
                let _ = ws.filter_column(r.c1 as u16, &xw::FilterCondition::new().add_list_filter(super::xlsx_filters::marker(si).as_str()));
            }
            let _ = ws.filter_automatic_off();
        }
        warnings.extend(super::xlsx_cond::mark(ws, sh, si, &cf_format));
        warnings.extend(super::xlsx_charts::write_charts(ws, sh, wb, si, &mut chart_plan));
        for ((r, c), cm) in &sh.comments {
            let mut note = xw::Note::new(cm.text.as_str()).set_visible(cm.visible);
            if !cm.author.is_empty() {
                note = note.set_author(cm.author.as_str());
            }
            ws.insert_note(*r, *c as u16, &note).map_err(e)?;
        }
        for v in &sh.validations {
            match validation_to_xlsx(v) {
                Some(dv) => {
                    let g = v.ranges[0];
                    if let Err(x) = ws.add_data_validation(g.r1, g.c1 as u16, g.r2, g.c2 as u16, &dv) {
                        warnings.push(format!("A data validation rule on {} couldn't be saved: {}", sh.name, x));
                    }
                }
                None => warnings.push(format!("A data validation rule on {} couldn't be saved (its list is longer than Excel allows).", sh.name)),
            }
        }
        if let Some(pa) = sh.print_area {
            ws.set_print_area(pa.r1, pa.c1 as u16, pa.r2, pa.c2 as u16).map_err(e)?;
        }
        if !sh.page.row_breaks.is_empty() {
            let v: Vec<u32> = sh.page.row_breaks.iter().copied().filter(|r| *r > 0 && *r < crate::address::MAX_ROWS).take(1023).collect();
            ws.set_page_breaks(&v).map_err(e)?;
        }
        if !sh.page.col_breaks.is_empty() {
            let v: Vec<u32> = sh.page.col_breaks.iter().copied().filter(|c| *c > 0 && *c < crate::address::MAX_COLS).take(1023).collect();
            ws.set_vertical_page_breaks(&v).map_err(e)?;
        }
        if sh.page_break_preview {
            ws.set_view_page_break_preview();
        }
        let pg = &sh.page;
        if *pg != crate::workbook::PageSetup::default() || sh.print_area.is_some() {
            ws.set_paper_size(pg.paper.excel_code());
            if pg.landscape {
                ws.set_landscape();
            }
            match pg.fit {
                crate::workbook::FitMode::None => {
                    ws.set_print_scale(pg.scale.clamp(10, 400) as u16);
                }
                crate::workbook::FitMode::OnePage => {
                    ws.set_print_fit_to_pages(1, 1);
                }
                crate::workbook::FitMode::AllColumns => {
                    ws.set_print_fit_to_pages(1, 0);
                }
                crate::workbook::FitMode::AllRows => {
                    ws.set_print_fit_to_pages(0, 1);
                }
            }
            let m = pg.margins;
            ws.set_margins(m[2] as f64, m[3] as f64, m[0] as f64, m[1] as f64, 0.3, 0.3);
            ws.set_print_gridlines(pg.gridlines);
            ws.set_print_headings(pg.headings);
            ws.set_print_center_horizontally(pg.center_h);
            if pg.page_numbers {
                ws.set_footer("&CPage &P of &N");
            }
        }
    }
    let pivots = super::xlsx_pivots::Plan::new(wb);
    let meta = pivots.meta(wb);
    let filters = super::chart_filters_meta(wb);
    let slicers = pivots.slicer_note(wb);
    if !meta.is_empty() || !filters.is_empty() || !slicers.is_empty() {
        let mut props = xw::DocProperties::new();
        if !meta.is_empty() {
            props = props.set_custom_property(super::PIVOT_PROP, meta.as_str());
        }
        if !filters.is_empty() {
            props = props.set_custom_property(super::FILTER_PROP, filters.as_str());
        }
        if !slicers.is_empty() {
            props = props.set_custom_property(super::SLICER_PROP, slicers.as_str());
        }
        book.set_properties(&props);
    }
    warnings.extend(pivots.warnings(wb));
    crate::progress::phase(0.45, 0.9, 0.1 + total_cells as f32 / 1_500_000.0);
    book.save(path).map_err(e)?;
    crate::progress::phase(0.9, 1.0, 0.2 + total_cells as f32 / 3_000_000.0);
    let names = super::xlsx_extra::names_xml(wb, &mut ext_books);
    super::xlsx_extra::post_process(path, &ext_books, wb, own_default, &names, &pivots, &named)?;
    super::xlsx_charts::post_charts(path, wb, &chart_plan, &pivots.names(wb))?;
    Ok(warnings)
}
