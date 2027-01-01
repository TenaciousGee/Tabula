//! XLSX parts that Tabula reads or writes itself: links to other workbooks, cell notes,
//! print settings and the calculation mode.

use std::collections::HashMap;
use std::io::{Read, Write};
use std::path::Path;

use super::xlsx_charts::{attr, elements, read_part, rels_of, unxml, val_of};
use crate::address::parse_range;
use crate::workbook::{Comment, FitMode, Paper, Workbook};

fn open(path: &Path) -> Option<zip::ZipArchive<std::fs::File>> {
    zip::ZipArchive::new(std::fs::File::open(path).ok()?).ok()
}

/// Linked workbooks, in the order formulas number them ([1], [2], ...).
pub fn external_books(path: &Path) -> Vec<String> {
    let Some(mut z) = open(path) else { return vec![] };
    let Some(wbxml) = read_part(&mut z, "xl/workbook.xml") else { return vec![] };
    let rels = rels_of(&mut z, "xl/workbook.xml");
    let re = super::xlsx_charts::cached_re(r"<(?:\w+:)?externalReference\s[^>]*>").unwrap();
    let mut out = vec![];
    for m in re.find_iter(&wbxml) {
        let part = part_of(&wbxml, m.as_str(), &rels);
        let raw = raw_target(&mut z, &part).unwrap_or_default();
        out.push(clean_target(&raw));
    }
    out
}

/// The links on a sheet's cells.
fn read_links(sx: &str, z: &mut zip::ZipArchive<std::fs::File>, part: &str, sh: &mut crate::workbook::Sheet) {
    let re = super::xlsx_charts::cached_re(r"<(?:\w+:)?hyperlink\s[^>]*>").unwrap();
    if !re.is_match(sx) {
        return;
    }
    let (dir, file) = part.rsplit_once('/').unwrap_or(("", part));
    let rels = read_part(z, &format!("{}/_rels/{}.rels", dir, file)).unwrap_or_default();
    let rel = super::xlsx_charts::cached_re(r"<(?:\w+:)?Relationship\s[^>]*>").unwrap();
    let targets: HashMap<String, String> = rel.find_iter(&rels).filter_map(|m| Some((attr(m.as_str(), "Id")?, attr(m.as_str(), "Target")?))).collect();
    for m in re.find_iter(sx) {
        let t = m.as_str();
        let Some(range) = attr(t, "ref").and_then(|r| parse_range(&r)) else { continue };
        let target = attr(t, "id").and_then(|i| targets.get(&i).cloned()).unwrap_or_default();
        // files are given as addresses: file:///home/me/My%20file.pdf
        let target = match target.strip_prefix("file:///") {
            Some(f) => {
                let f = f.replace("%20", " ");
                if f.chars().nth(1) == Some(':') || f.starts_with('\\') { f } else { format!("/{}", f.trim_start_matches('/')) }
            }
            None if !target.contains("://") && !target.starts_with("mailto:") => target.replace("%20", " "),
            None => target,
        };
        let (target, mut place) = match target.split_once('#') {
            Some((a, b)) => (a.to_string(), b.to_string()),
            None => (target, String::new()),
        };
        if let Some(l) = attr(t, "location").filter(|l| !l.is_empty()) {
            place = l;
        }
        sh.links.push(crate::weblinks::WebLink { range, target, place, tip: attr(t, "tooltip").unwrap_or_default() });
    }
}

/// What may follow the cells of a worksheet, in the order Excel needs it.
const ORDER: [&str; 34] = [
    "sheetCalcPr", "sheetProtection", "protectedRanges", "scenarios", "autoFilter", "sortState", "dataConsolidate", "customSheetViews", "mergeCells", "phoneticPr", "conditionalFormatting", "dataValidations", "hyperlinks",
    "printOptions", "pageMargins", "pageSetup", "headerFooter", "rowBreaks", "colBreaks", "customProperties", "cellWatches", "ignoredErrors", "smartTags", "drawing", "legacyDrawing", "legacyDrawingHF", "drawingHF", "picture",
    "oleObjects", "controls", "webPublishItems", "tableParts", "extLst", "/worksheet",
];

/// Puts an element where it belongs after a worksheet's cells.
pub(super) fn insert_element(s: &mut String, name: &str, xml: &str) {
    let after = ["</sheetData>", "<sheetData/>"].iter().find_map(|t| s.rfind(t).map(|i| i + t.len())).unwrap_or(0);
    let from = ORDER.iter().position(|o| *o == name).map_or(0, |i| i + 1);
    let at = ORDER[from..].iter().filter_map(|n| [" ", ">", "/"].iter().filter_map(|e| s[after..].find(&format!("<{}{}", n, e))).min()).min().map(|i| after + i).unwrap_or(s.len());
    s.insert_str(at, xml);
}

/// Links on cells: an element in each sheet, with the addresses in its relationships.
fn add_links(parts: &mut Vec<(String, Vec<u8>)>, wb: &Workbook) {
    let files = sheet_files(parts);
    for (si, sh) in wb.sheets.iter().enumerate() {
        let Some(file) = files.get(si).filter(|_| !sh.links.is_empty()) else { continue };
        let (mut refs, mut rels) = (String::new(), String::new());
        for (k, l) in sh.links.iter().enumerate() {
            let mut a = format!(" ref=\"{}\"", l.range.to_a1());
            if !l.target.is_empty() {
                let web = l.target.contains("://") || l.target.starts_with("mailto:");
                let t = if web { l.target.clone() } else if l.target.starts_with('/') || l.target.chars().nth(1) == Some(':') { format!("file:///{}", l.target.trim_start_matches('/')) } else { l.target.clone() };
                rels.push_str(&format!("<Relationship Id=\"rIdWeb{}\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink\" Target=\"{}\" TargetMode=\"External\"/>", k + 1, esc(&t.replace(' ', "%20"))));
                a.push_str(&format!(" r:id=\"rIdWeb{}\"", k + 1));
            }
            if !l.place.is_empty() {
                a.push_str(&format!(" location=\"{}\"", esc(&l.place)));
            }
            if !l.tip.is_empty() {
                a.push_str(&format!(" tooltip=\"{}\"", esc(&l.tip)));
            }
            refs.push_str(&format!("<hyperlink{}/>", a));
        }
        edit_sheet(parts, file, "hyperlinks", &format!("<hyperlinks>{}</hyperlinks>", refs), &rels);
    }
}

/// The part each sheet is in.
pub(super) fn sheet_files(parts: &[(String, Vec<u8>)]) -> Vec<String> {
    let read = |n: &str| parts.iter().find(|p| p.0 == n).map(|p| String::from_utf8_lossy(&p.1).to_string()).unwrap_or_default();
    let (book, rels) = (read("xl/workbook.xml"), read("xl/_rels/workbook.xml.rels"));
    let targets: HashMap<String, String> = super::xlsx_charts::cached_re(r"<Relationship\s[^>]*>").unwrap().find_iter(&rels).filter_map(|m| Some((attr(m.as_str(), "Id")?, attr(m.as_str(), "Target")?))).collect();
    super::xlsx_charts::cached_re(r"<sheet\s[^>]*>").unwrap().find_iter(&book).filter_map(|m| attr(m.as_str(), "id").and_then(|i| targets.get(&i).cloned())).map(|t| format!("xl/{}", t.trim_start_matches("/xl/"))).collect()
}

/// Adds an element to a sheet, with any relationships it needs.
pub(super) fn edit_sheet(parts: &mut Vec<(String, Vec<u8>)>, file: &str, name: &str, xml: &str, rels: &str) {
    if let Some(p) = parts.iter_mut().find(|p| p.0 == file) {
        let mut s = String::from_utf8_lossy(&p.1).to_string();
        insert_element(&mut s, name, xml);
        if xml.contains("r:id=") && !s.contains("xmlns:r=") {
            s = s.replacen("<worksheet ", "<worksheet xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" ", 1);
        }
        p.1 = s.into_bytes();
    }
    if rels.is_empty() {
        return;
    }
    let (dir, f) = file.rsplit_once('/').unwrap_or(("xl", file));
    let rels_name = format!("{}/_rels/{}.rels", dir, f);
    match parts.iter_mut().find(|p| p.0 == rels_name) {
        Some(p) => p.1 = String::from_utf8_lossy(&p.1).replacen("</Relationships>", &format!("{}</Relationships>", rels), 1).into_bytes(),
        None => parts.push((rels_name, format!("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">{}</Relationships>", rels).into_bytes())),
    }
}

fn part_of(_wbxml: &str, tag: &str, rels: &HashMap<String, (String, String)>) -> String {
    attr(tag, "id").and_then(|id| rels.get(&id).cloned()).map(|t| t.0).unwrap_or_default()
}

/// The link path exactly as written in the external link's relationships (rels_of resolves
/// relative targets as parts, which is wrong for files outside the package).
fn raw_target(z: &mut zip::ZipArchive<std::fs::File>, part: &str) -> Option<String> {
    let (dir, file) = part.rsplit_once('/')?;
    let xml = read_part(z, &format!("{}/_rels/{}.rels", dir, file))?;
    let re = super::xlsx_charts::cached_re(r"<(?:\w+:)?Relationship\s[^>]*>").unwrap();
    re.find_iter(&xml).find(|m| attr(m.as_str(), "Type").map(|t| t.contains("xternalLinkPath")).unwrap_or(false)).and_then(|m| attr(m.as_str(), "Target"))
}

fn clean_target(t: &str) -> String {
    let t = t.strip_prefix("file:///").map(|s| if s.chars().nth(1) == Some(':') { s.to_string() } else { format!("/{}", s) }).unwrap_or_else(|| t.to_string());
    let t = t.replace("%20", " ");
    t.trim_start_matches("./").to_string()
}

/// Calculation options stored in workbook.xml: manual mode and iterative calculation.
pub fn read_calc_settings(path: &Path, wb: &mut Workbook) {
    let Some(mut z) = open(path) else { return };
    let Some(x) = read_part(&mut z, "xl/workbook.xml") else { return };
    let Some(m) = super::xlsx_charts::cached_re(r"<(?:\w+:)?calcPr\s[^>]*>").unwrap().find(&x) else { return };
    let tag = m.as_str();
    wb.manual_calc = attr(tag, "calcMode").map(|m| m == "manual").unwrap_or(false);
    wb.iterate = attr(tag, "iterate").map(|v| v == "1" || v == "true").unwrap_or(false);
    if let Some(n) = attr(tag, "iterateCount").and_then(|v| v.parse().ok()) {
        wb.iterate_count = n;
    }
    if let Some(d) = attr(tag, "iterateDelta").and_then(|v| v.parse().ok()) {
        wb.iterate_delta = d;
    }
}

/// Notes and print settings for each sheet.
pub fn read_sheet_extras(path: &Path, wb: &mut Workbook) {
    read_sheet_extras_with(path, wb, None);
}

/// As read_sheet_extras; `outside` holds each sheet's XML around its cell data (by sheet index)
/// when the cell reader has already unpacked it.
pub fn read_sheet_extras_with(path: &Path, wb: &mut Workbook, outside: Option<&[String]>) {
    let Some(mut z) = open(path) else { return };
    let Some(wbxml) = read_part(&mut z, "xl/workbook.xml") else { return };
    crate::protect::book_from_xlsx(&wbxml, wb);
    let wb_rels = rels_of(&mut z, "xl/workbook.xml");
    let re = super::xlsx_charts::cached_re(r"<(?:\w+:)?sheet\s[^>]*>").unwrap();
    let sheets: Vec<(String, String)> = re.find_iter(&wbxml).filter_map(|m| Some((attr(m.as_str(), "name")?, attr(m.as_str(), "id")?))).collect();
    // print areas are defined names local to a sheet
    let dn = super::xlsx_charts::cached_re(r#"(?s)<(?:\w+:)?definedName\s([^>]*)>(.*?)</(?:\w+:)?definedName>"#).unwrap();
    for c in dn.captures_iter(&wbxml) {
        let tag = format!(" {}", &c[1]);
        if attr(&tag, "name").as_deref() != Some("_xlnm.Print_Area") {
            continue;
        }
        let Some(local) = attr(&tag, "localSheetId").and_then(|v| v.parse::<usize>().ok()) else { continue };
        let Some(name) = sheets.get(local).map(|s| s.0.clone()) else { continue };
        let body = unxml(&c[2]);
        // first area only: 'Sheet 1'!$A$1:$F$40
        let first = body.split(',').next().unwrap_or("");
        let cells = first.rsplit_once('!').map(|x| x.1).unwrap_or(first).replace('$', "");
        if let (Some(si), Some(r)) = (wb.sheet_index(&name), parse_range(&cells)) {
            wb.sheets[si].print_area = Some(r);
        }
    }
    let mut styles: Option<super::xlsx_styles::Styles> = None;
    for (name, rid) in sheets {
        let Some(si) = wb.sheet_index(&name) else { continue };
        let Some((part, _)) = wb_rels.get(&rid).cloned() else { continue };
        let cached = outside.and_then(|o| o.get(si)).cloned();
        if let Some(full) = cached.or_else(|| read_part(&mut z, &part)) {
            read_outline(&full, &mut wb.sheets[si]);
            // page settings sit before and after the cell data; skip the (possibly huge) middle
            let sx = match (full.find("<sheetData"), full.rfind("</sheetData>")) {
                (Some(a), Some(b)) if b > a => format!("{}{}", &full[..a], &full[b..]),
                _ => full,
            };
            crate::protect::sheet_from_xlsx(&sx, &mut wb.sheets[si]);
            read_links(&sx, &mut z, &part, &mut wb.sheets[si]);
            let pg = &mut wb.sheets[si].page;
            if let Some(m) = super::xlsx_charts::cached_re(r"<(?:\w+:)?pageSetup\s[^>]*>").unwrap().find(&sx) {
                let t = m.as_str();
                if let Some(p) = attr(t, "paperSize").and_then(|v| v.parse::<u32>().ok()) {
                    pg.paper = Paper::from_excel(p);
                }
                pg.landscape = attr(t, "orientation").as_deref() == Some("landscape");
                if let Some(s) = attr(t, "scale").and_then(|v| v.parse::<u32>().ok()) {
                    pg.scale = s.clamp(10, 400);
                }
                let fit = super::xlsx_charts::cached_re(r#"<(?:\w+:)?pageSetUpPr\s[^>]*fitToPage="(1|true)""#).unwrap().is_match(&sx);
                if fit {
                    let w = attr(t, "fitToWidth").and_then(|v| v.parse::<u32>().ok()).unwrap_or(1);
                    let h = attr(t, "fitToHeight").and_then(|v| v.parse::<u32>().ok()).unwrap_or(1);
                    pg.fit = match (w, h) {
                        (1, 0) => FitMode::AllColumns,
                        (0, 1) => FitMode::AllRows,
                        _ => FitMode::OnePage,
                    };
                }
            }
            if let Some(m) = super::xlsx_charts::cached_re(r"<(?:\w+:)?pageMargins\s[^>]*>").unwrap().find(&sx) {
                let t = m.as_str();
                let g = |a: &str, d: f32| attr(t, a).and_then(|v| v.parse::<f32>().ok()).unwrap_or(d);
                pg.margins = [g("top", 0.75), g("bottom", 0.75), g("left", 0.7), g("right", 0.7)];
            }
            if let Some(m) = super::xlsx_charts::cached_re(r"<(?:\w+:)?printOptions\s[^>]*>").unwrap().find(&sx) {
                let t = m.as_str();
                let on = |a: &str| matches!(attr(t, a).as_deref(), Some("1") | Some("true"));
                pg.gridlines = on("gridLines");
                pg.headings = on("headings");
                pg.center_h = on("horizontalCentered");
            }
            pg.page_numbers = sx.contains("&amp;P") || sx.contains("&P");
            // manual page breaks and the Page Break Preview view
            for (tag, cols) in [("rowBreaks", false), ("colBreaks", true)] {
                let re_b = super::xlsx_charts::cached_re(&format!(r"(?s)<(?:\w+:)?{0}[\s>].*?</(?:\w+:)?{0}>", tag)).unwrap();
                if let Some(m) = re_b.find(&sx) {
                    let re_k = super::xlsx_charts::cached_re(r"<(?:\w+:)?brk\s[^>]*>").unwrap();
                    let mut v: Vec<u32> = re_k
                        .find_iter(m.as_str())
                        .filter(|k| !matches!(attr(k.as_str(), "pt").as_deref(), Some("1") | Some("true")))
                        .filter_map(|k| attr(k.as_str(), "id")?.parse().ok())
                        .filter(|id: &u32| *id > 0)
                        .collect();
                    v.sort_unstable();
                    v.dedup();
                    if cols {
                        pg.col_breaks = v;
                    } else {
                        pg.row_breaks = v;
                    }
                }
            }
            wb.sheets[si].validations = read_validations(&sx);
            if sx.contains("conditionalFormatting") {
                if styles.is_none() {
                    styles = super::xlsx_styles::read_zip(&mut z);
                }
                if let Some(st) = &styles {
                    wb.sheets[si].cond_formats = super::xlsx_styles::read_cond_formats(&sx, st);
                }
            }
            if let Some(m) = super::xlsx_charts::cached_re(r"<(?:\w+:)?sheetView\s[^>]*>").unwrap().find(&sx) {
                wb.sheets[si].page_break_preview = attr(m.as_str(), "view").as_deref() == Some("pageBreakPreview");
            }
        }
        // notes
        let srels = rels_of(&mut z, &part);
        for (cpart, ty) in srels.values() {
            if !ty.ends_with("/comments") {
                continue;
            }
            let Some(cx) = read_part(&mut z, cpart) else { continue };
            let authors: Vec<String> = elements(&cx, "author").into_iter().map(unxml).collect();
            let re_c = super::xlsx_charts::cached_re(r#"(?s)<(?:\w+:)?comment\s([^>]*)>(.*?)</(?:\w+:)?comment>"#).unwrap();
            for c in re_c.captures_iter(&cx) {
                let tag = format!(" {}", &c[1]);
                let Some(r) = attr(&tag, "ref").and_then(|r| parse_range(&r)) else { continue };
                let author = attr(&tag, "authorId").and_then(|a| a.parse::<usize>().ok()).and_then(|a| authors.get(a).cloned()).unwrap_or_default();
                let re_t = super::xlsx_charts::cached_re(r"(?s)<(?:\w+:)?t(?:\s[^>]*)?>(.*?)</(?:\w+:)?t>").unwrap();
                let mut text: String = re_t.captures_iter(&c[2]).map(|t| unxml(&t[1])).collect();
                // Excel starts a note with "Author:" on its own line
                if !author.is_empty() {
                    if let Some(rest) = text.strip_prefix(&format!("{}:", author)) {
                        text = rest.trim_start_matches(['\n', '\r']).to_string();
                    }
                }
                let _ = val_of;
                wb.sheets[si].comments.insert((r.r1, r.c1), Comment { author, text, visible: false });
            }
        }
    }
}

/// Data validation rules in a sheet's XML (the standard form and Excel's x14 extension, which
/// it uses for lists on other sheets).
pub fn read_validations(sx: &str) -> Vec<crate::validation::Validation> {
    use crate::validation::*;
    let mut out = Vec::new();
    let re = super::xlsx_charts::cached_re(r#"(?s)<((?:\w+:)?dataValidation)\s([^>]*?)(/>|>(.*?)</(?:\w+:)?dataValidation>)"#).unwrap();
    let re_f = |n: &str| super::xlsx_charts::cached_re(&format!(r#"(?s)<(?:\w+:)?formula{}>(.*?)</(?:\w+:)?formula{}>"#, n, n)).unwrap();
    let (rf1, rf2) = (re_f("1"), re_f("2"));
    let re_xf = super::xlsx_charts::cached_re(r#"(?s)<(?:\w+:)?f>(.*?)</(?:\w+:)?f>"#).unwrap();
    let re_sq = super::xlsx_charts::cached_re(r#"(?s)<(?:\w+:)?sqref>(.*?)</(?:\w+:)?sqref>"#).unwrap();
    for c in re.captures_iter(sx) {
        let tag = format!(" {}", &c[2]);
        let body = c.get(4).map(|m| m.as_str()).unwrap_or("");
        let a = |n: &str| attr(&tag, n).map(|v| unxml(&v)).unwrap_or_default();
        let on = |n: &str, d: bool| attr(&tag, n).map(|v| v == "1" || v == "true").unwrap_or(d);
        let sqref = if c[1].contains(':') { re_sq.captures(body).map(|m| m[1].to_string()).unwrap_or_default() } else { a("sqref") };
        let ranges: Vec<_> = sqref.split_whitespace().filter_map(parse_range).collect();
        if ranges.is_empty() {
            continue;
        }
        // Excel writes a new line in a message as _x000a_
        let words = |n: &str| {
            static RE: std::sync::LazyLock<regex::Regex> = std::sync::LazyLock::new(|| regex::Regex::new(r"_x([0-9A-Fa-f]{4})_").unwrap());
            RE.replace_all(&a(n), |c: &regex::Captures| match u32::from_str_radix(&c[1], 16).ok().and_then(char::from_u32) {
                Some('\r') => String::new(),
                Some(ch) => ch.to_string(),
                None => c[0].to_string(),
            })
            .into_owned()
        };
        let kind = DvKind::from_xlsx(&a("type"));
        let formula = |re: &regex::Regex| -> String {
            let Some(m) = re.captures(body) else { return String::new() };
            let inner = m[1].to_string();
            let f = re_xf.captures(&inner).map(|x| x[1].to_string()).unwrap_or(inner);
            let f = unxml(f.trim());
            if f.is_empty() {
                return f;
            }
            if kind == DvKind::List && f.starts_with('"') && f.ends_with('"') && f.len() >= 2 {
                return f[1..f.len() - 1].replace("\"\"", "\"");
            }
            if f.parse::<f64>().is_ok() {
                return f;
            }
            format!("={}", f)
        };
        let mut v = Validation {
            ranges,
            kind,
            op: DvOp::from_xlsx(&a("operator")),
            f1: formula(&rf1),
            f2: formula(&rf2),
            ignore_blank: on("allowBlank", false),
            // Excel's showDropDown="1" means the arrow is hidden
            dropdown: !on("showDropDown", false),
            show_input: on("showInputMessage", false),
            input_title: words("promptTitle"),
            input_msg: words("prompt"),
            show_error: on("showErrorMessage", false),
            alert: match a("errorStyle").as_str() {
                "warning" => DvAlert::Warning,
                "information" => DvAlert::Information,
                _ => DvAlert::Stop,
            },
            error_title: words("errorTitle"),
            error_msg: words("error"),
        };
        // dates and times are stored as serial numbers: show them as such in the dialog
        if matches!(v.kind, DvKind::Date | DvKind::Time) {
            for f in [&mut v.f1, &mut v.f2] {
                if let Ok(n) = f.parse::<f64>() {
                    *f = super::rules::shown_limit(v.kind, n);
                }
            }
        }
        out.push(v);
    }
    out
}

pub fn esc(s: &str) -> String {
    s.replace('&', "&amp;").replace('<', "&lt;").replace('>', "&gt;").replace('"', "&quot;")
}

/// After rust_xlsxwriter has written the file: add the external link parts for `books`
/// (path, sheet names) and the calculation mode.
/// The workbook's own default style (font, size and vertical alignment of cells nobody has
/// formatted) put in place of the standard one in a saved styles.xml.
fn own_default_style(s: String, st: &crate::workbook::Style) -> String {
    let esc_name = esc(&st.font_name);
    let color = st.font_color.map(|c| format!(r#"rgb="FF{:06X}""#, c)).unwrap_or_else(|| r#"theme="1""#.into());
    let font = format!(
        r#"<font>{}{}<sz val="{}"/><color {}/><name val="{}"/><family val="2"/></font></fonts>"#,
        if st.bold { "<b/>" } else { "" },
        if st.italic { "<i/>" } else { "" },
        st.font_size as f32 / 10.0,
        color,
        esc_name
    );
    let count = super::xlsx_charts::cached_re(r#"<fonts count="(\d+)""#).unwrap();
    let Some(n) = count.captures(&s).and_then(|c| c[1].parse::<u32>().ok()) else { return s };
    let s = count.replace(&s, format!(r#"<fonts count="{}""#, n + 1).as_str()).to_string();
    let mut s = s.replacen("</fonts>", &font, 1);
    let v = match st.v_align {
        crate::workbook::VAlign::Top => r#"<alignment vertical="top"/>"#,
        crate::workbook::VAlign::Center => r#"<alignment vertical="center"/>"#,
        crate::workbook::VAlign::Bottom => "",
    };
    for list in ["<cellStyleXfs", "<cellXfs"] {
        let Some(a) = s.find(list) else { continue };
        let Some(b) = s[a..].find("<xf ").map(|x| a + x) else { continue };
        let Some(e) = s[b..].find('>').map(|x| b + x) else { continue };
        let tag = s[b..e].trim_end_matches('/').replace(r#"fontId="0""#, &format!(r#"fontId="{}""#, n));
        let closed = s[b..=e].ends_with("/>");
        let new = if v.is_empty() { format!("{}{}", tag, if closed { "/>" } else { ">" }) } else if closed { format!(r#"{} applyAlignment="1">{}</xf>"#, tag, v) } else { format!("{}>", tag) };
        s.replace_range(b..=e, &new);
    }
    s
}

/// What marks a format as having the k-th of the file's cell styles until `named_styles` runs.
pub fn style_mark(k: usize) -> String {
    format!("tabula{}", k)
}

/// Cell styles: their definitions, their names, and the cell formats that have them.
fn named_styles(s: &str, named: &[crate::cell_styles::CellStyle], wb: &Workbook) -> Option<String> {
    use crate::workbook::{BorderStyle, HAlign, Underline, VAlign};
    let re = |r: &str| super::xlsx_charts::cached_re(r).unwrap();
    // a list's own part of the file, cut out so it can be changed
    let cut = |s: &str, tag: &str| -> Option<(String, String, String)> {
        let a = s.find(&format!("<{}", tag))?;
        let b = s[a..].find(&format!("</{}>", tag)).map(|x| a + x)?;
        Some((s[..a].into(), s[a..b].into(), s[b..].into()))
    };
    let count = |list: &str, n: usize| re(r#"count="\d+""#).replace(list, format!(r#"count="{}""#, n).as_str()).to_string();
    let mut s = s.to_string();
    // which fonts carry a mark
    let (a, fonts, z) = cut(&s, "fonts")?;
    let mark = re(r#"<scheme val="tabula(\d+)"\s*/>"#);
    let owner: Vec<Option<usize>> = fonts.split("</font>").filter(|f| f.contains("<font>")).map(|f| mark.captures(f).and_then(|c| c[1].parse().ok())).collect();
    let mut fonts = mark.replace_all(&fonts, "").to_string();
    let first_font = owner.len();
    for c in named {
        let f = &c.style;
        fonts.push_str("<font>");
        for (on, tag) in [(f.bold, "<b/>"), (f.italic, "<i/>"), (f.strike, "<strike/>")] {
            if on {
                fonts.push_str(tag);
            }
        }
        fonts.push_str(match f.underline {
            Underline::None => "",
            Underline::Single => "<u/>",
            Underline::Double => r#"<u val="double"/>"#,
            Underline::SingleAccounting => r#"<u val="singleAccounting"/>"#,
            Underline::DoubleAccounting => r#"<u val="doubleAccounting"/>"#,
        });
        fonts.push_str(["", r#"<vertAlign val="superscript"/>"#, r#"<vertAlign val="subscript"/>"#][f.script.min(2) as usize]);
        let ink = f.font_color.map(|c| format!(r#"rgb="FF{:06X}""#, c)).unwrap_or_else(|| r#"theme="1""#.into());
        fonts.push_str(&format!(r#"<sz val="{}"/><color {}/><name val="{}"/><family val="2"/></font>"#, f.font_size as f32 / 10.0, ink, esc(&f.font_name)));
    }
    s = format!("{}{}{}", a, count(&fonts, first_font + named.len()), z);
    let (a, mut fills, z) = cut(&s, "fills")?;
    let first_fill = fills.matches("<fill>").count();
    for c in named {
        match c.style.fill {
            Some(f) => fills.push_str(&format!(r#"<fill><patternFill patternType="solid"><fgColor rgb="FF{:06X}"/><bgColor indexed="64"/></patternFill></fill>"#, f)),
            None => fills.push_str(r#"<fill><patternFill patternType="none"/></fill>"#),
        }
    }
    s = format!("{}{}{}", a, count(&fills, first_fill + named.len()), z);
    let (a, mut borders, z) = cut(&s, "borders")?;
    let first_border = borders.matches("</border>").count();
    for c in named {
        borders.push_str("<border>");
        for (tag, b) in [("left", c.style.left), ("right", c.style.right), ("top", c.style.top), ("bottom", c.style.bottom)] {
            let kind = match b.style {
                BorderStyle::None => {
                    borders.push_str(&format!("<{}/>", tag));
                    continue;
                }
                BorderStyle::Thin => "thin",
                BorderStyle::Medium => "medium",
                BorderStyle::Thick => "thick",
                BorderStyle::Dashed => "dashed",
                BorderStyle::Dotted => "dotted",
                BorderStyle::Double => "double",
                BorderStyle::Hair => "hair",
                BorderStyle::MediumDashed => "mediumDashed",
                BorderStyle::DashDot => "dashDot",
                BorderStyle::MediumDashDot => "mediumDashDot",
                BorderStyle::DashDotDot => "dashDotDot",
                BorderStyle::MediumDashDotDot => "mediumDashDotDot",
                BorderStyle::SlantDashDot => "slantDashDot",
            };
            borders.push_str(&format!(r#"<{0} style="{1}"><color rgb="FF{2:06X}"/></{0}>"#, tag, kind, b.color));
        }
        borders.push_str("<diagonal/></border>");
    }
    s = format!("{}{}{}", a, count(&borders, first_border + named.len()), z);
    // number formats, sharing those the file has already
    if !s.contains("<numFmts") {
        s = s.replacen("<fonts", r#"<numFmts count="0"></numFmts><fonts"#, 1);
    }
    let (a, mut nums, z) = cut(&s, "numFmts")?;
    let mut ids: HashMap<String, u32> = re(r#"numFmtId="(\d+)" formatCode="([^"]*)""#).captures_iter(&nums).map(|c| (c[2].to_string(), c[1].parse().unwrap_or(0))).collect();
    let mut num = |f: &str| -> u32 {
        if f == "General" {
            return 0;
        }
        if f == "0%" {
            return 9;
        }
        let code = esc(f);
        if let Some(i) = ids.get(&code) {
            return *i;
        }
        let id = ids.values().max().map_or(164, |m| (m + 1).max(164));
        nums.push_str(&format!(r#"<numFmt numFmtId="{}" formatCode="{}"/>"#, id, code));
        ids.insert(code, id);
        id
    };
    let mut xfs = String::new();
    for (k, c) in named.iter().enumerate() {
        let (f, i) = (&c.style, &c.includes);
        xfs.push_str(&format!(r#"<xf numFmtId="{}" fontId="{}" fillId="{}" borderId="{}""#, num(&f.num_fmt), first_font + k, first_fill + k, first_border + k));
        for (on, a) in [(i.number, "NumberFormat"), (i.font, "Font"), (i.fill, "Fill"), (i.border, "Border"), (i.alignment, "Alignment"), (i.protection, "Protection")] {
            if !on {
                xfs.push_str(&format!(r#" apply{}="0""#, a));
            }
        }
        let mut al = String::new();
        al.push_str(match f.h_align {
            HAlign::General => "",
            HAlign::Left => r#" horizontal="left""#,
            HAlign::Center => r#" horizontal="center""#,
            HAlign::Right => r#" horizontal="right""#,
            HAlign::Fill => r#" horizontal="fill""#,
            HAlign::Justify => r#" horizontal="justify""#,
            HAlign::CenterAcross => r#" horizontal="centerContinuous""#,
        });
        al.push_str(match f.v_align {
            VAlign::Top => r#" vertical="top""#,
            VAlign::Center => r#" vertical="center""#,
            VAlign::Bottom => "",
        });
        if f.rotation != 0 {
            let r = if f.rotation == 270 { 255 } else if f.rotation < 0 { 90 - f.rotation } else { f.rotation };
            al.push_str(&format!(r#" textRotation="{}""#, r));
        }
        for (on, a) in [(f.wrap, r#" wrapText="1""#), (f.shrink, r#" shrinkToFit="1""#)] {
            if on {
                al.push_str(a);
            }
        }
        if f.indent > 0 {
            al.push_str(&format!(r#" indent="{}""#, f.indent));
        }
        xfs.push('>');
        if !al.is_empty() {
            xfs.push_str(&format!("<alignment{}/>", al));
        }
        if !f.locked || f.hidden {
            xfs.push_str(&format!(r#"<protection locked="{}" hidden="{}"/>"#, f.locked as u8, f.hidden as u8));
        }
        xfs.push_str("</xf>");
    }
    s = if ids.is_empty() { format!("{}{}", a, z.trim_start_matches("</numFmts>")) } else { format!("{}{}{}", a, count(&nums, ids.len()), z) };
    let (a, base, z) = cut(&s, "cellStyleXfs")?;
    let first = base.matches("<xf ").count();
    s = format!("{}{}{}{}", a, count(&base, first + named.len()), xfs, z);
    let (a, cells, z) = cut(&s, "cellXfs")?;
    let cells = re(r#"<xf ([^>]*)fontId="(\d+)"([^>]*?)(/?)>"#).replace_all(&cells, |c: &regex::Captures| {
        let Some(k) = c[2].parse::<usize>().ok().and_then(|f| *owner.get(f)?) else { return c[0].to_string() };
        let mut t = format!(r#"{}fontId="{}"{}"#, &c[1], &c[2], &c[3]).replace(r#"xfId="0""#, &format!(r#"xfId="{}""#, first + k));
        // what the cell has instead of the style's own, said outright even when it's nothing
        for a in ["NumberFormat", "Font", "Fill", "Border"] {
            if !t.contains(&format!("apply{}=", a)) {
                t.push_str(&format!(r#" apply{}="1""#, a));
            }
        }
        format!("<xf {}{}>", t, &c[4])
    });
    s = format!("{}{}{}", a, cells, z);
    let (a, mut names, z) = cut(&s, "cellStyles")?;
    let n = names.matches("<cellStyle ").count();
    for (k, c) in named.iter().enumerate() {
        let id = c.builtin.map(|b| format!(r#" builtinId="{}""#, b)).unwrap_or_default();
        let own = if c.builtin.is_some_and(|b| crate::cell_styles::builtin(wb, b).is_none_or(|o| (&o.style, o.includes) != (&c.style, c.includes))) { r#" customBuiltin="1""# } else { "" };
        names.push_str(&format!(r#"<cellStyle name="{}" xfId="{}"{}{}/>"#, esc(&c.name), first + k, id, own));
    }
    Some(format!("{}{}{}", a, count(&names, n + named.len()), z))
}

/// Defined names, as well as those Excel keeps for print titles. (Print areas and filters are read
/// with their sheets.)
pub fn read_names(path: &Path, wb: &mut Workbook) {
    use crate::names::DefinedName;
    let books = external_books(path);
    let Some(mut z) = open(path) else { return };
    let Some(doc) = read_part(&mut z, "xl/workbook.xml").and_then(|x| super::xlsx_styles::parse_xml(x.as_bytes())) else { return };
    let Some(root) = doc.kid("workbook") else { return };
    let sheets: Vec<String> = root.kid("sheets").map(|s| s.all("sheet").filter_map(|n| n.get("name")).map(|n| n.to_string()).collect()).unwrap_or_default();
    for n in root.kid("definedNames").map(|d| d.all("definedName").collect::<Vec<_>>()).unwrap_or_default() {
        let Some(name) = n.get("name") else { continue };
        if matches!(name, "_xlnm.Print_Area" | "_xlnm._FilterDatabase") {
            continue;
        }
        // [0] is this workbook
        let refers = crate::links::expand_indexed(&super::xlsx_tables::strip_prefixes(&n.text.trim().trim_start_matches('=').replace("[0]!", "")), &books);
        let mut d = DefinedName::new(name, &refers);
        d.comment = n.get("comment").unwrap_or("").to_string();
        d.hidden = n.on("hidden", false);
        for a in ["customMenu", "description", "help", "statusBar", "function", "vbProcedure", "xlm", "functionGroupId", "shortcutKey", "publishToServer", "workbookParameter"] {
            if let Some(v) = n.get(a) {
                d.extra.push_str(&format!(" {}=\"{}\"", a, esc(v)));
            }
        }
        match n.num::<usize>("localSheetId") {
            Some(i) => {
                if let Some(si) = sheets.get(i).and_then(|s| wb.sheet_index(s)) {
                    wb.sheets[si].names.push(d);
                }
            }
            None => wb.names.push(d),
        }
    }
    crate::names::refresh(wb);
    if wb.names.is_empty() && wb.sheets.iter().all(|s| s.names.is_empty()) {
        return;
    }
    for sh in &mut wb.sheets {
        let own: Vec<(u32, u32)> = sh.cells.iter().filter(|(_, c)| c.formula.as_deref().is_some_and(|f| f.contains("[0]!"))).map(|(k, _)| *k).collect();
        for k in own {
            if let Some(c) = sh.cells.get_mut(&k) {
                let f = c.formula.take().unwrap_or_default().replace("[0]!", "");
                c.ast = crate::formula::parse(&f).ok().map(std::sync::Arc::new);
                c.formula = Some(f);
            }
        }
    }
}

/// The names as definedName elements; other workbooks they refer to join `books`.
pub fn names_xml(wb: &Workbook, books: &mut Vec<(String, Vec<String>)>) -> String {
    let mut out = String::new();
    let all = wb.names.iter().map(|d| (None, d)).chain(wb.sheets.iter().enumerate().flat_map(|(i, s)| s.names.iter().map(move |d| (Some(i), d))));
    for (scope, d) in all {
        let f = crate::tables::to_file(wb, scope.unwrap_or(0), 0, 0, &d.refers);
        let f = if d.ast.is_some() { super::xlsx_tables::add_prefixes(&f) } else { f.to_string() };
        let f = if crate::links::has_external(&f) { crate::links::index_refs(&f, books) } else { f };
        out.push_str(&format!(
            "<definedName name=\"{}\"{}{}{}{}>{}</definedName>",
            esc(&d.name),
            if d.comment.is_empty() { String::new() } else { format!(" comment=\"{}\"", esc(&d.comment)) },
            scope.map(|i| format!(" localSheetId=\"{}\"", i)).unwrap_or_default(),
            if d.hidden { " hidden=\"1\"" } else { "" },
            d.extra,
            esc(&f)
        ));
    }
    out
}

/// Each sheet's name and part, in order.
pub fn sheet_parts(z: &mut zip::ZipArchive<std::fs::File>) -> Option<Vec<(String, String)>> {
    let wbxml = read_part(z, "xl/workbook.xml")?;
    let rels = rels_of(z, "xl/workbook.xml");
    let re = super::xlsx_charts::cached_re(r"<(?:\w+:)?sheet\s[^>]*>").unwrap();
    Some(re.find_iter(&wbxml).filter_map(|m| Some((attr(m.as_str(), "name")?, rels.get(&attr(m.as_str(), "id")?)?.0.clone()))).collect())
}

/// Adds the workbook's tables to a saved file: a part for each, a link to it from its sheet,
/// and the table styles they use that aren't Excel's own.
fn add_tables(parts: &mut Vec<(String, Vec<u8>)>, wb: &Workbook, first: usize, dxfs: &mut Vec<String>) {
    let read = |parts: &Vec<(String, Vec<u8>)>, n: &str| parts.iter().find(|p| p.0 == n).map(|p| String::from_utf8_lossy(&p.1).to_string());
    let sheet_re = super::xlsx_charts::cached_re(r"<sheet\s[^>]*>").unwrap();
    let rel_re = super::xlsx_charts::cached_re(r"<Relationship\s[^>]*>").unwrap();
    let (Some(book), Some(rels)) = (read(parts, "xl/workbook.xml"), read(parts, "xl/_rels/workbook.xml.rels")) else { return };
    let targets: HashMap<String, String> = rel_re.find_iter(&rels).filter_map(|m| Some((attr(m.as_str(), "Id")?, attr(m.as_str(), "Target")?))).collect();
    let files: Vec<String> = sheet_re.find_iter(&book).filter_map(|m| attr(m.as_str(), "id").and_then(|i| targets.get(&i).cloned())).map(|t| format!("xl/{}", t.trim_start_matches("/xl/"))).collect();
    let mut id = 0;
    let mut types = String::new();
    for (si, sh) in wb.sheets.iter().enumerate() {
        let Some(file) = files.get(si).filter(|_| !sh.tables.is_empty()) else { continue };
        let (dir, name) = file.rsplit_once('/').unwrap_or(("xl", file));
        let rels_name = format!("{}/_rels/{}.rels", dir, name);
        let mut refs = String::new();
        let mut links = String::new();
        for t in &sh.tables {
            id += 1;
            let filters = t.filter.as_ref().map(|f| super::xlsx_filters::columns(wb, si, f, first, dxfs)).unwrap_or_default();
            parts.push((format!("xl/tables/table{}.xml", id), super::xlsx_tables::table_xml(wb, si, t, id, &filters).into_bytes()));
            refs.push_str(&format!("<tablePart r:id=\"rIdTable{}\"/>", id));
            links.push_str(&format!("<Relationship Id=\"rIdTable{0}\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/table\" Target=\"../tables/table{0}.xml\"/>", id));
            types.push_str(&format!("<Override PartName=\"/xl/tables/table{}.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml\"/>", id));
        }
        let block = format!("<tableParts count=\"{}\">{}</tableParts>", sh.tables.len(), refs);
        if let Some(p) = parts.iter_mut().find(|p| p.0 == *file) {
            let mut s = String::from_utf8_lossy(&p.1).to_string();
            // near the end, before only the extensions
            let end = s.rfind("</worksheet>").unwrap_or(s.len());
            let tail = s.rfind("</sheetData>").unwrap_or(0);
            let at = s[tail..].find("<extLst").map(|x| tail + x).unwrap_or(end);
            s.insert_str(at, &block);
            if !s.contains("xmlns:r=") {
                s = s.replacen("<worksheet ", "<worksheet xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" ", 1);
            }
            p.1 = s.into_bytes();
        }
        match parts.iter_mut().find(|p| p.0 == rels_name) {
            Some(p) => p.1 = String::from_utf8_lossy(&p.1).replacen("</Relationships>", &format!("{}</Relationships>", links), 1).into_bytes(),
            None => parts.push((rels_name, format!("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">{}</Relationships>", links).into_bytes())),
        }
    }
    if let Some(p) = parts.iter_mut().find(|p| p.0 == "[Content_Types].xml") {
        p.1 = String::from_utf8_lossy(&p.1).replacen("</Types>", &format!("{}</Types>", types), 1).into_bytes();
    }
    if !wb.table_styles.is_empty() {
        let all: String = wb.table_styles.iter().map(|s| super::xlsx_tables::style_xml(s, first, dxfs)).collect();
        let re = super::xlsx_charts::cached_re(r#"<tableStyles count="0"([^>]*?)/>"#).unwrap();
        if let Some(p) = parts.iter_mut().find(|p| p.0 == "xl/styles.xml") {
            let s = String::from_utf8_lossy(&p.1).to_string();
            p.1 = re.replace(&s, |c: &regex::Captures| format!("<tableStyles count=\"{}\"{}>{}</tableStyles>", wb.table_styles.len(), &c[1], all)).into_owned().into_bytes();
        }
    }
}

fn memmem(hay: &[u8], needle: &[u8]) -> bool {
    std::str::from_utf8(hay).is_ok_and(|h| std::str::from_utf8(needle).is_ok_and(|n| h.contains(n)))
}

pub fn post_process(path: &Path, books: &[(String, Vec<String>)], wb: &Workbook, own_default: bool, names: &str, pivots: &super::xlsx_pivots::Plan, named: &[crate::cell_styles::CellStyle]) -> Result<(), String> {
    let manual_calc = wb.manual_calc || wb.iterate;
    let filtered: Vec<usize> = (0..wb.sheets.len()).filter(|i| wb.sheets[*i].autofilter.as_ref().is_some_and(|a| !a.filters.is_empty())).collect();
    let tables = crate::tables::any(wb);
    // the file keeps its own theme, for its palette and whatever takes colours from it
    let theme = wb.theme.as_ref();
    if pivots.is_empty() && !crate::slicer::any(wb) && books.is_empty() && !manual_calc && !own_default && filtered.is_empty() && !tables && theme.is_none() && wb.sheets.iter().all(|s| s.cond_formats.is_empty()) && named.is_empty() && wb.recent_colours.is_empty() && names.is_empty() && wb.sheets.iter().all(|s| s.links.is_empty() && s.protection.is_none() && s.edit_ranges.is_empty()) && wb.protection.is_none() && wb.sharing.is_none() {
        return Ok(());
    }
    let e = |x: std::io::Error| x.to_string();
    let mut parts: Vec<(String, Vec<u8>)> = vec![];
    {
        let mut z = zip::ZipArchive::new(std::fs::File::open(path).map_err(e)?).map_err(|x| x.to_string())?;
        for i in 0..z.len() {
            let mut f = z.by_index(i).map_err(|x| x.to_string())?;
            let mut buf = vec![];
            f.read_to_end(&mut buf).map_err(e)?;
            parts.push((f.name().to_string(), buf));
        }
    }
    let get = |parts: &Vec<(String, Vec<u8>)>, n: &str| parts.iter().position(|p| p.0 == n);
    let text = |parts: &mut Vec<(String, Vec<u8>)>, n: &str, f: &dyn Fn(String) -> String| {
        if let Some(i) = get(parts, n) {
            let s = String::from_utf8_lossy(&parts[i].1).to_string();
            parts[i].1 = f(s).into_bytes();
        }
    };
    if !books.is_empty() {
        let mut refs = String::new();
        let mut rels_add = String::new();
        let mut types_add = String::new();
        for (i, (book, sheets)) in books.iter().enumerate() {
            let n = i + 1;
            let rid = format!("rIdTabulaLink{}", n);
            refs.push_str(&format!(r#"<externalReference r:id="{}"/>"#, rid));
            rels_add.push_str(&format!(r#"<Relationship Id="{}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink" Target="externalLinks/externalLink{}.xml"/>"#, rid, n));
            types_add.push_str(&format!(r#"<Override PartName="/xl/externalLinks/externalLink{}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml"/>"#, n));
            let names: String = sheets.iter().map(|s| format!(r#"<sheetName val="{}"/>"#, esc(s))).collect();
            let data: String = (0..sheets.len()).map(|k| format!(r#"<sheetData sheetId="{}"/>"#, k)).collect();
            let link = format!(
                r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<externalLink xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><externalBook r:id="rId1"><sheetNames>{}</sheetNames><sheetDataSet>{}</sheetDataSet></externalBook></externalLink>"#,
                names, data
            );
            let target = if book.starts_with('/') { format!("file://{}", book) } else { book.replace('\\', "/") };
            let lrels = format!(
                r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath" Target="{}" TargetMode="External"/></Relationships>"#,
                esc(&target)
            );
            parts.push((format!("xl/externalLinks/externalLink{}.xml", n), link.into_bytes()));
            parts.push((format!("xl/externalLinks/_rels/externalLink{}.xml.rels", n), lrels.into_bytes()));
        }
        text(&mut parts, "xl/workbook.xml", &|s: String| {
            let block = format!("<externalReferences>{}</externalReferences>", refs);
            let s = if !s.contains("xmlns:r=") { s.replacen("<workbook ", r#"<workbook xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" "#, 1) } else { s };
            s.replacen("</sheets>", &format!("</sheets>{}", block), 1)
        });
        text(&mut parts, "xl/_rels/workbook.xml.rels", &|s: String| s.replacen("</Relationships>", &format!("{}</Relationships>", rels_add), 1));
        text(&mut parts, "[Content_Types].xml", &|s: String| s.replacen("</Types>", &format!("{}</Types>", types_add), 1));
    }
    if !names.is_empty() {
        text(&mut parts, "xl/workbook.xml", &|s: String| {
            if s.contains("</definedNames>") {
                return s.replacen("</definedNames>", &format!("{}</definedNames>", names), 1);
            }
            let after = if s.contains("</externalReferences>") { "</externalReferences>" } else { "</sheets>" };
            s.replacen(after, &format!("{}<definedNames>{}</definedNames>", after, names), 1)
        });
    }
    add_links(&mut parts, wb);
    for (sh, file) in wb.sheets.iter().zip(sheet_files(&parts)) {
        for (name, xml) in ["sheetProtection", "protectedRanges"].iter().zip(crate::protect::sheet_to_xlsx(sh)) {
            if !xml.is_empty() {
                edit_sheet(&mut parts, &file, name, &xml, "");
            }
        }
    }
    for (si, (sh, file)) in wb.sheets.iter().zip(sheet_files(&parts)).enumerate() {
        if let Some(i) = get(&parts, &file).filter(|_| !sh.cond_formats.is_empty()) {
            let (xml, ext) = super::xlsx_cond::put(String::from_utf8_lossy(&parts[i].1).to_string(), sh, si);
            parts[i].1 = if ext.is_empty() { xml } else { super::xlsx_slicers::extend(xml, "worksheet", &ext) }.into_bytes();
        }
    }
    text(&mut parts, "xl/workbook.xml", &|s: String| crate::protect::book_to_xlsx(s, wb));
    if own_default {
        text(&mut parts, "xl/styles.xml", &|s: String| own_default_style(s, &wb.styles[0]));
    }
    if !named.is_empty() {
        text(&mut parts, "xl/styles.xml", &|s: String| named_styles(&s, named, wb).unwrap_or(s));
    }
    if !wb.recent_colours.is_empty() {
        let all: String = wb.recent_colours.iter().map(|c| format!(r#"<color rgb="FF{:06X}"/>"#, c)).collect();
        text(&mut parts, "xl/styles.xml", &|s: String| s.replacen("</styleSheet>", &format!("<colors><mruColors>{}</mruColors></colors></styleSheet>", all), 1));
    }
    if !filtered.is_empty() || tables {
        // colour filters refer to formats after those there already
        let count = super::xlsx_charts::cached_re(r#"<dxfs count="(\d+)""#).unwrap();
        let first = get(&parts, "xl/styles.xml").and_then(|i| count.captures(&String::from_utf8_lossy(&parts[i].1)).and_then(|c| c[1].parse::<usize>().ok())).unwrap_or(0);
        let mut dxfs = vec![];
        for si in filtered {
            let mark = super::xlsx_filters::marker(si);
            let columns = wb.sheets[si].autofilter.as_ref().map(|a| super::xlsx_filters::columns(wb, si, a, first, &mut dxfs)).unwrap_or_default();
            let quoted = format!("\"{}\"", mark);
            let Some(p) = parts.iter_mut().find(|p| p.0.starts_with("xl/worksheets/sheet") && memmem(&p.1, quoted.as_bytes())) else { continue };
            let s = String::from_utf8_lossy(&p.1).to_string();
            let Some(m) = s.find(&quoted) else { continue };
            let (Some(a), Some(b)) = (s[..m].rfind("<filterColumn"), s[m..].find("</autoFilter>").map(|x| m + x)) else { continue };
            p.1 = format!("{}{}{}", &s[..a], columns, &s[b..]).into_bytes();
        }
        if tables {
            add_tables(&mut parts, wb, first, &mut dxfs);
        }
        if !dxfs.is_empty() {
            text(&mut parts, "xl/styles.xml", &|s: String| {
                let s = count.replace(&s, format!("<dxfs count=\"{}\"", first + dxfs.len()).as_str()).to_string();
                let all = dxfs.concat();
                if s.contains("</dxfs>") { s.replacen("</dxfs>", &format!("{}</dxfs>", all), 1) } else { super::xlsx_charts::cached_re(r#"<dxfs count="(\d+)"\s*/>"#).unwrap().replace(&s, format!("<dxfs count=\"$1\">{}</dxfs>", all).as_str()).to_string() }
            });
        }
    }
    if let Some(t) = theme {
        if let Some(i) = get(&parts, "xl/theme/theme1.xml") {
            parts[i].1 = t.xml.clone();
            // fonts are what they say, not whatever the theme's text font is
            let scheme = super::xlsx_charts::cached_re(r#"<scheme val="\w+"\s*/>"#).unwrap();
            text(&mut parts, "xl/styles.xml", &|s: String| scheme.replace_all(&s, "").to_string());
            // (except where they're the same)
            for (major, val) in [(true, "major"), (false, "minor")] {
                if let Some(f) = wb.theme_font(major) {
                    let name = format!(r#"<name val="{}"/><family val="2"/>"#, esc(&f));
                    text(&mut parts, "xl/styles.xml", &|s: String| s.replace(&name, &format!(r#"{}<scheme val="{}"/>"#, name, val)));
                }
            }
        }
    }
    if manual_calc {
        let mut attrs = String::new();
        if wb.manual_calc {
            attrs.push_str(r#" calcMode="manual""#);
        }
        if wb.iterate {
            attrs.push_str(&format!(r#" iterate="1" iterateCount="{}" iterateDelta="{}""#, wb.iterate_count, wb.iterate_delta));
        }
        text(&mut parts, "xl/workbook.xml", &|s: String| {
            let re = super::xlsx_charts::cached_re(r"<calcPr([^>]*?)(/?)>").unwrap();
            if re.is_match(&s) {
                re.replace(&s, format!("<calcPr$1{}$2>", attrs).as_str()).to_string()
            } else {
                s.replacen("</workbook>", &format!("<calcPr{}/></workbook>", attrs), 1)
            }
        });
    }
    let placed = pivots.add(&mut parts, wb);
    super::xlsx_slicers::add(&mut parts, wb, &placed);
    let tmp = path.with_extension("tabula-tmp");
    {
        let f = std::fs::File::create(&tmp).map_err(e)?;
        let mut w = zip::ZipWriter::new(f);
        let opts = zip::write::SimpleFileOptions::default().compression_method(zip::CompressionMethod::Deflated);
        // parts nothing has changed (big sheets, mostly) are copied without compressing them again
        let mut old = zip::ZipArchive::new(std::fs::File::open(path).map_err(e)?).map_err(|x| x.to_string())?;
        for (n, b) in &parts {
            if let Ok(o) = old.by_name(n) {
                if o.size() == b.len() as u64 && o.crc32() == crc32fast::hash(b) {
                    w.raw_copy_file(o).map_err(|x| x.to_string())?;
                    continue;
                }
            }
            w.start_file(n.as_str(), opts).map_err(|x| x.to_string())?;
            w.write_all(b).map_err(e)?;
        }
        w.finish().map_err(|x| x.to_string())?;
    }
    std::fs::rename(&tmp, path).map_err(e)?;
    Ok(())
}

/// Row and column groups (Data > Group): the `outlineLevel` of each `<row>` and `<col>`.
/// Collapsed groups are already hidden rows and columns.
fn read_outline(xml: &str, sh: &mut crate::workbook::Sheet) {
    if !xml.contains("outlineLevel=") {
        return;
    }
    let level = |tag: &str| attr(tag, "outlineLevel").and_then(|v| v.parse::<u8>().ok()).filter(|l| *l > 0).map(|l| l.min(7));
    let re_row = super::xlsx_charts::cached_re(r"<(?:\w+:)?row\s[^>]*>").unwrap();
    for m in re_row.find_iter(xml) {
        let tag = m.as_str();
        if !tag.contains("outlineLevel") {
            continue;
        }
        if let (Some(l), Some(r)) = (level(tag), attr(tag, "r").and_then(|v| v.parse::<u32>().ok()).filter(|r| *r > 0)) {
            sh.row_outline.insert(r - 1, l);
        }
    }
    let re_col = super::xlsx_charts::cached_re(r"<(?:\w+:)?col\s[^>]*>").unwrap();
    for m in re_col.find_iter(xml) {
        let tag = m.as_str();
        let Some(l) = level(tag) else { continue };
        let min = attr(tag, "min").and_then(|v| v.parse::<u32>().ok()).unwrap_or(0);
        let max = attr(tag, "max").and_then(|v| v.parse::<u32>().ok()).unwrap_or(0).min(crate::address::MAX_COLS);
        for c in min.max(1)..=max {
            sh.col_outline.insert(c - 1, l);
        }
    }
}
